#!/usr/bin/env node
import { McpServer } from '@modelcontextprotocol/sdk/server/mcp.js';
import { StdioServerTransport } from '@modelcontextprotocol/sdk/server/stdio.js';
import { z } from 'zod';
import { sleep } from './graph.js';
import { around, channelPosts, downloadMessageAttachments, latest, listChats, me, newDownloadBudget, resolveTarget, search, send, since } from './teams.js';

const pad = (n) => String(n).padStart(2, '0');
const dateOnly = (d) => `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())}`;
const when = (input) => {
  const d = new Date(input);
  return `${dateOnly(d)} ${pad(d.getHours())}:${pad(d.getMinutes())}`;
};
const relative = (iso, now = Date.now()) => {
  const ms = Date.parse(iso);
  if (Number.isNaN(ms)) return '?';
  const diff = now - ms;
  if (diff < 60_000) return 'just now';
  const mins = Math.floor(diff / 60_000);
  if (mins < 60) return `${mins}m ago`;
  const hours = Math.floor(mins / 60);
  if (hours < 24) return `${hours}h ago`;
  const days = Math.floor(hours / 24);
  if (days < 30) return `${days}d ago`;
  return dateOnly(new Date(ms));
};
const clip = (text, max) => (text.length > max ? `${text.slice(0, max)}…` : text);
const MAX_TEXT = 600;
const formatSize = (bytes) => {
  if (bytes < 1024) return `${bytes} B`;
  if (bytes < 1024 ** 2) return `${(bytes / 1024).toFixed(1)} KB`;
  if (bytes < 1024 ** 3) return `${(bytes / 1024 ** 2).toFixed(1)} MB`;
  return `${(bytes / 1024 ** 3).toFixed(2)} GB`;
};

function attachmentTags(m) {
  const tags = [];
  if (m.attachments?.length) {
    m.attachments.forEach((a, i) => tags.push(`#${i + 1} ${a.kind}: ${a.name}`));
  }
  if (m.files?.length) tags.push(...m.files);
  return tags;
}

// "<handle>/<id>  <date>  <sender>: <text>"; continuation lines indented.
function line(handle, m, myId, { full = false, mark = '', downloads } = {}) {
  let text = m.text;
  if (m.quote) text = `(re ${m.quote.id ? `${handle}/${m.quote.id} ` : ''}${m.quote.from}: "${clip(m.quote.text.replace(/\n/g, ' '), 60)}") ${text}`;
  if (!full && text.length > MAX_TEXT) text = `${text.slice(0, MAX_TEXT)}… [+${text.length - MAX_TEXT} chars]`;
  const tags = attachmentTags(m);
  if (tags.length) text = `${text} [${tags.join(', ')}]`.trim();
  const who = m.fromId && m.fromId === myId ? `${m.from} (me)` : m.from;
  let out = `${mark}${handle}/${m.id}  ${when(m.at)}  ${who}: ${text.replace(/\n/g, '\n    ')}`;
  if (downloads?.length) {
    const dlLines = downloads.map(d => (d.error
      ? `    ↳ #${d.index} ${d.kind}: ${d.name} -> ERR ${d.error}`
      : `    ↳ #${d.index} ${d.kind}: ${d.name} -> ${d.path} (${formatSize(d.size)}${d.contentType ? `, ${d.contentType}` : ''})`));
    out += `\n${dlLines.join('\n')}`;
  }
  return out;
}

async function fetchDownloadsFor(conv, messages) {
  const map = new Map();
  const budget = newDownloadBudget(); // one allowance for the whole read, not per message
  for (const m of messages) {
    const mayHave = m.attachments ? m.attachments.length > 0 : (m.files?.length > 0 || m.text.includes('[image]'));
    if (!mayHave) continue;
    try {
      const res = await downloadMessageAttachments(conv, m, { budget });
      if (res.length) map.set(m.id, res);
    } catch (e) {
      map.set(m.id, [{ index: 1, kind: 'file', name: 'attachments', error: e.message }]);
    }
  }
  return map;
}

const server = new McpServer(
  { name: 'teams-nav', version: '1.0.0' },
  {
    instructions: 'Microsoft Teams through Microsoft Graph, acting as the signed-in user. Chats have handles like Cab12x, channels like Kab12x, and a message is <handle>/<messageId>. Typical flow: find with teams_search or teams_chats, read the conversation around a message with teams_read (pass downloadAttachments: true to also fetch attached files/videos/images, or use teams_download for a specific message), write with teams_send or teams_chat_mode. Both prefix the message with 🤖 unless belikehuman is true, and accept the body as text or message, not both. On first use a tool returns a Microsoft sign-in code: show it to the user and call the tool again once they finish.',
  },
);

function tool(name, config, run) {
  server.registerTool(name, config, async (args, extra) => {
    try {
      return { content: [{ type: 'text', text: await run(args, extra) }] };
    } catch (e) {
      return { content: [{ type: 'text', text: `ERR ${e.message}` }], isError: true };
    }
  });
}

tool(
  'teams_chats',
  {
    title: 'List Teams chats',
    description: 'List the signed-in user\'s Teams chats, most recent first. Defaults to 1:1 chats (`type: "1:1"`) and excludes hidden chats; pass `type: "group"`, `"meeting"`, or `"all"` to widen the search, `includeHidden: true` to include hidden chats, or `maxMembers` to limit group size. Each row: chat handle (C…), type, name, relative time and sender of the last message, and [unread]/[hidden] flags. Pass `query` to keep only chats whose name contains it (for 1:1 chats the name is the other person). Use the handle with teams_read, teams_send or teams_chat_mode.',
    inputSchema: {
      type: z.enum(['1:1', 'group', 'meeting', 'all']).optional().describe('Chat type to list: "1:1" (default), "group", "meeting", or "all".'),
      query: z.string().optional().describe('Text the chat name must contain, e.g. a person or a group topic.'),
      limit: z.number().int().min(1).max(100).optional().describe('Rows to return (default 20).'),
      includeHidden: z.boolean().optional().describe('Include hidden chats (default false).'),
      maxMembers: z.number().int().min(1).optional().describe('Only include chats with at most this many members (requests member list from Graph).'),
    },
  },
  async ({ type = '1:1', query, limit = 20, includeHidden = false, maxMembers }) => {
    const rows = await listChats({ type, query, limit, includeHidden, maxMembers });
    const now = Date.now();
    const extra = [maxMembers !== undefined && `maxMembers=${maxMembers}`, includeHidden && 'includeHidden'].filter(Boolean).join('  ·  ');
    const head = `CHATS  ·  type=${type}${extra ? `  ·  ${extra}` : ''}  ·  ${rows.length} ${query ? `matching "${query}"` : 'most recent'}  ·  now ${when(now)}`;
    const body = rows.map(r => `${r.handle}  ${r.type.padEnd(7)}  ${r.name}  ·  ${relative(r.at, now)}  ${clip((r.preview ?? '').replace(/\n/g, ' '), 80)}${r.unread ? '  [unread]' : ''}${r.hidden ? '  [hidden]' : ''}`);
    return [head, '', ...body].join('\n') + (rows.length ? '' : 'No chats.');
  },
);

tool(
  'teams_search',
  {
    title: 'Search Teams messages',
    description: 'Search the Teams messages the signed-in user can see (chats and channels) by keywords. Uses Microsoft Search: words, "exact phrases", OR. Filter with `type` (`chat`, `channel`, `1:1`, `group`, `all`), `from` (sender name or email), and `after`/`before` dates (YYYY-MM-DD or ISO-8601). Results are ranked by relevance; each line starts with a message handle (C…/id in chats, K…/id in channels), then relative time, place, sender and a snippet. Pass a handle to teams_read to see what was said before and after it. Page with `offset`.',
    inputSchema: {
      query: z.string().min(1).describe('Keywords to search for.'),
      type: z.enum(['all', 'chat', 'channel', '1:1', 'group']).optional().describe('Scope filter: "all" (default), "chat", "channel", "1:1", or "group".'),
      from: z.string().optional().describe('Filter by sender display name or email.'),
      after: z.string().optional().describe('Only messages on or after this date/time (YYYY-MM-DD or ISO-8601).'),
      before: z.string().optional().describe('Only messages on or before this date/time (YYYY-MM-DD or ISO-8601).'),
      limit: z.number().int().min(1).max(100).optional().describe('Results to return (default 20).'),
      offset: z.number().int().min(0).optional().describe('Results to skip, for the next page (default 0).'),
    },
  },
  async ({ query, type = 'all', from, after, before, limit = 20, offset = 0 }) => {
    const { total, more, hits, nextOffset } = await search(query, limit, offset, { type, from, after, before });
    const now = Date.now();
    const filters = [type !== 'all' && `type=${type}`, from && `from="${from}"`, after && `after=${after}`, before && `before=${before}`].filter(Boolean).join('  ·  ');
    const range = type === 'all' ? (hits.length ? `${offset + 1}-${offset + hits.length}` : '0') : `${hits.length} matched`;
    const head = `SEARCH "${query}"${filters ? `  ·  ${filters}` : ''}  ·  ${range} of ${total}${more ? `  ·  next page: offset ${nextOffset}` : ''}  ·  now ${when(now)}`;
    const body = hits.map(h => `${h.place.alias}/${h.id}  ${relative(h.at, now)}  ${h.place.name}  ·  ${h.from}: ${h.text.replace(/\n/g, ' ')}`);
    return [head, '', ...body].join('\n');
  },
);

tool(
  'teams_read',
  {
    title: 'Read a Teams conversation',
    description: [
      'Read a Teams conversation, oldest message first.',
      '- target = chat handle (C…), chat name or raw chat id: its latest `before` messages (default 20).',
      '- target = message handle (C…/id or K…/id, from teams_search or a previous read): `before` messages before it (default 10), the message itself marked with » and shown in full, and `after` messages after it (default 10). Channel messages are read inside their thread (root post + replies).',
      '- target = channel handle (K…): its latest posts; open a post with its handle to read the thread.',
      'Lines are "<handle>/<id>  <date time>  <sender>: <text>". Any line handle is a valid new target: e.g. the first line with after 0 scrolls back. Messages longer than 600 characters are cut, except the target. "(re …)" is a quoted reply and "(me)" the signed-in user. Attachments appear as "[#1 video: demo.mp4, #2 file: spec.pdf]"; pass `downloadAttachments: true` to download them to local files, or use `teams_download` on a single message handle.',
    ].join('\n'),
    inputSchema: {
      target: z.string().min(1).describe('Chat handle, message handle, channel handle, chat name or raw chat id.'),
      before: z.number().int().min(0).max(100).optional().describe('Messages before the target message (default 10), or latest messages for a chat or channel (default 20).'),
      after: z.number().int().min(0).max(100).optional().describe('Messages after the target message (default 10).'),
      downloadAttachments: z.boolean().optional().describe('Download attached files, videos and inline images of the returned messages to local files and show their paths (default false).'),
    },
  },
  async ({ target, before, after = 10, downloadAttachments = false }) => {
    const conv = await resolveTarget(target);
    const { id: myId } = await me();
    const now = Date.now();
    const baseHead = `${conv.kind.toUpperCase()} ${conv.handle}  ·  ${conv.title}`;
    const head = `${baseHead}  ·  now ${when(now)}`;
    if (conv.kind === 'channel') {
      const count = before ?? 20;
      const { posts, more } = await channelPosts(conv, count);
      const dls = downloadAttachments ? await fetchDownloadsFor(conv, posts) : new Map();
      const lines = posts.map(m => line(conv.handle, m, myId, { downloads: dls.get(m.id) }));
      if (more) lines.unshift(`… older posts not shown (before is ${count}${count < 100 ? '; raise it, up to 100, to see more' : ', the maximum'})`);
      return [`${baseHead}  ·  latest ${posts.length} posts  ·  now ${when(now)}`, '', ...lines].join('\n');
    }
    if (!conv.messageId) {
      const { messages, older } = await latest(conv, before ?? 20);
      const dls = downloadAttachments ? await fetchDownloadsFor(conv, messages) : new Map();
      const lines = messages.map(m => line(conv.handle, m, myId, { downloads: dls.get(m.id) }));
      if (older && messages.length) lines.unshift(`… older messages: target "${conv.handle}/${messages[0].id}" with after 0`);
      return [head, '', ...(lines.length ? lines : ['No messages.'])].join('\n');
    }
    const { messages, older, newer } = await around(conv, conv.messageId, before ?? 10, after);
    const dls = downloadAttachments ? await fetchDownloadsFor(conv, messages) : new Map();
    const lines = messages.map(m => line(conv.handle, m, myId, { ...(m.id === conv.messageId ? { full: true, mark: '» ' } : { mark: '  ' }), downloads: dls.get(m.id) }));
    if (older) lines.unshift(`… older messages: target "${conv.handle}/${messages[0].id}" with after 0`);
    if (newer) lines.push(`… newer messages: target "${conv.handle}/${messages.at(-1).id}" with before 0`);
    return [head, '', ...lines].join('\n');
  },
);

tool(
  'teams_download',
  {
    title: 'Download Teams message attachments',
    description: [
      'Download files, videos, or inline images attached to a Teams message to local files and return their paths.',
      '- target: message handle (<handle>/<messageId>, from teams_read or teams_search).',
      '- index: 1-based attachment number shown in teams_read (e.g. #1). Omit to download all attachments of the message.',
      '- dest: optional file path (for a single attachment) or directory path inside the download folder (TEAMS_NAV_DOWNLOAD_DIR, default ~/Downloads/TeamsNav); relative paths are relative to it, anything outside is refused and existing files are never overwritten. Defaults to the TeamsNav cache folder.',
      'OneDrive/SharePoint file and video attachments require Files.Read.All permission; inline images use existing chat/channel permissions.',
    ].join('\n'),
    inputSchema: {
      target: z.string().min(1).describe('Message handle (C…/id or K…/id).'),
      index: z.number().int().min(1).optional().describe('1-based attachment index (#1, #2, …). Omit to download all attachments of the message.'),
      dest: z.string().min(1).optional().describe('Optional destination file or directory path inside the download folder; must not exist yet for a file. Defaults to the TeamsNav cache folder.'),
    },
  },
  async ({ target, index, dest }) => {
    const conv = await resolveTarget(target);
    if (!conv.messageId) throw new Error('target must be a message handle (<handle>/<messageId>)');
    const results = await downloadMessageAttachments(conv, conv.messageId, { index, dest });
    const head = `ATTACHMENTS ${conv.handle}/${conv.messageId}  ·  ${conv.title}`;
    if (!results.length) return `${head}\n\nNo downloadable attachments.`;
    const rows = results.map(r => (r.error
      ? `#${r.index}  ${r.kind}  ${r.name}  ERR ${r.error}`
      : `#${r.index}  ${r.kind}  ${r.name}  ${formatSize(r.size)}${r.contentType ? `  ${r.contentType}` : ''}  ${r.path}${r.cached ? '  [cached]' : ''}`));
    return [head, '', ...rows].join('\n');
  },
);

const BOT = '🤖';
const stamp = (text, belikehuman) => (belikehuman || text.startsWith(BOT) ? text : `${BOT} ${text}`);
const messageBody = ({ text, message }) => {
  if (text !== undefined && message !== undefined) throw new Error('pass `text` or `message`, not both');
  return text ?? message;
};
const bodyFields = {
  text: z.string().min(1).optional().describe('Message text. Alias of `message`. Pass one, not both.'),
  message: z.string().min(1).optional().describe('Message text. Alias of `text`. Pass one, not both.'),
  belikehuman: z.boolean().optional().describe('Send the text as written, without the 🤖 prefix. Default false.'),
};

tool(
  'teams_send',
  {
    title: 'Send a Teams message',
    description: 'Send a message to a Teams chat as the signed-in user. Only send what the user asked to send. The message is prefixed with 🤖 unless `belikehuman` is true. Pass the body as `text` or `message`, not both. `chat` accepts a chat handle, a message handle (sends to that message\'s chat), a chat name or a raw chat id. Line breaks are kept. Returns the handle of the sent message. Channels are read-only.',
    inputSchema: {
      chat: z.string().min(1).describe('Chat handle (C…), message handle, chat name or raw chat id.'),
      ...bodyFields,
    },
  },
  async ({ chat, belikehuman, ...rest }) => {
    const body = messageBody(rest);
    if (!body) throw new Error('needs `text` or `message`');
    const conv = await resolveTarget(chat);
    const sent = await send(conv, stamp(body, belikehuman));
    return `SENT  ·  ${conv.title}\n${line(conv.handle, sent, (await me()).id, { full: true })}`;
  },
);

// ---- Chat mode: the server keeps the cursor and closes idle sessions, so the agent only loops on wait/reply.

const IDLE_MS = 10 * 60_000;
const POLL_MS = 5000;
const sessions = new Map(); // chat id -> { conv, cursor, idleSince, timer, belikehuman }

async function close(session, text) {
  if (sessions.get(session.conv.id) !== session) return;
  sessions.delete(session.conv.id);
  clearTimeout(session.timer);
  await send(session.conv, stamp(text, session.belikehuman)).catch(() => {});
}

function arm(session) {
  clearTimeout(session.timer);
  session.idleSince = Date.now();
  session.timer = setTimeout(() => {
    session.reason = 'turned off after 10 minutes without messages';
    close(session, 'Chat mode off after 10 minutes without messages.');
  }, IDLE_MS);
}

async function waitFor(session, seconds, extra) {
  const { id: myId } = await me();
  const started = Date.now();
  const progressToken = extra?._meta?.progressToken;
  for (;;) {
    if (sessions.get(session.conv.id) !== session) return null;
    const incoming = (await since(session.conv, session.cursor)).filter(m => m.fromId !== myId);
    if (incoming.length) {
      session.cursor = incoming.at(-1).at;
      arm(session);
      return incoming;
    }
    const elapsed = Date.now() - started;
    if (elapsed >= seconds * 1000) return [];
    if (progressToken !== undefined) {
      await extra.sendNotification({ method: 'notifications/progress', params: { progressToken, progress: Math.round(elapsed / 1000), total: seconds, message: 'waiting for messages' } });
    }
    await sleep(Math.min(POLL_MS, seconds * 1000 - elapsed));
  }
}

tool(
  'teams_chat_mode',
  {
    title: 'Chat on the user\'s behalf',
    description: [
      'Hold a conversation in a Teams chat on the user\'s behalf. Use it only when the user explicitly asks you to talk in a chat for them. Every message you post is prefixed with 🤖 unless `belikehuman` is true. Pass the body as `text` or `message`, not both.',
      '- start: posts `text` or `message` announcing that an AI agent is answering from the user\'s account (write it in the chat\'s language; default is an English notice), then waits.',
      '- wait: waits for new messages from other people.',
      '- reply: posts `text` or `message` (required), then waits.',
      '- stop: posts `text` or `message` (default "Chat mode off.") and ends chat mode.',
      'Waits return as soon as someone else writes, or after `seconds` with nothing new: then call wait again. Messages that arrive while you are replying are never lost. Chat mode turns itself off, with a notice in the chat, after 10 minutes without messages from others. Never present yourself as the user, never share secrets, and ask the user before agreeing to anything on their behalf.',
    ].join('\n'),
    inputSchema: {
      action: z.enum(['start', 'wait', 'reply', 'stop']),
      chat: z.string().min(1).describe('Chat handle (C…), message handle, chat name or raw chat id.'),
      ...bodyFields,
      seconds: z.number().int().min(5).max(600).optional().describe('Maximum wait for new messages (default 50).'),
    },
  },
  async ({ action, chat, belikehuman, seconds = 50, ...rest }, extra) => {
    const conv = await resolveTarget(chat);
    if (conv.kind !== 'chat') throw new Error('chat mode only works in chats (C handles)');
    const head = `CHAT MODE ${conv.handle}  ·  ${conv.title}`;
    let session = sessions.get(conv.id);
    const body = messageBody(rest);
    const asHuman = !!belikehuman;
    if (action === 'start' && !session) {
      const sent = await send(conv, stamp(body ?? `Chat mode on: an AI agent is replying from ${(await me()).name}'s account. It turns off after 10 minutes without messages.`, asHuman));
      session = { conv, cursor: sent.at, belikehuman: asHuman };
      sessions.set(conv.id, session);
      arm(session);
    }
    if (!session) throw new Error(`chat mode is not on in ${conv.handle}; use action "start" first`);
    // An omitted flag keeps the session's choice, so every message of the session is stamped the same way.
    if (belikehuman !== undefined) session.belikehuman = asHuman;
    if (action === 'stop') {
      await close(session, body ?? 'Chat mode off.');
      return `${head}  ·  off`;
    }
    if (action === 'reply') {
      if (!body) throw new Error('reply needs `text` or `message`');
      await send(conv, stamp(body, session.belikehuman));
      arm(session);
    }
    const incoming = await waitFor(session, seconds, extra);
    if (!incoming) return `${head}  ·  off (${session.reason ?? 'stopped'})`;
    if (!incoming.length) {
      const idle = Math.floor((Date.now() - session.idleSince) / 60_000);
      return `${head}  ·  on  ·  no new messages in ${seconds} s  ·  idle ${idle} min (turns off at 10)`;
    }
    const { id: myId } = await me();
    return [`${head}  ·  on  ·  ${incoming.length} new`, '', ...incoming.map(m => line(conv.handle, m, myId, { full: true }))].join('\n');
  },
);

// Leaving: tell every chat still in chat mode that the agent is gone.
async function shutdown() {
  await Promise.race([Promise.all([...sessions.values()].map(s => close(s, 'Chat mode off.'))), sleep(3000)]);
  process.exit(0);
}
process.stdin.on('close', shutdown);
process.on('SIGINT', shutdown);
process.on('SIGTERM', shutdown);

await server.connect(new StdioServerTransport());
