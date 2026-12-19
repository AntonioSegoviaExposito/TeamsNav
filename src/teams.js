import { createHash } from 'crypto';
import { lstat, mkdir, readdir, realpath, stat } from 'fs/promises';
import { homedir } from 'os';
import { dirname, extname, isAbsolute, join, relative, resolve, sep } from 'path';
import { CACHE, CHANNEL_SCOPES, CHAT_SCOPES, FILE_SCOPES, accessToken, graph, graphDownload, load, save } from './graph.js';

const PAGE_CAP = 20; // Graph pages (up to 50 messages each) fetched by a single read
const FRESH_MS = 10_000; // a conversation's newest messages are re-fetched at most this often
const CHAT_TYPES = { oneOnOne: '1:1', group: 'group', meeting: 'meeting' };
const GRAPH_CHAT_TYPES = { '1:1': 'oneOnOne', group: 'group', meeting: 'meeting' };
const SELF_CHAT = '48:notes';
const GUID_RE = /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i;
const enc = encodeURIComponent;
const time = (iso) => Date.parse(iso);
const byTime = (a, b) => time(a.at) - time(b.at) || a.id.localeCompare(b.id);

// ---- Text

const ENTITIES = { amp: '&', lt: '<', gt: '>', quot: '"', apos: "'", nbsp: ' ' };

export function htmlToText(html = '') {
  return html
    .replace(/<attachment[^>]*>\s*<\/attachment>/gi, '')
    .replace(/<img[^>]*>/gi, '[image]')
    .replace(/<at\b[^>]*>(.*?)<\/at>/gi, '@$1')
    .replace(/<li[^>]*>/gi, '- ')
    .replace(/<br\s*\/?>|<\/(p|div|li|tr|h\d)>/gi, '\n')
    .replace(/<[^>]+>/g, '')
    .replace(/&(#x[0-9a-f]+|#\d+|\w+);/gi, (m, e) => (e[0] !== '#'
      ? ENTITIES[e.toLowerCase()] ?? m
      : String.fromCodePoint(e[1].toLowerCase() === 'x' ? parseInt(e.slice(2), 16) : Number(e.slice(1)))))
    .replace(/\S{80,}/g, t => (/^https?:\/\//.test(t) ? t : '[long-token-omitted]'))
    .replace(/[ \t\u00a0]+/g, ' ')
    .replace(/ *\n */g, '\n')
    .replace(/\n{2,}/g, '\n')
    .trim();
}

function parseJson(text) {
  try {
    return JSON.parse(text);
  } catch {
    return null;
  }
}

// Visible text of an Adaptive Card: TextBlock texts and FactSet "title: value" pairs.
function cardText(content) {
  const out = [];
  const walk = (node) => {
    if (Array.isArray(node)) return node.forEach(walk);
    if (!node || typeof node !== 'object') return;
    if (typeof node.text === 'string') out.push(node.text);
    if (typeof node.title === 'string' && typeof node.value === 'string') out.push(`${node.title.replace(/\s*:?\s*$/, ':')} ${node.value}`);
    Object.values(node).forEach(v => typeof v === 'object' && walk(v));
  };
  walk(parseJson(content));
  return out.join('\n').replace(/\r\n?/g, '\n').trim();
}

const VIDEO_EXTS = new Set(['.mp4', '.mov', '.mkv', '.webm', '.avi', '.wmv', '.m4v', '.flv', '.3gp', '.mpeg', '.mpg']);
const IMAGE_EXTS = new Set(['.png', '.jpg', '.jpeg', '.gif', '.webp', '.bmp', '.svg', '.heic', '.tiff', '.tif']);
const AUDIO_EXTS = new Set(['.mp3', '.wav', '.m4a', '.ogg', '.flac', '.aac', '.wma', '.opus']);
const MIME_EXT = {
  'image/png': '.png', 'image/jpeg': '.jpg', 'image/gif': '.gif', 'image/webp': '.webp', 'image/bmp': '.bmp', 'image/svg+xml': '.svg',
  'video/mp4': '.mp4', 'video/quicktime': '.mov', 'video/webm': '.webm', 'video/x-matroska': '.mkv',
  'audio/mpeg': '.mp3', 'audio/mp4': '.m4a', 'audio/ogg': '.ogg', 'audio/wav': '.wav',
  'application/pdf': '.pdf',
};

function attachmentKind(name, contentType = '') {
  const ct = contentType.toLowerCase();
  if (ct.startsWith('video/')) return 'video';
  if (ct.startsWith('image/')) return 'image';
  if (ct.startsWith('audio/')) return 'audio';
  const ext = extname((name ?? '').split(/[?#]/)[0]).toLowerCase();
  if (VIDEO_EXTS.has(ext)) return 'video';
  if (IMAGE_EXTS.has(ext)) return 'image';
  if (AUDIO_EXTS.has(ext)) return 'audio';
  return 'file';
}

function urlSource(url) {
  try {
    const host = new URL(url).hostname.toLowerCase();
    if (host === 'graph.microsoft.com') return 'hosted';
    if (host.endsWith('.sharepoint.com') || host.endsWith('.sharepoint-df.com') || host === '1drv.ms' || host === 'onedrive.live.com') return 'share';
  } catch {
    return null;
  }
  return 'url';
}

function extractHostedAttachments(html = '') {
  const out = [];
  const seen = new Set();
  const tagRe = /<(img|video|source)\b[^>]*>/gi;
  let match;
  while ((match = tagRe.exec(html))) {
    const tag = match[0];
    const srcMatch = /\bsrc=(["'])(https:\/\/graph\.microsoft\.com\/[^"']+\/hostedContents\/[^"']+)\1/i.exec(tag);
    if (!srcMatch) continue;
    const url = srcMatch[2].replace(/&amp;/gi, '&');
    if (seen.has(url)) continue;
    seen.add(url);
    const isVideo = match[1].toLowerCase() === 'video' || /AMSVideo/i.test(tag);
    const kind = isVideo ? 'video' : 'image';
    out.push({ id: `hosted-${out.length + 1}`, name: `${kind}-${out.length + 1}`, kind, source: 'hosted', url });
  }
  return out;
}

// Graph chatMessage -> { id, at, from, fromId, text, quote?, files, attachments }. System events and deleted messages -> null.
export function normalize(m) {
  if (m.messageType !== 'message' || m.deletedDateTime) return null;
  let quote;
  const files = [];
  const attachments = [];
  const cards = [];
  for (const a of m.attachments ?? []) {
    const ct = a.contentType ?? '';
    if (ct === 'messageReference') {
      const c = parseJson(a.content);
      quote = { id: c?.messageId, from: c?.messageSender?.user?.displayName ?? '?', text: htmlToText(c?.messagePreview ?? '') };
    } else if (ct === 'reference') {
      const name = a.name || 'file';
      if (a.contentUrl) {
        attachments.push({ id: a.id ?? null, name, kind: attachmentKind(name), source: 'share', url: a.contentUrl });
      } else {
        files.push(`file: ${name}`);
      }
    } else if (ct.includes('card') && cardText(a.content)) {
      cards.push(`[card] ${cardText(a.content)}`);
    } else if (!ct.includes('card') && a.contentUrl && /^https:\/\//i.test(a.contentUrl)) {
      const name = a.name || 'attachment';
      const source = urlSource(a.contentUrl);
      if (source) attachments.push({ id: a.id ?? null, name, kind: attachmentKind(name, ct), source, url: a.contentUrl, contentType: ct || undefined });
      else files.push(name);
    } else {
      files.push(ct.includes('card') ? 'card' : a.name ?? (ct || 'attachment'));
    }
  }
  if (m.body?.contentType === 'html' && m.body.content) {
    attachments.push(...extractHostedAttachments(m.body.content));
  }
  const body = m.body?.contentType === 'html' ? htmlToText(m.body.content) : (m.body?.content ?? '').trim();
  const text = [body, ...cards].filter(Boolean).join('\n');
  if (!text && !files.length && !attachments.length) return null;
  return {
    id: m.id,
    at: m.createdDateTime,
    from: m.from?.user?.displayName ?? m.from?.application?.displayName ?? '?',
    fromId: m.from?.user?.id ?? null,
    text,
    quote,
    files,
    attachments,
  };
}

// ---- State: handles and names, shared by every MCP process through the cache folder

let state;
const fresh = (s) => ({ chats: {}, channels: {}, aliases: {}, roots: {}, ...s });

async function getState() {
  return (state ??= fresh(await load('state.json', {})));
}

let persistQueue = Promise.resolve();

async function persist() {
  const run = persistQueue.then(async () => {
    const disk = fresh(await load('state.json', {}));
    for (const k of ['chats', 'channels', 'aliases', 'roots']) state[k] = { ...disk[k], ...state[k] };
    state.me ??= disk.me;
    await save('state.json', state);
  });
  persistQueue = run.catch(() => {});
  return run;
}

// Handles are derived from the Graph id, so they are stable across processes and cache wipes.
function aliasFor(prefix, id) {
  const hash = BigInt(`0x${createHash('sha1').update(id).digest('hex').slice(0, 16)}`).toString(36).padStart(13, '0');
  for (let len = 5; ; len++) {
    const alias = prefix + hash.slice(0, len);
    if (!state.aliases[alias] || state.aliases[alias] === id) {
      state.aliases[alias] = id;
      return alias;
    }
  }
}

const chatMeta = (chatId) => (state.chats[chatId] ??= { alias: aliasFor('C', chatId) });

function channelMeta(teamId, channelId) {
  const key = `${teamId}|${channelId}`;
  return (state.channels[key] ??= { alias: aliasFor('K', key), teamId, channelId });
}

export async function me() {
  await getState();
  if (!state.me) {
    const u = await graph('/me?$select=id,displayName');
    state.me = { id: u.id, name: u.displayName };
  }
  return state.me;
}

let channelsOk;
async function channelScopes() {
  if (channelsOk === undefined) {
    try {
      await accessToken(CHANNEL_SCOPES);
      channelsOk = true;
    } catch (e) {
      if (e.code !== 'nochannels') throw e;
      channelsOk = false;
    }
  }
  return channelsOk ? CHANNEL_SCOPES : CHAT_SCOPES;
}

async function mapLimit(items, limit, fn) {
  let next = 0;
  const worker = async () => {
    while (next < items.length) await fn(items[next++]);
  };
  await Promise.all(Array.from({ length: Math.min(limit, items.length) }, worker));
}

// ---- Names

function chatName(chat, members, myId) {
  if (chat.topic) return chat.topic;
  const others = members.filter(m => m.userId !== myId).map(m => m.displayName).filter(Boolean);
  if (!others.length) return chat.chatType === 'oneOnOne' ? 'me' : '(no name)';
  return others.length > 3 ? `${others.slice(0, 3).join(', ')} +${others.length - 3}` : others.join(', ');
}

// Names chats from Graph chat objects; members are fetched only for unnamed chats not seen before.
async function describeChats(chats) {
  const { id: myId } = await me();
  await mapLimit(chats.filter(c => !c.topic && !c.members && !state.chats[c.id]?.name), 8, async (c) => {
    c.members = (await graph(`/chats/${enc(c.id)}/members`)).value;
  });
  for (const c of chats) {
    const meta = chatMeta(c.id);
    meta.type = CHAT_TYPES[c.chatType] ?? c.chatType;
    if (c.topic || c.members) meta.name = chatName(c, c.members ?? [], myId);
  }
}

async function nameChats(chatIds) {
  const unknown = chatIds.filter(id => !state.chats[id]?.name);
  const found = [];
  await mapLimit(unknown, 8, async (id) => {
    if (id === SELF_CHAT) Object.assign(chatMeta(id), { name: 'notes to self', type: '1:1' });
    else found.push(await graph(`/chats/${enc(id)}?$expand=members`).catch(() => ({ id, chatType: '?', topic: '(unavailable chat)' })));
  });
  await describeChats(found);
}

async function nameChannels(channels) {
  await mapLimit(channels.filter(c => (!c.name || c.name === '? › ?') && c.teamId && GUID_RE.test(c.teamId)), 8, async (ch) => {
    const opts = { scopes: CHANNEL_SCOPES };
    const [team, channel] = await Promise.all([
      graph(`/teams/${ch.teamId}?$select=displayName`, opts).catch(() => ({ displayName: '?' })),
      graph(`/teams/${ch.teamId}/channels/${enc(ch.channelId)}?$select=displayName`, opts).catch(() => ({ displayName: '?' })),
    ]);
    ch.name = `${team.displayName} › ${channel.displayName}`;
  });
}

// ---- Chats

export async function listChats({ query, limit, type = '1:1', includeHidden = false, maxMembers }) {
  await getState();
  const { id: myId } = await me();
  const q = query?.toLowerCase();
  const graphType = GRAPH_CHAT_TYPES[type];
  const filter = graphType ? `&$filter=chatType eq '${graphType}'` : '';
  const expand = maxMembers !== undefined ? 'lastMessagePreview,members' : 'lastMessagePreview';
  const rows = [];
  let url = `/me/chats?$top=50&$expand=${expand}&$orderby=lastMessagePreview/createdDateTime desc${filter}`;
  for (let page = 0; url && rows.length < limit && page < 10; page++) {
    const { value, '@odata.nextLink': next } = await graph(url);
    const visible = includeHidden ? value : value.filter(c => !c.viewpoint?.isHidden);
    const candidates = maxMembers !== undefined ? visible.filter(c => !c.members || c.members.length <= maxMembers) : visible;
    await describeChats(candidates);
    for (const c of candidates) {
      const meta = state.chats[c.id];
      if (q && !meta.name.toLowerCase().includes(q)) continue;
      const last = c.lastMessagePreview;
      const read = c.viewpoint?.lastMessageReadDateTime;
      rows.push({
        handle: meta.alias,
        type: meta.type,
        name: meta.name,
        at: last?.createdDateTime ?? c.lastUpdatedDateTime,
        preview: last && `${last.from?.user?.displayName ?? '?'}: ${htmlToText(last.body?.content)}`,
        unread: !!last && last.from?.user?.id !== myId && (!read || time(read) < time(last.createdDateTime)),
        hidden: !!c.viewpoint?.isHidden,
      });
    }
    url = next;
  }
  await persist();
  return rows.slice(0, limit);
}

// ---- Conversations: a chat, or a channel thread (root post + replies). Both are read oldest-first.

const historyFile = (conv) => `messages/${createHash('sha1').update(conv.key).digest('hex').slice(0, 16)}.json`;
const chatPage = (chatId, before) =>
  `/chats/${enc(chatId)}/messages?$top=50&$orderby=createdDateTime desc${before ? `&$filter=createdDateTime lt ${before}` : ''}`;

function merge(hist, raw) {
  const byId = new Map(hist.messages.map(m => [m.id, m]));
  for (const r of raw) {
    const m = normalize(r);
    if (m) byId.set(m.id, m);
    else byId.delete(r.id);
  }
  hist.messages = [...byId.values()].sort(byTime);
}

// A chat history is one contiguous span [from, to] of the chat, grown backwards on demand.
async function refreshChat(conv, hist) {
  const raw = [];
  let before;
  let joined = !hist.to; // with nothing cached, the newest page is enough
  for (let page = 0; page < PAGE_CAP; page++) {
    const { value, '@odata.nextLink': next } = await graph(chatPage(conv.id, before));
    raw.push(...value);
    const oldest = value.at(-1)?.createdDateTime;
    if (!next || !oldest) {
      hist.complete = joined = true;
      break;
    }
    if (joined || time(oldest) <= time(hist.to)) {
      joined = true;
      break;
    }
    before = oldest;
  }
  if (!joined) Object.assign(hist, { messages: [], from: null, complete: false }); // too many new messages: restart the span
  merge(hist, raw);
  if (raw.length) {
    hist.to = raw[0].createdDateTime;
    hist.from ??= raw.at(-1).createdDateTime;
  }
}

async function extendChat(conv, hist) {
  const { value, '@odata.nextLink': next } = await graph(chatPage(conv.id, hist.from));
  merge(hist, value);
  if (value.length) hist.from = value.at(-1).createdDateTime;
  if (!next || !value.length) hist.complete = true;
}

async function refreshThread(conv, hist) {
  const opts = { scopes: CHANNEL_SCOPES };
  const base = `/teams/${conv.teamId}/channels/${enc(conv.channelId)}/messages/${conv.rootId}`;
  const raw = [await graph(base, opts)];
  let url = `${base}/replies?$top=50`;
  for (let page = 0; url && page < PAGE_CAP; page++) {
    const { value, '@odata.nextLink': next } = await graph(url, opts);
    raw.push(...value);
    url = next;
  }
  hist.messages = [];
  merge(hist, raw);
  hist.complete = true;
}

async function history(conv, force = false) {
  const hist = await load(historyFile(conv), { messages: [] });
  if (force || Date.now() - (hist.checkedAt ?? 0) >= FRESH_MS) {
    await (conv.kind === 'chat' ? refreshChat : refreshThread)(conv, hist);
    hist.checkedAt = Date.now();
  }
  return hist;
}

export async function latest(conv, count) {
  const hist = await history(conv);
  for (let p = 0; hist.messages.length < count && !hist.complete && p < PAGE_CAP; p++) await extendChat(conv, hist);
  await save(historyFile(conv), hist);
  return { messages: hist.messages.slice(-count), older: hist.messages.length > count || !hist.complete };
}

export async function around(conv, id, before, after) {
  const hist = await history(conv);
  const index = () => hist.messages.findIndex(m => m.id === id);
  let pages = 0;
  while (index() < before && !hist.complete && pages++ < PAGE_CAP) await extendChat(conv, hist);
  await save(historyFile(conv), hist);
  const i = index();
  if (i < 0 && hist.complete) throw new Error(`message ${id} is not a text message of this conversation (deleted, a system event, or a wrong handle)`);
  if (i < 0) throw new Error(`message ${id} is older than the history loaded so far (back to ${hist.from}); call again to keep loading`);
  const start = Math.max(0, i - before);
  return {
    messages: hist.messages.slice(start, i + after + 1),
    older: start > 0 || !hist.complete,
    newer: i + after + 1 < hist.messages.length,
  };
}

// Messages newer than `iso`, re-fetching the newest page right now (used by chat mode).
export async function since(conv, iso) {
  const hist = await history(conv, true);
  await save(historyFile(conv), hist);
  return hist.messages.filter(m => time(m.at) > time(iso));
}

// The latest `count` posts of a channel, oldest first. Graph serves 50 per page, so follow the next links;
// `more` tells whether older posts exist that were not returned.
export async function channelPosts(channel, count) {
  if (count <= 0) return { posts: [], more: false };
  const opts = { scopes: CHANNEL_SCOPES };
  const posts = [];
  let url = `/teams/${channel.teamId}/channels/${enc(channel.channelId)}/messages?$top=${Math.min(count, 50)}`;
  for (let page = 0; url && posts.length < count && page < PAGE_CAP; page++) {
    const { value, '@odata.nextLink': next } = await graph(url, opts);
    posts.push(...value.map(normalize).filter(Boolean));
    url = next;
  }
  return { posts: posts.sort(byTime).slice(-count), more: !!url || posts.length > count };
}

// ---- Attachments: download SharePoint/OneDrive files & videos and inline hostedContents to local disk.

export function encodeShareUrl(url) {
  return `u!${Buffer.from(url, 'utf-8').toString('base64').replace(/=+$/, '').replace(/\//g, '_').replace(/\+/g, '-')}`;
}

export function safeFilename(name, fallback = 'attachment') {
  const base = (name ?? '').split(/[/\\]/).pop()?.replace(/[\x00-\x1f<>:"/\\|?*]/g, '_').replace(/^\.+/, '').trim() || fallback;
  if (base.length <= 120) return base;
  const ext = extname(base);
  const keep = ext && ext.length <= 16 ? ext : '';
  return base.slice(0, 120 - keep.length) + keep;
}

// Where `dest` of teams_download may point: a user-chosen folder, never anywhere else on disk.
export const downloadRoot = () => resolve(process.env.TEAMS_NAV_DOWNLOAD_DIR || join(homedir(), 'Downloads', 'TeamsNav'));

const allowExternalUrls = () => /^(1|true|yes)$/i.test(process.env.TEAMS_NAV_ALLOW_EXTERNAL_URLS ?? '');

// Attachments fetched over the network by one tool call (files already in the cache are free).
export function newDownloadBudget() {
  const limit = Number.parseInt(process.env.TEAMS_NAV_MAX_ATTACHMENTS, 10);
  const max = limit > 0 ? limit : 10;
  return { max, remaining: max };
}

const isInside = (root, path) => {
  const rel = relative(root, path);
  return rel === '' || (rel !== '..' && !rel.startsWith(`..${sep}`) && !isAbsolute(rel));
};

// Resolves `file` against the download root and rejects anything that ends up outside it, symlinks included.
async function confine(file) {
  const root = downloadRoot();
  const path = resolve(root, file);
  const outside = () => new Error(`dest must be inside the download folder ${root}`);
  if (!isInside(root, path)) throw outside();
  await mkdir(root, { recursive: true, mode: 0o700 });
  const realRoot = await realpath(root);
  let probe = path; // nearest existing ancestor: that is what the OS will actually follow
  for (;;) {
    try {
      if (!isInside(realRoot, await realpath(probe))) throw outside();
      return path;
    } catch (e) {
      if (e.code !== 'ENOENT' || dirname(probe) === probe) throw e;
      if (await lstat(probe).then(() => true, () => false)) throw outside(); // dangling symlink
      probe = dirname(probe);
    }
  }
}

const attachmentDir = (conv, messageId) => {
  const key = conv.key ?? `${conv.channelId ?? conv.id}|${messageId}`;
  return join(CACHE, 'attachments', createHash('sha1').update(`${key}|${messageId}`).digest('hex').slice(0, 16));
};

async function findCachedAttachment(dir, index, exactName) {
  try {
    if (exactName) {
      const p = join(dir, `${index}-${exactName}`);
      const s = await stat(p);
      if (s.isFile() && s.size > 0) return { path: p, size: s.size };
    }
    const prefix = `${index}-`;
    const match = (await readdir(dir)).find(f => f.startsWith(prefix) && !f.endsWith('.tmp'));
    if (match) {
      const p = join(dir, match);
      const s = await stat(p);
      if (s.isFile() && s.size > 0) return { path: p, size: s.size };
    }
  } catch {
    return null;
  }
  return null;
}

async function fetchMessage(conv, messageId) {
  let raw;
  if (conv.kind === 'chat') {
    raw = await graph(`/chats/${enc(conv.id)}/messages/${messageId}`);
  } else {
    const rootId = conv.rootId ?? messageId;
    const base = `/teams/${conv.teamId}/channels/${enc(conv.channelId)}/messages/${rootId}`;
    raw = await graph(messageId === rootId ? base : `${base}/replies/${messageId}`, { scopes: CHANNEL_SCOPES });
  }
  const normalized = normalize(raw);
  if (!normalized) throw new Error(`message ${messageId} is deleted or not a regular message`);
  return normalized;
}

async function resolveDest(dest, multi, defaultDir, index, filename) {
  if (!dest) return join(defaultDir, `${index}-${filename}`);
  const target = resolve(downloadRoot(), dest);
  const isDir = multi || dest.endsWith('/') || dest.endsWith(sep) || (await stat(target).catch(() => null))?.isDirectory();
  const file = await confine(isDir ? join(target, `${index}-${filename}`) : target);
  if (await lstat(file).then(() => true, () => false)) {
    throw new Error(`${file} already exists; not overwriting it (pick another dest)`);
  }
  return file;
}

async function downloadOne(conv, messageId, att, index, { dest, multi = false, budget = newDownloadBudget() } = {}) {
  const defaultDir = attachmentDir(conv, messageId);
  const initialName = safeFilename(att.name, `${att.kind}-${index}`);
  if (!dest) {
    const cached = await findCachedAttachment(defaultDir, index, extname(initialName) ? initialName : null);
    if (cached) {
      return { index, name: att.name, kind: att.kind, path: cached.path, size: cached.size, contentType: att.contentType ?? null, cached: true };
    }
  }

  if (dest) await resolveDest(dest, multi, defaultDir, index, initialName); // reject a bad dest before any download
  if (att.source === 'url' && !allowExternalUrls()) {
    throw new Error(`refusing to download from ${new URL(att.url).hostname}: only Microsoft Graph, SharePoint and OneDrive links are fetched`);
  }
  if (budget.remaining <= 0) {
    throw new Error(`not downloaded: limit of ${budget.max} attachments per call reached; use teams_download for the rest`);
  }
  budget.remaining--;
  const exclusive = !!dest;

  if (att.source === 'share') {
    const encoded = encodeShareUrl(att.url);
    const item = await graph(`/shares/${encoded}/driveItem`, { scopes: FILE_SCOPES });
    if (item.folder && !item.file) throw new Error(`"${item.name ?? att.name}" is a folder, not a file`);
    const finalName = safeFilename(item.name || att.name, `${att.kind}-${index}`);
    const file = await resolveDest(dest, multi, defaultDir, index, finalName);
    const dlUrl = item['@microsoft.graph.downloadUrl'];
    const res = dlUrl
      ? await graphDownload(dlUrl, file, { auth: false, exclusive })
      : await graphDownload(`/shares/${encoded}/driveItem/content`, file, { scopes: FILE_SCOPES, exclusive });
    return {
      index,
      name: item.name || att.name,
      kind: attachmentKind(item.name || att.name, item.file?.mimeType ?? res.contentType),
      path: res.path,
      size: res.size,
      contentType: item.file?.mimeType ?? res.contentType,
      cached: false,
    };
  }

  const pickDest = async (contentType) => {
    const ext = extname(initialName) ? '' : (MIME_EXT[contentType.toLowerCase()] ?? '');
    return resolveDest(dest, multi, defaultDir, index, initialName + ext);
  };

  if (att.source === 'hosted') {
    const scopes = att.url.includes('/teams/') ? CHANNEL_SCOPES : CHAT_SCOPES;
    const res = await graphDownload(att.url, (ct) => {
      const ext = extname(initialName) ? '' : (MIME_EXT[ct.toLowerCase()] ?? '');
      return resolveDest(dest, multi, defaultDir, index, initialName + ext);
    }, { scopes, auth: true, exclusive });
    return { index, name: att.name, kind: attachmentKind(res.path, res.contentType), path: res.path, size: res.size, contentType: res.contentType, cached: false };
  }

  const file = await pickDest(att.contentType ?? '');
  const res = await graphDownload(att.url, file, { auth: false, exclusive });
  return { index, name: att.name, kind: attachmentKind(att.name, res.contentType), path: res.path, size: res.size, contentType: res.contentType, cached: false };
}

export async function downloadMessageAttachments(conv, message, { index, dest, budget = newDownloadBudget() } = {}) {
  let msg = typeof message === 'string' ? null : message;
  const messageId = typeof message === 'string' ? message : message.id;
  if (!msg && conv.key) {
    const hist = await load(historyFile(conv), { messages: [] });
    msg = hist.messages.find(m => m.id === messageId) ?? null;
  }
  // Cache miss or legacy cache entry created before structured attachments were stored: fetch from Graph.
  if (!msg || msg.attachments === undefined) {
    msg = await fetchMessage(conv, messageId);
  }
  const list = msg.attachments ?? [];
  if (!list.length) return [];
  if (index !== undefined) {
    if (index < 1 || index > list.length) {
      throw new Error(`attachment #${index} does not exist (message ${messageId} has ${list.length} attachment${list.length === 1 ? '' : 's'})`);
    }
    return [await downloadOne(conv, messageId, list[index - 1], index, { dest, multi: false, budget })];
  }
  const multi = list.length > 1;
  const results = [];
  for (let i = 0; i < list.length; i++) {
    try {
      results.push(await downloadOne(conv, messageId, list[i], i + 1, { dest, multi, budget }));
    } catch (e) {
      results.push({ index: i + 1, name: list[i].name, kind: list[i].kind, error: e.message });
    }
  }
  return results;
}

// Graph only serves thread roots on the /chats route; for a reply, its 400 error names the root:
// "... retrieve replies via /chats(<channel>)/messages(<root>)/replies(<id>)".
async function threadRoot(channel, id) {
  const key = `${channel.channelId}|${id}`;
  if (!state.roots[key]) {
    let root = id;
    try {
      await graph(`/chats/${enc(channel.channelId)}/messages/${id}`, { scopes: CHANNEL_SCOPES });
    } catch (e) {
      const m = e.status === 400 && /\/messages\((\d+)\)\/replies\(/.exec(e.graphMessage ?? '');
      if (!m) throw e;
      root = m[1];
    }
    state.roots[key] = root;
  }
  return state.roots[key];
}

async function chatConversation(chatId) {
  await nameChats([chatId]);
  const meta = chatMeta(chatId);
  return { kind: 'chat', id: chatId, key: chatId, handle: meta.alias, title: `${meta.type ?? 'chat'} · ${meta.name}` };
}

// target: "C…" / "K…" handle, "<handle>/<messageId>", a raw Graph chat id, or a chat name.
export async function resolveTarget(target) {
  await getState();
  const m = /^(.*)\/(\d+)$/.exec(target.trim());
  const [part, messageId] = m ? [m[1], m[2]] : [target.trim(), null];
  let id = /^[CK][0-9a-z]{5,}$/.test(part) && state.aliases[part];
  if (!id && /^[CK][0-9a-z]{5,}$/.test(part)) {
    state = fresh(await load('state.json', {})); // the handle may come from another MCP process
    id = state.aliases[part];
  }
  let conv;
  if (id && part[0] === 'C') conv = await chatConversation(id);
  else if (id) {
    const channel = state.channels[id];
    if (!channel?.teamId || !GUID_RE.test(channel.teamId)) {
      if (!channel?.channelId) throw new Error(`invalid cached channel handle "${part}"`);
      conv = await chatConversation(channel.channelId);
    } else {
      await nameChannels([channel]);
      const base = { teamId: channel.teamId, channelId: channel.channelId, handle: channel.alias, title: `channel · ${channel.name}` };
      const rootId = messageId && (await threadRoot(channel, messageId));
      conv = rootId ? { ...base, kind: 'thread', rootId, key: `${channel.channelId}|${rootId}` } : { ...base, kind: 'channel' };
    }
  } else if (/^\d+:.+/.test(part)) conv = await chatConversation(part);
  else {
    const matches = await listChats({ query: part, limit: 10, type: 'all' });
    if (matches.length !== 1) {
      const list = matches.map(r => `${r.handle}  ${r.type}  ${r.name}`).join('\n');
      if (matches.length) throw new Error(`"${part}" matches ${matches.length} chats; use a handle:\n${list}`);
      const handleLike = /^[CK][0-9a-z]{5,}$/.test(part) ? `unknown handle "${part}" (handles come from teams_chats, teams_search or teams_read) and ` : '';
      throw new Error(`${handleLike}no chat is named like "${part}" among the 500 most recent chats; try teams_search`);
    }
    conv = await chatConversation(state.aliases[matches[0].handle]);
  }
  await persist();
  return { ...conv, messageId };
}

export async function send(conv, text) {
  if (conv.kind !== 'chat') throw new Error('sending is only supported in chats (C handles), not in channels');
  const html = text.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/\r?\n/g, '<br>');
  const sent = await graph(`/chats/${enc(conv.id)}/messages`, { method: 'POST', body: { body: { contentType: 'html', content: html } } });
  const hist = await load(historyFile(conv), null);
  if (hist) await save(historyFile(conv), { ...hist, checkedAt: 0 }); // next read re-fetches the newest messages
  return normalize(sent);
}

// ---- Search

function webUrlGroupId(webUrl) {
  if (!webUrl) return null;
  try {
    const g = new URL(webUrl).searchParams.get('groupId');
    return g && GUID_RE.test(g) ? g : null;
  } catch {
    return null;
  }
}

function searchPlace(r) {
  const ch = r.channelIdentity;
  const teamId = (ch?.teamId && GUID_RE.test(ch.teamId) ? ch.teamId : null) ?? webUrlGroupId(r.webUrl);
  if (ch?.channelId && teamId) return { place: channelMeta(teamId, ch.channelId), chatId: null };
  const chatId = r.chatId || ch?.channelId;
  if (chatId) return { place: chatMeta(chatId), chatId };
  return null;
}

function parseBound(value, endOfDay = false) {
  if (!value) return null;
  const iso = /^\d{4}-\d{2}-\d{2}$/.test(value) ? `${value}T${endOfDay ? '23:59:59.999' : '00:00:00.000'}Z` : value;
  const ms = Date.parse(iso);
  if (Number.isNaN(ms)) throw new Error(`invalid date "${value}" (use YYYY-MM-DD or ISO-8601)`);
  return { ms, kql: new Date(ms).toISOString().slice(0, 10) };
}

export async function search(query, limit, offset, { type = 'all', from, after, before } = {}) {
  await getState();
  const afterBound = parseBound(after, false);
  const beforeBound = parseBound(before, true);
  const extra = [];
  if (from) extra.push(`from:"${from.replace(/"/g, '')}"`);
  if (afterBound) extra.push(`sent>=${afterBound.kql}`);
  if (beforeBound) extra.push(`sent<=${beforeBound.kql}`);
  const queryString = extra.length ? `(${query}) ${extra.join(' ')}` : query;
  const fromLower = from?.toLowerCase();
  const scopes = await channelScopes();
  const pageSize = type === 'all' ? limit : Math.min(Math.max(limit * 2, 25), 50);
  const maxPages = type === 'all' ? 1 : 5;

  const hits = [];
  let cursor = offset;
  let total = 0;
  let more = false;

  for (let page = 0; page < maxPages && hits.length < limit; page++) {
    const res = await graph('/search/query', {
      method: 'POST',
      scopes,
      body: { requests: [{ entityTypes: ['chatMessage'], query: { queryString }, from: cursor, size: pageSize }] },
    });
    const box = res.value?.[0]?.hitsContainers?.[0] ?? {};
    const raw = box.hits ?? [];
    total = box.total ?? total;
    more = !!box.moreResultsAvailable;
    if (!raw.length) break;

    const batch = raw.map(({ resource: r, summary }) => {
      const loc = searchPlace(r);
      if (!loc) return null;
      return {
        place: loc.place,
        chatId: loc.chatId,
        id: r.id,
        at: r.createdDateTime,
        from: r.from?.emailAddress?.name ?? '?',
        fromAddress: r.from?.emailAddress?.address ?? '',
        text: htmlToText((summary ?? '').replace(/<ddd\/>/g, '…')),
      };
    }).filter(Boolean);

    if (type !== 'channel') await nameChats([...new Set(batch.filter(h => h.chatId).map(h => h.chatId))]);
    if (type === 'all' || type === 'channel') await nameChannels([...new Set(batch.filter(h => !h.chatId).map(h => h.place))]);

    let consumed = 0;
    for (const h of batch) {
      consumed++;
      if (type === 'chat' && !h.chatId) continue;
      if (type === 'channel' && h.chatId) continue;
      if ((type === '1:1' || type === 'group') && (!h.chatId || h.place.type !== type)) continue;
      if (fromLower && !h.from.toLowerCase().includes(fromLower) && !h.fromAddress.toLowerCase().includes(fromLower)) continue;
      const atMs = time(h.at);
      if (afterBound && atMs < afterBound.ms) continue;
      if (beforeBound && atMs > beforeBound.ms) continue;
      hits.push(h);
      if (hits.length >= limit) break;
    }
    cursor += consumed;
    if (consumed < raw.length) {
      more = true;
      break;
    }
    if (!more) break;
  }

  await persist();
  return { total, more, hits, nextOffset: cursor };
}
