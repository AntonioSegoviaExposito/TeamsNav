// Preloaded into a spawned server (`node --import`) to replace global fetch with a tiny fake of Microsoft Graph.
// FAKE_GRAPH_LOG: file that receives one JSON line per request. FAKE_GRAPH_INCOMING=none: chats never get new messages.
import { appendFileSync } from 'node:fs';

const ME = { id: 'me-id', displayName: 'Me' };
const OTHER = { id: 'other-id', displayName: 'Ana' };
let incoming = 0;

const json = (body, status = 200) => new Response(JSON.stringify(body), { status, headers: { 'content-type': 'application/json' } });
const message = (id, at, from, text) => ({
  id: String(id),
  messageType: 'message',
  createdDateTime: at,
  from: { user: { id: from.id, displayName: from.displayName } },
  body: { contentType: 'text', content: text },
});

globalThis.fetch = async (input, init = {}) => {
  const url = new URL(String(input));
  const method = init.method ?? 'GET';
  const path = decodeURIComponent(url.pathname).replace(/^\/v1\.0/, '');
  const body = typeof init.body === 'string' ? JSON.parse(init.body) : init.body ? String(init.body) : undefined;
  if (process.env.FAKE_GRAPH_LOG) appendFileSync(process.env.FAKE_GRAPH_LOG, `${JSON.stringify({ method, path, body })}\n`);

  if (path === '/me') return json(ME);
  if (/^\/chats\/[^/]+$/.test(path)) {
    return json({ id: path.split('/')[2], chatType: 'oneOnOne', topic: null, members: [{ userId: ME.id, displayName: ME.displayName }, { userId: OTHER.id, displayName: OTHER.displayName }] });
  }
  if (/^\/chats\/[^/]+\/messages$/.test(path)) {
    if (method === 'POST') return json(message(Date.now(), new Date().toISOString(), ME, body.body.content));
    if (process.env.FAKE_GRAPH_INCOMING === 'none') return json({ value: [] });
    // Each poll sees one new message from the other person, later than any cursor the server could hold.
    const at = new Date(Date.now() + 3600_000 + ++incoming * 1000).toISOString();
    return json({ value: [message(1_000_000 + incoming, at, OTHER, 'hello')] });
  }
  return json({ error: { message: `fake graph: no route for ${method} ${path}` } }, 404);
};
