import assert from 'node:assert/strict';
import { randomBytes } from 'node:crypto';
import { mkdtemp, rm } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { after, before, describe, it } from 'node:test';
import { startServer } from '../test-support/harness.mjs';

// Same cache for this process and the spawned server; the fake Graph never validates tokens, but one must exist.
const env = { TENANT: `test-tenant-${randomBytes(6).toString('hex')}`, CLIENT_ID: `test-client-${randomBytes(6).toString('hex')}` };
Object.assign(process.env, env);
const { CACHE, CHAT_SCOPES, save } = await import('../src/graph.js');

const BOT = '🤖';

describe('chat mode stamping', () => {
  let dir;
  let server;
  let seen = 0;

  before(async () => {
    dir = await mkdtemp(join(tmpdir(), 'teams-nav-prefix-'));
    await save('token.json', { refresh_token: 'r', tokens: { [CHAT_SCOPES.join(' ')]: { access_token: 'tok', expires_at: Date.now() + 3600_000 } } });
    server = await startServer({ log: join(dir, 'requests.log'), env });
  });

  after(async () => {
    await server.close();
    await rm(CACHE, { recursive: true, force: true });
    await rm(dir, { recursive: true, force: true });
  });

  // Calls the tool and returns the texts it posted to the chat while doing so.
  const chatMode = async (chat, args) => {
    const res = await server.client.callTool({ name: 'teams_chat_mode', arguments: { chat, seconds: 5, ...args } });
    assert.notEqual(res.isError, true, res.content[0].text);
    const posted = (await server.requests()).filter(r => r.method === 'POST').slice(seen).map(r => r.body.body.content);
    seen += posted.length;
    return posted;
  };

  it('a reply without `belikehuman` keeps the session setting chosen at start', async () => {
    const chat = '19:human@thread.v2';
    assert.deepEqual(await chatMode(chat, { action: 'start', text: 'hi', belikehuman: true }), ['hi']);
    assert.deepEqual(await chatMode(chat, { action: 'reply', text: 'no prefix please' }), ['no prefix please']);
    assert.deepEqual(await chatMode(chat, { action: 'reply', text: 'explicit', belikehuman: false }), [`${BOT} explicit`]);
    assert.deepEqual(await chatMode(chat, { action: 'reply', text: 'back to the session setting' }), [`${BOT} back to the session setting`]);
  });

  it('a session started with the prefix keeps it, and stop without the flag follows the session', async () => {
    const chat = '19:bot@thread.v2';
    assert.deepEqual(await chatMode(chat, { action: 'start', text: 'hi' }), [`${BOT} hi`]);
    assert.deepEqual(await chatMode(chat, { action: 'reply', text: 'still stamped' }), [`${BOT} still stamped`]);
    assert.deepEqual(await chatMode(chat, { action: 'reply', text: 'now plain', belikehuman: true }), ['now plain']);
    assert.deepEqual(await chatMode(chat, { action: 'stop', text: 'bye' }), ['bye']);
  });
});
