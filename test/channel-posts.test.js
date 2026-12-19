import assert from 'node:assert/strict';
import { randomBytes } from 'node:crypto';
import { rm } from 'node:fs/promises';
import { after, before, describe, it } from 'node:test';

// Isolate CACHE from any real user session before importing graph.js / teams.js.
process.env.TENANT = `test-tenant-${randomBytes(6).toString('hex')}`;
process.env.CLIENT_ID = `test-client-${randomBytes(6).toString('hex')}`;

const { CACHE, CHANNEL_SCOPES, save } = await import('../src/graph.js');
const { channelPosts } = await import('../src/teams.js');

const realFetch = globalThis.fetch;
const channel = { teamId: 't1', channelId: 'c1' };
const BASE = 'https://graph.microsoft.com/v1.0/teams/t1/channels/c1/messages';
let urls = [];

// Message n was posted n minutes after 2026-10-05T09:00Z.
const post = (n, messageType = 'message') => ({
  id: String(1000 + n),
  messageType,
  createdDateTime: new Date(Date.UTC(2026, 9, 5, 9, n)).toISOString(),
  from: { user: { id: 'u1', displayName: 'Ana' } },
  body: { contentType: 'text', content: `post ${n}` },
});

// Graph lists channel messages newest first, 50 per page. `total` posts exist; `kinds` overrides the type of a post.
function fakeChannel(total, kinds = {}) {
  return (url) => {
    urls.push(url);
    const start = new URL(url).searchParams.get('skip') ? Number(new URL(url).searchParams.get('skip')) : 0;
    const ids = Array.from({ length: Math.min(50, total - start) }, (_, i) => total - start - i);
    const next = start + 50 < total ? `${BASE}?$top=50&skip=${start + 50}` : undefined;
    return new Response(JSON.stringify({ value: ids.map(n => post(n, kinds[n])), ...(next && { '@odata.nextLink': next }) }), { headers: { 'content-type': 'application/json' } });
  };
}

describe('channelPosts', () => {
  before(async () => {
    await save('token.json', { refresh_token: 'r', tokens: { [CHANNEL_SCOPES.join(' ')]: { access_token: 'tok', expires_at: Date.now() + 3600_000 } } });
  });

  after(async () => {
    globalThis.fetch = realFetch;
    await rm(CACHE, { recursive: true, force: true });
  });

  const run = async (handler, count) => {
    urls = [];
    globalThis.fetch = async (url) => handler(String(url));
    return channelPosts(channel, count);
  };

  it('follows the next links past the 50-post page size and returns the newest posts oldest first', async () => {
    const { posts, more } = await run(fakeChannel(130), 100);
    assert.equal(posts.length, 100);
    assert.equal(posts[0].text, 'post 31');
    assert.equal(posts.at(-1).text, 'post 130');
    assert.equal(more, true);
    assert.equal(urls.length, 2);
  });

  it('stays on one request when the first page is enough, and still reports older posts', async () => {
    const { posts, more } = await run(fakeChannel(130), 20);
    assert.equal(posts.length, 20);
    assert.equal(more, true);
    assert.equal(urls.length, 1);
    assert.match(urls[0], /\$top=20/);
  });

  it('reports no older posts when the channel has no more', async () => {
    const { posts, more } = await run(fakeChannel(30), 40);
    assert.equal(posts.length, 30);
    assert.equal(more, false);
  });

  it('asks for further pages when system events take up the first one', async () => {
    const events = Object.fromEntries(Array.from({ length: 40 }, (_, i) => [60 - i, 'systemEventMessage'])); // posts 21..60
    const { posts, more } = await run(fakeChannel(60, events), 30);
    assert.equal(posts.length, 20); // only posts 1..20 are real messages
    assert.equal(urls.length, 2);
    assert.equal(more, false);
  });

  it('returns empty without network calls when count is 0', async () => {
    const { posts, more } = await run(fakeChannel(10), 0);
    assert.deepEqual(posts, []);
    assert.equal(more, false);
    assert.equal(urls.length, 0);
  });
});
