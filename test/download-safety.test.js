import assert from 'node:assert/strict';
import { randomBytes } from 'node:crypto';
import { mkdir, mkdtemp, readFile, readdir, rm, symlink, writeFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { after, afterEach, before, describe, it } from 'node:test';

// Isolate CACHE from any real user session before importing graph.js / teams.js.
process.env.TENANT = `test-tenant-${randomBytes(6).toString('hex')}`;
process.env.CLIENT_ID = `test-client-${randomBytes(6).toString('hex')}`;

const { CACHE, CHANNEL_SCOPES, CHAT_SCOPES, FILE_SCOPES, graphDownload, save } = await import('../src/graph.js');
const { downloadMessageAttachments } = await import('../src/teams.js');

const realFetch = globalThis.fetch;
let calls = [];
let fetchHandler = () => {
  throw new Error('unexpected network call in test');
};

const bytes = (body, headers = {}) => new Response(Buffer.from(body), { headers });

const hosted = (n) => `https://graph.microsoft.com/v1.0/chats/19:abc/messages/1/hostedContents/h${n}/$value`;
const conv = { kind: 'chat', id: '19:safety', key: '19:safety', handle: 'Csafe1', title: '1:1 · Ana' };
const messageWith = (id, attachments) => ({ id, text: '', files: [], attachments });
const hostedAttachment = (n) => ({ id: `h${n}`, name: `image-${n}`, kind: 'image', source: 'hosted', url: hosted(n) });

describe('teams_download safety', () => {
  let root;
  let outside;

  before(async () => {
    globalThis.fetch = async (url, init) => {
      calls.push(String(url));
      return fetchHandler(String(url), init);
    };
    const far = Date.now() + 3600_000;
    await save('token.json', {
      refresh_token: 'mock-refresh-token',
      tokens: Object.fromEntries([CHAT_SCOPES, CHANNEL_SCOPES, FILE_SCOPES].map(s => [s.join(' '), { access_token: 'tok', expires_at: far }])),
    });
    root = await mkdtemp(join(tmpdir(), 'teams-nav-root-'));
    outside = await mkdtemp(join(tmpdir(), 'teams-nav-outside-'));
    process.env.TEAMS_NAV_DOWNLOAD_DIR = root;
  });

  afterEach(() => {
    calls = [];
    fetchHandler = () => bytes('PNGDATA', { 'content-type': 'image/png' });
    delete process.env.TEAMS_NAV_MAX_DOWNLOAD_MB;
    delete process.env.TEAMS_NAV_MAX_ATTACHMENTS;
    delete process.env.TEAMS_NAV_ALLOW_EXTERNAL_URLS;
  });

  after(async () => {
    globalThis.fetch = realFetch;
    await rm(CACHE, { recursive: true, force: true });
    await rm(root, { recursive: true, force: true });
    await rm(outside, { recursive: true, force: true });
  });

  const download = (id, attachments, opts) => downloadMessageAttachments(conv, messageWith(id, attachments), opts);

  it('refuses a dest outside the download root without touching the network', async () => {
    for (const dest of [join(outside, 'x.png'), '../escape.png', join(root, '..', 'escape.png')]) {
      await assert.rejects(download('10', [hostedAttachment(1)], { index: 1, dest }), /inside the download folder/);
    }
    assert.deepEqual(await readdir(outside), []);
    assert.deepEqual(await readdir(root), []);
  });

  it('resolves a relative dest inside the root and creates missing folders', async () => {
    const [res] = await download('11', [hostedAttachment(1)], { index: 1, dest: 'sub/dir/shot.png' });
    assert.equal(res.path, join(root, 'sub', 'dir', 'shot.png'));
    assert.deepEqual(await readFile(res.path), Buffer.from('PNGDATA'));
  });

  it('refuses a symlink (including a dangling symlink) inside the root that points outside', async () => {
    const link = join(root, 'link');
    await symlink(outside, link, 'junction');
    await assert.rejects(download('12', [hostedAttachment(1)], { index: 1, dest: 'link/stolen.png' }), /inside the download folder/);
    await assert.rejects(download('12', [hostedAttachment(1)], { index: 1, dest: link }), /inside the download folder/);

    const dangling = join(root, 'dangling');
    await symlink(join(outside, 'missing-dir'), dangling);
    await assert.rejects(download('12b', [hostedAttachment(1)], { index: 1, dest: 'dangling/sub/stolen.png' }), /inside the download folder/);
    assert.deepEqual(await readdir(outside), []);
  });

  it('never overwrites an existing file and fails before fetching', async () => {
    const target = join(root, 'keep.png');
    await writeFile(target, 'ORIGINAL');
    await assert.rejects(download('13', [hostedAttachment(1)], { index: 1, dest: 'keep.png' }), /already exists/);
    assert.equal(await readFile(target, 'utf-8'), 'ORIGINAL');
    assert.deepEqual(calls, []);
    assert.deepEqual((await readdir(root)).filter(f => f.endsWith('.tmp')), []);
  });

  it('rejects a download larger than the cap, by Content-Length and by streamed size, leaving no file', async () => {
    process.env.TEAMS_NAV_MAX_DOWNLOAD_MB = '0.001'; // ~1 KB
    const big = Buffer.alloc(5000, 1);
    const dir = join(root, 'big');
    await mkdir(dir);

    fetchHandler = () => bytes(big, { 'content-type': 'image/png', 'content-length': String(big.length) });
    await assert.rejects(graphDownload(hosted(1), join(dir, 'a.bin'), { exclusive: true }), /limit/);

    fetchHandler = () => new Response(new ReadableStream({
      start(controller) {
        controller.enqueue(big.subarray(0, 800));
        controller.enqueue(big.subarray(800));
        controller.close();
      },
    }), { headers: { 'content-type': 'image/png' } });
    await assert.rejects(graphDownload(hosted(1), join(dir, 'b.bin'), { exclusive: true }), /limit/);
    await assert.rejects(graphDownload(hosted(1), join(dir, 'c.bin')), /limit/);
    assert.deepEqual(await readdir(dir), []);
  });

  it('does not fetch attachment URLs outside Graph/SharePoint/OneDrive unless opted in', async () => {
    const external = { id: 'x1', name: 'evil.bin', kind: 'file', source: 'url', url: 'https://169.254.169.254/latest/meta-data' };
    const [res] = await download('14', [external]);
    assert.match(res.error, /refusing to download from 169\.254\.169\.254/);
    assert.deepEqual(calls, []);

    process.env.TEAMS_NAV_ALLOW_EXTERNAL_URLS = '1';
    const [ok] = await download('15', [external], { dest: 'external.bin' });
    assert.equal(ok.error, undefined);
    assert.deepEqual(calls, [external.url]);
  });

  it('caps how many attachments one call downloads, per tool call', async () => {
    process.env.TEAMS_NAV_MAX_ATTACHMENTS = '2';
    const results = await download('16', [1, 2, 3, 4].map(hostedAttachment));
    assert.deepEqual(results.map(r => !r.error), [true, true, false, false]);
    assert.match(results[2].error, /limit of 2 attachments per call/);
    assert.equal(calls.length, 2);
  });
});
