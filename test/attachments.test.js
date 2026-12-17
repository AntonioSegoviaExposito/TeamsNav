import assert from 'node:assert/strict';
import { randomBytes } from 'node:crypto';
import { mkdtemp, readFile, rm } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { basename, join } from 'node:path';
import { after, before, describe, it } from 'node:test';

// Isolate CACHE from any real user session before importing graph.js / teams.js.
process.env.TENANT = `test-tenant-${randomBytes(6).toString('hex')}`;
process.env.CLIENT_ID = `test-client-${randomBytes(6).toString('hex')}`;

const { CACHE, CHANNEL_SCOPES, CHAT_SCOPES, FILE_SCOPES, accessToken, forgetToken, graphDownload, save } = await import('../src/graph.js');
const { downloadMessageAttachments, encodeShareUrl, normalize, safeFilename } = await import('../src/teams.js');

const realFetch = globalThis.fetch;
let fetchHandler = () => {
  throw new Error('unexpected network call in test');
};

function makeResponse(body, { status = 200, headers = {} } = {}) {
  const buf = Buffer.isBuffer(body) ? body : typeof body === 'string' ? Buffer.from(body) : Buffer.from(JSON.stringify(body));
  const merged = typeof body === 'object' && !Buffer.isBuffer(body) ? { 'content-type': 'application/json', ...headers } : headers;
  return new Response(buf, { status, headers: merged });
}

async function seedTokens(extraTokens = {}) {
  const far = Date.now() + 3600_000;
  await save('token.json', {
    refresh_token: 'mock-refresh-token',
    tokens: {
      [CHAT_SCOPES.join(' ')]: { access_token: 'chat-tok', expires_at: far },
      [CHANNEL_SCOPES.join(' ')]: { access_token: 'chan-tok', expires_at: far },
      [FILE_SCOPES.join(' ')]: { access_token: 'file-tok', expires_at: far },
      ...extraTokens,
    },
  });
}

describe('TeamsNav attachments', () => {
  let workDir;

  before(async () => {
    globalThis.fetch = async (url, init) => fetchHandler(String(url), init);
    workDir = await mkdtemp(join(tmpdir(), 'teams-nav-test-'));
    process.env.TEAMS_NAV_DOWNLOAD_DIR = workDir; // custom `dest` values must live inside the download root
    await seedTokens();
  });

  after(async () => {
    globalThis.fetch = realFetch;
    await rm(CACHE, { recursive: true, force: true });
    await rm(workDir, { recursive: true, force: true });
  });

  it('encodeShareUrl produces unpadded base64url with u! prefix', () => {
    const url = 'https://contoso.sharepoint.com/sites/eng/Shared Documents/demo+1/video.mp4?a=1&b=2';
    const encoded = encodeShareUrl(url);
    assert.ok(encoded.startsWith('u!'));
    assert.ok(!encoded.includes('='));
    assert.ok(!encoded.includes('+'));
    assert.ok(!encoded.includes('/'));
    const b64 = encoded.slice(2).replace(/-/g, '+').replace(/_/g, '/');
    assert.equal(Buffer.from(b64, 'base64').toString('utf-8'), url);
  });

  it('safeFilename strips traversal, unsafe characters, and bounds length', () => {
    assert.equal(safeFilename('../../etc/passwd'), 'passwd');
    assert.equal(safeFilename('C:\\Users\\demo\\clip:1?.mp4'), 'clip_1_.mp4');
    assert.equal(safeFilename('...hidden.pdf'), 'hidden.pdf');
    assert.equal(safeFilename(''), 'attachment');
    const longName = `${'a'.repeat(200)}.mp4`;
    const safe = safeFilename(longName);
    assert.equal(safe.length, 120);
    assert.ok(safe.endsWith('.mp4'));
  });

  it('normalize extracts reference files/videos, inline hostedContents, and ignores emojis', () => {
    const msg = normalize({
      id: '1001',
      messageType: 'message',
      createdDateTime: '2026-10-05T09:31:00Z',
      from: { user: { id: 'u1', displayName: 'Ana' } },
      body: {
        contentType: 'html',
        content: [
          '<p>Check this out</p>',
          '<img alt="🙂" src="https://statics.teams.cdn.office.net/evergreen-assets/personal-expressions/v2/assets/emoticons/smile/default/20_f.png">',
          '<img src="https://graph.microsoft.com/v1.0/chats/19:abc/messages/1001/hostedContents/img1/$value?foo=1&amp;bar=2">',
          '<img src="https://graph.microsoft.com/v1.0/chats/19:abc/messages/1001/hostedContents/img1/$value?foo=1&amp;bar=2">',
          '<video itemtype="http://schema.skype.com/AMSVideo" src="https://graph.microsoft.com/v1.0/chats/19:abc/messages/1001/hostedContents/vid1/$value"></video>',
        ].join(''),
      },
      attachments: [
        {
          id: 'att-vid',
          contentType: 'reference',
          name: 'demo.mp4',
          contentUrl: 'https://contoso-my.sharepoint.com/personal/ana/Documents/demo.mp4',
        },
        {
          id: 'att-pdf',
          contentType: 'reference',
          name: 'spec.pdf',
          contentUrl: 'https://contoso-my.sharepoint.com/personal/ana/Documents/spec.pdf',
        },
        {
          id: 'att-broken',
          contentType: 'reference',
          name: 'missing.docx',
          contentUrl: null,
        },
        {
          id: 'att-null-ct',
          contentType: null,
          name: 'mystery',
        },
      ],
    });

    assert.equal(msg.attachments.length, 4);
    assert.deepEqual(msg.attachments[0], {
      id: 'att-vid',
      name: 'demo.mp4',
      kind: 'video',
      source: 'share',
      url: 'https://contoso-my.sharepoint.com/personal/ana/Documents/demo.mp4',
    });
    assert.equal(msg.attachments[1].kind, 'file');
    assert.equal(msg.attachments[1].source, 'share');
    assert.equal(msg.attachments[2].kind, 'image');
    assert.equal(msg.attachments[2].source, 'hosted');
    assert.equal(msg.attachments[2].url, 'https://graph.microsoft.com/v1.0/chats/19:abc/messages/1001/hostedContents/img1/$value?foo=1&bar=2');
    assert.equal(msg.attachments[3].kind, 'video');
    assert.equal(msg.attachments[3].source, 'hosted');
    assert.deepEqual(msg.files, ['file: missing.docx', 'mystery']);
  });

  it('normalize keeps attachment-only messages with empty body', () => {
    const msg = normalize({
      id: '1002',
      messageType: 'message',
      createdDateTime: '2026-10-05T09:32:00Z',
      from: { user: { id: 'u1', displayName: 'Ana' } },
      body: { contentType: 'html', content: '<attachment id="a1"></attachment>' },
      attachments: [
        { id: 'a1', contentType: 'reference', name: 'clip.mov', contentUrl: 'https://contoso.sharepoint.com/clip.mov' },
      ],
    });
    assert.ok(msg);
    assert.equal(msg.text, '');
    assert.equal(msg.attachments.length, 1);
    assert.equal(msg.attachments[0].kind, 'video');
  });

  it('downloads SharePoint reference video via /shares/driveItem + downloadUrl and caches it', async () => {
    const videoBytes = Buffer.from('FAKE_MP4_VIDEO_PAYLOAD');
    const shareUrl = 'https://contoso-my.sharepoint.com/personal/ana/Documents/demo.mp4';
    const expectedShare = encodeShareUrl(shareUrl);
    const calls = [];

    fetchHandler = (url, init) => {
      calls.push({ url, auth: init?.headers?.Authorization });
      if (url === `https://graph.microsoft.com/v1.0/shares/${expectedShare}/driveItem`) {
        assert.equal(init?.headers?.Authorization, 'Bearer file-tok');
        return makeResponse({
          name: 'demo.mp4',
          size: videoBytes.length,
          file: { mimeType: 'video/mp4' },
          '@microsoft.graph.downloadUrl': 'https://download.sharepoint.test/preauth/demo.mp4',
        });
      }
      if (url === 'https://download.sharepoint.test/preauth/demo.mp4') {
        assert.equal(init?.headers?.Authorization, undefined, 'must not send Graph Bearer token to preauth downloadUrl');
        return makeResponse(videoBytes, { headers: { 'content-type': 'video/mp4' } });
      }
      throw new Error(`unexpected URL: ${url}`);
    };

    const conv = { kind: 'chat', id: '19:chat1', key: '19:chat1', handle: 'Cabc12', title: '1:1 · Ana' };
    const msg = {
      id: '2001',
      text: 'video',
      files: [],
      attachments: [{ id: 'a1', name: 'demo.mp4', kind: 'video', source: 'share', url: shareUrl }],
    };

    const first = await downloadMessageAttachments(conv, msg);
    assert.equal(first.length, 1);
    assert.equal(first[0].kind, 'video');
    assert.equal(first[0].contentType, 'video/mp4');
    assert.equal(first[0].size, videoBytes.length);
    assert.equal(first[0].cached, false);
    assert.deepEqual(await readFile(first[0].path), videoBytes);
    assert.equal(calls.length, 2);

    // Second call hits disk cache with zero network requests.
    const second = await downloadMessageAttachments(conv, msg);
    assert.equal(second[0].cached, true);
    assert.equal(second[0].path, first[0].path);
    assert.equal(calls.length, 2);
  });

  it('falls back to /driveItem/content and rejects shared folders', async () => {
    const pdfBytes = Buffer.from('%PDF-1.7 mock');
    const fileUrl = 'https://contoso.sharepoint.com/sites/eng/doc.pdf';
    const folderUrl = 'https://contoso.sharepoint.com/sites/eng/Specs';

    fetchHandler = (url) => {
      if (url.endsWith(`/shares/${encodeShareUrl(fileUrl)}/driveItem`)) {
        return makeResponse({ name: 'doc.pdf', file: { mimeType: 'application/pdf' } });
      }
      if (url.endsWith(`/shares/${encodeShareUrl(fileUrl)}/driveItem/content`)) {
        return makeResponse(pdfBytes, { headers: { 'content-type': 'application/pdf' } });
      }
      if (url.endsWith(`/shares/${encodeShareUrl(folderUrl)}/driveItem`)) {
        return makeResponse({ name: 'Specs', folder: { childCount: 4 } });
      }
      throw new Error(`unexpected URL: ${url}`);
    };

    const conv = { kind: 'chat', id: '19:chat2', key: '19:chat2', handle: 'Cabc13', title: '1:1 · Bob' };
    const msg = {
      id: '2002',
      text: '',
      files: [],
      attachments: [
        { id: 'a1', name: 'doc.pdf', kind: 'file', source: 'share', url: fileUrl },
        { id: 'a2', name: 'Specs', kind: 'file', source: 'share', url: folderUrl },
      ],
    };

    const res = await downloadMessageAttachments(conv, msg);
    assert.equal(res.length, 2);
    assert.equal(res[0].error, undefined);
    assert.deepEqual(await readFile(res[0].path), pdfBytes);
    assert.match(res[1].error, /is a folder, not a file/);
  });

  it('downloads inline hostedContents with Content-Type extension and supports custom dest dir & file', async () => {
    const imgBytes = Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a]);
    const hostedUrl = 'https://graph.microsoft.com/v1.0/teams/t1/channels/c1/messages/3001/hostedContents/h1/$value';

    fetchHandler = (url, init) => {
      assert.equal(url, hostedUrl);
      assert.equal(init?.headers?.Authorization, 'Bearer chan-tok');
      return makeResponse(imgBytes, { headers: { 'content-type': 'image/jpeg; charset=binary' } });
    };

    const conv = { kind: 'thread', teamId: 't1', channelId: 'c1', rootId: '3001', key: 'c1|3001', handle: 'Kabc12', title: 'channel · Eng' };
    const msg = {
      id: '3001',
      text: '[image]',
      files: [],
      attachments: [{ id: 'hosted-1', name: 'image-1', kind: 'image', source: 'hosted', url: hostedUrl }],
    };

    // Custom existing directory (without trailing slash)
    const dirRes = await downloadMessageAttachments(conv, msg, { index: 1, dest: workDir });
    assert.equal(basename(dirRes[0].path), '1-image-1.jpg');
    assert.deepEqual(await readFile(dirRes[0].path), imgBytes);

    // Custom exact file path
    const exactFile = join(workDir, 'custom-shot.jpg');
    const fileRes = await downloadMessageAttachments(conv, msg, { index: 1, dest: exactFile });
    assert.equal(fileRes[0].path, exactFile);
    assert.deepEqual(await readFile(exactFile), imgBytes);
  });

  it('refetches legacy cached messages without .attachments and validates index bounds', async () => {
    const clipBytes = Buffer.from('CLIP_BYTES');
    const shareUrl = 'https://contoso.sharepoint.com/clip.mp4';

    fetchHandler = (url) => {
      if (url === 'https://graph.microsoft.com/v1.0/chats/19%3Alegacy/messages/4001') {
        return makeResponse({
          id: '4001',
          messageType: 'message',
          createdDateTime: '2026-10-05T10:00:00Z',
          from: { user: { id: 'u1', displayName: 'Ana' } },
          body: { contentType: 'text', content: 'legacy' },
          attachments: [{ id: 'x1', contentType: 'reference', name: 'clip.mp4', contentUrl: shareUrl }],
        });
      }
      if (url.endsWith(`/shares/${encodeShareUrl(shareUrl)}/driveItem`)) {
        return makeResponse({
          name: 'clip.mp4',
          file: { mimeType: 'video/mp4' },
          '@microsoft.graph.downloadUrl': 'https://dl.test/clip.mp4',
        });
      }
      if (url === 'https://dl.test/clip.mp4') {
        return makeResponse(clipBytes, { headers: { 'content-type': 'video/mp4' } });
      }
      throw new Error(`unexpected URL: ${url}`);
    };

    const conv = { kind: 'chat', id: '19:legacy', key: '19:legacy', handle: 'Cleg01', title: '1:1 · Ana' };
    // Legacy message object: has `files` but `attachments` is undefined.
    const legacyMsg = { id: '4001', text: 'legacy', files: ['file: clip.mp4'] };

    const res = await downloadMessageAttachments(conv, legacyMsg, { index: 1 });
    assert.equal(res[0].name, 'clip.mp4');
    assert.deepEqual(await readFile(res[0].path), clipBytes);

    await assert.rejects(
      () => downloadMessageAttachments(conv, legacyMsg, { index: 5 }),
      /attachment #5 does not exist/,
    );
  });

  it('graphDownload retries on 429 and refreshes token on 401', async () => {
    let attempts = 0;
    const payload = Buffer.from('RETRIED_OK');
    const dest = join(workDir, 'retried.bin');

    fetchHandler = (url, init) => {
      if (url.includes('/oauth2/v2.0/token')) {
        return makeResponse({ access_token: 'fresh-chat-tok', expires_in: 3600 });
      }
      attempts++;
      if (attempts === 1) return makeResponse({}, { status: 429, headers: { 'retry-after': '0' } });
      if (attempts === 2) return makeResponse({ error: { message: 'expired' } }, { status: 401 });
      assert.equal(init?.headers?.Authorization, 'Bearer fresh-chat-tok');
      return makeResponse(payload, { headers: { 'content-type': 'application/octet-stream' } });
    };

    const res = await graphDownload('/chats/19:x/messages/1/hostedContents/h/$value', dest, { scopes: CHAT_SCOPES });
    assert.equal(attempts, 3);
    assert.equal(res.size, payload.length);
    assert.deepEqual(await readFile(dest), payload);
  });

  it('prompts interactive device-code consent when FILE_SCOPES refresh returns AADSTS65001', async () => {
    forgetToken(FILE_SCOPES, 'file-tok');
    const far = Date.now() + 3600_000;
    await save('token.json', {
      refresh_token: 'mock-refresh-token',
      tokens: { [CHAT_SCOPES.join(' ')]: { access_token: 'chat-tok-2', expires_at: far } },
    });

    let requestedScope = '';
    fetchHandler = (url, init) => {
      if (url.includes('/oauth2/v2.0/token')) {
        return makeResponse({ error: 'invalid_grant', error_description: 'AADSTS65001: The user or administrator has not consented.' });
      }
      if (url.includes('/oauth2/v2.0/devicecode')) {
        requestedScope = String(init?.body ?? '');
        return makeResponse({ device_code: 'dc-1', expires_in: 0, interval: 1, message: 'Open https://microsoft.com/devicelogin and enter ABCD-1234' });
      }
      throw new Error(`unexpected URL: ${url}`);
    };

    await assert.rejects(
      () => accessToken(FILE_SCOPES),
      (e) => e.code === 'signin' && /ABCD-1234/.test(e.message),
    );
    assert.match(decodeURIComponent(requestedScope), /Files\.Read\.All/);
  });
});
