import { after, afterEach, before, beforeEach, describe, it, mock } from 'node:test';
import assert from 'node:assert/strict';
import { createServer, type IncomingMessage, type Server, type ServerResponse } from 'node:http';
import type { AddressInfo } from 'node:net';
import { ProtocolErrorCode } from '@modelcontextprotocol/server';
import { WebDAVFilesClient } from './webdav-files-client.js';
import { HIDDEN_PATH_MESSAGE, HiddenPathError, parseHiddenPaths } from './webdav-paths.js';
import { handleFileTool, TEXT_MAX_BYTES } from './tools/files.js';
import { compileGlob, classifyFile, decodeText, looksLikeText } from './file-content.js';
import type { ToolContext } from './tools/context.js';
import { server as mcpServer } from './index.js';

// ---------- an in-process WebDAV server (Fastmail-like: case-insensitive) ----------

interface Node {
  type: 'file' | 'directory';
  body?: Buffer;
  contentType?: string;
}

const PNG_1PX = Buffer.from(
  '89504e470d0a1a0a0000000d4948445200000001000000010806000000' +
  '1f15c4890000000d49444154789c6360000002000154a24f5d0000000049454e44ae426082',
  'hex',
);

function buildTree(): Map<string, { name: string[]; node: Node }> {
  const tree = new Map<string, { name: string[]; node: Node }>();
  const add = (path: string, node: Node) => tree.set(path.toLowerCase(), { name: path === '' ? [] : path.split('/'), node });
  const dir = (path: string) => add(path, { type: 'directory' });
  const file = (path: string, body: Uint8Array | string, contentType: string) =>
    add(path, { type: 'file', body: typeof body === 'string' ? Buffer.from(body) : Buffer.from(body), contentType });

  dir('');
  dir('Documents');
  file('Documents/notes.txt', 'hello world', 'text/plain; charset=utf-8');
  file('Documents/latin1.txt', Buffer.from([0x63, 0x61, 0x66, 0xe9]), 'text/plain; charset=iso-8859-1');
  file('Documents/big.txt', Buffer.alloc(TEXT_MAX_BYTES + 10, 0x61), 'text/plain');
  file('Documents/photo.png', PNG_1PX, 'image/png');
  file('Documents/huge.png', Buffer.alloc(5 * 1024 * 1024, 1), 'image/png');
  file('Documents/report.pdf', '%PDF-1.7 not really', 'application/pdf');
  file('Documents/mystery.dat', 'plain text inside', 'application/octet-stream');
  file('Documents/blob.bin', Buffer.from([0x00, 0x01, 0x02, 0xff]), 'application/octet-stream');
  file('Documents/a & b.txt', 'ampersand', 'text/plain');
  file('Documents/README.md', '# Title', 'text/markdown');
  dir('ObsidianVault');
  file('ObsidianVault/note.md', 'vault note', 'text/markdown');
  dir('ObsidianVault/sub');
  file('ObsidianVault/sub/deep.md', 'deep vault note', 'text/markdown');
  dir('ObsidianVault2');
  file('ObsidianVault2/visible.md', 'not the vault', 'text/markdown');
  dir('Archive');
  dir('Archive/Private');
  file('Archive/Private/secret.txt', 'secret', 'text/plain');
  dir('Archive/Public');
  file('Archive/Public/ok.txt', 'ok', 'text/plain');
  const deep = ['Projects', 'a', 'b', 'c', 'd', 'e', 'f', 'g', 'h', 'i', 'j'];
  for (let i = 1; i <= deep.length; i++) dir(deep.slice(0, i).join('/'));
  file(`${deep.join('/')}/bottom.md`, 'bottom', 'text/markdown');
  return tree;
}

const xmlEscape = (s: string) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');

class FakeDav {
  server!: Server;
  base = '';
  tree = buildTree();
  /** Every request as "METHOD path" with the decoded, lower-cased path. */
  log: string[] = [];
  delayMs = 0;
  readonly auth = `Basic ${Buffer.from('user@example.com:pw-example').toString('base64')}`;

  async start() {
    this.server = createServer((req, res) => { void this.handle(req, res); });
    await new Promise<void>((resolve) => this.server.listen(0, '127.0.0.1', resolve));
    this.base = `http://127.0.0.1:${(this.server.address() as AddressInfo).port}/dav/`;
  }

  stop() {
    return new Promise<void>((resolve) => this.server.close(() => resolve()));
  }

  client(hidden = 'obsidianvault, Archive/Private') {
    return new WebDAVFilesClient({ baseUrl: this.base, username: 'user@example.com', password: 'pw-example', hiddenPaths: parseHiddenPaths(hidden) });
  }

  requestedUnder(prefix: string): string[] {
    return this.log.filter((line) => {
      const path = line.slice(line.indexOf(' ') + 1);
      return path === prefix.toLowerCase() || path.startsWith(`${prefix.toLowerCase()}/`);
    });
  }

  private href(name: string[], node: Node) {
    const path = `/dav/${name.map(encodeURIComponent).join('/')}`;
    return node.type === 'directory' && name.length ? `${path}/` : path;
  }

  private propXml(name: string[], node: Node) {
    const isDir = node.type === 'directory';
    return `<d:response><d:href>${xmlEscape(this.href(name, node))}</d:href><d:propstat><d:prop>`
      + (isDir ? '<d:resourcetype><d:collection/></d:resourcetype>' : '<d:resourcetype/>')
      + (isDir ? '<d:getcontentlength>999999</d:getcontentlength>' : `<d:getcontentlength>${node.body!.length}</d:getcontentlength>`)
      + '<d:getlastmodified>Thu, 01 Jan 2026 12:00:00 GMT</d:getlastmodified>'
      + `<d:getetag>"etag-${xmlEscape(name.join('-'))}"</d:getetag>`
      + (isDir ? '' : `<d:getcontenttype>${xmlEscape(node.contentType!)}</d:getcontenttype>`)
      + '</d:prop><d:status>HTTP/1.1 200 OK</d:status></d:propstat></d:response>';
  }

  private async handle(req: IncomingMessage, res: ServerResponse) {
    for await (const _ of req) { /* drain the body */ }
    const url = new URL(req.url ?? '/', 'http://x');
    if (!url.pathname.startsWith('/dav/')) {
      res.writeHead(404).end();
      return;
    }
    const segments = url.pathname.slice('/dav/'.length).split('/').filter(Boolean).map(decodeURIComponent);
    const key = segments.join('/').toLowerCase();
    this.log.push(`${req.method} ${key}`);
    if (this.delayMs) await new Promise((r) => setTimeout(r, this.delayMs));
    if (req.headers.authorization !== this.auth) {
      res.writeHead(401).end();
      return;
    }
    const found = this.tree.get(key);
    if (!found) {
      res.writeHead(404).end();
      return;
    }
    if (req.method === 'GET') {
      if (found.node.type === 'directory') {
        res.writeHead(405).end();
        return;
      }
      res.writeHead(200, { 'content-type': found.node.contentType!, 'content-length': found.node.body!.length });
      res.end(found.node.body);
      return;
    }
    if (req.method === 'PROPFIND') {
      if (found.node.type === 'directory' && segments.length && !url.pathname.endsWith('/')) {
        res.writeHead(301, { location: `${url.pathname}/` }).end();
        return;
      }
      const parts = [this.propXml(found.name, found.node)];
      if (req.headers.depth === '1' && found.node.type === 'directory') {
        for (const { name, node } of this.tree.values()) {
          if (name.length === found.name.length + 1 && name.slice(0, -1).join('/').toLowerCase() === key) {
            parts.push(this.propXml(name, node));
          }
        }
      }
      const xml = `<?xml version="1.0" encoding="utf-8"?><d:multistatus xmlns:d="DAV:">${parts.join('')}</d:multistatus>`;
      res.writeHead(207, { 'content-type': 'application/xml; charset=utf-8' });
      res.end(xml);
      return;
    }
    res.writeHead(405).end();
  }
}

function contextFor(client: WebDAVFilesClient | null): ToolContext {
  return {
    serverVersion: 'test',
    getJmapClient: () => { throw new Error('JMAP must not be used by file tools'); },
    getContactsClient: () => { throw new Error('JMAP must not be used by file tools'); },
    getCalDAVClient: () => null,
    getWebDAVClient: () => client,
  };
}

async function callTool(client: WebDAVFilesClient, name: string, args: Record<string, unknown>) {
  const result = await handleFileTool(name, args, contextFor(client));
  assert.ok(result, `${name} returned null`);
  return result;
}

async function callJson(client: WebDAVFilesClient, name: string, args: Record<string, unknown>) {
  const result = await callTool(client, name, args);
  const first = result.content[0];
  assert.equal(first.type, 'text');
  return JSON.parse((first as { text: string }).text);
}

const isHidden = (e: any) => e instanceof HiddenPathError && e.message === HIDDEN_PATH_MESSAGE;

describe('file tools against a WebDAV server', () => {
  const dav = new FakeDav();
  let client: WebDAVFilesClient;
  before(() => dav.start());
  after(() => dav.stop());
  beforeEach(() => {
    dav.log = [];
    dav.delayMs = 0;
    client = dav.client();
  });

  describe('list_files', () => {
    it('lists the base, omitting a hidden folder (configured in another case)', async () => {
      const result = await callJson(client, 'list_files', {});
      const names = result.entries.map((e: any) => e.name);
      assert.deepEqual(names, ['Archive', 'Documents', 'ObsidianVault2', 'Projects']);
      assert.equal(result.total, 4);
      assert.equal(result.truncated, false);
      assert.deepEqual(dav.requestedUnder('obsidianvault'), []);
    });

    it('lists the parent of a nested hidden path without it', async () => {
      const result = await callJson(client, 'list_files', { path: 'Archive' });
      assert.deepEqual(result.entries.map((e: any) => e.path), ['Archive/Public']);
    });

    it('reports file metadata, and no size or etag for directories', async () => {
      const result = await callJson(client, 'list_files', { path: '/Documents/' });
      const notes = result.entries.find((e: any) => e.name === 'notes.txt');
      assert.deepEqual(notes, {
        name: 'notes.txt',
        path: 'Documents/notes.txt',
        type: 'file',
        size: 11,
        modified: '2026-01-01T12:00:00.000Z',
        etag: '"etag-Documents-notes.txt"',
        contentType: 'text/plain; charset=utf-8',
      });
      const base = await callJson(client, 'list_files', {});
      const docs = base.entries.find((e: any) => e.name === 'Documents');
      assert.equal(docs.type, 'directory');
      assert.equal(docs.size, null);
      assert.equal(docs.etag, null);
    });

    it('decodes names with reserved characters', async () => {
      const result = await callJson(client, 'list_files', { path: 'Documents' });
      assert.ok(result.entries.some((e: any) => e.path === 'Documents/a & b.txt'));
      const read = await callTool(client, 'read_file', { path: 'Documents/a & b.txt' });
      assert.equal((read.content[1] as any).text, 'ampersand');
    });

    it('truncates at the limit and says so', async () => {
      const result = await client.listDirectory('Documents', 3);
      assert.equal(result.entries.length, 3);
      assert.equal(result.truncated, true);
      assert.ok(result.total > 3);
    });

    it('says "not a directory" for a file and "not found" for nothing', async () => {
      await assert.rejects(() => callTool(client, 'list_files', { path: 'Documents/notes.txt' }), (e: any) =>
        e.code === ProtocolErrorCode.InvalidParams && /Not a directory/.test(e.message));
      await assert.rejects(() => callTool(client, 'list_files', { path: 'Nope' }), (e: any) =>
        e.code === ProtocolErrorCode.InvalidParams && /Not found: Nope/.test(e.message));
    });
  });

  describe('hidden paths: direct access is refused before any request', () => {
    const variants = [
      'ObsidianVault', 'obsidianvault', 'OBSIDIANVAULT', 'ObsidianVault/', '/ObsidianVault', './ObsidianVault',
      '%4FbsidianVault', 'ObsidianVault/note.md', 'obsidianVAULT/sub/deep.md', 'ObsidianVault%2Fnote.md',
      'Archive/Private', 'archive/private/secret.txt',
    ];
    for (const path of variants) {
      it(`refuses ${JSON.stringify(path)} in every tool`, async () => {
        await assert.rejects(() => callTool(client, 'list_files', { path }), isHidden);
        await assert.rejects(() => callTool(client, 'stat_file', { path }), isHidden);
        await assert.rejects(() => callTool(client, 'read_file', { path }), isHidden);
        await assert.rejects(() => callTool(client, 'find_files', { glob: '*', path }), isHidden);
        assert.deepEqual(dav.log, []);
      });
    }

    it('does not hide a lookalike name (it is a different name)', async () => {
      await assert.rejects(() => callTool(client, 'stat_file', { path: 'ОbsidianVault' }), (e: any) => /Not found/.test(e.message));
      assert.equal(dav.log.length, 1);
    });
  });

  describe('stat_file', () => {
    it('stats a file', async () => {
      const entry = await callJson(client, 'stat_file', { path: 'documents/NOTES.txt' });
      assert.equal(entry.path, 'Documents/notes.txt');
      assert.equal(entry.size, 11);
      assert.equal(entry.type, 'file');
    });

    it('stats a directory, following only the add-a-slash redirect', async () => {
      const entry = await callJson(client, 'stat_file', { path: 'Documents' });
      assert.equal(entry.type, 'directory');
      assert.equal(entry.size, null);
      assert.deepEqual(dav.log, ['PROPFIND documents', 'PROPFIND documents']);
    });

    it('stats the base', async () => {
      const entry = await callJson(client, 'stat_file', { path: '/' });
      assert.equal(entry.type, 'directory');
      assert.equal(entry.path, '');
    });
  });

  describe('read_file', () => {
    it('returns UTF-8 text with metadata', async () => {
      const result = await callTool(client, 'read_file', { path: 'Documents/notes.txt' });
      const meta = JSON.parse((result.content[0] as any).text);
      assert.equal(meta.encoding, 'utf-8');
      assert.equal(meta.truncated, false);
      assert.equal((result.content[1] as any).text, 'hello world');
    });

    it('honours a declared legacy charset', async () => {
      const result = await callTool(client, 'read_file', { path: 'Documents/latin1.txt' });
      assert.equal((result.content[1] as any).text, 'café');
      assert.equal(JSON.parse((result.content[0] as any).text).encoding, 'windows-1252');
    });

    it('cuts text at 1 MiB and flags it', async () => {
      const result = await callTool(client, 'read_file', { path: 'Documents/big.txt' });
      const meta = JSON.parse((result.content[0] as any).text);
      assert.equal(meta.truncated, true);
      assert.equal(meta.bytesShown, TEXT_MAX_BYTES);
      assert.equal((result.content[1] as any).text.length, TEXT_MAX_BYTES);
    });

    it('returns a small image as image content', async () => {
      const result = await callTool(client, 'read_file', { path: 'Documents/photo.png' });
      const image = result.content[1] as any;
      assert.equal(image.type, 'image');
      assert.equal(image.mimeType, 'image/png');
      assert.deepEqual(Buffer.from(image.data, 'base64'), PNG_1PX);
    });

    it('returns metadata only for an image over 4 MiB, without downloading it', async () => {
      const meta = await callJson(client, 'read_file', { path: 'Documents/huge.png' });
      assert.equal(meta.shown, false);
      assert.match(meta.note, /not shown/);
      assert.ok(!dav.log.includes('GET documents/huge.png'));
    });

    it('returns metadata only for a known binary type, without downloading it', async () => {
      const meta = await callJson(client, 'read_file', { path: 'Documents/report.pdf' });
      assert.equal(meta.kind, 'binary');
      assert.equal(meta.note, 'binary file not shown');
      assert.ok(!dav.log.includes('GET documents/report.pdf'));
    });

    it('sniffs octet-stream: text is shown, binary is not', async () => {
      const text = await callTool(client, 'read_file', { path: 'Documents/mystery.dat' });
      assert.equal((text.content[1] as any).text, 'plain text inside');
      const binary = await callJson(client, 'read_file', { path: 'Documents/blob.bin' });
      assert.equal(binary.note, 'binary file not shown');
    });

    it('refuses directories and reports missing files', async () => {
      await assert.rejects(() => callTool(client, 'read_file', { path: 'Documents' }), (e: any) => /Is a directory/.test(e.message));
      await assert.rejects(() => callTool(client, 'read_file', { path: 'Documents/missing.txt' }), (e: any) => /Not found: Documents\/missing.txt/.test(e.message));
      await assert.rejects(() => callTool(client, 'read_file', {}), (e: any) => /path is required/.test(e.message));
    });
  });

  describe('find_files', () => {
    it('finds by name across the tree, never walking into hidden paths', async () => {
      const result = await callJson(client, 'find_files', { glob: '*.md' });
      // Projects/a/.../j/bottom.md is 12 levels down, past the default bound of 8.
      assert.deepEqual(result.matches.map((m: any) => m.path), ['Documents/README.md', 'ObsidianVault2/visible.md']);
      assert.equal(result.truncated, true);
      assert.deepEqual(result.truncatedBy, ['depth']);
      assert.deepEqual(dav.requestedUnder('obsidianvault'), []);
      assert.deepEqual(dav.requestedUnder('archive/private'), []);
    });

    it('matches on the relative path when the glob has a slash', async () => {
      const result = await callJson(client, 'find_files', { glob: '**/*.txt', path: 'Archive' });
      assert.deepEqual(result.matches.map((m: any) => m.path), ['Archive/Public/ok.txt']);
      const none = await callJson(client, 'find_files', { glob: '**/secret.txt' });
      assert.deepEqual(none.matches, []);
    });

    it('finds the deepest file when the depth bound allows it', async () => {
      const result = await client.find('bottom.md', 'Projects', { maxDepth: 12, maxEntries: 5000, maxMatches: 1000, timeoutMs: 20_000, concurrency: 4 });
      assert.deepEqual(result.matches.map((m) => m.path), ['Projects/a/b/c/d/e/f/g/h/i/j/bottom.md']);
      assert.equal(result.truncated, false);
    });

    it('stops at the entry bound and reports it', async () => {
      const result = await client.find('*', '', { maxDepth: 8, maxEntries: 5, maxMatches: 1000, timeoutMs: 20_000, concurrency: 4 });
      assert.equal(result.scannedEntries, 5);
      assert.ok(result.truncatedBy.includes('entries'));
    });

    it('stops at the match bound and reports it', async () => {
      const result = await client.find('*', 'Documents', { maxDepth: 8, maxEntries: 5000, maxMatches: 2, timeoutMs: 20_000, concurrency: 4 });
      assert.equal(result.matches.length, 2);
      assert.ok(result.truncatedBy.includes('matches'));
    });

    it('stops at the time bound and reports it', async () => {
      dav.delayMs = 40;
      const result = await client.find('*', '', { maxDepth: 8, maxEntries: 5000, maxMatches: 1000, timeoutMs: 60, concurrency: 1 });
      assert.ok(result.truncatedBy.includes('time'));
    });

    it('rejects a bad glob and a file as the start', async () => {
      await assert.rejects(() => callTool(client, 'find_files', { glob: '' }), (e: any) => /glob is required/.test(e.message));
      await assert.rejects(() => callTool(client, 'find_files', { glob: 'x'.repeat(201) }), (e: any) =>
        e.code === ProtocolErrorCode.InvalidParams && /too long/.test(e.message));
      await assert.rejects(() => callTool(client, 'find_files', { glob: '*', path: 'Documents/notes.txt' }), (e: any) => /Not a directory/.test(e.message));
    });
  });

  it('sends credentials on every request and never anywhere else', async () => {
    await callJson(client, 'find_files', { glob: '*' });
    assert.ok(dav.log.length > 3);
    const wrong = new WebDAVFilesClient({ baseUrl: dav.base, username: 'user@example.com', password: 'wrong-pw' });
    await assert.rejects(() => wrong.listDirectory(''), /access denied \(HTTP 401\)/);
  });
});

describe('PROPFIND hrefs outside the base are ignored', () => {
  it('drops entries from another origin or outside the base path', async () => {
    const client = new WebDAVFilesClient({ baseUrl: 'https://files.example.com/dav/', username: 'u@example.com', password: 'pw-example' });
    const entry = (href: string, resourcetype: object = {}) => ({ href, status: 200, statusText: 'OK', ok: true, props: { resourcetype } });
    (client as any).dav = {
      createObject: async () => new Response(null),
      davRequest: async ({ fetch }: any) => {
        await fetch('https://files.example.com/dav/', {}).catch(() => {});
        return [
          entry('/dav/', { collection: {} }),
          entry('/dav/ok.txt'),
          entry('https://evil.example.com/dav/evil.txt'),
          entry('/other/escape.txt'),
          entry('/dav/sub/too-deep.txt'),
        ];
      },
    };
    const fetchMock = mock.method(globalThis, 'fetch', async () => new Response('<x/>', { status: 207, headers: { 'content-type': 'application/xml' } }));
    try {
      const result = await client.listDirectory('');
      assert.deepEqual(result.entries.map((e) => e.path), ['ok.txt']);
    } finally {
      fetchMock.mock.restore();
    }
  });
});

describe('file tools through tools/list and tools/call (FASTMAIL_TOOLS=files)', () => {
  const keys = ['FASTMAIL_TOOLS', 'FASTMAIL_API_TOKEN', 'FASTMAIL_WEBDAV_URL', 'FASTMAIL_WEBDAV_USERNAME', 'FASTMAIL_WEBDAV_PASSWORD', 'FASTMAIL_WEBDAV_HIDDEN_PATHS'];
  let saved: Map<string, string | undefined>;
  beforeEach(() => {
    saved = new Map(keys.map((k) => [k, process.env[k]]));
    process.env.FASTMAIL_TOOLS = 'files';
    delete process.env.FASTMAIL_API_TOKEN;
    process.env.FASTMAIL_WEBDAV_URL = 'https://files.example.com/';
    process.env.FASTMAIL_WEBDAV_USERNAME = 'user@example.com';
    process.env.FASTMAIL_WEBDAV_PASSWORD = 'pw-example';
    process.env.FASTMAIL_WEBDAV_HIDDEN_PATHS = 'ObsidianVault';
  });
  afterEach(() => {
    for (const [k, v] of saved) {
      if (v === undefined) delete process.env[k];
      else process.env[k] = v;
    }
  });

  it('lists exactly the four read-only file tools', async () => {
    const tools = (await (mcpServer as any)._requestHandlers.get('tools/list')({ method: 'tools/list' }, {})).tools as any[];
    assert.deepEqual(tools.map((t) => t.name), ['list_files', 'stat_file', 'read_file', 'find_files']);
    for (const tool of tools) {
      assert.equal(tool.annotations.readOnlyHint, true, tool.name);
      assert.equal(tool.annotations.destructiveHint, false, tool.name);
    }
  });

  it('answers a hidden path with the fixed message, no token and no network', async () => {
    const fetchMock = mock.method(globalThis, 'fetch', async () => { throw new Error('no network call expected'); });
    try {
      const handler = (mcpServer as any)._requestHandlers.get('tools/call');
      for (const path of ['ObsidianVault', 'obsidianvault/', '%4FbsidianVault/note.md']) {
        await assert.rejects(
          () => handler({ method: 'tools/call', params: { name: 'list_files', arguments: { path } } }, { mcpReq: { requestState: () => undefined } }),
          (e: any) => e.code === ProtocolErrorCode.InvalidParams && e.message.includes(HIDDEN_PATH_MESSAGE),
        );
      }
      assert.equal(fetchMock.mock.calls.length, 0);
    } finally {
      fetchMock.mock.restore();
    }
  });
});

describe('file-content helpers', () => {
  it('classifies by type, then by extension', () => {
    assert.equal(classifyFile('text/plain', 'a.txt'), 'text');
    assert.equal(classifyFile('application/json; charset=utf-8', 'a'), 'text');
    assert.equal(classifyFile('image/png', 'a.bin'), 'image');
    assert.equal(classifyFile(null, 'photo.JPG'), 'image');
    assert.equal(classifyFile('application/octet-stream', 'note.md'), 'text');
    assert.equal(classifyFile('application/pdf', 'a.pdf'), 'binary');
    assert.equal(classifyFile(null, 'a.zip'), 'binary');
    assert.equal(classifyFile('application/octet-stream', 'mystery'), 'unknown');
    assert.equal(classifyFile('image/heic', 'a.heic'), 'binary');
  });

  it('decodes by BOM, declared charset, UTF-8, then windows-1252', () => {
    assert.deepEqual(decodeText(Buffer.from([0xef, 0xbb, 0xbf, 0x68, 0x69]), null), { text: 'hi', encoding: 'utf-8' });
    assert.equal(decodeText(Buffer.from([0xff, 0xfe, 0x68, 0x00]), null).text, 'h');
    assert.equal(decodeText(Buffer.from([0xe9]), 'text/plain; charset=ISO-8859-1').text, 'é');
    assert.equal(decodeText(Buffer.from('café'), null).text, 'café');
    const fallback = decodeText(Buffer.from([0x63, 0xe9]), null);
    assert.equal(fallback.encoding, 'windows-1252');
    assert.equal(fallback.text, 'cé');
    const unsupported = decodeText(Buffer.from('x'), 'text/plain; charset=x-made-up');
    assert.match(unsupported.note ?? '', /not supported/);
  });

  it('holds back a character cut by truncation', () => {
    const bytes = Buffer.from('abé');
    assert.equal(decodeText(bytes.subarray(0, 3), 'text/plain; charset=utf-8', true).text, 'ab');
  });

  it('sniffs text', () => {
    assert.equal(looksLikeText(Buffer.from('hello')), true);
    assert.equal(looksLikeText(Buffer.from([0x68, 0x00])), false);
    assert.equal(looksLikeText(Buffer.from([0xff, 0xfe, 0xfd])), false);
  });

  it('matches globs', () => {
    const m = (glob: string, s: string) => compileGlob(glob)(s);
    assert.equal(m('*.pdf', 'Report.PDF'), true);
    assert.equal(m('*.pdf', 'a/b.pdf'), false);
    assert.equal(m('**/*.pdf', 'a/b/c.pdf'), true);
    assert.equal(m('**/*.pdf', 'c.pdf'), true);
    assert.equal(m('a/**', 'a/b/c'), true);
    assert.equal(m('invoice-202?-*', 'invoice-2025-03.pdf'), true);
    assert.equal(m('[ab]*', 'beta'), true);
    assert.equal(m('[!ab]*', 'beta'), false);
    assert.equal(m('[a-c]x', 'bx'), true);
    assert.equal(m('*.{jpg,png}', 'x.png'), true);
    assert.equal(m('*.{jpg,png}', 'x.gif'), false);
    assert.equal(m('a.b', 'aXb'), false);
    assert.equal(m('(x)', '(x)'), true);
  });

  it('stays fast on a pathological glob', () => {
    const started = Date.now();
    const glob = '*a*a*a*a*a*a*a*a*a*a*a*a*a*a*a*b';
    assert.equal(compileGlob(glob)('a'.repeat(255)), false);
    assert.ok(Date.now() - started < 500);
  });
});
