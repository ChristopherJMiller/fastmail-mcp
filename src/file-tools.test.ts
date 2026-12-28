import { after, afterEach, before, beforeEach, describe, it, mock } from 'node:test';
import assert from 'node:assert/strict';
import { ProtocolErrorCode } from '@modelcontextprotocol/server';
import { WebDAVFilesClient } from './webdav-files-client.js';
import { HIDDEN_PATH_MESSAGE, HiddenPathError } from './webdav-paths.js';
import { handleFileTool, TEXT_MAX_BYTES } from './tools/files.js';
import { compileGlob, classifyFile, decodeText, looksLikeText } from './file-content.js';
import type { ToolContext } from './tools/context.js';
import { FILES_CONFIG_DEFAULTS, type PdfLimits } from './config.js';
import { server as mcpServer } from './index.js';
import { FakeDav, PNG_1PX } from './webdav-fixture.test.js';

function contextFor(client: WebDAVFilesClient | null, pdf?: Partial<PdfLimits>): ToolContext {
  return {
    serverVersion: 'test',
    getJmapClient: () => { throw new Error('JMAP must not be used by file tools'); },
    getContactsClient: () => { throw new Error('JMAP must not be used by file tools'); },
    getSieveClient: () => { throw new Error('JMAP must not be used by file tools'); },
    getCalDAVClient: () => null,
    getWebDAVClient: () => client,
    ...(pdf && { getFilesConfig: () => ({ ...FILES_CONFIG_DEFAULTS, pdf: { ...FILES_CONFIG_DEFAULTS.pdf, ...pdf } }) }),
  };
}

async function callTool(client: WebDAVFilesClient, name: string, args: Record<string, unknown>, pdf?: Partial<PdfLimits>) {
  const result = await handleFileTool(name, args, contextFor(client, pdf));
  assert.ok(result, `${name} returned null`);
  return result;
}

async function callJson(client: WebDAVFilesClient, name: string, args: Record<string, unknown>, pdf?: Partial<PdfLimits>) {
  const result = await callTool(client, name, args, pdf);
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
      const meta = await callJson(client, 'read_file', { path: 'Documents/archive.zip' });
      assert.equal(meta.kind, 'binary');
      assert.equal(meta.note, 'binary file not shown');
      assert.ok(!dav.log.includes('GET documents/archive.zip'));
    });

    describe('PDFs', () => {
      const pdfText = async (path: string, pdf?: Partial<PdfLimits>) => {
        const result = await callTool(client, 'read_file', { path }, pdf);
        assert.equal(result.content.length, 2, 'metadata and text');
        return { meta: JSON.parse((result.content[0] as any).text), text: (result.content[1] as any).text as string };
      };

      it('returns the text, marked by page, with the page count', async () => {
        const { meta, text } = await pdfText('Documents/letter.pdf');
        assert.deepEqual(
          { kind: meta.kind, shown: meta.shown, pages: meta.pages, pagesRead: meta.pagesRead, truncated: meta.truncated, path: meta.path },
          { kind: 'pdf', shown: true, pages: 2, pagesRead: 2, truncated: false, path: 'Documents/letter.pdf' },
        );
        assert.equal(text, '--- page 1 of 2 ---\nDear reader,\n\n--- page 2 of 2 ---\nKind regards');
        assert.equal(meta.chars, text.length);
      });

      it('knows a PDF by its media type alone', async () => {
        const { meta, text } = await pdfText('Documents/typed');
        assert.equal(meta.kind, 'pdf');
        assert.match(text, /No extension/);
      });

      it('falls back to the metadata answer plus a reason: no text layer, by extension', async () => {
        const meta = await callJson(client, 'read_file', { path: 'Documents/scan.pdf' });
        assert.equal(meta.kind, 'binary');
        assert.equal(meta.note, 'binary file not shown');
        assert.equal(meta.reason, 'PDF text not extracted: no text layer in its 1 page(s) (a scan or images only?)');
      });

      it('falls back to the metadata answer plus a reason: not really a PDF', async () => {
        const meta = await callJson(client, 'read_file', { path: 'Documents/report.pdf' });
        assert.equal(meta.kind, 'binary');
        assert.equal(meta.shown, false);
        assert.match(meta.reason, /^PDF text not extracted: (not a valid PDF|the PDF could not be read)/);
      });

      it('does not download a PDF over FASTMAIL_PDF_MAX_BYTES', async () => {
        const meta = await callJson(client, 'read_file', { path: 'Documents/letter.pdf' }, { maxBytes: 100 });
        assert.equal(meta.reason, 'PDF text not extracted: larger than 100 bytes (FASTMAIL_PDF_MAX_BYTES)');
        assert.ok(!dav.log.includes('GET documents/letter.pdf'));
      });

      it('applies the page and character caps, and says so', async () => {
        const pages = await pdfText('Documents/letter.pdf', { maxPages: 1 });
        assert.equal(pages.meta.truncated, true);
        assert.equal(pages.meta.pagesRead, 1);
        assert.equal(pages.meta.note, 'Only the first 1 of 2 pages were read (FASTMAIL_PDF_MAX_PAGES).');
        const chars = await pdfText('Documents/letter.pdf', { maxChars: 26 });
        assert.equal(chars.meta.truncated, true);
        assert.match(chars.meta.note, /^Text cut at 26 characters/);
        assert.ok(chars.text.startsWith('--- page 1 of 2 ---\nDear r\n\n['));
      });

      it('answers with a reason when extraction times out', async () => {
        const meta = await callJson(client, 'read_file', { path: 'Documents/letter.pdf' }, { timeoutMs: 1 });
        assert.match(meta.reason, /took longer than 0.001 s/);
      });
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
