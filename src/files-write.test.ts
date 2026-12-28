import { after, afterEach, before, beforeEach, describe, it, mock } from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { ProtocolErrorCode } from '@modelcontextprotocol/server';
import { ConfigError, FILES_CONFIG_DEFAULTS, type FilesConfig, readFilesConfig, requestBodyLimit } from './config.js';
import { FILE_FUNCTIONS, FILE_WRITE_FUNCTIONS, WebDAVFilesClient, filesAvailabilitySection, trashStamp } from './webdav-files-client.js';
import { HIDDEN_PATH_MESSAGE, HiddenPathError, parseHiddenPaths } from './webdav-paths.js';
import { handleFilesWriteTool } from './tools/files-write.js';
import { enabledToolGroups } from './tools/index.js';
import type { ToolContext } from './tools/context.js';
import { annotationsFor } from './tool-policy.js';
import { createHttpApp } from './http-server.js';
import { createServer, preflightToolConfig, server as mcpServer } from './index.js';
import { FakeDav } from './webdav-fixture.test.js';

function contextFor(client: WebDAVFilesClient, config: Partial<FilesConfig> = {}): ToolContext {
  return {
    serverVersion: 'test',
    getJmapClient: () => { throw new Error('JMAP must not be used by file tools'); },
    getContactsClient: () => { throw new Error('JMAP must not be used by file tools'); },
    getSieveClient: () => { throw new Error('JMAP must not be used by file tools'); },
    getCalDAVClient: () => null,
    getWebDAVClient: () => client,
    getFilesConfig: () => ({ ...FILES_CONFIG_DEFAULTS, ...config }),
  };
}

async function call(client: WebDAVFilesClient, name: string, args: Record<string, unknown>, config: Partial<FilesConfig> = {}) {
  const result = await handleFilesWriteTool(name, args, contextFor(client, config));
  assert.ok(result, `${name} returned null`);
  return JSON.parse((result.content[0] as { text: string }).text);
}

const isHidden = (e: any) => e instanceof HiddenPathError && e.message === HIDDEN_PATH_MESSAGE;
const invalid = (pattern: RegExp) => (e: any) => e.code === ProtocolErrorCode.InvalidParams && pattern.test(e.message);
const b64 = (bytes: Uint8Array) => Buffer.from(bytes).toString('base64');

describe('files-write tools against a WebDAV server', () => {
  const dav = new FakeDav();
  let client: WebDAVFilesClient;
  before(() => dav.start());
  after(() => dav.stop());
  beforeEach(() => {
    dav.reset();
    client = dav.client();
  });
  // The rule above all: nothing is ever deleted.
  afterEach(() => {
    assert.deepEqual(dav.log.filter((line) => line.startsWith('DELETE')), [], 'a DELETE was sent');
  });

  const methods = () => dav.log.map((line) => line.split(' ')[0]);
  const headersOf = (method: string) => dav.requests.filter((r) => r.method === method).map((r) => r.headers);

  describe('write_file', () => {
    it('creates a file from text, with If-None-Match: * and a guessed type', async () => {
      const result = await call(client, 'write_file', { path: 'Documents/new.md', content: '# Héllo' });
      assert.equal(result.path, 'Documents/new.md');
      assert.equal(result.action, 'created');
      assert.equal(result.bytes, Buffer.byteLength('# Héllo'));
      assert.match(result.etag, /^"v\d+"$/);
      assert.equal(result.modified, '2026-01-01T12:00:00.000Z');
      const stored = dav.get('Documents/new.md')!;
      assert.equal(stored.node.body!.toString(), '# Héllo');
      assert.equal(stored.node.contentType, 'text/markdown; charset=utf-8');
      assert.equal(headersOf('PUT')[0]['if-none-match'], '*');
      assert.equal(headersOf('PUT')[0]['if-match'], undefined);
      // The parent (redirected once to add the slash), the target just before
      // the PUT, the PUT, and the new etag.
      assert.deepEqual(dav.log, [
        'PROPFIND documents', 'PROPFIND documents', 'PROPFIND documents/new.md', 'PUT documents/new.md', 'PROPFIND documents/new.md',
      ]);
    });

    it('creates a file from bytes, with a given content type', async () => {
      const bytes = Buffer.from([0, 1, 2, 250, 255]);
      const result = await call(client, 'write_file', { path: 'Documents/blob.dat', content_base64: b64(bytes), content_type: 'application/x-test' });
      assert.equal(result.bytes, 5);
      assert.deepEqual(dav.get('Documents/blob.dat')!.node.body, bytes);
      assert.equal(dav.get('Documents/blob.dat')!.node.contentType, 'application/x-test');
    });

    it('creates missing parents only with create_parents', async () => {
      await assert.rejects(() => call(client, 'write_file', { path: 'New/Deeper/x.txt', content: 'x' }),
        invalid(/Parent folder does not exist: New\/Deeper.*create_parents: true/));
      assert.ok(!methods().includes('MKCOL') && !methods().includes('PUT'));
      const result = await call(client, 'write_file', { path: 'New/Deeper/x.txt', content: 'x', create_parents: true });
      assert.deepEqual(result.createdFolders, ['New', 'New/Deeper']);
      assert.equal(dav.get('New/Deeper')!.node.type, 'directory');
      assert.equal(dav.get('New/Deeper/x.txt')!.node.body!.toString(), 'x');
    });

    it('maps the server\'s 409 when the parent goes away between the check and the PUT', async () => {
      dav.onRequest = (method) => {
        if (method === 'PUT') dav.tree.delete('documents');
      };
      await assert.rejects(() => call(client, 'write_file', { path: 'Documents/late.txt', content: 'x' }),
        invalid(/^Parent folder does not exist \(the server refused Documents\/late\.txt\)\. Pass create_parents/));
    });

    it('refuses an existing file without overwrite, sending no PUT', async () => {
      await assert.rejects(() => call(client, 'write_file', { path: 'Documents/notes.txt', content: 'replaced' }),
        invalid(/already exists: Documents\/notes\.txt.*overwrite: true.*expected_etag/));
      assert.equal(dav.get('Documents/notes.txt')!.node.body!.toString(), 'hello world');
      assert.ok(!methods().includes('PUT'));
    });

    it('still refuses when the server ignores If-None-Match', async () => {
      dav.honourPreconditions = false;
      await assert.rejects(() => call(client, 'write_file', { path: 'documents/NOTES.txt', content: 'replaced' }), invalid(/already exists/));
      assert.equal(dav.get('Documents/notes.txt')!.node.body!.toString(), 'hello world');
      assert.ok(!methods().includes('PUT'));
    });

    it('maps the server\'s 412 for a file created between the check and the PUT', async () => {
      dav.onRequest = (method, path) => {
        if (method === 'PUT' && path === 'documents/race.txt') dav.setFile('Documents/race.txt', 'theirs');
      };
      await assert.rejects(() => call(client, 'write_file', { path: 'Documents/race.txt', content: 'mine' }), invalid(/already exists.*meanwhile/));
      assert.equal(dav.get('Documents/race.txt')!.node.body!.toString(), 'theirs');
    });

    it('overwrites when expected_etag matches, sending If-Match for a strong etag', async () => {
      const result = await call(client, 'write_file', {
        path: 'Documents/notes.txt', content: 'replaced', overwrite: true, expected_etag: '"etag-Documents-notes.txt"',
      });
      assert.equal(result.action, 'overwritten');
      assert.equal(result.previousEtag, '"etag-Documents-notes.txt"');
      assert.notEqual(result.etag, result.previousEtag);
      assert.equal(dav.get('Documents/notes.txt')!.node.body!.toString(), 'replaced');
      assert.equal(headersOf('PUT')[0]['if-match'], '"etag-Documents-notes.txt"');
      assert.equal(headersOf('PUT')[0]['if-none-match'], undefined);
    });

    it('compares etags weakly and sends no If-Match for a weak one', async () => {
      dav.get('Documents/notes.txt')!.node.etag = 'W/"weak-1"';
      await call(client, 'write_file', { path: 'Documents/notes.txt', content: 'replaced', overwrite: true, expected_etag: '"weak-1"' });
      assert.equal(headersOf('PUT')[0]['if-match'], undefined);
      assert.equal(dav.get('Documents/notes.txt')!.node.body!.toString(), 'replaced');
    });

    it('refuses an overwrite whose etag no longer matches, sending no PUT', async () => {
      dav.setFile('Documents/notes.txt', 'changed by someone else');
      await assert.rejects(() => call(client, 'write_file', {
        path: 'Documents/notes.txt', content: 'mine', overwrite: true, expected_etag: '"etag-Documents-notes.txt"',
      }), invalid(/has changed: its etag is now "v\d+", not "etag-Documents-notes\.txt"/));
      assert.equal(dav.get('Documents/notes.txt')!.node.body!.toString(), 'changed by someone else');
      assert.ok(!methods().includes('PUT'));
    });

    it('maps the server\'s 412 when the file changes between the check and the PUT', async () => {
      dav.onRequest = (method) => {
        if (method === 'PUT') dav.setFile('Documents/notes.txt', 'theirs');
      };
      await assert.rejects(() => call(client, 'write_file', {
        path: 'Documents/notes.txt', content: 'mine', overwrite: true, expected_etag: '"etag-Documents-notes.txt"',
      }), invalid(/changed on the server; nothing was written/));
      assert.equal(dav.get('Documents/notes.txt')!.node.body!.toString(), 'theirs');
    });

    it('refuses overwrite without expected_etag, and expected_etag without overwrite, before any request', async () => {
      await assert.rejects(() => call(client, 'write_file', { path: 'Documents/notes.txt', content: 'x', overwrite: true }),
        invalid(/requires expected_etag/));
      await assert.rejects(() => call(client, 'write_file', { path: 'Documents/notes.txt', content: 'x', expected_etag: '"e"' }),
        invalid(/only used with overwrite/));
      assert.deepEqual(dav.log, []);
    });

    it('refuses an overwrite of a file that does not exist', async () => {
      await assert.rejects(() => call(client, 'write_file', { path: 'Documents/gone.txt', content: 'x', overwrite: true, expected_etag: '"e"' }),
        invalid(/does not exist/));
      assert.ok(!methods().includes('PUT'));
    });

    it('refuses to write over a folder', async () => {
      await assert.rejects(() => call(client, 'write_file', { path: 'Documents', content: 'x' }), invalid(/A folder exists at Documents/));
      assert.ok(!methods().includes('PUT'));
    });

    it('needs exactly one of content and content_base64, and valid base64', async () => {
      await assert.rejects(() => call(client, 'write_file', { path: 'Documents/x.txt' }), invalid(/exactly one/));
      await assert.rejects(() => call(client, 'write_file', { path: 'Documents/x.txt', content: 'a', content_base64: 'YQ==' }), invalid(/exactly one/));
      for (const bad of ['YQ=', 'Y Q = =x', '****', 'YQ-_']) {
        await assert.rejects(() => call(client, 'write_file', { path: 'Documents/x.txt', content_base64: bad }), invalid(/not valid base64/), bad);
      }
      await assert.rejects(() => call(client, 'write_file', { path: 'Documents/x.txt', content: 'a', content_type: 'text/plain\r\nX-Evil: 1' }),
        invalid(/content_type must be a media type/));
      assert.deepEqual(dav.log, []);
    });

    describe('the upload cap (decoded size)', () => {
      it('refuses text over the cap before any request', async () => {
        await assert.rejects(() => call(client, 'write_file', { path: 'Documents/big.txt', content: 'é'.repeat(6) }, { maxUploadBytes: 11 }),
          invalid(/12 bytes; the limit is 11 bytes \(FASTMAIL_MAX_UPLOAD_BYTES\)/));
        assert.deepEqual(dav.log, []);
      });

      it('refuses base64 over the cap before decoding, and accepts exactly the cap', async () => {
        await assert.rejects(() => call(client, 'write_file', { path: 'Documents/big.bin', content_base64: b64(Buffer.alloc(11)) }, { maxUploadBytes: 10 }),
          invalid(/11 bytes; the limit is 10 bytes/));
        assert.deepEqual(dav.log, []);
        const result = await call(client, 'write_file', { path: 'Documents/ten.bin', content_base64: b64(Buffer.alloc(10)) }, { maxUploadBytes: 10 });
        assert.equal(result.bytes, 10);
      });

      it('defaults to 8 MiB', () => {
        assert.equal(readFilesConfig({}).maxUploadBytes, 8 * 1024 * 1024);
      });
    });
  });

  describe('create_folder', () => {
    it('creates a folder', async () => {
      const result = await call(client, 'create_folder', { path: 'Documents/Taxes' });
      assert.deepEqual({ path: result.path, type: result.type, action: result.action }, { path: 'Documents/Taxes', type: 'directory', action: 'created' });
      assert.equal(dav.get('Documents/Taxes')!.node.type, 'directory');
      assert.ok(dav.log.includes('MKCOL documents/taxes'));
    });

    it('needs the parent unless create_parents', async () => {
      await assert.rejects(() => call(client, 'create_folder', { path: 'A/B/C' }), invalid(/Parent folder does not exist: A\/B/));
      assert.ok(!methods().includes('MKCOL'));
      const result = await call(client, 'create_folder', { path: 'A/B/C', create_parents: true });
      assert.deepEqual(result.createdFolders, ['A', 'A/B']);
      assert.equal(dav.get('A/B/C')!.node.type, 'directory');
    });

    it('refuses a path that exists, folder or file', async () => {
      await assert.rejects(() => call(client, 'create_folder', { path: 'documents' }), invalid(/Folder already exists: documents/));
      await assert.rejects(() => call(client, 'create_folder', { path: 'Documents/notes.txt' }), invalid(/A file exists at Documents\/notes\.txt/));
      assert.ok(!methods().includes('MKCOL'));
    });

    it('refuses to create parents through a file', async () => {
      await assert.rejects(() => call(client, 'create_folder', { path: 'Documents/notes.txt/sub', create_parents: true }), invalid(/Not a folder: Documents\/notes\.txt/));
      assert.ok(!methods().includes('MKCOL'));
    });
  });

  describe('move_file', () => {
    it('renames a file with Overwrite: F and a Destination on the base', async () => {
      const result = await call(client, 'move_file', { path: 'Documents/notes.txt', destination: 'Documents/renamed.txt' });
      assert.equal(result.from, 'Documents/notes.txt');
      assert.equal(result.path, 'Documents/renamed.txt');
      assert.equal(result.action, 'moved');
      assert.ok(result.etag);
      assert.equal(dav.get('Documents/notes.txt'), undefined);
      assert.equal(dav.get('Documents/renamed.txt')!.node.body!.toString(), 'hello world');
      const [move] = headersOf('MOVE');
      assert.equal(move.overwrite, 'F');
      assert.equal(move.destination, `${dav.base}Documents/renamed.txt`);
    });

    it('moves a folder with everything in it', async () => {
      await call(client, 'move_file', { path: 'Archive/Public', destination: 'Documents/Public' });
      assert.equal(dav.get('Documents/Public/ok.txt')!.node.body!.toString(), 'ok');
      assert.equal(dav.get('Archive/Public'), undefined);
      assert.equal(headersOf('MOVE')[0].destination, `${dav.base}Documents/Public/`);
    });

    it('refuses an existing destination, also when the server ignores Overwrite: F', async () => {
      for (const honour of [true, false]) {
        dav.reset();
        dav.honourPreconditions = honour;
        await assert.rejects(() => call(client, 'move_file', { path: 'Documents/notes.txt', destination: 'Documents/README.md' }),
          invalid(/Destination already exists: Documents\/README\.md/));
        assert.ok(!methods().includes('MOVE'));
        assert.equal(dav.get('Documents/README.md')!.node.body!.toString(), '# Title');
      }
    });

    it('maps the server\'s 412 for a destination created between the check and the MOVE', async () => {
      dav.onRequest = (method) => {
        if (method === 'MOVE') dav.setFile('Documents/late.txt', 'theirs');
      };
      await assert.rejects(() => call(client, 'move_file', { path: 'Documents/notes.txt', destination: 'Documents/late.txt' }),
        invalid(/Destination already exists/));
      assert.equal(dav.get('Documents/late.txt')!.node.body!.toString(), 'theirs');
      assert.ok(dav.get('Documents/notes.txt'));
    });

    it('refuses moving a folder into itself or below itself, before any request', async () => {
      for (const destination of ['Documents/Sub', 'documents/sub/deeper', 'DOCUMENTS/x']) {
        await assert.rejects(() => call(client, 'move_file', { path: 'Documents', destination }), invalid(/into itself or below itself/), destination);
      }
      await assert.rejects(() => call(client, 'move_file', { path: 'Documents', destination: 'documents' }), invalid(/is the source itself/));
      assert.deepEqual(dav.log, []);
    });

    it('reports a missing source and a missing destination parent', async () => {
      await assert.rejects(() => call(client, 'move_file', { path: 'Documents/none.txt', destination: 'Documents/x.txt' }), invalid(/Not found: Documents\/none\.txt/));
      await assert.rejects(() => call(client, 'move_file', { path: 'Documents/notes.txt', destination: 'Nowhere/x.txt' }),
        invalid(/Parent folder does not exist: Nowhere.*create_parents/));
      const result = await call(client, 'move_file', { path: 'Documents/notes.txt', destination: 'Nowhere/x.txt', create_parents: true });
      assert.deepEqual(result.createdFolders, ['Nowhere']);
      assert.ok(!methods().includes('DELETE'));
    });
  });

  describe('delete_file (to the trash, never DELETE)', () => {
    const now = new Date('2026-12-26T19:30:05.123Z');
    const stamp = '2026-12-26T19-30-05.123Z';

    it('moves a file to <trash>/<UTC timestamp>/<its path> and says how to restore it', async () => {
      const result = await client.trash('Documents/notes.txt', 'Trash/fastmail-mcp', { now });
      assert.equal(result.trashedTo, `Trash/fastmail-mcp/${stamp}/Documents/notes.txt`);
      assert.equal(result.action, 'moved_to_trash');
      assert.equal(dav.get('Documents/notes.txt'), undefined);
      assert.equal(dav.get(result.trashedTo!)!.node.body!.toString(), 'hello world');
      assert.deepEqual(result.createdFolders, ['Trash', 'Trash/fastmail-mcp', `Trash/fastmail-mcp/${stamp}`, `Trash/fastmail-mcp/${stamp}/Documents`]);
      assert.equal(headersOf('MOVE')[0].overwrite, 'F');
      assert.ok(!methods().includes('DELETE'));
    });

    it('through the tool: reports trashedTo and a restore hint, and restores with move_file', async () => {
      const result = await call(client, 'delete_file', { path: 'Documents/README.md' });
      assert.match(result.trashedTo, /^Trash\/fastmail-mcp\/\d{4}-\d\d-\d\dT\d\d-\d\d-\d\d\.\d{3}Z\/Documents\/README\.md$/);
      assert.equal(result.restore, `move_file with path "${result.trashedTo}" and destination "Documents/README.md"`);
      await call(client, 'move_file', { path: result.trashedTo, destination: 'Documents/README.md' });
      assert.equal(dav.get('Documents/README.md')!.node.body!.toString(), '# Title');
    });

    it('moves a folder with its contents, into a configured trash folder', async () => {
      const result = await call(client, 'delete_file', { path: 'Archive/Public' }, { trashDir: 'Bin' });
      assert.match(result.trashedTo, /^Bin\/[^/]+\/Archive\/Public$/);
      assert.equal(dav.get(`${result.trashedTo}/ok.txt`)!.node.body!.toString(), 'ok');
      assert.equal(dav.get('Archive/Public'), undefined);
    });

    it('checks expected_etag twice and sends If-Match on the MOVE', async () => {
      await client.trash('Documents/notes.txt', 'Trash', { expectedEtag: '"etag-Documents-notes.txt"', now });
      assert.equal(headersOf('MOVE')[0]['if-match'], '"etag-Documents-notes.txt"');
      assert.equal(dav.log.filter((line) => line === 'PROPFIND documents/notes.txt').length, 2);
    });

    it('refuses when expected_etag does not match, and moves nothing', async () => {
      await assert.rejects(() => call(client, 'delete_file', { path: 'Documents/notes.txt', expected_etag: '"old"' }), invalid(/has changed/));
      assert.ok(dav.get('Documents/notes.txt'));
      assert.ok(!methods().includes('MOVE') && !methods().includes('MKCOL'));
    });

    it('refuses when the file changes while the trash folders are made', async () => {
      dav.onRequest = (method) => {
        if (method === 'MKCOL') dav.setFile('Documents/notes.txt', 'newer');
      };
      await assert.rejects(() => client.trash('Documents/notes.txt', 'Trash', { expectedEtag: '"etag-Documents-notes.txt"', now }),
        (e: any) => e.kind === 'etag_mismatch');
      assert.equal(dav.get('Documents/notes.txt')!.node.body!.toString(), 'newer');
      assert.ok(!methods().includes('MOVE'));
    });

    it('refuses expected_etag for a folder', async () => {
      await assert.rejects(() => call(client, 'delete_file', { path: 'Documents', expected_etag: '"x"' }), invalid(/is a folder/));
      assert.ok(dav.get('Documents'));
    });

    it('refuses the trash folder, what contains it, and what is in it', async () => {
      dav.setFile('Trash/fastmail-mcp/old/x.txt', 'x');
      for (const path of ['Trash', 'trash/FASTMAIL-MCP']) {
        await assert.rejects(() => call(client, 'delete_file', { path }), invalid(/is or contains the trash folder/), path);
      }
      await assert.rejects(() => call(client, 'delete_file', { path: 'Trash/fastmail-mcp/old/x.txt' }), invalid(/already in the trash folder/));
      assert.deepEqual(dav.log, []);
    });

    it('reports a missing file', async () => {
      await assert.rejects(() => call(client, 'delete_file', { path: 'Documents/none.txt' }), invalid(/Not found: Documents\/none\.txt/));
      assert.ok(!methods().includes('MKCOL'));
    });

    it('uses a fresh folder per call, so the same path can be trashed twice', async () => {
      await client.trash('Documents/notes.txt', 'Trash', { now });
      dav.setFile('Documents/notes.txt', 'second');
      const second = await client.trash('Documents/notes.txt', 'Trash', { now: new Date(now.getTime() + 1) });
      assert.equal(dav.get(second.trashedTo!)!.node.body!.toString(), 'second');
      assert.equal(dav.get(`Trash/${stamp}/Documents/notes.txt`)!.node.body!.toString(), 'hello world');
    });

    it('stamps in UTC without colons', () => {
      assert.equal(trashStamp(new Date('2026-01-02T03:04:05.006Z')), '2026-01-02T03-04-05.006Z');
    });
  });

  describe('hidden paths: refused before any request, in every argument', () => {
    // Default hidden paths of the fixture: "obsidianvault, Archive/Private".
    const hiddenVariants = [
      'ObsidianVault', 'obsidianvault/new.md', 'OBSIDIANVAULT/sub/deep.md', '%4FbsidianVault/x.md', '%254fbsidianvault/x.md',
      'ObsidianVault%2Fnote.md', './ObsidianVault/x', 'Documents/../ObsidianVault/x', 'Documents/%2e%2e/ObsidianVault/x',
      'ObsidianVault./x', 'ObsidianVault /x', 'Archive/Private/new.txt', 'archive/PRIVATE',
    ];
    for (const path of hiddenVariants) {
      it(`refuses ${JSON.stringify(path)} as a path and as a destination`, async () => {
        await assert.rejects(() => call(client, 'write_file', { path, content: 'x' }), isHidden);
        await assert.rejects(() => call(client, 'write_file', { path, content: 'x', overwrite: true, expected_etag: '"e"' }), isHidden);
        await assert.rejects(() => call(client, 'create_folder', { path, create_parents: true }), isHidden);
        await assert.rejects(() => call(client, 'move_file', { path, destination: 'Documents/out' }), isHidden);
        await assert.rejects(() => call(client, 'move_file', { path: 'Documents/notes.txt', destination: path }), isHidden);
        await assert.rejects(() => call(client, 'delete_file', { path }), isHidden);
        assert.deepEqual(dav.log, []);
      });
    }

    it('refuses moving or deleting a folder that a hidden path lies below', async () => {
      for (const path of ['Archive', 'archive', 'ARCHIVE/']) {
        await assert.rejects(() => call(client, 'move_file', { path, destination: 'Documents/Archive' }), isHidden, path);
        await assert.rejects(() => call(client, 'delete_file', { path }), isHidden, path);
      }
      assert.deepEqual(dav.log, []);
      assert.ok(dav.get('Archive/Private/secret.txt'));
    });

    it('refuses moving something to a path a hidden path lies below', async () => {
      await assert.rejects(() => call(client, 'move_file', { path: 'Documents', destination: 'Archive' }), isHidden);
      await assert.rejects(() => call(client, 'move_file', { path: 'Documents/notes.txt', destination: 'archive' }), isHidden);
      assert.deepEqual(dav.log, []);
    });

    it('does not hide lookalikes or longer names', async () => {
      const result = await call(client, 'create_folder', { path: 'ObsidianVault3' });
      assert.equal(result.path, 'ObsidianVault3');
      await call(client, 'move_file', { path: 'ObsidianVault2/visible.md', destination: 'ОbsidianVault' }); // Cyrillic O
    });
  });

  describe('traversal and malformed paths are refused before any request', () => {
    const bad: Array<[string, RegExp]> = [
      ['../escape.txt', /must not contain \. or \.\. segments/],
      ['Documents/../../escape.txt', /must not contain \. or \.\. segments/],
      ['Documents//x.txt', /contains an empty segment/],
      ['Documents\\x.txt', /must use forward slashes/],
      ['https://evil.example/x', /must be a path, not a URL/],
      ['a\u0000b', /contains control characters/],
    ];
    for (const [path, pattern] of bad) {
      it(`refuses ${JSON.stringify(path)} as path and destination, naming the argument`, async () => {
        await assert.rejects(() => call(client, 'write_file', { path, content: 'x' }), invalid(new RegExp(`^path ${pattern.source}`)));
        await assert.rejects(() => call(client, 'create_folder', { path }), invalid(pattern));
        await assert.rejects(() => call(client, 'move_file', { path: 'Documents/notes.txt', destination: path }), invalid(new RegExp(`^destination ${pattern.source}`)));
        await assert.rejects(() => call(client, 'delete_file', { path }), invalid(pattern));
        assert.deepEqual(dav.log, []);
      });
    }

    it('treats a percent-encoded dot-dot as a literal name (encoded again on the wire)', async () => {
      const result = await call(client, 'create_folder', { path: 'Documents/%2e%2e' });
      assert.equal(result.path, 'Documents/%2e%2e');
      assert.ok(dav.log.includes('MKCOL documents/%2e%2e'));
      await call(client, 'move_file', { path: 'Documents/notes.txt', destination: 'Documents/%2e%2e/notes.txt' });
      assert.ok(dav.get('Documents/%2e%2e/notes.txt'));
    });

    it('refuses the base as a target', async () => {
      for (const path of ['', '/', '.']) {
        await assert.rejects(() => call(client, 'delete_file', { path }), invalid(/not the base itself/), JSON.stringify(path));
        await assert.rejects(() => call(client, 'move_file', { path: 'Documents', destination: path }), invalid(/not the base itself/));
      }
      assert.deepEqual(dav.log, []);
    });
  });

  it('the WebDAV client and the file tools never send DELETE', () => {
    for (const file of ['src/webdav-files-client.ts', 'src/tools/files.ts', 'src/tools/files-write.ts']) {
      const source = readFileSync(file, 'utf8');
      assert.doesNotMatch(source, /['"`]DELETE['"`]/, file);
      assert.doesNotMatch(source, /deleteObject|deleteCollection/, file);
    }
  });
});

describe('FASTMAIL_WEBDAV_TRASH_DIR', () => {
  const client = new WebDAVFilesClient({
    baseUrl: 'https://files.example.com/', username: 'u@example.com', password: 'pw-example',
    hiddenPaths: parseHiddenPaths('Private, Notes/Locked'),
  });

  it('accepts a plain relative path, ignoring surrounding slashes', () => {
    assert.deepEqual(client.resolveTrashDir('Trash/fastmail-mcp'), ['Trash', 'fastmail-mcp']);
    assert.deepEqual(client.resolveTrashDir('/Bin/'), ['Bin']);
    assert.deepEqual(client.resolveTrashDir('Notes/Trash'), ['Notes', 'Trash']);
  });

  for (const [raw, pattern] of [
    ['', /not be the WebDAV base/], ['/', /not be the WebDAV base/], ['.', /not be the WebDAV base/],
    ['a/../b', /plain relative path/], ['a//b', /plain relative path/],
    ['Private/Trash', /inside a hidden path/], ['private', /inside a hidden path/], ['notes/LOCKED/t', /inside a hidden path/],
    ['%50rivate/t', /inside a hidden path/],
  ] as Array<[string, RegExp]>) {
    it(`refuses ${JSON.stringify(raw)}`, () => {
      assert.throws(() => client.resolveTrashDir(raw), (e: any) => e instanceof ConfigError && pattern.test(e.message));
    });
  }
});

describe('file limits from the environment', () => {
  it('has the documented defaults', () => {
    assert.deepEqual(readFilesConfig({}), {
      maxUploadBytes: 8 * 1024 * 1024,
      trashDir: 'Trash/fastmail-mcp',
      pdf: { maxBytes: 25 * 1024 * 1024, maxPages: 200, maxChars: 200_000, timeoutMs: 20_000 },
    });
  });

  it('reads every setting', () => {
    assert.deepEqual(readFilesConfig({
      FASTMAIL_MAX_UPLOAD_BYTES: '1000', FASTMAIL_WEBDAV_TRASH_DIR: '/Bin/', FASTMAIL_PDF_MAX_BYTES: '2000',
      FASTMAIL_PDF_MAX_PAGES: '3', FASTMAIL_PDF_MAX_CHARS: '4000', FASTMAIL_PDF_TIMEOUT_MS: '5000',
    }), { maxUploadBytes: 1000, trashDir: 'Bin', pdf: { maxBytes: 2000, maxPages: 3, maxChars: 4000, timeoutMs: 5000 } });
  });

  for (const [key, value] of [
    ['FASTMAIL_MAX_UPLOAD_BYTES', '8M'], ['FASTMAIL_MAX_UPLOAD_BYTES', '0'], ['FASTMAIL_MAX_UPLOAD_BYTES', String(65 * 1024 * 1024)],
    ['FASTMAIL_PDF_MAX_PAGES', '-1'], ['FASTMAIL_PDF_TIMEOUT_MS', '1.5'], ['FASTMAIL_PDF_MAX_CHARS', 'lots'],
  ]) {
    it(`refuses ${key}=${value}`, () => {
      assert.throws(() => readFilesConfig({ [key]: value }), (e: any) => e instanceof ConfigError && e.message.startsWith(`${key} must be a whole number`));
    });
  }
});

describe('the HTTP body cap follows FASTMAIL_MAX_UPLOAD_BYTES', () => {
  it('is 1 MiB without the write tools, and fits a base64 upload with them', () => {
    assert.equal(requestBodyLimit(8 * 1024 * 1024, false), 1024 * 1024);
    const limit = requestBodyLimit(8 * 1024 * 1024, true);
    assert.ok(limit >= Math.ceil((8 * 1024 * 1024) / 3) * 4 + 1024, String(limit));
    assert.ok(limit < 12 * 1024 * 1024, String(limit));
    assert.equal(requestBodyLimit(1000, true), 1024 * 1024, 'never below the base cap');
  });

  it('lets an upload-sized body through and still refuses a bigger one', async () => {
    const limit = requestBodyLimit(2 * 1024 * 1024, true);
    const app = createHttpApp({
      factory: () => createServer(),
      authenticate: async () => ({ ok: true, authInfo: { token: 't', clientId: 'c', scopes: [] } }),
      maxRequestBodyBytes: limit,
    });
    const post = (bytes: number) => app.fetch(new Request('http://localhost/mcp', {
      method: 'POST',
      headers: { 'content-type': 'application/json', accept: 'application/json, text/event-stream' },
      body: JSON.stringify({ jsonrpc: '2.0', id: 1, method: 'ping', params: { pad: 'x'.repeat(bytes) } }),
    }));
    try {
      const fits = await post(Math.ceil((2 * 1024 * 1024) / 3) * 4);
      assert.notEqual(fits.status, 413);
      await fits.body?.cancel();
      assert.equal((await post(limit + 1)).status, 413);
    } finally {
      await app.close();
    }
  });
});

describe('the files-write group', () => {
  const keys = ['FASTMAIL_TOOLS', 'FASTMAIL_API_TOKEN', 'FASTMAIL_WEBDAV_URL', 'FASTMAIL_WEBDAV_USERNAME', 'FASTMAIL_WEBDAV_PASSWORD',
    'FASTMAIL_WEBDAV_HIDDEN_PATHS', 'FASTMAIL_WEBDAV_TRASH_DIR', 'FASTMAIL_REQUIRE_CONFIRM', 'FASTMAIL_MAX_UPLOAD_BYTES'];
  let saved: Map<string, string | undefined>;
  beforeEach(() => {
    saved = new Map(keys.map((k) => [k, process.env[k]]));
    process.env.FASTMAIL_TOOLS = 'files,files-write';
    delete process.env.FASTMAIL_API_TOKEN;
    process.env.FASTMAIL_WEBDAV_URL = 'https://files.example.com/';
    process.env.FASTMAIL_WEBDAV_USERNAME = 'user@example.com';
    process.env.FASTMAIL_WEBDAV_PASSWORD = 'pw-example';
    process.env.FASTMAIL_WEBDAV_HIDDEN_PATHS = 'ObsidianVault';
    delete process.env.FASTMAIL_WEBDAV_TRASH_DIR;
    delete process.env.FASTMAIL_REQUIRE_CONFIRM;
  });
  afterEach(() => {
    for (const [k, v] of saved) {
      if (v === undefined) delete process.env[k];
      else process.env[k] = v;
    }
  });

  const context = { mcpReq: { requestState: () => undefined } } as any;
  const list = async () => ((await (mcpServer as any)._requestHandlers.get('tools/list')({ method: 'tools/list' }, {})).tools as any[]);
  const callTool = (name: string, args: Record<string, unknown>) =>
    (mcpServer as any)._requestHandlers.get('tools/call')({ method: 'tools/call', params: { name, arguments: args } }, context);

  it('is reported by check_function_availability only when enabled', () => {
    assert.deepEqual(filesAvailabilitySection(true).functions, [...FILE_FUNCTIONS]);
    assert.deepEqual(filesAvailabilitySection(true, undefined, true).functions, [...FILE_FUNCTIONS, ...FILE_WRITE_FUNCTIONS]);
    assert.deepEqual([...FILE_WRITE_FUNCTIONS], ['write_file', 'create_folder', 'move_file', 'delete_file']);
  });

  it('is off unless named, and needs files', () => {
    assert.equal(enabledToolGroups({}).has('files-write'), false);
    assert.equal(enabledToolGroups({ FASTMAIL_TOOLS: 'files' }).has('files-write'), false);
    assert.deepEqual([...enabledToolGroups({ FASTMAIL_TOOLS: 'files, files-write' })], ['files', 'files-write']);
    assert.throws(() => enabledToolGroups({ FASTMAIL_TOOLS: 'files-write' }), (e: any) =>
      e instanceof ConfigError && /files-write needs files as well/.test(e.message));
    assert.throws(() => enabledToolGroups({ FASTMAIL_TOOLS: 'calendar,files-write' }), ConfigError);
  });

  it('lists the write tools with honest annotations', async () => {
    const tools = await list();
    assert.deepEqual(tools.map((t) => t.name), [
      'list_files', 'stat_file', 'read_file', 'find_files', 'write_file', 'create_folder', 'move_file', 'delete_file',
    ]);
    const byName = Object.fromEntries(tools.map((t) => [t.name, t.annotations]));
    const expected = {
      write_file: { readOnlyHint: false, destructiveHint: true, idempotentHint: true, openWorldHint: true },
      create_folder: { readOnlyHint: false, destructiveHint: false, idempotentHint: true, openWorldHint: true },
      move_file: { readOnlyHint: false, destructiveHint: false, idempotentHint: true, openWorldHint: true },
      delete_file: { readOnlyHint: false, destructiveHint: true, idempotentHint: true, openWorldHint: true },
    };
    for (const [name, annotations] of Object.entries(expected)) {
      assert.deepEqual(byName[name], annotations, name);
      assert.deepEqual(annotationsFor(name), annotations, name);
    }
    for (const name of ['list_files', 'stat_file', 'read_file', 'find_files']) assert.equal(byName[name].readOnlyHint, true, name);
    // The confirmation gate is advertised on the overwriting and deleting tools only.
    const confirmable = tools.filter((t) => 'confirm' in (t.inputSchema.properties ?? {})).map((t) => t.name);
    assert.deepEqual(confirmable, ['write_file', 'delete_file']);
  });

  it('is not listed, and its tools are unknown, with FASTMAIL_TOOLS=files', async () => {
    process.env.FASTMAIL_TOOLS = 'files';
    assert.ok(!(await list()).some((t) => t.name === 'write_file'));
    await assert.rejects(() => callTool('delete_file', { path: 'x' }), (e: any) => e.code === ProtocolErrorCode.MethodNotFound);
  });

  it('answers a hidden path with the fixed message, with no network', async () => {
    const fetchMock = mock.method(globalThis, 'fetch', async () => { throw new Error('no network call expected'); });
    try {
      for (const [name, args] of [
        ['write_file', { path: 'obsidianvault/x.md', content: 'x' }],
        ['move_file', { path: 'Documents/x', destination: '%4FbsidianVault/x' }],
        ['delete_file', { path: 'OBSIDIANVAULT' }],
        ['create_folder', { path: 'ObsidianVault/new' }],
      ] as const) {
        await assert.rejects(() => callTool(name, args), (e: any) => e.code === ProtocolErrorCode.InvalidParams && e.message.includes(HIDDEN_PATH_MESSAGE), name);
      }
      assert.equal(fetchMock.mock.calls.length, 0);
    } finally {
      fetchMock.mock.restore();
    }
  });

  it('gates overwrite and delete behind FASTMAIL_REQUIRE_CONFIRM, before any request', async () => {
    process.env.FASTMAIL_REQUIRE_CONFIRM = 'true';
    const fetchMock = mock.method(globalThis, 'fetch', async () => { throw new Error('no network call expected'); });
    try {
      await assert.rejects(() => callTool('delete_file', { path: 'Documents/x.txt' }), invalid(/Confirmation required to delete/));
      await assert.rejects(() => callTool('write_file', { path: 'Documents/x.txt', content: 'x', overwrite: true, expected_etag: '"e"' }),
        invalid(/Confirmation required to overwrite/));
      assert.equal(fetchMock.mock.calls.length, 0);
    } finally {
      fetchMock.mock.restore();
    }
  });

  it('checks the trash folder (with files-write only) and the limits at startup', () => {
    const both = new Set(['files', 'files-write'] as const);
    process.env.FASTMAIL_WEBDAV_TRASH_DIR = 'ObsidianVault/.trash';
    assert.throws(() => preflightToolConfig(both, true), (e: any) => e instanceof ConfigError && /TRASH_DIR must not be inside a hidden path/.test(e.message));
    assert.doesNotThrow(() => preflightToolConfig(new Set(['files'] as const), true));
    delete process.env.FASTMAIL_WEBDAV_TRASH_DIR;
    assert.doesNotThrow(() => preflightToolConfig(both, true));
    process.env.FASTMAIL_MAX_UPLOAD_BYTES = 'eight';
    assert.throws(() => preflightToolConfig(both, true), (e: any) => e instanceof ConfigError && /FASTMAIL_MAX_UPLOAD_BYTES/.test(e.message));
  });
});
