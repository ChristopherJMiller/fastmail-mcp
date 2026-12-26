import { afterEach, beforeEach, describe, it, mock } from 'node:test';
import assert from 'node:assert/strict';
import { ProtocolErrorCode } from '@modelcontextprotocol/server';
import { HIDDEN_PATH_MESSAGE, HiddenPathError, HiddenPaths, parseHiddenPaths } from './webdav-paths.js';
import { WebDAVFilesClient } from './webdav-files-client.js';
import { server } from './index.js';

describe('HiddenPaths matching', () => {
  const hidden = new HiddenPaths(['ObsidianVault']);

  const hiddenCases: Array<[string, string]> = [
    ['exact name', 'ObsidianVault'],
    ['lower case', 'obsidianvault'],
    ['upper case', 'OBSIDIANVAULT'],
    ['mixed case', 'oBsIdIaNvAuLt'],
    ['trailing slash', 'ObsidianVault/'],
    ['leading ./', './ObsidianVault'],
    ['a file below it', 'ObsidianVault/note.md'],
    ['a nested path below it', 'ObsidianVault/Projects/2026/plan.md'],
    ['a nested path in another case', 'obsidianVAULT/projects/Plan.md'],
    ['percent-encoded letter', '%4FbsidianVault'],
    ['lower-case percent escape', '%4fbsidianvault/x.md'],
    ['double percent-encoding', '%254FbsidianVault'],
    ['percent-encoded inner letter', 'Obsidian%56ault/x'],
    ['percent-encoded slash inside one segment', 'ObsidianVault%2Fnote.md'],
    ['backslash separator', 'ObsidianVault\\note.md'],
    ['trailing space', 'ObsidianVault '],
    ['trailing dot', 'ObsidianVault.'],
    ['dot-dot back into it', 'Docs/../ObsidianVault'],
    ['encoded dot-dot back into it', 'Docs/%2e%2e/ObsidianVault/x.md'],
    ['encoded dot-dot below it', 'ObsidianVault/%2e%2e/Docs'],
    ['segments array', ['ObsidianVault', 'a.md'] as any],
  ];
  for (const [label, path] of hiddenCases) {
    it(`hides ${label}: ${JSON.stringify(path)}`, () => {
      assert.equal(hidden.isHidden(path), true);
    });
  }

  const visibleCases: Array<[string, string]> = [
    ['the base', ''],
    ['a longer name', 'ObsidianVault2'],
    ['a plural', 'ObsidianVaults/x.md'],
    ['a prefix of the name', 'Obsidian'],
    ['the name with a prefix', 'MyObsidianVault'],
    ['the same name nested elsewhere (a different path)', 'Docs/ObsidianVault'],
    // Lookalikes are different names to the server, so they are not hidden.
    ['a Cyrillic O lookalike', 'ОbsidianVault'],
    ['a full-width O lookalike', 'ＯbsidianVault'],
    ['a zero-width space inside', 'Obsidian​Vault'],
  ];
  for (const [label, path] of visibleCases) {
    it(`does not hide ${label}: ${JSON.stringify(path)}`, () => {
      assert.equal(hidden.isHidden(path), false);
    });
  }

  it('matches composed and decomposed Unicode as the same name', () => {
    const accented = new HiddenPaths(['Café']); // NFC é
    assert.equal(accented.isHidden('Café/menu.txt'), true); // NFD e + combining acute
    assert.equal(accented.isHidden('CAFÉ'), true);
    assert.equal(accented.isHidden('Cafe'), false);
  });

  it('hides a nested path and what is below it, but not its parent or siblings', () => {
    const nested = new HiddenPaths(['Archive/Private']);
    assert.equal(nested.isHidden('Archive'), false);
    assert.equal(nested.isHidden('Archive/Public'), false);
    assert.equal(nested.isHidden('Archive/Private'), true);
    assert.equal(nested.isHidden('archive/PRIVATE/2025/x.pdf'), true);
    assert.equal(nested.isHidden('Archive%2FPrivate'), true);
  });

  it('hides nothing when empty', () => {
    assert.equal(new HiddenPaths().isHidden('ObsidianVault'), false);
  });
});

describe('parseHiddenPaths', () => {
  it('is empty when unset or blank', () => {
    assert.equal(parseHiddenPaths(undefined).size, 0);
    assert.equal(parseHiddenPaths('  ').size, 0);
  });

  it('parses a comma list, ignoring surrounding slashes and blank entries', () => {
    const hidden = parseHiddenPaths(' ObsidianVault , /Archive/Private/ ,, ');
    assert.equal(hidden.isHidden('obsidianvault/x'), true);
    assert.equal(hidden.isHidden('archive/private'), true);
    assert.equal(hidden.isHidden('archive'), false);
  });

  for (const bad of ['/', '//', 'a/../b', '.', 'a//b', 'a/./b', 'a\\b']) {
    it(`rejects ${JSON.stringify(bad)}`, () => {
      assert.throws(() => parseHiddenPaths(bad), /FASTMAIL_WEBDAV_HIDDEN_PATHS/);
    });
  }
});

describe('WebDAVFilesClient.resolvePath', () => {
  const client = new WebDAVFilesClient({
    baseUrl: 'https://files.example.com/dav/',
    username: 'user@example.com',
    password: 'pw-example',
    hiddenPaths: new HiddenPaths(['ObsidianVault']),
  });

  it('returns validated segments for visible paths', () => {
    assert.deepEqual(client.resolvePath('Docs/a.txt'), ['Docs', 'a.txt']);
  });

  it('names the base only when allowed', () => {
    assert.deepEqual(client.resolvePath('', { allowBase: true }), []);
    assert.throws(() => client.resolvePath(''), /required/);
  });

  for (const path of ['ObsidianVault', 'obsidianvault/x.md', 'ObsidianVault/', './ObsidianVault', '%4FbsidianVault', 'ObsidianVault/a/b/c.md']) {
    it(`refuses ${JSON.stringify(path)} with the fixed message`, () => {
      assert.throws(() => client.resolvePath(path), (e: any) => e instanceof HiddenPathError && e.message === HIDDEN_PATH_MESSAGE);
    });
  }

  it('still rejects malformed visible paths with the validator message', () => {
    assert.throws(() => client.resolvePath('../x'), /must not contain/);
  });
});

describe('uploadBuffer and save_attachment_to_webdav honour hidden paths', () => {
  it('uploadBuffer refuses a hidden destination before any request', async () => {
    const client = new WebDAVFilesClient({
      baseUrl: 'https://files.example.com/dav/',
      username: 'user@example.com',
      password: 'pw-example',
      hiddenPaths: new HiddenPaths(['ObsidianVault']),
    });
    const dav = {
      createObject: mock.fn(async () => new Response(null, { status: 201 })),
      davRequest: mock.fn(async ({ init }: any) => [{ status: init.method === 'PROPFIND' ? 404 : 201 }]),
    };
    (client as any).dav = dav;
    for (const path of ['ObsidianVault/x.pdf', 'OBSIDIANVAULT/sub/x.pdf', '%4FbsidianVault/x.pdf']) {
      await assert.rejects(() => client.uploadBuffer(Buffer.from('x'), path), HiddenPathError);
    }
    assert.equal(dav.createObject.mock.calls.length, 0);
    assert.equal(dav.davRequest.mock.calls.length, 0);
    await client.uploadBuffer(Buffer.from('x'), 'Docs/x.pdf');
    assert.equal(dav.createObject.mock.calls.length, 1);
  });

  const keys = [
    'FASTMAIL_API_TOKEN', 'FASTMAIL_TOOLS', 'FASTMAIL_WEBDAV_URL', 'FASTMAIL_WEBDAV_USERNAME',
    'FASTMAIL_WEBDAV_PASSWORD', 'FASTMAIL_WEBDAV_HIDDEN_PATHS',
  ];
  let saved: Map<string, string | undefined>;
  beforeEach(() => { saved = new Map(keys.map((k) => [k, process.env[k]])); });
  afterEach(() => {
    for (const [k, v] of saved) {
      if (v === undefined) delete process.env[k];
      else process.env[k] = v;
    }
  });

  it('save_attachment_to_webdav refuses a hidden destination before fetching the attachment', async () => {
    process.env.FASTMAIL_API_TOKEN = 'dummy-token-value';
    delete process.env.FASTMAIL_TOOLS;
    process.env.FASTMAIL_WEBDAV_URL = 'https://files.example.com/';
    process.env.FASTMAIL_WEBDAV_USERNAME = 'user@example.com';
    process.env.FASTMAIL_WEBDAV_PASSWORD = 'pw-example';
    process.env.FASTMAIL_WEBDAV_HIDDEN_PATHS = 'ObsidianVault';
    const fetchMock = mock.method(globalThis, 'fetch', async () => {
      throw new Error('no network call expected');
    });
    try {
      const handler = (server as any)._requestHandlers.get('tools/call');
      await assert.rejects(
        () => handler(
          { method: 'tools/call', params: { name: 'save_attachment_to_webdav', arguments: { emailId: 'e1', attachmentId: 'a1', remotePath: 'obsidianvault/inbox/x.pdf' } } },
          { mcpReq: { requestState: () => undefined } },
        ),
        (e: any) => e.code === ProtocolErrorCode.InvalidParams && e.message.includes(HIDDEN_PATH_MESSAGE),
      );
      assert.equal(fetchMock.mock.calls.length, 0);
    } finally {
      fetchMock.mock.restore();
    }
  });
});
