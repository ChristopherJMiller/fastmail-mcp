// Shared test fixture (no tests of its own): an in-process WebDAV server that
// behaves like Fastmail Files (case-insensitive names), with a small tree.
// Besides GET and PROPFIND it serves PUT, MKCOL and MOVE, with switchable
// precondition handling (If-None-Match, If-Match, Overwrite) to model a
// server that ignores those headers. DELETE is never served.
import { createServer, type IncomingMessage, type Server, type ServerResponse } from 'node:http';
import type { AddressInfo } from 'node:net';
import { WebDAVFilesClient } from './webdav-files-client.js';
import { parseHiddenPaths } from './webdav-paths.js';
import { TEXT_MAX_BYTES } from './tools/files.js';
import { DRAWING_PAGE, buildPdf, textPage } from './pdf-fixture.test.js';

export interface Node {
  type: 'file' | 'directory';
  body?: Buffer;
  contentType?: string;
  /** Set by PUT; otherwise derived from the name. */
  etag?: string;
}

export interface LoggedRequest {
  method: string;
  /** Decoded, lower-cased path below /dav/. */
  path: string;
  headers: IncomingMessage['headers'];
}

export const PNG_1PX = Buffer.from(
  '89504e470d0a1a0a0000000d4948445200000001000000010806000000' +
  '1f15c4890000000d49444154789c6360000002000154a24f5d0000000049454e44ae426082',
  'hex',
);

export function buildTree(): Map<string, { name: string[]; node: Node }> {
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
  file('Documents/letter.pdf', buildPdf([textPage('Dear reader,'), textPage('Kind regards')]), 'application/pdf');
  file('Documents/scan.pdf', buildPdf([DRAWING_PAGE]), 'application/octet-stream');
  file('Documents/typed', buildPdf([textPage('No extension')]), 'application/pdf');
  file('Documents/archive.zip', Buffer.from([0x50, 0x4b, 0x03, 0x04]), 'application/zip');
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

export class FakeDav {
  server!: Server;
  base = '';
  tree = buildTree();
  /** Every request as "METHOD path" with the decoded, lower-cased path. */
  log: string[] = [];
  /** Every request with its headers. */
  requests: LoggedRequest[] = [];
  delayMs = 0;
  /** Whether If-None-Match, If-Match and Overwrite: F are honoured (Fastmail's behaviour is unverified). */
  honourPreconditions = true;
  /** Whether PUT answers with an ETag header. */
  etagOnPut = true;
  /** Runs when a request arrives, before it is served: to simulate a concurrent change. */
  onRequest: ((method: string, path: string) => void) | null = null;
  private version = 0;

  reset() {
    this.tree = buildTree();
    this.log = [];
    this.requests = [];
    this.delayMs = 0;
    this.honourPreconditions = true;
    this.etagOnPut = true;
    this.onRequest = null;
  }

  /** The current entry at a path (case-insensitive), or undefined. */
  get(path: string) {
    return this.tree.get(path.toLowerCase());
  }

  etagOf(name: string[], node: Node) {
    return node.etag ?? `"etag-${name.join('-')}"`;
  }

  /** Put a file straight into the tree (a change made by someone else). */
  setFile(path: string, body: string, contentType = 'text/plain') {
    this.tree.set(path.toLowerCase(), {
      name: path.split('/'),
      node: { type: 'file', body: Buffer.from(body), contentType, etag: `"v${++this.version}"` },
    });
  }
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
      + `<d:getetag>${xmlEscape(this.etagOf(name, node))}</d:getetag>`
      + (isDir ? '' : `<d:getcontenttype>${xmlEscape(node.contentType!)}</d:getcontenttype>`)
      + '</d:prop><d:status>HTTP/1.1 200 OK</d:status></d:propstat></d:response>';
  }

  private async handle(req: IncomingMessage, res: ServerResponse) {
    const chunks: Buffer[] = [];
    for await (const chunk of req) chunks.push(chunk as Buffer);
    const body = Buffer.concat(chunks);
    const url = new URL(req.url ?? '/', 'http://x');
    if (!url.pathname.startsWith('/dav/')) {
      res.writeHead(404).end();
      return;
    }
    const segments = url.pathname.slice('/dav/'.length).split('/').filter(Boolean).map(decodeURIComponent);
    const key = segments.join('/').toLowerCase();
    this.log.push(`${req.method} ${key}`);
    this.requests.push({ method: req.method ?? '', path: key, headers: req.headers });
    if (this.delayMs) await new Promise((r) => setTimeout(r, this.delayMs));
    if (req.headers.authorization !== this.auth) {
      res.writeHead(401).end();
      return;
    }
    this.onRequest?.(req.method ?? '', key);
    if (req.method === 'PUT' || req.method === 'MKCOL' || req.method === 'MOVE' || req.method === 'DELETE') {
      this.write(req, res, segments, key, body);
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

  private isFolder(key: string) {
    return this.tree.get(key)?.node.type === 'directory';
  }

  private write(req: IncomingMessage, res: ServerResponse, segments: string[], key: string, body: Buffer) {
    const found = this.tree.get(key);
    const parentKey = segments.slice(0, -1).join('/').toLowerCase();
    const ifMatch = req.headers['if-match'];
    switch (req.method) {
      case 'PUT': {
        if (found?.node.type === 'directory') return void res.writeHead(405).end();
        if (!this.isFolder(parentKey)) return void res.writeHead(409).end();
        if (this.honourPreconditions) {
          if (req.headers['if-none-match'] === '*' && found) return void res.writeHead(412).end();
          if (ifMatch && (!found || this.etagOf(found.name, found.node) !== ifMatch)) return void res.writeHead(412).end();
        }
        const etag = `"v${++this.version}"`;
        this.tree.set(key, {
          name: found?.name ?? segments,
          node: { type: 'file', body, contentType: req.headers['content-type'] ?? 'application/octet-stream', etag },
        });
        res.writeHead(found ? 204 : 201, this.etagOnPut ? { etag } : {}).end();
        return;
      }
      case 'MKCOL': {
        if (found) return void res.writeHead(405).end();
        if (!this.isFolder(parentKey)) return void res.writeHead(409).end();
        this.tree.set(key, { name: segments, node: { type: 'directory' } });
        res.writeHead(201).end();
        return;
      }
      case 'MOVE': {
        if (!found) return void res.writeHead(404).end();
        let destination: URL;
        try {
          destination = new URL(String(req.headers.destination));
        } catch {
          return void res.writeHead(400).end();
        }
        if (destination.origin !== new URL(this.base).origin || !destination.pathname.startsWith('/dav/')) {
          return void res.writeHead(502).end();
        }
        const destSegments = destination.pathname.slice('/dav/'.length).split('/').filter(Boolean).map(decodeURIComponent);
        const destKey = destSegments.join('/').toLowerCase();
        if (destKey === key || destKey.startsWith(`${key}/`)) return void res.writeHead(403).end();
        const existing = this.tree.get(destKey);
        if (existing && this.honourPreconditions && req.headers.overwrite === 'F') return void res.writeHead(412).end();
        if (this.honourPreconditions && ifMatch && this.etagOf(found.name, found.node) !== ifMatch) return void res.writeHead(412).end();
        if (!this.isFolder(destSegments.slice(0, -1).join('/').toLowerCase())) return void res.writeHead(409).end();
        // A server that ignores Overwrite: F replaces what was there.
        for (const k of Array.from(this.tree.keys())) if (k === destKey || k.startsWith(`${destKey}/`)) this.tree.delete(k);
        for (const [k, entry] of Array.from(this.tree.entries())) {
          if (k !== key && !k.startsWith(`${key}/`)) continue;
          this.tree.delete(k);
          this.tree.set(destKey + k.slice(key.length), { name: [...destSegments, ...entry.name.slice(found.name.length)], node: entry.node });
        }
        res.writeHead(existing ? 204 : 201).end();
        return;
      }
      default:
        // DELETE: this server never deletes; tests assert it is never sent.
        res.writeHead(403).end();
    }
  }
}
