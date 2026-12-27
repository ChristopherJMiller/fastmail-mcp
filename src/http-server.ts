// Streamable HTTP transport (HTTP mode, selected by FASTMAIL_HTTP_ADDR).
//
// Routes:
//   GET /healthz  200 "ok", no authentication (for probes)
//   /mcp          MCP over Streamable HTTP, behind the bearer-token check
//   anything else 404
//
// Serving is stateless: each request gets a fresh MCP server instance from the
// factory, so no session state lives between requests. The SDK's
// createMcpHandler serves 2026-07-28 (per-request envelope) traffic and, for
// 2025-era clients, the classic stateless Streamable HTTP idiom (no session
// id; GET and DELETE answer 405).

import { createServer as createNodeServer, type IncomingMessage, type Server as NodeHttpServer, type ServerResponse } from 'node:http';
import { once } from 'node:events';
import { Readable } from 'node:stream';
import { createMcpHandler, type McpServerFactory } from '@modelcontextprotocol/server';
import { redactBearerTokens } from './coerce.js';
import type { AuthOutcome } from './http-auth.js';
import { BASE_REQUEST_BODY_BYTES, type ListenAddress } from './config.js';

export interface HttpAppOptions {
  factory: McpServerFactory;
  authenticate: (request: Request) => Promise<AuthOutcome>;
  log?: (entry: Record<string, unknown>) => void;
  /**
   * Bodies over this are refused with 413. Default BASE_REQUEST_BODY_BYTES;
   * the entry point derives it from FASTMAIL_MAX_UPLOAD_BYTES (requestBodyLimit).
   */
  maxRequestBodyBytes?: number;
}

export interface HttpApp {
  fetch: (request: Request) => Promise<Response>;
  close: () => Promise<void>;
}

function textResponse(status: number, body: string, headers: Record<string, string> = {}): Response {
  return new Response(body, { status, headers: { 'content-type': 'text/plain; charset=utf-8', ...headers } });
}

/** The web-standard core: routing, the token gate, and the MCP handler. */
export function createHttpApp(options: HttpAppOptions): HttpApp {
  const log = options.log ?? (() => {});
  const mcp = createMcpHandler(options.factory, {
    maxRequestBodySize: options.maxRequestBodyBytes ?? BASE_REQUEST_BODY_BYTES,
    onerror: (error) => log({ event: 'mcp_error', error: redactBearerTokens(error.message) }),
    logger: {
      debug: () => {},
      warn: (...args: unknown[]) => log({ event: 'sdk_warn', message: redactBearerTokens(args.map(String).join(' ')) }),
    },
  });

  const fetchHandler = async (request: Request): Promise<Response> => {
    const { pathname } = new URL(request.url);
    if (pathname === '/healthz') {
      if (request.method !== 'GET' && request.method !== 'HEAD') return textResponse(405, 'method not allowed', { allow: 'GET, HEAD' });
      return textResponse(200, request.method === 'HEAD' ? '' : 'ok');
    }
    if (pathname !== '/mcp') return textResponse(404, 'not found');

    // The token is checked before the body is read or any server is built.
    const auth = await options.authenticate(request);
    if (!auth.ok) {
      log({ event: 'auth_denied', method: request.method, reason: auth.reason });
      return auth.response;
    }
    return mcp.fetch(request, { authInfo: auth.authInfo });
  };

  return {
    fetch: async (request) => {
      try {
        return await fetchHandler(request);
      } catch (error) {
        log({ event: 'request_error', error: redactBearerTokens(error instanceof Error ? error.message : String(error)) });
        return textResponse(500, 'internal server error');
      }
    },
    close: () => mcp.close(),
  };
}

function toWebRequest(req: IncomingMessage, signal: AbortSignal): Request {
  // Only the path is used for routing; the Host header is not trusted for anything.
  const url = new URL(req.url ?? '/', 'http://localhost');
  const headers = new Headers();
  for (const [name, value] of Object.entries(req.headers)) {
    if (Array.isArray(value)) for (const v of value) headers.append(name, v);
    else if (value !== undefined) headers.set(name, value);
  }
  const method = req.method ?? 'GET';
  const hasBody = method !== 'GET' && method !== 'HEAD';
  return new Request(url, {
    method,
    headers,
    signal,
    ...(hasBody && { body: Readable.toWeb(req) as ReadableStream<Uint8Array>, duplex: 'half' }),
  } as RequestInit);
}

async function writeWebResponse(res: ServerResponse, response: Response): Promise<void> {
  const headers: Record<string, string | string[]> = {};
  response.headers.forEach((value, name) => {
    headers[name] = value;
  });
  const setCookies = response.headers.getSetCookie();
  if (setCookies.length > 0) headers['set-cookie'] = setCookies;
  // An empty statusText (the usual case for a constructed Response) lets
  // node fill in the standard reason phrase.
  if (response.statusText) res.writeHead(response.status, response.statusText, headers);
  else res.writeHead(response.status, headers);
  if (!response.body) {
    res.end();
    return;
  }
  // Streamed, so SSE frames reach the client as they are produced.
  for await (const chunk of response.body as unknown as AsyncIterable<Uint8Array>) {
    if (res.destroyed) break;
    if (!res.write(chunk)) await once(res, 'drain');
  }
  res.end();
}

/** Serve the app on a node:http server. Resolves once listening. */
export async function startHttpServer(app: HttpApp, address: ListenAddress, log: (entry: Record<string, unknown>) => void = () => {}): Promise<NodeHttpServer> {
  const server = createNodeServer((req, res) => {
    const controller = new AbortController();
    res.on('close', () => {
      if (!res.writableFinished) controller.abort();
    });
    const started = Date.now();
    void (async () => {
      try {
        const response = await app.fetch(toWebRequest(req, controller.signal));
        await writeWebResponse(res, response);
        const path = (req.url ?? '/').split('?')[0];
        if (path !== '/healthz') {
          log({ event: 'request', method: req.method, path, status: response.status, ms: Date.now() - started });
        }
      } catch (error) {
        log({ event: 'response_error', error: redactBearerTokens(error instanceof Error ? error.message : String(error)) });
        if (!res.headersSent) res.writeHead(500, { 'content-type': 'text/plain' });
        res.end();
      }
    })();
  });
  server.headersTimeout = 30_000;
  server.requestTimeout = 120_000;
  // Longer than a typical proxy idle timeout, so the proxy closes idle
  // keep-alive connections first.
  server.keepAliveTimeout = 65_000;
  server.listen(address.port, address.host);
  await once(server, 'listening');
  return server;
}
