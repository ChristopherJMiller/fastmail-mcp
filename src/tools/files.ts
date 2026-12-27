import { ProtocolError, ProtocolErrorCode } from '@modelcontextprotocol/server';
import { type PdfLimits, filesConfigOrDefaults } from '../config.js';
import { classifyFile, decodeText, imageMimeType, isPdf, looksLikeText } from '../file-content.js';
import { extractPdfText } from '../pdf-text.js';
import { type FileEntry, WebDAVError, type WebDAVFilesClient } from '../webdav-files-client.js';
import { type ToolContext, type ToolResult, filesConfigFor, jsonResult } from './context.js';

/** Text is shown up to this many bytes; longer files are cut and flagged. */
export const TEXT_MAX_BYTES = 1024 * 1024;
/** Images are returned as image content up to this size; larger ones as metadata. */
export const IMAGE_MAX_BYTES = 4 * 1024 * 1024;

export const PATH_NOTE = 'Paths are relative to the configured WebDAV base (for Fastmail, the root of Files); "" or "/" is the base itself.';

export function getFileToolDefinitions(): any[] {
  const pdf = filesConfigOrDefaults().pdf;
  return [
    {
      name: 'list_files',
      description: `List a folder in WebDAV file storage (e.g. Fastmail Files): each entry's name, path, type (file or directory), size, last-modified time, etag and content type. Directories are listed first. At most 1,000 entries are returned; "truncated" says whether there were more. Read-only. ${PATH_NOTE}`,
      inputSchema: {
        type: 'object',
        properties: {
          path: { type: 'string', description: 'Folder to list, e.g. "Documents/Taxes". Default: the base.' },
        },
      },
    },
    {
      name: 'stat_file',
      description: `Metadata for one file or folder in WebDAV file storage: name, path, type, size, last-modified time, etag and content type. Read-only. ${PATH_NOTE}`,
      inputSchema: {
        type: 'object',
        properties: {
          path: { type: 'string', description: 'File or folder, e.g. "Documents/notes.txt".' },
        },
        required: ['path'],
      },
    },
    {
      name: 'read_file',
      description: `Read a file from WebDAV file storage. Text files are returned as text (up to 1 MiB; longer files are cut and flagged "truncated"), decoded using the declared or detected charset. PNG, JPEG, GIF and WebP images up to 4 MiB are returned as images. PDFs up to ${pdf.maxBytes} bytes are returned as their text, marked by page (at most ${pdf.maxPages} pages and ${pdf.maxChars} characters; "truncated" says whether there was more); a PDF that is scanned, password-protected or unreadable returns metadata and a reason. Other binary files (archives, media, ...) return metadata only. Read-only. ${PATH_NOTE}`,
      inputSchema: {
        type: 'object',
        properties: {
          path: { type: 'string', description: 'File to read, e.g. "Documents/notes.txt".' },
        },
        required: ['path'],
      },
    },
    {
      name: 'find_files',
      description: `Find files and folders by name below a folder in WebDAV file storage. The glob is matched case-insensitively against each entry's name, or against its path relative to the starting folder when the glob contains "/". Supports *, ** (any depth), ?, [abc], [!abc] and {a,b}. The walk is bounded (8 levels deep, 5,000 entries, 1,000 matches, 20 seconds); "truncated" and "truncatedBy" report any bound that cut it short. Read-only. ${PATH_NOTE}`,
      inputSchema: {
        type: 'object',
        properties: {
          glob: { type: 'string', description: 'Name pattern, e.g. "*.pdf", "invoice-202?-*", or with a path: "**/receipts/*.pdf".' },
          path: { type: 'string', description: 'Folder to search below. Default: the base.' },
        },
        required: ['glob'],
      },
    },
  ];
}

/**
 * Lenient path argument: undefined means the base, and surrounding slashes are
 * dropped ("/Documents/" is "Documents"). The client's resolver does all the
 * validation and the hidden-path check.
 */
export function toolPath(value: unknown, required: boolean): string {
  if (value === undefined || value === null) {
    if (required) throw new ProtocolError(ProtocolErrorCode.InvalidParams, 'path is required');
    return '';
  }
  if (typeof value !== 'string') {
    throw new ProtocolError(ProtocolErrorCode.InvalidParams, 'path must be a string');
  }
  const trimmed = value.replace(/^\/+/, '').replace(/\/+$/, '');
  return trimmed === '.' ? '' : trimmed;
}

export function requireClient(ctx: ToolContext): WebDAVFilesClient {
  const client = ctx.getWebDAVClient();
  if (!client) {
    throw new ProtocolError(
      ProtocolErrorCode.InvalidRequest,
      'WebDAV storage not configured. Set FASTMAIL_WEBDAV_URL, FASTMAIL_WEBDAV_USERNAME, and FASTMAIL_WEBDAV_PASSWORD (for Fastmail Files use https://myfiles.fastmail.com/ with a Files-scoped app password).',
    );
  }
  return client;
}

// Caller mistakes become InvalidParams naming the caller's own path; server
// failures pass through as plain errors (redacted by the tools/call wrapper).
export function mapError(error: unknown, path: string): never {
  if (error instanceof WebDAVError) {
    const shown = path === '' ? '(base)' : path;
    switch (error.kind) {
      case 'not_found':
        throw new ProtocolError(ProtocolErrorCode.InvalidParams, `Not found: ${shown}`);
      case 'not_directory':
        throw new ProtocolError(ProtocolErrorCode.InvalidParams, `Not a directory: ${shown}. Use read_file or stat_file for files.`);
      case 'is_directory':
        throw new ProtocolError(ProtocolErrorCode.InvalidParams, `Is a directory: ${shown}. Use list_files for folders.`);
      default:
        break;
    }
  }
  if (error instanceof Error && error.message.startsWith('glob ')) {
    throw new ProtocolError(ProtocolErrorCode.InvalidParams, error.message);
  }
  if (error instanceof Error && error.message.startsWith('remotePath ')) {
    throw new ProtocolError(ProtocolErrorCode.InvalidParams, error.message.replace(/^remotePath/, 'path'));
  }
  throw error;
}

function metadata(entry: FileEntry, extra: Record<string, unknown> = {}): Record<string, unknown> {
  return { ...entry, ...extra };
}

/**
 * A PDF as its text, or, when that cannot be had, the metadata answer every
 * other binary file gets plus a one-line reason. Too big to download is a
 * reason too; the file is then not fetched.
 */
async function readPdfTool(client: WebDAVFilesClient, path: string, entry: FileEntry, limits: PdfLimits): Promise<ToolResult> {
  const fallback = (reason: string) =>
    jsonResult(metadata(entry, { kind: 'binary', shown: false, note: 'binary file not shown', reason: `PDF text not extracted: ${reason}` }));
  const tooBig = `larger than ${limits.maxBytes} bytes (FASTMAIL_PDF_MAX_BYTES)`;
  if (entry.size !== null && entry.size > limits.maxBytes) return fallback(tooBig);
  const { bytes, truncated } = await client.readFile(path, limits.maxBytes);
  if (truncated) return fallback(tooBig);
  const result = await extractPdfText(bytes, limits);
  if (!result.ok) return fallback(result.reason);
  const meta = metadata(entry, {
    kind: 'pdf',
    shown: true,
    pages: result.totalPages,
    pagesRead: result.pagesRead,
    chars: result.text.length,
    truncated: result.truncated,
    ...(result.note && { note: result.note }),
  });
  return {
    content: [
      { type: 'text', text: JSON.stringify(meta, null, 2) },
      { type: 'text', text: result.text },
    ],
  };
}

async function readFileTool(client: WebDAVFilesClient, path: string, pdfLimits: PdfLimits): Promise<ToolResult> {
  const entry = await client.stat(path);
  if (entry.type === 'directory') throw new WebDAVError('is_directory', 'Is a directory');
  if (isPdf(entry.contentType, entry.name)) return readPdfTool(client, path, entry, pdfLimits);
  const kind = classifyFile(entry.contentType, entry.name);

  if (kind === 'binary') {
    return jsonResult(metadata(entry, { kind, shown: false, note: 'binary file not shown' }));
  }

  if (kind === 'image') {
    if (entry.size !== null && entry.size > IMAGE_MAX_BYTES) {
      return jsonResult(metadata(entry, { kind, shown: false, note: `image larger than ${IMAGE_MAX_BYTES} bytes not shown` }));
    }
    const { bytes, truncated, contentType } = await client.readFile(path, IMAGE_MAX_BYTES);
    if (truncated) {
      return jsonResult(metadata(entry, { kind, shown: false, note: `image larger than ${IMAGE_MAX_BYTES} bytes not shown` }));
    }
    const mimeType = imageMimeType(contentType ?? entry.contentType, entry.name) ?? 'image/png';
    return {
      content: [
        { type: 'text', text: JSON.stringify(metadata(entry, { kind, shown: true, bytes: bytes.byteLength }), null, 2) },
        { type: 'image', data: Buffer.from(bytes).toString('base64'), mimeType },
      ],
    };
  }

  const { bytes, truncated, contentType } = await client.readFile(path, TEXT_MAX_BYTES);
  if (kind === 'unknown' && !looksLikeText(bytes)) {
    return jsonResult(metadata(entry, { kind: 'binary', shown: false, note: 'binary file not shown' }));
  }
  const decoded = decodeText(bytes, contentType ?? entry.contentType, truncated);
  const meta = metadata(entry, {
    kind: 'text',
    shown: true,
    encoding: decoded.encoding,
    bytesShown: bytes.byteLength,
    truncated,
    ...(truncated && { note: `only the first ${TEXT_MAX_BYTES} bytes are shown` }),
    ...(decoded.note && { encodingNote: decoded.note }),
  });
  return {
    content: [
      { type: 'text', text: JSON.stringify(meta, null, 2) },
      { type: 'text', text: decoded.text },
    ],
  };
}

export async function handleFileTool(name: string, args: any, ctx: ToolContext): Promise<ToolResult | null> {
  switch (name) {
    case 'list_files': {
      const path = toolPath(args?.path, false);
      const client = requireClient(ctx);
      try {
        return jsonResult(await client.listDirectory(path));
      } catch (error) {
        mapError(error, path);
      }
    }

    case 'stat_file': {
      const path = toolPath(args?.path, true);
      const client = requireClient(ctx);
      try {
        return jsonResult(await client.stat(path));
      } catch (error) {
        mapError(error, path);
      }
    }

    case 'read_file': {
      const path = toolPath(args?.path, true);
      if (path === '') throw new ProtocolError(ProtocolErrorCode.InvalidParams, 'path must name a file');
      const client = requireClient(ctx);
      try {
        return await readFileTool(client, path, filesConfigFor(ctx).pdf);
      } catch (error) {
        mapError(error, path);
      }
    }

    case 'find_files': {
      const glob = args?.glob;
      if (typeof glob !== 'string' || glob === '') {
        throw new ProtocolError(ProtocolErrorCode.InvalidParams, 'glob is required');
      }
      const path = toolPath(args?.path, false);
      const client = requireClient(ctx);
      try {
        return jsonResult(await client.find(glob, path));
      } catch (error) {
        mapError(error, path);
      }
    }

    default:
      return null;
  }
}
