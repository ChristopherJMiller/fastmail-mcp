import { ProtocolError, ProtocolErrorCode } from '@modelcontextprotocol/server';
import { FILES_CONFIG_DEFAULTS, readFilesConfig } from '../config.js';
import { coerceStrictBool } from '../coerce.js';
import { requireConfirmation } from '../confirm.js';
import { guessContentType } from '../file-content.js';
import { WebDAVError } from '../webdav-files-client.js';
import { type ToolContext, type ToolResult, filesConfigFor, jsonResult } from './context.js';
import { PATH_NOTE, mapError, requireClient, toolPath } from './files.js';

// The files-write group: write_file, create_folder, move_file and delete_file.
// Off unless FASTMAIL_TOOLS lists files-write (which needs files too). Every
// rule about paths (validation, hidden paths, traversal) lives in the WebDAV
// client; this module checks arguments and shapes answers.

function uploadCapForDescription(): number {
  try {
    return readFilesConfig().maxUploadBytes;
  } catch {
    // A bad setting is reported at startup and on use; tools/list still works.
    return FILES_CONFIG_DEFAULTS.maxUploadBytes;
  }
}

export function getFilesWriteToolDefinitions(): any[] {
  const cap = uploadCapForDescription();
  return [
    {
      name: 'write_file',
      description: `Write a file to WebDAV file storage (e.g. Fastmail Files), from text (content, stored as UTF-8) or bytes (content_base64): exactly one of the two, at most ${cap} bytes. The parent folder must exist unless create_parents is true. An existing file is never replaced unless overwrite is true AND expected_etag equals the file's current etag (from stat_file or list_files); otherwise nothing is written. Returns the path and the new etag. ${PATH_NOTE}`,
      inputSchema: {
        type: 'object',
        properties: {
          path: { type: 'string', description: 'File to write, e.g. "Documents/notes.txt".' },
          content: { type: 'string', description: 'Text to write, stored as UTF-8. Use this or content_base64.' },
          content_base64: { type: 'string', description: 'Bytes to write, base64-encoded (standard alphabet). Use this or content.' },
          content_type: { type: 'string', description: 'Media type to store, e.g. "text/markdown". Default: from the file extension.' },
          create_parents: { type: 'boolean', description: 'Create missing parent folders. Default false.' },
          overwrite: { type: 'boolean', description: 'Replace an existing file; requires expected_etag. Default false.' },
          expected_etag: { type: 'string', description: 'With overwrite: the etag the file has now, as stat_file or list_files reported it. Refused if the file has changed since.' },
        },
        required: ['path'],
      },
    },
    {
      name: 'create_folder',
      description: `Create a folder in WebDAV file storage. Its parent must exist unless create_parents is true. Refused if anything already exists at the path. ${PATH_NOTE}`,
      inputSchema: {
        type: 'object',
        properties: {
          path: { type: 'string', description: 'Folder to create, e.g. "Documents/Taxes/2026".' },
          create_parents: { type: 'boolean', description: 'Create missing parent folders too. Default false.' },
        },
        required: ['path'],
      },
    },
    {
      name: 'move_file',
      description: `Move or rename a file or folder (a folder moves with everything in it) in WebDAV file storage. Never replaces anything: refused if the destination exists, and a folder cannot move into itself. The destination's parent must exist unless create_parents is true. Also restores something delete_file put in the trash. ${PATH_NOTE}`,
      inputSchema: {
        type: 'object',
        properties: {
          path: { type: 'string', description: 'File or folder to move, e.g. "Documents/draft.txt".' },
          destination: { type: 'string', description: 'Its new path, e.g. "Documents/Final/report.txt".' },
          create_parents: { type: 'boolean', description: 'Create missing parent folders of the destination. Default false.' },
        },
        required: ['path', 'destination'],
      },
    },
    {
      name: 'delete_file',
      description: `Delete a file or folder from WebDAV file storage by moving it into the trash folder, under <UTC timestamp>/<its path>. Nothing is deleted permanently: the result's trashedTo is where it went, and move_file from there restores it. With expected_etag (files only) the delete is refused if the file has changed. ${PATH_NOTE}`,
      inputSchema: {
        type: 'object',
        properties: {
          path: { type: 'string', description: 'File or folder to delete, e.g. "Documents/old.txt".' },
          expected_etag: { type: 'string', description: 'Optional, files only: the etag the file has now (from stat_file or list_files).' },
        },
        required: ['path'],
      },
    },
  ];
}

function invalid(message: string): ProtocolError {
  return new ProtocolError(ProtocolErrorCode.InvalidParams, message);
}

/** A required path argument that names something below the base. */
function targetPath(value: unknown, name: string): string {
  if (value === undefined || value === null) throw invalid(`${name} is required`);
  if (typeof value !== 'string') throw invalid(`${name} must be a string`);
  const path = toolPath(value, true);
  if (path === '') throw invalid(`${name} must name a file or folder below the base, not the base itself`);
  return path;
}

/**
 * Run a path through the client's resolver before anything else, so a hidden
 * path gets the uniform answer before any other argument is looked at, and a
 * malformed one is reported under the caller's argument name.
 */
function precheck(resolve: () => unknown, name: string): void {
  try {
    resolve();
  } catch (error) {
    if (error instanceof Error && error.message.startsWith('remotePath ')) {
      throw invalid(error.message.replace(/^remotePath/, name));
    }
    throw error;
  }
}

function optionalString(value: unknown, name: string): string | undefined {
  if (value === undefined || value === null) return undefined;
  if (typeof value !== 'string') throw invalid(`${name} must be a string`);
  const trimmed = value.trim();
  if (trimmed.length > 512) throw invalid(`${name} is too long`);
  return trimmed === '' ? undefined : trimmed;
}

function tooLarge(bytes: number, cap: number): ProtocolError {
  return invalid(`The file would be ${bytes} bytes; the limit is ${cap} bytes (FASTMAIL_MAX_UPLOAD_BYTES). Nothing was written.`);
}

const BASE64 = /^[A-Za-z0-9+/]*={0,2}$/;

/** The bytes to write, checked against the cap before anything is decoded. */
export function decodeContent(args: any, cap: number): { data: Uint8Array<ArrayBuffer>; fromText: boolean } {
  const hasText = args?.content !== undefined && args?.content !== null;
  const hasBytes = args?.content_base64 !== undefined && args?.content_base64 !== null;
  if (hasText === hasBytes) throw invalid('Pass exactly one of content (text) or content_base64 (bytes).');
  if (hasText) {
    if (typeof args.content !== 'string') throw invalid('content must be a string');
    const bytes = Buffer.byteLength(args.content, 'utf8');
    if (bytes > cap) throw tooLarge(bytes, cap);
    return { data: Buffer.from(args.content, 'utf8'), fromText: true };
  }
  if (typeof args.content_base64 !== 'string') throw invalid('content_base64 must be a string');
  const b64 = args.content_base64.replace(/\s+/g, '');
  if (b64.length % 4 !== 0 || !BASE64.test(b64)) {
    throw invalid('content_base64 is not valid base64 (standard alphabet, with padding).');
  }
  const padding = b64.endsWith('==') ? 2 : b64.endsWith('=') ? 1 : 0;
  const bytes = (b64.length / 4) * 3 - padding;
  if (bytes > cap) throw tooLarge(bytes, cap);
  return { data: Buffer.from(b64, 'base64'), fromText: false };
}

const MEDIA_TYPE = /^[A-Za-z0-9!#$&^_.+-]+\/[A-Za-z0-9!#$&^_.+-]+(\s*;\s*[A-Za-z0-9!#$&^_.+-]+=("[^"\r\n]*"|[A-Za-z0-9!#$&^_.+-]+))*$/;

function contentTypeArg(value: unknown, path: string, fromText: boolean): string {
  const given = optionalString(value, 'content_type');
  if (given === undefined) return guessContentType(path.slice(path.lastIndexOf('/') + 1), fromText);
  if (given.length > 200 || !MEDIA_TYPE.test(given)) throw invalid('content_type must be a media type such as "text/plain; charset=utf-8".');
  return given;
}

// Write refusals carry caller-facing messages that name only the caller's own
// paths; everything else goes through the read tools' mapping.
function mapWriteError(error: unknown, path: string): never {
  if (error instanceof WebDAVError) {
    switch (error.kind) {
      case 'parent_missing':
        throw invalid(error.message.startsWith('Parent folder does not exist')
          ? `${error.message}. Pass create_parents: true to create missing folders.`
          : error.message);
      case 'exists':
      case 'etag_mismatch':
      case 'refused':
        throw invalid(error.message);
      default:
        break;
    }
  }
  mapError(error, path);
}

export async function handleFilesWriteTool(name: string, args: any, ctx: ToolContext): Promise<ToolResult | null> {
  switch (name) {
    case 'write_file': {
      const path = targetPath(args?.path, 'path');
      const client = requireClient(ctx);
      precheck(() => client.resolvePath(path), 'path');
      const overwrite = coerceStrictBool(args?.overwrite, 'overwrite') ?? false;
      const createParents = coerceStrictBool(args?.create_parents, 'create_parents') ?? false;
      const expectedEtag = optionalString(args?.expected_etag, 'expected_etag');
      if (overwrite && expectedEtag === undefined) {
        throw invalid('overwrite: true requires expected_etag, the file\'s current etag (from stat_file or list_files).');
      }
      if (!overwrite && expectedEtag !== undefined) {
        throw invalid('expected_etag is only used with overwrite: true.');
      }
      const { data, fromText } = decodeContent(args, filesConfigFor(ctx).maxUploadBytes);
      const contentType = contentTypeArg(args?.content_type, path, fromText);
      if (overwrite) requireConfirmation(args?.confirm, 'overwrite this file');
      try {
        return jsonResult(await client.writeFile(path, data, { contentType, createParents, overwrite, expectedEtag }));
      } catch (error) {
        mapWriteError(error, path);
      }
    }

    case 'create_folder': {
      const path = targetPath(args?.path, 'path');
      const client = requireClient(ctx);
      precheck(() => client.resolvePath(path), 'path');
      const createParents = coerceStrictBool(args?.create_parents, 'create_parents') ?? false;
      try {
        return jsonResult(await client.createFolder(path, { createParents }));
      } catch (error) {
        mapWriteError(error, path);
      }
    }

    case 'move_file': {
      const path = targetPath(args?.path, 'path');
      const destination = targetPath(args?.destination, 'destination');
      const client = requireClient(ctx);
      precheck(() => client.resolveSubtree(path), 'path');
      precheck(() => client.resolveSubtree(destination), 'destination');
      const createParents = coerceStrictBool(args?.create_parents, 'create_parents') ?? false;
      try {
        return jsonResult(await client.move(path, destination, { createParents }));
      } catch (error) {
        mapWriteError(error, path);
      }
    }

    case 'delete_file': {
      const path = targetPath(args?.path, 'path');
      const client = requireClient(ctx);
      precheck(() => client.resolveSubtree(path), 'path');
      const expectedEtag = optionalString(args?.expected_etag, 'expected_etag');
      requireConfirmation(args?.confirm, 'delete this file or folder (it is moved to the trash folder)');
      const { trashDir } = filesConfigFor(ctx);
      try {
        const result = await client.trash(path, trashDir, { expectedEtag });
        return jsonResult({
          ...result,
          restore: `move_file with path "${result.trashedTo}" and destination "${result.path}"`,
        });
      } catch (error) {
        mapWriteError(error, path);
      }
    }

    default:
      return null;
  }
}
