// PDF text extraction, run in a worker thread by pdf-text.ts, so a large or
// hostile PDF can neither block the server's event loop nor outlive its time
// limit (the worker is terminated). Gets { data, maxPages, maxChars } as
// workerData, the bytes transferred, and posts one PdfWorkerReply.
import { parentPort, workerData } from 'node:worker_threads';

// No network from here, whatever the PDF asks for: fetch is gone before
// pdf.js loads, and no URL (fonts, CMaps, wasm) is ever given to it.
globalThis.fetch = (() => Promise.reject(new Error('network access is disabled in the PDF worker'))) as typeof fetch;
// pdf.js reports problems on the console. The parent discards this worker's
// stdio anyway (stdout is the MCP channel in stdio mode); this is belt and braces.
for (const method of ['log', 'info', 'warn', 'error', 'debug'] as const) console[method] = () => {};

export interface PdfWorkerInput {
  data: Uint8Array;
  maxPages: number;
  maxChars: number;
}

export type PdfWorkerReply =
  | { ok: true; totalPages: number; pages: string[] }
  | { ok: false; reason: 'encrypted' | 'invalid' | 'error'; errorName?: string };

// Everything that could load a resource is off: no system or standard fonts,
// no CMaps, no wasm decoders, no streaming or range requests, no font faces.
const DOCUMENT_OPTIONS = {
  useSystemFonts: false,
  disableFontFace: true,
  standardFontDataUrl: undefined,
  cMapUrl: undefined,
  iccUrl: undefined,
  wasmUrl: undefined,
  useWasm: false,
  useWorkerFetch: false,
  isOffscreenCanvasSupported: false,
  isImageDecoderSupported: false,
  enableXfa: false,
  disableAutoFetch: true,
  disableStream: true,
  disableRange: true,
  stopAtErrors: false,
  verbosity: 0,
};

/** Collapse runs of spaces without losing line breaks; at most one blank line. */
function normalize(text: string): string {
  return text.replace(/[^\S\n]+/g, ' ').replace(/ ?\n ?/g, '\n').replace(/\n{3,}/g, '\n\n').trim();
}

function failure(error: unknown): PdfWorkerReply {
  const name = (error as { name?: unknown })?.name;
  if (name === 'PasswordException') return { ok: false, reason: 'encrypted' };
  if (name === 'InvalidPDFException') return { ok: false, reason: 'invalid' };
  // Only the error's name: pdf.js messages can quote bytes of the file.
  return { ok: false, reason: 'error', ...(typeof name === 'string' && { errorName: name.slice(0, 60) }) };
}

async function run(input: PdfWorkerInput): Promise<PdfWorkerReply> {
  const { extractText, getDocumentProxy } = await import('unpdf');
  let pdf: Awaited<ReturnType<typeof getDocumentProxy>>;
  try {
    pdf = await getDocumentProxy(input.data, DOCUMENT_OPTIONS);
  } catch (error) {
    return failure(error);
  }
  try {
    const pages: string[] = [];
    let chars = 0;
    const last = Math.min(pdf.numPages, input.maxPages);
    // Stop as soon as there is more text than can be shown.
    for (let n = 1; n <= last && chars <= input.maxChars; n++) {
      const { text } = await extractText(pdf, { pages: [n] });
      const page = normalize(text[0] ?? '');
      pages.push(page);
      chars += page.length;
    }
    return { ok: true, totalPages: pdf.numPages, pages };
  } catch (error) {
    return failure(error);
  } finally {
    await pdf.loadingTask.destroy().catch(() => {});
  }
}

const reply = await run(workerData as PdfWorkerInput).catch(failure);
parentPort?.postMessage(reply);
