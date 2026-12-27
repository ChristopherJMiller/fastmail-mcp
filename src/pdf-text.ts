// PDF text for read_file. The parsing happens in a worker thread
// (pdf-worker.ts) with V8 resource limits and a wall-clock timeout after which
// the worker is terminated, so a PDF can neither block the event loop nor run
// away with the process. Extractions run one at a time. Every failure is an
// answer with a one-line reason, never an exception.

import { Worker } from 'node:worker_threads';
import type { PdfLimits } from './config.js';
import type { PdfWorkerReply } from './pdf-worker.js';

export type PdfTextResult =
  | {
    ok: true;
    /** Page-marked text, cut at maxChars. */
    text: string;
    totalPages: number;
    /** Pages read: fewer than totalPages when a limit stopped the reading. */
    pagesRead: number;
    /** Whether the text shown is less than the whole document's. */
    truncated: boolean;
    note?: string;
  }
  | { ok: false; reason: string };

/** The worker's V8 heap limit. Bigger PDFs fail cleanly with a memory reason. */
export const PDF_WORKER_HEAP_MB = 160;

export interface PdfWorkerOptions {
  /** The worker script; tests substitute their own. */
  workerUrl?: URL;
  heapMb?: number;
  /** Sees the worker once started (tests watch it exit). */
  onWorker?: (worker: Worker) => void;
}

function defaultWorkerUrl(): URL {
  // dist/pdf-worker.js next to the built module; the .ts when run from source.
  return new URL(import.meta.url.endsWith('.ts') ? './pdf-worker.ts' : './pdf-worker.js', import.meta.url);
}

let queue: Promise<unknown> = Promise.resolve();

/** Extract a PDF's text within `limits`; queued behind any extraction already running. */
export function extractPdfText(bytes: Uint8Array, limits: PdfLimits, options: PdfWorkerOptions = {}): Promise<PdfTextResult> {
  const result = queue.then(() => runWorker(bytes, limits, options));
  queue = result.catch(() => {});
  return result;
}

function failed(reason: string): PdfTextResult {
  return { ok: false, reason };
}

function runWorker(bytes: Uint8Array, limits: PdfLimits, options: PdfWorkerOptions): Promise<PdfTextResult> {
  return new Promise((resolve) => {
    // A private copy, transferred (not cloned) into the worker.
    const data = new Uint8Array(bytes);
    let worker: Worker;
    try {
      worker = new Worker(options.workerUrl ?? defaultWorkerUrl(), {
        workerData: { data, maxPages: limits.maxPages, maxChars: limits.maxChars },
        transferList: [data.buffer],
        resourceLimits: { maxOldGenerationSizeMb: options.heapMb ?? PDF_WORKER_HEAP_MB, maxYoungGenerationSizeMb: 16, stackSizeMb: 4 },
        // Its output is discarded: stdout is the MCP channel in stdio mode.
        stdout: true,
        stderr: true,
        // The parser of untrusted files gets none of the server's settings or credentials.
        env: {},
      });
    } catch {
      resolve(failed('the PDF reader could not be started'));
      return;
    }
    worker.stdout.resume();
    worker.stderr.resume();
    options.onWorker?.(worker);

    let settled = false;
    const finish = (result: PdfTextResult) => {
      if (settled) return;
      settled = true;
      clearTimeout(timer);
      resolve(result);
      void worker.terminate();
    };
    const timer = setTimeout(() => {
      finish(failed(`text extraction took longer than ${limits.timeoutMs / 1000} s (FASTMAIL_PDF_TIMEOUT_MS)`));
    }, limits.timeoutMs);
    worker.once('message', (reply: PdfWorkerReply) => finish(fromReply(reply, limits)));
    worker.once('error', (error: NodeJS.ErrnoException) => {
      finish(failed(error.code === 'ERR_WORKER_OUT_OF_MEMORY'
        ? 'the PDF needs more memory than the reader may use'
        : 'the PDF reader failed'));
    });
    worker.once('exit', () => finish(failed('the PDF reader stopped without an answer')));
  });
}

function fromReply(reply: PdfWorkerReply, limits: PdfLimits): PdfTextResult {
  if (!reply.ok) {
    switch (reply.reason) {
      case 'encrypted':
        return failed('the PDF is password-protected');
      case 'invalid':
        return failed('not a valid PDF (it may be damaged)');
      default:
        return failed(`the PDF could not be read${reply.errorName ? ` (${reply.errorName})` : ''}`);
    }
  }
  const { totalPages, pages } = reply;
  if (!pages.some((page) => page.trim() !== '')) {
    return failed(pages.length === totalPages
      ? `no text layer in its ${totalPages} page(s) (a scan or images only?)`
      : `no text layer in the first ${pages.length} of ${totalPages} pages (a scan or images only?)`);
  }

  // Page markers, so a reader can cite pages.
  const parts = pages.map((page, i) => `--- page ${i + 1} of ${totalPages} ---\n${page}`);
  let text = parts.join('\n\n');
  const notes: string[] = [];
  let truncated = pages.length < totalPages;
  if (text.length > limits.maxChars) {
    let cut = limits.maxChars;
    // Never split a surrogate pair.
    const code = text.charCodeAt(cut - 1);
    if (code >= 0xd800 && code <= 0xdbff) cut--;
    let pageOfCut = 1;
    for (let i = 0, end = 0; i < parts.length; i++) {
      end += parts[i].length + (i > 0 ? 2 : 0);
      if (end >= cut) {
        pageOfCut = i + 1;
        break;
      }
    }
    text = text.slice(0, cut);
    truncated = true;
    notes.push(`Text cut at ${limits.maxChars} characters (FASTMAIL_PDF_MAX_CHARS), in page ${pageOfCut} of ${totalPages}.`);
  } else if (pages.length < totalPages) {
    notes.push(`Only the first ${pages.length} of ${totalPages} pages were read (FASTMAIL_PDF_MAX_PAGES).`);
  }
  const note = notes.join(' ');
  return {
    ok: true,
    text: note ? `${text}\n\n[${note}]` : text,
    totalPages,
    pagesRead: pages.length,
    truncated,
    ...(note && { note }),
  };
}
