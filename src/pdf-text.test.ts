import { describe, it } from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import type { Worker } from 'node:worker_threads';
import { FILES_CONFIG_DEFAULTS, type PdfLimits } from './config.js';
import { extractPdfText } from './pdf-text.js';
import { DRAWING_PAGE, buildPdf, textPage } from './pdf-fixture.test.js';

const limits = (overrides: Partial<PdfLimits> = {}): PdfLimits => ({ ...FILES_CONFIG_DEFAULTS.pdf, ...overrides });

/** A worker script given as a data: URL (an ES module). */
const scriptUrl = (source: string) => new URL(`data:text/javascript,${encodeURIComponent(source)}`);

describe('extractPdfText', () => {
  it('returns the text of every page, marked by page', async () => {
    const result = await extractPdfText(buildPdf([textPage('Hello PDF world'), textPage('Second (page)')]), limits());
    assert.deepEqual(result, {
      ok: true,
      text: '--- page 1 of 2 ---\nHello PDF world\n\n--- page 2 of 2 ---\nSecond (page)',
      totalPages: 2,
      pagesRead: 2,
      truncated: false,
    });
  });

  it('gives a reason, not text, for a PDF without a text layer', async () => {
    const result = await extractPdfText(buildPdf([DRAWING_PAGE, DRAWING_PAGE]), limits());
    assert.deepEqual(result, { ok: false, reason: 'no text layer in its 2 page(s) (a scan or images only?)' });
  });

  it('gives a reason for a file that is not a PDF, or a damaged one', async () => {
    for (const bytes of [Buffer.from('just some text, no PDF here'), Buffer.from('%PDF-1.7 not really'), buildPdf([textPage('x')]).subarray(0, 60)]) {
      const result = await extractPdfText(bytes, limits());
      assert.equal(result.ok, false);
      assert.match((result as { reason: string }).reason, /not a valid PDF|could not be read/);
    }
  });

  it('gives a reason for a password-protected PDF', async () => {
    const result = await extractPdfText(buildPdf([textPage('secret')], { needsPassword: true }), limits());
    assert.deepEqual(result, { ok: false, reason: 'the PDF is password-protected' });
  });

  it('reads at most maxPages pages and says so', async () => {
    const pdf = buildPdf(['one', 'two', 'three', 'four', 'five'].map(textPage));
    const result = await extractPdfText(pdf, limits({ maxPages: 2 }));
    assert.equal(result.ok, true);
    if (!result.ok) return;
    assert.equal(result.totalPages, 5);
    assert.equal(result.pagesRead, 2);
    assert.equal(result.truncated, true);
    assert.equal(result.note, 'Only the first 2 of 5 pages were read (FASTMAIL_PDF_MAX_PAGES).');
    assert.match(result.text, /--- page 2 of 5 ---\ntwo\n\n\[Only the first 2 of 5 pages were read/);
    assert.doesNotMatch(result.text, /three/);
  });

  it('cuts the text at maxChars, stops reading pages, and says where', async () => {
    const pdf = buildPdf(['A'.repeat(40), 'B'.repeat(40), 'C'.repeat(40)].map(textPage));
    const result = await extractPdfText(pdf, limits({ maxChars: 50 }));
    assert.equal(result.ok, true);
    if (!result.ok) return;
    const [shown, trailer] = result.text.split('\n\n[');
    assert.equal(shown.length, 50);
    assert.equal(shown, `--- page 1 of 3 ---\n${'A'.repeat(30)}`);
    assert.equal(result.note, 'Text cut at 50 characters (FASTMAIL_PDF_MAX_CHARS), in page 1 of 3.');
    assert.equal(trailer, `${result.note}]`);
    assert.equal(result.truncated, true);
    assert.ok(result.pagesRead < 3, 'stopped reading once past the cap');
  });

  it('never splits a surrogate pair at the cut', async () => {
    const reply = { ok: true, totalPages: 1, pages: ['ab\u{1F600}cd'] };
    const result = await extractPdfText(new Uint8Array(1), limits({ maxChars: 22 }), {
      workerUrl: scriptUrl(`import { parentPort } from 'node:worker_threads'; parentPort.postMessage(${JSON.stringify(reply)});`),
    });
    assert.ok(result.ok);
    // "--- page 1 of 1 ---\n" is 20 characters; 22 would end inside the emoji.
    assert.equal(result.ok && result.text.split('\n\n[')[0], '--- page 1 of 1 ---\nab');
  });

  describe('the time limit', () => {
    it('terminates a worker that never answers, without blocking the event loop', async () => {
      let exited: Promise<number> | undefined;
      let ticks = 0;
      const ticker = setInterval(() => { ticks++; }, 10);
      const started = Date.now();
      try {
        const result = await extractPdfText(buildPdf([textPage('x')]), limits({ timeoutMs: 300 }), {
          workerUrl: scriptUrl('for (;;) {}'),
          onWorker: (worker: Worker) => { exited = new Promise((resolve) => worker.once('exit', resolve)); },
        });
        assert.deepEqual(result, { ok: false, reason: 'text extraction took longer than 0.3 s (FASTMAIL_PDF_TIMEOUT_MS)' });
      } finally {
        clearInterval(ticker);
      }
      const elapsed = Date.now() - started;
      assert.ok(elapsed >= 290 && elapsed < 5000, String(elapsed));
      assert.ok(ticks >= 10, `the event loop ran only ${ticks} times while the worker spun`);
      // Terminated, not left spinning.
      assert.ok(exited);
      assert.equal(typeof await exited, 'number');
    });

    it('applies to the real reader too', async () => {
      const result = await extractPdfText(buildPdf([textPage('x')]), limits({ timeoutMs: 1 }));
      assert.deepEqual(result, { ok: false, reason: 'text extraction took longer than 0.001 s (FASTMAIL_PDF_TIMEOUT_MS)' });
    });
  });

  it('reports a worker that runs out of memory', async () => {
    const result = await extractPdfText(new Uint8Array(1), limits(), {
      heapMb: 8,
      workerUrl: scriptUrl('const keep = []; for (;;) keep.push(new Array(1e5).fill({ x: 1 }));'),
    });
    assert.deepEqual(result, { ok: false, reason: 'the PDF needs more memory than the reader may use' });
  });

  it('gives the worker none of the server\'s environment', async () => {
    process.env.FASTMAIL_WEBDAV_PASSWORD_TEST_ONLY = 'pw-example';
    try {
      const result = await extractPdfText(new Uint8Array(1), limits(), {
        workerUrl: scriptUrl(`import { parentPort } from 'node:worker_threads';
          parentPort.postMessage({ ok: true, totalPages: 1, pages: [JSON.stringify(Object.keys(process.env))] });`),
      });
      assert.ok(result.ok);
      assert.equal(result.ok && result.text, '--- page 1 of 1 ---\n[]');
    } finally {
      delete process.env.FASTMAIL_WEBDAV_PASSWORD_TEST_ONLY;
    }
  });

  it('takes fetch away from the reader before pdf.js loads, and gives it no URLs', () => {
    const source = readFileSync(new URL('./pdf-worker.ts', import.meta.url), 'utf8');
    const fetchGone = source.indexOf('globalThis.fetch =');
    assert.ok(fetchGone > 0 && fetchGone < source.indexOf("await import('unpdf')"), 'fetch is replaced before unpdf is imported');
    assert.doesNotMatch(source, /^import .*unpdf/m, 'a static import would load pdf.js before fetch is replaced');
    for (const option of ['standardFontDataUrl', 'cMapUrl', 'iccUrl', 'wasmUrl']) {
      assert.match(source, new RegExp(`${option}: undefined`), option);
    }
    assert.match(source, /useSystemFonts: false/);
    assert.match(source, /disableFontFace: true/);
  });

  it('runs extractions one at a time, each to its own answer', async () => {
    const [a, b] = await Promise.all([
      extractPdfText(buildPdf([textPage('first')]), limits()),
      extractPdfText(buildPdf([textPage('second')]), limits()),
    ]);
    assert.ok(a.ok && a.text.endsWith('first'));
    assert.ok(b.ok && b.text.endsWith('second'));
  });
});
