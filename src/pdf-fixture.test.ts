// Shared test fixture (no tests of its own): small PDFs written by hand, with
// a correct cross-reference table, so the PDF tests need no binary files.

/** A page content stream that shows one line of text in Helvetica. */
export function textPage(text: string): string {
  const escaped = text.replace(/[\\()]/g, (c) => `\\${c}`);
  return `BT /F1 12 Tf 72 720 Td (${escaped}) Tj ET`;
}

/** A page content stream that only paints a rectangle: no text layer. */
export const DRAWING_PAGE = '0 0 1 rg 72 72 200 200 re f';

/**
 * A PDF with one page per content stream. `needsPassword` adds a Standard
 * security handler whose user password is not empty, so it cannot be opened
 * without one.
 */
export function buildPdf(pages: string[], options: { needsPassword?: boolean } = {}): Uint8Array<ArrayBuffer> {
  const objects: string[] = [];
  const add = (body: string) => objects.push(body);
  add(''); // 1: catalog, filled in below
  add(''); // 2: page tree
  add('<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>'); // 3
  const kids: number[] = [];
  for (const content of pages) {
    add(`<< /Length ${Buffer.byteLength(content, 'latin1')} >>\nstream\n${content}\nendstream`);
    kids.push(add(`<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Resources << /Font << /F1 3 0 R >> >> /Contents ${objects.length} 0 R >>`));
  }
  objects[0] = '<< /Type /Catalog /Pages 2 0 R >>';
  objects[1] = `<< /Type /Pages /Kids [${kids.map((k) => `${k} 0 R`).join(' ')}] /Count ${kids.length} >>`;
  let trailerExtra = '';
  if (options.needsPassword) {
    const id = add(`<< /Filter /Standard /V 1 /R 2 /Length 40 /P -4 /O <${'11'.repeat(32)}> /U <${'22'.repeat(32)}> >>`);
    trailerExtra = ` /Encrypt ${id} 0 R /ID [<${'33'.repeat(16)}> <${'33'.repeat(16)}>]`;
  }
  let out = '%PDF-1.4\n';
  const offsets: number[] = [];
  objects.forEach((body, i) => {
    offsets.push(Buffer.byteLength(out, 'latin1'));
    out += `${i + 1} 0 obj\n${body}\nendobj\n`;
  });
  const xref = Buffer.byteLength(out, 'latin1');
  out += `xref\n0 ${objects.length + 1}\n0000000000 65535 f \n`;
  out += offsets.map((offset) => `${String(offset).padStart(10, '0')} 00000 n \n`).join('');
  out += `trailer\n<< /Size ${objects.length + 1} /Root 1 0 R${trailerExtra} >>\nstartxref\n${xref}\n%%EOF\n`;
  return new Uint8Array(Buffer.from(out, 'latin1'));
}
