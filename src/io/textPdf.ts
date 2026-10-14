// A small PDF writer for text documents: headings, wrapped paragraphs and
// label/value lines in the standard Helvetica fonts, broken into pages with a
// page number at the foot of each. Selectable text, no fonts to embed and no
// dependencies. (io/pdf.ts makes picture PDFs of sheets and dashboards.)

/** Helvetica glyph widths (per 1000 units of font size) for the characters 32 to 126. */
export const HELV = [
  278, 278, 355, 556, 556, 889, 667, 191, 333, 333, 389, 584, 278, 333, 278, 278, 556, 556, 556, 556, 556, 556, 556, 556, 556, 556,
  278, 278, 584, 584, 584, 556, 1015, 667, 667, 722, 722, 667, 611, 778, 722, 278, 500, 667, 556, 833, 722, 778, 667, 778, 722, 667,
  611, 722, 667, 944, 667, 667, 611, 278, 278, 278, 469, 556, 333, 556, 556, 500, 556, 556, 278, 556, 556, 222, 222, 500, 222, 833,
  556, 556, 556, 556, 333, 500, 278, 556, 500, 722, 500, 500, 500, 334, 260, 334, 584,
];

/** Characters outside the PDF's Latin character set, written the nearest way it can show. */
const STAND_IN: Record<string, string> = Object.fromEntries(([
  [0x20b9, 'Rs '], [0x20ac, 'EUR '], [0x2013, '-'], [0x2014, '-'], [0x2018, "'"], [0x2019, "'"], [0x201c, '"'], [0x201d, '"'], [0x2026, '...'],
  [0x2022, '*'], [0xa0, ' '], [0x2192, '->'], [0x2264, '<='], [0x2265, '>='], [0x2260, '<>'], [0xd7, 'x'], [0x2212, '-'],
] as [number, string][]).map(([code, text]) => [String.fromCharCode(code), text]));

export function pdfSafe(text: string): string {
  return text.replace(/\t/g, '    ').replace(/[^\n\x20-\x7e\xa1-\xff]/g, ch => STAND_IN[ch] ?? '?');
}

export function textWidth(text: string, size: number, bold = false): number {
  let w = 0;
  for (const ch of text) {
    const code = ch.charCodeAt(0);
    w += code >= 32 && code <= 126 ? HELV[code - 32] : 556;
  }
  return (w * size * (bold ? 1.06 : 1)) / 1000;
}

/** Splits text into lines no wider than `width`, breaking long words when it has to. */
export function wrapText(text: string, width: number, size: number, bold = false): string[] {
  const out: string[] = [];
  for (const para of pdfSafe(text).split('\n')) {
    let line = '';
    for (const word of para.split(/ +/)) {
      const next = line ? `${line} ${word}` : word;
      if (textWidth(next, size, bold) <= width) { line = next; continue; }
      if (line) out.push(line);
      let w = word;
      while (textWidth(w, size, bold) > width && w.length > 1) {
        let cut = w.length - 1;
        while (cut > 1 && textWidth(w.slice(0, cut), size, bold) > width) cut--;
        out.push(w.slice(0, cut));
        w = w.slice(cut);
      }
      line = w;
    }
    out.push(line);
  }
  return out;
}

const esc = (s: string) => s.replace(/[\\()]/g, m => '\\' + m).replace(/[\xa1-\xff]/g, ch => '\\' + ch.charCodeAt(0).toString(8).padStart(3, '0'));

export interface TextPdfOptions { width?: number; height?: number; margin?: number; footer?: string }

export class TextPdf {
  readonly width: number;
  readonly height: number;
  readonly margin: number;
  private pages: string[][] = [];
  private y = 0;
  private footer: string;

  constructor(opts: TextPdfOptions = {}) {
    this.width = opts.width ?? 842;      // A4 landscape, in points
    this.height = opts.height ?? 595;
    this.margin = opts.margin ?? 40;
    this.footer = opts.footer ?? '';
    this.newPage();
  }

  get usable() { return this.width - 2 * this.margin; }

  newPage() { this.pages.push([]); this.y = this.height - this.margin; return this; }

  /** Room for `h` more points on this page, or a new page. */
  need(h: number) { if (this.y - h < this.margin + 18) this.newPage(); return this; }

  gap(h: number) { this.y -= h; return this; }

  /** Wrapped text; `color` is [r, g, b] from 0 to 1. */
  text(text: string, opts: { size?: number; bold?: boolean; indent?: number; color?: [number, number, number]; keepWith?: number } = {}) {
    const size = opts.size ?? 9.5, indent = opts.indent ?? 0, lead = size * 1.3;
    const lines = wrapText(text, this.usable - indent, size, opts.bold);
    this.need(Math.min(lines.length, 2) * lead + (opts.keepWith ?? 0));
    const [r, g, b] = opts.color ?? [0.1, 0.12, 0.16];
    for (const line of lines) {
      this.need(lead);
      this.y -= lead;
      if (line) this.pages[this.pages.length - 1].push(`BT /${opts.bold ? 'F2' : 'F1'} ${size} Tf ${r} ${g} ${b} rg ${this.margin + indent} ${this.y.toFixed(2)} Td (${esc(line)}) Tj ET`);
    }
    return this;
  }

  /** "Label: value" with the label in bold and the value wrapped beside it. */
  field(label: string, value: string, opts: { size?: number; indent?: number; labelWidth?: number } = {}) {
    if (!value.trim()) return this;
    const size = opts.size ?? 9, indent = opts.indent ?? 0, lw = opts.labelWidth ?? 120, lead = size * 1.3;
    const lines = wrapText(value, this.usable - indent - lw, size);
    const labels = wrapText(label, lw - 6, size, true);
    this.need(Math.min(lines.length, 2) * lead);
    for (let i = 0; i < Math.max(lines.length, labels.length); i++) {
      this.need(lead);
      this.y -= lead;
      const page = this.pages[this.pages.length - 1];
      if (labels[i]) page.push(`BT /F2 ${size} Tf 0.35 0.38 0.45 rg ${this.margin + indent} ${this.y.toFixed(2)} Td (${esc(labels[i])}) Tj ET`);
      if (lines[i]) page.push(`BT /F1 ${size} Tf 0.1 0.12 0.16 rg ${this.margin + indent + lw} ${this.y.toFixed(2)} Td (${esc(lines[i])}) Tj ET`);
    }
    return this;
  }

  /** A thin line across the page. */
  rule(color: [number, number, number] = [0.85, 0.87, 0.9]) {
    this.need(6);
    this.y -= 4;
    this.pages[this.pages.length - 1].push(`${color.join(' ')} RG 0.6 w ${this.margin} ${this.y.toFixed(2)} m ${this.width - this.margin} ${this.y.toFixed(2)} l S`);
    this.y -= 2;
    return this;
  }

  get pageCount() { return this.pages.length; }

  toBytes(): Uint8Array {
    const objs: string[] = [];
    const add = (s: string) => { objs.push(s); return objs.length; };
    const catalog = add('');
    const pagesObj = add('');
    const f1 = add('<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>');
    const f2 = add('<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica-Bold /Encoding /WinAnsiEncoding >>');
    const kids: number[] = [];
    this.pages.forEach((ops, i) => {
      const foot = `${this.footer ? `${this.footer}    ` : ''}Page ${i + 1} of ${this.pages.length}`;
      const footOps = `BT /F1 8 Tf 0.45 0.48 0.55 rg ${this.margin} ${(this.margin / 2).toFixed(2)} Td (${esc(pdfSafe(foot))}) Tj ET`;
      const stream = [...ops, footOps].join('\n');
      const content = add(`<< /Length ${stream.length} >>\nstream\n${stream}\nendstream`);
      kids.push(add(`<< /Type /Page /Parent ${pagesObj} 0 R /MediaBox [0 0 ${this.width} ${this.height}] /Resources << /Font << /F1 ${f1} 0 R /F2 ${f2} 0 R >> >> /Contents ${content} 0 R >>`));
    });
    objs[catalog - 1] = `<< /Type /Catalog /Pages ${pagesObj} 0 R >>`;
    objs[pagesObj - 1] = `<< /Type /Pages /Kids [${kids.map(k => `${k} 0 R`).join(' ')}] /Count ${kids.length} >>`;
    let out = '%PDF-1.4\n%\xe2\xe3\xcf\xd3\n';
    const offsets: number[] = [];
    objs.forEach((o, i) => { offsets.push(out.length); out += `${i + 1} 0 obj\n${o}\nendobj\n`; });
    const xref = out.length;
    out += `xref\n0 ${objs.length + 1}\n0000000000 65535 f \n${offsets.map(o => `${String(o).padStart(10, '0')} 00000 n \n`).join('')}`;
    out += `trailer\n<< /Size ${objs.length + 1} /Root ${catalog} 0 R >>\nstartxref\n${xref}\n%%EOF\n`;
    // every character is in 0 to 255 by now, one byte each
    const bytes = new Uint8Array(out.length);
    for (let i = 0; i < out.length; i++) bytes[i] = out.charCodeAt(i) & 0xff;
    return bytes;
  }
}
