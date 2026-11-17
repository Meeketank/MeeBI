// OpenDocument spreadsheet (.ods) export, for LibreOffice Calc, Google Sheets and Excel: every
// sheet with its values, simple formulas (with their last values), basic cell styles (bold,
// italic, underline, strike-through, font and fill colours, font size, alignment, wrapping and
// borders), column widths, row heights, hidden rows and columns, and merged cells.
//
// The file is a zip with the mimetype entry first and uncompressed (makeZip stores every entry).

import type { Workbook, Sheet, CellStyle, Raw } from '../engine/types';
import { isDateFormat } from '../engine/format';
import { serialToParts } from '../engine/values';
import { makeZip, makeZipAsync, type ZipEntry } from './zip';
import { eachIndex } from '../engine/workbook';

export const ODS_MIME = 'application/vnd.oasis.opendocument.spreadsheet';

/** Functions that mean the same in OpenFormula and are safe to write as they are. */
const SIMPLE_FUNCTIONS = new Set(`ABS AND AVERAGE AVERAGEA AVERAGEIF AVERAGEIFS CEILING CHAR CHOOSE CLEAN CODE COLUMN COLUMNS CONCATENATE COUNT COUNTA COUNTBLANK
COUNTIF COUNTIFS DATE DATEVALUE DAY DAYS EDATE EOMONTH EXACT EXP FALSE FIND FLOOR HLOOKUP HOUR IF IFERROR IFNA INDEX INT ISBLANK ISERROR ISNUMBER ISTEXT LARGE
LEFT LEN LN LOG LOG10 LOOKUP LOWER MATCH MAX MAXA MEDIAN MID MIN MINA MINUTE MOD MONTH NETWORKDAYS NOT NOW OR PI PMT POWER PRODUCT PROPER RAND RANDBETWEEN
RANK REPLACE REPT RIGHT ROUND ROUNDDOWN ROUNDUP ROW ROWS SEARCH SECOND SIGN SMALL SQRT STDEV STDEVP SUBSTITUTE SUBTOTAL SUM SUMIF SUMIFS SUMPRODUCT TEXT TIME
TODAY TRIM TRUE TRUNC UPPER VALUE VAR VARP VLOOKUP WEEKDAY WORKDAY YEAR`.split(/\s+/));

const ESC: Record<string, string> = { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&apos;' };
const esc = (s: string) => s.replace(/[&<>"']/g, ch => ESC[ch]).replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f]/g, '');

const quoteSheet = (name: string) => `'${name.replace(/'/g, "''")}'`;
const unquote = (name: string) => (name.startsWith("'") ? name.slice(1, -1).replace(/''/g, "'") : name);

/**
 * An Excel formula (A1 references, commas between arguments) as OpenFormula ("of:=SUM([.A1:.A3])"),
 * or null when it uses something that is not simple to carry across (a function only Excel has,
 * whole-column references, spills, arrays, defined names, structured references).
 */
export function toOpenFormula(formula: string): string | null {
  let body = formula.replace(/^=/, '');
  let out = '';
  const TOKEN = /\s+|"(?:[^"]|"")*"|([A-Za-z_][\w.]*)\(|((?:'(?:[^']|'')+'|[A-Za-z_][\w.]*)!)?(\$?[A-Za-z]{1,3}\$?\d+)(?::(\$?[A-Za-z]{1,3}\$?\d+))?(?![\w(!])|([A-Za-z_][\w.]*)|(\d+(?:\.\d+)?(?:[eE][+-]?\d+)?|\.\d+)|(<>|<=|>=|[-+*/^&=<>%(),])/y;
  while (body.length) {
    TOKEN.lastIndex = 0;
    const m = TOKEN.exec(body);
    if (!m || !m[0].length) return null;
    const [all, fn, sheet, ref1, ref2, ident, num, op] = m;
    if (fn !== undefined) {
      if (!SIMPLE_FUNCTIONS.has(fn.toUpperCase())) return null;
      out += fn.toUpperCase() + '(';
    } else if (ref1 !== undefined) {
      const name = sheet ? unquote(sheet.slice(0, -1)) : '';
      const span = name.indexOf(':');
      if (span > 0) {
        // a 3-D reference ('Jan:Mar'!A1) is written [$Jan.A1:$Mar.A1] in OpenDocument
        const [from, to] = [name.slice(0, span), name.slice(span + 1)];
        out += `[$${quoteSheet(from)}.${ref1.toUpperCase()}:$${quoteSheet(to)}.${(ref2 ?? ref1).toUpperCase()}]`;
      } else {
        const s = sheet ? `$${quoteSheet(name)}` : '';
        out += `[${s}.${ref1.toUpperCase()}${ref2 ? `:.${ref2.toUpperCase()}` : ''}]`;
      }
    } else if (ident !== undefined) {
      const u = ident.toUpperCase();
      if (u === 'TRUE' || u === 'FALSE') out += `${u}()`;
      else return null;   // a defined name or something else MeeBI knows but the file would not
    } else if (num !== undefined) out += num;
    else if (op !== undefined) out += op === ',' ? ';' : op;
    else out += all;   // whitespace and "strings"
    body = body.slice(all.length);
  }
  return 'of:=' + out;
}

// ── styles ────────────────────────────────────────────────────────────────

const BORDER_W: Record<string, string> = { hair: '0.26pt solid', thin: '0.74pt solid', dotted: '0.74pt dotted', dashed: '0.74pt dashed', dashDot: '0.74pt dashed', medium: '1.76pt solid', mediumDashed: '1.76pt dashed', thick: '2.49pt solid', double: '2.01pt double' };
const H_ALIGN: Record<string, string> = { left: 'start', center: 'center', right: 'end', justify: 'justify', fill: 'start', centerAcross: 'center', distributed: 'justify' };
const V_ALIGN: Record<string, string> = { top: 'top', middle: 'middle', bottom: 'bottom' };

const pxToPt = (px: number) => `${(px * 0.75).toFixed(2)}pt`;
const pxToIn = (px: number) => `${(px / 96).toFixed(4)}in`;

/** The parts of a cell style an .ods file keeps, or null when there is nothing to keep. */
function odsStyleKey(st: CellStyle | undefined): string | null {
  if (!st) return null;
  const keep = { b: st.b, i: st.i, u: st.u, s: st.s, fc: st.fc, bg: st.bg, fs: st.fs, ff: st.ff, ha: st.ha, va: st.va, wrap: st.wrap, bd: st.bd, bds: st.bds, rot: st.rot };
  const clean = Object.fromEntries(Object.entries(keep).filter(([, v]) => v !== undefined && v !== false));
  return Object.keys(clean).length ? JSON.stringify(clean) : null;
}

function cellStyleXml(name: string, st: CellStyle): string {
  const cell: string[] = [], text: string[] = [], para: string[] = [];
  if (st.bg) cell.push(`fo:background-color="${esc(st.bg)}"`);
  if (st.wrap) cell.push('fo:wrap-option="wrap"');
  if (st.va && V_ALIGN[st.va]) cell.push(`style:vertical-align="${V_ALIGN[st.va]}"`);
  if (st.rot) cell.push(`style:rotation-angle="${((st.rot % 360) + 360) % 360}"`);
  for (const [side, attr] of [['t', 'top'], ['b', 'bottom'], ['l', 'left'], ['r', 'right']] as const) {
    const color = st.bd?.[side];
    if (color) cell.push(`fo:border-${attr}="${BORDER_W[st.bds?.[side] ?? 'thin'] ?? BORDER_W.thin} ${esc(color)}"`);
  }
  if (st.b) text.push('fo:font-weight="bold" style:font-weight-asian="bold" style:font-weight-complex="bold"');
  if (st.i) text.push('fo:font-style="italic" style:font-style-asian="italic" style:font-style-complex="italic"');
  if (st.u) text.push('style:text-underline-style="solid" style:text-underline-width="auto" style:text-underline-color="font-color"');
  if (st.s) text.push('style:text-line-through-style="solid"');
  if (st.fc) text.push(`fo:color="${esc(st.fc)}"`);
  if (st.fs) text.push(`fo:font-size="${pxToPt(st.fs)}"`);
  if (st.ff) text.push(`style:font-name="${esc(st.ff)}" fo:font-family="${esc(st.ff)}"`);
  if (st.ha && H_ALIGN[st.ha]) { para.push(`fo:text-align="${H_ALIGN[st.ha]}"`); cell.push('style:text-align-source="fix"'); }
  return `<style:style style:name="${name}" style:family="table-cell" style:parent-style-name="Default">`
    + (cell.length ? `<style:table-cell-properties ${cell.join(' ')}/>` : '')
    + (para.length ? `<style:paragraph-properties ${para.join(' ')}/>` : '')
    + (text.length ? `<style:text-properties ${text.join(' ')}/>` : '')
    + '</style:style>';
}

// ── cells ─────────────────────────────────────────────────────────────────

const pad = (n: number) => String(n).padStart(2, '0');

function dateValue(serial: number): string {
  const p = serialToParts(serial);
  const date = `${String(p.y).padStart(4, '0')}-${pad(p.m)}-${pad(p.d)}`;
  return p.H || p.M || p.S ? `${date}T${pad(p.H)}:${pad(p.M)}:${pad(p.S)}` : date;
}

/** The value attributes and the shown text of a cell. */
function valueParts(v: unknown, nf: string | undefined, shown: string | undefined): { attrs: string; text: string } {
  if (typeof v === 'number' && Number.isFinite(v)) {
    if (isDateFormat(nf)) return { attrs: `office:value-type="date" office:date-value="${dateValue(v)}"`, text: shown ?? dateValue(v) };
    if (nf && /%/.test(nf.replace(/"[^"]*"/g, ''))) return { attrs: `office:value-type="percentage" office:value="${v}"`, text: shown ?? `${v * 100}%` };
    return { attrs: `office:value-type="float" office:value="${v}"`, text: shown ?? String(v) };
  }
  if (typeof v === 'boolean') return { attrs: `office:value-type="boolean" office:boolean-value="${v}"`, text: shown ?? (v ? 'TRUE' : 'FALSE') };
  if (v === null || v === undefined || v === '') return { attrs: '', text: '' };
  const s = typeof v === 'object' && v && 'code' in v ? String((v as { code: string }).code) : String(v);
  return { attrs: 'office:value-type="string"', text: shown ?? s };
}

const para = (text: string) => (text === '' ? '' : text.split('\n').map(line => `<text:p>${esc(line)}</text:p>`).join(''));

export interface OdsOptions {
  /** the value a formula last worked out to */
  valueOf: (sheet: Sheet, r: number, c: number) => unknown;
  /** a formula with its structured references written as A1 references */
  formulaOf?: (sheet: Sheet, r: number, c: number, raw: string) => string;
  /** the text the cell shows (with its number format), when known */
  textOf?: (sheet: Sheet, r: number, c: number, value: unknown) => string | undefined;
}

export interface OdsStats { sheets: number; cells: number; formulas: number; valuesOnly: number; /** cells past row 1,048,576 or column XFD, left out */ pastEnd?: number }

const ODS_ROWS = 1_048_576, ODS_COLS = 16_384;

/** Build the .ods file. `stats` (when given) counts what went in, and formulas written as values. */
/** Text written as UTF-8 bytes in pieces, so no single string has to hold the whole file. */
export class ByteChunks {
  private chunks: Uint8Array[] = [];
  private pending: string[] = [];
  private size = 0;
  private enc = new TextEncoder();
  push(text: string) {
    this.pending.push(text);
    this.size += text.length;
    if (this.size > 4_000_000) this.flush();
  }
  append(other: ByteChunks) { this.flush(); other.flush(); this.chunks.push(...other.chunks); }
  private flush() {
    if (!this.pending.length) return;
    this.chunks.push(this.enc.encode(this.pending.join('')));
    this.pending = []; this.size = 0;
  }
  bytes(): Uint8Array {
    this.flush();
    if (this.chunks.length === 1) return this.chunks[0];
    const out = new Uint8Array(this.chunks.reduce((n, c) => n + c.length, 0));
    let p = 0;
    for (const c of this.chunks) { out.set(c, p); p += c.length; }
    return out;
  }
}

export function exportOds(wb: Workbook, opts: OdsOptions, stats?: OdsStats): Uint8Array<ArrayBuffer> {
  const job = odsJob(wb, opts, stats ?? { sheets: 0, cells: 0, formulas: 0, valuesOnly: 0 });
  let r = job.next();
  while (!r.done) r = job.next();
  return makeZip(r.value);
}

/** The same file with a pause for the page every couple of thousand rows, so a big workbook doesn't freeze the tab. */
export async function exportOdsAsync(wb: Workbook, opts: OdsOptions, stats: OdsStats | undefined, pause: () => Promise<void>): Promise<Uint8Array<ArrayBuffer>> {
  const job = odsJob(wb, opts, stats ?? { sheets: 0, cells: 0, formulas: 0, valuesOnly: 0 });
  let r = job.next();
  while (!r.done) { await pause(); r = job.next(); }
  // compressed off the page's thread: a big sheet's XML is hundreds of MB before packing
  return makeZipAsync(r.value);
}

function* odsJob(wb: Workbook, opts: OdsOptions, st: OdsStats): Generator<void, ZipEntry[]> {
  const cellStyles = new Map<string, string>();
  const colStyles = new Map<string, string>();
  const rowStyles = new Map<string, string>();
  const styleName = (s: CellStyle | undefined) => {
    const key = odsStyleKey(s);
    if (!key) return null;
    let name = cellStyles.get(key);
    if (!name) { name = `ce${cellStyles.size + 1}`; cellStyles.set(key, name); }
    return name;
  };
  const sized = (map: Map<string, string>, prefix: string, px: number) => {
    const key = pxToIn(px);
    let name = map.get(key);
    if (!name) { name = `${prefix}${map.size + 1}`; map.set(key, name); }
    return name;
  };

  // the sheets go straight to bytes a few MB at a time: a big workbook's XML is longer than the
  // longest string a browser can hold ("Invalid string length")
  const body = new ByteChunks();
  for (const sheet of wb.sheets) {
    st.sheets++;
    // a spreadsheet file stops at row 1,048,576 and column XFD: cells past that are counted and left out
    let maxR = -1, maxC = -1;
    const rowEnd: number[] = [];
    const reach = (r: number, c: number) => {
      if (r >= ODS_ROWS || c >= ODS_COLS) return false;
      maxR = Math.max(maxR, r); maxC = Math.max(maxC, c); rowEnd[r] = Math.max(rowEnd[r] ?? -1, c);
      return true;
    };
    eachIndex(sheet.rows, (row, r) => eachIndex(row, (v, c) => { if (v !== null && v !== '' && !reach(r, c)) st.pastEnd = (st.pastEnd ?? 0) + 1; }));
    for (const k of Object.keys(sheet.styles)) { const [r, c] = k.split(':').map(Number); reach(r, c); }
    const merges = sheet.merges.filter(m => m.r2 < ODS_ROWS && m.c2 < ODS_COLS);
    for (const m of merges) for (let r = m.r1; r <= m.r2; r++) reach(r, m.c2);
    // merged areas: the top-left cell spans, the others are covered
    const spanAt = new Map<string, { rows: number; cols: number }>();
    const covered = new Set<string>();
    for (const m of merges) {
      spanAt.set(`${m.r1}:${m.c1}`, { rows: m.r2 - m.r1 + 1, cols: m.c2 - m.c1 + 1 });
      for (let r = m.r1; r <= m.r2; r++) for (let c = m.c1; c <= m.c2; c++) if (r !== m.r1 || c !== m.c1) covered.add(`${r}:${c}`);
    }
    const parts = body;
    parts.push(`<table:table table:name="${esc(sheet.name)}">`);
    // columns: one element per run of columns that look the same
    const colCount = Math.max(maxC + 1, 1);
    const colAttrs = (c: number) => {
      const a: string[] = [];
      const w = sheet.colWidths[c];
      if (w !== undefined) a.push(`table:style-name="${sized(colStyles, 'co', w)}"`);
      if (sheet.hiddenCols[c]) a.push('table:visibility="collapse"');
      const def = styleName(sheet.colStyles[c]);
      a.push(`table:default-cell-style-name="${def ?? 'Default'}"`);
      return a.join(' ');
    };
    for (let c = 0; c < colCount;) {
      const a = colAttrs(c);
      let n = 1;
      while (c + n < colCount && colAttrs(c + n) === a) n++;
      parts.push(`<table:table-column ${a}${n > 1 ? ` table:number-columns-repeated="${n}"` : ''}/>`);
      c += n;
    }
    let blankRun = 0;
    const flushBlank = () => { if (blankRun) { parts.push(`<table:table-row${blankRun > 1 ? ` table:number-rows-repeated="${blankRun}"` : ''}><table:table-cell/></table:table-row>`); blankRun = 0; } };
    for (let r = 0; r <= maxR; r++) {
      if (r % 2000 === 1999) yield;
      const row = sheet.rows[r] ?? [];
      const rowAttrs: string[] = [];
      const h = sheet.rowHeights[r];
      if (h !== undefined) rowAttrs.push(`table:style-name="${sized(rowStyles, 'ro', h)}"`);
      if (sheet.hiddenRows[r]) rowAttrs.push('table:visibility="collapse"');
      const cells: string[] = [];
      let lastFilled = -1;
      const end = rowEnd[r] ?? -1;
      for (let c = 0; c <= end; c++) {
        const key = `${r}:${c}`;
        if (covered.has(key)) { cells.push('<table:covered-table-cell/>'); lastFilled = c; continue; }
        const raw: Raw = row[c] ?? null;
        const style = sheet.styles[key];
        const span = spanAt.get(key);
        if ((raw === null || raw === '') && !style && !span) { cells.push(''); continue; }
        const a: string[] = [];
        const nameOf = styleName(style ? { ...sheet.colStyles[c], ...style } : undefined);
        if (nameOf) a.push(`table:style-name="${nameOf}"`);
        if (span) a.push(`table:number-columns-spanned="${span.cols}" table:number-rows-spanned="${span.rows}"`);
        const nf = style?.nf ?? sheet.colStyles[c]?.nf;
        let value: unknown = raw;
        if (typeof raw === 'string' && raw.startsWith('=') && raw.length > 1) {
          value = opts.valueOf(sheet, r, c);
          const a1 = opts.formulaOf ? opts.formulaOf(sheet, r, c, raw) : raw;
          const of = toOpenFormula(a1);
          if (of) { a.push(`table:formula="${esc(of)}"`); st.formulas++; } else st.valuesOnly++;
        }
        const vp = valueParts(value, nf, opts.textOf?.(sheet, r, c, value));
        if (vp.attrs) a.push(vp.attrs);
        if (raw !== null && raw !== '') st.cells++;
        cells.push(`<table:table-cell${a.length ? ' ' + a.join(' ') : ''}>${para(vp.text)}</table:table-cell>`);
        lastFilled = c;
      }
      if (lastFilled < 0 && !rowAttrs.length) { blankRun++; continue; }
      flushBlank();
      // empty cells in a run are written once with a repeat count
      const outCells: string[] = [];
      for (let c = 0; c <= lastFilled;) {
        if (cells[c] !== '') { outCells.push(cells[c]); c++; continue; }
        let n = 0;
        while (c + n <= lastFilled && cells[c + n] === '') n++;
        outCells.push(`<table:table-cell${n > 1 ? ` table:number-columns-repeated="${n}"` : ''}/>`);
        c += n;
      }
      if (!outCells.length) outCells.push('<table:table-cell/>');
      parts.push(`<table:table-row${rowAttrs.length ? ' ' + rowAttrs.join(' ') : ''}>${outCells.join('')}</table:table-row>`);
    }
    flushBlank();
    if (maxR < 0) parts.push('<table:table-row><table:table-cell/></table:table-row>');
    parts.push('</table:table>');
  }

  const NS = 'xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0" xmlns:of="urn:oasis:names:tc:opendocument:xmlns:of:1.2" xmlns:meta="urn:oasis:names:tc:opendocument:xmlns:meta:1.0" xmlns:dc="http://purl.org/dc/elements/1.1/"';
  const auto = [
    ...[...colStyles].map(([w, name]) => `<style:style style:name="${name}" style:family="table-column"><style:table-column-properties style:column-width="${w}"/></style:style>`),
    ...[...rowStyles].map(([h, name]) => `<style:style style:name="${name}" style:family="table-row"><style:table-row-properties style:row-height="${h}" style:use-optimal-row-height="false"/></style:style>`),
    ...[...cellStyles].map(([key, name]) => cellStyleXml(name, JSON.parse(key) as CellStyle)),
  ].join('');
  const content = new ByteChunks();
  content.push(`<?xml version="1.0" encoding="UTF-8"?>\n<office:document-content ${NS} office:version="1.3"><office:automatic-styles>${auto}</office:automatic-styles><office:body><office:spreadsheet>`);
  content.append(body);
  content.push('</office:spreadsheet></office:body></office:document-content>');
  const styles = `<?xml version="1.0" encoding="UTF-8"?>\n<office:document-styles ${NS} office:version="1.3"><office:styles><style:default-style style:family="table-cell"><style:text-properties fo:font-size="11pt"/></style:default-style><style:style style:name="Default" style:family="table-cell"/></office:styles></office:document-styles>`;
  const meta = `<?xml version="1.0" encoding="UTF-8"?>\n<office:document-meta ${NS} office:version="1.3"><office:meta><meta:generator>MeeBI</meta:generator><dc:title>${esc(wb.name)}</dc:title></office:meta></office:document-meta>`;
  const manifest = `<?xml version="1.0" encoding="UTF-8"?>\n<manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0" manifest:version="1.3"><manifest:file-entry manifest:full-path="/" manifest:version="1.3" manifest:media-type="${ODS_MIME}"/><manifest:file-entry manifest:full-path="content.xml" manifest:media-type="text/xml"/><manifest:file-entry manifest:full-path="styles.xml" manifest:media-type="text/xml"/><manifest:file-entry manifest:full-path="meta.xml" manifest:media-type="text/xml"/></manifest:manifest>`;
  // the mimetype entry first and stored (makeZipAsync stores files this small)
  return [
    { path: 'mimetype', data: ODS_MIME },
    { path: 'content.xml', data: content.bytes() },
    { path: 'styles.xml', data: styles },
    { path: 'meta.xml', data: meta },
    { path: 'META-INF/manifest.xml', data: manifest },
  ];
}
