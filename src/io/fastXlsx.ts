// A quick reader for big .xlsx data files (tens of thousands of rows). The
// general reader builds an object for every cell before MeeBI copies it into
// rows, which takes several times longer and twice the memory. This one reads
// the sheet XML straight into rows, reports how far it has got, and keeps each
// column's look (number format, font, fill, alignment) once for the column
// rather than once per cell. Files it can't read faithfully (formulas, macros)
// return null and go through the general reader instead.

import JSZip from 'jszip';
import { checkArchive } from '../security/limits';
import type { Raw, Sheet, CellStyle, NamedRange } from '../engine/types';
import { createSheet, sanitizeSheetName, uniqueName, DEFAULT_ROWS, DEFAULT_COLS } from '../engine/workbook';
import { cellKey, parseRange } from '../engine/address';
import type { ImportedTable } from './importer';

export type Progress = (done: number, stage: string) => void;

export interface FastResult { sheets: Sheet[]; tables: ImportedTable[]; names: NamedRange[]; printNames: { Name: string; Ref: string; Sheet?: number }[]; sheetXml: Map<string, string>; workbookXml?: string }

const ENT: Record<string, string> = { amp: '&', lt: '<', gt: '>', quot: '"', apos: "'" };
/** XML text to plain text, including Excel's _x000D_ escapes. */
export function unxml(s: string): string {
  if (s.indexOf('&') < 0 && s.indexOf('_x') < 0) return s;
  return s
    .replace(/&(#x[0-9a-fA-F]+|#\d+|amp|lt|gt|quot|apos);/g, (_m, e: string) => (e[0] === '#' ? String.fromCodePoint(e[1] === 'x' ? parseInt(e.slice(2), 16) : +e.slice(1)) : ENT[e]))
    .replace(/_x([0-9A-Fa-f]{4})_/g, (_m, h: string) => String.fromCharCode(parseInt(h, 16)));
}

const attr = (tag: string, name: string) => {
  const i = tag.indexOf(` ${name}="`);
  if (i < 0) return undefined;
  const s = i + name.length + 3;
  return tag.slice(s, tag.indexOf('"', s));
};

/** "AB" → 27 (0-based column index 27). */
function colIndex(letters: string): number {
  let n = 0;
  for (let i = 0; i < letters.length; i++) n = n * 26 + (letters.charCodeAt(i) - 64);
  return n - 1;
}

/** The text of every <t> in a shared string or inline string, skipping phonetic hints. */
function runText(xml: string): string {
  if (xml.indexOf('<rPh') >= 0) xml = xml.replace(/<rPh\b[\s\S]*?<\/rPh>/g, '');
  let out = '';
  let i = 0;
  for (;;) {
    const a = xml.indexOf('<t', i);
    if (a < 0) break;
    const ch = xml[a + 2];
    if (ch !== '>' && ch !== ' ' && ch !== '/') { i = a + 2; continue; }
    const close = xml.indexOf('>', a);
    if (xml[close - 1] === '/') { i = close + 1; continue; }
    const end = xml.indexOf('</t>', close);
    if (end < 0) break;
    out += xml.slice(close + 1, end);
    i = end + 4;
  }
  return unxml(out);
}

function sharedStrings(xml: string | null): string[] {
  if (!xml) return [];
  const out: string[] = [];
  let i = 0;
  for (;;) {
    const a = xml.indexOf('<si', i);
    if (a < 0) break;
    const b = xml.indexOf('</si>', a);
    if (b < 0) break;
    out.push(runText(xml.slice(a, b)));
    i = b + 5;
  }
  return out;
}

/** Excel's built-in number formats, written the way MeeBI shows them (two-digit days and months). */
const BUILTIN: Record<number, string> = {
  1: '0', 2: '0.00', 3: '#,##0', 4: '#,##0.00', 9: '0%', 10: '0.00%', 11: '0.00E+00', 12: '# ?/?', 13: '# ??/??',
  14: 'dd-mm-yyyy', 15: 'dd-mmm-yy', 16: 'dd-mmm', 17: 'mmm-yy', 18: 'h:mm AM/PM', 19: 'h:mm:ss AM/PM', 20: 'hh:mm', 21: 'hh:mm:ss', 22: 'dd-mm-yyyy hh:mm',
  37: '#,##0 ;(#,##0)', 38: '#,##0 ;[Red](#,##0)', 39: '#,##0.00;(#,##0.00)', 40: '#,##0.00;[Red](#,##0.00)', 45: 'mm:ss', 46: '[h]:mm:ss', 47: 'mmss.0', 48: '##0.0E+0', 49: '@',
};

/** Number format of each cellXfs entry. */
function xfFormats(styles: string | null): (string | undefined)[] {
  if (!styles) return [];
  const custom = new Map<number, string>();
  for (const m of styles.matchAll(/<numFmt\b[^>]*\/?>/g)) {
    const id = attr(m[0], 'numFmtId'), code = attr(m[0], 'formatCode');
    if (id !== undefined && code !== undefined) custom.set(+id, unxml(code));
  }
  const xfs = /<cellXfs\b[^>]*>([\s\S]*?)<\/cellXfs>/.exec(styles)?.[1] ?? '';
  const out: (string | undefined)[] = [];
  for (const m of xfs.matchAll(/<xf\b[^>]*?(\/>|>)/g)) {
    const id = +(attr(m[0], 'numFmtId') ?? 0);
    let code = custom.get(id) ?? BUILTIN[id];
    // a US-style short date from the file is shown day first, with two digits
    if (code && /^m{1,2}\/d{1,2}\/y{2,4}$/i.test(code)) code = 'dd-mm-yyyy';
    out.push(id === 0 || code === 'General' ? undefined : code);
  }
  return out;
}

const sameStyle = (a: CellStyle, b: CellStyle) => JSON.stringify(a) === JSON.stringify(b);

/**
 * Read a workbook quickly, or return null when it needs the general reader. `looks` gives the
 * font/fill/border/alignment of each cellXfs entry (the general reader's own style parser).
 */
export async function readBigXlsx(buf: Uint8Array, looks: (stylesXml: string | null) => (CellStyle | null)[], progress: Progress = () => undefined): Promise<FastResult | null> {
  progress(0.02, 'Opening the file');
  checkArchive(buf);
  const zip = await JSZip.loadAsync(buf);
  if (zip.file('xl/vbaProject.bin')) return null;
  const text = async (path: string, span?: [number, number], label?: string): Promise<string | null> => {
    const f = zip.file(path) ?? zip.file(path.replace(/^\//, ''));
    if (!f) return null;
    return f.async('string', span ? (m: { percent: number }) => progress(span[0] + (span[1] - span[0]) * (m.percent / 100), label ?? 'Unpacking the file') : undefined);
  };
  const wbXml = await text('xl/workbook.xml');
  if (!wbXml) return null;
  const rels = new Map<string, string>();
  for (const m of (await text('xl/_rels/workbook.xml.rels') ?? '').matchAll(/<Relationship\b[^>]*>/g)) { const id = attr(m[0], 'Id'), t = attr(m[0], 'Target'); if (id && t) rels.set(id, t); }
  const resolve = (base: string, target: string) => {
    if (target.startsWith('/')) return target.slice(1);
    const parts = base.split('/'); parts.pop();
    for (const seg of target.split('/')) { if (seg === '..') parts.pop(); else if (seg !== '.') parts.push(seg); }
    return parts.join('/');
  };
  const sheetsMeta = [...wbXml.matchAll(/<sheet\b[^>]*\/?>/g)].map(m => ({ name: unxml(attr(m[0], 'name') ?? 'Sheet'), rid: attr(m[0], 'r:id') ?? '', hidden: /state="(hidden|veryHidden)"/.test(m[0]) }));
  const paths = sheetsMeta.map((s, i) => { const t = rels.get(s.rid); return t ? resolve('xl/workbook.xml', t) : `xl/worksheets/sheet${i + 1}.xml`; });
  // sizes, so progress moves with the work
  const sizeOf = (p: string) => ((zip.file(p) as unknown as { _data?: { uncompressedSize?: number } } | null)?._data?.uncompressedSize ?? 1);
  const total = paths.reduce((t, p) => t + sizeOf(p), 0) || 1;
  const sst = sharedStrings(await text('xl/sharedStrings.xml', [0.04, 0.12], 'Reading the text'));
  progress(0.14, 'Reading the text');
  const stylesXml = await text('xl/styles.xml');
  const fmts = xfFormats(stylesXml);
  const look = looks(stylesXml);
  const styleOf = (xf: number): CellStyle | undefined => {
    const nf = fmts[xf], l = look[xf];
    if (!nf && !l) return undefined;
    return { ...(l ?? {}), ...(nf ? { nf } : {}) };
  };

  const sheets: Sheet[] = [];
  const tables: ImportedTable[] = [];
  const taken: string[] = [];
  const sheetXml = new Map<string, string>();
  let doneBytes = 0;
  for (let si = 0; si < sheetsMeta.length; si++) {
    const meta = sheetsMeta[si], path = paths[si];
    const span = sizeOf(path) / total;
    const from = 0.15 + 0.75 * (doneBytes / total), width = 0.75 * span;
    const xml = await text(path, [from, from + width * 0.25], 'Unpacking the file');
    doneBytes += sizeOf(path);
    const name = uniqueName(sanitizeSheetName(meta.name), taken);
    taken.push(name);
    const sheet = createSheet(name, []);
    if (meta.hidden) sheet.hidden = true;
    sheets.push(sheet);
    if (!xml) continue;
    const dataAt = xml.indexOf('<sheetData'), dataEnd = xml.lastIndexOf('</sheetData>');
    const data = dataAt >= 0 && dataEnd > dataAt ? xml.slice(dataAt, dataEnd) : '';
    // formulas need the general reader (shared formulas, array formulas)
    if (/<f[\s>/]/.test(data)) return null;
    const outside = dataAt >= 0 ? xml.slice(0, dataAt) + (dataEnd > 0 ? xml.slice(dataEnd) : '') : xml;
    sheetXml.set(name, outside);
    // conditional formats, links, notes, charts and grouped rows or columns need the general reader,
    // so a big workbook keeps everything a small one does
    if (/<(conditionalFormatting|hyperlinks?|drawing|legacyDrawing)\b/.test(outside) || /\boutlineLevel(Row|Col)?="[1-9]/.test(xml)) return null;

    const rows: Raw[][] = [];
    // how often each column uses each look, so one look per column is kept instead of one per cell
    const colXf = new Map<number, Map<number, number>>();
    const cellXf: { r: number; c: number; xf: number }[] = [];
    let r = -1, nextC = 0, count = 0, maxC = 0;
    const L = data.length;
    let i = 0;
    const startProgress = from + width * 0.25, rowWidth = width * 0.75;
    while (i < L) {
      const lt = data.indexOf('<', i);
      if (lt < 0) break;
      const c1 = data.charCodeAt(lt + 1);
      // <row ...>
      if (c1 === 114 /* r */ && data.startsWith('<row', lt)) {
        const gt = data.indexOf('>', lt);
        const tag = data.slice(lt, gt + 1);
        const rr = attr(tag, 'r');
        r = rr ? +rr - 1 : r + 1;
        nextC = 0;
        if (/ hidden="(1|true)"/.test(tag)) sheet.hiddenRows[r] = true;
        if (/ customHeight="(1|true)"/.test(tag)) { const ht = attr(tag, 'ht'); if (ht) sheet.rowHeights[r] = Math.max(16, Math.round(+ht * 1.33 * 1.1)); }
        i = gt + 1;
        continue;
      }
      // <c ...> or <c .../>
      if (c1 === 99 /* c */ && (data.charCodeAt(lt + 2) === 32 || data.charCodeAt(lt + 2) === 62 || data.charCodeAt(lt + 2) === 47)) {
        const gt = data.indexOf('>', lt);
        const selfClose = data.charCodeAt(gt - 1) === 47;
        const tag = data.slice(lt, gt + 1);
        const ref = attr(tag, 'r');
        let c: number;
        if (ref) { let k = 0; while (k < ref.length && ref.charCodeAt(k) >= 65) k++; c = colIndex(ref.slice(0, k)); if (r < 0) r = +ref.slice(k) - 1; }
        else c = nextC;
        nextC = c + 1;
        const t = attr(tag, 't');
        const s = attr(tag, 's');
        let v: Raw = null;
        let end = gt + 1;
        if (!selfClose) {
          const close = data.indexOf('</c>', gt);
          const body = data.slice(gt + 1, close);
          end = close + 4;
          if (t === 'inlineStr') { const txt = runText(body); v = txt === '' ? null : txt; }
          else {
            const va = body.indexOf('<v');
            if (va >= 0) {
              const vs = body.indexOf('>', va) + 1, ve = body.indexOf('</v>', vs);
              const raw = body.slice(vs, ve);
              if (t === 's') { const sv = sst[+raw]; v = sv === undefined || sv === '' ? null : sv; }
              else if (t === 'str') v = raw === '' ? null : unxml(raw);
              else if (t === 'b') v = raw === '1' || raw === 'true';
              else if (t === 'e') v = '=' + unxml(raw);
              else if (t === 'd') { const d = Date.parse(raw); v = isFinite(d) ? (d - Date.UTC(1899, 11, 30)) / 86400000 : unxml(raw); }
              else { const n = Number(raw); v = isFinite(n) ? n : raw; }
            }
          }
        }
        if (v !== null || s) {
          const row = rows[r] ?? (rows[r] = []);
          row[c] = v;
          if (c > maxC) maxC = c;
          if (s && s !== '0') {
            const xf = +s;
            let m = colXf.get(c); if (!m) colXf.set(c, m = new Map());
            m.set(xf, (m.get(xf) ?? 0) + 1);
            cellXf.push({ r, c, xf });
          }
        }
        i = end;
        if (++count % 50000 === 0) progress(startProgress + rowWidth * (i / L), `Reading rows (${(r + 1).toLocaleString('en-US')} so far)`);
        continue;
      }
      i = lt + 1;
    }
    // fill holes so every row is a plain array
    for (let k = 0; k < rows.length; k++) {
      const row = rows[k];
      if (!row) { rows[k] = []; continue; }
      for (let c = 0; c < row.length; c++) if (row[c] === undefined) row[c] = null;
    }
    sheet.rows = rows;
    // a column's usual look goes on the column; only cells that differ keep their own
    const dataRows = Math.max(1, rows.length - 1);
    const colLook = new Map<number, number>();
    for (const [c, m] of colXf) {
      let best = -1, n = 0;
      for (const [xf, k] of m) if (k > n) { best = xf; n = k; }
      if (n >= dataRows * 0.6) { colLook.set(c, best); const st = styleOf(best); if (st) sheet.colStyles[c] = st; }
    }
    for (const { r: rr, c, xf } of cellXf) {
      if (colLook.get(c) === xf && rr > 0) continue;
      const st = styleOf(xf);
      if (!st) continue;
      const col = sheet.colStyles[c];
      if (col && sameStyle(col, st)) continue;
      sheet.styles[cellKey(rr, c)] = st;
    }
    sheet.rowCount = Math.max(DEFAULT_ROWS, rows.length - 1 + 50);
    sheet.colCount = Math.max(DEFAULT_COLS, maxC + 5);
    // merges, widths, hidden columns, frozen panes, gridlines
    for (const m of outside.matchAll(/<mergeCell\b[^>]*ref="([^"]+)"/g)) { const rg = parseRange(m[1]); if (rg) sheet.merges.push(rg); }
    for (const m of outside.matchAll(/<col\b[^>]*\/?>/g)) {
      const lo = +(attr(m[0], 'min') ?? 0) - 1, hi = Math.min(+(attr(m[0], 'max') ?? 0) - 1, lo + 200);
      const w = attr(m[0], 'width'), hidden = /hidden="(1|true)"/.test(m[0]), custom = /customWidth="(1|true)"/.test(m[0]);
      for (let c = lo; c <= hi && c >= 0; c++) {
        if (w && custom) sheet.colWidths[c] = Math.max(20, Math.round((+w * 7 + 5) * 1.1));
        if (hidden) sheet.hiddenCols[c] = true;
      }
    }
    const pane = /<pane\b[^>]*>/.exec(outside)?.[0];
    if (pane && /state="frozen(Split)?"/.test(pane)) sheet.freeze = { rows: +(attr(pane, 'ySplit') ?? 0) || 0, cols: +(attr(pane, 'xSplit') ?? 0) || 0 };
    // a sheet saved with gridlines hidden still shows its cell boxes here (View > Gridlines turns them off)
    // tables the file defines
    const sheetRels = new Map<string, string>();
    for (const m of (await text(path.replace(/([^/]+)$/, '_rels/$1.rels')) ?? '').matchAll(/<Relationship\b[^>]*>/g)) { const id = attr(m[0], 'Id'), t2 = attr(m[0], 'Target'); if (id && t2) sheetRels.set(id, t2); }
    for (const m of outside.matchAll(/<tablePart\b[^>]*r:id="([^"]+)"/g)) {
      const t2 = sheetRels.get(m[1]);
      if (!t2) continue;
      const txml = await text(resolve(path, t2));
      const head = txml ? /<table\b[^>]*>/.exec(txml)?.[0] : undefined;
      if (!head) continue;
      const rg = parseRange(attr(head, 'ref') ?? '');
      if (!rg || attr(head, 'headerRowCount') === '0') continue;
      const totals = +(attr(head, 'totalsRowCount') ?? 0);
      tables.push({ sheetName: name, range: { ...rg, r2: rg.r2 - totals }, name: attr(head, 'displayName') ?? attr(head, 'name') });
    }
    progress(from + width, 'Reading rows');
  }
  // defined names
  const names: NamedRange[] = [];
  const printNames: FastResult['printNames'] = [];
  for (const m of wbXml.matchAll(/<definedName\b([^>]*)>([\s\S]*?)<\/definedName>/g)) {
    const nm = attr(m[1], 'name') ?? '', ref = unxml(m[2]), local = attr(m[1], 'localSheetId');
    if (nm.startsWith('_xlnm')) { printNames.push({ Name: nm, Ref: ref, Sheet: local !== undefined ? +local : undefined }); continue; }
    if (!nm || local !== undefined || /hidden="(1|true)"/.test(m[1]) || /#REF!/.test(ref)) continue;
    names.push({ name: nm, ref: ref.replace(/^=/, '') });
  }
  return { sheets, tables, names, printNames, sheetXml, workbookXml: wbXml };
}
