import type { Sheet, Value, Table } from '../../engine/types';
import { DEFAULT_COL_WIDTH, DEFAULT_ROW_HEIGHT, getStyle } from '../../engine/workbook';
import { formatValue } from '../../engine/format';
import { usedExtent } from '../../engine/workbook';

const MAX_W = 800, MIN_CONTENT_W = 64, MAX_H = 400;

let ctx: CanvasRenderingContext2D | null = null;
export function measure(text: string, font: string): number {
  if (!ctx && typeof document !== 'undefined') ctx = document.createElement('canvas').getContext('2d');
  if (!ctx) return text.length * 7.5;
  ctx.font = font;
  return ctx.measureText(text).width;
}

const widthCache = new Map<string, number>();
/** measure(), remembered: a column repeats the same few texts (regions, categories, dates). */
function measureCached(text: string, font: string): number {
  const key = font + '\u0000' + text;
  let w = widthCache.get(key);
  if (w === undefined) {
    if (widthCache.size > 50_000) widthCache.clear();
    w = measure(text, font);
    widthCache.set(key, w);
  }
  return w;
}
/** The font's pixel size, read from a fontFor() string. */
const fontPx = (font: string) => +(/(\d+)px/.exec(font)?.[1] ?? 14);

export const fontFor = (st: ReturnType<typeof getStyle>) => `${st?.i ? 'italic ' : ''}${st?.b ? 'bold ' : ''}${Math.round((st?.fs ?? 11) * 1.2)}px ${st?.ff ? `"${st.ff}", ` : ''}"Inter Variable", Inter, system-ui, sans-serif`;
const lineHeight = (st: ReturnType<typeof getStyle>) => Math.round((st?.fs ?? 11) * 1.2 * 1.3);

/** Cells covered by a merge are left out: their text belongs to the whole merged area. */
function inMerge(sheet: Sheet, r: number, c: number) {
  return sheet.merges.some(m => (m.r1 !== m.r2 || m.c1 !== m.c2) && r >= m.r1 && r <= m.r2 && c >= m.c1 && c <= m.c2);
}

/** The width each column needs for its longest line of text, like Excel's AutoFit. */
export function fitColumnWidths(
  sheet: Sheet,
  cols: number[],
  value: (r: number, c: number) => Value | null | undefined,
  tables: Table[] = [],
): Record<number, number> {
  const out: Record<number, number> = {};
  const maxTableEnd = tables
    .filter(t => t.sheetId === sheet.id)
    .reduce((m, t) => Math.max(m, t.endRow + 1), 0);

  // Scan all rows where data or styles could be present
  let maxStyleRow = 0;
  for (const k in sheet.styles) {
    const r = +k.slice(0, k.indexOf(':'));
    if (r + 1 > maxStyleRow) maxStyleRow = r + 1;
  }
  const rows = Math.max(usedExtent(sheet).rows, sheet.rows.length, maxTableEnd + 1, maxStyleRow, Math.min(sheet.rowCount, 1000));

  // the rows that carry a style of their own, per column: every other row takes the column's style,
  // so a long column is not looked up cell by cell (that made AutoFit slow on big sheets)
  const want = new Set(cols);
  const own = new Map<number, Set<number>>();
  for (const k in sheet.styles) {
    const i = k.indexOf(':'); const c = +k.slice(i + 1);
    if (!want.has(c)) continue;
    let set = own.get(c); if (!set) own.set(c, (set = new Set()));
    set.add(+k.slice(0, i));
  }
  const merged = sheet.merges.some(m => m.r1 !== m.r2 || m.c1 !== m.c2);
  const heads = tables.filter(t => t.sheetId === sheet.id);

  for (const c of cols) {
    let maxW = 0;
    let hasContent = false;
    const ownRows = own.get(c);
    const colSt = getStyle(sheet, -1, c);
    const colFont = fontFor(colSt);
    const headRows = new Set(heads.filter(t => c >= t.c1 && c <= t.c2).map(t => t.headerRow));
    const filterRow = sheet.filter && c >= sheet.filter.range.c1 && c <= sheet.filter.range.c2 ? sheet.filter.range.r1 : -1;

    for (let r = 0; r < rows; r++) {
      if (sheet.hiddenRows[r]) continue;
      const v = value(r, c);
      if (v === null || v === undefined || v === '') continue;
      if (merged && inMerge(sheet, r, c)) continue;

      hasContent = true;
      const special = headRows.has(r) || ownRows?.has(r);
      let st = special ? getStyle(sheet, r, c) : colSt;
      const isTableHead = headRows.has(r);
      if (isTableHead) st = { ...(st || {}), b: true };

      const text = formatValue(v, st?.nf).text;
      const font = special ? fontFor(st) : colFont;
      const isHeaderCell = isTableHead || r === filterRow;
      const filterRoom = isHeaderCell ? 26 : 0;
      const indentPx = (st?.indent ?? 0) * 10;
      const cellPad = 22; // 8px left/right padding + margin + safety buffer against numeric ###

      // Measure the full line width of text (if multi-line with \n, take the widest line)
      // Excel column AutoFit sizes to the full content width so nothing is truncated
      const extra = cellPad + indentPx + filterRoom;
      // no glyph is wider than the font size, so a text that can't beat the widest so far is not
      // measured: on a column of a million rows this skips nearly every cell
      if (text.length * fontPx(font) * 1.2 + extra <= maxW) continue;
      const lines = text.split('\n');
      const widest = lines.length > 1 ? Math.max(...lines.map(line => measureCached(line, font))) : measureCached(text, font);
      maxW = Math.max(maxW, widest + extra);
    }

    if (hasContent) {
      // Excel provides a clean minimum width (64px) for data columns so they never shrink to tiny slivers
      out[c] = Math.min(MAX_W, Math.max(MIN_CONTENT_W, Math.ceil(maxW)));
    } else {
      // If the column has no data, retain its existing custom width or default width (never shrink empty columns!)
      out[c] = sheet.colWidths[c] ?? DEFAULT_COL_WIDTH;
    }
  }
  return out;
}

/** How many lines a text takes when wrapped to a width. */
function wrappedLines(text: string, font: string, width: number): number {
  let lines = 0;
  for (const para of text.split('\n')) {
    const words = para.split(/(\s+)/);
    let line = '', n = 1;
    for (const w of words) {
      const next = line + w;
      if (line && measure(next.trimEnd(), font) > width) { n++; line = w.trimStart(); } else line = next;
    }
    lines += n;
  }
  return Math.max(1, lines);
}

/** The height each row needs: taller fonts, line breaks and wrapped text. Rows that need no more than the default get `undefined`. */
export function fitRowHeights(sheet: Sheet, rows: number[], value: (r: number, c: number) => Value | null | undefined, extent?: { rows: number; cols: number }): Record<number, number | undefined> {
  const out: Record<number, number | undefined> = {};
  const ext = extent ?? usedExtent(sheet);
  const maxCols = Math.max(ext.cols, sheet.colCount, 26);

  for (const r of rows) {
    let h = DEFAULT_ROW_HEIGHT;
    const colsToScan = Math.min(maxCols, Math.max(ext.cols, sheet.rows[r]?.length ?? 0, 50));

    for (let c = 0; c < colsToScan; c++) {
      if (sheet.hiddenCols[c]) continue;
      const v = value(r, c);
      if (v === null || v === undefined || v === '') continue;
      if (inMerge(sheet, r, c)) continue;
      const st = getStyle(sheet, r, c);
      const text = formatValue(v, st?.nf).text;
      const font = fontFor(st), lh = lineHeight(st);
      let need: number;
      if (st?.vert) need = text.length * lh + 8;
      else if (st?.rot) {
        const a = (Math.abs(st.rot) * Math.PI) / 180;
        need = Math.sin(a) * measure(text, font) + Math.cos(a) * lh + 8;
      } else {
        const width = (sheet.colWidths[c] ?? DEFAULT_COL_WIDTH) - 16 - (st?.indent ?? 0) * 9;
        const lines = st?.wrap ? wrappedLines(text, font, Math.max(10, width)) : text.split('\n').length;
        need = lines * lh + 6;
      }
      h = Math.max(h, need);
    }
    out[r] = h <= DEFAULT_ROW_HEIGHT ? undefined : Math.min(MAX_H, Math.ceil(h));
  }
  return out;
}

/** The selected columns (or rows) when the edge being double-clicked belongs to the selection, else just that one. */
export function fitTargets(idx: number, lo: number, hi: number, more: [number, number][] = []): number[] {
  // with several selected blocks (Ctrl+click), an edge inside any of them fits every selected column or row
  const spans: [number, number][] = [[lo, hi], ...more];
  if (!spans.some(([a, b]) => idx >= a && idx <= b) || (spans.length === 1 && hi <= lo)) return [idx];
  const out = new Set<number>();
  for (const [a, b] of spans) for (let i = a; i <= b && out.size < 1_100_000; i++) out.add(i);
  return [...out].sort((x, y) => x - y);
}

export function withColWidths(sheet: Sheet, widths: Record<number, number>): Sheet {
  return { ...sheet, colWidths: { ...sheet.colWidths, ...widths } };
}

export function withRowHeights(sheet: Sheet, heights: Record<number, number | undefined>): Sheet {
  const rh = { ...sheet.rowHeights };
  for (const [k, v] of Object.entries(heights)) { if (v === undefined) delete rh[+k]; else rh[+k] = v; }
  return { ...sheet, rowHeights: rh };
}
