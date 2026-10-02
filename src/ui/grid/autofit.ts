// AutoFit: the column widths and row heights that fit the text in them, like double-clicking
// a header edge in Excel. Widths and heights are in unzoomed sheet pixels.
import type { Sheet, Value } from '../../engine/types';
import { DEFAULT_COL_WIDTH, DEFAULT_ROW_HEIGHT, getStyle } from '../../engine/workbook';
import { formatValue } from '../../engine/format';
import { usedExtent } from '../../engine/workbook';

const MAX_ROWS = 3000, MAX_COLS = 200, MAX_W = 500, MIN_W = 30, MAX_H = 400;
/** Wrapped text (headings, long notes) fits on one line up to this width; past it, it keeps wrapping. */
const MAX_WRAP_W = 320;

let ctx: CanvasRenderingContext2D | null = null;
function measure(text: string, font: string): number {
  if (!ctx && typeof document !== 'undefined') ctx = document.createElement('canvas').getContext('2d');
  if (!ctx) return text.length * 7;
  ctx.font = font;
  return ctx.measureText(text).width;
}

const fontFor = (st: ReturnType<typeof getStyle>) => `${st?.i ? 'italic ' : ''}${st?.b ? 'bold ' : ''}${Math.round((st?.fs ?? 11) * 1.2)}px ${st?.ff ? `"${st.ff}", ` : ''}"Inter Variable", Inter, system-ui, sans-serif`;
const lineHeight = (st: ReturnType<typeof getStyle>) => Math.round((st?.fs ?? 11) * 1.2 * 1.3);

/** Cells covered by a merge are left out: their text belongs to the whole merged area. */
function inMerge(sheet: Sheet, r: number, c: number) {
  return sheet.merges.some(m => (m.r1 !== m.r2 || m.c1 !== m.c2) && r >= m.r1 && r <= m.r2 && c >= m.c1 && c <= m.c2);
}

/** The width each column needs for its longest line of text. */
export function fitColumnWidths(sheet: Sheet, cols: number[], value: (r: number, c: number) => Value | null | undefined): Record<number, number> {
  const out: Record<number, number> = {};
  const rows = Math.min(usedExtent(sheet).rows, MAX_ROWS);
  for (const c of cols.slice(0, MAX_COLS)) {
    let w = MIN_W, any = false;
    for (let r = 0; r < rows; r++) {
      if (sheet.hiddenRows[r]) continue;
      const v = value(r, c);
      if (v === null || v === undefined || v === '') continue;
      if (inMerge(sheet, r, c)) continue;
      any = true;
      const st = getStyle(sheet, r, c);
      const text = formatValue(v, st?.nf).text;
      const font = fontFor(st);
      let widest = Math.max(...text.split('\n').map(line => measure(line, font)));
      // a wrapped heading like "Customer_Segment" gets its whole name on one line, like Excel; only very long text keeps wrapping
      if (st?.wrap) widest = Math.min(widest, MAX_WRAP_W);
      w = Math.max(w, widest + 14 + (st?.indent ?? 0) * 9 + (sheet.filter && r === sheet.filter.range.r1 && c >= sheet.filter.range.c1 && c <= sheet.filter.range.c2 ? 20 : 0));
    }
    // an empty column keeps its width instead of collapsing to a sliver
    if (any) out[c] = Math.min(MAX_W, Math.ceil(w));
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
export function fitRowHeights(sheet: Sheet, rows: number[], value: (r: number, c: number) => Value | null | undefined): Record<number, number | undefined> {
  const out: Record<number, number | undefined> = {};
  const cols = Math.min(usedExtent(sheet).cols, MAX_COLS);
  for (const r of rows.slice(0, 5000)) {
    let h = DEFAULT_ROW_HEIGHT;
    for (let c = 0; c < cols; c++) {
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
        const width = (sheet.colWidths[c] ?? DEFAULT_COL_WIDTH) - 8 - (st?.indent ?? 0) * 9;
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
export function fitTargets(idx: number, lo: number, hi: number): number[] {
  return idx >= lo && idx <= hi && hi > lo ? Array.from({ length: hi - lo + 1 }, (_, i) => lo + i) : [idx];
}

export function withColWidths(sheet: Sheet, widths: Record<number, number>): Sheet {
  return { ...sheet, colWidths: { ...sheet.colWidths, ...widths } };
}

export function withRowHeights(sheet: Sheet, heights: Record<number, number | undefined>): Sheet {
  const rh = { ...sheet.rowHeights };
  for (const [k, v] of Object.entries(heights)) { if (v === undefined) delete rh[+k]; else rh[+k] = v; }
  return { ...sheet, rowHeights: rh };
}

/**
 * Fits the columns, then the rows holding wrapped text in them, since a wider column needs fewer
 * lines (the heading row shrinks back to one line once its column is wide enough).
 */
export function autoFitColumns(sheet: Sheet, cols: number[], value: (r: number, c: number) => Value | null | undefined): Sheet {
  const next = withColWidths(sheet, fitColumnWidths(sheet, cols, value));
  const rows = Math.min(usedExtent(sheet).rows, MAX_ROWS);
  const wrapped: number[] = [];
  for (let r = 0; r < rows; r++) {
    if (sheet.hiddenRows[r]) continue;
    if (cols.some(c => getStyle(sheet, r, c)?.wrap && value(r, c) !== null && value(r, c) !== undefined && value(r, c) !== '')) wrapped.push(r);
  }
  if (!wrapped.length) return next;
  const fitted = fitRowHeights(next, wrapped, value);
  // keep a little extra height someone (or auto format) gave a heading row, but drop the room for extra lines
  for (const r of wrapped) {
    const was = sheet.rowHeights[r];
    if (was !== undefined) fitted[r] = Math.max(fitted[r] ?? DEFAULT_ROW_HEIGHT, Math.min(was, 28));
  }
  return withRowHeights(next, fitted);
}
