// Row geometry and per-row formats for a big table. A big table's rows are records in DuckDB, shown
// a window at a time; what a sheet keeps per row (its height, whether it is hidden, its notes, links,
// formats and outline level) is kept on the table's sheet under the row the record is shown on, the
// way column widths and column formats already are. Nothing here touches DuckDB, so it runs anywhere.

import type { Sheet } from './types';

/** Rows of different heights (and hidden ones, 0 high) in a list of `count` rows that are otherwise `base` high. */
export interface RowLayout {
  count: number;
  base: number;
  /** pixels above the top of row `pos` */
  offset(pos: number): number;
  /** how high row `pos` is (0 when hidden) */
  size(pos: number): number;
  hidden(pos: number): boolean;
  /** the row that contains pixel `y` (never a hidden row unless every row is) */
  at(y: number): number;
  total: number;
  /** the closest shown row at or after `pos` going in `dir`, or -1 when there is none */
  shown(pos: number, dir: 1 | -1): number;
}

/**
 * `sizes` maps a row to its height in pixels (0: hidden); rows it leaves out are `base`. The lookups
 * are binary searches over the rows that differ, so ten million rows cost as little as a hundred.
 */
export function makeRowLayout(count: number, base: number, sizes: Record<number, number>): RowLayout {
  const entries = Object.entries(sizes)
    .map(([k, v]) => [Number(k), Math.max(0, v)] as const)
    .filter(([p, v]) => Number.isInteger(p) && p >= 0 && p < count && v !== base)
    .sort((a, b) => a[0] - b[0]);
  const ps = entries.map(e => e[0]);
  const ss = entries.map(e => e[1]);
  // cum[i]: how much taller than `base` the rows before override i are, added up
  const cum = new Float64Array(ps.length + 1);
  for (let i = 0; i < ps.length; i++) cum[i + 1] = cum[i] + ss[i] - base;
  /** the number of overrides at rows before `pos` */
  const before = (pos: number) => {
    let lo = 0, hi = ps.length;
    while (lo < hi) { const mid = (lo + hi) >> 1; if (ps[mid] < pos) lo = mid + 1; else hi = mid; }
    return lo;
  };
  const offset = (pos: number) => {
    const p = Math.max(0, Math.min(pos, count));
    return p * base + cum[before(p)];
  };
  const total = offset(count);
  const sizeAt = (pos: number) => {
    const i = before(pos);
    return ps[i] === pos ? ss[i] : base;
  };
  const at = (y: number) => {
    if (count <= 0) return 0;
    if (y <= 0) return 0;
    if (y >= total) return count - 1;
    // the last override whose top is at or above y
    let lo = 0, hi = ps.length;
    while (lo < hi) {
      const mid = (lo + hi) >> 1;
      if (ps[mid] * base + cum[mid] <= y) lo = mid + 1; else hi = mid;
    }
    const i = lo - 1;
    if (i < 0) return Math.min(count - 1, Math.floor(y / base));
    const top = ps[i] * base + cum[i];
    if (y < top + ss[i]) return ps[i];
    // past this override, rows are `base` high up to the next override
    const pos = ps[i] + 1 + Math.floor((y - top - ss[i]) / base);
    return Math.min(count - 1, pos);
  };
  const shown = (pos: number, dir: 1 | -1) => {
    let p = pos;
    while (p >= 0 && p < count) {
      if (sizeAt(p) > 0) return p;
      p += dir;
    }
    return -1;
  };
  return { count, base, offset, size: sizeAt, hidden: p => sizeAt(p) === 0, at, total, shown };
}

/**
 * The sizes of a big table's rows from its sheet: `rowHeights` (unzoomed pixels) and `hiddenRows`
 * are kept under the sheet's row numbers, and the record at position `pos` is shown on sheet row
 * `firstRow + pos`. Only rows that differ from the default are returned.
 */
export function bigRowSizes(sheet: Pick<Sheet, 'rowHeights' | 'hiddenRows'> | undefined, firstRow: number, count: number, base: number, zoom: number): Record<number, number> {
  const out: Record<number, number> = {};
  if (!sheet) return out;
  for (const [k, h] of Object.entries(sheet.rowHeights ?? {})) {
    const pos = Number(k) - firstRow;
    if (pos >= 0 && pos < count && h > 0) { const px = Math.round(h * zoom); if (px !== base) out[pos] = px; }
  }
  for (const k of Object.keys(sheet.hiddenRows ?? {})) {
    const pos = Number(k) - firstRow;
    if (pos >= 0 && pos < count && sheet.hiddenRows[Number(k)]) out[pos] = 0;
  }
  return out;
}

/** The rows from `first` that fill `height` pixels (plus the one cut off at the bottom), hidden rows left out. */
export function rowsInView(layout: RowLayout, first: number, height: number, limit = 400): number[] {
  const out: number[] = [];
  let used = 0, p = layout.shown(first, 1);
  while (p >= 0 && p < layout.count && out.length < limit) {
    out.push(p);
    used += layout.size(p);
    if (used >= height) break;
    p = layout.shown(p + 1, 1);
  }
  return out;
}

/**
 * The scroll position (0 to 1 of the scrollbar's range) that puts `y` pixels of content at the top of
 * a view `viewH` high, for content `total` high: scrolling covers `total - viewH` pixels of content.
 */
export function scrollToY(frac: number, total: number, viewH: number): number {
  return Math.max(0, Math.min(1, frac)) * Math.max(0, total - viewH);
}

// ── rows of the sheet that move when records are deleted ──

const shiftNum = <T,>(m: Record<number, T> | undefined, lo: number, n: number): Record<number, T> | undefined => {
  if (!m) return m;
  const out: Record<number, T> = {};
  for (const [k, v] of Object.entries(m)) {
    const r = Number(k);
    if (r < lo) out[r] = v; else if (r >= lo + n) out[r - n] = v;
  }
  return out;
};
const shiftKeyed = <T,>(m: Record<string, T> | undefined, lo: number, n: number): Record<string, T> | undefined => {
  if (!m) return m;
  const out: Record<string, T> = {};
  for (const [k, v] of Object.entries(m)) {
    const [r, c] = k.split(':').map(Number);
    if (r < lo) out[k] = v; else if (r >= lo + n) out[`${r - n}:${c}`] = v;
  }
  return out;
};

/**
 * What a sheet keeps under its rows, after rows `lo` to `hi` are deleted: the rows below move up, and
 * what belonged to the deleted rows goes. (Row heights, hidden rows, outline levels, notes, comments,
 * links, cell formats and ignored errors.)
 */
export function dropSheetRows(sheet: Sheet, lo: number, hi: number): Sheet {
  const n = hi - lo + 1;
  if (n <= 0) return sheet;
  return {
    ...sheet,
    rowHeights: shiftNum(sheet.rowHeights, lo, n) ?? {},
    hiddenRows: shiftNum(sheet.hiddenRows, lo, n) ?? {},
    rowLevels: shiftNum(sheet.rowLevels, lo, n),
    styles: shiftKeyed(sheet.styles, lo, n) ?? {},
    notes: shiftKeyed(sheet.notes, lo, n),
    comments: shiftKeyed(sheet.comments, lo, n),
    links: shiftKeyed(sheet.links, lo, n),
    ignoredErrors: shiftKeyed(sheet.ignoredErrors, lo, n),
    unlocked: shiftKeyed(sheet.unlocked, lo, n),
  };
}

/** Whether a sheet has anything kept under rows from `firstRow` down (so deleting rows needs to move it). */
export function hasRowFormats(sheet: Sheet, firstRow: number): boolean {
  const below = (m: Record<number, unknown> | undefined) => !!m && Object.keys(m).some(k => Number(k) >= firstRow);
  const belowKeyed = (m: Record<string, unknown> | undefined) => !!m && Object.keys(m).some(k => Number(k.split(':')[0]) >= firstRow);
  return below(sheet.rowHeights) || below(sheet.hiddenRows) || below(sheet.rowLevels) || belowKeyed(sheet.styles) || belowKeyed(sheet.notes)
    || belowKeyed(sheet.comments) || belowKeyed(sheet.links) || belowKeyed(sheet.ignoredErrors) || belowKeyed(sheet.unlocked);
}

// ── the most rows one outline group or hide covers ──

/** Groups and hidden rows are kept one entry per row, so a single step covers up to this many. */
export const MAX_ROWS_PER_STEP = 100_000;

// ── paste special on a big table ──

export interface SpecialOpts { what: 'all' | 'values' | 'formulas' | 'formats' | 'validation' | 'notes'; op: 'none' | 'add' | 'subtract' | 'multiply' | 'divide'; skipBlanks: boolean; transpose: boolean }

/** The grid of text a Paste Special puts into a big table: transposed when asked, blanks left out of the way. */
export function specialGrid(grid: string[][], o: Pick<SpecialOpts, 'transpose'>): string[][] {
  if (!o.transpose) return grid;
  const h = grid.length, w = Math.max(0, ...grid.map(r => r.length));
  return Array.from({ length: w }, (_, j) => Array.from({ length: h }, (_, i) => grid[i][j] ?? ''));
}

/** A pasted number combined with the cell's number (Paste Special > Add, Subtract, Multiply, Divide). null: it can't be done. */
export function combine(old: number, pasted: number, op: SpecialOpts['op']): number | null {
  switch (op) {
    case 'add': return old + pasted;
    case 'subtract': return old - pasted;
    case 'multiply': return old * pasted;
    case 'divide': return pasted === 0 ? null : old / pasted;
    default: return pasted;
  }
}

// ── page breaks on a big table ──

/**
 * Where the printed pages of a big table start: wherever the next row would not fit on the page
 * (`pageH` pixels of rows, the heading taking `headerH` of the first), and at each manual break (sheet
 * rows). Positions are record positions. Only the breaks from `from` to `to` are worked out, so a
 * ten-million-row table costs about one screen.
 */
export function pageBreakPositions(layout: RowLayout, firstRow: number, pageH: number, headerH: number, manual: number[], from: number, to: number): { pos: number; manual: boolean }[] {
  if (pageH <= 0 || layout.count === 0) return [];
  const man = [...new Set(manual.map(r => r - firstRow).filter(p => p > 0 && p < layout.count))].sort((a, b) => a - b);
  const starts = [0, ...man];
  const found = new Map<number, boolean>();
  for (let m = 0; m < starts.length; m++) {
    const start = starts[m], end = m + 1 < starts.length ? starts[m + 1] : layout.count;
    if (m > 0 && start >= from && start <= to) found.set(start, true);
    const y0 = layout.offset(start) - (m === 0 ? headerH : 0), yEnd = layout.offset(end);
    let k = Math.max(1, Math.floor((layout.offset(Math.max(start, from)) - y0) / pageH));
    for (; y0 + k * pageH < yEnd; k++) {
      const pos = layout.at(y0 + k * pageH);
      if (pos > to) break;
      if (pos > start && pos < end && pos >= from && !found.has(pos)) found.set(pos, false);
    }
  }
  return [...found].map(([pos, manual]) => ({ pos, manual })).sort((a, b) => a.pos - b.pos);
}

/**
 * The page a record is printed on (1 is the first), counting the pages of each stretch between manual
 * breaks. `headerH` is the heading's share of the first page.
 */
export function pageNumberAt(layout: RowLayout, firstRow: number, pageH: number, headerH: number, manual: number[], pos: number): number {
  if (pageH <= 0 || layout.count === 0) return 1;
  const man = [...new Set(manual.map(r => r - firstRow).filter(p => p > 0 && p < layout.count))].sort((a, b) => a - b);
  let n = 1, start = 0;
  for (const m of man) {
    if (m > pos) break;
    const last = layout.shown(m - 1, -1);
    const used = last < 0 ? 0 : layout.offset(last) + layout.size(last) - layout.offset(start) + (start === 0 ? headerH : 0);
    n += Math.max(1, Math.ceil(used / pageH - 1e-9));
    start = m;
  }
  const bottom = layout.offset(pos) + layout.size(pos) - layout.offset(start) + (start === 0 ? headerH : 0);
  return n + Math.max(0, Math.ceil(bottom / pageH - 1e-9) - 1);
}
