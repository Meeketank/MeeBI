// Which row of a grid holds the column names, and how sure we are of it. When the rows give no clear
// sign (every cell is words, and none of the first row's cells reads like a column name), the paste
// dialog asks the person instead of guessing.

import { shapeOf, headerish } from './stackedTable';

const str = (v: unknown) => (v === null || v === undefined ? '' : String(v)).trim();

/**
 * How strongly `header` reads as column names over `body`: a word over a column of numbers or dates,
 * a cell that reads like a column name, minus cells that look like data or repeat further down.
 */
export function headerEvidence(header: unknown[], body: unknown[][]): number {
  let e = 0;
  const rows = body.slice(0, 200);
  header.forEach((h0, j) => {
    const h = str(h0);
    if (!h) return;
    const hs = shapeOf(h);
    if (hs !== 'text') { e -= 1; return; }
    const col = rows.map(r => str(r[j])).filter(Boolean);
    if (col.length) {
      const typed = col.filter(v => shapeOf(v) !== 'text').length / col.length;
      if (typed >= 0.7) e += 1;
      if (col.some(v => v.toLowerCase() === h.toLowerCase())) e -= 0.75;
      // a short label over long values is how a heading looks
      const avg = col.reduce((a, v) => a + v.length, 0) / col.length;
      if (h.length <= 20 && avg > h.length * 1.6) e += 0.2;
    }
    if (headerish(h)) e += 0.6;
  });
  return e;
}

/** True when a row is a title over the table (one or two filled cells in a wide grid), not column names. */
export function titleRow(row: unknown[], width: number): boolean {
  const filled = row.map(str).filter(Boolean);
  return width >= 3 && filled.length > 0 && filled.length <= 2 && filled.length < width / 2;
}

export interface HeaderPick {
  /** Rows above the column names (titles, dates). */
  preamble: string[];
  /** Index of the row with the column names; -1 for none. */
  header: number;
  /** True when the rows clearly show which row has the names. */
  sure: boolean;
  /** Rows worth offering when not sure. */
  options: number[];
}

/** Find the column-name row in `grid` (cells as text). */
export function pickHeader(grid: unknown[][]): HeaderPick {
  const width = Math.max(0, ...grid.map(r => r.length));
  const preamble: string[] = [];
  let i = 0;
  while (i < Math.min(3, grid.length - 2) && titleRow(grid[i], width)) { preamble.push(grid[i].map(str).filter(Boolean).join(' · ')); i++; }
  if (i >= grid.length) return { preamble, header: -1, sure: false, options: [] };
  const ev = (h: number) => headerEvidence(grid[h], grid.slice(h + 1));
  const e0 = ev(i);
  const e1 = i + 1 < grid.length - 1 ? ev(i + 1) : -99;
  const numericTop = grid[i].map(str).filter(Boolean).some(c => shapeOf(c) !== 'text');
  const options = [i];
  if (e1 > -99 && !grid[i + 1].map(str).some(c => c && shapeOf(c) !== 'text')) options.push(i + 1);
  // the first row has numbers in it: most likely there is no header row at all
  if (numericTop) return { preamble, header: -1, sure: e0 < -1 && grid.length > 2 && grid.slice(i + 1).every(r => r.map(str).some(c => c && shapeOf(c) !== 'text')), options };
  const sure = e0 >= 1 && e0 >= e1 + 0.5;
  if (!sure && e1 > e0 + 0.5) return { preamble, header: i + 1, sure: false, options };
  return { preamble, header: i, sure, options };
}
