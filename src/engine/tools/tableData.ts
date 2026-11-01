// The plain table every tool works on: a name, optional column names, and rows of cells. Cells are
// text or numbers (as read from a file, a sheet or an image), so the tools don't depend on how
// the data was loaded.

export type Cell = string | number | boolean | null;

export interface DataSet {
  name: string;
  /** Column names, one per column (row 1 of the source, or Column 1, 2, ... when there is none). */
  headers: string[];
  rows: Cell[][];
}

export const cellText = (v: unknown): string => (v === null || v === undefined ? '' : typeof v === 'number' ? String(v) : String(v)).trim();

/** Column letters for index 0 → A, 26 → AA. */
export function letters(i: number): string {
  let s = '';
  for (let n = i + 1; n > 0; n = Math.floor((n - 1) / 26)) s = String.fromCharCode(65 + ((n - 1) % 26)) + s;
  return s;
}

/** Index for "B", "AA", or a column name (any case); -1 when nothing matches. */
export function columnIndex(ds: DataSet, ref: string): number {
  const t = ref.trim();
  const byName = ds.headers.findIndex(h => h.trim().toLowerCase() === t.toLowerCase());
  if (byName >= 0) return byName;
  if (/^[A-Za-z]{1,3}$/.test(t)) {
    let n = 0;
    for (const ch of t.toUpperCase()) n = n * 26 + ch.charCodeAt(0) - 64;
    return n - 1 < Math.max(ds.headers.length, 1) ? n - 1 : -1;
  }
  return -1;
}

/** A grid of cells (first row = names) as a DataSet. Blank trailing columns and rows are dropped. */
export function dataSetFromGrid(name: string, grid: unknown[][], opts: { header?: boolean } = {}): DataSet {
  const g = grid.map(r => r.map(c => (c === undefined ? null : (c as Cell))));
  let width = 0;
  g.forEach(r => { for (let c = r.length - 1; c >= 0; c--) if (cellText(r[c]) !== '') { width = Math.max(width, c + 1); break; } });
  const rows = g.map(r => Array.from({ length: width }, (_, c) => r[c] ?? null));
  while (rows.length && rows[rows.length - 1].every(c => cellText(c) === '')) rows.pop();
  if (opts.header === false || !rows.length) {
    return { name, headers: Array.from({ length: width }, (_, i) => `Column ${i + 1}`), rows };
  }
  const seen = new Map<string, number>();
  const headers = rows[0].map((h, i) => {
    let t = cellText(h) || `Column ${i + 1}`;
    const k = t.toLowerCase();
    const n = seen.get(k) ?? 0;
    seen.set(k, n + 1);
    if (n) t = `${t}_${n + 1}`;
    return t;
  });
  return { name, headers, rows: rows.slice(1) };
}

/** Grid including the header row, for writing to a sheet. */
export function toGrid(ds: DataSet): Cell[][] { return [ds.headers, ...ds.rows]; }

const NUM = /^[-+]?(?:\d{1,3}(?:,\d{3})+|\d+)?(?:\.\d+)?$/;
/** A number typed as text ("1,200", "45.5"); null otherwise. */
export function numberOf(v: unknown): number | null {
  if (typeof v === 'number') return Number.isFinite(v) ? v : null;
  const t = cellText(v).replace(/^[$€£₹]\s?/, '').replace(/%$/, '');
  if (!t || !NUM.test(t) || !/\d/.test(t)) return null;
  const n = Number(t.replace(/,/g, ''));
  return Number.isFinite(n) ? n : null;
}
