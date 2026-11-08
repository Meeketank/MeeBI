import type { Range, CellAddr } from './types';

export function colToLetters(c: number): string {
  let s = '';
  let n = c + 1;
  while (n > 0) {
    const m = (n - 1) % 26;
    s = String.fromCharCode(65 + m) + s;
    n = Math.floor((n - 1) / 26);
  }
  return s;
}

export function lettersToCol(letters: string): number {
  let n = 0;
  const up = letters.toUpperCase();
  for (let i = 0; i < up.length; i++) n = n * 26 + (up.charCodeAt(i) - 64);
  return n - 1;
}

export const addrToA1 = (r: number, c: number) => `${colToLetters(c)}${r + 1}`;

export function parseA1(s: string): CellAddr | null {
  const m = /^\$?([A-Za-z]{1,7})\$?(\d+)$/.exec(s.trim());
  if (!m) return null;
  return { r: parseInt(m[2], 10) - 1, c: lettersToCol(m[1]) };
}

/** Parses "A1", "A1:C9", "A:C", "3:7". Returns a normalised range or null. */
export function parseRange(s: string): Range | null {
  const t = s.trim().replace(/\$/g, '');
  const parts = t.split(':');
  if (parts.length === 1) {
    const a = parseA1(parts[0]);
    return a ? { r1: a.r, c1: a.c, r2: a.r, c2: a.c } : null;
  }
  if (parts.length !== 2) return null;
  const [p, q] = parts;
  const a = parseA1(p), b = parseA1(q);
  if (a && b) return normRange({ r1: a.r, c1: a.c, r2: b.r, c2: b.c });
  if (/^[A-Za-z]{1,7}$/.test(p) && /^[A-Za-z]{1,7}$/.test(q)) {
    return normRange({ r1: 0, c1: lettersToCol(p), r2: MAX_ROWS - 1, c2: lettersToCol(q) });
  }
  if (/^\d+$/.test(p) && /^\d+$/.test(q)) {
    return normRange({ r1: parseInt(p, 10) - 1, c1: 0, r2: parseInt(q, 10) - 1, c2: MAX_COLS - 1 });
  }
  return null;
}

export function rangeToA1(r: Range): string {
  const a = addrToA1(r.r1, r.c1);
  if (r.r1 === r.r2 && r.c1 === r.c2) return a;
  return `${a}:${addrToA1(r.r2, r.c2)}`;
}

export const normRange = (r: Range): Range => ({
  r1: Math.min(r.r1, r.r2), c1: Math.min(r.c1, r.c2),
  r2: Math.max(r.r1, r.r2), c2: Math.max(r.c1, r.c2),
});

export const inRange = (r: Range, row: number, col: number) =>
  row >= r.r1 && row <= r.r2 && col >= r.c1 && col <= r.c2;

export const rangesIntersect = (a: Range, b: Range) =>
  a.r1 <= b.r2 && b.r1 <= a.r2 && a.c1 <= b.c2 && b.c1 <= a.c2;

export const cellKey = (r: number, c: number) => `${r}:${c}`;
export const parseKey = (k: string): CellAddr => {
  const i = k.indexOf(':');
  return { r: +k.slice(0, i), c: +k.slice(i + 1) };
};

export function quoteSheetName(name: string): string {
  return /^[A-Za-z_][A-Za-z0-9_.]*$/.test(name) && !/^[A-Za-z]{1,3}\d+$/i.test(name) && !/^[Rr]\d+[Cc]\d+$/i.test(name) ? name : `'${name.replace(/'/g, "''")}'`;
}

export const MAX_ROWS = 1_000_000_000;
export const MAX_COLS = 100_000_000;

/** How far a sheet's grid goes: 10,000,000 rows and 16,384 columns (A to XFD, as in Excel).
 * More rows than that belong in a big table, which keeps them on disk rather than in memory. */
export const SHEET_ROWS = 10_000_000;
export const SHEET_COLS = 16_384;
export const SHEET_LIMIT_MESSAGE = `A sheet goes up to row ${SHEET_ROWS.toLocaleString('en-US')} and column XFD (${SHEET_COLS.toLocaleString('en-US')} columns). For more rows, load the data as a big table (Data > Get data).`;
/** Is this cell past the end of a sheet's grid? */
export const pastSheetEnd = (r: number, c: number) => r >= SHEET_ROWS || c >= SHEET_COLS || r < 0 || c < 0 || !Number.isFinite(r) || !Number.isFinite(c);

let idCounter = 0;
export function newId(prefix = 'id'): string {
  idCounter = (idCounter + 1) % 1_000_000;
  return `${prefix}_${Date.now().toString(36)}${Math.random().toString(36).slice(2, 7)}${idCounter.toString(36)}`;
}
