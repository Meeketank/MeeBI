// Reading the tables people type into an add-in: numbers with commas, percentages and blanks,
// and building example tables.

import { LabError } from './quant';
import type { GridValue, LabValues } from './types';

/** "1,250" → 1250, "30%" → 0.3, "(40)" → -40, blank → NaN. */
export function toNumber(s: string | undefined | null): number {
  if (s === undefined || s === null) return NaN;
  let t = String(s).trim().replace(/[\s,_]/g, '').replace(/^[$€£₹¥]/, '');
  if (!t) return NaN;
  let neg = false;
  if (/^\(.*\)$/.test(t)) { neg = true; t = t.slice(1, -1); }
  let pct = false;
  if (t.endsWith('%')) { pct = true; t = t.slice(0, -1); }
  if (!/^[-+]?(\d+\.?\d*|\.\d+)(e[-+]?\d+)?$/i.test(t)) return NaN;
  const n = Number(t) * (pct ? 0.01 : 1);
  return neg ? -n : n;
}

export const isBlank = (s: string | undefined | null) => s === undefined || s === null || String(s).trim() === '';

/** A number that must be there. */
export function need(s: string | undefined, what: string): number {
  const n = toNumber(s);
  if (!Number.isFinite(n)) throw new LabError(isBlank(s) ? `Fill in ${what}.` : `${what} should be a number, not "${s}".`);
  return n;
}

/** A number that may be left blank. */
export function maybe(s: string | undefined, what: string): number | undefined {
  if (isBlank(s)) return undefined;
  return need(s, what);
}

export const str = (v: LabValues, k: string): string => (typeof v[k] === 'string' ? (v[k] as string) : '');
export function grid(v: LabValues, k: string): GridValue {
  const g = v[k];
  if (!g || typeof g === 'string') throw new LabError('A table is missing.');
  return g;
}

/** Rows with at least one non-blank cell. */
export const liveRows = (g: GridValue) => g.rows.filter(r => r.cells.some(c => !isBlank(c)) || !isBlank(r.label));

/** Row names, with "Row 3" for a blank one. */
export const rowNames = (g: GridValue, noun = 'Row') => liveRows(g).map((r, i) => r.label.trim() || `${noun} ${i + 1}`);

/** The numbers of a table, column by column for the first `cols` cells of each live row. */
export function matrix(g: GridValue, what = 'the table'): number[][] {
  return liveRows(g).map((r, i) => g.cols.map((c, j) => need(r.cells[j], `${what}, row ${r.label || i + 1}, ${c || `column ${j + 1}`}`)));
}

/** One column of numbers; blanks are skipped (for statistics). */
export function columnNumbers(g: GridValue, j: number): number[] {
  const out: number[] = [];
  for (const r of g.rows) {
    const s = r.cells[j];
    if (isBlank(s)) continue;
    const n = toNumber(s);
    if (!Number.isFinite(n)) throw new LabError(`"${s}" in ${g.cols[j] || `column ${j + 1}`} is not a number.`);
    out.push(n);
  }
  return out;
}

/** One column with blanks kept as null, so rows stay lined up (for regression and correlation). */
export function columnNullable(g: GridValue, j: number): (number | null)[] {
  return g.rows.filter(r => r.cells.some(c => !isBlank(c))).map(r => {
    const s = r.cells[j];
    if (isBlank(s)) return null;
    const n = toNumber(s);
    if (!Number.isFinite(n)) throw new LabError(`"${s}" in ${g.cols[j] || `column ${j + 1}`} is not a number.`);
    return n;
  });
}

/** Build a table from plain rows: `[label, ...cells]` when `labels`, else just cells. */
export function mk(cols: string[], rows: (string | number)[][], opts: { labels?: boolean; top?: (string | number)[]; bottom?: (string | number)[] } = {}): GridValue {
  const s = (x: string | number | undefined) => (x === undefined ? '' : String(x));
  return {
    cols,
    rows: rows.map(r => (opts.labels ? { label: s(r[0]), cells: r.slice(1).map(s) } : { label: '', cells: r.map(s) })),
    ...(opts.top ? { top: opts.top.map(s) } : {}),
    ...(opts.bottom ? { bottom: opts.bottom.map(s) } : {}),
  };
}

/** Rows from pasted text (tabs, commas or semicolons), first row as column names. */
export function gridFromText(text: string, hasLabels: boolean): GridValue | null {
  const lines = text.replace(/\r/g, '').split('\n').filter(l => l.trim());
  if (!lines.length) return null;
  const sep = lines[0].includes('\t') ? '\t' : lines[0].includes(';') && !lines[0].includes(',') ? ';' : ',';
  const split = (l: string) => l.split(sep).map(c => c.trim().replace(/^"(.*)"$/, '$1'));
  const head = split(lines[0]);
  const body = lines.slice(1).map(split);
  const cols = hasLabels ? head.slice(1) : head;
  return { cols, rows: body.map(r => (hasLabels ? { label: r[0] ?? '', cells: cols.map((_, j) => r[j + 1] ?? '') } : { label: '', cells: cols.map((_, j) => r[j] ?? '') })) };
}
