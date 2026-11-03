// Incremental refresh: a query with a date or ID column only brings in the
// rows past the highest value already loaded, and adds them to the table
// instead of reading everything again. For a database or big file the "only
// newer rows" filter is part of the SQL, so old rows never travel.

import type { Raw } from './types';
import type { Frame, QueryStep, SqlDialect } from './pipeline';
import { colIndex, quoteIdent, describeQueryStep } from './pipeline';
import { compareValues } from './values';
import { naturalCompare } from './understand';

export interface IncrementalRefresh {
  /** the date or ID column (as named in the query's result) */
  column: string;
  /** the highest value loaded so far (shown to the user; the table itself is the source of truth) */
  last?: Raw;
}

/** Steps that look at more than one row at a time give a different answer on new rows alone. */
const WHOLE_TABLE: QueryStep['kind'][] = ['groupBy', 'pivot', 'removeDuplicates', 'sort', 'keepTop', 'removeTop', 'promoteHeaders', 'fillDown', 'fillUp', 'addIndex', 'append',
  'keepDuplicates', 'removeEmptyColumns', 'keepBottom', 'removeBottom', 'keepRange', 'reverseRows', 'transpose'];

/** Why a query cannot refresh incrementally, in plain words, or null when it can. */
export function incrementalBlocker(steps: QueryStep[]): string | null {
  const s = steps.find(x => !x.off && WHOLE_TABLE.includes(x.kind));
  return s ? `The step "${describeQueryStep(s)}" works on the whole table, so new rows alone would give a different result.` : null;
}

const greater = (a: Raw, b: Raw): boolean => {
  if (a === null || a === '') return false;
  if (b === null || b === '') return true;
  if (typeof a === 'string' && typeof b === 'string') return naturalCompare(a.toLowerCase(), b.toLowerCase()) > 0;
  return compareValues(a, b) > 0;
};

/** The highest value of a column (numbers and dates by value, text in natural order). */
export function watermark(f: Frame, column: string): Raw {
  const i = colIndex(f, column);
  if (i < 0) return null;
  let best: Raw = null;
  for (const r of f.rows) { const v = r[i] ?? null; if (greater(v, best)) best = v; }
  return best;
}

const same = (a: Raw, b: Raw) => !greater(a, b) && !greater(b, a) && a !== null && a !== '';

/** Rows whose column is past the watermark (or at it, with `inclusive`). */
export function rowsAfter(f: Frame, column: string, last: Raw, inclusive = false): Frame {
  const i = colIndex(f, column);
  if (i < 0) throw new Error(`Column "${column}" is not in the query's result, so it can't be used for incremental refresh.`);
  if (last === null || last === '') return f;
  return { ...f, rows: f.rows.filter(r => greater(r[i] ?? null, last) || (inclusive && same(r[i] ?? null, last))) };
}

/**
 * Old rows followed by new ones. Columns are matched by name; a column only the new rows have is
 * added (blank on the old rows) rather than dropped. With `at`, the new rows were read from the
 * watermark itself (inclusive), so the old rows at that value are replaced by the fresh ones:
 * a row that arrived late with the same timestamp comes in, and none is doubled.
 */
export function appendRows(old: Frame, fresh: Frame, at?: { column: string; value: Raw }): Frame {
  const headers = old.headers.slice();
  const formats = old.formats ? old.formats.slice() : undefined;
  const map = fresh.headers.map((h, i) => {
    const j = colIndex({ ...old, headers }, h);
    if (j >= 0) return j;
    headers.push(h);
    if (formats) formats.push(fresh.formats?.[i]);
    return headers.length - 1;
  });
  const wc = at ? colIndex(old, at.column) : -1;
  const keep = wc >= 0 && at && at.value !== null && at.value !== '' ? old.rows.filter(r => !same(r[wc] ?? null, at.value)) : old.rows;
  const width = headers.length;
  const rows = keep.map(r => (r.length < width ? [...r, ...new Array(width - r.length).fill(null)] : r));
  for (const r of fresh.rows) { const out: Raw[] = new Array(width).fill(null); map.forEach((j, i) => { out[j] = r[i] ?? null; }); rows.push(out); }
  return { ...old, headers, rows, ...(formats ? { formats } : {}) };
}

/** What incremental refresh cannot see, said with each refresh so the table is never taken as a full reload. */
export const INCREMENTAL_LIMITS = 'Rows changed, deleted or back-dated before that point are not read again; a full refresh (turn incremental off and refresh) brings the table fully in line with the source.';

const pad = (n: number) => String(n).padStart(2, '0');
/** An Excel date serial as an ISO timestamp literal ('2024-05-01 13:30:00'). */
export function serialToIso(serial: number): string {
  const ms = Math.round((serial - 25569) * 86_400_000);
  const d = new Date(ms);
  return `${d.getUTCFullYear()}-${pad(d.getUTCMonth() + 1)}-${pad(d.getUTCDate())} ${pad(d.getUTCHours())}:${pad(d.getUTCMinutes())}:${pad(d.getUTCSeconds())}`;
}

/** Wrap a query so the database only returns rows past the watermark. */
export function incrementalSql(sql: string, column: string, last: Raw, isDate: boolean, d: SqlDialect, inclusive = false): string {
  const body = sql.trim().replace(/;\s*$/, '');
  if (last === null || last === '') return body;
  // a whole day goes in as a date, so it compares with DATE and TIMESTAMP columns alike
  const lit = typeof last === 'number'
    ? (isDate ? `'${Number.isInteger(last) ? serialToIso(last).slice(0, 10) : serialToIso(last)}'` : String(last))
    : typeof last === 'boolean' ? (last ? '1' : '0') : `'${String(last).replace(/'/g, "''")}'`;
  return `SELECT * FROM (${body}) AS inc WHERE ${quoteIdent(column, d)} ${inclusive ? '>=' : '>'} ${lit}`;
}
