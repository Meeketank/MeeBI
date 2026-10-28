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

/** Rows whose column is past the watermark. */
export function rowsAfter(f: Frame, column: string, last: Raw): Frame {
  const i = colIndex(f, column);
  if (i < 0) throw new Error(`Column "${column}" is not in the query's result, so it can't be used for incremental refresh.`);
  if (last === null || last === '') return f;
  return { ...f, rows: f.rows.filter(r => greater(r[i] ?? null, last)) };
}

/** Old rows followed by new ones; new columns are matched by name, missing ones left blank. */
export function appendRows(old: Frame, fresh: Frame): Frame {
  const map = fresh.headers.map(h => colIndex(old, h));
  const rows = old.rows.slice();
  for (const r of fresh.rows) { const out: Raw[] = new Array(old.headers.length).fill(null); map.forEach((j, i) => { if (j >= 0) out[j] = r[i] ?? null; }); rows.push(out); }
  return { ...old, rows };
}

const pad = (n: number) => String(n).padStart(2, '0');
/** An Excel date serial as an ISO timestamp literal ('2024-05-01 13:30:00'). */
export function serialToIso(serial: number): string {
  const ms = Math.round((serial - 25569) * 86_400_000);
  const d = new Date(ms);
  return `${d.getUTCFullYear()}-${pad(d.getUTCMonth() + 1)}-${pad(d.getUTCDate())} ${pad(d.getUTCHours())}:${pad(d.getUTCMinutes())}:${pad(d.getUTCSeconds())}`;
}

/** Wrap a query so the database only returns rows past the watermark. */
export function incrementalSql(sql: string, column: string, last: Raw, isDate: boolean, d: SqlDialect): string {
  const body = sql.trim().replace(/;\s*$/, '');
  if (last === null || last === '') return body;
  // a whole day goes in as a date, so it compares with DATE and TIMESTAMP columns alike
  const lit = typeof last === 'number'
    ? (isDate ? `'${Number.isInteger(last) ? serialToIso(last).slice(0, 10) : serialToIso(last)}'` : String(last))
    : typeof last === 'boolean' ? (last ? '1' : '0') : `'${String(last).replace(/'/g, "''")}'`;
  return `SELECT * FROM (${body}) AS inc WHERE ${quoteIdent(column, d)} > ${lit}`;
}
