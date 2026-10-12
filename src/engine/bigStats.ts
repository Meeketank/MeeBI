// Statistics of big tables over every row. A big table's sheet holds a preview
// (the first rows), so anything that reads rows one by one (outliers, months,
// correlations, lists, the records themselves) would only see the preview.
// Here those reads are written as SQL that DuckDB runs over the whole table
// (io/bigStats.ts runs them):
//
//   column totals  filled cells, distinct values, smallest, largest and total of
//                  each column, and every value with its count when there are few;
//                  kept per table version, so profiles (understand.ts) use them
//                  whenever they are known
//   statistics     asked for inside a pass (io/bigTables withBigAnswers): the
//                  engine asks with askBig, a pass that has no answer yet notes the
//                  question, the answers are worked out and the pass runs again.
//                  Without an answer the caller reads the preview, as before.

import type { BigTableRef, Raw, Table, Value, VisualFilter } from './types';
import type { ColType, Model } from './model';
import type { SqlColumn } from './bigQuery';
import { bigVersion } from './bigEdits';

// ── column totals ─────────────────────────────────────────────────────────

export interface BigColumnTotals {
  name: string;
  type: ColType;
  /** cells that are not blank */
  filled: number;
  /** different values (text compared without case); exact when `values` is given or the count is small */
  distinct: number;
  /** numbers and dates (as serials) */
  min?: number; max?: number; sum?: number; nums?: number;
  /** every value with its count, most common first, when a text or yes/no column has few */
  values?: { label: string; count: number }[];
}
export interface BigTotals { rows: number; columns: BigColumnTotals[] }

/** Text and yes/no columns with at most this many values have each value listed. */
export const VALUE_LIST = 2000;

/** By view and version of the rows (see bigEdits bigVersion), so an edit makes them again. */
const totals = new Map<string, BigTotals>();
const totalsKey = (ref: BigTableRef) => ref.view + '\u0001' + bigVersion(ref);
let totalsVersion = 0;

/** The totals of a big table, when they have been worked out for its current rows. */
export function bigTotals(t: Table | undefined): BigTotals | undefined {
  return t?.big ? totals.get(totalsKey(t.big)) : undefined;
}
export function bigColumnTotals(t: Table | undefined, column: string): BigColumnTotals | undefined {
  const n = column.trim().toLowerCase();
  return bigTotals(t)?.columns.find(c => c.name.trim().toLowerCase() === n);
}
export function putBigTotals(ref: BigTableRef, value: BigTotals) {
  totals.set(totalsKey(ref), value);
  while (totals.size > 20) totals.delete(totals.keys().next().value!);
  totalsVersion++;
}
/** Changes whenever new totals arrive, so caches built from profiles start again. */
export const bigTotalsVersion = () => totalsVersion;

/** How many rows a table really has: every row of a big table, else the rows in memory. */
export function realRows(model: Model, tableId: string): number {
  const t = model.table(tableId);
  return t?.big ? bigTotals(t)?.rows ?? t.big.rows : model.dataset(tableId)?.rowCount ?? 0;
}

// ── statistics asked for in a pass ────────────────────────────────────────

export type BigStat =
  /** median and spread of a number, and the values far from it (robust z-score above 3.5) */
  | { kind: 'robust'; column: string; labels: string[]; filters: VisualFilter[]; high?: boolean; spread: 'range' | 'mean' }
  /** per month of a date (y * 12 + month - 1): the total and count of a number (or of rows), and the days with dates */
  | { kind: 'months'; date: string; value?: string }
  /** per day of a date (its serial): the total of a number, or the rows */
  | { kind: 'days'; date: string; value?: string }
  /** Pearson r of two numbers row by row; `trim` leaves out rows where either is an outlier */
  | { kind: 'corr'; a: string; b: string; filters: VisualFilter[]; trim?: boolean }
  /** a target date against `now`: dates filled, past, due within 30 days, and the oldest past one */
  | { kind: 'due'; column: string; now: number; filters: VisualFilter[] }
  /** a column holding lists ("Java^SQL"): rows with items, different items, the 5 most common */
  | { kind: 'list'; column: string; sep: string; filters: VisualFilter[] }
  /** the rows themselves: how many pass, and the first `limit` (by `order` when given) */
  | { kind: 'records'; columns: string[]; filters: VisualFilter[]; order?: { column: string; desc: boolean }; limit: number }
  /** a uniform random sample of the rows that pass, for work that needs every value of many columns */
  | { kind: 'sample'; columns: string[]; filters: VisualFilter[]; rows: number };

export interface RobustStat { n: number; median: number; spread: number; far: number; high: number; low: number; top: { x: number; z: number; labels: Value[] }[] }
export interface MonthStat { key: number; sum: number; n: number; days: number }
export interface DayStat { day: number; sum: number }
export interface CorrStat { n: number; r: number }
export interface DueStat { filled: number; past: number; soon: number; oldest: number | null }
export interface ListStat { rows: number; distinct: number; top: { label: string; n: number }[] }
export interface RecordsStat {
  /** rows that pass the filters (with a value in the order column, when ordered) */
  count: number;
  /** average of the order column over those rows */
  avg: number | null;
  rows: Value[][];
}
export interface SampleStat { cols: Value[][]; n: number; of: number }

type ResultOf<K> = K extends 'robust' ? RobustStat : K extends 'months' ? MonthStat[] : K extends 'days' ? DayStat[] : K extends 'corr' ? CorrStat
  : K extends 'due' ? DueStat : K extends 'list' ? ListStat : K extends 'records' ? RecordsStat : K extends 'sample' ? SampleStat : never;

/** Set by io/bigTables while a pass runs; undefined means "not known yet, use the preview". */
export const bigStats: { lookup: ((model: Model, tableId: string, stat: BigStat) => unknown) | null; epoch: number } = { lookup: null, epoch: 0 };

/** A statistic over every row of a big table, or undefined (not big, or not worked out yet). */
export function askBig<S extends BigStat>(model: Model, t: Table | undefined, stat: S): ResultOf<S['kind']> | undefined {
  if (!t?.big || !bigStats.lookup) return undefined;
  return (bigStats.lookup(model, t.id, stat) ?? undefined) as ResultOf<S['kind']> | undefined;
}

// ── SQL ───────────────────────────────────────────────────────────────────

const qi = (s: string) => '"' + s.replace(/"/g, '""') + '"';
const qs = (s: string) => `'${s.replace(/'/g, "''")}'`;
const serial = (x: string) => `(epoch_ms(CAST(${x} AS TIMESTAMP)) / 86400000.0 + 25569)`;
const lit = (n: number) => (isFinite(n) ? `${n}::DOUBLE` : 'NULL');

/** Where a statistic is read from: the table (named b), its columns and the filters as conditions. */
export interface StatSource { relation: string; columns: SqlColumn[]; where: string[] }

function col(src: StatSource, name: string): SqlColumn | undefined {
  const n = name.trim().toLowerCase();
  return src.columns.find(c => c.name.trim().toLowerCase() === n);
}
/** A column as a number: numbers as they are, dates as serials; null when it is neither. */
function numExpr(src: StatSource, name: string): string | null {
  const c = col(src, name);
  if (!c) return null;
  const x = `b.${qi(c.name)}`;
  return c.type === 'number' ? `CAST(${x} AS DOUBLE)` : c.type === 'date' ? serial(x) : c.type === 'bool' ? `CAST(${x} AS DOUBLE)` : null;
}
const rawExpr = (src: StatSource, name: string) => { const c = col(src, name); return c ? `b.${qi(c.name)}` : 'NULL'; };
const whereOf = (src: StatSource, more: string[] = []) => { const w = [...src.where, ...more]; return w.length ? ` WHERE ${w.join(' AND ')}` : ''; };

/** One statement for the totals of every column, and one for the value lists (built from the first's answer). */
export function totalsSql(relation: string, columns: SqlColumn[]): string {
  const parts = ['COUNT(*)'];
  for (const c of columns) {
    const x = qi(c.name);
    if (c.type === 'text') parts.push(`COUNT(NULLIF(trim(CAST(${x} AS VARCHAR)), ''))`, `approx_count_distinct(NULLIF(lower(trim(CAST(${x} AS VARCHAR))), ''))`);
    else parts.push(`COUNT(${x})`, `approx_count_distinct(${x})`);
    if (c.type === 'number') parts.push(`MIN(CAST(${x} AS DOUBLE))`, `MAX(CAST(${x} AS DOUBLE))`, `SUM(CAST(${x} AS DOUBLE))`);
    else if (c.type === 'date') parts.push(`MIN(${serial(x)})`, `MAX(${serial(x)})`, 'NULL');
    else parts.push('NULL', 'NULL', 'NULL');
  }
  return `SELECT ${parts.join(', ')} FROM ${relation}`;
}

/** Read the totals statement's answer. */
export function readTotals(columns: SqlColumn[], row: Raw[]): BigTotals {
  const n = (v: Raw | undefined) => (typeof v === 'number' && isFinite(v) ? v : undefined);
  const out: BigColumnTotals[] = columns.map((c, i) => {
    const at = 1 + i * 5;
    const t: BigColumnTotals = { name: c.name, type: c.type, filled: n(row[at]) ?? 0, distinct: n(row[at + 1]) ?? 0 };
    if (c.type === 'number' || c.type === 'date') { t.min = n(row[at + 2]); t.max = n(row[at + 3]); t.sum = c.type === 'number' ? n(row[at + 4]) ?? 0 : undefined; t.nums = t.filled; }
    return t;
  });
  return { rows: n(row[0]) ?? 0, columns: out };
}

/**
 * The exact values of text and yes/no columns with few of them, and the exact number of different
 * values of numbers with few of them (approximate counts are close, but "two values" must be exact).
 */
export function valuesSql(relation: string, t: BigTotals): string | null {
  const parts: string[] = [];
  t.columns.forEach((c, i) => {
    const x = qi(c.name);
    if ((c.type === 'text' || c.type === 'bool') && c.distinct <= VALUE_LIST * 1.1) {
      const label = c.type === 'bool' ? `upper(CAST(${x} AS VARCHAR))` : `trim(CAST(${x} AS VARCHAR))`;
      parts.push(`SELECT ${i} AS c, min(${label}) AS label, COUNT(*) AS n FROM ${relation} WHERE NULLIF(trim(CAST(${x} AS VARCHAR)), '') IS NOT NULL GROUP BY lower(${label})`);
    } else if ((c.type === 'number' || c.type === 'date') && c.distinct <= 100) {
      parts.push(`SELECT ${i} AS c, NULL AS label, COUNT(DISTINCT ${x}) AS n FROM ${relation}`);
    }
  });
  return parts.length ? parts.join(' UNION ALL ') : null;
}

/** Put the exact values into the totals. */
export function readValues(t: BigTotals, rows: Raw[][]): BigTotals {
  const lists = new Map<number, { label: string; count: number }[]>();
  const exact = new Map<number, number>();
  for (const [c, label, n] of rows) {
    const i = Number(c), k = Number(n) || 0;
    if (label === null || label === undefined) exact.set(i, k);
    else { const l = lists.get(i) ?? []; l.push({ label: String(label), count: k }); lists.set(i, l); }
  }
  return {
    rows: t.rows,
    columns: t.columns.map((c, i) => {
      const l = lists.get(i);
      if (l) {
        l.sort((a, b) => b.count - a.count || (a.label < b.label ? -1 : 1));
        return l.length <= VALUE_LIST ? { ...c, distinct: l.length, values: l } : { ...c, distinct: l.length };
      }
      if ((c.type === 'text' || c.type === 'bool') && c.filled === 0) return { ...c, distinct: 0, values: [] };
      return exact.has(i) ? { ...c, distinct: exact.get(i)! } : c;
    }),
  };
}

/** Median, spread and count of a number (the first step of `robust`). */
export function robustSql(src: StatSource, s: Extract<BigStat, { kind: 'robust' }>): string | null {
  const x = numExpr(src, s.column);
  if (!x) return null;
  return `WITH v AS (SELECT ${x} AS x FROM ${src.relation} b${whereOf(src, [`isfinite(${x})`])}), m AS (SELECT quantile_cont(x, 0.5) AS med, COUNT(*) AS n, MIN(x) AS lo, MAX(x) AS hi FROM v) `
    + `SELECT m.n, m.med, (SELECT quantile_cont(abs(x - m.med), 0.5) FROM v), (SELECT AVG(abs(x - m.med)) FROM v), m.lo, m.hi FROM m`;
}

/** The spread a robust z-score divides by, with the same stand-ins the in-memory code uses when it is 0. */
export function robustSpread(s: Extract<BigStat, { kind: 'robust' }>, mad: number, meanDev: number, lo: number, hi: number): number {
  if (mad) return mad;
  return s.spread === 'range' ? (hi - lo) / 10 || 1 : meanDev / 0.8 || 1;
}

/** The values far from the median (the second step), the furthest first, with their labels. */
export function robustFarSql(src: StatSource, s: Extract<BigStat, { kind: 'robust' }>, med: number, spread: number, limit = 12): string | null {
  const x = numExpr(src, s.column);
  if (!x) return null;
  const z = `(0.6745 * (${x} - ${lit(med)}) / ${lit(spread)})`;
  const far = s.high ? `${z} > 3.5` : `abs(${z}) > 3.5`;
  const w = whereOf(src, [`isfinite(${x})`, far]);
  const labels = s.labels.map((l, i) => `${rawExpr(src, l)} AS l${i}`);
  return `SELECT ${x} AS x, ${z} AS z${labels.length ? ', ' + labels.join(', ') : ''}, (SELECT COUNT(*) FROM ${src.relation} b${w}) AS far, (SELECT COUNT(*) FROM ${src.relation} b${w} AND ${z} > 0) AS high `
    + `FROM ${src.relation} b${w} ORDER BY ${s.high ? `${x} DESC` : `abs(${z}) DESC`} LIMIT ${limit}`;
}

export function readRobust(s: Extract<BigStat, { kind: 'robust' }>, first: Raw[], far: Raw[][]): RobustStat {
  const n = Number(first[0]) || 0, med = Number(first[1]) || 0;
  const spread = robustSpread(s, Number(first[2]) || 0, Number(first[3]) || 0, Number(first[4]) || 0, Number(first[5]) || 0);
  const k = s.labels.length;
  const total = far.length ? Number(far[0][2 + k]) || 0 : 0, high = far.length ? Number(far[0][3 + k]) || 0 : 0;
  return { n, median: med, spread, far: total, high, low: total - high, top: far.map(r => ({ x: Number(r[0]), z: Number(r[1]), labels: r.slice(2, 2 + k) as Value[] })) };
}

export function monthsSql(src: StatSource, s: Extract<BigStat, { kind: 'months' }>): string | null {
  const c = col(src, s.date);
  if (!c || c.type !== 'date') return null;
  const d = `b.${qi(c.name)}`;
  const x = s.value ? numExpr(src, s.value) : null;
  if (s.value && !x) return null;
  const sum = x ? `SUM(${x})` : 'COUNT(*)', n = x ? `COUNT(${x})` : 'COUNT(*)';
  return `SELECT year(${d}) * 12 + month(${d}) - 1 AS k, ${sum} AS s, ${n} AS n, COUNT(DISTINCT CAST(${d} AS DATE)) AS days FROM ${src.relation} b${whereOf(src, [`${d} IS NOT NULL`])} GROUP BY 1 ORDER BY 1`;
}
export const readMonths = (rows: Raw[][]): MonthStat[] => rows.map(r => ({ key: Number(r[0]), sum: Number(r[1]) || 0, n: Number(r[2]) || 0, days: Number(r[3]) || 0 }));

export function daysSql(src: StatSource, s: Extract<BigStat, { kind: 'days' }>): string | null {
  const c = col(src, s.date);
  if (!c || c.type !== 'date') return null;
  const d = `b.${qi(c.name)}`;
  const x = s.value ? numExpr(src, s.value) : null;
  if (s.value && !x) return null;
  return `SELECT CAST(floor(${serial(d)}) AS BIGINT) AS day, ${x ? `SUM(${x})` : 'COUNT(*)'} AS s FROM ${src.relation} b${whereOf(src, [`${d} IS NOT NULL`, ...(x ? [`${x} IS NOT NULL`] : [])])} GROUP BY 1 ORDER BY 1`;
}
export const readDays = (rows: Raw[][]): DayStat[] => rows.map(r => ({ day: Number(r[0]), sum: Number(r[1]) || 0 }));

export function corrSql(src: StatSource, s: Extract<BigStat, { kind: 'corr' }>): string | null {
  const a = numExpr(src, s.a), b = numExpr(src, s.b);
  if (!a || !b) return null;
  const v = `SELECT ${a} AS a, ${b} AS b FROM ${src.relation} b${whereOf(src, [`isfinite(${a})`, `isfinite(${b})`])}`;
  if (!s.trim) return `WITH v AS (${v}) SELECT COUNT(*), corr(a, b) FROM v`;
  // rows where either number is far from its median (robust z-score above 3.5) are left out of r
  return `WITH v AS (${v}), m AS (SELECT quantile_cont(a, 0.5) AS ma, quantile_cont(b, 0.5) AS mb FROM v), `
    + `d AS (SELECT quantile_cont(abs(a - ma), 0.5) AS da, AVG(abs(a - ma)) AS ea, quantile_cont(abs(b - mb), 0.5) AS db, AVG(abs(b - mb)) AS eb FROM v, m), `
    + `s AS (SELECT ma, mb, CASE WHEN da > 0 THEN da ELSE coalesce(NULLIF(ea / 0.8, 0), 1) END AS sa, CASE WHEN db > 0 THEN db ELSE coalesce(NULLIF(eb / 0.8, 0), 1) END AS sb FROM m, d) `
    + `SELECT COUNT(*), corr(a, b) FILTER (WHERE abs(0.6745 * (a - ma) / sa) <= 3.5 AND abs(0.6745 * (b - mb) / sb) <= 3.5) FROM v, s`;
}
export const readCorr = (row: Raw[]): CorrStat => ({ n: Number(row[0]) || 0, r: typeof row[1] === 'number' && isFinite(row[1]) ? row[1] : 0 });

export function dueSql(src: StatSource, s: Extract<BigStat, { kind: 'due' }>): string | null {
  const x = numExpr(src, s.column);
  if (!x) return null;
  const now = lit(s.now);
  return `SELECT COUNT(x), COUNT(*) FILTER (WHERE x < ${now}), COUNT(*) FILTER (WHERE x >= ${now} AND x <= ${now} + 30), MIN(x) FILTER (WHERE x < ${now}) FROM (SELECT ${x} AS x FROM ${src.relation} b${whereOf(src)})`;
}
export const readDue = (row: Raw[]): DueStat => ({ filled: Number(row[0]) || 0, past: Number(row[1]) || 0, soon: Number(row[2]) || 0, oldest: typeof row[3] === 'number' ? row[3] : null });

export function listSql(src: StatSource, s: Extract<BigStat, { kind: 'list' }>): string | null {
  const c = col(src, s.column);
  if (!c) return null;
  const x = `b.${qi(c.name)}`;
  return `WITH r AS (SELECT row_number() OVER () AS rid, CAST(${x} AS VARCHAR) AS v FROM ${src.relation} b${whereOf(src, [`${x} IS NOT NULL`])}), `
    + `p AS (SELECT rid, lower(trim(u)) AS k, min(trim(u)) AS l FROM (SELECT rid, unnest(string_split(v, ${qs(s.sep)})) AS u FROM r) WHERE trim(u) <> '' GROUP BY rid, k), `
    + `c AS (SELECT k, min(l) AS label, COUNT(*) AS n FROM p GROUP BY k) `
    + `SELECT label, n, (SELECT COUNT(*) FROM c), (SELECT COUNT(DISTINCT rid) FROM p) FROM c ORDER BY n DESC, label LIMIT 5`;
}
export const readList = (rows: Raw[][]): ListStat => ({ rows: Number(rows[0]?.[3]) || 0, distinct: Number(rows[0]?.[2]) || 0, top: rows.map(r => ({ label: String(r[0]), n: Number(r[1]) || 0 })) });

/** The count (and average of the order column) of the rows, then the rows themselves. */
export function recordsSql(src: StatSource, s: Extract<BigStat, { kind: 'records' }>): [string, string] | null {
  const o = s.order ? numExpr(src, s.order.column) : null;
  if (s.order && !o) return null;
  const w = whereOf(src, o ? [`isfinite(${o})`] : []);
  const cols = s.columns.map((c, i) => `${rawExpr(src, c)} AS c${i}`);
  return [
    `SELECT COUNT(*), ${o ? `AVG(${o})` : 'NULL'} FROM ${src.relation} b${w}`,
    `SELECT ${cols.length ? cols.join(', ') : '1'} FROM ${src.relation} b${w}${o ? ` ORDER BY ${o} ${s.order!.desc ? 'DESC' : 'ASC'}` : ''} LIMIT ${Math.max(0, Math.floor(s.limit))}`,
  ];
}
export const readRecords = (s: Extract<BigStat, { kind: 'records' }>, head: Raw[], rows: Raw[][]): RecordsStat =>
  ({ count: Number(head[0]) || 0, avg: typeof head[1] === 'number' ? head[1] : null, rows: rows.map(r => (s.columns.length ? r : []) as Value[]) });

/** A repeatable uniform sample of the rows that pass (all of them when there are fewer). */
export function sampleSql(src: StatSource, s: Extract<BigStat, { kind: 'sample' }>): [string, string] {
  const cols = s.columns.map((c, i) => `${rawExpr(src, c)} AS c${i}`);
  const inner = `SELECT ${cols.length ? cols.join(', ') : '1'} FROM ${src.relation} b${whereOf(src)}`;
  return [`SELECT COUNT(*) FROM ${src.relation} b${whereOf(src)}`, `SELECT * FROM (${inner}) USING SAMPLE reservoir(${Math.max(1, Math.floor(s.rows))} ROWS) REPEATABLE (7)`];
}
export function readSample(s: Extract<BigStat, { kind: 'sample' }>, of: Raw[], rows: Raw[][]): SampleStat {
  const cols: Value[][] = s.columns.map(() => new Array(rows.length));
  rows.forEach((r, i) => { for (let c = 0; c < cols.length; c++) cols[c][i] = (r[c] ?? null) as Value; });
  return { cols, n: rows.length, of: Number(of[0]) || rows.length };
}

/** "a random sample of 200,000 of the 5,000,000 rows" when a result was worked out on one. */
export function sampleNote(s: { n: number; of: number } | undefined, noun = 'rows'): string {
  return s && s.n < s.of ? `Worked out on a random sample of ${s.n.toLocaleString('en-US')} of the ${s.of.toLocaleString('en-US')} ${noun}.` : '';
}
