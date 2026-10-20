// Performance analyzer (report View > Performance analyzer): how long each visual takes to get
// its data (the query) and to draw, and the query itself written as DAX so it can be copied
// into DAX query view or DAX Studio.

import type { FieldRef, CondOp } from './types';
import type { Model } from './model';
import { queryOptions, runQuery, distinctValues, type QueryInput } from './query';
import { BLANK_KEY } from './model';
import { daxColumn, daxTable } from './daxWrite';

/** One visual's timings from the last refresh. */
export interface PerfEntry {
  visualId: string;
  title: string;
  type: string;
  /** time to work out the data (ms); null when the visual has no query (text box, slicer list) */
  queryMs: number | null;
  /** time from starting to draw until the browser painted it (ms) */
  renderMs: number | null;
  /** the visual's query as DAX, empty when it has none */
  query: string;
  rows?: number;
  at: number;
}

export const totalMs = (e: Pick<PerfEntry, 'queryMs' | 'renderMs'>) => (e.queryMs ?? 0) + (e.renderMs ?? 0);

/** Slowest first, the way the analyzer lists them. */
export function sortPerf(entries: PerfEntry[], by: 'total' | 'query' | 'render' = 'total'): PerfEntry[] {
  const key = (e: PerfEntry) => (by === 'query' ? e.queryMs ?? -1 : by === 'render' ? e.renderMs ?? -1 : totalMs(e));
  return [...entries].sort((a, b) => key(b) - key(a) || a.title.localeCompare(b.title));
}

/**
 * Run a query without the result cache, so the time is the real cost of the query.
 * The clock is passed in for tests.
 */
export function timeQuery(model: Model, q: QueryInput, now: () => number = () => performance.now()): { ms: number; rows: number; error?: string } {
  const was = queryOptions.cache;
  queryOptions.cache = false;
  const t0 = now();
  try {
    const res = runQuery(model, q);
    return { ms: now() - t0, rows: res.rows.length, error: res.error };
  } catch (e) {
    return { ms: now() - t0, rows: 0, error: (e as Error).message };
  } finally {
    queryOptions.cache = was;
  }
}

const AGG_DAX: Record<string, string> = { sum: 'SUM', avg: 'AVERAGE', min: 'MIN', max: 'MAX', count: 'COUNTA', countDistinct: 'DISTINCTCOUNT', median: 'MEDIAN', first: 'FIRSTNONBLANK' };
const LEVEL_DAX: Record<string, (c: string) => string> = { year: c => `YEAR(${c})`, month: c => `MONTH(${c})`, day: c => `INT(${c})`, weekday: c => `WEEKDAY(${c}) - 1` };

const literal = (v: string | undefined) => {
  const s = v ?? '';
  return s.trim() !== '' && Number.isFinite(Number(s)) ? String(Number(s)) : `"${s.replace(/"/g, '""')}"`;
};

/** A category key (as filters hold them: "sEast", "n5", "btrue") as a DAX value. */
function keyLiteral(model: Model, f: FieldRef, key: string): string {
  if (key === BLANK_KEY) return 'BLANK()';
  const level = f.dateLevel;
  if (level) {
    const m = /^(?:y|m|wd|d)(-?\d+)$/.exec(key) ?? /^(?:q|ym)(\d+)-(\d+)$/.exec(key);
    if (m && (level === 'year' || level === 'month' || level === 'weekday' || level === 'day')) return m[1];
    return literal(distinctValues(model, f, [], 100000).find(k => k.key === key)?.label ?? key);
  }
  const kind = key[0], rest = key.slice(1);
  if (kind === 'n' && Number.isFinite(Number(rest))) return String(Number(rest));
  if (kind === 'b') return rest === 'true' ? 'TRUE()' : 'FALSE()';
  const label = model.fieldKeys(f)?.find(k => k.key === key)?.label;
  return literal(label ?? (kind === 's' ? rest : key));
}

const CMP: Partial<Record<CondOp, string>> = { eq: '=', neq: '<>', gt: '>', gte: '>=', lt: '<', lte: '<=' };

/** A visual query as a DAX query (EVALUATE SUMMARIZECOLUMNS ...). */
export function visualDaxQuery(model: Model, q: QueryInput, title?: string): string {
  const tableName = (id?: string) => (id ? model.table(id)?.name ?? id : '');
  const col = (f: FieldRef) => daxColumn(tableName(f.table), f.column ?? '');
  const valueName = (f: FieldRef) => model.fieldLabel(f).replace(/"/g, '""');
  const valueExpr = (f: FieldRef) => {
    if (f.measure) return `[${(model.measure(f.measure)?.name ?? f.measure).replace(/\]/g, ']]')}]`;
    if (f.agg === 'count' && f.table) return `COUNTROWS(${daxTable(tableName(f.table))})`;
    return `${AGG_DAX[f.agg ?? 'sum'] ?? 'SUM'}(${col(f)})`;
  };
  const defs: string[] = [];
  const filterArgs: string[] = [];
  q.filters.forEach((f, i) => {
    if (!f.field.table || !f.field.column) return;
    const c = col(f.field);
    const name = `__Filter${i + 1}`;
    if (f.field.dateLevel && f.values) {
      const level = f.field.dateLevel;
      const part = level === 'yearMonth' || level === 'quarter' ? `FORMAT(${c}, "${level === 'quarter' ? 'yyyy \\Qq' : 'mmm yyyy'}")` : (LEVEL_DAX[level] ?? LEVEL_DAX.year)(c);
      defs.push(`  VAR ${name} = FILTER(ALL(${c}), ${part} IN {${f.values.map(k => keyLiteral(model, f.field, k)).join(', ')}})`);
    } else if (f.values) {
      defs.push(`  VAR ${name} = TREATAS({${f.values.map(k => keyLiteral(model, f.field, k)).join(', ')}}, ${c})`);
    } else if (f.topN) {
      const by = valueExpr(f.topN.by);
      defs.push(`  VAR ${name} = TOPN(${f.topN.n}, VALUES(${c}), ${by}, ${f.topN.bottom ? 'ASC' : 'DESC'})`);
    } else if (f.op) {
      const cond = f.op in CMP ? `${c} ${CMP[f.op]} ${literal(f.value)}`
        : f.op === 'between' ? `${c} >= ${literal(f.value)} && ${c} <= ${literal(f.value2)}`
        : f.op === 'contains' ? `CONTAINSSTRING(${c}, ${literal(f.value)})`
        : f.op === 'notContains' ? `NOT CONTAINSSTRING(${c}, ${literal(f.value)})`
        : f.op === 'begins' ? `LEFT(${c}, ${(f.value ?? '').length}) = ${literal(f.value)}`
        : f.op === 'ends' ? `RIGHT(${c}, ${(f.value ?? '').length}) = ${literal(f.value)}`
        : f.op === 'blank' ? `ISBLANK(${c})`
        : f.op === 'notBlank' ? `NOT ISBLANK(${c})`
        : `TRUE() // ${f.op}`;
      defs.push(`  VAR ${name} = FILTER(ALL(${c}), ${cond})`);
    } else return;
    filterArgs.push(name);
  });
  const groupBy = [...q.category, ...(q.series ? [q.series] : [])].filter(f => f.table && f.column).map(f => (f.dateLevel ? `${col(f)} /* by ${f.dateLevel} */` : col(f)));
  const values = q.values.map(v => `"${valueName(v)}", ${valueExpr(v)}`);
  const args = [...groupBy, ...filterArgs, ...values];
  let body = args.length ? `SUMMARIZECOLUMNS(\n    ${args.join(',\n    ')}\n  )` : 'ROW("Value", BLANK())';
  if (!groupBy.length && values.length) body = `ROW(${values.join(', ')})`;
  const firstValue = q.values[0] ? `[${valueName(q.values[0])}]` : '';
  if (q.topN && groupBy.length && firstValue) body = `TOPN(\n    ${Math.abs(q.topN)},\n    ${body.replace(/\n/g, '\n  ')},\n    ${firstValue}, ${q.topN > 0 ? 'DESC' : 'ASC'}\n  )`;
  const order = q.sort?.by === 'value' && firstValue ? `${firstValue} ${q.sort.dir === 'desc' ? 'DESC' : 'ASC'}` : groupBy.length ? `${groupBy[0].replace(/ \/\*.*\*\//, '')} ${q.sort?.dir === 'desc' ? 'DESC' : 'ASC'}` : '';
  // filters on rows that are not plain filters (a whole group, or a ROW() card) still need to apply
  if (!groupBy.length && filterArgs.length) body = `CALCULATETABLE(${body}, ${filterArgs.join(', ')})`;
  return [
    `// DAX query${title ? ` for "${title}"` : ''}`,
    ...(defs.length ? ['DEFINE', ...defs] : []),
    'EVALUATE',
    `  ${body}`,
    ...(order ? [`ORDER BY ${order}`] : []),
  ].join('\n');
}

/** The analyzer's list as text (Export in the pane): one line per visual, slowest first. */
export function perfReport(entries: PerfEntry[]): string {
  const ms = (n: number | null) => (n === null ? '-' : `${Math.round(n)} ms`);
  return sortPerf(entries).map(e => `${e.title} (${e.type})\tQuery ${ms(e.queryMs)}\tVisual display ${ms(e.renderMs)}\tTotal ${Math.round(totalMs(e))} ms`).join('\n');
}
