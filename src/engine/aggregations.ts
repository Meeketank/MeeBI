// Aggregations: summary tables of a big table, grouped by a few columns (a date
// at a level such as month), holding partial sums, counts, minimums and
// maximums of every other column. When a visual only needs that grain (its
// categories, filters and values can all be worked out from the summary), it
// reads the summary instead of every row, the way Power BI uses aggregations.

import type { AggregationDef, DateLevel, FieldRef, VisualFilter } from './types';
import type { QueryInput } from './query';
import { levelExpr, type SqlSchema, type SqlTable, type SqlValue } from './bigQuery';

const qi = (s: string) => '"' + s.replace(/"/g, '""') + '"';
const serial = (x: string) => `(epoch_ms(CAST(${x} AS TIMESTAMP)) / 86400000.0 + 25569)`;

/** Date levels that can be worked out from a date kept at `stored` (undefined: the date itself). */
const DERIVES: Record<string, DateLevel[]> = {
  '': ['year', 'quarter', 'month', 'yearMonth', 'day', 'weekday'],
  day: ['year', 'quarter', 'month', 'yearMonth', 'day', 'weekday'],
  yearMonth: ['year', 'quarter', 'month', 'yearMonth'],
  quarter: ['year', 'quarter'],
  year: ['year'],
  month: ['month'],
  weekday: ['weekday'],
};

export const aggRelation = (a: AggregationDef) => qi(`__agg_${a.id.replace(/[^A-Za-z0-9_]/g, '_')}`);
const part = (kind: string, col: string) => `${kind}:${col}`;

/** The SQL that builds a summary table, and the summary as a table SQL can read. */
export function aggregationSql(a: AggregationDef, base: SqlTable): { sql: string; table: SqlTable } | null {
  const find = (n: string) => base.columns.find(c => c.name.toLowerCase() === n.toLowerCase());
  const keys = a.groupBy.map(g => ({ g, c: find(g.column) }));
  if (!keys.length || keys.some(k => !k.c)) return null;
  const keyNames = new Set(keys.map(k => k.c!.name));
  const select: string[] = keys.map(({ g, c }) => (g.dateLevel && c!.type === 'date' ? `${levelExpr(qi(c!.name), g.dateLevel)} AS ${qi(c!.name)}` : qi(c!.name)));
  const cols: SqlTable['columns'] = keys.map(({ c }) => ({ name: c!.name, type: c!.type }));
  select.push('COUNT(*) AS "__rows"');
  cols.push({ name: '__rows', type: 'number' });
  for (const c of base.columns) {
    const x = qi(c.name);
    const nx = c.type === 'number' ? `CAST(${x} AS DOUBLE)` : c.type === 'date' ? serial(x) : null;
    const nonBlank = c.type === 'text' ? `NULLIF(CAST(${x} AS VARCHAR), '')` : x;
    // counts of filled values are kept for the group-by columns too
    select.push(`COUNT(${nonBlank}) AS ${qi(part('a', c.name))}`);
    cols.push({ name: part('a', c.name), type: 'number' });
    if (!nx || keyNames.has(c.name)) continue;
    for (const [k, f] of [['s', 'SUM'], ['n', 'COUNT'], ['mn', 'MIN'], ['mx', 'MAX']] as const) {
      select.push(`${f}(${nx}) AS ${qi(part(k, c.name))}`);
      cols.push({ name: part(k, c.name), type: 'number' });
    }
  }
  const relation = aggRelation(a);
  return {
    sql: `CREATE OR REPLACE TABLE ${relation} AS SELECT ${select.join(', ')} FROM ${base.relation} GROUP BY ${keys.map((_, i) => i + 1).join(', ')}`,
    table: { id: `\u0001agg:${a.id}`, relation, columns: cols },
  };
}

/** Counts of how often a summary answered (for tests and the status line). */
export const aggStats = { hits: 0 };

/**
 * A summary table that can answer the query, with the query rewritten onto it, or null. The first
 * definition that fits wins; definitions are expected smallest first.
 */
export function pickAggregation(aggs: AggregationDef[], q: QueryInput, values: (SqlValue | null)[], base: string, schema: SqlSchema): { query: QueryInput; values: SqlValue[]; schema: SqlSchema; def: AggregationDef; sql: string } | null {
  const B = schema.tables.find(t => t.id === base);
  if (!B || values.some(v => !v || v.pre)) return null;
  for (const a of aggs) {
    if (a.tableId !== base) continue;
    const built = aggregationSql(a, B);
    if (!built) continue;
    const T = built.table;
    const stored = (col: string) => a.groupBy.find(g => g.column.toLowerCase() === col.toLowerCase());
    // first hops of relationships out of the base table: allowed when their key is kept in the summary
    const fkKept = (table: string) => table === base || schema.relationships.some(r => r.active && r.fromTable === base && (r.toTable === table || reachesFrom(schema, r.toTable, table)) && stored(r.fromColumn) && !stored(r.fromColumn)!.dateLevel);
    const fieldOk = (f: FieldRef, op: boolean): boolean => {
      if (!f.table || !f.column) return true;
      if (f.table !== base) return fkKept(f.table);
      const g = stored(f.column);
      if (!g) return false;
      if (!g.dateLevel) return true;
      return !op && !!f.dateLevel && DERIVES[g.dateLevel].includes(f.dateLevel);
    };
    const dims = [...q.category, ...(q.series ? [q.series] : [])];
    if (!dims.every(d => fieldOk(d, false))) continue;
    if (!q.filters.every(f => f.field.measure || fieldOk(f.field, !!f.op || !f.field.dateLevel && !!stored(f.field.column ?? '')?.dateLevel))) continue;
    const vals: (SqlValue | null)[] = (values as SqlValue[]).map(v => {
      if (v.agg === 'rows') return { ...v, table: T.id, pre: { kind: 'count', col: '__rows' } };
      if (!v.column) return null;
      const key = stored(v.column);
      if (key && v.agg === 'count') return { ...v, table: T.id, pre: { kind: 'count', col: part('a', colName(B, v.column)) } };
      if (key) return !key.dateLevel && (v.agg === 'countDistinct' || v.agg === 'dcount' || v.agg === 'min' || v.agg === 'max') ? { ...v, table: T.id } : null;
      const has = (k: string) => T.columns.some(c => c.name === part(k, colName(B, v.column!)));
      const name = colName(B, v.column);
      switch (v.agg) {
        case 'sum': return has('s') ? { ...v, table: T.id, pre: { kind: 'sum', col: part('s', name) } } : null;
        case 'min': return has('mn') ? { ...v, table: T.id, pre: { kind: 'min', col: part('mn', name) } } : null;
        case 'max': return has('mx') ? { ...v, table: T.id, pre: { kind: 'max', col: part('mx', name) } } : null;
        case 'avg': return has('s') ? { ...v, table: T.id, pre: { kind: 'avg', col: part('s', name), den: part('n', name) } } : null;
        case 'count': return { ...v, table: T.id, pre: { kind: 'count', col: part('a', name) } };
      }
      return null;
    });
    if (vals.some(v => !v)) continue;
    const move = (f?: FieldRef): FieldRef | undefined => (f && f.table === base ? { ...f, table: T.id } : f);
    const query: QueryInput = {
      ...q,
      category: q.category.map(f => move(f)!),
      series: move(q.series),
      filters: q.filters.map((f): VisualFilter => ({ ...f, field: move(f.field)! })),
    };
    const rels = schema.relationships.map(r => (r.fromTable === base ? { ...r, fromTable: T.id } : r));
    aggStats.hits++;
    return { query, values: vals as SqlValue[], schema: { tables: [...schema.tables, T], relationships: rels }, def: a, sql: built.sql };
  }
  return null;
}

const colName = (t: SqlTable, n: string) => t.columns.find(c => c.name.toLowerCase() === n.toLowerCase())?.name ?? n;

function reachesFrom(schema: SqlSchema, from: string, to: string): boolean {
  const seen = new Set([from]);
  const queue = [from];
  while (queue.length) {
    const t = queue.shift()!;
    if (t === to) return true;
    for (const r of schema.relationships) if (r.active && r.fromTable === t && !seen.has(r.toTable)) { seen.add(r.toTable); queue.push(r.toTable); }
  }
  return false;
}
