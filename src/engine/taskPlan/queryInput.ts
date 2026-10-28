import type { Model } from '../model';
import { distinctValues, type QueryInput } from '../query';
import type { FieldRef } from '../types';
import type { TaskQuery } from './contracts';

/** A checked task query as the calculation engine's input, with every name matched exactly once. */
export function queryInputFor(model: Model, q: TaskQuery): QueryInput {
  const ts = model.wb.tables.filter(t => t.name.toLowerCase() === q.table.toLowerCase());
  if (ts.length !== 1) throw new Error(`Table ${q.table} is missing or ambiguous.`);
  const t = ts[0];
  const ds = model.dataset(t.id);
  const headers = t.big?.columns.map(c => c.name) ?? ds?.headers ?? [];
  const col = (name: string) => {
    const hits = headers.filter(h => h.toLowerCase() === name.toLowerCase());
    if (hits.length !== 1) throw new Error(`Column ${name} is missing or ambiguous.`);
    return { table: t.id, column: hits[0] };
  };
  const values: FieldRef[] = q.metrics.map(m => {
    if (m.rows) {
      // every row: counted on a column that is filled on every row
      const full = ds ? headers.find((_, i) => ds.cols[i]?.every(v => v !== null && v !== undefined && v !== '')) : undefined;
      return { table: t.id, column: full ?? headers[0], agg: 'count' as const, label: 'Rows' };
    }
    if (m.measure) {
      const hits = model.wb.measures.filter(x => x.name.toLowerCase() === m.measure!.toLowerCase());
      if (hits.length !== 1) throw new Error(`Measure ${m.measure} is missing or ambiguous.`);
      return { measure: hits[0].id };
    }
    return { ...col(m.column!), agg: m.aggregation };
  });
  const filters = q.filters.map(f => {
    const field = col(f.column);
    if (f.op !== 'in') return { field, op: f.op, value: f.value, value2: f.value2 };
    // values as said ("west") → the column's own keys
    const known = distinctValues(model, field, [], 5000);
    const keys = (f.values ?? []).map(v => known.find(k => k.label.toLowerCase() === v.toLowerCase())?.key ?? v);
    return { field, values: keys };
  });
  return {
    category: q.groupBy.map(c => ({ ...col(c), ...(q.levels?.[c] ? { dateLevel: q.levels[c] } : {}) })), values, filters, topN: q.topN, maxGroups: 500,
    ...(q.sort ? { sort: { by: 'value' as const, dir: q.sort } } : q.groupBy.some(c => q.levels?.[c]) ? { sort: { by: 'category' as const, dir: 'asc' as const } } : {}),
  };
}
