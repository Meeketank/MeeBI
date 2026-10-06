import { describe, it, expect, beforeAll } from 'vitest';
import { createRequire } from 'module';
import type { QueryInput, QueryResult } from '../query';
import type { AggregationDef, FieldRef, Relationship } from '../types';
import { foldVisualQuery, foldedResult, duckType, type SqlSchema, type SqlValue } from '../bigQuery';
import { pickAggregation, aggStats } from '../aggregations';
import { arrowToFrame, type ArrowTable } from '../../io/arrowFrame';

// eslint-disable-next-line @typescript-eslint/no-explicit-any
let conn: any;
let schema: SqlSchema;
const frame = (sql: string) => arrowToFrame(conn.query(sql) as ArrowTable);
const rels: Relationship[] = [{ id: 'r', fromTable: 'F', fromColumn: 'store', toTable: 'D', toColumn: 'store', active: true }];

beforeAll(async () => {
  const require = createRequire(import.meta.url);
  const duckdb = require('@duckdb/duckdb-wasm/dist/duckdb-node-blocking.cjs');
  const dir = require.resolve('@duckdb/duckdb-wasm/dist/duckdb-eh.wasm').replace(/duckdb-eh\.wasm$/, '');
  const db = await duckdb.createDuckDB({
    mvp: { mainModule: dir + 'duckdb-mvp.wasm', mainWorker: dir + 'duckdb-node-mvp.worker.cjs' },
    eh: { mainModule: dir + 'duckdb-eh.wasm', mainWorker: dir + 'duckdb-node-eh.worker.cjs' },
  }, new duckdb.VoidLogger(), duckdb.NODE_RUNTIME);
  await db.instantiate();
  db.open({ query: { castBigIntToDouble: true, castDecimalToDouble: true } });
  conn = db.connect();
  conn.query(`CREATE TABLE fact AS SELECT i AS id, 'S' || (i % 7) AS store, ['Red','Blue','Green',NULL][1 + i % 4] AS colour,
    CASE WHEN i % 11 = 0 THEN NULL ELSE (i % 97) * 0.25 END AS amount, DATE '2023-01-01' + CAST(i % 730 AS INTEGER) AS day FROM range(0, 300000) t(i)`);
  conn.query(`CREATE TABLE dim AS SELECT 'S' || i AS store, CASE WHEN i < 3 THEN 'North' ELSE 'South' END AS region FROM range(0, 6) t(i)`);
  const cols = (t: string) => frame(`DESCRIBE ${t}`).rows.map(r => ({ name: String(r[0]), type: duckType(String(r[1])) }));
  schema = { tables: [{ id: 'F', relation: 'fact', columns: cols('fact') }, { id: 'D', relation: 'dim', columns: cols('dim') }], relationships: rels };
}, 60_000);

const vals = (q: QueryInput): SqlValue[] => q.values.map(v => (v.measure ? { table: 'F', agg: 'rows', measure: true } : { table: 'F', column: v.column, agg: v.agg! }));

function viaFull(q: QueryInput): QueryResult {
  const f = foldVisualQuery(q, vals(q), 'F', schema)!;
  return foldedResult(q, f, f.sql ? frame(f.sql).rows : [], frame(f.totalsSql).rows[0]);
}
function viaAgg(q: QueryInput, aggs: AggregationDef[]): QueryResult | null {
  const a = pickAggregation(aggs, q, vals(q), 'F', schema);
  if (!a) return null;
  conn.query(a.sql);
  const f = foldVisualQuery(a.query, a.values, a.schema.tables[a.schema.tables.length - 1].id, a.schema)!;
  return foldedResult(q, f, f.sql ? frame(f.sql).rows : [], frame(f.totalsSql).rows[0]);
}

function same(a: QueryResult, b: QueryResult) {
  const near = (x: unknown, y: unknown) => (typeof x === 'number' && typeof y === 'number' ? Math.abs(x - y) <= 1e-9 * Math.max(1, Math.abs(x)) : x === y);
  expect(a.totals.every((t, i) => near(t, b.totals[i])), JSON.stringify([a.totals, b.totals])).toBe(true);
  expect(a.rows.map(r => [...r.keys, r.series].map(k => k?.key))).toEqual(b.rows.map(r => [...r.keys, r.series].map(k => k?.key)));
  a.rows.forEach((r, i) => expect(r.values.every((v, j) => near(v, b.rows[i].values[j])), JSON.stringify([r, b.rows[i]])).toBe(true));
}

describe('aggregations (summary tables)', () => {
  const byMonth: AggregationDef = { id: 'm', tableId: 'F', groupBy: [{ column: 'store' }, { column: 'colour' }, { column: 'day', dateLevel: 'yearMonth' }] };
  const F = (column: string, extra: Partial<FieldRef> = {}): FieldRef => ({ table: 'F', column, ...extra });

  it('answers visuals at or above its grain with the same numbers as the full table', () => {
    const before = aggStats.hits;
    const queries: QueryInput[] = [
      { category: [F('day', { dateLevel: 'year' })], values: [F('amount', { agg: 'sum' }), F('amount', { agg: 'avg' }), F('id', { agg: 'count' })], filters: [] },
      { category: [F('day', { dateLevel: 'quarter' })], series: F('colour'), values: [F('amount', { agg: 'min' }), F('amount', { agg: 'max' })], filters: [{ field: F('store'), values: ['ss1', 'ss2'] }] },
      { category: [{ table: 'D', column: 'region' }], values: [F('amount', { agg: 'sum' }), { measure: 'rows' }], filters: [{ field: F('day', { dateLevel: 'yearMonth' }), values: ['ym2024-2', 'ym2023-12'] }] },
      { category: [F('colour')], values: [F('store', { agg: 'countDistinct' }), F('colour', { agg: 'count' })], filters: [{ field: { table: 'D', column: 'region' }, values: ['snorth'] }] },
      { category: [], values: [F('amount', { agg: 'sum' })], filters: [{ field: F('colour'), op: 'blank' }] },
    ];
    for (const q of queries) {
      const a = viaAgg(q, [byMonth]);
      expect(a, JSON.stringify(q)).not.toBeNull();
      same(a!, viaFull(q));
    }
    expect(aggStats.hits - before).toBe(queries.length);
  });

  it('stays on the full table when the grain is too fine or a value needs every row', () => {
    const no: QueryInput[] = [
      { category: [F('day', { dateLevel: 'day' })], values: [F('amount', { agg: 'sum' })], filters: [] },
      { category: [F('day', { dateLevel: 'weekday' })], values: [F('amount', { agg: 'sum' })], filters: [] },
      { category: [F('store')], values: [F('amount', { agg: 'median' })], filters: [] },
      { category: [F('store')], values: [F('amount', { agg: 'countDistinct' })], filters: [] },
      { category: [F('store')], values: [F('amount', { agg: 'sum' })], filters: [{ field: F('amount'), op: 'gt', value: '3' }] },
      { category: [F('store')], values: [F('amount', { agg: 'sum' })], filters: [{ field: F('day'), op: 'gt', value: '45000' }] },
    ];
    for (const q of no) expect(viaAgg(q, [byMonth]), JSON.stringify(q)).toBeNull();
  });

  it('is much faster than reading every row', () => {
    const q: QueryInput = { category: [F('day', { dateLevel: 'year' })], series: F('store'), values: [F('amount', { agg: 'sum' })], filters: [] };
    viaAgg(q, [byMonth]);
    let t = performance.now();
    for (let i = 0; i < 5; i++) viaFull(q);
    const full = performance.now() - t;
    t = performance.now();
    for (let i = 0; i < 5; i++) { const a = pickAggregation([byMonth], q, vals(q), 'F', schema)!; const f = foldVisualQuery(a.query, a.values, a.schema.tables.at(-1)!.id, a.schema)!; frame(f.sql); }
    const agg = performance.now() - t;
    console.log(`300k rows: full ${full.toFixed(0)}ms, summary ${agg.toFixed(0)}ms for 5 queries`);
    expect(agg).toBeLessThan(full);
  });
});
