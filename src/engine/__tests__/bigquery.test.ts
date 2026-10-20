import { describe, it, expect, beforeAll } from 'vitest';
import { createRequire } from 'module';
import { CalcEngine } from '../calc';
import { Model } from '../model';
import { runQuery, type QueryInput, type QueryResult } from '../query';
import { createWorkbook, createTable, addSheet } from '../workbook';
import type { Raw, Workbook, FieldRef, VisualFilter, Agg, DateLevel } from '../types';
import { dateToSerial } from '../values';
import { foldVisualQuery, foldedResult, sqlValues, modelTableLoad, duckType, type SqlSchema } from '../bigQuery';
import { arrowToFrame, type ArrowTable } from '../../io/arrowFrame';

function rng(seed: number) {
  let s = seed >>> 0;
  return () => { s = (s * 1664525 + 1013904223) >>> 0; return s / 2 ** 32; };
}

function build(seed: number, n: number) {
  const rand = rng(seed);
  const pick = <T,>(a: T[]) => a[Math.floor(rand() * a.length)];
  const rows: Raw[][] = [['Date', 'CustID', 'Product', 'Units', 'Revenue', 'Flag']];
  for (let i = 0; i < n; i++) rows.push([
    rand() < 0.05 ? null : dateToSerial(2023 + Math.floor(rand() * 3), 1 + Math.floor(rand() * 12), 1 + Math.floor(rand() * 28)),
    pick(['C1', 'C2', 'C3', 'C4', 'C5', 'C9', null]), pick(['Widget', 'Gadget', 'Gizmo', 'Doohickey', '', null]),
    rand() < 0.05 ? null : Math.floor(rand() * 20), Math.round(rand() * 100000) / 100, rand() < 0.5,
  ]);
  let wb: Workbook = createWorkbook();
  wb.sheets[0] = { ...wb.sheets[0], name: 'Sales', rows, colStyles: { 0: { nf: 'dd-mm-yyyy' } } };
  wb = createTable(wb, wb.sheets[0].id, { r1: 0, c1: 0, r2: n, c2: 5 }, 'Sales').wb;
  const r = addSheet(wb, 'Customers', [['CustID', 'Region', 'Tier'], ['C1', 'North', 1], ['C2', 'South', 2], ['C3', 'North', 1], ['C4', null, 3], ['C5', 'East', 2], ['C1', 'West', 9]]);
  wb = createTable(r.wb, r.sheet.id, { r1: 0, c1: 0, r2: 6, c2: 2 }, 'Customers').wb;
  const [S, C] = wb.tables;
  wb = { ...wb, relationships: [{ id: 'r1', fromTable: S.id, fromColumn: 'CustID', toTable: C.id, toColumn: 'CustID', active: true }] };
  wb = { ...wb, measures: [
    { id: 'm1', name: 'Revenue', tableId: S.id, formula: 'SUM(Sales[Revenue])' },
    { id: 'm2', name: 'Products', tableId: S.id, formula: 'DISTINCTCOUNT(Sales[Product])' },
    { id: 'm3', name: 'Orders', tableId: S.id, formula: 'COUNTROWS(Sales)' },
  ] };
  return { model: new Model(wb, new CalcEngine(wb)), S: S.id, C: C.id };
}

// eslint-disable-next-line @typescript-eslint/no-explicit-any
let db: any, conn: any;
beforeAll(async () => {
  const require = createRequire(import.meta.url);
  const duckdb = require('@duckdb/duckdb-wasm/dist/duckdb-node-blocking.cjs');
  const dir = require.resolve('@duckdb/duckdb-wasm/dist/duckdb-eh.wasm').replace(/duckdb-eh\.wasm$/, '');
  db = await duckdb.createDuckDB({
    mvp: { mainModule: dir + 'duckdb-mvp.wasm', mainWorker: dir + 'duckdb-node-mvp.worker.cjs' },
    eh: { mainModule: dir + 'duckdb-eh.wasm', mainWorker: dir + 'duckdb-node-eh.worker.cjs' },
  }, new duckdb.VoidLogger(), duckdb.NODE_RUNTIME);
  await db.instantiate();
  db.open({ query: { castBigIntToDouble: true, castDecimalToDouble: true } });
  conn = db.connect();
}, 60_000);

const frame = (sql: string) => arrowToFrame(conn.query(sql) as ArrowTable);

function load(model: Model, ids: string[]): SqlSchema {
  const tables = ids.map((id, i) => {
    const file = `t${i}.csv`;
    const l = modelTableLoad(model.dataset(id)!, `"m_${i}"`, file);
    db.registerFileText(file, l.csv);
    conn.query(l.sql);
    return { id, ...l.table };
  });
  return { tables, relationships: model.wb.relationships };
}

function runSql(model: Model, schema: SqlSchema, base: string, q: QueryInput): QueryResult | null {
  const f = foldVisualQuery(q, sqlValues(model, q), base, schema);
  if (!f) return null;
  return foldedResult(q, f, f.sql ? frame(f.sql).rows : [], frame(f.totalsSql).rows[0] ?? []);
}

/** Groups by key (order of equal sort values may differ), values with a tolerance for addition order. */
function same(a: QueryResult, b: QueryResult, msg: string) {
  const near = (x: unknown, y: unknown) => (typeof x === 'number' && typeof y === 'number' ? Math.abs(x - y) <= 1e-6 * Math.max(1, Math.abs(x)) : x === y);
  expect(a.totals.length, msg).toBe(b.totals.length);
  a.totals.forEach((t, i) => expect(near(t, b.totals[i]), `${msg} total ${i}: ${t} vs ${b.totals[i]}`).toBe(true));
  const map = (r: QueryResult) => new Map(r.rows.map(x => [[...x.keys, x.series].map(k => k?.key ?? '').join('|'), x]));
  const ma = map(a), mb = map(b);
  expect([...ma.keys()].sort(), msg).toEqual([...mb.keys()].sort());
  for (const [k, ra] of ma) {
    const rb = mb.get(k)!;
    expect(ra.keys.map(x => [x.label.toLowerCase(), x.sort]), msg).toEqual(rb.keys.map(x => [x.label.toLowerCase(), x.sort]));
    ra.values.forEach((v, i) => expect(near(v, rb.values[i]), `${msg} ${k} value ${i}: ${v} vs ${rb.values[i]}`).toBe(true));
  }
  expect(a.seriesKeys.map(k => k.key)).toEqual(b.seriesKeys.map(k => k.key));
}

describe('visual queries folded into DuckDB SQL', () => {
  it('maps DuckDB types to model types', () => {
    expect(['BIGINT', 'DECIMAL(18,3)', 'DATE', 'TIMESTAMP', 'BOOLEAN', 'VARCHAR'].map(duckType)).toEqual(['number', 'number', 'date', 'date', 'bool', 'text']);
  });

  it('gives the same groups and numbers as the in-memory model on random data', () => {
    for (let seed = 1; seed <= 4; seed++) {
      const { model, S, C } = build(seed, 500 + seed * 100);
      const schema = load(model, [S, C]);
      const rand = rng(seed * 31);
      const pick = <T,>(a: T[]) => a[Math.floor(rand() * a.length)];
      const levels: (DateLevel | undefined)[] = [undefined, 'year', 'quarter', 'month', 'yearMonth', 'weekday', 'day'];
      const dim = (): FieldRef => pick<FieldRef>([
        { table: S, column: 'Product' }, { table: S, column: 'CustID' }, { table: S, column: 'Flag' }, { table: S, column: 'Units' },
        { table: S, column: 'Date', dateLevel: pick(levels) }, { table: C, column: 'Region' }, { table: C, column: 'Tier' },
      ]);
      const aggs: Agg[] = ['sum', 'avg', 'count', 'countDistinct', 'min', 'max', 'median'];
      const val = (): FieldRef => rand() < 0.35 ? { measure: pick(['m1', 'm2', 'm3']) } : { table: S, column: pick(['Units', 'Revenue', 'Product', 'Date']), agg: pick(aggs) };
      const filt = (): VisualFilter => pick<VisualFilter>([
        { field: { table: C, column: 'Region' }, values: ['snorth', '\u0000blank'] },
        { field: { table: C, column: 'Tier' }, values: ['n1', 'n3'] },
        { field: { table: S, column: 'Product' }, values: ['swidget', 'sgizmo'] },
        { field: { table: S, column: 'Date', dateLevel: 'year' }, values: ['y2024'] },
        { field: { table: S, column: 'Date', dateLevel: 'yearMonth' }, values: ['ym2023-3', 'ym2025-11'] },
        { field: { table: S, column: 'Flag' }, values: ['btrue'] },
        { field: { table: S, column: 'Revenue' }, op: 'gt', value: '400' },
        { field: { table: S, column: 'Units' }, op: 'between', value: '3', value2: '9' },
        { field: { table: S, column: 'Product' }, op: 'contains', value: 'g' },
        { field: { table: S, column: 'Product' }, op: 'blank' },
      ]);
      let folded = 0;
      for (let k = 0; k < 30; k++) {
        const q: QueryInput = {
          category: Array.from({ length: Math.floor(rand() * 3) }, dim),
          series: rand() < 0.25 ? dim() : undefined,
          values: Array.from({ length: 1 + Math.floor(rand() * 3) }, val),
          filters: rand() < 0.6 ? [filt(), ...(rand() < 0.3 ? [filt()] : [])] : [],
          sort: rand() < 0.5 ? { by: 'value', dir: 'desc' } : { by: 'category', dir: 'asc' },
        };
        const viaSql = runSql(model, schema, S, q);
        if (!viaSql) continue;
        folded++;
        same(viaSql, runQuery(model, q), JSON.stringify({ seed, q }));
      }
      expect(folded).toBeGreaterThan(25);
    }
  });

  it('folds a 2,000,000 row group by in DuckDB inside the time budget', () => {
    conn.query(`CREATE OR REPLACE TABLE big AS SELECT i AS id, ['North','South','East','West'][1 + i % 4] AS region, (i % 997) * 1.5 AS amount, DATE '2024-01-01' + CAST(i % 365 AS INTEGER) AS day FROM range(0, 2000000) t(i)`);
    const cols = frame('DESCRIBE big').rows.map(r => ({ name: String(r[0]), type: duckType(String(r[1])) }));
    const schema: SqlSchema = { tables: [{ id: 'B', relation: 'big', columns: cols }], relationships: [] };
    const q: QueryInput = { category: [{ table: 'B', column: 'day', dateLevel: 'yearMonth' }], series: { table: 'B', column: 'region' }, values: [{ table: 'B', column: 'amount', agg: 'sum' }, { table: 'B', column: 'id', agg: 'count' }], filters: [{ field: { table: 'B', column: 'region' }, values: ['snorth', 'seast'] }] };
    const f = foldVisualQuery(q, q.values.map(v => ({ table: 'B', column: v.column, agg: v.agg! })), 'B', schema)!;
    const t = performance.now();
    const res = foldedResult(q, f, frame(f.sql).rows, frame(f.totalsSql).rows[0]);
    const ms = performance.now() - t;
    console.log(`2M rows in DuckDB: ${ms.toFixed(0)}ms`);
    expect(res.rows).toHaveLength(24);
    expect(res.totals[1]).toBe(1_000_000);
    expect(res.seriesKeys.map(k => k.label)).toEqual(['East', 'North']);
    expect(res.rows[0].keys[0].label).toBe('Jan 2024');
    expect(ms).toBeLessThan(10_000);
  });
});
