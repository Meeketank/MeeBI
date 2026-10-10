import { describe, it, expect, afterEach } from 'vitest';
import { CalcEngine } from '../calc';
import { Model } from '../model';
import { runQuery, queryOptions, type QueryInput } from '../query';
import { createWorkbook, createTable, addSheet } from '../workbook';
import type { Raw, Workbook, FieldRef, VisualFilter, Agg, DateLevel } from '../types';
import { dateToSerial } from '../values';
import { fastStats } from '../columnar';

// a small seeded random generator, so a failure can be replayed
function rng(seed: number) {
  let s = seed >>> 0;
  return () => { s = (s * 1664525 + 1013904223) >>> 0; return s / 2 ** 32; };
}

function build(seed: number, n: number) {
  const rand = rng(seed);
  const pick = <T,>(a: T[]) => a[Math.floor(rand() * a.length)];
  const products = ['Widget', 'widget ', 'Gadget', 'Gizmo', 'Doohickey', '', null];
  const custs = ['C1', 'C2', 'C3', 'C4', 'C5', 'c1', 'C9', null];
  const rows: Raw[][] = [['Date', 'CustID', 'Product', 'Units', 'Revenue', 'Flag']];
  for (let i = 0; i < n; i++) {
    const u = rand();
    rows.push([
      rand() < 0.05 ? null : dateToSerial(2023 + Math.floor(rand() * 3), 1 + Math.floor(rand() * 12), 1 + Math.floor(rand() * 28)),
      pick(custs), pick(products),
      u < 0.05 ? null : u < 0.08 ? 'n/a' : Math.floor(rand() * 20),
      Math.round(rand() * 100000) / 100,
      rand() < 0.5,
    ]);
  }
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
    { id: 'm4', name: 'Avg units', tableId: S.id, formula: 'AVERAGE(Sales[Units])' },
    { id: 'm5', name: 'Rev per order', tableId: S.id, formula: '[Revenue]/[Orders]' },
  ] };
  return { model: new Model(wb, new CalcEngine(wb)), S: S.id, C: C.id };
}

function bothWays(model: Model, q: QueryInput) {
  queryOptions.fast = false; queryOptions.cache = false;
  const classic = runQuery(model, q);
  queryOptions.fast = true; queryOptions.cache = true;
  const fast = runQuery(model, q);
  return { classic, fast };
}

afterEach(() => { queryOptions.fast = true; queryOptions.cache = true; });

describe('columnar fast path', () => {
  it('gives the same answer as the classic path on random data and queries', () => {
    const hits = fastStats.hits;
    for (let seed = 1; seed <= 6; seed++) {
      const { model, S, C } = build(seed, 400 + seed * 150);
      const rand = rng(seed * 97);
      const pick = <T,>(a: T[]) => a[Math.floor(rand() * a.length)];
      const levels: (DateLevel | undefined)[] = [undefined, 'year', 'quarter', 'month', 'yearMonth', 'weekday', 'day'];
      const dimsPool = (): FieldRef => pick<FieldRef>([
        { table: S, column: 'Product' }, { table: S, column: 'CustID' }, { table: S, column: 'Flag' }, { table: S, column: 'Units' },
        { table: S, column: 'Date', dateLevel: pick(levels) }, { table: C, column: 'Region' }, { table: C, column: 'Tier' },
      ]);
      const aggs: Agg[] = ['sum', 'avg', 'count', 'countDistinct', 'min', 'max', 'median', 'first'];
      const valPool = (): FieldRef => rand() < 0.35
        ? { measure: pick(['m1', 'm2', 'm3', 'm4', 'm5']) }
        : { table: S, column: pick(['Units', 'Revenue', 'Product', 'Date']), agg: pick(aggs) };
      const filterPool = (): VisualFilter => pick<VisualFilter>([
        { field: { table: C, column: 'Region' }, values: ['snorth', '\u0000blank'] },
        { field: { table: S, column: 'Product' }, values: ['swidget', 'sgizmo'] },
        { field: { table: S, column: 'Date', dateLevel: 'year' }, values: ['y2024'] },
        { field: { table: S, column: 'Revenue' }, op: 'gt', value: '400' },
        { field: { table: S, column: 'Product' }, op: 'contains', value: 'g' },
      ]);
      for (let k = 0; k < 25; k++) {
        const nd = Math.floor(rand() * 3);
        const q: QueryInput = {
          category: Array.from({ length: nd }, dimsPool),
          series: rand() < 0.25 ? dimsPool() : undefined,
          values: Array.from({ length: 1 + Math.floor(rand() * 3) }, valPool),
          filters: rand() < 0.5 ? [filterPool()] : [],
          sort: rand() < 0.5 ? { by: 'value', dir: 'desc' } : { by: 'category', dir: 'asc' },
          topN: rand() < 0.2 ? 3 : undefined,
          maxGroups: rand() < 0.15 ? 7 : undefined,
        };
        const { classic, fast } = bothWays(model, q);
        expect(fast, JSON.stringify({ seed, q })).toEqual(classic);
      }
    }
    expect(fastStats.hits - hits).toBeGreaterThan(100);
  });

  it('counts rows with no related row in (Blank) the way measures do', () => {
    const { model, S, C } = build(11, 600);
    const q: QueryInput = { category: [{ table: C, column: 'Region' }], series: { table: S, column: 'Product' }, values: [{ measure: 'm3' }, { measure: 'm2' }, { table: S, column: 'Units', agg: 'count' }], filters: [] };
    const { classic, fast } = bothWays(model, q);
    expect(fast).toEqual(classic);
    expect(fast.rows.some(r => r.keys[0].label === '(Blank)')).toBe(true);
  });

  it('caches results and drops them when the data changes', () => {
    const { model, S } = build(3, 300);
    const q: QueryInput = { category: [{ table: S, column: 'Product' }], values: [{ table: S, column: 'Revenue', agg: 'sum' }], filters: [] };
    const a = runQuery(model, q);
    expect(runQuery(model, q).rows[0]).toBe(a.rows[0]);
    const wb = model.wb;
    const sheet = wb.sheets[0];
    const rows = sheet.rows.map((r, i) => (i === 1 ? [...r.slice(0, 2), 'Brand new', ...r.slice(3)] : r));
    const next = { ...wb, sheets: [{ ...sheet, rows }, ...wb.sheets.slice(1)] };
    model.engine.update(next); model.setWorkbook(next);
    const b = runQuery(model, q);
    expect(b.rows.some(r => r.keys[0].label === 'Brand new')).toBe(true);
  });
});

describe('benchmark', () => {
  it('groups 1,000,000 rows with a sum and a distinct count inside the time budget', () => {
    const n = 1_000_000;
    const regions = ['North', 'South', 'East', 'West', 'Central'];
    const rows: Raw[][] = new Array(n + 1);
    rows[0] = ['Region', 'Product', 'Amount', 'Qty'];
    for (let i = 0; i < n; i++) rows[i + 1] = [regions[i % 5], 'P' + (i % 1000), (i % 997) * 1.25, i % 13];
    let wb: Workbook = createWorkbook();
    wb.sheets[0] = { ...wb.sheets[0], rows };
    wb = createTable(wb, wb.sheets[0].id, { r1: 0, c1: 0, r2: n, c2: 3 }, 'Big').wb;
    const T = wb.tables[0].id;
    wb = { ...wb, measures: [{ id: 'd', name: 'Products', tableId: T, formula: 'DISTINCTCOUNT(Big[Product])' }] };
    const model = new Model(wb, new CalcEngine(wb));
    model.dataset(T);
    const q: QueryInput = { category: [{ table: T, column: 'Region' }], values: [{ table: T, column: 'Amount', agg: 'sum' }, { table: T, column: 'Qty', agg: 'avg' }, { measure: 'd' }], filters: [] };
    let t = performance.now();
    const res = runQuery(model, q);
    const first = performance.now() - t;
    expect(res.rows).toHaveLength(5);
    expect(res.rows.reduce((s, r) => s + (r.values[2] as number), 0)).toBe(1000);
    // a second query with a filter reuses the column vectors
    t = performance.now();
    const filtered = runQuery(model, { ...q, filters: [{ field: { table: T, column: 'Region' }, values: ['snorth', 'ssouth'] }] });
    const second = performance.now() - t;
    expect(filtered.rows).toHaveLength(2);
    t = performance.now();
    runQuery(model, q);
    const cached = performance.now() - t;
    console.log(`1M rows: first ${first.toFixed(0)}ms, filtered ${second.toFixed(0)}ms, cached ${cached.toFixed(2)}ms`);
    // generous budgets: CI machines run several test files at once
    expect(first).toBeLessThan(8000);
    expect(second).toBeLessThan(4000);
    expect(cached).toBeLessThan(20);
  }, 60_000);
});
