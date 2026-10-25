import { describe, it, expect, afterEach } from 'vitest';
import { useStore } from '../../store/store';
import { sampleOf } from '../../io/samples';
import type { BigTableRef } from '../types';
import { bigAnswers } from '../query';
import {
  bigStats, putBigTotals, bigTotals, realRows, readTotals, readValues, valuesSql, totalsSql, robustSql, robustFarSql, readRobust, monthsSql, corrSql, recordsSql, sampleSql, sampleNote,
  type BigStat, type BigTotals,
} from '../bigStats';
import { profileWorkbook } from '../understand';
import { findInsights } from '../insights';
import { scanAnomalies, monthly, monthSeries } from '../anomaly';
import { readRows } from '../rows';
import { analyze } from '../analyst';
import { distinctValues } from '../query';
import { foldFilters } from '../bigQuery';
import { converse } from '../assistant';

afterEach(() => { bigStats.lookup = null; bigAnswers.lookup = null; });

const ref = (): BigTableRef => ({ view: 'sales_big', fileName: 'sales.csv', kind: 'csv', rows: 5_000_000, columns: [
  { name: 'OrderID', type: 'VARCHAR' }, { name: 'Date', type: 'DATE' }, { name: 'CustomerID', type: 'VARCHAR' }, { name: 'Product', type: 'VARCHAR' },
  { name: 'Units', type: 'BIGINT' }, { name: 'Discount', type: 'DOUBLE' }, { name: 'Revenue', type: 'DOUBLE' },
] });

/** The sales sample with its Sales table standing in for a 5,000,000-row big table (its sheet is the preview). */
function openBig() {
  const wb = sampleOf('sales');
  const sales = wb.tables.find(t => t.name === 'Sales')!;
  sales.big = ref();
  useStore.getState().openWorkbook(wb);
  const m = useStore.getState().model;
  return { m, t: m.wb.tables.find(t => t.name === 'Sales')! };
}

/** Totals of every row, as DuckDB would give them. */
function totals(): BigTotals {
  const products = ['Widget', 'Gadget', 'Gizmo', 'Doohickey', 'Thingamajig', 'Whatsit', 'Sprocket', 'Flange', 'Cog', 'Bolt'];
  return {
    rows: 5_000_000,
    columns: [
      { name: 'OrderID', type: 'text', filled: 5_000_000, distinct: 5_000_000 },
      { name: 'Date', type: 'date', filled: 5_000_000, distinct: 2000, min: 40000, max: 45000 },
      { name: 'CustomerID', type: 'text', filled: 5_000_000, distinct: 120_000 },
      { name: 'Product', type: 'text', filled: 5_000_000, distinct: products.length, values: products.map((label, i) => ({ label, count: 600_000 - i * 10_000 })) },
      { name: 'Units', type: 'number', filled: 5_000_000, distinct: 20, min: 1, max: 20, sum: 52_000_000, nums: 5_000_000 },
      { name: 'Discount', type: 'number', filled: 5_000_000, distinct: 3, min: 0, max: 0.2, sum: 400_000, nums: 5_000_000 },
      { name: 'Revenue', type: 'number', filled: 4_000_000, distinct: 90_000, min: -50, max: 99_000, sum: 2_000_000_000, nums: 4_000_000 },
    ],
  };
}

describe('profiles of big tables', () => {
  it('use the totals of every row once they are known', () => {
    const { m, t } = openBig();
    const before = profileWorkbook(m).find(p => p.table.id === t.id)!;
    expect(before.rows).toBe(600);
    putBigTotals(t.big!, totals());
    expect(bigTotals(t)?.rows).toBe(5_000_000);
    const p = profileWorkbook(m).find(x => x.table.id === t.id)!;
    expect(p.rows).toBe(5_000_000);
    expect(realRows(m, t.id)).toBe(5_000_000);
    const col = (n: string) => p.columns.find(c => c.name === n)!;
    expect(col('Product').distinct).toBe(10);
    expect(col('Product').top[0]).toEqual({ label: 'Widget', count: 600_000 });
    expect(col('Revenue').fillRate).toBeCloseTo(0.8);
    expect(col('Revenue').max).toBe(99_000);
    expect(col('Date').max).toBe(45000);
    expect(col('CustomerID').distinct).toBe(120_000);
    // a value only further down the file is still found
    expect(distinctValues(m, { table: t.id, column: 'Product' }).map(k => k.label)).toContain('Bolt');
  });

  it('leave normal tables as they were', () => {
    useStore.getState().openWorkbook(sampleOf('sales'));
    const m = useStore.getState().model;
    const sales = m.wb.tables.find(t => t.name === 'Sales')!;
    expect(realRows(m, sales.id)).toBe(600);
    expect(profileWorkbook(m).find(p => p.table.id === sales.id)!.rows).toBe(600);
  });
});

describe('statistics asked for in a pass', () => {
  it('insights and the anomaly scan take outliers, lists and correlations from every row', () => {
    const { m, t } = openBig();
    putBigTotals(t.big!, totals());
    const asked: BigStat[] = [];
    bigStats.lookup = (_m, tid, s) => {
      expect(tid).toBe(t.id);
      asked.push(s);
      if (s.kind === 'robust') return { n: 4_000_000, median: 500, spread: 120, far: 1234, high: 1000, low: 234, top: [{ x: 99_000, z: 550, labels: ['O-77'] }, { x: 98_000, z: 540, labels: ['O-78'] }] };
      if (s.kind === 'corr') return { n: 4_000_000, r: 0.93 };
      if (s.kind === 'months') return Array.from({ length: 36 }, (_, i) => ({ key: 2015 * 12 + i, sum: 1000 + (i === 30 ? 9000 : 0), n: 100, days: 30 }));
      if (s.kind === 'days') return [];
      return undefined;
    };
    const found = scanAnomalies(m).filter(a => a.table === 'Sales');
    const out = found.find(a => a.kind === 'outlier')!;
    expect(out.title).toMatch(/^1,234 unusual/);
    expect(out.detail).toMatch(/out of 4,000,000 rows/);
    expect(out.goto).toBeUndefined();
    expect(found.some(a => a.kind === 'correlation' && /r = 0\.93/.test(a.title) && /4,000,000/.test(a.detail))).toBe(true);
    expect(found.some(a => a.kind === 'spike')).toBe(true);
    expect(asked.some(s => s.kind === 'months')).toBe(true);
    const ins = findInsights(m.wb, m, [], 30);
    expect(asked.some(s => s.kind === 'robust' && s.high)).toBe(true);
    expect(ins.length).toBeGreaterThan(0);
  });

  it('row-level visuals and the analyst read a random sample, and say so', () => {
    const { m, t } = openBig();
    putBigTotals(t.big!, totals());
    const n = 3000;
    bigStats.lookup = (_m, _tid, s) => {
      if (s.kind !== 'sample') return undefined;
      const cols = s.columns.map(c => Array.from({ length: n }, (_, i) => (c === 'Revenue' ? 100 + (i % 50) : c === 'Units' ? 1 + (i % 7) : c === 'Date' ? 44000 + (i % 400) : c === 'Discount' ? (i % 3) / 10 : `${c} ${i % 9}`)));
      return { cols, n, of: 5_000_000 };
    };
    const set = readRows(m, [{ table: t.id, column: 'Revenue' }, { table: t.id, column: 'Product' }], []);
    expect(set.rows.length).toBe(n);
    expect(set.sample).toEqual({ n, of: 5_000_000 });
    expect(set.cols[1].keys?.[0].key).toBe('sproduct 0');
    expect(sampleNote(set.sample)).toBe('Worked out on a random sample of 3,000 of the 5,000,000 rows.');
    const res = analyze('what drives revenue', m);
    const a = res?.analyses.find(x => x.table === 'Sales');
    expect(a).toBeDefined();
    expect(a!.assumptions[0]).toMatch(/random sample of 3,000 of the 5,000,000 rows/);
  });

  it('Ask names the records from every row', () => {
    const { m, t } = openBig();
    putBigTotals(t.big!, totals());
    let asked: BigStat | undefined;
    bigStats.lookup = (_m, _tid, s) => {
      if (s.kind !== 'records') return undefined;
      asked = s;
      return { count: 4_000_000, avg: 500, rows: [s.columns.map(c => (c === 'Revenue' ? 99_000 : c === 'OrderID' ? 'O-4999999' : null)), s.columns.map(c => (c === 'Revenue' ? 98_000 : c === 'OrderID' ? 'O-12' : null))] };
    };
    const r = converse('which order has the highest revenue', m);
    expect(asked?.kind).toBe('records');
    expect(r?.text).toMatch(/O-4999999/);
    expect(r?.points.join(' ')).toMatch(/4,000,000/);
  });

  it('without answers the preview is used, as before', () => {
    const { m, t } = openBig();
    const set = readRows(m, [{ table: t.id, column: 'Revenue' }], []);
    expect(set.rows.length).toBe(600);
    expect(set.sample).toBeUndefined();
  });
});

describe('SQL for big-table statistics', () => {
  const columns = [{ name: 'Region', type: 'text' as const }, { name: 'Sales', type: 'number' as const }, { name: 'Day', type: 'date' as const }, { name: 'Ok', type: 'bool' as const }];
  const src = { relation: '"t"', columns, where: [] as string[] };

  it('totals: one statement for every column, then exact values where there are few', () => {
    const sql = totalsSql('"t"', columns);
    expect(sql).toMatch(/^SELECT COUNT\(\*\), COUNT\(NULLIF\(trim\(CAST\("Region" AS VARCHAR\)\), ''\)\)/);
    expect(sql).toContain('approx_count_distinct(NULLIF(lower(trim(CAST("Region" AS VARCHAR))), \'\'))');
    const first = readTotals(columns, [10, 9, 3, null, null, null, 10, 8, 1, 50, 200, 10, 2, 300, 400, null, 10, 2, null, null, null]);
    expect(first.rows).toBe(10);
    expect(first.columns[0]).toMatchObject({ name: 'Region', filled: 9, distinct: 3 });
    expect(first.columns[1]).toMatchObject({ min: 1, max: 50, sum: 200, nums: 10 });
    expect(first.columns[2]).toMatchObject({ min: 300, max: 400 });
    const vs = valuesSql('"t"', first)!;
    expect(vs).toContain('GROUP BY lower(trim(CAST("Region" AS VARCHAR)))');
    expect(vs).toContain('COUNT(DISTINCT "Sales")');
    expect(vs).toContain('upper(CAST("Ok" AS VARCHAR))');
    const done = readValues(first, [[0, 'East', 5], [0, 'West', 4], [0, 'North', 1], [1, null, 7], [3, 'TRUE', 6], [3, 'FALSE', 4]]);
    expect(done.columns[0].values).toEqual([{ label: 'East', count: 5 }, { label: 'West', count: 4 }, { label: 'North', count: 1 }]);
    expect(done.columns[0].distinct).toBe(3);
    expect(done.columns[1].distinct).toBe(7);
    expect(done.columns[3].values?.[0]).toEqual({ label: 'TRUE', count: 6 });
  });

  it('robust statistics in two steps, the same spread rules as in memory', () => {
    const s = { kind: 'robust' as const, column: 'Sales', labels: ['Region'], filters: [], spread: 'range' as const, high: true };
    expect(robustSql(src, s)).toContain('quantile_cont(x, 0.5)');
    const far = robustFarSql(src, s, 10, 2)!;
    expect(far).toContain('(0.6745 * (CAST(b."Sales" AS DOUBLE) - 10::DOUBLE) / 2::DOUBLE) > 3.5');
    expect(far).toContain('b."Region" AS l0');
    // no spread at all: a tenth of the range stands in, as insights do in memory
    const r = readRobust(s, [100, 10, 0, 1, 0, 50], [[50, 9, 'East', 3, 3]]);
    expect(r.spread).toBe(5);
    expect(r).toMatchObject({ n: 100, median: 10, far: 3, high: 3, low: 0 });
    expect(r.top[0]).toEqual({ x: 50, z: 9, labels: ['East'] });
    expect(robustSql(src, { ...s, column: 'Region' })).toBeNull();
  });

  it('months, correlations, records and samples', () => {
    expect(monthsSql(src, { kind: 'months', date: 'Day', value: 'Sales' })).toContain('year(b."Day") * 12 + month(b."Day") - 1');
    expect(monthsSql(src, { kind: 'months', date: 'Sales' })).toBeNull();
    expect(corrSql(src, { kind: 'corr', a: 'Sales', b: 'Day', filters: [], trim: true })).toContain('corr(a, b) FILTER');
    const rec = recordsSql({ ...src, where: ['b."Region" = \'East\''] }, { kind: 'records', columns: ['Region', 'Sales'], filters: [], order: { column: 'Sales', desc: true }, limit: 5 })!;
    expect(rec[1]).toMatch(/WHERE b."Region" = 'East' AND isfinite\(CAST\(b."Sales" AS DOUBLE\)\) ORDER BY CAST\(b."Sales" AS DOUBLE\) DESC LIMIT 5$/);
    const [count, sample] = sampleSql(src, { kind: 'sample', columns: ['Sales'], filters: [], rows: 200_000 });
    expect(count).toBe('SELECT COUNT(*) FROM "t" b');
    expect(sample).toBe('SELECT * FROM (SELECT b."Sales" AS c0 FROM "t" b) USING SAMPLE reservoir(200000 ROWS) REPEATABLE (7)');
  });

  it('filters become conditions on the base table', () => {
    const schema = { tables: [{ id: 'T', relation: '"t"', columns }], relationships: [] };
    expect(foldFilters([{ field: { table: 'T', column: 'Region' }, values: ['seast'] }], 'T', schema)).toEqual([`(lower(trim(CAST(b."Region" AS VARCHAR))) IN ('east'))`]);
    expect(foldFilters([], 'T', schema)).toEqual([]);
  });

  it('monthly series fill empty months the same from rows or from totals', () => {
    const dates = [44000, 44001, 44100, 44200];
    const vals = [1, 2, 3, 4];
    const fromRows = monthly(dates, vals, 'sum');
    const acc = new Map<number, { s: number; n: number }>();
    for (const [i, d] of dates.entries()) { const x = new Date(Date.UTC(1899, 11, 30) + d * 86400000); const k = x.getUTCFullYear() * 12 + x.getUTCMonth(); const a = acc.get(k) ?? { s: 0, n: 0 }; a.s += vals[i]; a.n++; acc.set(k, a); }
    expect(monthSeries(acc, 'sum')).toEqual(fromRows);
  });
});
