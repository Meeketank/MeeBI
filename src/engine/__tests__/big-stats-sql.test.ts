// The SQL of engine/bigStats run in DuckDB (the same engine big tables use) and compared with the
// in-memory statistics it stands in for.

import { describe, it, expect, beforeAll } from 'vitest';
import { createRequire } from 'module';
import { arrowToFrame, type ArrowTable } from '../../io/arrowFrame';
import type { Raw, Value } from '../types';
import {
  totalsSql, readTotals, valuesSql, readValues, robustSql, robustFarSql, readRobust, monthsSql, readMonths, daysSql, readDays,
  corrSql, readCorr, dueSql, readDue, listSql, readList, recordsSql, readRecords, sampleSql, readSample, type StatSource,
} from '../bigStats';
import { robustZ, pearson, monthly, monthSeries, median } from '../anomaly';
import { splitMulti } from '../understand';
import { dateToSerial } from '../values';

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
  db.registerFileText('t.csv', csv);
  conn.query(`CREATE TABLE t AS SELECT * FROM read_csv('t.csv', header = true, columns = {'Region': 'VARCHAR', 'Sales': 'DOUBLE', 'Day': 'DATE', 'Ok': 'BOOLEAN', 'Tags': 'VARCHAR'})`);
}, 60_000);

const rows = (sql: string | null): Raw[][] => arrowToFrame(conn.query(sql!) as ArrowTable).rows;

// 3,000 rows: a few regions, sales with some far values, dates over three years, lists of tags
function rng(seed: number) { let s = seed >>> 0; return () => { s = (s * 1664525 + 1013904223) >>> 0; return s / 2 ** 32; }; }
const rand = rng(11);
const N = 3000;
const data = Array.from({ length: N }, (_, i) => {
  const y = 2021 + Math.floor(rand() * 3), m = 1 + Math.floor(rand() * 12), d = 1 + Math.floor(rand() * 28);
  return {
    region: rand() < 0.03 ? null : ['North', 'South', 'East', 'West'][Math.floor(rand() * 4)],
    sales: rand() < 0.05 ? null : i % 397 === 0 ? 50_000 + i : Math.round(rand() * 1000 * 100) / 100,
    day: dateToSerial(y, m, d), y, m, d,
    ok: rand() < 0.4,
    tags: ['Java', 'SQL', 'Azure', 'Python', 'Go'].filter(() => rand() < 0.4).join('^'),
  };
});
const iso = (x: typeof data[number]) => `${x.y}-${String(x.m).padStart(2, '0')}-${String(x.d).padStart(2, '0')}`;
const csv = 'Region,Sales,Day,Ok,Tags\n' + data.map(x => `${x.region ?? ''},${x.sales ?? ''},${iso(x)},${x.ok},${x.tags}`).join('\n');

const columns = [{ name: 'Region', type: 'text' as const }, { name: 'Sales', type: 'number' as const }, { name: 'Day', type: 'date' as const }, { name: 'Ok', type: 'bool' as const }, { name: 'Tags', type: 'text' as const }];
const src: StatSource = { relation: 't', columns, where: [] };
const sales = data.map(x => x.sales).filter((x): x is number => x !== null);

describe('big-table statistics in DuckDB', () => {
  it('column totals', () => {
    const first = readTotals(columns, rows(totalsSql('t', columns))[0]);
    expect(first.rows).toBe(N);
    const t = readValues(first, rows(valuesSql('t', first)));
    const region = t.columns[0];
    expect(region.filled).toBe(data.filter(x => x.region).length);
    expect(region.distinct).toBe(4);
    expect(region.values!.reduce((s, v) => s + v.count, 0)).toBe(region.filled);
    const s = t.columns[1];
    expect(s.filled).toBe(sales.length);
    expect(s.max).toBe(Math.max(...sales));
    expect(s.sum).toBeCloseTo(sales.reduce((a, b) => a + b, 0), 4);
    expect(t.columns[2].min).toBe(Math.min(...data.map(x => x.day)));
    expect(t.columns[3].values!.map(v => v.label).sort()).toEqual(['FALSE', 'TRUE']);
  });

  it('robust statistics match the in-memory median and z-scores', () => {
    const stat = { kind: 'robust' as const, column: 'Sales', labels: ['Region'], filters: [], spread: 'mean' as const };
    const first = rows(robustSql(src, stat))[0];
    const r0 = readRobust(stat, first, []);
    const r = readRobust(stat, first, rows(robustFarSql(src, stat, r0.median, r0.spread)));
    expect(r.n).toBe(sales.length);
    expect(r.median).toBeCloseTo(median(sales), 6);
    const z = robustZ(sales);
    const far = z.filter(v => Math.abs(v) > 3.5);
    expect(r.far).toBe(far.length);
    expect(r.high).toBe(far.filter(v => v > 0).length);
    expect(r.top[0].x).toBe(Math.max(...sales));
    expect(r.top[0].z).toBeCloseTo(Math.max(...z), 6);
  });

  it('months, days and correlations', () => {
    const ms = readMonths(rows(monthsSql(src, { kind: 'months', date: 'Day', value: 'Sales' })));
    const fromSql = monthSeries(new Map(ms.filter(m => m.n > 0).map(m => [m.key, { s: m.sum, n: m.n }])), 'sum');
    const inMemory = monthly(data.map(x => x.day), data.map(x => x.sales), 'sum');
    expect(fromSql.map(x => x.key)).toEqual(inMemory.map(x => x.key));
    fromSql.forEach((x, i) => expect(x.value).toBeCloseTo(inMemory[i].value, 4));
    expect(Math.max(...ms.map(m => m.days))).toBeLessThanOrEqual(28);
    const days = readDays(rows(daysSql(src, { kind: 'days', date: 'Day' })));
    expect(days.reduce((s, d) => s + d.sum, 0)).toBe(N);
    expect(days[0].day).toBe(Math.min(...data.map(x => x.day)));
    const both = data.filter(x => x.sales !== null);
    const c = readCorr(rows(corrSql(src, { kind: 'corr', a: 'Sales', b: 'Day', filters: [] }))[0]);
    expect(c.n).toBe(both.length);
    expect(c.r).toBeCloseTo(pearson(both.map(x => x.sales!), both.map(x => x.day)), 6);
    const trimmed = readCorr(rows(corrSql(src, { kind: 'corr', a: 'Sales', b: 'Day', filters: [], trim: true }))[0]);
    const za = robustZ(both.map(x => x.sales!)), zb = robustZ(both.map(x => x.day));
    const keep = both.filter((_, k) => Math.abs(za[k]) <= 3.5 && Math.abs(zb[k]) <= 3.5);
    expect(trimmed.r).toBeCloseTo(pearson(keep.map(x => x.sales!), keep.map(x => x.day)), 6);
  });

  it('due dates, lists, records and samples', () => {
    const now = dateToSerial(2022, 6, 1);
    const due = readDue(rows(dueSql(src, { kind: 'due', column: 'Day', now, filters: [] }))[0]);
    expect(due.filled).toBe(N);
    expect(due.past).toBe(data.filter(x => x.day < now).length);
    expect(due.soon).toBe(data.filter(x => x.day >= now && x.day <= now + 30).length);
    expect(due.oldest).toBe(Math.min(...data.map(x => x.day)));
    const list = readList(rows(listSql(src, { kind: 'list', column: 'Tags', sep: '^', filters: [] })));
    const counts = new Map<string, number>();
    let withItems = 0;
    for (const x of data) { const p = splitMulti(x.tags as Value, '^'); if (p.length) withItems++; for (const k of new Set(p.map(v => v.toLowerCase()))) counts.set(k, (counts.get(k) ?? 0) + 1); }
    expect(list.rows).toBe(withItems);
    expect(list.distinct).toBe(counts.size);
    expect(list.top[0].n).toBe(Math.max(...counts.values()));
    const where = { ...src, where: [`b."Region" = 'North'`] };
    const stat = { kind: 'records' as const, columns: ['Region', 'Sales'], filters: [], order: { column: 'Sales', desc: true }, limit: 3 };
    const [head, list2] = recordsSql(where, stat)!;
    const rec = readRecords(stat, rows(head)[0], rows(list2));
    const north = data.filter(x => x.region === 'North' && x.sales !== null).map(x => x.sales!);
    expect(rec.count).toBe(north.length);
    expect(rec.avg).toBeCloseTo(north.reduce((a, b) => a + b, 0) / north.length, 6);
    expect(rec.rows.map(r => r[1])).toEqual([...north].sort((a, b) => b - a).slice(0, 3));
    const sstat = { kind: 'sample' as const, columns: ['Sales', 'Day'], filters: [], rows: 500 };
    const [count, sample] = sampleSql(src, sstat);
    const s = readSample(sstat, rows(count)[0], rows(sample));
    expect(s).toMatchObject({ n: 500, of: N });
    expect(s.cols[1].every(v => typeof v === 'number')).toBe(true);
    // asking again gives the same rows
    expect(readSample(sstat, rows(count)[0], rows(sample)).cols[1]).toEqual(s.cols[1]);
  });
});
