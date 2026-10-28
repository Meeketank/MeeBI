import { describe, it, expect } from 'vitest';
import { sampleWorkbook } from '../../io/sample';
import { CalcEngine } from '../calc';
import { Model } from '../model';
import { runQuery, distinctValues, queryOptions, type QueryResult } from '../query';
import { applyTableCalcs } from '../tableCalc';
import { keepOnly, excludeItem, excludeField, pointUrl } from '../pointActions';
import { captureBookmark, applyBookmark, bookmarkParams } from '../reportOps';
import type { FieldRef, Report, Visual, FieldParameter } from '../types';

const wb = sampleWorkbook();
const [S, C] = wb.tables;
const model = new Model(wb, new CalcEngine(wb));
const col = (table: string, column: string, extra: Partial<FieldRef> = {}): FieldRef => ({ table, column, ...extra });
const region = col(C.id, 'Region');
const segment = col(C.id, 'Segment');
const revenue = col(S.id, 'Revenue', { agg: 'sum' });
const vis = (v: Partial<Visual> & Pick<Visual, 'type'>): Visual => ({ id: 'v', category: [], values: [], filters: [], format: {}, layout: { x: 0, y: 0, w: 4, h: 4 }, ...v });
const nums = (r: QueryResult, j = 0) => r.rows.map(x => x.values[j] as number);
const close = (a: number[], b: number[]) => a.forEach((x, i) => expect(x).toBeCloseTo(b[i], 9));

describe('table calculations on visuals', () => {
  const base = runQuery(model, { category: [region], values: [revenue], filters: [], sort: { by: 'category', dir: 'asc' } });
  const raw = nums(base);
  const run = (calc: FieldRef['calc']) => runQuery(model, { category: [region], values: [{ ...revenue, calc }], filters: [], sort: { by: 'category', dir: 'asc' } });

  it('running total adds each value to the ones before it and ends at the grand total', () => {
    const r = run({ kind: 'runningTotal' });
    let acc = 0;
    close(nums(r), raw.map(x => (acc += x)));
    expect(r.totals[0]).toBeCloseTo(base.totals[0] as number, 6);
  });

  it('percent of total sums to 1 and running percent ends at 1', () => {
    const r = run({ kind: 'pctTotal' });
    expect(nums(r).reduce((a, x) => a + x, 0)).toBeCloseTo(1, 9);
    const p = nums(run({ kind: 'pctRunningTotal' }));
    expect(p[p.length - 1]).toBeCloseTo(1, 9);
  });

  it('difference and percent change start blank and compare with the row before', () => {
    const d = run({ kind: 'difference' });
    expect(d.rows[0].values[0]).toBeNull();
    expect(d.rows[1].values[0]).toBeCloseTo(raw[1] - raw[0], 9);
    const pc = run({ kind: 'pctDifference' });
    expect(pc.rows[1].values[0]).toBeCloseTo((raw[1] - raw[0]) / Math.abs(raw[0]), 9);
    expect(d.totals[0]).toBeNull();
  });

  it('rank puts the largest first and moving average uses the window', () => {
    const r = nums(run({ kind: 'rank' }));
    const best = raw.indexOf(Math.max(...raw));
    expect(r[best]).toBe(1);
    expect([...r].sort()).toEqual(raw.map((_, i) => i + 1).sort());
    const m = nums(run({ kind: 'movingAvg', n: 2 }));
    expect(m[0]).toBeCloseTo(raw[0], 9);
    expect(m[1]).toBeCloseTo((raw[0] + raw[1]) / 2, 9);
  });

  it('works out each legend item on its own', () => {
    const q = { category: [region], series: segment, values: [{ ...revenue, calc: { kind: 'runningTotal' as const } }], filters: [], sort: { by: 'category' as const, dir: 'asc' as const } };
    const r = runQuery(model, q);
    const plain = runQuery(model, { ...q, values: [revenue] });
    const bySeries = new Map<string, number>();
    plain.rows.forEach((row, i) => {
      const k = row.series!.key;
      const next = (bySeries.get(k) ?? 0) + (row.values[0] as number);
      bySeries.set(k, next);
      expect(r.rows[i].values[0]).toBeCloseTo(next, 6);
    });
  });

  it('gives the same answer with the fast path and the cache off', () => {
    const fast = nums(run({ kind: 'runningTotal' }));
    const was = { ...queryOptions };
    queryOptions.fast = false; queryOptions.cache = false;
    try { close(nums(run({ kind: 'runningTotal' })), fast); } finally { Object.assign(queryOptions, was); }
  });

  it('labels and formats the value', () => {
    expect(model.fieldLabel({ ...revenue, calc: { kind: 'runningTotal' } })).toBe('Running total of Sum of Revenue');
    expect(model.fieldLabel({ ...revenue, calc: { kind: 'movingAvg', n: 4 } })).toBe('Moving average (4) of Sum of Revenue');
    expect(model.fieldFormat({ ...revenue, calc: { kind: 'pctTotal' } })).toBe('0.0%');
  });

  it('leaves values without a calculation and errors alone', () => {
    const res: QueryResult = { rows: [{ keys: [], values: [1, 2] }], totals: [1, 2], seriesKeys: [] };
    expect(applyTableCalcs(res, [revenue, revenue])).toBe(res);
    const err: QueryResult = { rows: [], totals: [], seriesKeys: [], error: 'x' };
    expect(applyTableCalcs(err, [{ ...revenue, calc: { kind: 'rank' } }])).toBe(err);
  });
});

describe('data point actions', () => {
  const v = vis({ type: 'column', category: [region], values: [revenue] });
  const keys = distinctValues(model, region).map(k => k.key);
  const point = [{ field: region, values: [keys[0]] }];

  it('keep only filters the visual to the clicked item, replacing an earlier one', () => {
    const once = keepOnly(v, point);
    expect(once.filters).toEqual([{ field: region, values: [keys[0]] }]);
    const twice = keepOnly(once, [{ field: region, values: [keys[1]] }]);
    expect(twice.filters).toEqual([{ field: region, values: [keys[1]] }]);
  });

  it('exclude keeps every other item, and a second exclude narrows the same list', () => {
    const once = excludeItem(v, point, keys);
    expect(once.filters[0].values).toEqual(keys.slice(1));
    const twice = excludeItem(once, [{ field: region, values: [keys[1]] }], keys);
    expect(twice.filters).toHaveLength(1);
    expect(twice.filters[0].values).toEqual(keys.slice(2));
    const r = runQuery(model, { category: [region], values: [revenue], filters: twice.filters });
    expect(r.rows.map(x => x.keys[0].key).sort()).toEqual(keys.slice(2).sort());
  });

  it('exclude picks the bar, not the legend item, on a stacked chart', () => {
    const st = vis({ type: 'stackedColumn', category: [region], series: segment, values: [revenue] });
    expect(excludeField(st, [{ field: region, values: ['a'] }, { field: segment, values: ['b'] }])?.field).toEqual(region);
  });

  it('keeps filters set by slicers and the visual rows', () => {
    const withSlicer = { ...v, filters: [{ field: region, values: keys, slicer: true }] };
    expect(keepOnly(withSlicer, point).filters).toHaveLength(2);
  });

  it('builds a web address from the clicked item and refuses other schemes', () => {
    expect(pointUrl('https://example.com/?q={value}&r={Region}', 'New York', { Region: 'East & West' })).toBe('https://example.com/?q=New%20York&r=East%20%26%20West');
    expect(pointUrl('javascript:alert({value})', 'x', {})).toBeNull();
    expect(pointUrl('mailto:me@example.com?subject={value}', 'Hi', {})).toBe('mailto:me@example.com?subject=Hi');
  });
});

describe('bookmarks save the view of field parameters and report filters', () => {
  const param: FieldParameter = { id: 'fp', name: 'Breakdown', fields: [region, segment], pick: 1 };
  const report: Report = {
    id: 'r', name: 'R', filters: [{ field: region, values: ['East'] }],
    pages: [{ id: 'p', name: 'P', filters: [], visuals: [vis({ type: 'column', category: [{ ...region, param: 'fp' }], values: [revenue] })] }],
  };

  it('captures and restores them', () => {
    const b = captureBookmark(report, 'p', 'B', 'b', undefined, [param])!;
    expect(b.params).toEqual({ fp: 1 });
    expect(b.reportFilters).toEqual(report.filters);
    const changed: Report = { ...report, filters: [] };
    expect(applyBookmark(changed, b).filters).toEqual(report.filters);
    expect(bookmarkParams([{ ...param, pick: 0 }], b)![0].pick).toBe(1);
  });

  it('ignores parameters the page does not use and picks that no longer exist', () => {
    const other: FieldParameter = { id: 'x', name: 'X', fields: [region] };
    const b = captureBookmark(report, 'p', 'B', 'b', undefined, [param, other])!;
    expect(Object.keys(b.params!)).toEqual(['fp']);
    expect(bookmarkParams([{ ...param, fields: [region] }], b)![0].pick).toBe(1);
    expect(bookmarkParams([{ ...param, fields: [region], pick: 0 }], b)![0].pick).toBe(0);
  });
});
