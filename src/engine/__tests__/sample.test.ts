import { it, expect } from 'vitest';
import { sampleWorkbook } from '../../io/sample';
import { CalcEngine } from '../calc';
import { Model } from '../model';
import { runQuery, runPivot } from '../query';
import { isError } from '../types';

it('sample workbook computes and every visual query succeeds', () => {
  const wb = sampleWorkbook();
  const eng = new CalcEngine(wb);
  const model = new Model(wb, eng);
  const rev = eng.getValue(wb.sheets[0].id, 1, 6);
  expect(typeof rev).toBe('number');
  for (const v of wb.reports[0].pages[0].visuals) {
    if (v.type === 'slicer') continue;
    const r = runQuery(model, { category: v.category, series: v.series, values: v.values, filters: [], sort: v.sort, topN: v.topN });
    expect(r.error, v.title).toBeUndefined();
    expect(r.rows.length, v.title).toBeGreaterThan(0);
    for (const t of r.totals) expect(isError(t), v.title).toBe(false);
  }
  const p = runPivot(model, wb.pivots[0]);
  expect(p.error).toBeUndefined();
  expect(p.rows.length).toBeGreaterThan(4);
});
