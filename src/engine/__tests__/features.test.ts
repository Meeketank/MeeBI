import { describe, it, expect } from 'vitest';
import { learn, runProgram } from '../flashfill';
import { checkValidation, listOptions } from '../validation';
import { CalcEngine } from '../calc';
import { createWorkbook } from '../workbook';
import type { DataValidation } from '../types';

describe('flash fill', () => {
  const cases: [string[][], string[], string[][], string[]][] = [
    [[['John Smith']], ['John'], [['Mary Jones'], ['Ann Lee']], ['Mary', 'Ann']],
    [[['John Smith']], ['Smith, John'], [['Mary Jones']], ['Jones, Mary']],
    [[['john smith']], ['J.S.'], [['mary jones']], ['M.J.']],
    [[['alice@example.com']], ['alice'], [['bob.k@corp.io']], ['bob']],
    [[['2025-03-14']], ['14/03/2025'], [['2024-12-01']], ['01/12/2024']],
    [[['John', 'Smith']], ['JOHN SMITH'], [['Mary', 'Jones']], ['MARY JONES']],
  ];
  for (const [src, out, test, expected] of cases) {
    it(`${src[0].join('|')} → ${out[0]}`, () => {
      const prog = learn(src.map((s, i) => ({ sources: s, output: out[i] })));
      expect(prog).not.toBeNull();
      expect(test.map(t => runProgram(prog!, t))).toEqual(expected);
    });
  }
});

describe('data validation', () => {
  const wb = createWorkbook();
  wb.sheets[0] = { ...wb.sheets[0], rows: [['North'], ['South'], ['East']] };
  const eng = new CalcEngine(wb);
  const sid = wb.sheets[0].id;
  const v = (rule: DataValidation['rule']): DataValidation => ({ id: 'v', range: { r1: 0, c1: 1, r2: 9, c2: 1 }, rule, allowBlank: true, strict: true });
  it('lists from literals and ranges', () => {
    expect(listOptions(v({ kind: 'list', source: 'a, b ,c' }), eng, sid)).toEqual(['a', 'b', 'c']);
    expect(listOptions(v({ kind: 'list', source: '=A1:A3' }), eng, sid)).toEqual(['North', 'South', 'East']);
    expect(checkValidation(v({ kind: 'list', source: '=A1:A3' }), 'south', eng, sid, 0, 1)).toBeNull();
    expect(checkValidation(v({ kind: 'list', source: '=A1:A3' }), 'West', eng, sid, 0, 1)).toBeTruthy();
  });
  it('checks numbers, dates, text length and custom formulas', () => {
    expect(checkValidation(v({ kind: 'whole', op: 'between', v1: '1', v2: '10' }), 5, eng, sid, 0, 1)).toBeNull();
    expect(checkValidation(v({ kind: 'whole', op: 'between', v1: '1', v2: '10' }), 5.5, eng, sid, 0, 1)).toBeTruthy();
    expect(checkValidation(v({ kind: 'date', op: 'gte', v1: '2025-01-01' }), 45000, eng, sid, 0, 1)).toBeTruthy();
    expect(checkValidation(v({ kind: 'textLength', op: 'lte', v1: '3' }), 'abcd', eng, sid, 0, 1)).toBeTruthy();
    expect(checkValidation(v({ kind: 'custom', formula: '=ISNUMBER(B1)' }), 1, eng, sid, 0, 1)).not.toBe(undefined);
  });
});

describe('named ranges', () => {
  it('evaluates names in formulas', () => {
    const wb = createWorkbook();
    wb.sheets[0] = { ...wb.sheets[0], rows: [[1], [2], [3], ['=SUM(Data)*TaxRate']] };
    wb.names = [{ name: 'Data', ref: 'Sheet1!$A$1:$A$3' }, { name: 'TaxRate', ref: '0.5' }];
    const eng = new CalcEngine(wb);
    expect(eng.getValue(wb.sheets[0].id, 3, 0)).toBe(3);
  });
});

import { sampleWorkbook } from '../../io/sample';
import { Model } from '../model';
import { answer } from '../nlq';
import { runQuery } from '../query';

describe('natural-language questions', () => {
  const wb = sampleWorkbook();
  const model = new Model(wb, new CalcEngine(wb));
  const ask = (q: string) => answer(q, model)!;
  it('understands measures, categories, filters, top N and chart words', () => {
    const a = ask('total revenue by region');
    expect(a.visual.type).toBe('column');
    expect(model.fieldLabel(a.visual.values[0])).toBe('Total Revenue');
    expect(a.visual.category[0].column).toBe('Region');
    const b = ask('top 5 customers by revenue as a pie');
    expect(b.visual.type).toBe('pie');
    expect(b.visual.topN).toBe(5);
    expect(b.visual.category[0].column).toBe('Customer');
    const c = ask('units sold by month in 2025');
    expect(c.visual.type).toBe('line');
    expect(c.visual.category[0].dateLevel).toBe('yearMonth');
    expect(c.visual.filters[0].values).toEqual(['y2025']);
    const d = ask('how many orders for north');
    expect(d.visual.type).toBe('card');
    const res = runQuery(model, { category: [], values: d.visual.values, filters: d.visual.filters });
    expect(typeof res.totals[0]).toBe('number');
    expect(res.totals[0] as number).toBeLessThan(600);
    const e = ask('average units by product category');
    expect(e.visual.values[0].agg).toBe('avg');
    expect(e.visual.category[0].column).toBe('Category');
  });
});

import { chartData, recommendChart, type CellReader } from '../sheetChart';
import type { Raw } from '../types';

describe('sheet chart data', () => {
  const grid: Raw[][] = [
    [null, 'North', 'South'],
    ['Jan', 10, 20],
    ['Feb', 15, 25],
    ['Mar', 12, null],
    [null, null, null],
  ];
  const read: CellReader = { value: (r, c) => grid[r]?.[c] ?? null, text: (r, c) => String(grid[r]?.[c] ?? ''), isDate: () => false };
  it('uses the header row as series names and the first column as categories', () => {
    const d = chartData(read, { r1: 0, c1: 0, r2: 4, c2: 2 });
    expect(d.categories).toEqual(['Jan', 'Feb', 'Mar']);            // trailing blank row trimmed
    expect(d.series.map(s => s.name)).toEqual(['North', 'South']);
    expect(d.series[1].values).toEqual([20, 25, null]);
  });
  it('switches rows and columns', () => {
    const d = chartData(read, { r1: 0, c1: 0, r2: 3, c2: 2 }, true);
    expect(d.categories).toEqual(['North', 'South']);
    expect(d.series.map(s => s.name)).toEqual(['Jan', 'Feb', 'Mar']);
    expect(d.series[0].values).toEqual([10, 20]);
  });
  it('numbers only: series get default names', () => {
    const nums: Raw[][] = [[1, 2], [3, 4]];
    const r2: CellReader = { value: (r, c) => nums[r]?.[c] ?? null, text: (r, c) => String(nums[r]?.[c] ?? ''), isDate: () => false };
    const d = chartData(r2, { r1: 0, c1: 0, r2: 1, c2: 1 });
    expect(d.series.map(s => s.name)).toEqual(['Series 1', 'Series 2']);
    expect(d.categories).toEqual(['1', '2']);
  });
  it('recommends a pie for a few positive values', () => {
    const g: Raw[][] = [['Product', 'Sales'], ['A', 5], ['B', 3], ['C', 2]];
    const r3: CellReader = { value: (r, c) => g[r]?.[c] ?? null, text: (r, c) => String(g[r]?.[c] ?? ''), isDate: () => false };
    expect(recommendChart(r3, { r1: 0, c1: 0, r2: 3, c2: 1 })).toBe('pie');
  });
});

import { recommendDashboards, NEW_MEASURE } from '../recommend';

describe('dashboard recommendations', () => {
  it('proposes several complete dashboards for the sample and every visual returns data', () => {
    const wb = sampleWorkbook();
    const model = new Model(wb, new CalcEngine(wb));
    const plans = recommendDashboards(wb, model);
    expect(plans.map(p => p.id)).toEqual(expect.arrayContaining(['overview', 'trends', 'mix', 'leaders']));
    for (const p of plans) {
      expect(p.visuals.length).toBeGreaterThan(3);
      for (const v of p.visuals) {
        if (v.type === 'slicer' || v.values.some(f => f.measure?.startsWith(NEW_MEASURE)) || v.secondary?.some(f => f.measure?.startsWith(NEW_MEASURE))) continue;
        const res = runQuery(model, { category: v.category, series: v.series, values: [...v.values, ...(v.secondary ?? [])], filters: [] });
        expect(res.error, `${p.id}/${v.title}`).toBeUndefined();
        expect(res.rows.length + res.totals.length, `${p.id}/${v.title}`).toBeGreaterThan(0);
      }
    }
    const trends = plans.find(p => p.id === 'trends')!;
    expect(trends.measures.map(m => m.name)).toEqual(['Total Revenue last year', 'Total Revenue YoY %', 'Total Revenue YTD']);
  });
});

describe('recommendation field choice', () => {
  it('prefers readable names over ID columns for leaderboards', () => {
    const wb = sampleWorkbook();
    const plans = recommendDashboards(wb, new Model(wb, new CalcEngine(wb)));
    const leaders = plans.find(p => p.id === 'leaders')!;
    expect(leaders.title).toBe('Top performers');
    expect(leaders.visuals[0].category[0].column).toBe('Customer');
  });
});
