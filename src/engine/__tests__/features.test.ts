import { describe, it, expect } from 'vitest';
import type { Visual } from '../types';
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
    expect(leaders.visuals.find(v => v.type === 'bar')!.category[0].column).toBe('Customer');
  });
});

import { describeFormat } from '../format';
describe('format names', () => {
  it('names Excel format codes in plain English', () => {
    expect(describeFormat('_-* #,##0_-;\\-* #,##0_-;_-* "-"??_-;_-@_-')).toBe('Accounting (0 decimals)');
    expect(describeFormat('_("₹"* #,##0.00_);_("₹"* (#,##0.00);_("₹"* "-"??_);_(@_)')).toBe('Accounting ₹ (2 decimals)');
    expect(describeFormat('0.00%')).toBe('Percent (2 decimals)');
    expect(describeFormat('"₹"#,##,##0.00')).toBe('Currency ₹ (2 decimals, lakh grouping)');
    expect(describeFormat('#,##0.00;[Red]-#,##0.00')).toBe('Number (2 decimals, thousands separator, negatives in red)');
    expect(describeFormat('dd-mmm-yyyy')).toBe('Date (dd-mmm-yyyy)');
    expect(describeFormat('[$-409]h:mm:ss AM/PM')).toBe('Time (h:mm:ss AM/PM)');
    expect(describeFormat('@')).toBe('Text');
    expect(describeFormat('General')).toBe('Automatic');
  });
});

import { suggestSummary, summarizeData, tightRange } from '../sheetChart';
describe('charting a category column', () => {
  const g: (string | number | null)[][] = [[null, null], [null, null], ['Broad Category', 'Amount'], ['Insurance', 10], ['Banks', 5], ['Insurance', 7], ['Banks', 1], ['Funds', 2], [null, null]];
  const read = { value: (r: number, c: number) => g[r]?.[c] ?? null, text: (r: number, c: number) => String(g[r]?.[c] ?? ''), isDate: () => false };
  it('skips empty rows above the headings', () => {
    expect(tightRange(read, { r1: 0, c1: 0, r2: 8, c2: 1 })).toEqual({ r1: 2, c1: 0, r2: 7, c2: 1 });
  });
  it('counts a text column by default', () => {
    const s = suggestSummary(read, { r1: 0, c1: 0, r2: 8, c2: 0 })!;
    expect(s).toEqual({ by: 0, fn: 'count' });
    const d = summarizeData(read, { r1: 0, c1: 0, r2: 8, c2: 0 }, s);
    expect(d.series[0].name).toBe('Count of rows');
    expect(d.categories).toEqual(['Insurance', 'Banks', 'Funds']);
    expect(d.series[0].values).toEqual([2, 2, 1]);
  });
  it('totals numbers per category and can switch to average', () => {
    const rg = { r1: 0, c1: 0, r2: 8, c2: 1 };
    expect(suggestSummary(read, rg)).toEqual({ by: 0, value: 1, fn: 'sum' });
    expect(summarizeData(read, rg, { by: 0, value: 1, fn: 'sum' }).series[0].values).toEqual([17, 6, 2]);
    expect(summarizeData(read, rg, { by: 0, value: 1, fn: 'avg' }).series[0].values).toEqual([8.5, 3, 2]);
  });
});

import { planFromDescription, packLayout } from '../recommend';
describe('dashboard options and layout', () => {
  const wb = sampleWorkbook();
  const model = new Model(wb, new CalcEngine(wb));
  it('offers many different dashboards', () => {
    const ids = recommendDashboards(wb, model).map(p => p.id);
    expect(ids).toEqual(expect.arrayContaining(['overview', 'trends', 'mix', 'leaders', 'scorecard', 'explorer']));
    expect(ids.filter(i => i.startsWith('dim:')).length).toBeGreaterThanOrEqual(2);
    expect(ids.filter(i => i.startsWith('table:')).length).toBeGreaterThanOrEqual(1);
  });
  it('every dashboard row fills the full width with no gaps or overlaps', () => {
    for (const p of recommendDashboards(wb, model)) {
      const rows = new Map<number, { w: number; h: Set<number> }>();
      for (const v of p.visuals) { const r = rows.get(v.layout.y) ?? { w: 0, h: new Set() }; r.w += v.layout.w; r.h.add(v.layout.h); rows.set(v.layout.y, r); }
      for (const [y, r] of rows) {
        expect(r.w, `${p.id} row y=${y}`).toBe(12);
        expect(r.h.size, `${p.id} row y=${y} heights`).toBe(1);
      }
    }
  });
  it('builds a dashboard from a description', () => {
    const { plan, unmatched } = planFromDescription('revenue by region, monthly trend, top 10 customers by revenue, units by category as a pie, summary', wb, model, answer);
    expect(unmatched).toEqual([]);
    const types = plan!.visuals.map(v => v.type);
    expect(types).toEqual(expect.arrayContaining(['card', 'line', 'narrative', 'pie']));
    expect(plan!.visuals.filter(v => v.type !== 'card' && v.type !== 'narrative').length).toBe(4);
  });
  it('adds a heat map when the description asks for one', () => {
    const { plan } = planFromDescription('revenue by region, heatmap', wb, model, answer);
    const h = plan!.visuals.find(v => v.type === 'heatmap');
    expect(h, 'a heat map').toBeTruthy();
    expect(h!.category.length).toBe(1);
    expect(h!.series).toBeTruthy();
    expect(h!.values.length).toBe(1);
  });
  it('packLayout makes a filter bar and KPI row', () => {
    const mkv = (type: Visual['type']) => ({ id: type + Math.random(), type, category: [], values: [], filters: [], format: {}, layout: { x: 0, y: 0, w: 1, h: 1 } }) as Visual;
    const out = packLayout([mkv('bar'), mkv('slicer'), mkv('card'), mkv('card'), mkv('card'), mkv('table')]);
    expect(out.find(v => v.type === 'slicer')!.layout).toEqual({ x: 0, y: 0, w: 12, h: 2 });
    expect(out.filter(v => v.type === 'card').map(v => v.layout.w)).toEqual([4, 4, 4]);
  });
});

describe('recommended charts never add up identifiers', () => {
  const mk = (g: (string | number | null)[][]) => ({ value: (r: number, c: number) => g[r]?.[c] ?? null, text: (r: number, c: number) => String(g[r]?.[c] ?? ''), isDate: () => false });
  const people = [['Employee Id', 'Employee Name', 'Grade'], [101, 'Radha Gade', 'G4'], [102, 'Amit', 'G3'], [103, 'Radha Gade', 'G4'], [104, 'Sara', 'G4'], [105, 'Amit', 'G3'], [106, 'Leo', 'G2']];
  it('counts rows per grade instead of summing Employee Id', () => {
    expect(suggestSummary(mk(people), { r1: 0, c1: 0, r2: 6, c2: 2 })).toEqual({ by: 2, fn: 'count' });
  });
  it('sums a real measure, not the id', () => {
    const g = [['Emp No', 'Name', 'Dept', 'Salary'], [1, 'A', 'Ops', 50], [2, 'B', 'HR', 40], [3, 'C', 'Ops', 70], [4, 'D', 'HR', 30], [5, 'E', 'Ops', 20]];
    expect(suggestSummary(mk(g), { r1: 0, c1: 0, r2: 5, c2: 3 })).toEqual({ by: 2, value: 3, fn: 'sum' });
  });
  it('treats a running number column as an id even without an id heading', () => {
    const g = [['Serial', 'Name'], [1, 'A'], [2, 'B'], [3, 'C'], [4, 'D'], [5, 'E']];
    expect(suggestSummary(mk(g), { r1: 0, c1: 0, r2: 5, c2: 1 })).toBeNull();
  });
});

import { summaryTitle } from '../sheetChart';
describe('charts built from X and Y fields', () => {
  const g: (string | number | null)[][] = [['Grade', 'Location', 'Ageing'], ['G3', 'Pune', 10], ['G4', 'Mumbai', 30], ['G3', 'Mumbai', 20], ['G2', 'Pune', 5], ['G3', 'Pune', 6]];
  const read = { value: (r: number, c: number) => g[r]?.[c] ?? null, text: (r: number, c: number) => String(g[r]?.[c] ?? ''), isDate: () => false };
  const rg = { r1: 0, c1: 0, r2: 5, c2: 2 };
  it('shows several Y values for each X value', () => {
    const d = summarizeData(read, rg, { by: 0, fn: 'count', extra: [{ value: 2, fn: 'sum' }, { value: 2, fn: 'avg' }] });
    expect(d.categories).toEqual(['G3', 'G4', 'G2']);
    expect(d.series.map(x => x.name)).toEqual(['Count of rows', 'Sum of Ageing', 'Average of Ageing']);
    expect(d.series[1].values).toEqual([36, 30, 5]);
    expect(summaryTitle(read, rg, { by: 0, fn: 'count', extra: [{ value: 2, fn: 'sum' }] })).toBe('Count of rows and Sum of Ageing by Grade');
  });
  it('splits into one series per value of another column', () => {
    const d = summarizeData(read, rg, { by: 0, fn: 'count', split: 1, sort: 'label' });
    expect(d.categories).toEqual(['G2', 'G3', 'G4']);
    expect(d.series.map(x => x.name)).toEqual(['Pune', 'Mumbai']);
    expect(d.series[0].values).toEqual([1, 2, 0]);
    expect(d.series[1].values).toEqual([0, 1, 1]);
    expect(summaryTitle(read, rg, { by: 0, fn: 'count', split: 1 })).toBe('Count of rows by Grade, split by Location');
  });
  it('keeps the sheet order when asked', () => {
    expect(summarizeData(read, rg, { by: 1, fn: 'count', sort: 'none' }).categories).toEqual(['Pune', 'Mumbai']);
  });
});
