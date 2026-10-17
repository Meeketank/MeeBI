import { describe, it, expect } from 'vitest';
import { CalcEngine } from '../calc';
import { createWorkbook } from '../workbook';
import type { Raw, Workbook, Value } from '../types';
import { isError } from '../types';
import { goalSeek, solveLinear, solveSmooth } from '../finance/solve';
import { runGoalSeek, runSolver, buildDataTable, parseSeries, scenarioSummary } from '../finance/whatif';
import { dateToSerial } from '../values';
import { scaleFormat, negativeFormat, accountingFormat, scaleOf, excelSafeFormat } from '../finance/formats';
import { formatValue, describeFormat } from '../format';

function wbWith(rows: Raw[][], settings: Partial<Workbook['settings']> = {}): Workbook {
  const wb = createWorkbook();
  wb.settings = { ...wb.settings, dateOrder: 'dmy', ...settings };
  wb.sheets[0] = { ...wb.sheets[0], rows };
  return wb;
}
const v = (e: CalcEngine, a1: string): Value => {
  const m = /^([A-Z]+)(\d+)$/.exec(a1)!;
  const c = m[1].split('').reduce((x, ch) => x * 26 + ch.charCodeAt(0) - 64, 0) - 1;
  return e.getValue(e.wb.sheets[0].id, +m[2] - 1, c);
};
const ev = (rows: Raw[][], f: string, settings: Partial<Workbook['settings']> = {}): Value => {
  const e = new CalcEngine(wbWith(rows, settings));
  const r = e.evaluateFormula(f, e.wb.sheets[0].id, 60, 60);
  const s = r && typeof r === 'object' && 'rows' in r ? r.rows[0][0] : (r as Value);
  return isError(s) ? s.code : s;
};

describe('goal seek', () => {
  it('finds roots of smooth and kinked functions', () => {
    expect(goalSeek(x => x * x, 2, 1).x).toBeCloseTo(Math.SQRT2, 8);
    expect(goalSeek(x => Math.max(0, x - 10) * 3, 30, 0).x).toBeCloseTo(20, 6);
  });
  it('sets a formula cell to a target on a sheet without changing it', () => {
    // price × volume − cost = profit; what price makes profit 5000?
    const wb = wbWith([['Price', 10], ['Volume', 1000], ['Cost', 4000], ['Profit', '=B1*B2-B3']]);
    const e = new CalcEngine(wb);
    const r = runGoalSeek(e, wb, wb.sheets[0].id, 'B4', 5000, 'B1');
    expect(typeof r).toBe('object');
    if (typeof r === 'object') { expect(r.ok).toBe(true); expect(r.value).toBeCloseTo(9, 9); }
    expect(v(e, 'B4')).toBe(6000);   // the workbook is untouched
  });
});

describe('solver', () => {
  it('solves a linear program (product mix)', () => {
    // max 3x + 5y s.t. x ≤ 4, 2y ≤ 12, 3x + 2y ≤ 18 → x=2, y=6, z=36
    const r = solveLinear({ c: [3, 5], maximize: true, A: [[1, 0], [0, 2], [3, 2]], ops: ['<=', '<=', '<='], b: [4, 12, 18] });
    expect(r.status).toBe('optimal');
    expect(r.x).toEqual([2, 6]);
    expect(r.value).toBe(36);
  });
  it('handles >= and = rows and infeasibility', () => {
    const r = solveLinear({ c: [2, 3], maximize: false, A: [[1, 1], [1, -1]], ops: ['>=', '='], b: [10, 2] });
    expect(r.x).toEqual([6, 4]);
    expect(solveLinear({ c: [1], maximize: true, A: [[1], [1]], ops: ['<=', '>='], b: [1, 2] }).status).toBe('infeasible');
    expect(solveLinear({ c: [1], maximize: true, A: [[1]], ops: ['>='], b: [1] }).status).toBe('unbounded');
  });
  it('branches for whole numbers (knapsack)', () => {
    // max 8a + 11b + 6c + 4d, 5a + 7b + 4c + 3d ≤ 14, binary → 21 (b, c, d)
    const r = solveLinear({ c: [8, 11, 6, 4], maximize: true, A: [[5, 7, 4, 3], [1, 0, 0, 0], [0, 1, 0, 0], [0, 0, 1, 0], [0, 0, 0, 1]], ops: ['<=', '<=', '<=', '<=', '<='], b: [14, 1, 1, 1, 1], int: [true, true, true, true] });
    expect(r.value).toBe(21);
  });
  it('solves a smooth nonlinear model', () => {
    // minimise (x-3)² + (y+1)² with x + y ≤ 1  → x = 2.5, y = -1.5
    const r = solveSmooth({ evaluate: ([x, y]) => ({ f: (x - 3) ** 2 + (y + 1) ** 2, g: [x + y - 1] }), ops: ['<='], maximize: false, start: [0, 0], lower: [-Infinity, -Infinity], upper: [Infinity, Infinity] });
    expect(r.status).toBe('optimal');
    expect(r.x[0]).toBeCloseTo(2.5, 3);
    expect(r.x[1]).toBeCloseTo(-1.5, 3);
  });
  it('runs on a sheet: picks simplex for a linear model', () => {
    const wb = wbWith([
      ['', 'Tables', 'Chairs'],
      ['Units', 0, 0],
      ['Profit each', 30, 20],
      ['Wood', 4, 2],
      ['Hours', 2, 2],
      ['Profit', '=SUMPRODUCT(B2:C2,B3:C3)'],
      ['Wood used', '=SUMPRODUCT(B2:C2,B4:C4)', 120],
      ['Hours used', '=SUMPRODUCT(B2:C2,B5:C5)', 80],
    ]);
    const e = new CalcEngine(wb);
    const r = runSolver(e, wb, wb.sheets[0].id, { objective: 'B6', goal: 'max', vars: 'B2:C2', constraints: [{ lhs: 'B7', op: '<=', rhs: 'C7' }, { lhs: 'B8', op: '<=', rhs: 'C8' }, { lhs: 'B2:C2', op: 'int' }], nonNegative: true, method: 'auto' });
    expect(typeof r).toBe('object');
    if (typeof r !== 'object') return;
    expect(r.method).toBe('simplex');
    expect(r.objective).toBe(1000);       // 20 tables, 20 chairs
    expect(r.values.map(x => x.v)).toEqual([20, 20]);
  });
  it('runs on a sheet: nonlinear portfolio with weights summing to 1', () => {
    // minimise variance of two uncorrelated assets (var 0.04 and 0.09) → weights 0.6923 / 0.3077
    const wb = wbWith([['w1', 0.5], ['w2', 0.5], ['Var', '=B1^2*0.04+B2^2*0.09'], ['Sum', '=B1+B2']]);
    const e = new CalcEngine(wb);
    const r = runSolver(e, wb, wb.sheets[0].id, { objective: 'B3', goal: 'min', vars: 'B1:B2', constraints: [{ lhs: 'B4', op: '=', rhs: '1' }], nonNegative: true, method: 'auto' });
    if (typeof r !== 'object') throw new Error(r);
    expect(r.method).toBe('smooth');
    expect(r.values[0].v).toBeCloseTo(0.9 / 1.3, 3);
  });
});

describe('data tables', () => {
  const model: Raw[][] = [
    ['Rate', 0.1],
    ['Growth', 0.02],
    ['Cash flow', 100],
    ['Value', '=B3*(1+B2)/(B1-B2)'],
  ];
  it('fills a two-input table with live results', () => {
    const rows = model.map(r => r.slice());
    rows[6] = ['=B4', 0.01, 0.02, 0.03];
    rows[7] = [0.08];
    rows[8] = [0.1];
    rows[7][1] = '=TABLE(B2, B1)';
    const e = new CalcEngine(wbWith(rows));
    expect(v(e, 'B8')).toBeCloseTo(100 * 1.01 / 0.07, 9);
    expect(v(e, 'D9')).toBeCloseTo(100 * 1.03 / 0.07, 9);
    expect(v(e, 'B4')).toBeCloseTo(1275, 9);    // the model keeps its own inputs
  });
  it('fills one-input tables, by column and by row', () => {
    const rows = model.map(r => r.slice());
    rows[6] = [null, '=B4', '=B3*2'];
    rows[7] = [0.08, '=TABLE(, B1)'];
    rows[8] = [0.12];
    const e = new CalcEngine(wbWith(rows));
    expect(v(e, 'B8')).toBeCloseTo(100 * 1.02 / 0.06, 9);
    expect(v(e, 'B9')).toBeCloseTo(100 * 1.02 / 0.1, 9);
    expect(v(e, 'C9')).toBe(200);
    const rows2 = model.map(r => r.slice());
    rows2[6] = [null, 0.08, 0.12];
    rows2[7] = ['=B4', '=TABLE(B1, )'];
    const e2 = new CalcEngine(wbWith(rows2));
    expect(v(e2, 'C8')).toBeCloseTo(100 * 1.02 / 0.1, 9);
  });
  it('recalculates when the model changes', () => {
    const rows = model.map(r => r.slice());
    rows[6] = ['=B4', 0.02];
    rows[7] = [0.1, '=TABLE(B2, B1)'];
    const wb = wbWith(rows);
    const e = new CalcEngine(wb);
    expect(v(e, 'B8')).toBeCloseTo(1275, 9);
    const sh = wb.sheets[0];
    const next = { ...wb, sheets: [{ ...sh, rows: sh.rows.map((r, i) => (i === 2 ? ['Cash flow', 200] : r)) }] };
    e.update(next);
    expect(v(e, 'B8')).toBeCloseTo(2550, 9);
  });
  it('builds the cells of a table', () => {
    const wb = wbWith(model);
    const cells = buildDataTable(wb, wb.sheets[0].id, { r: 6, c: 0 }, { outputs: ['B4'], rowInput: 'B2', rowValues: [0.01, 0.02], colInput: 'B1', colValues: [0.08, 0.1] });
    expect(Array.isArray(cells) && cells.find(x => x.r === 7 && x.c === 1)?.v).toBe('=TABLE(B2, B1)');
    expect(parseSeries('8% to 12% step 1%')).toEqual([0.08, 0.09, 0.1, 0.11, 0.12]);
    expect(parseSeries('1, 2.5, 4')).toEqual([1, 2.5, 4]);
  });
});

describe('scenarios', () => {
  it('summarises results under each scenario without changing the sheet', () => {
    const wb = wbWith([['Price', 10], ['Units', 100], ['Revenue', '=B1*B2']]);
    const sid = wb.sheets[0].id;
    const e = new CalcEngine(wb);
    const sum = scenarioSummary(e, wb, [
      { id: 'a', name: 'Bear', sheetId: sid, cells: [{ r: 0, c: 1, v: 8 }, { r: 1, c: 1, v: 80 }] },
      { id: 'b', name: 'Bull', sheetId: sid, cells: [{ r: 0, c: 1, v: 12 }, { r: 1, c: 1, v: 150 }] },
    ], [{ sid, r: 2, c: 1 }]);
    expect(sum.headers).toEqual(['', 'Current values', 'Bear', 'Bull']);
    expect(sum.rows[sum.rows.length - 1]).toEqual(['Revenue (B3)', 1000, 640, 1800]);
    expect(v(e, 'B3')).toBe(1000);
  });
});

describe('iterative calculation', () => {
  // interest on average debt, where the closing debt depends on the interest
  const loop: Raw[][] = [
    ['Opening debt', 1000],
    ['Repayment', 100],
    ['Rate', 0.1],
    ['Interest', '=B3*(B1+B5)/2'],
    ['Closing debt', '=B1-B2+B4'],
  ];
  it('shows #CIRC! without iteration', () => {
    const e = new CalcEngine(wbWith(loop));
    expect(isError(v(e, 'B4'))).toBe(true);
  });
  it('settles circular references when iteration is on', () => {
    const e = new CalcEngine(wbWith(loop, { calc: { iterate: true, maxIterations: 100, maxChange: 1e-9 } }));
    // interest = 0.1 × (1000 + 900 + interest) / 2 → 95 / 0.95 = 100
    expect(v(e, 'B4')).toBeCloseTo(100, 6);
    expect(v(e, 'B5')).toBeCloseTo(1000, 6);
    expect(e.lastIterations).toBeGreaterThan(1);
  });
  it('stops at the maximum number of iterations', () => {
    const e = new CalcEngine(wbWith([['=B1+1', '=A1']], { calc: { iterate: true, maxIterations: 10, maxChange: 0.001 } }));
    expect(v(e, 'A1')).toBe(10);
  });
});

describe('fiscal years', () => {
  const d = (y: number, m: number, dd: number) => dateToSerial(y, m, dd);
  it('names the year by the year it ends in', () => {
    expect(ev([[d(2025, 4, 1)]], '=FISCALYEAR(A1, 4)')).toBe(2026);
    expect(ev([[d(2026, 3, 31)]], '=FISCALYEAR(A1, 4)')).toBe(2026);
    expect(ev([[d(2025, 6, 30)]], '=FISCALYEAR(A1, 7)')).toBe(2025);
    expect(ev([[d(2025, 10, 1)]], '=FISCALYEAR(A1, 10)')).toBe(2026);
    expect(ev([[d(2025, 5, 15)]], '=FISCALYEAR(A1)')).toBe(2025);
  });
  it('uses the workbook setting', () => {
    expect(ev([[d(2025, 5, 15)]], '=FISCALYEAR(A1)', { fiscalYearStart: 4 })).toBe(2026);
    expect(ev([[d(2025, 5, 15)]], '=FISCALQUARTER(A1)', { fiscalYearStart: 4 })).toBe(1);
    expect(ev([[d(2026, 2, 1)]], '=FISCALQUARTER(A1)', { fiscalYearStart: 4 })).toBe(4);
    expect(ev([[d(2025, 7, 1)]], '=FISCALMONTH(A1, 7)')).toBe(1);
    expect(ev([[d(2025, 8, 10)]], '=FISCALSTART(A1, 4)')).toBe(d(2025, 4, 1));
    expect(ev([[d(2025, 8, 10)]], '=FISCALEND(A1, 4)')).toBe(d(2026, 3, 31));
    expect(ev([[d(2025, 8, 10)]], '=FISCALEND(A1)')).toBe(d(2025, 12, 31));
  });
});

describe('financial and statistical functions match Excel', () => {
  const cases: [string, number, number][] = [
    ['=XNPV(0.09, {-10000,2750,4250,3250,2750}, {39448,39508,39751,39859,39904})', 2086.647602, 5],
    ['=XIRR({-10000,2750,4250,3250,2750}, {39448,39508,39751,39859,39904})', 0.373362535, 7],
    ['=NPV(10%, -10000, 3000, 4200, 6800)', 1188.443412, 5],
    ['=IRR({-70000,12000,15000,18000,21000,26000})', 0.086630948, 7],
    ['=MIRR({-120000,39000,30000,21000,37000,46000}, 10%, 12%)', 0.126094, 5],
    ['=PMT(8%/12, 10, 10000)', -1037.032089, 5],
    ['=PPMT(10%/12, 1, 2*12, 2000)', -75.62318601, 6],
    ['=IPMT(10%/12, 1, 3*12, 8000)', -66.66666667, 6],
    ['=SLN(30000, 7500, 10)', 2250, 9],
    ['=DB(1000000, 100000, 6, 1, 7)', 186083.3333, 3],
    ['=DDB(2400, 300, 10, 1)', 480, 9],
    ['=SYD(30000, 7500, 10, 1)', 4090.909091, 5],
    ['=VDB(2400, 300, 10*365, 0, 1)', 1.315068493, 7],
    ['=PRICE(DATE(2008,2,15), DATE(2017,11,15), 5.75%, 6.5%, 100, 2, 0)', 94.63436162, 6],
    ['=YIELD(DATE(2008,2,15), DATE(2016,11,15), 5.75%, 95.04287, 100, 2, 0)', 0.065, 6],
    ['=RATE(4*12, -200, 8000)', 0.007701472, 8],
    ['=NPER(1%, -100, -1000, 10000, 1)', 59.67386567, 6],
    ['=EFFECT(5.25%, 4)', 0.053542667, 8],
    ['=CUMIPMT(9%/12, 30*12, 125000, 13, 24, 0)', -11135.23213, 4],
    ['=CORREL({3,2,4,5,6}, {9,7,12,15,17})', 0.997054486, 8],
    ['=COVARIANCE.S({2,4,8}, {5,11,12})', 9.666666667, 8],
    ['=PERCENTILE.EXC({1,2,3,6,6,6,7,8,9}, 0.25)', 2.5, 9],
    ['=QUARTILE({1,2,4,7,8,9,10,12}, 1)', 3.5, 9],
    ['=NORM.DIST(42, 40, 1.5, TRUE)', 0.90878878, 8],
    ['=NORM.DIST(42, 40, 1.5, FALSE)', 0.10934005, 7],
    ['=T.DIST(60, 1, TRUE)', 0.99469533, 7],
    ['=T.DIST(8, 3, FALSE)', 0.00073691, 7],
    ['=FORECAST.LINEAR(30, {6,7,9,15,21}, {20,28,31,38,40})', 10.60725308, 7],
  ];
  for (const [f, want, dp] of cases) it(f, () => { expect(ev([], f)).toBeCloseTo(want, dp); });
  it('FORECAST.ETS follows a trend', () => {
    const rows: Raw[][] = Array.from({ length: 12 }, (_, i) => [i + 1, 100 + 10 * i]);
    expect(ev(rows, '=FORECAST.ETS(13, B1:B12, A1:A12, 1)') as number).toBeCloseTo(220, 0);
  });
  it('dynamic arrays, lookups, text and lambdas exist', () => {
    for (const f of ['=SUM(FILTER({1,2,3},{1,0,1}))', '=ROWS(UNIQUE({1;1;2}))', '=INDEX(SORT({3;1;2}),1)', '=INDEX(SORTBY({"a";"b"},{2;1}),1)', '=SUM(SEQUENCE(4))', '=ROWS(RANDARRAY(3))',
      '=XLOOKUP(2,{1,2,3},{"a","b","c"})', '=XMATCH(3,{1,2,3})', '=MATCH(2,{1,2,3},0)', '=INDEX(TEXTSPLIT("a,b",","),2)', '=TEXTJOIN("-",TRUE,"a","b")', '=TEXTBEFORE("a-b","-")', '=TEXTAFTER("a-b","-")', '=CONCAT("a","b")',
      '=LAMBDA(x,x*2)(3)', '=SUM(MAP({1,2},LAMBDA(x,x*2)))', '=REDUCE(0,{1,2,3},LAMBDA(a,b,a+b))', '=INDEX(SCAN(0,{1,2,3},LAMBDA(a,b,a+b)),3)', '=SUM(MAKEARRAY(2,2,LAMBDA(r,c,r*c)))', '=SUM(BYROW({1,2;3,4},LAMBDA(r,SUM(r))))', '=SUM(BYCOL({1,2;3,4},LAMBDA(c,SUM(c))))'])
      expect(isError(ev([], f) as Value) || ev([], f) === '#NAME?' || ev([], f) === '#VALUE!').toBe(false);
  });
});


describe('financial number formats', () => {
  const show = (v: number, f: string) => formatValue(v, f).text;
  it('shows negatives in brackets, in red, and zero as a dash', () => {
    const f = negativeFormat('#,##0.00', 'parens', true);
    expect(show(-1234, f)).toBe('(1,234.00)');
    expect(show(1234, f).trim()).toBe('1,234.00');
    expect(show(0, f).trim()).toBe('-');
    const red = negativeFormat('#,##0.00', 'redParens');
    expect(formatValue(-5, red).color).toBeTruthy();
    expect(show(-5, red)).toBe('(5.00)');
    expect(show(-1234, accountingFormat(2)).trim()).toBe('(1,234.00)');
    expect(show(0, accountingFormat(2)).trim()).toBe('-');
  });
  it('scales to thousands, millions, lakhs and crores without changing the number', () => {
    expect(show(1234567, scaleFormat('#,##0.00', 'K'))).toBe('1,234.57K');
    expect(show(1234567, scaleFormat('#,##0.0', 'M'))).toBe('1.2M');
    expect(show(-2500000, scaleFormat(negativeFormat('#,##0.0', 'parens'), 'M')).trim()).toBe('(2.5M)');
    expect(show(1234567, scaleFormat('#,##0.00', 'L'))).toBe('12.35 L');
    expect(show(123456789, scaleFormat('#,##0.00', 'Cr'))).toBe('12.35 Cr');
    // switching back to units and between units does not stack
    const m = scaleFormat(scaleFormat('#,##0.00', 'K'), 'M');
    expect(show(1234567, m)).toBe('1.23M');
    expect(scaleOf(m)).toBe('M');
    expect(scaleFormat(m, 'units')).toBe('#,##0.00');
    expect(scaleFormat(scaleFormat('#,##0.00', 'L'), 'units')).toBe('#,##0.00');
    expect(describeFormat(scaleFormat('#,##0.00', 'L'))).toContain('lakhs');
    expect(excelSafeFormat(scaleFormat('#,##0.00', 'Cr'))).toBe('#,##0.00');
  });
});
