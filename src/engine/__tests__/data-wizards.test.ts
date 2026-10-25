import { describe, it, expect } from 'vitest';
import { CalcEngine } from '../calc';
import { createWorkbook } from '../workbook';
import type { Raw, Workbook } from '../types';
import { applySubtotals, removeSubtotals, SUBTOTAL_FNS } from '../subtotals';
import { consolidate, parseReference } from '../consolidate';
import { planForecast, timelineStep, defaultForecastEnd, stepAfter } from '../forecastSheet';
import { outlineDepth, outlineGroups, showLevel } from '../outline';
import { dateToSerial } from '../values';
import { registry } from '../formula/functions';

const SALES: Raw[][] = [
  ['Region', 'Rep', 'Amount', 'Units'],
  ['East', 'Ann', 100, 1],
  ['East', 'Bob', 200, 2],
  ['West', 'Cy', 50, 3],
  ['West', 'Di', 25, 4],
  ['West', 'Ed', 25, 5],
  ['North', 'Fay', 10, 6],
];

function book(rows: Raw[][] = SALES): { wb: Workbook; sid: string } {
  const wb = createWorkbook('t');
  wb.sheets[0] = { ...wb.sheets[0], rows: rows.map(r => r.slice()) };
  return { wb, sid: wb.sheets[0].id };
}
const range = { r1: 0, c1: 0, r2: 6, c2: 3 };
const valueOf = (wb: Workbook, sid: string) => { const e = new CalcEngine(wb); return (r: number, c: number) => e.getValue(sid, r, c); };

describe('Subtotal', () => {
  it('inserts SUBTOTAL(9) rows after each group and a grand total, with outline levels 1-3', () => {
    const { wb, sid } = book();
    const res = applySubtotals(wb, sid, range, { groupBy: 0, fn: 'sum', cols: [2], replace: true, pageBreaks: false, summaryBelow: true }, valueOf(wb, sid));
    const sh = res.wb.sheets[0];
    expect(res.groups).toBe(3);
    expect(sh.rows.map(r => r[0])).toEqual(['Region', 'East', 'East', 'East Total', 'West', 'West', 'West', 'West Total', 'North', 'North Total', 'Grand Total']);
    expect(sh.rows[3][2]).toBe('=SUBTOTAL(9,C2:C3)');
    expect(sh.rows[7][2]).toBe('=SUBTOTAL(9,C5:C7)');
    expect(sh.rows[10][2]).toBe('=SUBTOTAL(9,C2:C10)');
    expect(sh.rows[3][3]).toBeUndefined();
    const e = new CalcEngine(res.wb);
    expect(e.getValue(sid, 3, 2)).toBe(300);
    expect(e.getValue(sid, 7, 2)).toBe(100);
    // the grand total skips the subtotal rows inside its range
    expect(e.getValue(sid, 10, 2)).toBe(410);
    expect(sh.rowLevels).toEqual({ 1: 2, 2: 2, 3: 1, 4: 2, 5: 2, 6: 2, 7: 1, 8: 2, 9: 1 });
    expect(outlineDepth(sh, 'rows')).toBe(2);
    // level button 2 shows the subtotals only, level 1 just the grand total
    const l2 = showLevel(sh, 'rows', 2);
    expect(Object.keys(l2.hiddenRows).map(Number).sort((a, b) => a - b)).toEqual([1, 2, 4, 5, 6, 8]);
    const l1 = showLevel(sh, 'rows', 1);
    expect(Object.keys(l1.hiddenRows).length).toBe(9);
    expect(sh.styles['3:0']?.b).toBe(true);
    expect(res.range).toEqual({ r1: 0, c1: 0, r2: 10, c2: 3 });
  });

  it('uses the chosen function, several columns and a page break per group', () => {
    const { wb, sid } = book();
    const res = applySubtotals(wb, sid, range, { groupBy: 0, fn: 'average', cols: [2, 3], replace: true, pageBreaks: true, summaryBelow: true }, valueOf(wb, sid));
    const sh = res.wb.sheets[0];
    expect(sh.rows[3]).toEqual(['East Average', null, '=SUBTOTAL(1,C2:C3)', '=SUBTOTAL(1,D2:D3)']);
    expect(sh.rows[10][0]).toBe('Grand Average');
    expect(new CalcEngine(res.wb).getValue(sid, 10, 3)).toBe(3.5);
    expect(sh.pageSetup?.rowBreaks).toEqual([4, 8]);
    expect(SUBTOTAL_FNS.count.code).toBe(3);
  });

  it('puts summaries above the data when asked', () => {
    const { wb, sid } = book();
    const res = applySubtotals(wb, sid, range, { groupBy: 0, fn: 'sum', cols: [2], replace: true, pageBreaks: false, summaryBelow: false }, valueOf(wb, sid));
    const sh = res.wb.sheets[0];
    expect(sh.rows.map(r => r[0])).toEqual(['Region', 'Grand Total', 'East Total', 'East', 'East', 'West Total', 'West', 'West', 'West', 'North Total', 'North']);
    expect(sh.rows[1][2]).toBe('=SUBTOTAL(9,C3:C11)');
    expect(sh.rows[2][2]).toBe('=SUBTOTAL(9,C4:C5)');
    const e = new CalcEngine(res.wb);
    expect(e.getValue(sid, 1, 2)).toBe(410);
    expect(e.getValue(sid, 5, 2)).toBe(100);
  });

  it('replaces existing subtotals, or nests new ones inside them', () => {
    const { wb, sid } = book();
    const v = valueOf(wb, sid);
    const once = applySubtotals(wb, sid, range, { groupBy: 0, fn: 'sum', cols: [2], replace: true, pageBreaks: false, summaryBelow: true }, v);
    const again = applySubtotals(once.wb, sid, once.range, { groupBy: 0, fn: 'max', cols: [2], replace: true, pageBreaks: false, summaryBelow: true }, valueOf(once.wb, sid));
    const sh = again.wb.sheets[0];
    expect(sh.rows.length).toBe(11);
    expect(sh.rows[3]).toEqual(['East Max', null, '=SUBTOTAL(4,C2:C3)']);
    expect(sh.rows[10][0]).toBe('Grand Max');
    expect(sh.rowLevels).toEqual(once.wb.sheets[0].rowLevels);
    // nested: subtotals by Rep inside the Region ones (the existing rows stay)
    const nested = applySubtotals(once.wb, sid, once.range, { groupBy: 1, fn: 'count', cols: [2], replace: false, pageBreaks: false, summaryBelow: true }, valueOf(once.wb, sid));
    const ns = nested.wb.sheets[0];
    expect(ns.rows.map(r => r[1])).toEqual(['Rep', 'Ann', 'Ann Count', 'Bob', 'Bob Count', null, 'Cy', 'Cy Count', 'Di', 'Di Count', 'Ed', 'Ed Count', null, 'Fay', 'Fay Count', null, null]);
    expect(new CalcEngine(nested.wb).getValue(sid, 5, 2)).toBe(300);
    expect(outlineDepth(ns, 'rows')).toBe(3);
    expect(ns.rowLevels?.[1]).toBe(3);
    expect(ns.rowLevels?.[2]).toBe(2);
    expect(ns.rowLevels?.[5]).toBe(1);
    expect(ns.rowLevels?.[15]).toBe(1);
    expect(ns.rowLevels?.[16]).toBeUndefined();
  });

  it('Remove All takes the subtotal rows, outline and page breaks out again', () => {
    const { wb, sid } = book();
    const once = applySubtotals(wb, sid, range, { groupBy: 0, fn: 'sum', cols: [2], replace: true, pageBreaks: true, summaryBelow: true }, valueOf(wb, sid));
    const collapsed = { ...once.wb, sheets: [showLevel(once.wb.sheets[0], 'rows', 2)] };
    const back = removeSubtotals(collapsed, sid, once.range);
    const sh = back.wb.sheets[0];
    expect(back.removed).toBe(4);
    expect(sh.rows).toEqual(SALES);
    expect(sh.rowLevels).toBeUndefined();
    expect(Object.keys(sh.hiddenRows)).toEqual([]);
    expect(sh.pageSetup?.rowBreaks).toBeUndefined();
    expect(outlineGroups(sh, 'rows')).toEqual([]);
    expect(back.range).toEqual(range);
  });

  it('moves formulas below the data down with it (ranges ending at the data do not grow, like Excel)', () => {
    const rows = SALES.map(r => r.slice());
    rows[8] = ['Sum', null, '=SUM(C2:C7)'];
    const { wb, sid } = book(rows);
    const res = applySubtotals(wb, sid, range, { groupBy: 0, fn: 'sum', cols: [2], replace: true, pageBreaks: false, summaryBelow: true }, valueOf(wb, sid));
    const sh = res.wb.sheets[0];
    expect(sh.rows[12]).toEqual(['Sum', null, '=SUM(C2:C9)']);
  });

  it('refuses without a column to total', () => {
    const { wb, sid } = book();
    expect(() => applySubtotals(wb, sid, range, { groupBy: 0, fn: 'sum', cols: [0], replace: true, pageBreaks: false, summaryBelow: true }, valueOf(wb, sid))).toThrow(/column/);
  });
});

describe('SUBTOTAL formula', () => {
  it('leaves out cells that hold a SUBTOTAL themselves', () => {
    const { wb, sid } = book([[1], [2], ['=SUBTOTAL(9,A1:A2)'], [4], ['=SUBTOTAL(9,A1:A4)'], ['=SUM(A1:A4)']]);
    const e = new CalcEngine(wb);
    expect(e.getValue(sid, 2, 0)).toBe(3);
    expect(e.getValue(sid, 4, 0)).toBe(7);
    expect(e.getValue(sid, 5, 0)).toBe(10);
  });
});

describe('Consolidate', () => {
  const north = [['', 'Q1', 'Q2'], ['Apples', 10, 20], ['Pears', 5, 5]];
  const south = [['', 'Q2', 'Q3'], ['Pears', 1, 2], ['Plums', 7, 8], ['apples', 1, null]];
  it('matches rows and columns by label', () => {
    const out = consolidate([north, south], { fn: 'sum', topRow: true, leftCol: true });
    expect(out).toEqual([
      [null, 'Q1', 'Q2', 'Q3'],
      ['Apples', 10, 21, null],
      ['Pears', 5, 6, 2],
      ['Plums', null, 7, 8],
    ]);
  });
  it('combines by position without labels, with any function', () => {
    const a = [[1, 2], [3, 4]], b = [[10, 20], [30, 40], [50, 60]];
    expect(consolidate([a, b], { fn: 'sum', topRow: false, leftCol: false })).toEqual([[11, 22], [33, 44], [50, 60]]);
    expect(consolidate([a, b], { fn: 'average', topRow: false, leftCol: false })[0]).toEqual([5.5, 11]);
    expect(consolidate([a, b], { fn: 'max', topRow: false, leftCol: false })[2]).toEqual([50, 60]);
    expect(consolidate([a, b], { fn: 'count', topRow: false, leftCol: false })[0]).toEqual([2, 2]);
    expect(consolidate([[['x', 1]], [['y', 2]]], { fn: 'countNums', topRow: false, leftCol: false })).toEqual([[0, 2]]);
    expect(consolidate([a, b], { fn: 'product', topRow: false, leftCol: false })[1]).toEqual([90, 160]);
  });
  it('matches columns by the top row only', () => {
    const out = consolidate([[['A', 'B'], [1, 2]], [['B', 'C'], [3, 4]]], { fn: 'sum', topRow: true, leftCol: false });
    expect(out).toEqual([['A', 'B', 'C'], [1, 5, 4]]);
  });
  it('reads references with sheet names', () => {
    expect(parseReference("'Sales 2024'!$A$1:$C$9")).toEqual({ sheet: 'Sales 2024', range: { r1: 0, c1: 0, r2: 8, c2: 2 } });
    expect(parseReference('B2:C3')).toEqual({ sheet: undefined, range: { r1: 1, c1: 1, r2: 2, c2: 2 } });
    expect(parseReference("'It''s'!A1")?.sheet).toBe("It's");
    expect(parseReference('nope!!')).toBeNull();
  });
});

describe('Forecast Sheet', () => {
  const months = Array.from({ length: 24 }, (_, i) => dateToSerial(2023, 1 + i, 1));
  const sales = months.map((_, i) => 100 + i * 5 + (i % 12 < 6 ? 10 : -10));

  it('recognises day, month and month-end steps', () => {
    expect(timelineStep([1, 2, 3, 5], false)).toEqual({ step: { kind: 'days', size: 1 }, regular: true });
    expect(timelineStep(months, true)).toEqual({ step: { kind: 'months', size: 1, monthEnd: false }, regular: true });
    const ends = [dateToSerial(2024, 2, 0), dateToSerial(2024, 3, 0), dateToSerial(2024, 4, 0)];
    expect(timelineStep(ends, true).step).toEqual({ kind: 'months', size: 1, monthEnd: true });
    expect(stepAfter(ends[2], { kind: 'months', size: 1, monthEnd: true }, 1)).toBe(dateToSerial(2024, 5, 0));
    expect(stepAfter(dateToSerial(2024, 1, 31), { kind: 'months', size: 1, monthEnd: false }, 1)).toBe(dateToSerial(2024, 2, 29));
    expect(timelineStep([1, 2, 4.5], false).regular).toBe(false);
    expect(defaultForecastEnd(months, true)).toBe(dateToSerial(2025, 8, 1));
  });

  it('builds the Excel table with FORECAST.ETS formulas that calculate', () => {
    expect(registry.has('FORECAST.ETS')).toBe(true);
    const plan = planForecast({ timeline: months, values: sales, timeHeader: 'Month', valueHeader: 'Sales', end: dateToSerial(2025, 6, 1), isDate: true, hasEts: true });
    expect(plan.method).toBe('ets');
    expect(plan.history).toBe(24);
    expect(plan.future).toBe(6);
    expect(plan.rows[0]).toEqual(['Month', 'Sales', 'Forecast(Sales)', 'Lower Confidence Bound(Sales)', 'Upper Confidence Bound(Sales)']);
    expect(plan.rows[24]).toEqual([months[23], sales[23], '=B25', '=B25', '=B25']);
    expect(plan.rows[25][0]).toBe(dateToSerial(2025, 1, 1));
    expect(plan.rows[25][2]).toBe('=FORECAST.ETS(A26,$B$2:$B$25,$A$2:$A$25,1,1)');
    expect(plan.rows[25][3]).toBe('=C26-FORECAST.ETS.CONFINT(A26,$B$2:$B$25,$A$2:$A$25,0.95,1,1)');
    const { wb, sid } = book(plan.rows);
    const e = new CalcEngine(wb);
    for (let r = 25; r <= 30; r++) {
      const f = e.getValue(sid, r, 2), lo = e.getValue(sid, r, 3), hi = e.getValue(sid, r, 4);
      expect(typeof f).toBe('number');
      expect(lo as number).toBeLessThan(f as number);
      expect(hi as number).toBeGreaterThan(f as number);
    }
    // a trend upwards keeps going up
    expect(e.getValue(sid, 30, 2) as number).toBeGreaterThan(150);
  });

  it('falls back to a straight line with prediction bounds', () => {
    const t = [1, 2, 3, 4, 5, 6], v = [10, 12, 14, 16, 18, 21];
    const plan = planForecast({ timeline: t, values: v, end: 8, hasEts: false });
    expect(plan.method).toBe('linear');
    expect(plan.rows.length).toBe(9);
    expect(plan.rows[7][2]).toBe('=FORECAST.LINEAR(A8,$B$2:$B$7,$A$2:$A$7)');
    const { wb, sid } = book(plan.rows);
    const e = new CalcEngine(wb);
    const f = e.getValue(sid, 7, 2) as number, lo = e.getValue(sid, 7, 3) as number, hi = e.getValue(sid, 7, 4) as number;
    expect(f).toBeCloseTo(22.6666667, 6);
    expect(hi - f).toBeCloseTo(f - lo, 9);
    expect(hi - f).toBeGreaterThan(0);
    expect(hi - f).toBeLessThan(3);
    // an irregular timeline also uses the straight line
    expect(planForecast({ timeline: [1, 2, 3.7, 5], values: [1, 2, 3, 4], end: 7, hasEts: true }).method).toBe('linear');
  });

  it('works out monthly dates with FORECAST.ETS', () => {
    const plan = planForecast({ timeline: months, values: sales, end: dateToSerial(2025, 2, 1), isDate: true, hasEts: true });
    const { wb: w2, sid } = book(plan.rows);
    const v = new CalcEngine(w2).getValue(sid, 25, 2);
    expect(typeof v).toBe('number');
  });

  it('says what is wrong with the input', () => {
    expect(() => planForecast({ timeline: [1, 2], values: [1, 2], end: 5, hasEts: true })).toThrow(/three/);
    expect(() => planForecast({ timeline: [1, 2, 3], values: [1, 2, 3], end: 3, hasEts: true })).toThrow(/after/);
    expect(() => planForecast({ timeline: [1, 1, 2, 3], values: [1, 2, 3, 4], end: 5, hasEts: true })).toThrow(/twice/);
  });
});
