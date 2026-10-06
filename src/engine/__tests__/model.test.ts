import { describe, it, expect } from 'vitest';
import { CalcEngine } from '../calc';
import { Model } from '../model';
import { runQuery, runPivot, distinctValues } from '../query';
import { createWorkbook, createTable, addSheet } from '../workbook';
import type { Raw, Workbook, PivotDef } from '../types';
import { dateToSerial } from '../values';

function build() {
  let wb: Workbook = createWorkbook();
  const sales: Raw[][] = [
    ['Date', 'CustID', 'Product', 'Units', 'Revenue'],
    [dateToSerial(2025, 1, 5), 'C1', 'Widget', 10, 100],
    [dateToSerial(2025, 1, 20), 'C2', 'Gadget', 5, 250],
    [dateToSerial(2025, 2, 3), 'C1', 'Gadget', 2, 100],
    [dateToSerial(2025, 3, 9), 'C3', 'Widget', 8, 80],
    [dateToSerial(2025, 3, 15), 'C2', 'Widget', 1, 10],
  ];
  wb.sheets[0] = { ...wb.sheets[0], name: 'Sales', rows: sales, colStyles: { 0: { nf: 'yyyy-mm-dd' } } };
  wb = createTable(wb, wb.sheets[0].id, { r1: 0, c1: 0, r2: 5, c2: 4 }, 'Sales').wb;
  const r = addSheet(wb, 'Customers', [['CustID', 'Region'], ['C1', 'North'], ['C2', 'South'], ['C3', 'North']]);
  wb = createTable(r.wb, r.sheet.id, { r1: 0, c1: 0, r2: 3, c2: 1 }, 'Customers').wb;
  const [S, C] = wb.tables;
  wb = { ...wb, relationships: [{ id: 'r1', fromTable: S.id, fromColumn: 'CustID', toTable: C.id, toColumn: 'CustID', active: true }] };
  wb = { ...wb, measures: [
    { id: 'm1', name: 'Total Revenue', tableId: S.id, formula: 'SUM(Sales[Revenue])' },
    { id: 'm2', name: 'Rev per Unit', tableId: S.id, formula: '[Total Revenue]/SUM(Sales[Units])' },
  ] };
  const eng = new CalcEngine(wb);
  return { wb, model: new Model(wb, eng), S, C };
}

describe('model', () => {
  it('infers column types', () => {
    const { model, S } = build();
    expect(model.dataset(S.id)!.types).toEqual(['date', 'text', 'text', 'number', 'number']);
  });
  it('groups by a column with sum', () => {
    const { model, S } = build();
    const r = runQuery(model, { category: [{ table: S.id, column: 'Product' }], values: [{ table: S.id, column: 'Revenue', agg: 'sum' }], filters: [] });
    expect(r.rows.map(x => [x.keys[0].label, x.values[0]])).toEqual([['Gadget', 350], ['Widget', 190]]);
    expect(r.totals[0]).toBe(540);
  });
  it('groups by a related dimension column', () => {
    const { model, S, C } = build();
    const r = runQuery(model, { category: [{ table: C.id, column: 'Region' }], values: [{ table: S.id, column: 'Units', agg: 'sum' }], filters: [] });
    expect(r.rows.map(x => [x.keys[0].label, x.values[0]])).toEqual([['North', 20], ['South', 6]]);
  });
  it('propagates dimension filters to the fact table', () => {
    const { model, S, C } = build();
    const r = runQuery(model, { category: [], values: [{ table: S.id, column: 'Revenue', agg: 'sum' }], filters: [{ field: { table: C.id, column: 'Region' }, values: ['ssouth'] }] });
    expect(r.totals[0]).toBe(260);
  });
  it('evaluates measures per group and measures referencing measures', () => {
    const { model, C } = build();
    const r = runQuery(model, { category: [{ table: C.id, column: 'Region' }], values: [{ measure: 'm1' }, { measure: 'm2' }], filters: [] });
    expect(r.rows.map(x => [x.keys[0].label, x.values[0]])).toEqual([['North', 280], ['South', 260]]);
    expect(r.rows[0].values[1]).toBe(14);
    expect(r.rows[1].values[1]).toBeCloseTo(260 / 6, 10);
    expect(r.totals[1]).toBeCloseTo(540 / 26, 10);
  });
  it('groups dates by month', () => {
    const { model, S } = build();
    const r = runQuery(model, { category: [{ table: S.id, column: 'Date', dateLevel: 'yearMonth' }], values: [{ table: S.id, column: 'Revenue', agg: 'sum' }], filters: [] });
    expect(r.rows.map(x => [x.keys[0].label, x.values[0]])).toEqual([['Jan 2025', 350], ['Feb 2025', 100], ['Mar 2025', 90]]);
  });
  it('supports series and top N', () => {
    const { model, S } = build();
    const r = runQuery(model, { category: [{ table: S.id, column: 'CustID' }], series: { table: S.id, column: 'Product' }, values: [{ table: S.id, column: 'Units', agg: 'sum' }], filters: [], topN: 2 });
    expect(r.seriesKeys.map(k => k.label)).toEqual(['Gadget', 'Widget']);
    expect(new Set(r.rows.map(x => x.keys[0].label))).toEqual(new Set(['C1', 'C3']));
  });
  it('lists distinct values', () => {
    const { model, C } = build();
    expect(distinctValues(model, { table: C.id, column: 'Region' }).map(k => k.label)).toEqual(['North', 'South']);
  });
  it('builds pivots with subtotals and % of grand total', () => {
    const { model, S, C } = build();
    const def: PivotDef = { id: 'p', name: 'P', tableId: S.id, rows: [{ table: C.id, column: 'Region' }, { table: S.id, column: 'Product' }], cols: [], values: [{ table: S.id, column: 'Revenue', agg: 'sum' }], filters: [], showRowTotals: true, showColTotals: true, showSubtotals: true };
    const p = runPivot(model, def);
    expect(p.rows.map(r => `${r.kind}:${r.keys.map(k => k.label).join('/')}`)).toEqual(['subtotal:North', 'item:North/Gadget', 'item:North/Widget', 'subtotal:South', 'item:South/Gadget', 'item:South/Widget', 'grand:']);
    expect(p.cells.map(r => r[0][0])).toEqual([280, 100, 180, 260, 250, 10, 540]);
    const pct = runPivot(model, { ...def, valueDisplay: 'pctGrand' });
    expect(pct.cells[6][0][0]).toBe(1);
    expect(pct.cells[0][0][0]).toBeCloseTo(280 / 540);
  });
  it('supports DAX-style CALCULATE, ALL, SUMX with RELATED, DIVIDE, COUNTROWS', () => {
    const { model, C } = build();
    const add = (name: string, formula: string) => { const m = { id: name, name, tableId: C.id, formula }; model.wb = { ...model.wb, measures: [...model.wb.measures, m] }; return m; };
    add('Share', 'DIVIDE([Total Revenue], CALCULATE([Total Revenue], ALL(Customers)))');
    add('North Rev', 'CALCULATE([Total Revenue], Customers[Region] = "North")');
    add('Big Orders', 'CALCULATE(COUNTROWS(Sales), Sales[Revenue] >= 100)');
    add('Units x Region', 'SUMX(Sales, Sales[Units] * IF(RELATED(Customers[Region]) = "North", 1, 0))');
    add('Safe', 'DIVIDE(1, 0, -1)');
    const r = runQuery(model, { category: [{ table: C.id, column: 'Region' }], values: ['Share', 'North Rev', 'Big Orders', 'Units x Region'].map(measure => ({ measure })), filters: [] });
    const north = r.rows.find(x => x.keys[0].label === 'North')!, south = r.rows.find(x => x.keys[0].label === 'South')!;
    expect(north.values[0]).toBeCloseTo(280 / 540, 10);
    expect(south.values[0]).toBeCloseTo(260 / 540, 10);
    expect(r.totals[1]).toBe(280);
    expect(south.values[1]).toBe(280); // CALCULATE overrides the Region filter
    expect(r.totals[2]).toBe(3);
    expect(r.totals[3]).toBe(20);
    expect(south.values[3]).toBe(0);
    expect(model.evalMeasure(model.measureByName('Safe')!, [])).toBe(-1);
  });
  it('supports time intelligence (TOTALYTD, PREVIOUSMONTH, DATEADD, SAMEPERIODLASTYEAR)', () => {
    const { model, S } = build();
    const add = (name: string, formula: string) => { model.wb = { ...model.wb, measures: [...model.wb.measures, { id: name, name, tableId: S.id, formula }] }; };
    add('YTD', 'TOTALYTD([Total Revenue], Sales[Date])');
    add('PM', 'CALCULATE([Total Revenue], PREVIOUSMONTH(Sales[Date]))');
    add('Back1', 'CALCULATE([Total Revenue], DATEADD(Sales[Date], -1, "MONTH"))');
    add('LY', 'CALCULATE([Total Revenue], SAMEPERIODLASTYEAR(Sales[Date]))');
    const r = runQuery(model, { category: [{ table: S.id, column: 'Date', dateLevel: 'yearMonth' }], values: ['YTD', 'PM', 'LY'].map(measure => ({ measure })), filters: [] });
    expect(r.rows.map(x => x.values[0])).toEqual([350, 450, 540]);
    expect(r.rows.map(x => x.values[1])).toEqual([0, 350, 100]);
    expect(r.rows.map(x => x.values[2])).toEqual([0, 0, 0]);
    const b = runQuery(model, { category: [{ table: S.id, column: 'Date', dateLevel: 'yearMonth' }], values: [{ measure: 'Back1' }], filters: [] });
    expect(b.rows[2].values[0]).toBe(100);
  });
});
