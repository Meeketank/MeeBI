import { describe, it, expect } from 'vitest';
import { CalcEngine } from '../calc';
import { Model } from '../model';
import { createWorkbook, createTable, addSheet } from '../workbook';
import { daxToFormula } from '../dax';
import type { Raw, Workbook, VisualFilter } from '../types';
import { dateToSerial } from '../values';

const D = (m: number, d: number) => dateToSerial(2025, m, d);

function build() {
  let wb: Workbook = createWorkbook();
  const sales: Raw[][] = [
    ['Date', 'ShipDate', 'CustID', 'Product', 'Units', 'Revenue'],
    [D(1, 5), D(2, 1), 'C1', 'Widget', 10, 100],
    [D(1, 20), D(1, 25), 'C2', 'Gadget', 5, 250],
    [D(2, 3), D(2, 5), 'C1', 'Gadget', 2, 100],
    [D(3, 9), D(3, 10), 'C3', 'Widget', 8, 80],
    [D(3, 15), D(3, 18), 'C2', 'Widget', 1, 10],
  ];
  wb.sheets[0] = { ...wb.sheets[0], name: 'Sales', rows: sales, colStyles: { 0: { nf: 'dd-mm-yyyy' }, 1: { nf: 'dd-mm-yyyy' } } };
  wb = createTable(wb, wb.sheets[0].id, { r1: 0, c1: 0, r2: 5, c2: 5 }, 'Sales').wb;
  let r = addSheet(wb, 'Customers', [['CustID', 'Region'], ['C1', 'North'], ['C2', 'South'], ['C3', 'North']]);
  wb = createTable(r.wb, r.sheet.id, { r1: 0, c1: 0, r2: 3, c2: 1 }, 'Customers').wb;
  const months = ['Jan', 'Feb', 'Mar'];
  const dates: Raw[][] = [['Date', 'Month']];
  for (let d = D(1, 1); d <= D(3, 31); d++) dates.push([d, months[d < D(2, 1) ? 0 : d < D(3, 1) ? 1 : 2]]);
  r = addSheet(wb, 'Dates', dates);
  r = { ...r, wb: { ...r.wb, sheets: r.wb.sheets.map(s => (s.id === r.sheet.id ? { ...s, colStyles: { 0: { nf: 'dd-mm-yyyy' } } } : s)) } };
  wb = createTable(r.wb, r.sheet.id, { r1: 0, c1: 0, r2: dates.length - 1, c2: 1 }, 'Dates').wb;
  const [S, C, T] = wb.tables;
  wb = {
    ...wb,
    relationships: [
      { id: 'r1', fromTable: S.id, fromColumn: 'CustID', toTable: C.id, toColumn: 'CustID', active: true },
      { id: 'r2', fromTable: S.id, fromColumn: 'Date', toTable: T.id, toColumn: 'Date', active: true },
      { id: 'r3', fromTable: S.id, fromColumn: 'ShipDate', toTable: T.id, toColumn: 'Date', active: false },
    ],
    measures: [{ id: 'm1', name: 'Total Revenue', tableId: S.id, formula: 'SUM(Sales[Revenue])' }],
  };
  const model = new Model(wb, new CalcEngine(wb));
  const f = (table: string, column: string, values: string[]): VisualFilter => ({ field: { table, column }, values });
  return { model, S, C, T, f, ev: (formula: string, filters: VisualFilter[] = []) => model.evalMeasure(formula, filters) };
}

describe('DAX in measures', () => {
  it('turns VAR / RETURN into LET and strips comments', () => {
    expect(daxToFormula('VAR a = 1\nVAR b = a + 1\nRETURN a * b')).toBe('LET(a, 1, b, a + 1, a * b)');
    const { ev } = build();
    expect(ev('VAR t = SUM(Sales[Revenue])\nVAR u = SUM(Sales[Units])\nRETURN DIVIDE(t, u)')).toBeCloseTo(540 / 26, 10);
    expect(ev('/* total */ SUM(Sales[Revenue]) // all rows\n-- note')).toBe(540);
    expect(ev('CALCULATE(VAR x = 2 RETURN SUM(Sales[Units]) * x, Sales[Product] = "Gadget")')).toBe(14);
    expect(ev("SUM('Sales'[Revenue])")).toBe(540);
  });

  it('supports && || and IN as CALCULATE filters', () => {
    const { ev } = build();
    expect(ev('CALCULATE(SUM(Sales[Revenue]), Sales[Product] = "Widget" && Sales[Units] > 5)')).toBe(180);
    expect(ev('CALCULATE(SUM(Sales[Revenue]), Sales[Units] = 1 || Sales[Units] = 2)')).toBe(110);
    expect(ev('CALCULATE(SUM(Sales[Revenue]), Sales[CustID] IN {"C1", "C3"})')).toBe(280);
    expect(ev('CALCULATE(SUM(Sales[Revenue]), NOT(Sales[Product] = "Widget"))')).toBe(350);
  });

  it('FILTER works as a table and as a CALCULATE filter', () => {
    const { ev } = build();
    expect(ev('CALCULATE(SUM(Sales[Revenue]), FILTER(Sales, Sales[Units] * 10 >= Sales[Revenue]))')).toBe(190);
    expect(ev('COUNTROWS(FILTER(Customers, Customers[Region] = "North"))')).toBe(2);
    expect(ev('SUMX(FILTER(Sales, RELATED(Customers[Region]) = "North"), Sales[Units])')).toBe(20);
    expect(ev('CALCULATE([Total Revenue], FILTER(ALL(Customers[Region]), Customers[Region] = "South"))')).toBe(260);
  });

  it('ALL removes filters from related tables too, ALLEXCEPT keeps the listed columns', () => {
    const { ev, f, C, S } = build();
    const north = [f(C.id, 'Region', ['snorth'])];
    expect(ev('DIVIDE(SUM(Sales[Revenue]), CALCULATE(SUM(Sales[Revenue]), ALL(Sales)))', north)).toBeCloseTo(280 / 540, 10);
    expect(ev('CALCULATE(SUM(Sales[Revenue]), ALLEXCEPT(Sales, Customers[Region]))', [...north, f(S.id, 'Product', ['swidget'])])).toBe(280);
    expect(ev('CALCULATE(SUM(Sales[Revenue]), REMOVEFILTERS(Customers[Region]))', north)).toBe(540);
  });

  it('measures inside iterators see the current row (context transition)', () => {
    const { ev } = build();
    expect(ev('MAXX(Customers, [Total Revenue])')).toBe(260);
    expect(ev('SUMX(Customers, IF([Total Revenue] > 150, 1, 0))')).toBe(2);
    expect(ev('AVERAGEX(VALUES(Sales[Product]), CALCULATE(SUM(Sales[Units])))')).toBe(13);
    expect(ev('MAXX(Customers, COUNTROWS(RELATEDTABLE(Sales)))')).toBe(2);
    expect(ev('COUNTROWS(RELATEDTABLE(Sales))')).toBe(5);
  });

  it('RANKX ranks in the current context', () => {
    const { ev, f, C } = build();
    expect(ev('RANKX(ALL(Customers), [Total Revenue])', [f(C.id, 'CustID', ['sc2'])])).toBe(1);
    expect(ev('RANKX(ALL(Customers), [Total Revenue])', [f(C.id, 'CustID', ['sc1'])])).toBe(2);
    expect(ev('RANKX(ALL(Customers[CustID]), [Total Revenue])', [f(C.id, 'CustID', ['sc3'])])).toBe(3);
    expect(ev('RANKX(ALL(Customers[CustID]), [Total Revenue], , ASC)', [f(C.id, 'CustID', ['sc3'])])).toBe(1);
    expect(ev('RANKX(ALL(Sales), Sales[Revenue], 100, , DENSE)')).toBe(2);
    expect(ev('RANKX(ALL(Sales), Sales[Revenue], 80)')).toBe(4);
  });

  it('VALUES, DISTINCT, CONCATENATEX, TOPN, SUMMARIZE and ADDCOLUMNS', () => {
    const { ev, f, C } = build();
    expect(ev('COUNTROWS(VALUES(Sales[Product]))')).toBe(2);
    expect(ev('COUNTROWS(DISTINCT(Sales[CustID]))', [f(C.id, 'Region', ['snorth'])])).toBe(2);
    expect(ev('CONCATENATEX(VALUES(Sales[Product]), Sales[Product], ", ")')).toBe('Widget, Gadget');
    expect(ev('CONCATENATEX(VALUES(Sales[Product]), Sales[Product], ", ", Sales[Product], ASC)')).toBe('Gadget, Widget');
    expect(ev('SUMX(TOPN(2, Sales, Sales[Revenue]), Sales[Revenue])')).toBe(450);
    expect(ev('MAXX(SUMMARIZE(Sales, Sales[Product], "Rev", SUM(Sales[Revenue])), [Rev])')).toBe(350);
    expect(ev('MAXX(ADDCOLUMNS(VALUES(Customers[Region]), "R", [Total Revenue]), [R])')).toBe(280);
    expect(ev('MINX(SUMMARIZE(Sales, Customers[Region], "Units", SUM(Sales[Units])), [Units])')).toBe(6);
    expect(ev('COUNTROWS(GENERATESERIES(0, 1, 0.1))')).toBe(11);
    expect(ev('SUMX(Sales, COUNTROWS(FILTER(Sales, Sales[Revenue] > EARLIER(Sales[Revenue]))))')).toBe(9);
  });

  it('TREATAS, USERELATIONSHIP and CROSSFILTER', () => {
    const { ev, f, T, S } = build();
    expect(ev('CALCULATE(SUM(Sales[Revenue]), TREATAS({"C1"}, Sales[CustID]))')).toBe(200);
    const jan = [f(T.id, 'Month', ['sjan'])];
    expect(ev('SUM(Sales[Revenue])', jan)).toBe(350);
    expect(ev('CALCULATE(SUM(Sales[Revenue]), USERELATIONSHIP(Sales[ShipDate], Dates[Date]))', jan)).toBe(250);
    const gadget = [f(S.id, 'Product', ['sgadget'])];
    expect(ev('COUNTROWS(Customers)', gadget)).toBe(3);
    expect(ev('CALCULATE(COUNTROWS(Customers), CROSSFILTER(Sales[CustID], Customers[CustID], BOTH))', gadget)).toBe(2);
    expect(ev('CALCULATE(SUM(Sales[Revenue]), CROSSFILTER(Sales[CustID], Customers[CustID], NONE))', [f(T.id, 'Month', ['sfeb'])])).toBe(100);
  });

  it('time intelligence: DATESBETWEEN, DATESINPERIOD and date picks', () => {
    const { ev, f, S } = build();
    expect(ev('CALCULATE(SUM(Sales[Revenue]), DATESBETWEEN(Sales[Date], DATE(2025,1,10), DATE(2025,2,28)))')).toBe(350);
    expect(ev('CALCULATE(SUM(Sales[Revenue]), DATESINPERIOD(Sales[Date], DATE(2025,3,31), -2, MONTH))')).toBe(190);
    expect(ev('LASTDATE(Sales[Date])', [f(S.id, 'Product', ['sgadget'])])).toBe(D(2, 3));
    expect(ev('ENDOFMONTH(Sales[Date])', [f(S.id, 'Product', ['sgadget'])])).toBe(D(2, 28));
    expect(ev('CALCULATE(SUM(Sales[Revenue]), LASTDATE(Sales[Date]))')).toBe(10);
    expect(ev('TOTALYTD(SUM(Sales[Revenue]), Sales[Date])', [{ field: { table: S.id, column: 'Date', dateLevel: 'yearMonth' }, values: ['ym2025-2'] }])).toBe(450);
  });

  it('information functions and helpers', () => {
    const { ev, f, C } = build();
    expect(ev('ISFILTERED(Customers[Region])', [f(C.id, 'Region', ['snorth'])])).toBe(true);
    expect(ev('ISFILTERED(Customers[Region])')).toBe(false);
    expect(ev('ISCROSSFILTERED(Sales)', [f(C.id, 'Region', ['snorth'])])).toBe(true);
    expect(ev('HASONEFILTER(Customers[Region])', [f(C.id, 'Region', ['snorth'])])).toBe(true);
    expect(ev('COALESCE(BLANK(), 5)')).toBe(5);
    expect(ev('SWITCH(TRUE(), SUM(Sales[Units]) > 100, "big", "small")')).toBe('small');
  });
});

import { QUICK_MEASURES, measureFromEnglish, whatIfParts } from '../quickMeasures';
import { isError } from '../types';

describe('quick measures', () => {
  it('every template gives a value', () => {
    const { ev, S } = build();
    const feb = [{ field: { table: S.id, column: 'Date', dateLevel: 'yearMonth' as const }, values: ['ym2025-2'] }];
    for (const qm of QUICK_MEASURES) {
      const f = qm.make({ base: '[Total Revenue]', base2: 'SUM(Sales[Units])', category: 'Customers[Region]', date: 'Sales[Date]', value: 'North', n: 2 });
      const v = ev(f, feb);
      expect(isError(v), `${qm.label}: ${f} gave ${isError(v) ? v.detail : ''}`).toBe(false);
    }
  });
  it('templates give the right numbers', () => {
    const { ev, S, f, C } = build();
    const make = (id: string, p: Record<string, unknown> = {}) => QUICK_MEASURES.find(q => q.id === id)!.make({ base: '[Total Revenue]', date: 'Sales[Date]', category: 'Customers[Region]', ...p });
    const feb = [{ field: { table: S.id, column: 'Date', dateLevel: 'yearMonth' as const }, values: ['ym2025-2'] }];
    expect(ev(make('running'), feb)).toBe(450);
    expect(ev(make('mom'), feb)).toBeCloseTo((100 - 350) / 350, 10);
    expect(ev(make('pctTotal'), [f(C.id, 'Region', ['snorth'])])).toBeCloseTo(280 / 540, 10);
    expect(ev(make('rank', { category: 'Customers[CustID]' }), [f(C.id, 'CustID', ['sc2'])])).toBe(1);
    expect(ev(make('avgPer'))).toBe(270);
    expect(ev(make('filtered', { value: 'South' }))).toBe(260);
    expect(ev(make('list'))).toBe('North, South');
    expect(ev(make('newCustomers', { category: 'Sales[CustID]' }), [{ field: { table: S.id, column: 'Date', dateLevel: 'yearMonth' as const }, values: ['ym2025-3'] }])).toBe(80);
  });
  it('what-if parameters make a value table and a measure', () => {
    const w = whatIfParts({ name: 'Discount', min: 0, max: 0.5, step: 0.05, value: 0.1 });
    expect(w.grid.length).toBe(12);
    expect(w.grid[11][0]).toBe(0.5);
    expect(w.formula('Discount')).toBe('SELECTEDVALUE(Discount[Discount], 0.1)');
    expect(whatIfParts({ name: 'X', min: 0, max: 1e6, step: 1, value: 0 }).error).toMatch(/1,000/);
  });
});

describe('measures from plain English', () => {
  const run = (s: string) => { const b = build(); const m = measureFromEnglish(b.model, s); return { m, v: m ? b.ev(m.formula) : undefined, b }; };
  it('understands time phrases', () => {
    expect(run('revenue year to date').m).toMatchObject({ name: 'Total Revenue YTD', formula: 'TOTALYTD(SUM(Sales[Revenue]), Sales[Date])' });
    expect(run('total revenue last year').m?.formula).toBe('CALCULATE([Total Revenue], SAMEPERIODLASTYEAR(Sales[Date]))');
    expect(run('revenue growth vs last year').m?.name).toBe('Total Revenue YoY %');
    expect(run('running total of units').m?.formula).toContain('FILTER(ALL(Sales[Date])');
    expect(run('3 month rolling average of revenue').m?.formula).toContain('-3, MONTH');
  });
  it('understands categories, conditions and counts', () => {
    expect(run('rank customers by revenue').m?.formula).toBe('IF(HASONEVALUE(Customers[CustID]), RANKX(ALL(Customers[CustID]), CALCULATE(SUM(Sales[Revenue]))), BLANK())');
    expect(run('units for North').v).toBe(20);
    expect(run('revenue with units over 5').v).toBe(180);
    expect(run('number of customers').v).toBe(3);
    expect(run('average revenue per region').v).toBe(270);
    expect(run('distinct products').v).toBe(2);
    expect(run('revenue share').m?.format).toBe('percent');
    expect(run('highest revenue').v).toBe(250);
    expect(run('hello there').m).toBeNull();
  });
});

import { translateEnglish } from '../../macros/english';

describe('English commands make measures', () => {
  it('turns "create a measure for …" into wb.addMeasureFromWords', () => {
    const p = translateEnglish('create a measure for revenue year to date');
    expect(p.code).toBe('wb.addMeasureFromWords("revenue year to date");');
    expect(translateEnglish('add a new measure showing profit vs last year.').code).toBe('wb.addMeasureFromWords("profit vs last year");');
  });
  it('reads quoted values from the helper', () => {
    const b = build();
    const m = measureFromEnglish(b.model, 'Revenue where Region is "South"');
    expect(m && b.ev(m.formula)).toBe(260);
  });

  it('supports custom KPI syntax and modern formulas', () => {
    const b = build();
    // Custom KPI {Sheet[Col(SumAll)]}
    expect(b.ev('{Sales[Revenue(SumAll)]}')).toBe(540);
    // Custom KPI {Sheet[Col]}
    expect(b.ev('{Sales[Revenue]}')).toBe(540);
    // Custom KPI with arithmetic
    expect(b.ev('{Sales[Revenue]} / 2')).toBe(270);
    // Built-in WEIGHTEDAVG
    expect(b.ev('WEIGHTEDAVG(Sales[Revenue], Sales[Units])')).toBeCloseTo(3100 / 26, 5);
    // Built-in SAFE_DIVIDE
    expect(b.ev('SAFE_DIVIDE(100, 0, 999)')).toBe(999);
    expect(b.ev('SAFE_DIVIDE(100, 2)')).toBe(50);
    // Built-in PCTCHANGE
    expect(b.ev('PCTCHANGE(100, 125)')).toBe(0.25);
    // Built-in CAGR
    expect(b.ev('CAGR(100, 121, 2)')).toBeCloseTo(0.1, 5);
  });
});

