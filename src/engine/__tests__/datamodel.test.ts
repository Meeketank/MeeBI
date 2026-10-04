import { describe, it, expect } from 'vitest';
import { CalcEngine } from '../calc';
import { Model, parseYearEnd } from '../model';
import { runQuery } from '../query';
import { createWorkbook, createTable, addSheet } from '../workbook';
import { calendarRows, fiscalParts, isoWeek, wholeYears, modelDateRange, yearEndText } from '../calendar';
import type { Raw, Workbook, VisualFilter, Relationship } from '../types';
import { dateToSerial, serialToParts } from '../values';
import { buildPowerBiProject } from '../../io/powerbi';

const D = (y: number, m: number, d: number) => dateToSerial(y, m, d);

/** Sales across the April fiscal boundary, customers, and a calendar table marked as the date table. */
function build(extra: Partial<Workbook> = {}, rels?: (ids: { S: string; C: string; K: string }) => Relationship[]) {
  let wb: Workbook = createWorkbook();
  const sales: Raw[][] = [
    ['Date', 'ShipDate', 'CustID', 'Product', 'Units', 'Revenue'],
    [D(2025, 2, 10), D(2025, 2, 12), 'C1', 'Widget', 10, 100],
    [D(2025, 3, 20), D(2025, 4, 2), 'C2', 'Gadget', 5, 250],
    [D(2025, 4, 3), D(2025, 4, 5), 'C1', 'Gadget', 2, 100],
    [D(2025, 5, 9), D(2025, 5, 10), 'C3', 'Widget', 8, 80],
    [D(2026, 3, 15), D(2026, 3, 18), 'C2', 'Widget', 1, 10],
    [D(2026, 4, 15), D(2026, 4, 18), 'C3', 'Gadget', 4, 40],
  ];
  wb.sheets[0] = { ...wb.sheets[0], name: 'Sales', rows: sales, colStyles: { 0: { nf: 'dd-mm-yyyy' }, 1: { nf: 'dd-mm-yyyy' } } };
  wb = createTable(wb, wb.sheets[0].id, { r1: 0, c1: 0, r2: sales.length - 1, c2: 5 }, 'Sales').wb;
  let r = addSheet(wb, 'Customers', [['CustID', 'Region'], ['C1', 'North'], ['C2', 'South'], ['C3', 'North'], ['C4', 'East']]);
  wb = createTable(r.wb, r.sheet.id, { r1: 0, c1: 0, r2: 4, c2: 1 }, 'Customers').wb;
  const cal = calendarRows(D(2024, 4, 1), D(2027, 3, 31), 4);
  r = addSheet(wb, 'Calendar', cal);
  r = { ...r, wb: { ...r.wb, sheets: r.wb.sheets.map(s => (s.id === r.sheet.id ? { ...s, colStyles: { 0: { nf: 'dd-mm-yyyy' } } } : s)) } };
  wb = createTable(r.wb, r.sheet.id, { r1: 0, c1: 0, r2: cal.length - 1, c2: cal[0].length - 1 }, 'Calendar').wb;
  const [S, C, K] = wb.tables;
  wb = {
    ...wb,
    settings: { ...wb.settings, fiscalYearStart: 4 },
    tables: wb.tables.map(t => (t.id === K.id ? { ...t, dateTable: { column: 'Date', fiscalYearStart: 4 } } : t)),
    relationships: rels ? rels({ S: S.id, C: C.id, K: K.id }) : [
      { id: 'r1', fromTable: S.id, fromColumn: 'CustID', toTable: C.id, toColumn: 'CustID', active: true },
      { id: 'r2', fromTable: S.id, fromColumn: 'Date', toTable: K.id, toColumn: 'Date', active: true },
      { id: 'r3', fromTable: S.id, fromColumn: 'ShipDate', toTable: K.id, toColumn: 'Date', active: false },
    ],
    measures: [{ id: 'm1', name: 'Revenue', tableId: S.id, formula: 'SUM(Sales[Revenue])', format: '#,##0' }],
    ...extra,
  };
  const model = new Model(wb, new CalcEngine(wb));
  const f = (table: string, column: string, values: string[], group?: boolean): VisualFilter => ({ field: { table, column }, values, ...(group ? { group } : {}) });
  return { wb, model, S, C, K, f, ev: (formula: string, filters: VisualFilter[] = []) => model.evalMeasure(formula, filters) };
}

describe('calendar table and fiscal years', () => {
  it('builds a DimDate table with fiscal columns', () => {
    const rows = calendarRows(D(2025, 3, 30), D(2025, 4, 2), 4);
    expect(rows[0]).toEqual(['Date', 'Year', 'Quarter', 'Month', 'MonthName', 'MonthNumber', 'WeekNumber', 'DayOfWeek', 'WeekdayName', 'FiscalYear', 'FiscalQuarter', 'FiscalMonthNumber']);
    expect(rows.length).toBe(5);
    expect(rows[2]).toEqual([D(2025, 3, 31), 2025, 'Q1', '2025-03', 'March', 3, 14, 1, 'Monday', 'FY2025', 'FQ4', 12]);
    expect(rows[3].slice(9)).toEqual(['FY2026', 'FQ1', 1]);
  });

  it('works out fiscal parts, ISO weeks and year ends', () => {
    expect(fiscalParts(D(2025, 7, 1), 7)).toEqual({ fy: 2026, fq: 1, fm: 1 });
    expect(fiscalParts(D(2025, 6, 30), 7)).toEqual({ fy: 2025, fq: 4, fm: 12 });
    expect(fiscalParts(D(2025, 12, 31), 1)).toEqual({ fy: 2025, fq: 4, fm: 12 });
    expect(fiscalParts(D(2025, 10, 1), 10).fy).toBe(2026);
    expect(isoWeek(D(2024, 12, 30))).toBe(1);
    expect(isoWeek(D(2021, 1, 3))).toBe(53);
    expect(yearEndText(4)).toBe('03-31');
    expect(yearEndText(7)).toBe('06-30');
    expect(yearEndText(1)).toBe('12-31');
    expect(parseYearEnd('31/3')).toEqual({ m: 3, d: 31 });
    expect(parseYearEnd('6-30')).toEqual({ m: 6, d: 30 });
    expect(parseYearEnd(undefined)).toEqual({ m: 12, d: 31 });
  });

  it('CALENDARAUTO covers whole fiscal years around the model dates', () => {
    const { model, ev } = build();
    expect(modelDateRange(model)).toEqual([D(2025, 2, 10), D(2026, 4, 18)]);
    const [a, b] = wholeYears(D(2025, 2, 10), D(2026, 4, 18), 4);
    expect([serialToParts(a), serialToParts(b)].map(p => `${p.y}-${p.m}-${p.d}`)).toEqual(['2024-4-1', '2027-3-31']);
    expect(ev('COUNTROWS(CALENDARAUTO())')).toBe(b - a + 1);
    expect(ev('COUNTROWS(CALENDARAUTO(12))')).toBe(D(2026, 12, 31) - D(2025, 1, 1) + 1);
    expect(ev('COUNTROWS(CALENDAR(DATE(2025,1,1), DATE(2025,1,31)))')).toBe(31);
  });
});

describe('time intelligence', () => {
  it('fiscal year to date with a year end date', () => {
    const { ev, f, K } = build();
    const apr26 = [f(K.id, 'Month', ['s2026-04'], true)];
    const mar26 = [f(K.id, 'Month', ['s2026-03'], true)];
    expect(ev('TOTALYTD([Revenue], Calendar[Date], "03-31")', mar26)).toBe(190);
    expect(ev('TOTALYTD([Revenue], Calendar[Date], "03-31")', apr26)).toBe(40);
    expect(ev('TOTALYTD([Revenue], Calendar[Date])', mar26)).toBe(10);
    expect(ev('CALCULATE([Revenue], DATESYTD(Calendar[Date], "31-03"))', mar26)).toBe(190);
    expect(ev('CALCULATE([Revenue], SAMEPERIODLASTYEAR(Calendar[Date]))', mar26)).toBe(250);
    expect(ev('CALCULATE([Revenue], DATEADD(Calendar[Date], -1, YEAR))', [f(K.id, 'FiscalYear', ['sfy2026'], true)])).toBe(350);
    expect(ev('CALCULATE([Revenue], PREVIOUSYEAR(Calendar[Date], "03-31"))', apr26)).toBe(190);
  });

  it('time functions work as tables too', () => {
    const { ev, f, K } = build();
    const may25 = [f(K.id, 'Month', ['s2025-05'], true)];
    expect(ev('COUNTROWS(DATESYTD(Calendar[Date], "03-31"))', may25)).toBe(61);
    expect(ev('COUNTROWS(DATESINPERIOD(Calendar[Date], DATE(2025,5,31), -3, MONTH))')).toBe(92);
    expect(ev('CALCULATE([Revenue], FILTER(DATESYTD(Calendar[Date], "03-31"), Calendar[Date] > DATE(2025,4,10)))', may25)).toBe(80);
  });

  it('opening and closing balances', () => {
    const { ev, f, K } = build({ measures: [{ id: 'm1', name: 'Revenue', tableId: '', formula: 'SUM(Sales[Revenue])' }] });
    // a running total on a day is the balance; closing month = that total on the last day of the month
    const running = 'CALCULATE(SUM(Sales[Revenue]), FILTER(ALL(Calendar[Date]), Calendar[Date] <= MAX(Calendar[Date])))';
    const apr25 = [f(K.id, 'Month', ['s2025-04'], true)];
    expect(ev(`CLOSINGBALANCEMONTH(${running}, Calendar[Date])`, apr25)).toBe(450);
    expect(ev(`OPENINGBALANCEMONTH(${running}, Calendar[Date])`, apr25)).toBe(350);
    expect(ev(`OPENINGBALANCEYEAR(${running}, Calendar[Date], "03-31")`, apr25)).toBe(350);
  });
});

describe('relationships', () => {
  it('a Both relationship lets the many side filter the one side', () => {
    const single = build();
    const gadget = [single.f(single.S.id, 'Product', ['sgadget'])];
    expect(single.ev('COUNTROWS(Customers)', gadget)).toBe(4);
    const both = build({}, ({ S, C }) => [{ id: 'r1', fromTable: S, fromColumn: 'CustID', toTable: C, toColumn: 'CustID', active: true, crossFilter: 'both' }]);
    expect(both.ev('COUNTROWS(Customers)', [both.f(both.S.id, 'Product', ['sgadget'])])).toBe(3);
    expect(both.ev('CALCULATE(COUNTROWS(Customers), CROSSFILTER(Sales[CustID], Customers[CustID], ONEWAY))', [both.f(both.S.id, 'Product', ['sgadget'])])).toBe(4);
  });

  it('role-playing dates: the inactive ship date works through USERELATIONSHIP', () => {
    const { ev, f, K } = build();
    const apr25 = [f(K.id, 'Month', ['s2025-04'])];
    expect(ev('[Revenue]', apr25)).toBe(100);
    expect(ev('CALCULATE([Revenue], USERELATIONSHIP(Sales[ShipDate], Calendar[Date]))', apr25)).toBe(350);
  });

  it('one to one relationships look up both ways, many to many filter by key sets', () => {
    const o = build({}, ({ S, C }) => [{ id: 'r1', fromTable: S, fromColumn: 'CustID', toTable: C, toColumn: 'CustID', active: true, cardinality: 'manyToMany' }]);
    expect(o.ev('[Revenue]', [o.f(o.C.id, 'Region', ['snorth'])])).toBe(320);
    const p = build({}, ({ S, C }) => [{ id: 'r1', fromTable: S, fromColumn: 'CustID', toTable: C, toColumn: 'CustID', active: true, cardinality: 'oneToOne' }]);
    expect(p.model.reachable(p.C.id).has(p.S.id)).toBe(true);
  });

  it('ALLSELECTED keeps slicers but drops the visual rows', () => {
    const { ev, f, C, S } = build();
    const slicer = f(C.id, 'Region', ['snorth']);
    const row = f(S.id, 'Product', ['swidget'], true);
    expect(ev('DIVIDE([Revenue], CALCULATE([Revenue], ALLSELECTED()))', [slicer, row])).toBeCloseTo(180 / 320, 10);
    expect(ev('DIVIDE([Revenue], CALCULATE([Revenue], ALLSELECTED(Sales)))', [slicer, row])).toBeCloseTo(180 / 320, 10);
    expect(ev('DIVIDE([Revenue], CALCULATE([Revenue], ALL(Sales)))', [slicer, row])).toBeCloseTo(180 / 580, 10);
    expect(ev('COUNTROWS(ALLSELECTED(Sales[Product]))', [slicer, row])).toBe(2);
  });

  it('marks the visual grouping so ISINSCOPE and ALLSELECTED know it', () => {
    const { model, S, C } = build({ measures: [
      { id: 'm1', name: 'Revenue', tableId: '', formula: 'SUM(Sales[Revenue])' },
      { id: 'm2', name: 'Share', tableId: '', formula: 'DIVIDE([Revenue], CALCULATE([Revenue], ALLSELECTED()))' },
    ] });
    const res = runQuery(model, { category: [{ table: S.id, column: 'Product' }], values: [{ measure: 'm2' }], filters: [{ field: { table: C.id, column: 'Region' }, values: ['snorth'] }] });
    const share = Object.fromEntries(res.rows.map(r => [r.keys[0].label, r.values[0]]));
    expect(share.Widget).toBeCloseTo(180 / 320, 10);
    expect(share.Gadget).toBeCloseTo(140 / 320, 10);
  });
});

describe('calculation groups and X iterators', () => {
  const groups = {
    calcGroups: [{
      id: 'g1', name: 'Time Calcs', items: [
        { id: 'i1', name: 'Current', formula: 'SELECTEDMEASURE()' },
        { id: 'i2', name: 'FYTD', formula: 'CALCULATE(SELECTEDMEASURE(), DATESYTD(Calendar[Date], "03-31"))' },
        { id: 'i3', name: 'YoY %', formula: 'VAR prev = CALCULATE(SELECTEDMEASURE(), SAMEPERIODLASTYEAR(Calendar[Date])) RETURN DIVIDE(SELECTEDMEASURE() - prev, prev)', format: '0.0%' },
        { id: 'i4', name: 'Label', formula: 'SELECTEDMEASURENAME() & IF(ISSELECTEDMEASURE([Revenue]), " yes", " no")' },
      ],
    }],
    measures: [{ id: 'm1', name: 'Revenue', tableId: '', formula: 'SUM(Sales[Revenue])', format: '#,##0' }, { id: 'm2', name: 'Units', tableId: '', formula: 'SUM(Sales[Units])' }],
  };

  it('applies an item to any measure through CALCULATE or a field', () => {
    const { ev, model, f, K } = build(groups);
    const mar26 = [f(K.id, 'Month', ['s2026-03'], true)];
    expect(ev(`CALCULATE([Revenue], 'Time Calcs'[Name] = "FYTD")`, mar26)).toBe(190);
    expect(ev(`CALCULATE([Units], 'Time Calcs'[Name] = "FYTD")`, mar26)).toBe(11);
    expect(ev(`CALCULATE([Revenue], 'Time Calcs'[Name] = "Label")`)).toBe('Revenue yes');
    expect(model.fieldValue({ measure: 'm1', calcItem: 'i3' }, mar26)).toBeCloseTo((10 - 250) / 250, 10);
    expect(model.fieldLabel({ measure: 'm1', calcItem: 'i3' })).toBe('Revenue (YoY %)');
    expect(model.fieldFormat({ measure: 'm1', calcItem: 'i3' })).toBe('0.0%');
    expect(model.fieldFormat({ measure: 'm1', calcItem: 'i2' })).toBe('#,##0');
    expect(ev('SELECTEDMEASURE()')).toMatchObject({ code: '#VALUE!' });
  });

  it('statistical X iterators', () => {
    const { ev } = build();
    expect(ev('STDEVX.P(Sales, Sales[Units])')).toBeCloseTo(Math.sqrt(10), 10);
    expect(ev('STDEVX.S(Sales, Sales[Units])')).toBeCloseTo(Math.sqrt(12), 10);
    expect(ev('VARX.P(Sales, Sales[Units])')).toBe(10);
    expect(ev('VARX.S(Sales, Sales[Units])')).toBe(12);
    expect(ev('PERCENTILEX.INC(Sales, Sales[Units], 0.5)')).toBe(4.5);
    expect(ev('GEOMEANX(Sales, Sales[Units])')).toBeCloseTo(Math.exp((Math.log(10) + Math.log(5) + Math.log(2) + Math.log(8) + Math.log(1) + Math.log(4)) / 6), 10);
    expect(ev('MAXX(Customers, CALCULATE([Revenue]))')).toBe(260);
  });
});

describe('Power BI export of the model', () => {
  it('carries relationship direction, cardinality, folders, the date table and calculation groups', () => {
    const { wb, model, S } = build({
      measures: [{ id: 'm1', name: 'Total Revenue', tableId: '', formula: 'SUM(Sales[Revenue])', folder: 'Financials / Margins', description: 'All sales' }],
      calcGroups: [{ id: 'g1', name: 'Time Calcs', items: [{ id: 'i2', name: 'FYTD', formula: 'CALCULATE(SELECTEDMEASURE(), DATESYTD(Calendar[Date], "03-31"))', format: '#,##0' }] }],
    }, ({ S: s, C, K }) => [
      { id: 'r1', fromTable: s, fromColumn: 'CustID', toTable: C, toColumn: 'CustID', active: true, crossFilter: 'both' },
      { id: 'r2', fromTable: s, fromColumn: 'Date', toTable: K, toColumn: 'Date', active: true },
      { id: 'r3', fromTable: s, fromColumn: 'ShipDate', toTable: K, toColumn: 'Date', active: false },
    ]);
    const report = { id: 'rp', name: 'Report', pages: [{ id: 'p', name: 'Page 1', visuals: [{ id: 'v', type: 'card' as const, layout: { x: 0, y: 0, w: 3, h: 3 }, category: [], values: [{ measure: 'm1', calcItem: 'i2' }], format: {} }], filters: [] }] };
    const out = buildPowerBiProject({ ...wb, reports: [report as never] }, model, report as never, ['#000000']);
    const bim = JSON.parse(String(out.entries.find(e => e.path.endsWith('model.bim'))!.data));
    const rels = bim.model.relationships;
    expect(rels[0].crossFilteringBehavior).toBe('bothDirections');
    expect(rels[2].isActive).toBe(false);
    const sales = bim.model.tables.find((t: { name: string }) => t.name === 'Sales');
    const rev = sales.measures.find((m: { name: string }) => m.name === 'Total Revenue');
    expect(rev.displayFolder).toBe('Financials\\Margins');
    expect(rev.description).toBe('All sales');
    expect(sales.measures.some((m: { name: string; expression: string }) => m.name === 'Total Revenue (FYTD)' && m.expression === `CALCULATE([Total Revenue], 'Time Calcs'[Name] = "FYTD")`)).toBe(true);
    const cal = bim.model.tables.find((t: { name: string }) => t.name === 'Calendar');
    expect(cal.dataCategory).toBe('Time');
    expect(cal.columns.find((c: { name: string }) => c.name === 'Date').isKey).toBe(true);
    const cg = bim.model.tables.find((t: { name: string }) => t.name === 'Time Calcs');
    expect(cg.calculationGroup.calculationItems[0]).toMatchObject({ name: 'FYTD', ordinal: 0, formatStringDefinition: { expression: '"#,0"' } });
    expect(cg.partitions[0].source.type).toBe('calculationGroup');
    expect(bim.model.discourageImplicitMeasures).toBe(true);
    expect(S).toBeTruthy();
  });
});
