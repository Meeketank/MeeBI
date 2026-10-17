import { describe, it, expect } from 'vitest';
import { CalcEngine } from '../calc';
import { Model } from '../model';
import { createWorkbook, createTable, addSheet } from '../workbook';
import type { Raw, Workbook, VisualFilter } from '../types';
import { dateToSerial } from '../values';

const D = (m: number, d: number) => dateToSerial(2025, m, d);

function build() {
  let wb: Workbook = createWorkbook();
  const sales: Raw[][] = [
    ['Date', 'CustID', 'Product', 'Month', 'Revenue'],
    [D(1, 5), 'C1', 'Widget', 1, 100],
    [D(1, 20), 'C2', 'Gadget', 1, 250],
    [D(2, 3), 'C1', 'Gadget', 2, 100],
    [D(3, 9), 'C3', 'Widget', 3, 80],
    [D(3, 15), 'C2', 'Widget', 3, 10],
  ];
  wb.sheets[0] = { ...wb.sheets[0], name: 'Sales', rows: sales, colStyles: { 0: { nf: 'dd-mm-yyyy' } } };
  wb = createTable(wb, wb.sheets[0].id, { r1: 0, c1: 0, r2: 5, c2: 4 }, 'Sales').wb;
  let r = addSheet(wb, 'Customers', [['CustID', 'Region', 'Owner'], ['C1', 'North', 'asha@x.com'], ['C2', 'South', 'ben@x.com'], ['C3', 'North', 'asha@x.com']]);
  wb = createTable(r.wb, r.sheet.id, { r1: 0, c1: 0, r2: 3, c2: 2 }, 'Customers').wb;
  r = addSheet(wb, 'Staff', [['ID', 'Name', 'Manager'], [1, 'Mira', null], [2, 'Raj', 1], [3, 'Lena', 2], [4, 'Omar', 1]]);
  wb = createTable(r.wb, r.sheet.id, { r1: 0, c1: 0, r2: 4, c2: 2 }, 'Staff').wb;
  const [S, C] = wb.tables;
  wb = {
    ...wb,
    relationships: [{ id: 'r1', fromTable: S.id, fromColumn: 'CustID', toTable: C.id, toColumn: 'CustID', active: true }],
    measures: [{ id: 'm1', name: 'Rev', tableId: S.id, formula: 'SUM(Sales[Revenue])' }],
  };
  const model = new Model(wb, new CalcEngine(wb));
  const f = (table: string, column: string, values: string[]): VisualFilter => ({ field: { table, column }, values, group: true });
  return { model, S, C, f, ev: (formula: string, filters: VisualFilter[] = []) => model.evalMeasure(formula, filters) };
}


describe('window functions', () => {
  it('OFFSET, INDEX and WINDOW move along an ordered table', () => {
    const { ev, S, f } = build();
    const m2 = [f(S.id, 'Month', ['n2'])];
    // the month before February is January
    expect(ev('CALCULATE([Rev], OFFSET(-1, ALL(Sales[Month]), ORDERBY(Sales[Month])))', m2)).toBe(350);
    expect(ev('CALCULATE([Rev], OFFSET(1, ALL(Sales[Month]), ORDERBY(Sales[Month])))', m2)).toBe(90);
    // first and last month
    expect(ev('CALCULATE([Rev], INDEX(1, ALL(Sales[Month]), ORDERBY(Sales[Month])))')).toBe(350);
    expect(ev('CALCULATE([Rev], INDEX(-1, ALL(Sales[Month]), ORDERBY(Sales[Month])))')).toBe(90);
    // running total: from the first month up to this one
    expect(ev('CALCULATE([Rev], WINDOW(1, ABS, 0, REL, ALL(Sales[Month]), ORDERBY(Sales[Month])))', m2)).toBe(450);
    expect(ev('ROWNUMBER(ALL(Sales[Month]), ORDERBY(Sales[Month], DESC))', [f(S.id, 'Month', ['n1'])])).toBe(3);
    expect(ev('RANK(DENSE, ALL(Sales[Product]), ORDERBY([Rev], DESC))', [f(S.id, 'Product', ['swidget'])])).toBe(2);
  });

  it('keeps the Excel meaning of OFFSET and INDEX when no table is given', () => {
    const { ev } = build();
    expect(ev('INDEX({10, 20, 30}, 1, 2)')).toBe(20);
  });
});

describe('parent-child paths', () => {
  it('builds the path for each row and reads it back', () => {
    const { ev } = build();
    expect(ev('CONCATENATEX(Staff, PATH(Staff[ID], Staff[Manager]), ",")')).toBe('1,1|2,1|2|3,1|4');
    expect(ev('MAXX(Staff, PATHLENGTH(PATH(Staff[ID], Staff[Manager])))')).toBe(3);
    expect(ev('PATHITEM("1|2|3", 2, 1)')).toBe(2);
    expect(ev('PATHITEMREVERSE("1|2|3", 1)')).toBe('3');
    expect(ev('PATHCONTAINS("1|2|3", "2")')).toBe(true);
    expect(ev('COUNTROWS(FILTER(Staff, PATHCONTAINS(PATH(Staff[ID], Staff[Manager]), "2")))')).toBe(2);
  });
});

describe('table functions', () => {
  it('joins, combines and builds tables', () => {
    const { ev } = build();
    expect(ev('COUNTROWS(CROSSJOIN(VALUES(Sales[Product]), VALUES(Customers[Region])))')).toBe(4);
    expect(ev('COUNTROWS(UNION(VALUES(Sales[Product]), VALUES(Sales[Product])))')).toBe(4);
    expect(ev('COUNTROWS(EXCEPT(VALUES(Sales[CustID]), VALUES(Customers[CustID])))')).toBe(0);
    expect(ev('COUNTROWS(INTERSECT(VALUES(Sales[CustID]), {"C1", "C9"}))')).toBe(1);
    expect(ev('COUNTROWS(GENERATE(VALUES(Customers[Region]), FILTER(VALUES(Sales[Product]), [Rev] > 100)))')).toBe(2);
    expect(ev('SUMX(DATATABLE("Name", STRING, "Qty", INTEGER, {{"a", 2}, {"b", 3}}), [Qty])')).toBe(5);
    expect(ev('SUMX(ROW("x", 4, "y", 5), [x] * [y])')).toBe(20);
    expect(ev('COUNTROWS(NATURALINNERJOIN(VALUES(Sales[CustID]), Customers))')).toBe(3);
    expect(ev('ISEMPTY(FILTER(Sales, Sales[Revenue] > 1000))')).toBe(true);
    expect(ev('COUNTROWS(SAMPLE(2, Sales, Sales[Date]))')).toBe(2);
  });

  it('looks values up and tests for rows', () => {
    const { ev } = build();
    expect(ev('LOOKUPVALUE(Customers[Region], Customers[CustID], "C2")')).toBe('South');
    expect(ev('LOOKUPVALUE(Customers[Region], Customers[CustID], "C9", "none")')).toBe('none');
    expect(ev('CONTAINS(Customers, Customers[Region], "North")')).toBe(true);
    expect(ev('CONTAINSROW(VALUES(Sales[Product]), "Gadget")')).toBe(true);
    expect(ev('CONTAINSSTRING("Northern Region", "north*")')).toBe(true);
    expect(ev('CONTAINSSTRINGEXACT("Northern", "north")')).toBe(false);
  });

  it('works out the small scalar functions', () => {
    const { ev } = build();
    expect(ev(`DATEDIFF(DATE(2024, 12, 31), DATE(2025, 1, 1), YEAR)`)).toBe(1);
    expect(ev(`DATEDIFF(DATE(2025, 1, 31), DATE(2025, 3, 1), MONTH)`)).toBe(2);
    expect(ev(`QUARTER(DATE(2025, 8, 9))`)).toBe(3);
    expect(ev('COMBINEVALUES("-", "a", 1)')).toBe('a-1');
    expect(ev('ISAFTER(2, 1)')).toBe(true);
    expect(ev('ISONORAFTER(1, 1)')).toBe(true);
    expect(ev('FIRSTNONBLANKVALUE(Sales[Month], [Rev])')).toBe(350);
    expect(ev('LASTNONBLANKVALUE(Sales[Month], [Rev])')).toBe(90);
    expect(ev('IF.EAGER(1 > 0, "y", "n")')).toBe('y');
  });
});

describe('row-level security', () => {
  it('limits every number to the rows a role may see, through relationships', () => {
    const { model, ev, C } = build();
    model.wb = { ...model.wb, roles: [{ id: 'north', name: 'North team', filters: { [C.id]: 'Customers[Region] = "North"' } }] };
    expect(ev('[Rev]')).toBe(540);
    model.viewAs = { role: 'north' };
    expect(ev('[Rev]')).toBe(280);
    // ALL() can't see past security
    expect(ev('CALCULATE([Rev], ALL(Sales))')).toBe(280);
    expect(ev('COUNTROWS(ALL(Customers))')).toBe(2);
    model.viewAs = undefined;
    expect(ev('[Rev]')).toBe(540);
  });

  it('can filter by the signed in user (dynamic security)', () => {
    const { model, ev, C } = build();
    model.wb = { ...model.wb, roles: [{ id: 'me', name: 'Account owner', filters: { [C.id]: 'Customers[Owner] = USERPRINCIPALNAME()' } }] };
    model.viewAs = { role: 'me', user: 'ben@x.com' };
    expect(ev('[Rev]')).toBe(260);
    expect(ev('USERPRINCIPALNAME()')).toBe('ben@x.com');
  });
});
