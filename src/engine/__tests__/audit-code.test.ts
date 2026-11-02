// Regression tests for the code, formula, model and English-command problems found in the
// failure-point audit (S1–S9, M1–M4, E1–E9).
import { describe, it, expect } from 'vitest';
import { CalcEngine } from '../calc';
import { Model } from '../model';
import { createWorkbook, createTable, addSheet } from '../workbook';
import { dateToSerial } from '../values';
import { isError } from '../types';
import { runQuery } from '../query';
import { translateEnglish } from '../../macros/english';
import { englishToFormula } from '../tools/englishFormula';
import { guardLoops, loopGuard, GUARD } from '../../macros/loopGuard';
import { moduleMessage, missingMessage } from '../../python/core';
import { withToday, CHANGES_DATA, bigTablesNamed } from '../../ui/code/runCode';
import type { Raw, Workbook } from '../types';

const D = (y: number, m: number, d: number) => dateToSerial(y, m, d);

function salesModel() {
  let wb: Workbook = createWorkbook();
  const rows: Raw[][] = [['Date', 'Product', 'Units', 'Revenue', 'Cost'], [D(2024, 1, 5), 'A', 10, 100, 0], [D(2024, 2, 5), 'B', 0, 0, 0], [D(2025, 1, 5), 'A', 5, null, 20], [D(2025, 2, 5), 'B', 2, '50', 10]];
  wb.sheets[0] = { ...wb.sheets[0], name: 'Sales', rows };
  wb = createTable(wb, wb.sheets[0].id, { r1: 0, c1: 0, r2: 4, c2: 4 }, 'Sales').wb;
  return new Model(wb, new CalcEngine(wb));
}

describe('audit: DAX', () => {
  it('a measure that returns a table is an error, not its first value (S1)', () => {
    const m = salesModel();
    for (const f of ['GENERATESERIES(1,3)', 'SAMEPERIODLASTYEAR(Sales[Date])', 'SUMMARIZECOLUMNS(Sales[Product])']) {
      const v = m.evalMeasure(f, []);
      expect(isError(v), f).toBe(true);
      expect((v as { detail?: string }).detail).toMatch(/table of multiple values/);
    }
    expect(m.evalMeasure('CALCULATE(SUM(Sales[Revenue]),SAMEPERIODLASTYEAR(Sales[Date]))', [])).toBe(100);
  });
  it('a number typed as text in a number column still counts (S2)', () => {
    expect(salesModel().evalMeasure('SUM(Sales[Revenue])', [])).toBe(150);
  });
});

describe('audit: SQL', () => {
  it('today is filled in outside quoted text only (S6)', () => {
    const r = withToday("SELECT CURRENT_DATE, 'due CURRENT_DATE' AS note, now() FROM t", new Date(2026, 0, 2, 3, 4, 5));
    expect(r.sql).toBe("SELECT DATE '2026-01-02', 'due CURRENT_DATE' AS note, TIMESTAMP '2026-01-02 03:04:05' FROM t");
  });
  it('finds statements that change a big table (S4, S5)', () => {
    expect(CHANGES_DATA.test('DELETE FROM orders')).toBe(true);
    expect(CHANGES_DATA.test('SELECT * FROM orders')).toBe(false);
    expect(bigTablesNamed('DROP TABLE "orders"', ['orders', 'order_lines'])).toEqual(['orders']);
  });
});

describe('audit: formulas', () => {
  const wb = createWorkbook(); const e = new CalcEngine(wb); e.fullRecalc(wb);
  const ev = (f: string) => e.evaluateFormula(f, wb.sheets[0].id, 9, 9);
  it('REPT stops at Excel\'s cell limit (E8, X6)', () => {
    expect(isError(ev('=REPT("a",50000000)'))).toBe(true);
    expect(ev('=LEN(REPT("ab",16000))')).toBe(32000);
  });
  it('a list too big to build is an error, not 1 (E9, SEC9)', () => {
    expect(isError(ev('=ROWS(SEQUENCE(30000000))'))).toBe(true);
    expect(isError(ev('=ROWS(MAKEARRAY(5000,5000,LAMBDA(r,c,r)))'))).toBe(true);
    expect(ev('=ROWS(SEQUENCE(5))')).toBe(5);
  });
});

describe('audit: relationships', () => {
  function twoTables(extra: Workbook['relationships'] = []) {
    let wb: Workbook = createWorkbook();
    wb.sheets[0] = { ...wb.sheets[0], name: 'Sales', rows: [['Customer ID', 'Ship ID', 'Amount'], [101, 102, 10], [102, 103, 20], [103, 101, 30], [101, 101, 5]] };
    wb = createTable(wb, wb.sheets[0].id, { r1: 0, c1: 0, r2: 4, c2: 2 }, 'Sales').wb;
    const r = addSheet(wb, 'Customers', [['Customer ID', 'Region'], ['101', 'North'], ['102', 'South'], ['103', 'North'], ['101', 'East']]);
    wb = createTable(r.wb, r.sheet.id, { r1: 0, c1: 0, r2: 4, c2: 1 }, 'Customers').wb;
    const [S, C] = wb.tables;
    wb = { ...wb, relationships: [{ id: 'r0', fromTable: S.id, fromColumn: 'Customer ID', toTable: C.id, toColumn: 'Customer ID', active: true }, ...extra.map(x => ({ ...x, fromTable: S.id, toTable: C.id }))] };
    return { m: new Model(wb, new CalcEngine(wb)), S, C };
  }
  it('says when the lookup side lists a key twice (M1)', () => {
    const { m, S, C } = twoTables();
    const q = runQuery(m, { category: [{ table: C.id, column: 'Region' }], values: [{ table: S.id, column: 'Amount', agg: 'sum' }], filters: [] });
    expect(q.notes?.join(' ')).toMatch(/Customers\[Customer ID\] lists a key more than once with different details \(like 101\)/);
  });
  it('names the inactive link that is not used (M4)', () => {
    const { m, S, C } = twoTables([{ id: 'r1', fromTable: '', fromColumn: 'Ship ID', toTable: '', toColumn: 'Customer ID', active: false }]);
    const notes = m.pathNotes(S.id, C.id).join(' ');
    expect(notes).toMatch(/inactive link through Sales\[Ship ID\] is not used/);
  });
});

describe('audit: English commands', () => {
  const H = ['Name', 'Region', 'Sales', 'Profit', 'Date'];
  const V = { Name: { values: ['a'], numeric: false }, Region: { values: ['East', 'West'], numeric: false }, Sales: { values: ['1'], numeric: true }, Profit: { values: ['2'], numeric: true }, Date: { values: ['45000'], numeric: true, date: true } };
  const say = (s: string) => translateEnglish(s, ['Sheet1', 'Sheet2'], () => H, () => V);
  it('keeps every condition of one command (E1)', () => {
    const p = say('delete rows where profit < 0 and region is east');
    expect(p.steps).toHaveLength(1);
    expect(p.steps[0].code).toContain('[["Profit", "lt", "0"], ["Region", "eq", "East"]]');
  });
  it('renames a column, not a sheet, when the name is a column (E2)', () => {
    expect(say('rename sales to revenue').steps[0].code).toBe('sheet.renameColumn("Sales", "revenue");');
    expect(say('rename Sheet2 to Old').steps[0].code).toBe('wb.sheet("Sheet2").rename("Old");');
  });
  it('fills blanks (E3)', () => {
    expect(say('fill blanks with 0').steps[0].code).toContain('sheet.fillBlanks(0)');
    expect(say('fill empty cells in region with Unknown').steps[0].code).toContain('sheet.fillBlanks("Unknown", "Region")');
  });
  it('reads "above average" as the column average (E4)', () => {
    expect(say('highlight sales above average').steps[0].say).toBe('Highlight rows where Sales is more than its average');
  });
  it('understands everyday commands (E7)', () => {
    expect(say('delete row 5').steps[0].code).toBe('sheet.deleteRow(5);');
    expect(say('make sales bold').steps[0].code).toBe('sheet.boldColumn("Sales");');
    expect(say('delete sheet').steps[0].code).toBe('wb.deleteSheet(sheet.name);');
  });
  it('writes formulas for everyday sums (E5, E6)', () => {
    const data = { name: 'S', headers: H, rows: [['a', 'E', 1, 2, 45000]] } as never;
    const f = (s: string) => englishToFormula(s, { data })?.formula;
    expect(f('sales if profit is greater than 10 else 0')).toBe('=IF(D2>10, C2, 0)');
    expect(f('sales minus profit')).toBe('=C2-D2');
    expect(f('profit margin')).toBe('=IFERROR(D2/C2, "")');
    expect(f('percentage of profit to sales')).toBe('=IFERROR(D2/C2, "")');
    expect(f('days between date and today')).toBe('=TODAY()-E2');
    expect(f('sum of sales')).toBe('=SUM($C$2:$C$2)');
  });
});

describe('audit: macros and Python', () => {
  it('an endless loop stops instead of freezing the tab (S9)', () => {
    const code = guardLoops('let i = 0; while (true) { i++; } // while (x)\nconst s = "for (;;)";');
    expect(code).toContain(`while (${GUARD}() && (true))`);
    expect(code).toContain('// while (x)');
    expect(code).toContain('"for (;;)"');
    let t = 0;
    const g = loopGuard(1000, () => t);
    // eslint-disable-next-line @typescript-eslint/no-implied-eval
    const run = new Function(GUARD, guardLoops('let n = 0; for (;;) { n++; } '));
    t = 0;
    expect(() => run(() => { t += 1; return g(); })).toThrow(/ran for more than 1 seconds/);
  });
  it('keeps for…of loops and normal loops working', () => {
    // eslint-disable-next-line @typescript-eslint/no-implied-eval
    const f = new Function(GUARD, guardLoops('let s = 0; for (let i = 0; i < 5; i++) s += i; for (const x of [1, 2]) s += x; do { s++; } while (s < 20); return s;'));
    expect(f(loopGuard())).toBe(20);
  });
  it('says plainly when a Python package is missing (S8)', () => {
    expect(moduleMessage("Line 1: ModuleNotFoundError: No module named 'pandas'")).toBe(missingMessage(['pandas']));
    expect(moduleMessage("Line 1: ModuleNotFoundError: No module named 'sklearn'")).toMatch(/runs inside the browser and can import pandas/);
  });
});
