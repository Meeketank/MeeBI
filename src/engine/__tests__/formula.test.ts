import { describe, it, expect } from 'vitest';
import { CalcEngine } from '../calc';
import { createWorkbook, setCells, insertOrDelete, renameSheet, createTable, addSheet, renameTableColumn, sortRange, growTables } from '../workbook';
import type { Raw, Workbook, Value } from '../types';
import { isError } from '../types';
import { shiftFormula, parse } from '../formula/parser';
import { dateToSerial } from '../values';

function wbWith(rows: Raw[][]): Workbook {
  const wb = createWorkbook();
  wb.settings.dateOrder = 'dmy';
  wb.sheets[0] = { ...wb.sheets[0], rows };
  return wb;
}

function evalIn(rows: Raw[][], formula: string): Value {
  const eng = new CalcEngine(wbWith(rows));
  const v = eng.evaluateFormula(formula, eng.wb.sheets[0].id, 50, 50);
  const s = v && typeof v === 'object' && 'rows' in v ? (v as { rows: Value[][] }).rows[0][0] : (v as Value);
  return isError(s) ? (s.code as Value) : s;
}

const data: Raw[][] = [
  ['Region', 'Product', 'Units', 'Price'],
  ['North', 'Widget', 10, 2.5],
  ['South', 'Gadget', 5, 10],
  ['North', 'Gadget', 7, 10],
  ['East', 'Widget', 3, 2.5],
];

describe('parser', () => {
  it('respects Excel precedence', () => {
    expect(evalIn([], '=-2^2')).toBe(4);
    expect(evalIn([], '=2+3*4')).toBe(14);
    expect(evalIn([], '=(2+3)*4')).toBe(20);
    expect(evalIn([], '=10%')).toBe(0.1);
    expect(evalIn([], '="a"&"b"&1')).toBe('ab1');
    expect(evalIn([], '=1=1')).toBe(true);
    expect(evalIn([], '=0.1+0.2')).toBe(0.3);
  });
  it('parses sheet-qualified and structured refs', () => {
    expect(() => parse("'My Sheet'!A1:B2+Sales[Units]+[@Price]+Q1!A1")).not.toThrow();
    expect(() => parse('LOG10(100)')).not.toThrow();
  });
  it('reports syntax errors as #NAME?', () => {
    expect(evalIn([], '=SUM(1,')).toBe('#NAME?');
    expect(evalIn([], '=NOSUCHFN(1)')).toBe('#NAME?');
  });
});

describe('functions', () => {
  it('aggregates', () => {
    expect(evalIn(data, '=SUM(C2:C5)')).toBe(25);
    expect(evalIn(data, '=SUM(C:C)')).toBe(25);
    expect(evalIn(data, '=AVERAGE(C2:C5)')).toBe(6.25);
    expect(evalIn(data, '=COUNT(A1:D5)')).toBe(8);
    expect(evalIn(data, '=COUNTA(A1:D5)')).toBe(20);
    expect(evalIn(data, '=MAX(C2:C5)-MIN(C2:C5)')).toBe(7);
    expect(evalIn(data, '=SUMPRODUCT(C2:C5,D2:D5)')).toBe(152.5);
    expect(evalIn(data, '=SUM(C2:C5*D2:D5)')).toBe(152.5);
  });
  it('conditional aggregates with criteria', () => {
    expect(evalIn(data, '=SUMIF(A2:A5,"North",C2:C5)')).toBe(17);
    expect(evalIn(data, '=SUMIFS(C2:C5,A2:A5,"North",B2:B5,"G*")')).toBe(7);
    expect(evalIn(data, '=COUNTIF(C2:C5,">=5")')).toBe(3);
    expect(evalIn(data, '=COUNTIFS(A2:A5,"<>North")')).toBe(2);
    expect(evalIn(data, '=AVERAGEIF(B2:B5,"widget",C2:C5)')).toBe(6.5);
    expect(evalIn(data, '=MAXIFS(C2:C5,A2:A5,"North")')).toBe(10);
  });
  it('lookups', () => {
    expect(evalIn(data, '=VLOOKUP("South",A2:D5,3,FALSE)')).toBe(5);
    expect(evalIn(data, '=VLOOKUP("Nope",A2:D5,3,FALSE)')).toBe('#N/A');
    expect(evalIn(data, '=XLOOKUP("East",A2:A5,C2:C5)')).toBe(3);
    expect(evalIn(data, '=XLOOKUP("X",A2:A5,C2:C5,"none")')).toBe('none');
    expect(evalIn(data, '=INDEX(C2:C5,MATCH("Gadget",B2:B5,0))')).toBe(5);
    expect(evalIn([[1], [3], [5], [7]], '=VLOOKUP(4,A1:A4,1)')).toBe(3);
    expect(evalIn([[1], [3], [5], [7]], '=MATCH(6,A1:A4,1)')).toBe(3);
  });
  it('logic and errors', () => {
    expect(evalIn(data, '=IF(C2>5,"big","small")')).toBe('big');
    expect(evalIn([], '=IFERROR(1/0,"oops")')).toBe('oops');
    expect(evalIn([], '=1/0')).toBe('#DIV/0!');
    expect(evalIn([], '=IFS(FALSE,1,TRUE,2)')).toBe(2);
    expect(evalIn([], '=SWITCH(2,1,"a",2,"b","z")')).toBe('b');
    expect(evalIn([], '=AND(TRUE,1>0)')).toBe(true);
    expect(evalIn([], '=LET(x,5,y,x*2,x+y)')).toBe(15);
    expect(evalIn([], '=IF(FALSE,1/0,7)')).toBe(7);
  });
  it('text', () => {
    expect(evalIn([], '=LEFT("Hello",2)&RIGHT("World",3)')).toBe('Herld');
    expect(evalIn([], '=MID("abcdef",2,3)')).toBe('bcd');
    expect(evalIn([], '=PROPER("hello wORLD")')).toBe('Hello World');
    expect(evalIn([], '=TRIM("  a   b ")')).toBe('a b');
    expect(evalIn([], '=SUBSTITUTE("a-b-c","-","+")')).toBe('a+b+c');
    expect(evalIn([], '=TEXT(1234.5,"#,##0.00")')).toBe('1,234.50');
    expect(evalIn([], '=TEXT(DATE(2025,1,15),"dd mmm yyyy")')).toBe('15 Jan 2025');
    expect(evalIn([], '=TEXTJOIN(", ",TRUE,"a","","b")')).toBe('a, b');
    expect(evalIn([], '=VALUE("12%")')).toBe(0.12);
    expect(evalIn([], '=SEARCH("w?r","Hello World")')).toBe(7);
  });
  it('dates use Excel serials', () => {
    expect(evalIn([], '=DATE(2025,1,1)')).toBe(45658);
    expect(dateToSerial(1900, 1, 1)).toBe(1);
    expect(dateToSerial(1900, 3, 1)).toBe(61);
    expect(evalIn([], '=YEAR(45658)&"-"&MONTH(45658)&"-"&DAY(45658)')).toBe('2025-1-1');
    expect(evalIn([], '=EOMONTH(DATE(2025,1,15),1)')).toBe(dateToSerial(2025, 2, 28));
    expect(evalIn([], '=EDATE(DATE(2025,1,31),1)')).toBe(dateToSerial(2025, 2, 28));
    expect(evalIn([], '=DATEDIF(DATE(2020,5,10),DATE(2025,1,1),"Y")')).toBe(4);
    expect(evalIn([], '=WEEKDAY(DATE(2025,1,1))')).toBe(4);
    expect(evalIn([], '=DATE(2025,1,31)-DATE(2025,1,1)')).toBe(30);
    expect(evalIn([], '="15/01/2025"+0')).toBe(dateToSerial(2025, 1, 15));
  });
  it('falls back to formula.js', () => {
    expect(Math.round((evalIn([], '=PMT(0.01,12,1000)') as number) * 100) / 100).toBe(-88.85);
    expect(evalIn([], '=GCD(12,18)')).toBe(6);
    expect(evalIn([], '=ROMAN(1999)')).toBe('MCMXCIX');
  });
  it('supports modern dynamic array functions (CHOOSEROWS, CHOOSECOLS, TOCOL, TOROW, EXPAND)', () => {
    const grid: Raw[][] = [
      ['A', 'B', 'C'],
      [1, 2, 3],
      [4, 5, 6],
      [7, 8, 9],
    ];
    // CHOOSEROWS
    expect(evalIn(grid, '=INDEX(CHOOSEROWS(A2:C4, 2), 1, 2)')).toBe(5);
    expect(evalIn(grid, '=INDEX(CHOOSEROWS(A2:C4, -1), 1, 3)')).toBe(9);
    // CHOOSECOLS
    expect(evalIn(grid, '=INDEX(CHOOSECOLS(A2:C4, 2), 1, 1)')).toBe(2);
    expect(evalIn(grid, '=INDEX(CHOOSECOLS(A2:C4, -1), 2, 1)')).toBe(6);
    // TOCOL
    expect(evalIn(grid, '=INDEX(TOCOL(A2:B3), 3, 1)')).toBe(4);
    expect(evalIn(grid, '=INDEX(TOCOL(A2:B3, 0, TRUE), 3, 1)')).toBe(2);
    // TOROW
    expect(evalIn(grid, '=INDEX(TOROW(A2:B3), 1, 4)')).toBe(5);
    // EXPAND
    expect(evalIn(grid, '=INDEX(EXPAND(A2:B3, 3, 3, "pad"), 3, 3)')).toBe('pad');
    expect(evalIn(grid, '=INDEX(EXPAND(A2:B3, 3, 3, "pad"), 1, 1)')).toBe(1);
  });
});

describe('calc engine', () => {
  it('recalculates dependents incrementally', () => {
    let wb = wbWith([[1, 2, '=A1+B1', '=C1*10']]);
    const eng = new CalcEngine(wb);
    const sid = wb.sheets[0].id;
    expect(eng.getValue(sid, 0, 3)).toBe(30);
    wb = { ...wb, sheets: [setCells(wb.sheets[0], [{ r: 0, c: 0, v: 5 }])] };
    eng.update(wb);
    expect(eng.getValue(sid, 0, 2)).toBe(7);
    expect(eng.getValue(sid, 0, 3)).toBe(70);
  });
  it('tracks range dependencies', () => {
    let wb = wbWith([[1], [2], [3], ['=SUM(A1:A3)']]);
    const eng = new CalcEngine(wb);
    const sid = wb.sheets[0].id;
    expect(eng.getValue(sid, 3, 0)).toBe(6);
    wb = { ...wb, sheets: [setCells(wb.sheets[0], [{ r: 1, c: 0, v: 20 }])] };
    eng.update(wb);
    expect(eng.getValue(sid, 3, 0)).toBe(24);
  });
  it('detects circular references', () => {
    const wb = wbWith([['=B1+1', '=A1+1']]);
    const eng = new CalcEngine(wb);
    const v = eng.getValue(wb.sheets[0].id, 0, 0);
    expect(isError(v) && v.code).toBe('#CIRC!');
  });
  it('spills dynamic arrays and reports #SPILL!', () => {
    let wb = wbWith([['=SEQUENCE(3)'], [], [], [], ['=SUM(A1:A3)']]);
    const eng = new CalcEngine(wb);
    const sid = wb.sheets[0].id;
    expect(eng.getValue(sid, 2, 0)).toBe(3);
    expect(eng.getValue(sid, 4, 0)).toBe(6);
    wb = { ...wb, sheets: [setCells(wb.sheets[0], [{ r: 1, c: 0, v: 'x' }])] };
    eng.update(wb);
    const v = eng.getValue(sid, 0, 0);
    expect(isError(v) && v.code).toBe('#SPILL!');
    wb = { ...wb, sheets: [setCells(wb.sheets[0], [{ r: 1, c: 0, v: null }])] };
    eng.update(wb);
    expect(eng.getValue(sid, 1, 0)).toBe(2);
  });
  it('supports cross-sheet references', () => {
    let wb = wbWith([[5]]);
    const r = addSheet(wb, 'Other Data', [[10]]);
    wb = r.wb;
    wb = { ...wb, sheets: [setCells(wb.sheets[0], [{ r: 0, c: 1, v: "='Other Data'!A1*A1" }]), wb.sheets[1]] };
    const eng = new CalcEngine(wb);
    expect(eng.getValue(wb.sheets[0].id, 0, 1)).toBe(50);
  });
  it('evaluates structured references', () => {
    let wb = wbWith(data.map(r => [...r]));
    wb = createTable(wb, wb.sheets[0].id, { r1: 0, c1: 0, r2: 4, c2: 3 }, 'Sales').wb;
    wb = { ...wb, sheets: [setCells(wb.sheets[0], [{ r: 1, c: 4, v: '=[@Units]*[@Price]' }, { r: 7, c: 0, v: '=SUM(Sales[Units])' }, { r: 8, c: 0, v: '=ROWS(Sales)' }])] };
    wb = growTables(wb, wb.sheets[0].id);
    expect(wb.tables[0].c2).toBe(4);
    expect(wb.sheets[0].rows[0][4]).toBe('Column5');
    const eng = new CalcEngine(wb);
    const sid = wb.sheets[0].id;
    expect(eng.getValue(sid, 1, 4)).toBe(25);
    expect(eng.getValue(sid, 7, 0)).toBe(25);
    expect(eng.getValue(sid, 8, 0)).toBe(4);
  });
});

describe('reference rewriting', () => {
  it('shifts relative refs on fill', () => {
    expect(shiftFormula('=A1+$B$1+B$2+$C3', 1, 1)).toBe('=B2+$B$1+C$2+$C4');
    expect(shiftFormula('=SUM(A1:A3)', 2, 0)).toBe('=SUM(A3:A5)');
    expect(shiftFormula('=A1', -1, 0)).toBe('=#REF!');
  });
  it('adjusts refs on row insert/delete', () => {
    let wb = wbWith([[1], [2], [3], ['=SUM(A1:A3)'], ['=A3']]);
    const sid = wb.sheets[0].id;
    wb = insertOrDelete(wb, sid, 'row', 1, 2);
    expect(wb.sheets[0].rows[5][0]).toBe('=SUM(A1:A5)');
    expect(wb.sheets[0].rows[6][0]).toBe('=A5');
    wb = insertOrDelete(wb, sid, 'row', 4, -1);
    expect(wb.sheets[0].rows[4][0]).toBe('=SUM(A1:A4)');
    expect(wb.sheets[0].rows[5][0]).toBe('=#REF!');
  });
  it('adjusts refs on column insert and sheet rename', () => {
    let wb = wbWith([[1, 2, '=A1+B1']]);
    const sid = wb.sheets[0].id;
    wb = insertOrDelete(wb, sid, 'col', 1, 1);
    expect(wb.sheets[0].rows[0][3]).toBe('=A1+C1');
    wb = addSheet(wb, 'Two', [['=Sheet1!D1']]).wb;
    wb = renameSheet(wb, sid, 'Main Data');
    expect(wb.sheets[1].rows[0][0]).toBe("='Main Data'!D1");
  });
  it('renames table columns inside structured refs', () => {
    let wb = wbWith(data.map(r => [...r]));
    wb = createTable(wb, wb.sheets[0].id, { r1: 0, c1: 0, r2: 4, c2: 3 }, 'Sales').wb;
    wb = { ...wb, sheets: [setCells(wb.sheets[0], [{ r: 7, c: 0, v: '=SUM(Sales[Units])+[@Units]' }])] };
    wb = renameTableColumn(wb, wb.tables[0].id, 'Units', 'Qty Sold');
    expect(wb.sheets[0].rows[7][0]).toBe('=SUM(Sales[Qty Sold])+[@[Qty Sold]]');
    expect(wb.sheets[0].rows[0][2]).toBe('Qty Sold');
  });
  it('sorts rows by computed values, keeping the header', () => {
    const wb = wbWith(data.map(r => [...r]));
    const s = wb.sheets[0];
    const sorted = sortRange(s, { r1: 0, c1: 0, r2: 4, c2: 3 }, [{ col: 2, asc: false }], true, (r, c) => (s.rows[r]?.[c] ?? null) as Value);
    expect(sorted.rows.map(r => r[2])).toEqual(['Units', 10, 7, 5, 3]);
  });
});
