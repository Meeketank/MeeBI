import { describe, it, expect } from 'vitest';
import { CalcEngine } from '../calc';
import { createWorkbook, createSheet } from '../workbook';
import { Matrix } from '../formula/evaluator';

const wb = createWorkbook();
wb.sheets[0].rows = [[1, 2, 3], [4, 5, 6], ['=A1*10', null, 'x']];
wb.sheets.push(createSheet('Second'));
wb.names = [{ name: 'DOUBLE', ref: 'LAMBDA(x, x*2)' }, { name: 'HYPOT', ref: 'LAMBDA(a, b, SQRT(a^2+b^2))' }];
const e = new CalcEngine(wb);
const sid = wb.sheets[0].id;
const ev = (f: string) => { const r = e.evaluateFormula(f, sid, 5, 5); return r instanceof Matrix ? r.rows : r; };
const near = (f: string, v: number, d = 4) => expect(ev(f) as number).toBeCloseTo(v, d);

describe('LAMBDA and helpers', () => {
  it('calls lambdas directly, via LET and via defined names', () => {
    expect(ev('=LAMBDA(x, x+1)(5)')).toBe(6);
    expect(ev('=LET(sq, LAMBDA(n, n*n), sq(4) + sq(3))')).toBe(25);
    expect(ev('=DOUBLE(21)')).toBe(42);
    expect(ev('=HYPOT(3, 4)')).toBe(5);
    expect(ev('=LAMBDA(a, [b], IF(ISOMITTED(b), a, a+b))(1)')).toBe(1);
  });
  it('MAP, REDUCE, SCAN, BYROW, BYCOL, MAKEARRAY', () => {
    expect(ev('=MAP(A1:C1, LAMBDA(v, v*10))')).toEqual([[10, 20, 30]]);
    expect(ev('=REDUCE(0, A1:C2, LAMBDA(acc, v, acc+v))')).toBe(21);
    expect(ev('=SCAN(0, A1:C1, LAMBDA(a, v, a+v))')).toEqual([[1, 3, 6]]);
    expect(ev('=BYROW(A1:C2, LAMBDA(r, SUM(r)))')).toEqual([[6], [15]]);
    expect(ev('=BYCOL(A1:C2, LAMBDA(c, MAX(c)))')).toEqual([[4, 5, 6]]);
    expect(ev('=MAKEARRAY(2, 3, LAMBDA(r, c, r*c))')).toEqual([[1, 2, 3], [2, 4, 6]]);
  });
});

describe('array reshaping and text', () => {
  it('TOCOL / TOROW / WRAPROWS / WRAPCOLS', () => {
    expect(ev('=TOROW(A1:C2)')).toEqual([[1, 2, 3, 4, 5, 6]]);
    expect(ev('=TOCOL(A1:C2, 0, TRUE)')).toEqual([[1], [4], [2], [5], [3], [6]]);
    expect(ev('=WRAPROWS({1,2,3,4,5}, 2, 0)')).toEqual([[1, 2], [3, 4], [5, 0]]);
    expect(ev('=WRAPCOLS({1,2,3,4}, 2)')).toEqual([[1, 3], [2, 4]]);
  });
  it('RANDARRAY, ARRAYTOTEXT, VALUETOTEXT', () => {
    const r = ev('=RANDARRAY(3, 2, 5, 9, TRUE)') as number[][];
    expect(r.length).toBe(3); expect(r.flat().every(x => Number.isInteger(x) && x >= 5 && x <= 9)).toBe(true);
    expect(ev('=ARRAYTOTEXT({1,"a";TRUE,2}, 1)')).toBe('{1,"a";TRUE,2}');
    expect(ev('=ARRAYTOTEXT(A1:C1)')).toBe('1, 2, 3');
  });
});

describe('workbook information', () => {
  it('SHEET, SHEETS, FORMULATEXT, ISFORMULA, CELL', () => {
    expect(ev('=SHEETS()')).toBe(2);
    expect(ev('=SHEET()')).toBe(1);
    expect(ev('=SHEET(Second!A1)')).toBe(2);
    expect(ev('=FORMULATEXT(A3)')).toBe('=A1*10');
    expect(ev('=ISFORMULA(A3)')).toBe(true);
    expect(ev('=ISFORMULA(A1)')).toBe(false);
    expect(ev('=CELL("address", B2)')).toBe('$B$2');
    expect(ev('=CELL("type", C3)')).toBe('l');
  });
});

describe('matrices and statistics', () => {
  it('MDETERM and MINVERSE (Excel doc examples)', () => {
    expect(ev('=MDETERM({1,3,8,5;1,3,6,1;1,1,1,0;7,3,10,2})')).toBeCloseTo(88, 9);
    expect(ev('=MINVERSE({4,-1;2,0})')).toEqual([[0, 0.5], [-1, 2]]);
    expect((ev('=MINVERSE({1,2;2,4})') as { code: string }).code).toBe('#NUM!');
  });
  it('compatibility aliases', () => {
    near('=FORECAST.LINEAR(30, {6,7,9,15,21}, {20,28,31,38,40})', 10.607253, 5);
    near('=CONFIDENCE(0.05, 2.5, 50)', 0.692952, 5);
  });
});

describe('depreciation (Excel doc examples)', () => {
  it('VDB', () => {
    near('=VDB(2400, 300, 10*365, 0, 1)', 1.315068, 5);
    near('=VDB(2400, 300, 10*12, 0, 1)', 40, 6);
    near('=VDB(2400, 300, 10, 0, 1)', 480, 6);
    near('=VDB(2400, 300, 10*12, 6, 18)', 396.306, 2);
    near('=VDB(2400, 300, 10*12, 6, 18, 1.5)', 311.8089, 3);
    near('=VDB(2400, 300, 10, 0, 0.875, 1.5)', 315, 6);
  });
  it('AMORLINC and AMORDEGRC', () => {
    near('=AMORLINC(2400, DATE(2008,8,19), DATE(2008,12,31), 300, 1, 0.15, 1)', 360, 6);
    expect(ev('=AMORDEGRC(2400, DATE(2008,8,19), DATE(2008,12,31), 300, 1, 0.15, 1)')).toBe(776);
  });
});

describe('securities (Excel doc examples)', () => {
  it('coupon functions', () => {
    expect(ev('=COUPDAYBS(DATE(2011,1,25), DATE(2011,11,15), 2, 1)')).toBe(71);
    expect(ev('=COUPDAYS(DATE(2011,1,25), DATE(2011,11,15), 2, 1)')).toBe(181);
    expect(ev('=COUPDAYSNC(DATE(2011,1,25), DATE(2011,11,15), 2, 1)')).toBe(110);
    expect(ev('=COUPNCD(DATE(2011,1,25), DATE(2011,11,15), 2, 1)')).toBe(ev('=DATE(2011,5,15)'));
    expect(ev('=COUPPCD(DATE(2011,1,25), DATE(2011,11,15), 2, 1)')).toBe(ev('=DATE(2010,11,15)'));
    expect(ev('=COUPNUM(DATE(2007,1,25), DATE(2008,11,15), 2, 1)')).toBe(4);
  });
  it('PRICE, YIELD, DURATION, MDURATION', () => {
    near('=PRICE(DATE(2008,2,15), DATE(2017,11,15), 0.0575, 0.065, 100, 2, 0)', 94.63436, 4);
    near('=YIELD(DATE(2008,2,15), DATE(2016,11,15), 0.0575, 95.04287, 100, 2, 0)', 0.065, 6);
    near('=DURATION(DATE(2018,7,1), DATE(2048,1,1), 0.08, 0.09, 2, 1)', 10.9191453, 5);
    near('=MDURATION(DATE(2008,1,1), DATE(2016,1,1), 0.08, 0.09, 2, 1)', 5.73567, 4);
  });
  it('discount and maturity securities', () => {
    near('=ACCRINTM(DATE(2008,4,1), DATE(2008,6,15), 0.1, 1000, 3)', 20.54794521, 6);
    near('=INTRATE(DATE(2008,2,15), DATE(2008,5,15), 1000000, 1014420, 2)', 0.05768, 5);
    near('=RECEIVED(DATE(2008,2,15), DATE(2008,5,15), 1000000, 0.0575, 2)', 1014584.654, 2);
    near('=PRICEMAT(DATE(2008,2,15), DATE(2008,4,13), DATE(2007,11,11), 0.061, 0.061, 0)', 99.98449888, 6);
    near('=YIELDDISC(DATE(2008,2,16), DATE(2008,3,1), 99.795, 100, 2)', 0.052823, 5);
    near('=YIELDMAT(DATE(2008,3,15), DATE(2008,11,3), DATE(2007,11,8), 0.0625, 100.0123, 0)', 0.060954, 5);
  });
});
