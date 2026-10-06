// Results checked against the examples in Excel's own function reference.
import { describe, it, expect } from 'vitest';
import { CalcEngine } from '../calc';
import { createWorkbook } from '../workbook';
import type { Raw, Value } from '../types';
import { isError } from '../types';

const trees: Raw[][] = [
  ['Tree', 'Height', 'Age', 'Yield', 'Profit', 'Height'],
  ['Apple', '>10', null, null, null, '<16'],
  ['Pear'],
  ['Tree', 'Height', 'Age', 'Yield', 'Profit'],
  ['Apple', 18, 20, 14, 105],
  ['Pear', 12, 12, 10, 96],
  ['Cherry', 13, 14, 9, 105],
  ['Apple', 14, 15, 10, 75],
  ['Pear', 9, 8, 8, 76.8],
  ['Apple', 8, 9, 6, 45],
];

function engine(rows: Raw[][] = trees) {
  const wb = createWorkbook();
  wb.sheets[0] = { ...wb.sheets[0], rows };
  return new CalcEngine(wb);
}
const eng = engine();
function ev(f: string): Value | Value[][] {
  const r = eng.evaluateFormula(f, eng.wb.sheets[0].id, 40, 40) as unknown;
  if (r && typeof r === 'object' && 'rows' in (r as object)) return (r as { rows: Value[][] }).rows.map(row => row.map(v => (isError(v) ? (v.code as Value) : v)));
  return isError(r as Value) ? ((r as { code: string }).code as Value) : (r as Value);
}
const near = (f: string, x: number, digits = 6) => expect(ev(f) as number).toBeCloseTo(x, digits);

describe('database functions', () => {
  it('filter with a criteria range (plain text means "begins with")', () => {
    expect(ev('=DSUM(A4:E10,"Profit",A1:A2)')).toBe(225);
    expect(ev('=DSUM(A4:E10,"Profit",A1:F2)')).toBe(75);
    expect(ev('=DCOUNT(A4:E10,"Age",A1:F2)')).toBe(1);
    expect(ev('=DCOUNTA(A4:E10,"Profit",A1:F2)')).toBe(1);
    expect(ev('=DMAX(A4:E10,"Profit",A1:A3)')).toBe(105);
    expect(ev('=DMIN(A4:E10,"Profit",A1:B2)')).toBe(75);
    expect(ev('=DAVERAGE(A4:E10,"Yield",A1:B2)')).toBe(12);
    expect(ev('=DAVERAGE(A4:E10,3,A4:E10)')).toBe(13);
    expect(ev('=DGET(A4:E10,"Yield",A1:A3)')).toBe('#NUM!');
    expect(ev('=DPRODUCT(A4:E10,"Yield",A1:F2)')).toBe(10);
    near('=DSTDEV(A4:E10,"Yield",A1:A3)', 2.966479395);
    near('=DSTDEVP(A4:E10,"Yield",A1:A3)', 2.653299832);
    near('=DVAR(A4:E10,"Yield",A1:A3)', 8.8);
    near('=DVARP(A4:E10,"Yield",A1:A3)', 7.04);
  });
});

describe('dates and working days', () => {
  it('counts working days with custom weekends and holidays', () => {
    expect(ev('=NETWORKDAYS(DATE(2012,10,1),DATE(2013,3,1),DATE(2012,11,22))')).toBe(109);
    expect(ev('=NETWORKDAYS.INTL(DATE(2006,1,1),DATE(2006,1,31))')).toBe(22);
    expect(ev('=NETWORKDAYS.INTL(DATE(2006,2,28),DATE(2006,1,31))')).toBe(-21);
    expect(ev('=NETWORKDAYS.INTL(DATE(2006,1,1),DATE(2006,2,1),"0010001")')).toBe(23 - 1);
    expect(ev('=WORKDAY.INTL(DATE(2012,1,1),90,11)')).toBe(41013);
    expect(ev('=WORKDAY.INTL(DATE(2012,1,1),30,17)')).toBe(40944);
    expect(ev('=WORKDAY.INTL(DATE(2012,1,1),30,0)')).toBe('#NUM!');
    expect(ev('=WORKDAY(DATE(2008,10,1),-5)')).toBe(39715);
    expect(ev('=WORKDAY(DATE(2024,1,5),1)')).toBe(ev('=DATE(2024,1,8)'));
  });
});

describe('finance', () => {
  it('accrued interest, discounts and treasury bills', () => {
    near('=ACCRINT(DATE(2008,3,1),DATE(2008,8,31),DATE(2008,5,1),0.1,1000,2,0)', 16.666667);
    near('=ACCRINT(DATE(2008,3,5),DATE(2008,8,31),DATE(2008,5,1),0.1,1000,2,0,FALSE)', 15.555556);
    near('=TBILLEQ(DATE(2008,3,31),DATE(2008,6,1),0.0914)', 0.094151);
    near('=TBILLPRICE(DATE(2008,3,31),DATE(2008,6,1),0.09)', 98.45);
    near('=TBILLYIELD(DATE(2008,3,31),DATE(2008,6,1),98.45)', 0.091417);
    near('=DISC(DATE(2018,7,1),DATE(2048,1,1),97.975,100,1)', 0.000686, 5);
  });
  it('odd first and last coupon bonds', () => {
    near('=ODDFPRICE(DATE(2008,11,11),DATE(2021,3,1),DATE(2008,10,15),DATE(2009,3,1),0.0785,0.0625,100,2,1)', 113.597717, 5);
    near('=ODDFYIELD(DATE(2008,11,11),DATE(2021,3,1),DATE(2008,10,15),DATE(2009,3,1),0.0575,84.5,100,2,0)', 0.0772, 4);
    near('=ODDLPRICE(DATE(2008,2,7),DATE(2008,6,15),DATE(2007,10,15),0.0375,0.0405,100,2,0)', 99.878286, 5);
    near('=ODDLYIELD(DATE(2008,4,20),DATE(2008,6,15),DATE(2007,12,24),0.0375,99.875,100,2,0)', 0.045192, 5);
  });
  it('euro conversions use the fixed rates', () => {
    expect(ev('=EUROCONVERT(1.2,"DEM","EUR")')).toBe(0.61);
    expect(ev('=EUROCONVERT(1,"FRF","DEM")')).toBe(0.3);
    near('=EUROCONVERT(1,"FRF","DEM",TRUE,3)', 0.29728616, 7);
  });
});

describe('maths, statistics and engineering', () => {
  it('fixes results that differed from Excel', () => {
    near('=T.DIST(60,1,TRUE)', 0.99469533);
    near('=T.DIST(8,3,FALSE)', 0.00073691);
    expect(ev('=ISO.CEILING(-4.3)')).toBe(-4);
    expect(ev('=ISO.CEILING(4.3,2)')).toBe(6);
    expect(ev('=BIN2HEX(11111011,4)')).toBe('00FB');
    expect(ev('=DEC2HEX(255)')).toBe('FF');
    expect(ev('=IMPOWER("2+3i",3)')).toBe('-46+9.00000000000001i');
    expect(ev('=IMSQRT("1+i")')).toBe('1.09868411346781+0.455089860562227i');
    expect(ev('=CONVERT(68,"F","C")')).toBe(20);
    expect(ev('=CONVERT(100,"C","K")')).toBe(373.15);
    near('=CONVERT(1,"m^2","ft^2")', 10.7639104);
    expect(ev('=MODE.MULT({1,2,3,4,3,2,1,2,3})')).toEqual([[2], [3]]);
    near('=SERIESSUM(PI()/4,0,2,{1,-0.5,0.041666667,-0.001388889})', 0.707103215);
  });
  it('ROMAN in all five forms', () => {
    expect(['CDXCIX', 'LDVLIV', 'XDIX', 'VDIV', 'ID'].map((r, i) => ev(`=ROMAN(499,${i})`) === r)).toEqual([true, true, true, true, true]);
    expect(ev('=ROMAN(2026)')).toBe('MMXXVI');
  });
  it('LOOKUP vector and array forms', () => {
    expect(ev('=LOOKUP(4.19,{4.14,4.19,5.17},{"red","orange","yellow"})')).toBe('orange');
    expect(ev('=LOOKUP(5,{4.14,4.19,5.17},{"red","orange","yellow"})')).toBe('orange');
    expect(ev('=LOOKUP(1,{4.14,4.19})')).toBe('#N/A');
    expect(ev('=LOOKUP("C",{"a","b","c","d";1,2,3,4})')).toBe(3);
  });
});

describe('text', () => {
  it('Thai baht text, full and half width, byte functions', () => {
    expect(ev('=BAHTTEXT(1234)')).toBe('หนึ่งพันสองร้อยสามสิบสี่บาทถ้วน');
    expect(ev('=BAHTTEXT(21.5)')).toBe('ยี่สิบเอ็ดบาทห้าสิบสตางค์');
    expect(ev('=ASC("ＥＸＣＥＬ")')).toBe('EXCEL');
    expect(ev('=JIS("EXCEL ｶﾞ")')).toBe('ＥＸＣＥＬ　ガ');
    expect(ev('=DBCS("ab")')).toBe('ａｂ');
    expect(ev('=LEFTB("abc",2)')).toBe('ab');
    expect(ev('=LENB("abc")')).toBe(3);
    expect(ev('=PHONETIC("abc")')).toBe('abc');
  });
  it('regular expressions', () => {
    expect(ev('=REGEXTEST("abc123","[0-9]+")')).toBe(true);
    expect(ev('=REGEXTEST("ABC","abc")')).toBe(false);
    expect(ev('=REGEXTEST("ABC","abc",1)')).toBe(true);
    expect(ev('=REGEXEXTRACT("Phone 555-1234 and 555-9876","[0-9]{3}-[0-9]{4}")')).toBe('555-1234');
    expect(ev('=REGEXEXTRACT("Phone 555-1234 and 555-9876","[0-9]{3}-[0-9]{4}",1)')).toEqual([['555-1234'], ['555-9876']]);
    expect(ev('=REGEXEXTRACT("John Smith","([A-Za-z]+) ([A-Za-z]+)",2)')).toEqual([['John', 'Smith']]);
    expect(ev('=REGEXREPLACE("555-1234","([0-9]{3})-([0-9]{4})","$2-$1")')).toBe('1234-555');
    expect(ev('=REGEXREPLACE("a1b2c3","[0-9]","#",2)')).toBe('a1b#c3');
    expect(ev('=REGEXREPLACE("a1b2c3","[0-9]","#",-1)')).toBe('a1b2c#');
  });
  it('FILTERXML reads simple paths', () => {
    const xml = `"<r><i>1</i><i>2</i><i a='x'>3</i></r>"`;
    expect(ev(`=FILTERXML(${xml},"//i")`)).toEqual([[1], [2], [3]]);
    expect(ev(`=FILTERXML(${xml},"//i[@a]")`)).toBe(3);
    expect(ev(`=FILTERXML(${xml},"/r/i[2]")`)).toBe(2);
    expect(ev(`=FILTERXML(${xml},"//i/@a")`)).toBe('x');
    expect(ev('=FILTERXML("<r>","//i")')).toBe('#VALUE!');
  });
});

describe('dynamic arrays', () => {
  it('GROUPBY with function names, LAMBDAs, subtotals and sorting', () => {
    expect(ev('=GROUPBY(A5:A10,E5:E10,SUM)')).toEqual([['Apple', 225], ['Cherry', 105], ['Pear', 172.8], ['Total', 502.8]]);
    expect(ev('=GROUPBY(A4:A10,E4:E10,SUM)')).toEqual([['Tree', 'Profit'], ['Apple', 225], ['Cherry', 105], ['Pear', 172.8], ['Total', 502.8]]);
    expect(ev('=GROUPBY(A5:A10,E5:E10,LAMBDA(x,MAX(x)),0,0,-2)')).toEqual([['Apple', 105], ['Cherry', 105], ['Pear', 96]]);
    expect(ev('=GROUPBY(A5:A10,D5:E10,AVERAGE,0,0)')).toEqual([['Apple', 10, 75], ['Cherry', 9, 105], ['Pear', 9, 86.4]]);
    const pct = ev('=GROUPBY(A5:A10,E5:E10,PERCENTOF,0,0)') as Value[][];
    expect(pct.map(r => Math.round((r[1] as number) * 1000))).toEqual([447, 209, 344]);
    expect((ev('=GROUPBY(A5:B10,E5:E10,SUM,0,2)') as Value[][]).filter(r => r[1] === '').map(r => r[0])).toEqual(['Apple', 'Cherry', 'Pear', 'Total']);
    expect(ev('=GROUPBY(A5:A10,E5:E10,SUM,0,1,0,C5:C10>12)')).toEqual([['Apple', 180], ['Cherry', 105], ['Total', 285]]);
  });
  it('PIVOTBY builds a cross table with totals', () => {
    expect(ev('=PIVOTBY(A5:A10,C5:C10>12,E5:E10,SUM)')).toEqual([
      ['', false, true, 'Total'], ['Apple', 45, 180, 225], ['Cherry', '', 105, 105], ['Pear', 172.8, '', 172.8], ['Total', 217.8, 285, 502.8],
    ]);
  });
  it('PERCENTOF, TRIMRANGE and functions passed by name', () => {
    expect(ev('=PERCENTOF({1,2,3},{1,2,3,4})')).toBe(0.6);
    expect(ev('=TRIMRANGE(A4:H12)')).toHaveLength(7);
    expect((ev('=TRIMRANGE(A4:H12)') as Value[][])[0]).toHaveLength(5);
    expect(ev('=BYROW({1,2;3,4},SUM)')).toEqual([[3], [7]]);
    expect(ev('=MAP({1,4,9},SQRT)')).toEqual([[1, 2, 3]]);
    expect(ev('=REDUCE(0,{1,2,3},LAMBDA(a,b,a+b))')).toBe(6);
  });
});

describe('forecasting', () => {
  it('FORECAST.ETS follows trends and seasons', () => {
    near('=FORECAST.ETS(13,SEQUENCE(12),SEQUENCE(12))', 13, 3);
    expect(ev('=FORECAST.ETS.SEASONALITY({1,5,1,5,1,5,1,5,1,5,1,5,1,5},SEQUENCE(14))')).toBe(2);
    near('=FORECAST.ETS(15,{1,5,1,5,1,5,1,5,1,5,1,5,1,5},SEQUENCE(14))', 1, 2);
    near('=FORECAST.ETS(16,{1,5,1,5,1,5,1,5,1,5,1,5,1,5},SEQUENCE(14))', 5, 2);
    const ci = ev('=FORECAST.ETS.CONFINT(15,{10,13,11,12,15,14,13,17,14,16},SEQUENCE(10))') as number;
    expect(ci).toBeGreaterThan(0);
    expect(ev('=FORECAST.ETS.STAT({1,2,3,4,5,6,7,8},SEQUENCE(8,1,0,7),8)')).toBe(7);
    expect(ev('=FORECAST.ETS(9,{1,2,3},{1,2,2.7})')).toBe('#NUM!');
  });
});

describe('functions that need Excel services', () => {
  it('explain themselves instead of #NAME?', () => {
    for (const f of ['CUBEVALUE("x")', 'RTD("a","b","c")', 'STOCKHISTORY("MSFT",1)', 'WEBSERVICE("https://x")', 'TRANSLATE("hi","en","fr")', 'CALL("x")']) {
      expect(ev('=' + f)).toBe('#N/A');
    }
  });
  it('GETPIVOTDATA reads a pivot laid out on a sheet', () => {
    const e = engine([['Region', 'Sales'], ['North', 10], ['South', 20], ['Grand Total', 30]]);
    const g = (f: string) => e.evaluateFormula(f, e.wb.sheets[0].id, 20, 20);
    expect(g('=GETPIVOTDATA("Sales",A1:B4)')).toBe(30);
    expect(g('=GETPIVOTDATA("Sales",A1:B4,"Region","South")')).toBe(20);
  });
});

// ── plain English ────────────────────────────────────────────────────────
import { suggestFunctions } from '../formula/intent';
import { useStore } from '../../store/store';
import { createSheet } from '../workbook';
import type { Workbook } from '../types';
import { translateEnglish } from '../../macros/english';
import { blockHeaders, blockValues } from '../../macros/block';
import { runMacro } from '../../macros/runtime';

describe('every function can be asked for in words', () => {
  it('maps everyday phrases to functions', () => {
    const top = (q: string) => suggestFunctions(q)[0]?.fn;
    expect(top('group by region')).toBe('GROUPBY');
    expect(top('percent of total')).toBe('PERCENTOF');
    expect(top('running total')).toBe('SCAN');
    expect(top('sample standard deviation')).toBe('STDEV.S');
    expect(top('extract numbers')).toBe('REGEXEXTRACT');
    expect(top('valid email')).toBe('REGEXTEST');
    expect(top('celsius to fahrenheit')).toBe('CONVERT');
    expect(top('total interest paid')).toBe('CUMIPMT');
    expect(top('seasonal forecast')).toBe('FORECAST.ETS');
    expect(top('z score')).toBe('STANDARDIZE');
    expect(top('cross tab')).toBe('PIVOTBY');
    expect(top('histogram')).toBe('FREQUENCY');
    expect(top('hyperbolic sine')).toBe('SINH');
    expect(top('inverse hyperbolic tangent')).toBe('ATANH');
    expect(top('arccosine')).toBe('ACOS');
    expect(top('sum ignoring errors')).toBe('AGGREGATE');
    expect(top('working days friday saturday')).toBe('NETWORKDAYS.INTL');
    expect(top('database sum')).toBe('DSUM');
    expect(top('margin of error')).toBe('CONFIDENCE.NORM');
  });
  it('has help for every function in Excel\'s list', async () => {
    const { FUNCTION_HELP } = await import('../formula/help');
    for (const f of ['GROUPBY', 'PIVOTBY', 'REGEXEXTRACT', 'FORECAST.ETS', 'BESSELJ', 'DSUM', 'ODDFPRICE', 'CUBEVALUE', 'ZTEST', 'IMSQRT']) expect(FUNCTION_HELP[f]?.sig).toMatch(new RegExp('^' + f.replace('.', '\\.') + '\\('));
  });
});

describe('English commands know more statistics', () => {
  const rows = [['Region', 'Product', 'Sales'], ['North', 'Pens', 10], ['North', 'Ink', 20], ['South', 'Pens', 30], ['South', 'Pens', 40], ['East', 'Ink', 50]];
  const say = async (text: string) => {
    useStore.getState().openWorkbook({ ...createWorkbook('t'), sheets: [createSheet('Data', rows)] } as Workbook);
    const s = useStore.getState();
    const sh = s.wb.sheets[0];
    const p = translateEnglish(text, s.wb.sheets.map(x => x.name), () => blockHeaders(sh, s.wb.tables), () => blockValues(sh, s.wb.tables, (r, c) => s.engine.getValue(sh.id, r, c)));
    expect(p.problems).toEqual([]);
    const r = await runMacro({ name: 't', code: p.code });
    expect(r.error ?? '').toBe('');
    return { say: p.steps.map(x => x.say).join(' | '), out: r.output.join(' ') };
  };
  it('median, spread, percentiles and distinct counts', async () => {
    expect((await say('median of sales')).out).toMatch(/median of Sales: 30\b/);
    expect((await say('what is the standard deviation of sales')).out).toMatch(/standard deviation of Sales: 15\.81/);
    expect((await say('90th percentile of sales')).out).toMatch(/90th percentile of Sales: 46\b/);
    expect((await say('number of distinct region')).out).toMatch(/number of different values of Region: 3\b/);
    expect((await say('range of sales')).out).toMatch(/: 40\b/);
    expect((await say('average sales by region')).out).toMatch(/North: 15/);
    expect((await say('median sales by region')).out).toMatch(/North: 15.*South: 35|South: 35.*North: 15/);
    // a column called Product is still a column, not a request for a product
    expect((await say('show rows where product is ink')).say).not.toMatch(/product of/i);
  });
});
