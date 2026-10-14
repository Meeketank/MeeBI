import { describe, it, expect } from 'vitest';
import { CalcEngine } from '../calc';
import { createWorkbook, createSheet } from '../workbook';
import { FUNCTION_HELP } from '../formula/help';
import { cellImage } from '../cellImage';
import { sparklineSvg, GOOGLE_ONLINE } from '../formula/functions-google';
import { Matrix } from '../formula/evaluator';
import { dateToSerial } from '../values';
import type { Workbook } from '../types';
import { registry } from '../formula/functions';
import { googleFormula, unwrapGoogleFormulas } from '../../io/xlsxFormulas';

const SALES = [
  ['Region', 'Product', 'Revenue', 'Date'],
  ['North', 'Tea', 100, dateToSerial(2024, 1, 5)],
  ['South', 'Coffee', 250, dateToSerial(2024, 2, 10)],
  ['North', 'Coffee', 300, dateToSerial(2024, 3, 15)],
  ['East', 'Tea', 50, dateToSerial(2024, 4, 20)],
  ['South', 'Tea', 75, null],
];

function engine(rows: unknown[][] = SALES) {
  const wb: Workbook = { ...createWorkbook(), sheets: [createSheet('S', rows as never)] };
  const e = new CalcEngine(wb);
  const sid = wb.sheets[0].id;
  const ev = (f: string) => { const r = e.evaluateFormula(f, sid, 50, 50); return r instanceof Matrix ? r.rows : r; };
  return { e, sid, ev, wb };
}
const code = (r: unknown) => (r as { code?: string })?.code;

describe('QUERY', () => {
  const { ev } = engine();

  it('selects columns and keeps the header row', () => {
    expect(ev('=QUERY(A1:C6,"select A, C")')).toEqual([['Region', 'Revenue'], ['North', 100], ['South', 250], ['North', 300], ['East', 50], ['South', 75]]);
    expect(ev('=QUERY(A1:B3,"select *",1)')).toEqual([['Region', 'Product'], ['North', 'Tea'], ['South', 'Coffee']]);
    // no SELECT clause means every column; headers 0 gives no header row
    expect(ev('=QUERY(A2:B3,"",0)')).toEqual([['North', 'Tea'], ['South', 'Coffee']]);
  });

  it('filters with WHERE', () => {
    expect(ev('=QUERY(A1:C6,"select A, C where C > 90 and B = \'Coffee\'")')).toEqual([['Region', 'Revenue'], ['South', 250], ['North', 300]]);
    expect(ev('=QUERY(A1:C6,"select C where A != \'North\' or C >= 300")')).toEqual([['Revenue'], [250], [300], [50], [75]]);
    expect(ev('=QUERY(A1:C6,"select A where B contains \'off\'")')).toEqual([['Region'], ['South'], ['North']]);
    expect(ev('=QUERY(A1:C6,"select A where A starts with \'No\' and not B ends with \'ea\'")')).toEqual([['Region'], ['North']]);
    expect(ev('=QUERY(A1:C6,"select B where A matches \'(East|West)\'")')).toEqual([['Product'], ['Tea']]);
    expect(ev('=QUERY(A1:C6,"select A where B like \'C%e_\'")')).toEqual([['Region'], ['South'], ['North']]);
    expect(ev('=QUERY(A1:D6,"select A where D is null")')).toEqual([['Region'], ['South']]);
    expect(ev('=QUERY(A1:D6,"select count(A) where D is not null")')).toEqual([['count Region'], [4]]);
    expect(ev('=QUERY(A1:D6,"select A where D >= date \'2024-03-01\'")')).toEqual([['Region'], ['North'], ['East']]);
    expect(ev('=QUERY(A1:C6,"select A where (C < 60 or C > 280) and C <> 300")')).toEqual([['Region'], ['East']]);
  });

  it('groups, aggregates and labels like Google', () => {
    expect(ev('=QUERY(A1:C6,"select A, sum(C) group by A")')).toEqual([['Region', 'sum Revenue'], ['East', 50], ['North', 400], ['South', 325]]);
    expect(ev('=QUERY(A1:C6,"select A, avg(C), count(C), min(C), max(C) group by A order by A desc")')).toEqual([
      ['Region', 'avg Revenue', 'count Revenue', 'min Revenue', 'max Revenue'],
      ['South', 162.5, 2, 75, 250], ['North', 200, 2, 100, 300], ['East', 50, 1, 50, 50],
    ]);
    expect(ev('=QUERY(A1:C6,"select A, sum(C) group by A order by sum(C) desc limit 2 label sum(C) \'Total\'")')).toEqual([['Region', 'Total'], ['North', 400], ['South', 325]]);
    expect(ev('=QUERY(A1:C6,"select sum(C)")')).toEqual([['sum Revenue'], [775]]);
    expect(ev('=QUERY(A1:D6,"select year(D), count(A) where D is not null group by year(D)")')).toEqual([['year(D)', 'count Region'], [2024, 4]]);
  });

  it('pivots', () => {
    expect(ev('=QUERY(A1:C6,"select A, sum(C) group by A pivot B")')).toEqual([
      ['Region', 'Coffee', 'Tea'], ['East', null, 50], ['North', 300, 100], ['South', 250, 75],
    ]);
    expect(ev('=QUERY(A1:C6,"select sum(C) pivot A")')).toEqual([['East', 'North', 'South'], [50, 400, 325]]);
  });

  it('orders, limits and offsets', () => {
    expect(ev('=QUERY(A1:C6,"select B, C order by C desc limit 2")')).toEqual([['Product', 'Revenue'], ['Coffee', 300], ['Coffee', 250]]);
    expect(ev('=QUERY(A1:C6,"select C order by A, C desc limit 2 offset 1")')).toEqual([['Revenue'], [300], [100]]);
    expect(ev('=QUERY(A1:C6,"select C order by C offset 4")')).toEqual([['Revenue'], [300]]);
  });

  it('names columns Col1, Col2 for arrays and keeps sheet letters for ranges', () => {
    expect(ev('=QUERY({1,"a";2,"b";3,"a"},"select Col2, sum(Col1) group by Col2")')).toEqual([['', 'sum Col1'], ['a', 4], ['b', 2]]);
    expect(ev('=QUERY(B1:C6,"select C where B = \'Tea\'")')).toEqual([['Revenue'], [100], [50], [75]]);
    expect(ev('=QUERY(FILTER(A2:C6,C2:C6>200),"select Col1")')).toEqual([['South'], ['North']]);
    expect(ev('=QUERY(A1:C6,"select C * 2 where C < 80 label C * 2 \'Double\'")')).toEqual([['Double'], [100], [150]]);
  });

  it('gives errors for bad queries', () => {
    expect(code(ev('=QUERY(A1:C6,"select Z")'))).toBe('#VALUE!');
    expect(code(ev('=QUERY(A1:C6,"select A where")'))).toBe('#VALUE!');
    expect(code(ev('=QUERY(A1:C6,"select A, sum(C)")'))).toBe('#VALUE!');
    expect(code(ev('=QUERY(A1:C6,"select A where sum(C) > 1")'))).toBe('#VALUE!');
    expect(code(ev('=QUERY(A1:C6,"select A limit x")'))).toBe('#VALUE!');
    expect(code(ev('=QUERY(A1:C6,"select A where B = \'Tea")'))).toBe('#VALUE!');
    expect(code(ev('=QUERY(A2:C6,"select A where C > 1000",0)'))).toBe('#N/A');
    expect(code(ev('=QUERY(5,"select A")'))).toBe('#VALUE!');
    expect(code(ev('=QUERY(A1:C6)'))).toBe('#VALUE!');
  });

  it('spills from the cell', () => {
    const { e, sid } = engine([...SALES, [], ['=QUERY(A1:C6,"select A, sum(C) group by A")']]);
    expect(e.getValue(sid, 7, 0)).toBe('Region');
    expect(e.getValue(sid, 7, 1)).toBe('sum Revenue');
    expect(e.getValue(sid, 10, 1)).toBe(325);
  });
});

describe('SPLIT, JOIN, COUNTUNIQUE, REGEXMATCH', () => {
  const { ev } = engine([['a,b,,c', 'x'], ['1;2', 'y'], ['p q', 'x'], [null, 'X']]);

  it('splits across, at each character and leaving out empty pieces', () => {
    expect(ev('=SPLIT("a,b,,c",",")')).toEqual([['a', 'b', 'c']]);
    expect(ev('=SPLIT("a,b,,c",",",TRUE,FALSE)')).toEqual([['a', 'b', '', 'c']]);
    expect(ev('=SPLIT("a-b;c","-;")')).toEqual([['a', 'b', 'c']]);
    expect(ev('=SPLIT("a--b-c","--",FALSE)')).toEqual([['a', 'b-c']]);
    expect(ev('=SPLIT("1,2.5,x",",")')).toEqual([[1, 2.5, 'x']]);
    expect(ev('=SPLIT("abc",",")')).toBe('abc');
    expect(ev('=SPLIT(A1:A2,",;")')).toEqual([['a', 'b', 'c'], [1, 2, null]]);
    expect(code(ev('=SPLIT("abc","")'))).toBe('#VALUE!');
    expect(code(ev('=SPLIT("abc")'))).toBe('#VALUE!');
  });

  it('joins values and rows or columns', () => {
    expect(ev('=JOIN("-",1,2,3)')).toBe('1-2-3');
    expect(ev('=JOIN(", ",B1:B3)')).toBe('x, y, x');
    expect(ev('=JOIN("|",{1,2},"z")')).toBe('1|2|z');
    expect(code(ev('=JOIN(",",A1:B2)'))).toBe('#VALUE!');
    expect(code(ev('=JOIN(",")'))).toBe('#VALUE!');
    expect(code(ev('=JOIN(",",1/0)'))).toBe('#DIV/0!');
  });

  it('counts different values', () => {
    expect(ev('=COUNTUNIQUE(B1:B4)')).toBe(3);
    expect(ev('=COUNTUNIQUE(1,1,2,"2",A4)')).toBe(3);
    expect(ev('=COUNTUNIQUE(A4)')).toBe(0);
    expect(code(ev('=COUNTUNIQUE()'))).toBe('#VALUE!');
    expect(code(ev('=COUNTUNIQUE(1,NA())'))).toBe('#N/A');
  });

  it('matches patterns with the Google argument order', () => {
    expect(ev('=REGEXMATCH("abc-123","\\d+")')).toBe(true);
    expect(ev('=REGEXMATCH("abc","^b")')).toBe(false);
    expect(ev('=REGEXMATCH(B1:B2,"x")')).toEqual([[true], [false]]);
    expect(code(ev('=REGEXMATCH("abc","(")'))).toBe('#VALUE!');
    expect(code(ev('=REGEXMATCH("abc","a",1)'))).toBe('#VALUE!');
    // REGEXEXTRACT and REGEXREPLACE share Google's argument order
    expect(ev('=REGEXEXTRACT("Order 4521","\\d+")')).toBe('4521');
    expect(ev('=REGEXREPLACE("a1b2","\\d","")')).toBe('ab');
  });
});

describe('ARRAYFORMULA', () => {
  const { ev, e, sid } = engine([[1, 'a', '=ARRAYFORMULA(A1:A3*2)'], [2, 'b'], [3, 'c'], ['=ARRAYFORMULA(A1:A3&"-"&B1:B3)']]);

  it('works the formula out for every value and spills', () => {
    expect(ev('=ARRAYFORMULA(A1:A3*2)')).toEqual([[2], [4], [6]]);
    expect(ev('=ARRAYFORMULA(A1:A3&"-"&B1:B3)')).toEqual([['1-a'], ['2-b'], ['3-c']]);
    expect(ev('=ARRAYFORMULA(IF(A1:A3>1,"big","small"))')).toEqual([['small'], ['big'], ['big']]);
    expect(ev('=ARRAYFORMULA(SUM(A1:A3*A1:A3))')).toBe(14);
    expect(e.getValue(sid, 2, 2)).toBe(6);
    expect(e.getValue(sid, 5, 0)).toBe('3-c');
    expect(code(ev('=ARRAYFORMULA()'))).toBe('#VALUE!');
    expect(code(ev('=ARRAYFORMULA(A1,A2)'))).toBe('#VALUE!');
  });
});

describe('SPARKLINE', () => {
  it('draws in its cell and has an empty value', () => {
    const { e, sid, ev } = engine([[1, 5, 3, -2]]);
    expect(ev('=SPARKLINE(A1:D1)')).toBe('');
    expect(code(ev('=SPARKLINE()'))).toBe('#VALUE!');
    expect(code(ev('=SPARKLINE(1/0)'))).toBe('#DIV/0!');
    const img = cellImage('=SPARKLINE(A1:D1,{"charttype","column";"color","red"})', f => e.evaluateFormula(f, sid, 3, 0))!;
    expect(img.sizing).toBe(1);
    expect(img.src.startsWith('data:image/svg+xml')).toBe(true);
    const svg = decodeURIComponent(img.src.split(',')[1]);
    expect(svg.match(/<rect/g)?.length).toBe(4);
    expect(svg).toContain('fill="red"');
    expect(cellImage('=SPARKLINE()', f => e.evaluateFormula(f, sid, 3, 0))).toBeNull();
  });

  it('draws lines, bars and win/loss', () => {
    const data = Matrix.row([1, 3, 2]);
    expect(sparklineSvg(data, null)).toMatch(/<polyline points="0\.00,20\.00 50\.00,0\.00 100\.00,10\.00"/);
    const bar = sparklineSvg(Matrix.row([30, 70]), Matrix.row(['charttype', 'bar']));
    expect(bar).toContain('width="30.00"');
    expect(bar).toContain('width="70.00"');
    const wl = sparklineSvg(Matrix.row([1, -1, 0]), new Matrix([['charttype', 'winloss'], ['negcolor', 'orange']]));
    expect(wl.match(/<rect/g)?.length).toBe(2);
    expect(wl).toContain('fill="orange"');
    // a colour that is not a plain name or hex code is not written into the picture
    expect(sparklineSvg(data, Matrix.row(['color', '"><script>']))).not.toContain('script');
  });
});

describe('Google functions that need online services', () => {
  it('answer #N/A and say why', () => {
    const { ev } = engine([]);
    for (const f of GOOGLE_ONLINE) {
      const r = ev(`=${f}("a")`) as { code?: string; detail?: string };
      expect(r?.code, f).toBe('#N/A');
      expect(r?.detail, f).toBeTruthy();
    }
  });
});

describe('Google functions in the help', () => {
  it('has a signature and description for each', () => {
    for (const f of ['QUERY', 'SPLIT', 'JOIN', 'COUNTUNIQUE', 'REGEXMATCH', 'ARRAYFORMULA', 'SPARKLINE', ...GOOGLE_ONLINE]) {
      expect(FUNCTION_HELP[f]?.sig, f).toMatch(new RegExp('^' + f + '\\('));
      expect(FUNCTION_HELP[f]?.desc.length, f).toBeGreaterThan(10);
    }
  });
});

describe('Google Sheets files', () => {
  const works = (fn: string) => registry.has(fn) && !GOOGLE_ONLINE.includes(fn);

  it('brings back live formulas from the placeholders Google saves', () => {
    expect(googleFormula('=IFERROR(__xludf.DUMMYFUNCTION("SPLIT(A1,"","")"),"a")')).toBe('SPLIT(A1,",")');
    expect(googleFormula('=SUM(A1)')).toBeNull();
    const rows: unknown[][] = [
      ['a,b,c', '=IFERROR(__xludf.DUMMYFUNCTION("SPLIT(A1,"","")"),"a")', '=IFERROR(__xludf.DUMMYFUNCTION("""COMPUTED_VALUE"""),"b")', '=IFERROR(__xludf.DUMMYFUNCTION("""COMPUTED_VALUE"""),"c")'],
      ['x', '=IFERROR(__xludf.DUMMYFUNCTION("GOOGLEFINANCE(""GOOG"")"),123)', '=IFERROR(__xludf.DUMMYFUNCTION("""COMPUTED_VALUE"""),4)'],
    ];
    unwrapGoogleFormulas(rows, works);
    expect(rows[0]).toEqual(['a,b,c', '=SPLIT(A1,",")', null, null]);
    // a formula MeeBI cannot work out keeps its saved values
    expect(rows[1][1]).toMatch(/^=IFERROR\(__xludf/);
    expect(rows[1][2]).toMatch(/COMPUTED_VALUE/);
    const { e, sid } = engine(rows);
    expect(e.getValue(sid, 0, 3)).toBe('c');
    expect(e.getValue(sid, 1, 1)).toBe(123);
  });

  it('empties every cell of a spilled block, down and across', () => {
    const cv = '=IFERROR(__xludf.DUMMYFUNCTION("""COMPUTED_VALUE"""),0)';
    const rows: unknown[][] = [
      ['Region', 'Revenue', '=IFERROR(__xludf.DUMMYFUNCTION("QUERY(A1:B3,""select A, B"")"),"Region")', cv],
      ['North', 5, cv, cv],
      ['South', 7, cv, cv],
    ];
    unwrapGoogleFormulas(rows, works);
    expect(rows.map(r => r.slice(2))).toEqual([['=QUERY(A1:B3,"select A, B")', null], [null, null], [null, null]]);
    const { e, sid } = engine(rows);
    expect(e.getValue(sid, 2, 3)).toBe(7);
  });
});
