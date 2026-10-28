// Formula edge cases, each checked against the result Excel gives for the same formula on the same
// cells. These are the places spreadsheets most often disagree: blank cells, errors, date serials
// near 1900, text-number coercion, arrays and spills, names and structured references, circular
// references, and SUBTOTAL/AGGREGATE over hidden and filtered rows. See docs/compatibility-and-limits.md.

import { describe, it, expect } from 'vitest';
import { CalcEngine } from '../calc';
import { createWorkbook, createSheet } from '../workbook';
import { isError, type Raw, type Value, type Workbook } from '../types';

// The cells every case reads:
//   A1 1      B1 1   C1 "txt"   D1 =1/0
//   A2 blank  B2 2   C2 blank   D2 5
//   A3 3      B3 0
//   A6:A9 a table T: Qty / 1 / 2 / 3
//   I1 =SEQUENCE(2) with I2 holding "block" (so it cannot spill)
const FIXTURE: Raw[][] = [
  [1, 1, 'txt', '=1/0', null, null, null, null, '=SEQUENCE(2)'],
  [null, 2, null, 5, null, null, null, null, 'block'],
  [3, 0],
  [], [],
  ['Qty'], [1], [2], [3],
];

function workbookWith(formulas: string[]): { wb: Workbook; eng: CalcEngine; at: (i: number) => Value } {
  const rows = FIXTURE.map(r => [...r]);
  formulas.forEach((f, i) => { rows[20 + i] = [null, null, null, null, null, null, f]; });
  const sh = createSheet('S', rows);
  const wb: Workbook = { ...createWorkbook(), sheets: [sh], names: [{ name: 'Rate', ref: '0.5' }], tables: [{ id: 't1', name: 'T', sheetId: sh.id, headerRow: 5, endRow: 8, c1: 0, c2: 0 } as Workbook['tables'][number]] };
  const eng = new CalcEngine(wb);
  return { wb, eng, at: i => eng.getValue(sh.id, 20 + i, 6) };
}
const shown = (v: Value) => (isError(v) ? v.code : v);

const CASES: Record<string, [string, Raw][]> = {
  'blank cells': [
    ['=A2', 0], ['=A2+1', 1], ['=A2&"x"', 'x'], ['=A2=0', true], ['=A2=""', true], ['=LEN(A2)', 0], ['=ISBLANK(A2)', true],
    ['=IF(A2,1,2)', 2], ['=MAX(A2,-1)', -1], ['=AVERAGE(A1:A3)', 2], ['=COUNT(A1:A3)', 2], ['=COUNTA(A1:A3)', 2], ['=COUNTBLANK(A1:A5)', 3],
    ['=COUNTIF(A1:A3,"")', 1], ['=CONCAT(A1:A3)', '13'], ['=TEXTJOIN(",",TRUE,A1:A3)', '1,3'], ['=MEDIAN(A1:A3)', 2],
  ],
  'errors': [
    ['=1/0', '#DIV/0!'], ['=SUM(D1:D2)', '#DIV/0!'], ['=IFERROR(1/0,"z")', 'z'], ['=IFNA(NA(),1)', 1], ['=ISERR(NA())', false],
    ['=ERROR.TYPE(1/0)', 2], ['=C1+1', '#VALUE!'], ['="a"+1', '#VALUE!'], ['=VLOOKUP(99,B1:B3,1,FALSE)', '#N/A'],
    ['=POWER(0,0)', '#NUM!'], ['=POWER(0,-1)', '#DIV/0!'], ['=SQRT(-1)', '#NUM!'], ['=LOG(0)', '#NUM!'], ['=FACT(170)>1E306', true], ['=FACT(171)', '#NUM!'],
    ['=1E+308*10', '#NUM!'], ['=STDEV(1)', '#DIV/0!'], ['=LARGE(B1:B3,4)', '#NUM!'], ['=CHOOSE(4,1,2,3)', '#VALUE!'],
    ['=LEFT("abc",-1)', '#VALUE!'], ['=RIGHT("abc",-1)', '#VALUE!'], ['=MID("abc",0,1)', '#VALUE!'], ['=MID("abc",1,-1)', '#VALUE!'], ['=FIND("z","abc")', '#VALUE!'],
  ],
  'AGGREGATE': [
    ['=AGGREGATE(9,6,D1:D2)', 5], ['=AGGREGATE(9,4,D1:D2)', '#DIV/0!'], ['=AGGREGATE(4,6,D1:D2,B1:B3)', 5], ['=AGGREGATE(14,6,D1:D2/1,1)', 5],
    ['=AGGREGATE(15,6,B1:B3,2)', 1], ['=AGGREGATE(12,0,B1:B3)', 1], ['=AGGREGATE(2,0,A1:A3)', 2], ['=AGGREGATE(14,6,B1:B3)', '#VALUE!'], ['=AGGREGATE(20,0,B1:B3)', '#VALUE!'],
  ],
  'dates near 1900 and month ends': [
    ['=DATE(1900,2,29)', 60], ['=DATE(2024,2,29)', 45351], ['=DATE(2024,13,1)', 45658], ['=DATE(2024,1,0)', 45291],
    ['=YEAR(0)', 1900], ['=MONTH(0)', 1], ['=DAY(0)', 0], ['=WEEKDAY(0)', 7], ['=DAY(60)', 29], ['=DAY(61)', 1],
    ['=EOMONTH(DATE(2024,1,31),1)', 45351], ['=EDATE(DATE(2024,1,31),1)', 45351], ['=WEEKDAY(DATE(2024,1,1))', 2], ['=DAYS(DATE(2024,3,1),DATE(2024,2,1))', 29],
    ['=NETWORKDAYS(DATE(2024,1,1),DATE(2024,1,31))', 23], ['=YEARFRAC(DATE(2024,1,1),DATE(2024,7,1))', 0.5], ['=DATEDIF(DATE(2020,2,29),DATE(2021,2,28),"y")', 0],
    ['=DATEVALUE("2024-03-15")', 45366], ['=TEXT(DATE(2024,3,5),"dd mmm yyyy")', '05 Mar 2024'],
  ],
  'numbers, rounding and coercion': [
    ['=ROUND(2.5,0)', 3], ['=ROUND(-2.5,0)', -3], ['=ROUND(1.005,2)', 1.01], ['=MROUND(10,3)', 9], ['=INT(-1.5)', -2], ['=MOD(-3,2)', 1],
    ['=0.1+0.2=0.3', true], ['=-2^2', 4], ['=2^-1', 0.5], ['=50%', 0.5], ['=SUM("3",1)', 4], ['=SUM(C1)', 0], ['=TRUE+1', 2], ['=SUM(TRUE,1)', 2], ['="1"+1', 2],
    ['=VALUE("1,234.5")', 1234.5], ['=VALUE("12%")', 0.12], ['=VALUE("$5")', 5], ['=N("x")', 0], ['=T(1)', ''],
    ['=TEXT(0.5,"0%")', '50%'], ['=TEXT(1234.5,"#,##0.00")', '1,234.50'], ['=TEXT(-1,"0;(0)")', '(1)'], ['=FIXED(1234.567,1)', '1,234.6'],
  ],
  'text and comparison': [
    ['=UPPER("straße")', 'STRASSE'], ['=EXACT("a","A")', false], ['="a"="A"', true], ['="10"<"9"', true], ['=10<"9"', true],
    ['=SEARCH("B","abc")', 2], ['=SUBSTITUTE("aaa","a","b",2)', 'aba'], ['=MATCH("b*",{"a","bc"},0)', 2],
  ],
  'lookups, arrays and spills': [
    ['=SUM({1,2;3,4})', 10], ['=ROWS(SEQUENCE(3))', 3], ['=SUMPRODUCT((B1:B3>1)*B1:B3)', 2], ['=COUNTIF(B1:B3,">1")', 1], ['=SUMIF(B1:B3,"<>2")', 1],
    ['=XLOOKUP(5,B1:B3,B1:B3,"none")', 'none'], ['=XMATCH(2,B1:B3)', 2], ['=INDEX(B1:B3,2)', 2], ['=SUM(FILTER(B1:B3,B1:B3>0))', 3],
    ['=FILTER(B1:B3,B1:B3>9)', '#CALC!'], ['=TAKE(SEQUENCE(5),-1)', 5], ['=I1', '#SPILL!'], ['=ROW(INDIRECT("A5"))', 5], ['=SUM(OFFSET(B1,0,0,2,1))', 3], ['=ISFORMULA(D1)', true],
  ],
  'names and structured references': [
    ['=Rate*2', 1], ['=SUM(T[Qty])', 6], ['=T[[#Headers],[Qty]]', 'Qty'], ['=ROWS(T[#Data])', 3], ['=Missing*2', '#NAME?'],
  ],
};

describe('formula edge cases match Excel', () => {
  for (const [group, cases] of Object.entries(CASES)) {
    it(group, () => {
      const { at } = workbookWith(cases.map(c => c[0]));
      const wrong = cases.map(([f, want], i) => ({ f, want, got: shown(at(i)) })).filter(({ want, got }) => (typeof want === 'number' && typeof got === 'number' ? Math.abs(want - got) > 1e-9 : want !== got));
      expect(wrong).toEqual([]);
    });
  }
});

describe('circular references', () => {
  it('shows #CIRC! when iterative calculation is off (Excel shows 0 with a warning)', () => {
    const sh = createSheet('S', [['=A2+1'], ['=A1+1']]);
    const eng = new CalcEngine({ ...createWorkbook(), sheets: [sh] });
    expect(shown(eng.getValue(sh.id, 0, 0))).toBe('#CIRC!');
  });
  it('settles with iterative calculation on', () => {
    const sh = createSheet('S', [['=A2/2+1'], ['=A1']]);
    const wb = createWorkbook();
    const eng = new CalcEngine({ ...wb, sheets: [sh], settings: { ...wb.settings, calc: { iterate: true, maxIterations: 100, maxChange: 0.0001 } } as Workbook['settings'] });
    expect(eng.getValue(sh.id, 0, 0) as number).toBeCloseTo(2, 2);
  });
});

describe('SUBTOTAL and AGGREGATE over hidden and filtered rows', () => {
  const data = (): Raw[][] => [['Region', 'Sales'], ['North', 10], ['South', 20], ['North', 30], ['East', 40], [], ['=SUBTOTAL(9,B2:B5)', '=SUBTOTAL(109,B2:B5)', '=AGGREGATE(9,5,B2:B5)', '=AGGREGATE(9,4,B2:B5)', '=SUM(B2:B5)']];
  const totals = (eng: CalcEngine, sid: string) => [0, 1, 2, 3, 4].map(c => eng.getValue(sid, 6, c));

  it('109 and AGGREGATE option 5 leave out rows hidden by hand; 9 and option 4 keep them', () => {
    const sh = createSheet('S', data());
    let wb: Workbook = { ...createWorkbook(), sheets: [sh] };
    const eng = new CalcEngine(wb);
    expect(totals(eng, sh.id)).toEqual([100, 100, 100, 100, 100]);
    wb = { ...wb, sheets: [{ ...sh, hiddenRows: { 2: true } }] };
    eng.update(wb);
    expect(totals(eng, sh.id)).toEqual([100, 80, 80, 100, 100]);
    wb = { ...wb, sheets: [{ ...wb.sheets[0], hiddenRows: {} }] };
    eng.update(wb);
    expect(totals(eng, sh.id)).toEqual([100, 100, 100, 100, 100]);
  });

  it('every SUBTOTAL code leaves out rows the filter hides, and follows the filter as it changes', () => {
    const sh = createSheet('S', data());
    let wb: Workbook = { ...createWorkbook(), sheets: [sh] };
    const eng = new CalcEngine(wb);
    wb = { ...wb, sheets: [{ ...sh, filter: { range: { r1: 0, c1: 0, r2: 4, c2: 1 }, criteria: { 0: { kind: 'values', values: ['North'] } } } }] };
    eng.update(wb);
    expect(totals(eng, sh.id)).toEqual([40, 40, 40, 100, 100]);
    wb = { ...wb, sheets: [{ ...wb.sheets[0], filter: undefined }] };
    eng.update(wb);
    expect(totals(eng, sh.id)).toEqual([100, 100, 100, 100, 100]);
  });

  it('a grand total skips nested SUBTOTAL and AGGREGATE cells', () => {
    const sh = createSheet('S', [[10], [20], ['=SUBTOTAL(9,A1:A2)'], [5], ['=AGGREGATE(9,0,A4)'], ['=SUBTOTAL(9,A1:A5)'], ['=AGGREGATE(9,4,A1:A5)']]);
    const eng = new CalcEngine({ ...createWorkbook(), sheets: [sh] });
    expect(eng.getValue(sh.id, 5, 0)).toBe(35);
    expect(eng.getValue(sh.id, 6, 0)).toBe(70);
  });
});

describe('results stay right when a range is read by many formulas', () => {
  // lookups into the same block are read once per change; an edit or a spill into the block must show
  const build = () => {
    const table: Raw[][] = [];
    for (let i = 0; i < 100; i++) table.push([`K${i}`, i * 10]);
    const rows: Raw[][] = [];
    for (let i = 0; i < 50; i++) rows.push([`K${i}`, `=XLOOKUP(A${i + 1},T!$A$1:$A$120,T!$B$1:$B$120,"none")`]);
    rows[60] = ['K110', '=XLOOKUP(A61,T!$A$1:$A$120,T!$B$1:$B$120,"none")'];
    return { ...createWorkbook(), sheets: [createSheet('S', rows), createSheet('T', table)] } as Workbook;
  };
  it('follows an edit inside the looked-up block', () => {
    let wb = build();
    const eng = new CalcEngine(wb);
    const sid = wb.sheets[0].id;
    expect(eng.getValue(sid, 7, 1)).toBe(70);
    const t = wb.sheets[1];
    const rows = t.rows.map(r => [...r]);
    rows[7][1] = 777;
    wb = { ...wb, sheets: [wb.sheets[0], { ...t, rows }] };
    eng.update(wb);
    expect(eng.getValue(sid, 7, 1)).toBe(777);
    expect(eng.getValue(sid, 8, 1)).toBe(80);
  });
  it('follows a spill that fills blank cells of the block', () => {
    let wb = build();
    const eng = new CalcEngine(wb);
    const sid = wb.sheets[0].id;
    expect(eng.getValue(sid, 60, 1)).toBe('none');
    const t = wb.sheets[1];
    const rows = t.rows.map(r => [...r]);
    rows[110] = ['=VSTACK("K110")', 1234];
    wb = { ...wb, sheets: [wb.sheets[0], { ...t, rows }] };
    eng.update(wb);
    expect(eng.getValue(sid, 60, 1)).toBe(1234);
  });
});
