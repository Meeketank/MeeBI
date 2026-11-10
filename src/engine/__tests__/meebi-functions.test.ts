import { describe, it, expect } from 'vitest';
import JSZip from 'jszip';
import { CalcEngine } from '../calc';
import { createWorkbook, createSheet } from '../workbook';
import { Matrix } from '../formula/evaluator';
import { dateToSerial } from '../values';
import { FUNCTION_HELP } from '../formula/help';
import type { Workbook } from '../types';
import { exportXlsx } from '../../io/exporter';
import { importSpreadsheet, mergeImport } from '../../io/importer';
import { usesNonExcel } from '../../io/xlsxFormulas';

const ROWS = [
  ['Customer', 'Region', 'Revenue', 'Units'],
  ['ACME Limited', 'North', 100, 10],
  ['Globex Corporation', 'South', 250, 20],
  ['Initech', 'North', 300, 35],
  ['Umbrella Corp', 'East', 50, 4],
  ['Stark Industries', 'North', 5000, 40],
];

function engine(rows: unknown[][] = ROWS) {
  const wb: Workbook = { ...createWorkbook(), sheets: [createSheet('S', rows as never)] };
  const e = new CalcEngine(wb);
  const sid = wb.sheets[0].id;
  const ev = (f: string) => { const r = e.evaluateFormula(f, sid, 50, 50); return r instanceof Matrix ? r.rows : r; };
  return { e, sid, ev, wb };
}

describe('MeeBI-only functions', () => {
  const { ev } = engine();

  it('looks up names despite typos, case and suffixes', () => {
    expect(ev('=FUZZYLOOKUP("Acme Ltd",A2:A6,C2:C6)')).toBe(100);
    expect(ev('=FUZZYLOOKUP("globex corp",A2:A6,C2:C6)')).toBe(250);
    expect(ev('=FUZZYMATCH("Initech Inc",A2:A6)')).toBe(3);
    expect((ev('=FUZZYLOOKUP("Zzzzqq",A2:A6,C2:C6)') as { code?: string }).code).toBe('#N/A');
    expect(ev('=LEVENSHTEIN("kitten","sitting")')).toBe(3);
    expect(ev('=SIMILARITY("same","same")')).toBe(1);
  });

  it('gives conditional statistics Excel lacks', () => {
    expect(ev('=MEDIANIFS(C2:C6,B2:B6,"North")')).toBe(300);
    expect(ev('=COUNTUNIQUEIFS(B2:B6,C2:C6,">=100")')).toBe(2);
    expect(ev('=PERCENTILEIFS(C2:C6,0.5,B2:B6,"North")')).toBe(300);
    expect(ev('=ISOUTLIER(5000,C2:C6)')).toBe(true);
    expect(ev('=ISOUTLIER(250,C2:C6)')).toBe(false);
    expect(ev('=OUTLIERS(C2:C6)')).toEqual([[5000]]);
  });

  it('spills running totals, shares and growth', () => {
    expect(ev('=RUNNINGTOTAL(D2:D6)')).toEqual([[10], [30], [65], [69], [109]]);
    expect(ev('=MOVINGAVG(D2:D4,2,TRUE)')).toEqual([[10], [15], [27.5]]);
    const share = ev('=PERCENTOFTOTAL(D2:D3)') as number[][];
    expect(share[0][0]).toBeCloseTo(1 / 3);
    const g = ev('=GROWTHSERIES(D2:D3)') as unknown[][];
    expect(g[1][0]).toBeCloseTo(1);
  });

  it('writes numbers in words, with lakh and crore for rupees', () => {
    expect(ev('=SPELLNUMBER(1250.5,"INR")')).toBe('One thousand two hundred fifty rupees and fifty paise only');
    expect(ev('=SPELLNUMBER(12345678,"INR")')).toBe('One crore twenty-three lakh forty-five thousand six hundred seventy-eight rupees only');
    expect(ev('=SPELLNUMBER(42)')).toBe('Forty-two');
    expect(ev('=SPELLNUMBER(0.1+0.2)')).toBe('Zero point three');
  });

  it('cleans and reads text', () => {
    expect(ev('=EXTRACTNUMBER("Qty: 1,250 units")')).toBe(1250);
    expect(ev('=EXTRACTEMAIL("mail me at a.b@x.co please")')).toBe('a.b@x.co');
    expect(ev('=ISEMAIL("nope@")')).toBe(false);
    expect(ev('=SLUG("Café Menu 2025")')).toBe('cafe-menu-2025');
    expect(ev('=INITIALS("meeket tank")')).toBe('MT');
    expect(ev('=WORDCOUNT("one two  three")')).toBe(3);
  });

  it('handles fiscal quarters, period starts and business maths', () => {
    expect(ev('=QUARTER(DATE(2025,5,10))')).toBe(2);
    expect(ev('=QUARTER(DATE(2025,5,10),4)')).toBe(1);
    expect(ev('=QUARTER(DATE(2025,2,10),4)')).toBe(4);
    expect(ev('=MONTHSTART(DATE(2025,5,10))')).toBe(dateToSerial(2025, 5, 1));
    expect(ev('=WEEKSTART(DATE(2025,5,14))')).toBe(dateToSerial(2025, 5, 12));
    expect(ev('=AGE(DATE(1990,6,15),DATE(2025,6,14))')).toBe(34);
    expect(ev('=DATEDIFF(DATE(2025,1,1),DATE(2025,3,1),"months")')).toBe(2);
    expect(ev('=BREAKEVEN(1000,25,5)')).toBe(50);
    expect(ev('=PAYBACK({-100,40,40,40})')).toBeCloseTo(2.5);
    expect(ev('=VARIANCEPCT(120,100)')).toBeCloseTo(0.2);
  });

  it('documents every function in the formula help', () => {
    const names = new Set(Object.keys(FUNCTION_HELP));
    for (const n of ['FUZZYLOOKUP', 'SPELLNUMBER', 'MEDIANIFS', 'RUNNINGTOTAL', 'QUARTER', 'PAYBACK']) expect(names.has(n)).toBe(true);
  });
});

describe('MeeBI-only functions in Excel files', () => {
  it('saves the result for Excel and brings the formula back on reopening', async () => {
    let wb = createWorkbook('f');
    const sh = createSheet('Calc', [['Acme Limited', 1250.5, '=SPELLNUMBER(B1,"INR")'], ['Globex', 10, '=FUZZYLOOKUP("acme ltd",A1:A2,B1:B2)'], [null, 20, '=RUNNINGTOTAL(B2:B3)'], [null, null, null], [null, null, '=SUM(B1:B3)']]);
    wb = { ...wb, sheets: [sh] };
    const eng = new CalcEngine(wb);
    expect(usesNonExcel('SPELLNUMBER(B1,"INR")')).toBe(true);
    expect(usesNonExcel('SUM(B1:B3)')).toBe(false);
    const buf = new Uint8Array(await (await exportXlsx(wb, eng)).arrayBuffer());
    const xml = await (await JSZip.loadAsync(buf)).file('xl/worksheets/sheet1.xml')!.async('string');
    expect(xml).toContain('DUMMYFUNCTION');
    expect(xml).not.toMatch(/<f[^>]*>SPELLNUMBER/);
    expect(xml).toContain('SUM(B1:B3)');
    const back = mergeImport(createWorkbook(), importSpreadsheet(buf), true);
    const e2 = new CalcEngine(back);
    const s2 = back.sheets[0];
    expect(e2.getValue(s2.id, 0, 2)).toBe('One thousand two hundred fifty rupees and fifty paise only');
    expect(e2.getValue(s2.id, 1, 2)).toBe(1250.5);
    expect(e2.getValue(s2.id, 2, 2)).toBe(10);
    expect(e2.getValue(s2.id, 3, 2)).toBe(30);
  });
});
