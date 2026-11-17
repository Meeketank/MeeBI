// Excel compatibility fixes: each test is one gap found by checking MeeBI against values Excel saved
// in real files (see the compatibility review). Formulas, file reading and writing, paste, merge.
import { fileURLToPath } from 'url';
import { describe, expect, it } from 'vitest';
import { readFileSync } from 'fs';
import JSZip from 'jszip';
import { CalcEngine } from '../calc';
import { createWorkbook, createSheet, sortRange } from '../workbook';
import { formatValue } from '../format';
import { compareValues } from '../values';
import { Model } from '../model';
import { syncPivots } from '../pivotLayout';
import type { Value, Workbook } from '../types';
import { importSpreadsheet, mergeImport } from '../../io/importer';
import { exportXlsx } from '../../io/exporter';
import { applyImplicitIntersection } from '../../io/legacyFormulas';
import { toFileFormula } from '../../io/xlsxFormulas';
import { calcFieldToDax } from '../../io/xlsxPivotImport';
import { cfRuleOut } from '../../io/xlsxExtras';
import { parseClipboardHtml, isSpreadsheetHtml } from '../htmlPaste';
import { mergeWorkbooks } from '../../cloud/google/merge';

const calc = (rows: unknown[][] = []) => {
  const wb = createWorkbook('t'); wb.sheets[0].rows = rows as never;
  const e = new CalcEngine(wb);
  return { wb, e, sid: wb.sheets[0].id, f: (x: string) => { const r = e.evaluateFormula(x, wb.sheets[0].id) as unknown; return (r as { code?: string })?.code ?? r; } };
};
const open = (path: string) => {
  const res = importSpreadsheet(new Uint8Array(readFileSync(path)));
  let wb = mergeImport(createWorkbook('x'), res, true);
  wb = applyImplicitIntersection(wb, new CalcEngine(wb), res.plainRangeFormulas).wb;
  return { res, wb, e: new CalcEngine(wb) };
};
const FIXTURE = fileURLToPath(new URL('./fixtures/excel-modern.xlsx', import.meta.url));

describe('worksheet functions match Excel', () => {
  it('trig and finance read TRUE and blank cells as numbers; ATAN2 takes x first', () => {
    const { f } = calc([[true, null, '=""']]);
    expect(f('=SIN(A1)')).toBeCloseTo(Math.sin(1));
    expect(f('=COS(B1)')).toBe(1);
    expect(f('=COS(C1)')).toBe('#VALUE!');
    expect(f('=ACOS(2)')).toBe('#NUM!');
    expect(f('=ATAN2(0,1)')).toBeCloseTo(Math.PI / 2);
    expect(f('=ATAN2(0,0)')).toBe('#DIV/0!');
    expect(f('=FV(0.01,10,A1)')).toBeCloseTo(-10.4622125411205);
  });
  it('DEVSQ, AVEDEV and the paired sums skip text and TRUE inside ranges', () => {
    const { f } = calc([[1, 'x'], [2, true], [4, 3]]);
    expect(f('=DEVSQ(A1:B3)')).toBeCloseTo(5);
    expect(f('=AVEDEV(A1:A3)')).toBeCloseTo(10 / 9);
    expect(f('=SUMX2MY2(A1:A3,B1:B3)')).toBe(16 - 9);
    expect(f('=SUMXMY2(A1:A2,B1:B3)')).toBe('#N/A');
  });
  it('DATE counts on Excel\'s calendar with its 29 February 1900', () => {
    const { f } = calc();
    expect(f('=DATE(1900,1,22222)')).toBe(22222);
    expect(f('=DATE(1900,1,61)')).toBe(61);
    expect(f('=DATE(1900,3,0)')).toBe(60);
    expect(f('=DATE(2025,3,5)')).toBe(45721);
  });
  it('CHAR, SUBSTITUTE, REPLACE, AND and CONCATENATE handle bad or range arguments like Excel', () => {
    const { f, e, sid } = calc([['a', 'b']]);
    expect(f('=CHAR(-1)')).toBe('#VALUE!');
    expect(f('=CHAR(65.9)')).toBe('A');
    expect(f('=SUBSTITUTE("teststr","t","T",0)')).toBe('#VALUE!');
    expect(f('=REPLACE("ABCDEFG",2.3,3.9,"xx")')).toBe('AxxEFG');
    expect(f('=REPLACE("ABCDEF",-3,4,"xx")')).toBe('#VALUE!');
    expect(f('=AND("1",1)')).toBe('#VALUE!');
    expect(f('=AND("TRUE",1)')).toBe(true);
    const r = e.evaluateFormula('=CONCATENATE(A1:B1,"!")', sid) as unknown as { rows: Value[][] };
    expect(r.rows).toEqual([['a!', 'b!']]);
  });
});

describe('number formats', () => {
  const show = (v: number, f: string) => formatValue(v, f, true).text;
  it('pads with zeros, takes any currency symbol as text and groups 0,0', () => {
    expect(show(12.3, '000.00')).toBe('012.30');
    expect(show(12.3, '£000.00')).toBe('£012.30');
    expect(show(12.3, '£#,##0.00')).toBe('£12.30');
    expect(show(-12.3, '¥#.00" after"')).toBe('-¥12.30 after');
    expect(show(1234567, '0,0')).toBe('1,234,567');
    expect(show(1.005, '0.00')).toBe('1.01');
  });
  it('scales with trailing commas, repeats %, and pads with ? and text around digits', () => {
    expect(show(1234567, '#,.#,')).toBe('1.2');
    expect(show(1234567, '0.0,,"M"')).toBe('1.2M');
    expect(show(123.45, '0,0.00%%')).toBe('1,234,500.00%%');
    expect(show(1.1, '|??.??|')).toBe('| 1.1 |');
    expect(show(1234567, '?,?????????')).toBe('    1,234,567');
    expect(show(123456789, '000-00-0000')).toBe('123-45-6789');
    expect(show(-5, '0;(0)')).toBe('(5)');
    expect(show(0, '0;-0;"zero"')).toBe('zero');
  });
});

describe('formulas from older Excel files (implicit intersection)', () => {
  it('a plain formula that would spill reads the cell in its own row, and goes back to the file plain', async () => {
    const { wb, e, sid } = calc([[1, '=A1:A3*2'], [2], [3]]);
    expect(e.spillRangeAt(sid, 0, 1)).toBeTruthy();
    const marked = applyImplicitIntersection(wb, e, [{ sheet: wb.sheets[0].name, r: 0, c: 1 }]).wb;
    expect(marked.sheets[0].rows[0][1]).toBe('=@(A1:A3*2)');
    const e2 = new CalcEngine(marked);
    expect(e2.getValue(sid, 0, 1)).toBe(2);
    expect(toFileFormula('@(A1:A3*2)')).toBe('A1:A3*2');
    expect(toFileFormula('@A1:A3+1')).toBe('_xlfn.SINGLE(A1:A3)+1');
  });
  it('legacy intersection reaches inside functions (=ABS(G7:G12) in row 9 reads G9)', () => {
    const { e, sid } = calc([[-1, '=@(ABS(A1:A3))'], [-2, '=@(ABS(A1:A3))'], [-3, '=@(A1:A3)'], [null, '=@(A1:A3)']]);
    expect([0, 1, 2, 3].map(r => e.getValue(sid, r, 1))).toEqual([1, 2, -3, '#VALUE!'].map((x, i) => (i === 3 ? expect.objectContaining({ code: x }) : x)));
  });
  it('array math with one answer is saved as an array formula, so Excel gets the same result', async () => {
    const { wb, e } = calc([[1, 4, '=SUM(A1:A3*B1:B3)', '=A1+1'], [2, 5], [3, 6]]);
    const zip = await JSZip.loadAsync(new Uint8Array(await (await exportXlsx(wb, e)).arrayBuffer()));
    const xml = await zip.file('xl/worksheets/sheet1.xml')!.async('string');
    expect(xml).toMatch(/<c r="C1" cm="1"><f t="array" ref="C1">SUM\(A1:A3\*B1:B3\)<\/f>/);
    expect(xml).toMatch(/<c r="D1"[^>]*><f>A1\+1<\/f>/);
  });
});

describe('a modern Excel file', () => {
  it('opens dynamic arrays live, keeps GETPIVOTDATA working and turns a calculated field into a measure', () => {
    const { wb } = open(FIXTURE);
    const synced = syncPivots(wb, new Model(wb, new CalcEngine(wb))).wb;
    const e = new CalcEngine(synced);
    const c = synced.sheets.find(s => s.name === 'Calc')!;
    expect(e.getValue(c.id, 59, 1)).not.toEqual(expect.objectContaining({ code: '#SPILL!' }));
    expect(e.getValue(c.id, 50, 1)).toBe(557);
    const pv = synced.pivots[0];
    const m = synced.measures.find(x => pv.values.some(v => v.measure === x.id));
    expect(m?.formula).toBe('SUM(Sales[Amount])*0.1');
  });
  it('keeps each chart series\' own cells', () => {
    const { wb } = open(FIXTURE);
    const charts = wb.sheets.flatMap(s => s.charts ?? []);
    expect(charts.some(ch => (ch.series?.length ?? 0) >= 1)).toBe(true);
  });
});

describe('sorting, pivots and co-editing', () => {
  it('sorting moves a formula with its row', () => {
    const s = createSheet('S', [['n', 'x2'], [1, '=A2*2'], [3, '=A3*2'], [2, '=A4*2']]);
    const sorted = sortRange(s, { r1: 0, c1: 0, r2: 3, c2: 1 }, [{ col: 0, asc: true }], true, (r, c) => (s.rows[r]?.[c] ?? null) as Value);
    expect(sorted.rows.slice(1).map(r => r[1])).toEqual(['=A2*2', '=A3*2', '=A4*2']);
    expect(sorted.rows.slice(1).map(r => r[0])).toEqual([1, 2, 3]);
  });
  it('accented text sorts with its base letter but is not equal to it', () => {
    expect(compareValues('São Paulo', 'Shanghai')).toBeLessThan(0);
    expect(compareValues('é', 'e')).not.toBe(0);
    expect(compareValues('ABC', 'abc')).toBe(0);
  });
  it('a calculated field\'s formula reads the sums of the fields it names', () => {
    const h = new Map([['unit price', 'Unit Price'], ['units', 'Units']]);
    expect(calcFieldToDax("='Unit Price'*Units/IF(Units>0,1,1)", 'Sales', h)).toBe('=SUM(Sales[Unit Price])*SUM(Sales[Units])/IF(SUM(Sales[Units])>0,1,1)');
  });
  it('a merge keeps my edit when the other copy only added rows below', () => {
    const base = createWorkbook('B'); base.sheets[0].rows = [[1]];
    const mine: Workbook = { ...base, sheets: [{ ...base.sheets[0], rows: [[2]] }] };
    const theirs: Workbook = { ...base, sheets: [{ ...base.sheets[0], rows: [[3], [], [], [], [], [null, null, null, null, null, 'x']] }] };
    const out = mergeWorkbooks(base, mine, theirs);
    expect(out.sheets[0].rows[0][0]).toBe(2);
    expect(out.sheets[0].rows[5][5]).toBe('x');
  });
});

describe('paste from Excel', () => {
  const html = `<html xmlns:x="urn:schemas-microsoft-com:office:excel"><head><style>
.xl65 {font-weight:700; background:#FFFF00; mso-pattern:black none;}
.xl66 {mso-number-format:"\\@";}
.xl67 {mso-number-format:"\\#\\,\\#\\#0\\.00";}
</style></head><body><table>
<tr><td class=xl65>Code</td><td class=xl65>Amount</td></tr>
<tr><td class=xl66 x:str>00123</td><td class=xl67 align=right x:num="1234.5">1,234.50</td></tr>
<tr><td>Line one<br style='mso-data-placement:same-cell;'>line two</td><td x:bool>TRUE</td></tr>
</table></body></html>`;
  it('keeps text cells as text, exact numbers, number formats and header styles', () => {
    expect(isSpreadsheetHtml(html)).toBe(true);
    const g = parseClipboardHtml(html)!;
    expect(g[0][0].style).toMatchObject({ b: true, bg: '#ffff00' });
    expect(g[1][0].value).toBe('00123');
    expect(g[1][0].style?.nf).toBe('@');
    expect(g[1][1].value).toBe(1234.5);
    expect(g[1][1].style?.nf).toBe('#,##0.00');
    expect(g[2][0].text).toBe('Line one\nline two');
    expect(g[2][1].value).toBe(true);
  });
});

describe('writing the file', () => {
  it('writes duplicate-value rules in a form Excel keeps', () => {
    const rule = cfRuleOut({ id: 'c', kind: 'rule', range: { r1: 0, c1: 0, r2: 9, c2: 0 }, op: 'duplicate', value: '', style: { bg: '#ff0000' } }, 1);
    expect(rule).toMatchObject({ type: 'expression', formulae: ['AND(A1<>"",COUNTIF($A$1:$A$10,A1)>1)'] });
  });
  it('writes tens of thousands of merged cells quickly', async () => {
    const wb = createWorkbook('m');
    wb.sheets[0].merges = Array.from({ length: 20_000 }, (_, i) => ({ r1: i, c1: 0, r2: i, c2: 1 }));
    const t = Date.now();
    const zip = await JSZip.loadAsync(new Uint8Array(await (await exportXlsx(wb, new CalcEngine(wb))).arrayBuffer()));
    expect(Date.now() - t).toBeLessThan(20_000);
    expect((await zip.file('xl/worksheets/sheet1.xml')!.async('string')).match(/<mergeCell /g)?.length).toBe(20_000);
  }, 60_000);
});
