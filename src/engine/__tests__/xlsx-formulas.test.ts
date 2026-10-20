import { describe, it, expect } from 'vitest';
import JSZip from 'jszip';
import { createWorkbook, createSheet } from '../workbook';
import { CalcEngine } from '../calc';
import { exportXlsx } from '../../io/exporter';
import { importSpreadsheet, mergeImport } from '../../io/importer';
import { toFileFormula, fromFileFormula } from '../../io/xlsxFormulas';

describe('formulas in Excel files', () => {
  it('adds the prefixes Excel needs for newer functions and LAMBDA names', () => {
    expect(toFileFormula('XLOOKUP(A1,B:B,C:C)')).toBe('_xlfn.XLOOKUP(A1,B:B,C:C)');
    expect(toFileFormula('SORT(FILTER(A1:A9,B1:B9>0))')).toBe('_xlfn._xlws.SORT(_xlfn._xlws.FILTER(A1:A9,B1:B9>0))');
    expect(toFileFormula('LET(x,2,y,x*3,x+y)')).toBe('_xlfn.LET(_xlpm.x,2,_xlpm.y,_xlpm.x*3,_xlpm.x+_xlpm.y)');
    expect(toFileFormula('MAP(A1:A3,LAMBDA(v,v*2))')).toBe('_xlfn.MAP(A1:A3,_xlfn.LAMBDA(_xlpm.v,_xlpm.v*2))');
    expect(toFileFormula('SUM(1;2)+SUM({1;2})')).toBe('SUM(1,2)+SUM({1;2})');
    expect(toFileFormula('VLOOKUP(A1,"_xlfn.x",2,FALSE)')).toBe('VLOOKUP(A1,"_xlfn.x",2,FALSE)');
    expect(fromFileFormula('_xlfn.LET(_xlpm.x,2,_xlpm.x+1)')).toBe('LET(x,2,x+1)');
  });

  it('round trips spilling formulas, named LAMBDAs and constants', async () => {
    let wb = createWorkbook('f');
    const sh = createSheet('Calc', [['=SEQUENCE(4)', '=DOUBLE(B3)', '=XLOOKUP(3,A1:A4,A1:A4)'], [null, null, '=LET(x,5,x*Rate)'], [null, 21]]);
    wb = { ...wb, sheets: [sh], names: [{ name: 'DOUBLE', ref: 'LAMBDA(n,n*2)', comment: 'Twice a number' }, { name: 'Rate', ref: '0.5' }, { name: 'Block', ref: 'Calc!$A$1:$A$4' }] };
    const eng = new CalcEngine(wb);
    expect(eng.getValue(sh.id, 0, 1)).toBe(42);   // named LAMBDA from the Name Manager
    expect(eng.getValue(sh.id, 1, 2)).toBe(2.5);
    const blob = await exportXlsx(wb, eng);
    const buf = new Uint8Array(await blob.arrayBuffer());
    const zip = await JSZip.loadAsync(buf);
    const xml = await zip.file('xl/worksheets/sheet1.xml')!.async('string');
    expect(xml).toMatch(/<c r="A1"[^>]*cm="1"[^>]*><f t="array" ref="A1:A4">_xlfn.SEQUENCE\(4\)<\/f>/);
    expect(xml).toMatch(/<c r="A3"[^>]*><v>3<\/v>/);   // spilled values are cached
    expect(xml).toContain('_xlfn.XLOOKUP(3,A1:A4,A1:A4)');
    expect(xml).toContain('_xlfn.LET(_xlpm.x,5,_xlpm.x*Rate)');
    expect(zip.file('xl/metadata.xml')).toBeTruthy();
    const book = await zip.file('xl/workbook.xml')!.async('string');
    expect(book).toContain('<definedName name="DOUBLE" comment="Twice a number">_xlfn.LAMBDA(_xlpm.n,_xlpm.n*2)</definedName>');
    expect(book).toContain('<definedName name="Rate">0.5</definedName>');
    expect(book).toContain('fullCalcOnLoad="1"');
    const back = mergeImport(createWorkbook(), importSpreadsheet(buf), true);
    expect(back.names).toEqual(expect.arrayContaining([{ name: 'DOUBLE', ref: 'LAMBDA(n,n*2)' }, { name: 'Rate', ref: '0.5' }]));
    const s = back.sheets[0];
    expect(s.rows[0][0]).toBe('=SEQUENCE(4)');
    expect(s.rows[1][2]).toBe('=LET(x,5,x*Rate)');
    const e2 = new CalcEngine(back);
    expect(e2.getValue(s.id, 3, 0)).toBe(4);
    expect(e2.getValue(s.id, 0, 1)).toBe(42);
    expect(e2.getValue(s.id, 1, 2)).toBe(2.5);
  });
});
