import { describe, it, expect } from 'vitest';
import { createWorkbook, createSheet } from '../workbook';
import { CalcEngine } from '../calc';
import { exportXlsx } from '../../io/exporter';
import { importSpreadsheet, mergeImport } from '../../io/importer';
import { exportXls, bytesToBase64 } from '../../io/xlsxExtras';
import JSZip from 'jszip';
import type { Workbook } from '../types';

function book(): Workbook {
  const wb = createWorkbook('t');
  const sh = createSheet('Report', [['Region', 'Sales'], ['North', 120], ['South', 80], ['East', '=B2+B3']]);
  sh.tabColor = '#e11d48';
  sh.pageSetup = { orientation: 'landscape', paper: 'a4', margins: 'narrow', fit: 'width', gridlines: true, center: true, repeatRows: 1, area: { r1: 0, c1: 0, r2: 3, c2: 1 }, footer: { c: 'Page &[Page] of &[Pages]' } };
  sh.condFormats = [
    { id: 'a', kind: 'rule', range: { r1: 1, c1: 1, r2: 3, c2: 1 }, op: 'gt', value: '100', style: { b: true, bg: '#fecaca' } },
    { id: 'b', kind: 'scale', range: { r1: 1, c1: 1, r2: 3, c2: 1 }, min: '#ffffff', max: '#22c55e' },
    { id: 'c', kind: 'bar', range: { r1: 1, c1: 1, r2: 3, c2: 1 }, color: '#3b82f6' },
    { id: 'd', kind: 'rule', range: { r1: 1, c1: 0, r2: 3, c2: 0 }, op: 'top10', value: '2', style: { fc: '#1d4ed8' } },
  ];
  sh.protected = true;
  sh.unlocked = { '1:1': true };
  return { ...wb, sheets: [sh] };
}

async function roundTrip(wb: Workbook) {
  const blob = await exportXlsx(wb, new CalcEngine(wb));
  const buf = new Uint8Array(await blob.arrayBuffer());
  return { buf, res: importSpreadsheet(buf), type: blob.type };
}

describe('Excel round trips', () => {
  it('keeps tab colour, print setup, conditional formats and protection', async () => {
    const { res } = await roundTrip(book());
    const s = res.sheets[0];
    expect(s.tabColor).toBe('#e11d48');
    expect(s.pageSetup).toMatchObject({ orientation: 'landscape', paper: 'a4', margins: 'narrow', fit: 'width', gridlines: true, center: true, repeatRows: 1, area: { r1: 0, c1: 0, r2: 3, c2: 1 }, footer: { c: 'Page &[Page] of &[Pages]' } });
    expect(s.protected).toBe(true);
    const cfs = s.condFormats.map(({ id: _id, ...rest }) => rest);
    expect(cfs).toEqual(expect.arrayContaining([
      { kind: 'rule', range: { r1: 1, c1: 1, r2: 3, c2: 1 }, op: 'gt', value: '100', value2: undefined, style: { b: true, bg: '#fecaca' } },
      { kind: 'scale', range: { r1: 1, c1: 1, r2: 3, c2: 1 }, min: '#ffffff', mid: undefined, max: '#22c55e' },
      { kind: 'bar', range: { r1: 1, c1: 1, r2: 3, c2: 1 }, color: '#3b82f6' },
      { kind: 'rule', range: { r1: 1, c1: 0, r2: 3, c2: 0 }, op: 'top10', value: '2', style: { fc: '#1d4ed8' } },
    ]));
  });

  it('writes the VBA project of an .xlsm back into the export', async () => {
    const vba = bytesToBase64(new Uint8Array([0xd0, 0xcf, 0x11, 0xe0, 1, 2, 3]));
    const { buf, res, type } = await roundTrip({ ...book(), vbaProject: vba });
    expect(type).toBe('application/vnd.ms-excel.sheet.macroenabled.12');
    const zip = await JSZip.loadAsync(buf);
    expect([...await zip.file('xl/vbaProject.bin')!.async('uint8array')]).toEqual([0xd0, 0xcf, 0x11, 0xe0, 1, 2, 3]);
    expect(await zip.file('[Content_Types].xml')!.async('string')).toContain('macroEnabled.main+xml');
    expect(res.vbaProject).toBe(vba);
    expect(res.warnings.some(w => /VBA macros/.test(w))).toBe(true);
    expect(mergeImport(createWorkbook('x'), res, true).vbaProject).toBe(vba);
  });

  it('writes an .xls that opens again with its values (the .xls writer stores formula results)', async () => {
    const wb = book();
    const eng = new CalcEngine(wb);
    const bytes = await exportXls(wb, (sh, r, c) => eng.getValue(sh.id, r, c), (_sh, _r, _c, raw) => raw);
    expect([...bytes.slice(0, 4)]).toEqual([0xd0, 0xcf, 0x11, 0xe0]);   // the old Office file signature
    const back = importSpreadsheet(new Uint8Array(bytes)).sheets[0];
    expect(back.rows.slice(0, 4)).toEqual([['Region', 'Sales'], ['North', 120], ['South', 80], ['East', 200]]);
  });
});
