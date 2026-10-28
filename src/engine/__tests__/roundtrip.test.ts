// Round trips: a workbook saved to a file and opened again should come back the same. Each test
// builds one workbook with the parts that file format can hold, saves it, opens it, and compares
// part by part, so a part that is lost or changed on the way shows up by name. What a format
// cannot hold is listed in docs/compatibility-and-limits.md.

import { describe, it, expect } from 'vitest';
import { CalcEngine } from '../calc';
import { createWorkbook, createSheet } from '../workbook';
import { exportXlsx, exportCsv } from '../../io/exporter';
import { importSpreadsheet, importCsv, mergeImport } from '../../io/importer';
import { workbookToBlob, workbookFromFile } from '../../io/persist';
import { charsToPx, pxToChars, ptToPx, pxToPt } from '../../io/xlsxUnits';
import type { Workbook, Sheet } from '../types';

function richWorkbook(): Workbook {
  const wb = createWorkbook('Round trip');
  const s = createSheet('Data', [
    ['Name', 'Qty', 'Price', 'Total', 'When'],
    ['Ann', 2, 3.5, '=B2*C2', 45366],
    ['Bob', 4, 1.25, '=B3*C3', 45367],
    [null, null, null, '=SUM(D2:D3)'],
    ['0012', '=1/0', true, 'line1\nline2', '=Tot*2'],
  ]);
  s.styles = {
    '0:0': { b: true, bg: '#FFFF00', fc: '#FF0000', ha: 'center', bd: { t: '#000000', b: '#000000' } },
    '1:4': { nf: 'dd/mm/yyyy' },
    '1:2': { nf: '#,##0.00 [$€-1]' },
    '2:2': { nf: '0.0%', i: true, wrap: true, fs: 14, ff: 'Arial' },
  };
  s.colWidths = { 0: 150, 3: 60 };
  s.rowHeights = { 0: 40 };
  s.hiddenCols = { 6: true };
  s.hiddenRows = { 2: true, 9: true };
  s.merges = [{ r1: 6, c1: 0, r2: 6, c2: 2 }];
  s.freeze = { rows: 1, cols: 1 };
  s.condFormats = [
    { id: 'cf1', kind: 'rule', range: { r1: 1, c1: 1, r2: 2, c2: 1 }, op: 'gt', value: '3', style: { bg: '#00FF00' } },
    { id: 'cf2', kind: 'scale', range: { r1: 1, c1: 2, r2: 2, c2: 2 }, min: '#FF0000', max: '#00FF00' },
  ];
  s.tabColor = '#3366FF';
  s.showGridlines = false;
  s.rowLevels = { 1: 1, 2: 1 };
  s.notes = { '1:0': 'Check with finance' };
  s.links = { '1:1': 'https://example.com' };
  s.validations = [{ id: 'v1', range: { r1: 1, c1: 0, r2: 9, c2: 0 }, rule: { kind: 'list', source: 'Ann,Bob' }, allowBlank: true, strict: true }];
  const s2 = createSheet('Other', [['=Data!D4*2', '=SUM(Data!B:B)']]);
  s2.hidden = true;
  return { ...wb, sheets: [s, s2], names: [{ name: 'Tot', ref: 'Data!$D$4' }] };
}

async function viaXlsx(wb: Workbook) {
  const blob = await exportXlsx(wb, new CalcEngine(wb));
  const res = importSpreadsheet(new Uint8Array(await blob.arrayBuffer()));
  return { back: mergeImport(createWorkbook(), res, true), res };
}

const lower = (o: Record<string, unknown>) => JSON.parse(JSON.stringify(o).toLowerCase());

describe('.xlsx round trip', () => {
  it('keeps values, formulas and their results', async () => {
    const wb = richWorkbook();
    const { back } = await viaXlsx(wb);
    const b = back.sheets[0];
    expect(b.rows.slice(0, 5)).toEqual(wb.sheets[0].rows.slice(0, 5));
    expect(back.sheets[1].rows).toEqual(wb.sheets[1].rows);
    const before = new CalcEngine(wb), after = new CalcEngine(back);
    for (const [si, r, c] of [[0, 1, 3], [0, 3, 3], [0, 4, 1], [0, 4, 4], [1, 0, 0], [1, 0, 1]]) {
      expect(after.getValue(back.sheets[si].id, r, c)).toEqual(before.getValue(wb.sheets[si].id, r, c));
    }
  });

  it('keeps formatting, including the file\'s own currency', async () => {
    const wb = richWorkbook();
    const { back, res } = await viaXlsx(wb);
    const b = back.sheets[0];
    // the linked cell gets the blue underline links have in Excel
    const { '1:1': link, ...rest } = b.styles;
    expect(link).toMatchObject({ u: true });
    expect(lower(rest)).toEqual(lower(wb.sheets[0].styles));
    expect(b.condFormats.map(({ id: _id, ...rest }) => lower(rest))).toEqual(wb.sheets[0].condFormats.map(({ id: _id, ...rest }) => lower(rest)));
    expect(b.tabColor?.toLowerCase()).toBe('#3366ff');
    expect(b.showGridlines).toBe(false);
    // a euro amount must never come back labelled as another currency; the report says it differs
    expect(b.styles['1:2'].nf).toContain('€');
    expect(res.report?.items.find(i => i.label === 'Currency formats in another currency')?.where).toEqual(['EUR']);
  });

  it('keeps sizes, hidden rows and columns, merges, panes and outline levels', async () => {
    const wb = richWorkbook();
    const { back } = await viaXlsx(wb);
    const b = back.sheets[0], s = wb.sheets[0];
    expect(b.colWidths[0]).toBe(150);
    expect(b.colWidths[3]).toBe(60);
    expect(b.rowHeights[0]).toBe(40);
    expect(b.hiddenCols).toEqual(s.hiddenCols);
    expect(Object.keys(b.hiddenRows).map(Number)).toEqual([2, 9]);
    expect(b.merges).toEqual(s.merges);
    expect(b.freeze).toEqual(s.freeze);
    expect(b.rowLevels).toEqual(s.rowLevels);
    expect(back.sheets[1].hidden).toBe(true);
  });

  it('keeps names, notes, links and validation', async () => {
    const wb = richWorkbook();
    const { back } = await viaXlsx(wb);
    const b = back.sheets[0];
    expect(back.names).toEqual(wb.names);
    expect(b.notes?.['1:0']).toContain('Check with finance');
    expect(b.links?.['1:1']).toMatch(/^https:\/\/example\.com/);
    expect(b.validations?.[0]).toMatchObject({ rule: { kind: 'list', source: 'Ann,Bob' }, strict: true, range: { r1: 1, c1: 0, r2: 9, c2: 0 } });
  });

  it('a second round trip changes nothing more', async () => {
    const once = (await viaXlsx(richWorkbook())).back;
    const twice = (await viaXlsx(once)).back;
    const strip = (s: Sheet) => ({ rows: s.rows, styles: s.styles, colWidths: s.colWidths, rowHeights: s.rowHeights, hiddenRows: s.hiddenRows, hiddenCols: s.hiddenCols, merges: s.merges, freeze: s.freeze, rowLevels: s.rowLevels, cf: s.condFormats.map(({ id: _id, ...r }) => r) });
    expect(twice.sheets.map(strip)).toEqual(once.sheets.map(strip));
  });

  it('size units convert both ways, and Excel\'s default sizes open as MeeBI\'s', () => {
    for (const px of [20, 37, 60, 100, 150, 333]) expect(charsToPx(pxToChars(px))).toBe(px);
    for (const px of [16, 24, 40, 77]) expect(ptToPx(pxToPt(px))).toBe(px);
    expect(charsToPx(8.43)).toBe(100);
    expect(ptToPx(15)).toBe(24);
  });
});

describe('.csv round trip', () => {
  it('keeps text that looks like numbers, line breaks, quotes and errors as text', () => {
    const wb = createWorkbook();
    const sh = createSheet('S', [['Code', 'Note', 'Amount'], ['0012', 'line1\nline2', 1.5], ['007', 'say "hi", ok', -3], ['=1/0', '', 1e21]]);
    const out = exportCsv(sh, new CalcEngine({ ...wb, sheets: [sh] }));
    const back = importCsv(out, 'S', 'dmy').sheets[0].rows;
    expect(back[1]).toEqual(['0012', 'line1\nline2', 1.5]);
    expect(back[2]).toEqual(['007', 'say "hi", ok', -3]);
    expect(back[3][0]).toBe('#DIV/0!');
    expect(back[3][2]).toBe(1e21);
  });
});

describe('.tank round trip', () => {
  it('is exact: every part of the workbook comes back', async () => {
    const wb = richWorkbook();
    const { wb: back } = await workbookFromFile(await workbookToBlob(wb));
    expect(back.sheets).toEqual(wb.sheets);
    expect(back.names).toEqual(wb.names);
  });
});

describe('.xlsx round trip through the big-file reader', () => {
  it('reads the same values, sizes and hidden rows as the normal reader', async () => {
    const { importBigSpreadsheet } = await import('../../io/importer');
    // a plain data workbook: the big-file reader hands anything with notes, links or validation to the normal one
    const s = createSheet('Data', [['Name', 'Qty', 'Price'], ['Ann', 2, 3.5], ['Bob', 4, 1.25]]);
    s.colWidths = { 0: 150 }; s.rowHeights = { 0: 40 }; s.hiddenCols = { 6: true }; s.hiddenRows = { 2: true, 9: true };
    const wb = { ...createWorkbook(), sheets: [s] };
    const blob = await exportXlsx(wb, new CalcEngine(wb));
    const res = await importBigSpreadsheet(new Uint8Array(await blob.arrayBuffer()));
    const b = res!.sheets[0];
    expect(b.rows[1].slice(0, 3)).toEqual(['Ann', 2, 3.5]);
    expect(b.colWidths[0]).toBe(150);
    expect(b.rowHeights[0]).toBe(40);
    expect(b.hiddenCols[6]).toBe(true);
    expect(Object.keys(b.hiddenRows).map(Number)).toEqual([2, 9]);
  });
});
