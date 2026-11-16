import { describe, it, expect } from 'vitest';
import JSZip from 'jszip';
import { createWorkbook, createSheet, createTable } from '../workbook';
import { CalcEngine } from '../calc';
import { exportXlsx } from '../../io/exporter';
import { importSpreadsheet, mergeImport } from '../../io/importer';
import { group, ungroup, outlineGroups, outlineDepth, groupsEndingAt, setCollapsed, showLevel, clearOutline } from '../outline';
import { setTotalRow, setTotalFn, totalFnOf } from '../tableTotals';
import { readTotals } from '../../io/xlsxTables';
import type { Workbook } from '../types';

function salesBook() {
  const wb = createWorkbook('feat');
  const sh = createSheet('Sales', [['Region', 'Units', 'Price'], ['East', 5, 2], ['West', 7, 3], ['East', 3, 4], ['North', 2, 5]]);
  const made = createTable({ ...wb, sheets: [sh] }, sh.id, { r1: 0, c1: 0, r2: 4, c2: 2 }, 'Sales');
  return { wb: made.wb, sid: sh.id, tid: made.table.id };
}
const headers = ['Region', 'Units', 'Price'];

describe('group and outline', () => {
  it('groups, nests, collapses and shows levels', () => {
    let sh = createSheet('S', []);
    sh = group(sh, 'rows', 1, 6);
    sh = group(sh, 'rows', 2, 3);
    expect(outlineDepth(sh, 'rows')).toBe(2);
    expect(outlineGroups(sh, 'rows').map(g => [g.start, g.end, g.level])).toEqual([[1, 6, 1], [2, 3, 2]]);
    expect(groupsEndingAt(sh, 'rows', 4).map(g => g.level)).toEqual([2]);
    sh = setCollapsed(sh, 'rows', { start: 2, end: 3, level: 2 }, true);
    expect(sh.hiddenRows[2] && sh.hiddenRows[3]).toBe(true);
    expect(outlineGroups(sh, 'rows')[1].collapsed).toBe(true);
    sh = showLevel(sh, 'rows', 1);
    expect(Object.keys(sh.hiddenRows).map(Number)).toEqual([1, 2, 3, 4, 5, 6]);
    sh = showLevel(sh, 'rows', 3);
    expect(Object.keys(sh.hiddenRows)).toEqual([]);
    sh = ungroup(sh, 'rows', 1, 6);
    expect(outlineGroups(sh, 'rows').map(g => [g.start, g.end, g.level])).toEqual([[2, 3, 1]]);
    sh = clearOutline(sh, 'rows');
    expect(sh.rowLevels).toBeUndefined();
  });

  it('writes outline levels and collapsed groups to .xlsx and reads them back', async () => {
    const wb = createWorkbook('o');
    let sh = createSheet('Data', [['a'], [1], [2], [3], ['Total'], [], [], []]);
    sh = group(sh, 'rows', 1, 3);
    sh = setCollapsed(sh, 'rows', { start: 1, end: 3, level: 1 }, true);
    sh = group(sh, 'cols', 2, 3);
    const book: Workbook = { ...wb, sheets: [sh] };
    const buf = new Uint8Array(await (await exportXlsx(book, new CalcEngine(book))).arrayBuffer());
    const xml = await (await JSZip.loadAsync(buf)).file('xl/worksheets/sheet1.xml')!.async('string');
    expect(xml).toMatch(/<row\b[^>]*r="2"[^>]*outlineLevel="1"/);
    expect(xml).toMatch(/<row\b[^>]*r="5"[^>]*collapsed="1"/);
    expect(xml).toMatch(/<col\b[^>]*outlineLevel="1"/);
    expect(xml).toContain('outlineLevelRow="1"');
    const back = importSpreadsheet(buf).sheets[0];
    expect(back.rowLevels).toEqual({ 1: 1, 2: 1, 3: 1 });
    expect(back.colLevels).toEqual({ 2: 1, 3: 1 });
    expect(back.hiddenRows[2]).toBe(true);
  });
});

describe('table Total Row', () => {
  it('adds SUBTOTAL formulas that follow filters and [#Totals]', () => {
    const { wb, sid, tid } = salesBook();
    const engine = new CalcEngine(wb);
    const valueAt = (r: number, c: number) => engine.getValue(sid, r, c);
    let next = setTotalRow(wb, tid, true, headers, valueAt);
    const sheet = next.sheets[0];
    expect(sheet.rows[5]).toEqual(['Total', '=SUBTOTAL(109,Sales[Units])', '=SUBTOTAL(109,Sales[Price])']);
    expect(sheet.styles?.['5:1']?.b ?? true).toBe(true);
    let e2 = new CalcEngine(next);
    expect(e2.getValue(sid, 5, 1)).toBe(17);
    expect(e2.evaluateFormula('=SUM(Sales[[#Totals],[Price]])', sid, 9, 9)).toBe(14);
    expect(e2.evaluateFormula('=ROWS(Sales[#All])', sid, 9, 9)).toBe(6);
    next = setTotalFn(next, tid, headers, 'units', 'average', valueAt);
    expect(next.sheets[0].rows[5][1]).toBe('=SUBTOTAL(101,Sales[Units])');
    e2 = new CalcEngine(next);
    expect(e2.getValue(sid, 5, 1)).toBe(4.25);
    expect(totalFnOf(next.sheets[0].rows[5][1])).toBe('average');
    next = setTotalRow(next, tid, false, headers, valueAt);
    expect(next.tables[0].totals).toBeUndefined();
    expect(next.sheets[0].rows[5]?.some(v => v !== null && v !== undefined)).toBeFalsy();
    expect(new CalcEngine(next).evaluateFormula('=Sales[#Totals]', sid, 9, 9)).toMatchObject({ code: '#REF!' });
  });

  it('pushes cells under the table down instead of writing over them', () => {
    const { wb, sid, tid } = salesBook();
    const withNote = { ...wb, sheets: wb.sheets.map(s => ({ ...s, rows: [...s.rows, ['note']] })) };
    const engine = new CalcEngine(withNote);
    const next = setTotalRow(withNote, tid, true, headers, (r, c) => engine.getValue(sid, r, c));
    expect(next.sheets[0].rows[6]?.[0]).toBe('note');
    expect(next.sheets[0].rows[5][0]).toBe('Total');
  });

  it('exports a real Excel table with its Total Row and reads it back', async () => {
    const { wb, sid, tid } = salesBook();
    const engine = new CalcEngine(wb);
    const next = setTotalRow(wb, tid, true, headers, (r, c) => engine.getValue(sid, r, c));
    const buf = new Uint8Array(await (await exportXlsx(next, new CalcEngine(next))).arrayBuffer());
    const zip = await JSZip.loadAsync(buf);
    const t = await zip.file('xl/tables/table1.xml')!.async('string');
    expect(t).toContain('name="Sales"');
    expect(t).toContain('ref="A1:C6"');
    expect(t).toContain('totalsRowCount="1"');
    expect(t).toContain('<tableColumn id="2" name="Units" totalsRowFunction="sum"/>');
    expect(t).toContain('totalsRowLabel="Total"');
    const sheet = await zip.file('xl/worksheets/sheet1.xml')!.async('string');
    expect(sheet).toMatch(/<tableParts count="1"><tablePart r:id="[^"]+"\/><\/tableParts>/);
    expect(sheet).not.toContain('<autoFilter');
    expect(sheet).toContain('SUBTOTAL(109,Sales[Units])');
    expect(await zip.file('[Content_Types].xml')!.async('string')).toContain('/xl/tables/table1.xml');
    expect(readTotals(t)).toEqual({ Region: 'none', Units: 'sum', Price: 'sum' });
    const res = importSpreadsheet(buf);
    expect(res.tables[0]).toMatchObject({ name: 'Sales', range: { r1: 0, r2: 4 }, totals: { Units: 'sum' } });
    const back = mergeImport(createWorkbook('x'), res, true);
    expect(back.tables[0].totals?.Price).toBe('sum');
    expect(new CalcEngine(back).getValue(back.sheets[0].id, 5, 1)).toBe(17);
  });
});

/** A table with a Total Row and grouped rows and columns (also used to check the file against Excel's schemas). */
export function book(): Workbook {
  const { wb, sid, tid } = salesBook();
  const engine = new CalcEngine(wb);
  const next = setTotalRow(wb, tid, true, headers, (r, c) => engine.getValue(sid, r, c));
  const sh = setCollapsed(group(group(next.sheets[0], 'rows', 1, 2), 'cols', 1, 1), 'rows', { start: 1, end: 2, level: 1 }, true);
  return { ...next, sheets: [sh] };
}
