import { describe, it, expect } from 'vitest';
import JSZip from 'jszip';
import { createWorkbook, createSheet } from '../workbook';
import { sampleWorkbook } from '../../io/sample';
import { CalcEngine } from '../calc';
import { isError, type Workbook, type Sheet } from '../types';
import { captureView, saveView, deleteView, applyView, renameView, describeView } from '../customViews';
import { checkAccessibility, autoFix, setAltText, cellContrast, readableFontFor, suggestSheetName } from '../accessibility';
import { exportOds, toOpenFormula, ODS_MIME, type OdsStats } from '../../io/ods';
import { structToA1 } from '../../io/exporter';

describe('custom views', () => {
  const base = (): Sheet => ({ ...createSheet('Data', [['Name', 'Amount'], ['a', 1], ['b', 2], ['c', 3]]), hiddenRows: { 2: true }, hiddenCols: { 3: true, 5: true }, filter: { range: { r1: 0, c1: 0, r2: 3, c2: 1 }, criteria: { 1: { kind: 'condition', op: 'gt', value: '1' } } } });

  it('captures hidden rows and columns, the filter, the zoom and the selection', () => {
    const v = captureView(base(), '  Big amounts ', 1.3, { anchor: { r: 1, c: 1 }, focus: { r: 3, c: 1 } });
    expect(v.name).toBe('Big amounts');
    expect(v.hiddenRows).toEqual([2]);
    expect(v.hiddenCols).toEqual([3, 5]);
    expect(v.filter?.criteria[1]).toEqual({ kind: 'condition', op: 'gt', value: '1' });
    expect(v.zoom).toBe(1.3);
    expect(v.selection.focus).toEqual({ r: 3, c: 1 });
    expect(describeView(v)).toBe('1 hidden row, 2 hidden columns, filter on 1 column, 130% zoom');
  });

  it('shows a view: puts back what was hidden and filtered', () => {
    const sheet = base();
    const v = captureView(sheet, 'Saved', 1, { anchor: { r: 0, c: 0 }, focus: { r: 0, c: 0 } });
    const changed: Sheet = { ...sheet, hiddenRows: {}, hiddenCols: { 9: true }, filter: undefined };
    const back = applyView(changed, v);
    expect(back.hiddenRows).toEqual({ 2: true });
    expect(back.hiddenCols).toEqual({ 3: true, 5: true });
    expect(back.filter).toEqual(sheet.filter);
    expect(back.filter).not.toBe(sheet.filter);   // a copy, so later edits do not change the view
    const plain = applyView(sheet, captureView({ ...sheet, filter: undefined, hiddenRows: {}, hiddenCols: {} }, 'All', 1, v.selection));
    expect(plain.filter).toBeUndefined();
    expect(plain.hiddenRows).toEqual({});
  });

  it('saves, replaces by name, renames and deletes views', () => {
    let sheet = base();
    const sel = { anchor: { r: 0, c: 0 }, focus: { r: 0, c: 0 } };
    sheet = saveView(sheet, captureView(sheet, 'One', 1, sel));
    sheet = saveView(sheet, captureView(sheet, 'Two', 1, sel));
    const id = sheet.views![0].id;
    sheet = saveView(sheet, captureView({ ...sheet, hiddenRows: {} }, 'one', 0.8, sel));
    expect(sheet.views!.map(v => v.name)).toEqual(['one', 'Two']);
    expect(sheet.views![0].id).toBe(id);
    expect(sheet.views![0].zoom).toBe(0.8);
    sheet = renameView(sheet, id, 'First');
    expect(sheet.views![0].name).toBe('First');
    sheet = deleteView(sheet, id);
    expect(sheet.views!.map(v => v.name)).toEqual(['Two']);
    sheet = deleteView(sheet, sheet.views![0].id);
    expect(sheet.views).toBeUndefined();
  });
});

describe('accessibility checker', () => {
  const make = (): Workbook => {
    const wb = createWorkbook();
    const s = wb.sheets[0];
    s.rows = [['Region', null, 'Amount'], ['East', 'x', 10], ['West', 'y', 20], ['Title']];
    s.merges = [{ r1: 3, c1: 0, r2: 3, c2: 2 }];
    s.styles = { '1:0': { fc: '#bbbbbb' }, '2:0': { fc: '#bbbbbb' }, '1:2': { fc: '#ffffff', bg: '#ffff00' }, '0:0': { b: true }, '5:5': { fc: '#eeeeee' } };
    s.charts = [{ id: 'ch1', type: 'column', source: { sheetId: s.id, range: { r1: 0, c1: 0, r2: 2, c2: 2 } }, title: 'Sales', x: 0, y: 0, w: 300, h: 200 }];
    s.objects = [
      { id: 'pic', kind: 'picture', x: 0, y: 0, w: 10, h: 10, src: 'data:image/png;base64,' },
      { id: 'box', kind: 'textbox', x: 0, y: 0, w: 10, h: 10, text: 'hello' },
      { id: 'pic2', kind: 'picture', x: 0, y: 0, w: 10, h: 10, alt: 'Company logo' },
    ];
    wb.tables = [{ id: 't1', name: 'Sales', sheetId: s.id, headerRow: 0, c1: 0, c2: 2, endRow: 2 }];
    const named = createSheet('Regions', [['Region']]);
    wb.sheets.push(named);
    return wb;
  };

  it('finds missing alt text, merged cells, default names, low contrast and blank headers', () => {
    const issues = checkAccessibility(make());
    const kinds = issues.map(i => i.kind);
    expect(kinds.filter(k => k === 'altText')).toHaveLength(2);           // the chart and one picture
    expect(issues.find(i => i.chartId === 'ch1')?.suggestion).toBe('column chart: Sales');
    expect(kinds).toContain('mergedCells');
    expect(issues.filter(i => i.kind === 'sheetName').map(i => i.sheetName)).toEqual(['Sheet1']);
    const contrast = issues.filter(i => i.kind === 'contrast');
    expect(contrast).toHaveLength(2);                                       // grey text, white on yellow (the empty cell is skipped)
    expect(contrast.find(i => i.cells!.length === 2)?.where).toBe('A2 and 1 more');
    expect(issues.find(i => i.kind === 'tableHeader')?.message).toMatch(/1 blank header cell/);
    expect(issues[0].severity).toBe('error');
    expect(issues[issues.length - 1].severity).toBe('tip');
  });

  it('fixes the simple ones', () => {
    let wb = make();
    for (const i of checkAccessibility(wb).filter(x => x.autoFix)) wb = autoFix(wb, i) ?? wb;
    const left = checkAccessibility(wb).map(i => i.kind);
    expect(left).not.toContain('mergedCells');
    expect(left).not.toContain('contrast');
    expect(left).not.toContain('tableHeader');
    expect(wb.sheets[0].rows[0][1]).toBe('Column2');
    expect(wb.sheets[0].styles['1:0'].fc).toBe('#000000');
    expect(wb.sheets[0].styles['1:2']).toEqual({ fc: '#000000', bg: '#ffff00' });
    wb = setAltText(wb, wb.sheets[0].id, { chartId: 'ch1' }, 'Sales by region');
    wb = setAltText(wb, wb.sheets[0].id, { objectId: 'pic' }, 'Photo');
    expect(checkAccessibility(wb).map(i => i.kind)).toEqual(['sheetName']);
  });

  it('measures contrast the WCAG way', () => {
    expect(cellContrast({ fc: '#000000' }).ratio).toBeCloseTo(21, 0);
    expect(cellContrast({ fc: '#777777' }).needs).toBe(4.5);
    expect(cellContrast({ fc: '#777777', fs: 24 }).needs).toBe(3);
    expect(readableFontFor('#1f3864')).toBe('#ffffff');
    expect(readableFontFor(undefined)).toBe('#000000');
  });

  it('suggests a sheet name from what is on the sheet', () => {
    const wb = make();
    expect(suggestSheetName(wb, wb.sheets[0])).toBe('Sales');
    expect(suggestSheetName(wb, createSheet('Sheet3', [[null, 'Q1 budget']]))).toBe('Q1 budget');
  });
});

describe('ODS export', () => {
  it('writes simple formulas as OpenFormula', () => {
    expect(toOpenFormula('=SUM(A1:B2)*2')).toBe('of:=SUM([.A1:.B2])*2');
    expect(toOpenFormula('=IF($A$1>0,"yes, sure",Other!B3)')).toBe('of:=IF([.$A$1]>0;"yes, sure";[$\'Other\'.B3])');
    expect(toOpenFormula("='My Sheet'!A1:A3&TRUE")).toBe("of:=[$'My Sheet'.A1:.A3]&TRUE()");
    expect(toOpenFormula('=LOG10(100)+ROUND(2.5,0)')).toBe('of:=LOG10(100)+ROUND(2.5;0)');
    expect(toOpenFormula('=XLOOKUP(A1,B:B,C:C)')).toBeNull();       // Excel-only function
    expect(toOpenFormula('=SUM(A:A)')).toBeNull();                  // whole column
    expect(toOpenFormula('=Sales[Revenue]')).toBeNull();            // structured reference
    expect(toOpenFormula('=A1#')).toBeNull();                       // spill
    expect(toOpenFormula('=TaxRate*2')).toBeNull();                 // a defined name
  });

  it('writes sheets, values, formulas, styles and merges into a valid package', async () => {
    const wb = createWorkbook('Budget');
    const s = wb.sheets[0];
    s.name = 'Plan & Notes';
    s.rows = [['Item', 'Cost', 'Date', 'Done'], ['Rent', 1200, 45670, true], ['Food <weekly>', 300.5, null, false], ['Total', '=SUM(B2:B3)'], ['Merged']];
    s.styles = { '0:0': { b: true, bg: '#ffff00', fc: '#ff0000', ha: 'center' }, '0:1': { b: true, bg: '#ffff00', fc: '#ff0000', ha: 'center' }, '1:2': { nf: 'dd-mm-yyyy' }, '1:1': { nf: '0%' } };
    s.merges = [{ r1: 4, c1: 0, r2: 4, c2: 1 }];
    s.colWidths = { 0: 150 };
    s.hiddenRows = { 2: true };
    const second = createSheet('Second', [['x'], [null], [null], [7]]);
    wb.sheets.push(second);
    const eng = new CalcEngine(wb);
    const stats: OdsStats = { sheets: 0, cells: 0, formulas: 0, valuesOnly: 0 };
    const bytes = exportOds(wb, { valueOf: (sh, r, c) => eng.getValue(sh.id, r, c) }, stats);
    expect(new TextDecoder().decode(bytes.slice(30, 38))).toBe('mimetype');
    const zip = await JSZip.loadAsync(bytes);
    expect(Object.keys(zip.files)[0]).toBe('mimetype');
    expect(await zip.file('mimetype')!.async('string')).toBe(ODS_MIME);
    const content = await zip.file('content.xml')!.async('string');
    expect(content).toContain('<table:table table:name="Plan &amp; Notes">');
    expect(content).toContain('<table:table table:name="Second">');
    expect(content).toContain('office:value-type="string"><text:p>Food &lt;weekly&gt;</text:p>');
    expect(content).toContain('office:value-type="date" office:date-value="2025-01-13"');
    expect(content).toContain('office:value-type="percentage" office:value="1200"');
    expect(content).toContain('office:value-type="boolean" office:boolean-value="true"');
    expect(content).toContain('table:formula="of:=SUM([.B2:.B3])" office:value-type="float" office:value="1500.5"');
    expect(content).toContain('table:number-columns-spanned="2" table:number-rows-spanned="1"');
    expect(content).toContain('<table:covered-table-cell/>');
    expect(content).toContain('table:visibility="collapse"');
    expect(content).toContain('table:number-rows-repeated="2"');
    expect(content).toMatch(/<style:style style:name="ce1" style:family="table-cell"[^]*fo:background-color="#ffff00"[^]*fo:text-align="center"[^]*fo:font-weight="bold"[^]*fo:color="#ff0000"/);
    // two cells with the same look share one style
    expect(content.match(/table:style-name="ce1"/g)).toHaveLength(2);
    expect(content).toContain('style:column-width="1.5625in"');
    expect(await zip.file('META-INF/manifest.xml')!.async('string')).toContain('manifest:full-path="content.xml"');
    expect(stats).toEqual({ sheets: 2, cells: 16, formulas: 1, valuesOnly: 0 });
    // another spreadsheet program reads it back
    const XLSX = await import('xlsx');
    const book = XLSX.read(bytes, { type: 'array' });
    expect(book.SheetNames).toHaveLength(2);   // (that reader leaves &amp; in sheet names as it is)
    const ws = book.Sheets[book.SheetNames[0]];
    expect(ws.A2.v).toBe('Rent');
    expect(ws.B4.v).toBe(1500.5);
    expect(ws.D2.v).toBe(true);
    expect(book.Sheets.Second.A4.v).toBe(7);
  });

  it('exports the sample workbook with its structured references as A1 formulas', async () => {
    const wb = sampleWorkbook();
    const eng = new CalcEngine(wb);
    const stats: OdsStats = { sheets: 0, cells: 0, formulas: 0, valuesOnly: 0 };
    const bytes = exportOds(wb, {
      valueOf: (sh, r, c) => { const v = eng.getValue(sh.id, r, c); return isError(v) ? v.code : v; },
      formulaOf: (sh, r, c, raw) => structToA1(raw, wb, eng, sh, r, c),
    }, stats);
    expect(stats.sheets).toBe(wb.sheets.length);
    expect(stats.formulas + stats.valuesOnly).toBeGreaterThan(0);
    const content = await (await JSZip.loadAsync(bytes)).file('content.xml')!.async('string');
    expect(content).toContain('<table:table table:name="Sales">');
    expect(content).not.toMatch(/table:formula="[^"]*Sales\[/);
  });
});
