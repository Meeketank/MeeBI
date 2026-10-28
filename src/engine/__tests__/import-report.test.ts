import { describe, it, expect } from 'vitest';
import JSZip from 'jszip';
import { createWorkbook, createSheet, createTable } from '../workbook';
import { CalcEngine } from '../calc';
import { exportXlsx } from '../../io/exporter';
import { importSpreadsheet, importCsv, mergeImport, functionNames } from '../../io/importer';
import { checkFormulas, withFormulaCheck, summarize, reportToMarkdown, sameResult, headline, type CompatReport } from '../../io/compat';
import { parseChartExXml, readSparklines, readDataModel, drawingContents } from '../../io/xlsxDrawings';
import type { Workbook } from '../types';

// a 1×1 red PNG
const PNG = 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8DwHwAFBQIAX8jx0gAAAABJRU5ErkJggg==';

function book(): Workbook {
  const wb = createWorkbook('report');
  const sh = createSheet('Sales', [
    ['Region', 'Units', 'Price', 'Total'],
    ['North', 10, 2.5, '=B2*C2'],
    ['South', 4, 3, '=B3*C3'],
    ['West', 7, 1.25, '=B4*C4'],
    [null, null, 'Sum', '=SUM(D2:D4)'],
  ]);
  sh.charts = [{ id: 'c1', type: 'column', source: { sheetId: sh.id, range: { r1: 0, c1: 0, r2: 3, c2: 1 } }, x: 400, y: 20, w: 300, h: 200, title: 'Units' }];
  sh.objects = [{ id: 'p1', kind: 'picture', x: 40, y: 200, w: 60, h: 40, src: PNG, alt: 'Logo' }];
  sh.sparklines = [{ id: 's1', type: 'column', data: { r1: 1, c1: 1, r2: 3, c2: 1 }, at: { r: 5, c: 1 }, high: true }];
  sh.condFormats = [{ id: 'cf1', kind: 'rule', range: { r1: 1, c1: 1, r2: 3, c2: 1 }, op: 'gt', value: '5', style: { bg: '#FFC7CE' } }];
  sh.validations = [{ id: 'v1', range: { r1: 1, c1: 1, r2: 3, c2: 1 }, rule: { kind: 'whole', op: 'gte', v1: '0' }, allowBlank: true, strict: true }];
  const made = createTable({ ...wb, sheets: [sh] }, sh.id, { r1: 0, c1: 0, r2: 3, c2: 3 }, 'SalesTable');
  return { ...made.wb, names: [{ name: 'TaxRate', ref: 'Sales!$C$2' }] };
}

async function toFile(wb: Workbook, edit?: (zip: JSZip) => Promise<void>): Promise<Uint8Array> {
  const blob = await exportXlsx(wb, new CalcEngine(wb));
  let buf: Uint8Array = new Uint8Array(await blob.arrayBuffer());
  if (edit) { const zip = await JSZip.loadAsync(buf); await edit(zip); buf = await zip.generateAsync({ type: 'uint8array' }); }
  return buf;
}

function open(buf: Uint8Array) {
  const res = importSpreadsheet(buf);
  res.report = { ...res.report!, file: 'test.xlsx' };
  const wb = mergeImport(createWorkbook('back'), res, true);
  const engine = new CalcEngine(wb);
  const report = wb.importReports![0];
  const checked = withFormulaCheck(report, checkFormulas(wb, engine, res.savedResults ?? [], res.savedResultCount));
  return { res, wb, report: checked };
}

const line = (r: CompatReport, label: string | RegExp) => r.items.find(i => (typeof label === 'string' ? i.label === label : label.test(i.label)));

describe('Import compatibility report', () => {
  it('reports what an Excel file kept, area by area, and keeps pictures and sparklines', async () => {
    const { wb, report } = open(await toFile(book()));
    expect(report.format).toBe('xlsx');
    expect(line(report, 'Formula cells')).toMatchObject({ area: 'formulas', status: 'preserved', count: 4 });
    expect(line(report, 'Charts')).toMatchObject({ area: 'charts', status: 'preserved', count: 1 });
    expect(line(report, 'Pictures')).toMatchObject({ area: 'objects', status: 'preserved', count: 1 });
    expect(line(report, 'Sparklines')).toMatchObject({ status: 'preserved', count: 1 });
    expect(line(report, 'Conditional formatting rules')?.count).toBe(1);
    expect(line(report, 'Data validation rules')?.count).toBeGreaterThanOrEqual(1);
    expect(line(report, 'Excel tables')).toMatchObject({ status: 'preserved', count: 1 });
    expect(line(report, 'Named ranges and formulas')?.where).toContain('TaxRate');
    // the pictures and sparklines really are back on the sheet
    const sh = wb.sheets.find(s => s.name === 'Sales')!;
    expect(sh.objects?.[0]).toMatchObject({ kind: 'picture' });
    expect(sh.objects?.[0].src).toMatch(/^data:image\/png;base64,/);
    expect(sh.sparklines?.[0]).toMatchObject({ type: 'column', at: { r: 5, c: 1 }, data: { r1: 1, c1: 1, r2: 3, c2: 1 }, high: true });
    // every formula gives Excel's saved result
    expect(report.formulaCheck).toMatchObject({ checked: 4, matched: 4, differCount: 0 });
    expect(line(report, 'Results match Excel')).toMatchObject({ status: 'preserved', count: 4 });
    // the areas with their own checks come first
    expect(summarize(report).map(a => a.area).slice(0, 2)).toEqual(['formulas', 'formatting']);
    expect(reportToMarkdown(report)).toMatch(/## Formulas[\s\S]*\*\*Kept\*\*: Formula cells \(4\)/);
  });

  it('finds formulas whose result differs from Excel, and functions MeeBI lacks', async () => {
    const buf = await toFile(book(), async zip => {
      const p = 'xl/worksheets/sheet1.xml';
      let xml = await zip.file(p)!.async('string');
      // Excel saved 99 for D2 (MeeBI works out 25), and E2 calls a function that doesn't exist
      xml = xml.replace(/(<c r="D2"[^>]*>\s*<f>[^<]*<\/f>\s*<v>)[^<]*(<\/v>)/, '$199$2');
      xml = xml.replace(/<\/row>/, '<c r="E2" t="n"><f>_xludf.MYMACRO(B2)</f><v>1</v></c></row>');
      zip.file(p, xml);
    });
    const { report } = open(buf);
    const fc = report.formulaCheck!;
    expect(fc.differCount).toBeGreaterThanOrEqual(1);
    expect(fc.differ.find(d => d.where === 'Sales!D2')).toMatchObject({ excel: '99', meebi: '25' });
    expect(line(report, 'Results differ from Excel')).toMatchObject({ status: 'changed' });
    expect(line(report, /^VBA function MYMACRO/)).toMatchObject({ area: 'formulas', status: 'unsupported', count: 1, where: ['Sales!E2'] });
    expect(headline(report)).toMatch(/not kept|changed/);
  });

  it('links tables the way the data model relates them, and reports the parts it cannot read', async () => {
    const wb0 = createWorkbook('model');
    const orders = createSheet('Orders', [['OrderID', 'CustID', 'Amount'], [1, 'C1', 10], [2, 'C2', 20], [3, 'C1', 5]]);
    const cust = createSheet('Customers', [['CustID', 'Name'], ['C1', 'Asha'], ['C2', 'Ben']]);
    let wb: Workbook = { ...wb0, sheets: [orders, cust] };
    wb = createTable(wb, orders.id, { r1: 0, c1: 0, r2: 3, c2: 2 }, 'Orders').wb;
    wb = createTable(wb, cust.id, { r1: 0, c1: 0, r2: 2, c2: 1 }, 'Customers').wb;
    const buf = await toFile(wb, async zip => {
      let xml = await zip.file('xl/workbook.xml')!.async('string');
      const ext = '<extLst><ext uri="{FCE2AD5D-F65C-4FA6-A056-5C36A1767C68}" xmlns:x15="http://schemas.microsoft.com/office/spreadsheetml/2010/11/main"><x15:dataModel><x15:modelTables><x15:modelTable id="Orders" name="Orders" connection="c1"/><x15:modelTable id="Customers" name="Customers" connection="c2"/></x15:modelTables><x15:modelRelationships><x15:modelRelationship fromTable="Orders" fromColumn="CustID" toTable="Customers" toColumn="CustID"/><x15:modelRelationship fromTable="Orders" fromColumn="Region" toTable="Regions" toColumn="Region"/></x15:modelRelationships></x15:dataModel></ext></extLst>';
      xml = /<extLst>/.test(xml) ? xml.replace('<extLst>', ext.replace('</extLst>', '').replace('<extLst>', '<extLst>')) : xml.replace('</workbook>', `${ext}</workbook>`);
      zip.file('xl/workbook.xml', xml);
      zip.file('xl/model/item.data', new Uint8Array([1, 2, 3]));
      zip.file('xl/connections.xml', '<connections><connection id="1" name="ThisWorkbookDataModel"/></connections>');
      zip.file('xl/slicers/slicer1.xml', '<slicers><slicer name="Region"/></slicers>');
    });
    const { wb: out, report } = open(buf);
    const o = out.tables.find(t => t.name === 'Orders')!, c = out.tables.find(t => t.name === 'Customers')!;
    expect(out.relationships).toEqual([expect.objectContaining({ fromTable: o.id, fromColumn: 'CustID', toTable: c.id, toColumn: 'CustID' })]);
    expect(line(report, 'Data model relationships')).toMatchObject({ area: 'relationships', status: 'preserved', count: 1 });
    expect(line(report, 'Relationships to tables only in the data model')).toMatchObject({ status: 'skipped', count: 1 });
    expect(line(report, 'Power Pivot data model')).toMatchObject({ status: 'unsupported' });
    expect(line(report, 'Data connections')).toMatchObject({ area: 'sources', status: 'skipped', count: 1 });
    expect(line(report, 'Slicers')).toMatchObject({ area: 'objects', status: 'skipped', count: 1 });
  });

  it('reports a CSV file', () => {
    const res = importCsv('Name;Amount\nA;1\nB;2\n', 'list', 'dmy');
    expect(res.report?.format).toBe('csv');
    expect(res.report?.items.find(i => i.label === 'Rows')?.count).toBe(2);
    expect(res.report?.items.find(i => i.label === 'How the text was read')?.detail).toMatch(/semicolon/);
  });
});

describe('Import report pieces', () => {
  it('names the functions a formula calls', () => {
    expect(functionNames('=SUM(A1:A3)+IFERROR(VLOOKUP("x(", \'My (data)\'!A:B, 2, 0), 0)').sort()).toEqual(['IFERROR', 'SUM', 'VLOOKUP']);
  });

  it('compares results the way Excel saves them', () => {
    expect(sameResult(0.1 + 0.2, 0.3)).toBe(true);
    expect(sameResult('Yes', 'yes')).toBe(true);
    expect(sameResult(5, 6)).toBe(false);
    expect(sameResult('=#DIV/0!', { code: '#DIV/0!' } as never)).toBe(false);
  });

  it('reads Excel 2016 charts (waterfall, Pareto)', () => {
    const xml = (layout: string, extra = '') => `<cx:chartSpace xmlns:cx="x"><cx:chartData><cx:data id="0"><cx:strDim type="cat"><cx:f>Sheet1!$A$2:$A$6</cx:f></cx:strDim><cx:numDim type="val"><cx:f>Sheet1!$B$2:$B$6</cx:f></cx:numDim></cx:data></cx:chartData><cx:chart><cx:title><cx:tx><cx:txData><cx:v>Bridge</cx:v></cx:txData></cx:tx></cx:title><cx:plotArea><cx:plotAreaRegion><cx:series layoutId="${layout}"><cx:dataId val="0"/></cx:series>${extra}</cx:plotAreaRegion></cx:plotArea></cx:chart></cx:chartSpace>`;
    const w = parseChartExXml(xml('waterfall'));
    expect(w.chart?.chart).toMatchObject({ type: 'waterfall', title: 'Bridge' });
    expect(w.chart?.refs).toEqual(['Sheet1!$A$2:$A$6', 'Sheet1!$B$2:$B$6']);
    expect(parseChartExXml(xml('clusteredColumn', '<cx:series layoutId="paretoLine"/>')).chart?.chart.type).toBe('pareto');
    expect(parseChartExXml(xml('regionMap'))).toMatchObject({ chart: null, kind: 'regionMap' });
  });

  it('reads sparklines and data model relationships', () => {
    const sheet = '<worksheet><extLst><ext><x14:sparklineGroups><x14:sparklineGroup type="stacked" markers="1"><x14:colorSeries rgb="FF376092"/><x14:sparklines><x14:sparkline><xm:f>Data!A1:D1</xm:f><xm:sqref>E1</xm:sqref></x14:sparkline><x14:sparkline><xm:f>Other!A1:D1</xm:f><xm:sqref>E2</xm:sqref></x14:sparkline></x14:sparklines></x14:sparklineGroup></x14:sparklineGroups></ext></extLst></worksheet>';
    const got = readSparklines(sheet, 'Data');
    expect(got.sparklines).toEqual([expect.objectContaining({ type: 'winloss', at: { r: 0, c: 4 }, color: '#376092', markers: true })]);
    expect(got.elsewhere).toBe(1);
    expect(readDataModel('<workbook><x15:modelRelationship fromTable="A" fromColumn="k" toTable="B" toColumn="k"/></workbook>').relationships).toHaveLength(1);
  });

  it('brings in shapes and text boxes, and counts groups', () => {
    const sheet = createSheet('S');
    const anchor = (body: string) => `<xdr:twoCellAnchor><xdr:from><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>3</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>4</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>${body}<xdr:clientData/></xdr:twoCellAnchor>`;
    const xml = `<xdr:wsDr>${anchor('<xdr:sp><xdr:nvSpPr><xdr:cNvPr id="2" name="Box"/><xdr:cNvSpPr txBox="1"/></xdr:nvSpPr><xdr:spPr><a:solidFill><a:srgbClr val="FFFF00"/></a:solidFill></xdr:spPr><xdr:txBody><a:p><a:r><a:rPr sz="1400" b="1"/><a:t>Note this</a:t></a:r></a:p></xdr:txBody></xdr:sp>')}${anchor('<xdr:sp><xdr:nvSpPr><xdr:cNvPr id="3" name="Star"/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr><a:prstGeom prst="star5"/></xdr:spPr></xdr:sp>')}${anchor('<xdr:sp><xdr:nvSpPr><xdr:cNvPr id="4" name="Cloud"/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr><a:prstGeom prst="cloud"/></xdr:spPr></xdr:sp>')}${anchor('<xdr:grpSp><xdr:sp/></xdr:grpSp>')}</xdr:wsDr>`;
    const got = drawingContents(xml, sheet);
    expect(got.objects[0]).toMatchObject({ kind: 'textbox', text: 'Note this', fill: '#ffff00', fontSize: 14, bold: true });
    expect(got.objects[1]).toMatchObject({ kind: 'shape', shape: 'star' });
    expect(got.objects[2]).toMatchObject({ kind: 'shape', shape: 'rect' });
    expect(got.reshaped).toEqual(['cloud']);
    expect(got.groups).toBe(1);
  });
});
