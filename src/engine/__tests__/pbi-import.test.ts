// Opening Power BI files: a template (.pbit), a project (.pbip, as a folder or a zip) and a model.bim
// come back with their rows, measures, relationships and report pages with the real fields.

import { describe, it, expect } from 'vitest';
import { sampleWorkbook } from '../../io/sample';
import { CalcEngine } from '../calc';
import { Model } from '../model';
import { buildPowerBiProject } from '../../io/powerbi';
import { importPowerBi, filesFromZip, looksLikePowerBi, type PbiFiles } from '../../io/pbiImport';
import { parseTmdl, tmdlToTmsl } from '../../io/tmdlRead';
import { importBiFile, NeedsProjectFolder, importBiFolder } from '../../io/biImport';
import { makeZip } from '../../io/zip';
import type { Workbook } from '../types';

const wb = sampleWorkbook();
const model = new Model(wb, new CalcEngine(wb));
const report = wb.reports[0];
const out = buildPowerBiProject(wb, model, report, ['#2a78d6']);
const bytes = (d: string | Uint8Array) => (typeof d === 'string' ? new TextEncoder().encode(d) : d);
const TEMPLATE = /^(\[Content_Types\]\.xml|Version|Settings|Metadata|DiagramLayout|DataModelSchema|Report\/Layout)$/;
const filesOf = (keep: (p: string) => boolean): PbiFiles => new Map(out.entries.filter(e => keep(e.path)).map(e => [e.path, async () => bytes(e.data)]));

/** The value of a measure over the whole model. */
const measureValue = (w: Workbook, name: string) => { const m = new Model(w, new CalcEngine(w)); const ms = w.measures.find(x => x.name === name)!; return m.evalMeasure(ms, []); };

function checkSame(back: Workbook) {
  // every table with every row
  for (const t of wb.tables) {
    const bt = back.tables.find(x => x.name === t.name);
    expect(bt, t.name).toBeTruthy();
    expect(bt!.endRow - bt!.headerRow).toBe(t.endRow - t.headerRow);
  }
  // measures by name, and they work out the same
  for (const m of wb.measures) expect(back.measures.some(x => x.name === m.name), m.name).toBe(true);
  for (const m of wb.measures.slice(0, 4)) expect(measureValue(back, m.name)).toEqual(measureValue(wb, m.name));
  expect(back.relationships.length).toBe(wb.relationships.length);
  // the report: same pages, and each chart reads real fields of the model (not the first two columns)
  const br = back.reports[0];
  expect(br.pages.map(p => p.name)).toEqual(report.pages.map(p => p.name));
  const fieldsOk = (v: { category: { table?: string; measure?: string; column?: string }[]; values: { table?: string; measure?: string; column?: string }[] }) =>
    [...v.category, ...v.values].every(f => (f.measure ? back.measures.some(m => m.id === f.measure) : back.tables.some(t => t.id === f.table)));
  for (const [i, p] of report.pages.entries()) {
    const bp = br.pages[i];
    expect(bp.visuals.length).toBeGreaterThan(0);
    for (const v of bp.visuals) expect(fieldsOk(v), `${p.name}: ${v.title}`).toBe(true);
  }
}

describe('opening a Power BI template (.pbit)', () => {
  it('brings back the rows, measures, relationships and report', async () => {
    const res = await importPowerBi(filesOf(p => TEMPLATE.test(p)), 'Sample');
    checkSame(res.wb);
    expect(res.tablesWithoutRows).toEqual([]);
    expect(res.wb.importReports?.[0].items.some(i => i.label === 'Rows of data')).toBe(true);
  });
  it('opens the .pbit file itself', async () => {
    const zip = makeZip(out.entries.filter(e => TEMPLATE.test(e.path)));
    const back = await importBiFile(new File([zip], 'Sample.pbit'));
    checkSame(back);
  });
  it('maps a chart of Sum of a column by month to the column with a month level', async () => {
    const res = await importPowerBi(filesOf(p => TEMPLATE.test(p)), 'Sample');
    const all = res.wb.reports[0].pages.flatMap(p => p.visuals);
    const orig = report.pages.flatMap(p => p.visuals);
    // every visual with a date level keeps it
    const levels = orig.flatMap(v => v.category).filter(c => c.dateLevel && c.dateLevel !== 'day').length;
    expect(all.flatMap(v => v.category).filter(c => c.dateLevel).length).toBeGreaterThanOrEqual(levels);
    expect(all.map(v => v.type).filter(t => t !== 'table')).toEqual(expect.arrayContaining(orig.map(v => v.type).filter(t => ['card', 'column', 'bar', 'line', 'pie', 'donut', 'slicer'].includes(t))));
  });
});

describe('opening a Power BI project (.pbip)', () => {
  const root = out.name;
  it('reads the TMDL model and PBIR report from the project folder', async () => {
    const folder = out.entries.filter(e => e.path.startsWith(`${root}/`)).map(e => ({ path: e.path, file: new Blob([bytes(e.data) as BlobPart]) }));
    const back = await importBiFolder(folder);
    checkSame(back);
    expect(back.importReports?.[0].format).toBe('pbip');
  });
  it('opens the project sent as a zip', async () => {
    const zip = makeZip(out.entries.filter(e => e.path.startsWith(`${root}/`)));
    const files = await filesFromZip(zip);
    expect(looksLikePowerBi(files.keys())).toBe(true);
    checkSame((await importPowerBi(files, root)).wb);
  });
  it('asks for the folder when only the .pbip file is chosen', async () => {
    await expect(importBiFile(new File(['{}'], 'Sales.pbip'))).rejects.toBeInstanceOf(NeedsProjectFolder);
  });
});

describe('reading TMDL', () => {
  const text = [
    "table 'Order Items'",
    '\tlineageTag: 1',
    '',
    "\tmeasure 'Total Amount' = SUM('Order Items'[Amount])",
    '\t\tformatString: #,0.00',
    '\t\tdisplayFolder: Money',
    '',
    '\tmeasure Margin =',
    '\t\t\tVAR s = [Total Amount]',
    '\t\t\tRETURN DIVIDE(s, 2)',
    '\t\tformatString: 0%',
    '',
    '\tcolumn Amount',
    '\t\tdataType: double',
    '\t\tisHidden',
    '\t\tsourceColumn: Amount',
    '',
    "\tcolumn 'Amount x2' = [Amount] * 2",
    '\t\tdataType: double',
    '',
    '\tpartition Items = m',
    '\t\tmode: import',
    '\t\tsource =',
    '\t\t\t\tlet',
    '\t\t\t\t    Source = #table({"Amount"}, {{1}, {2.5}, {null}})',
    '\t\t\t\tin',
    '\t\t\t\t    Source',
    '',
    'relationship abc',
    "\tfromColumn: 'Order Items'.Amount",
    '\ttoColumn: Other.Amount',
    '\tisActive: false',
  ].join('\n');
  it('reads objects, properties, flags and multi-line expressions', () => {
    const [t, r] = parseTmdl(text);
    expect(t.keyword).toBe('table');
    expect(t.name).toBe('Order Items');
    const [m1, m2, col, calc, part] = t.children;
    expect(m1.expression).toBe("SUM('Order Items'[Amount])");
    expect(m1.props.formatString).toBe('#,0.00');
    expect(m2.expression).toContain('RETURN DIVIDE(s, 2)');
    expect(m2.props.formatString).toBe('0%');
    expect(col.props.isHidden).toBe(true);
    expect(calc.name).toBe('Amount x2');
    expect(part.children[0].expression).toContain('#table');
    expect(r.props.fromColumn).toBe("'Order Items'.Amount");
  });
  it('turns into a model with rows, measures and calculated columns', async () => {
    const tmsl = tmdlToTmsl([text]);
    expect((tmsl.model.relationships[0] as { isActive: boolean }).isActive).toBe(false);
    const files: PbiFiles = new Map([['m.SemanticModel/definition/tables/t.tmdl', async () => bytes(text)]]);
    const { wb: back } = await importPowerBi(files, 'T');
    const t = back.tables[0];
    expect(t.name).toBe('Order_Items');
    expect(t.formerNames).toEqual(['Order Items']);
    const sheet = back.sheets[0];
    expect(sheet.rows.slice(0, 4)).toEqual([['Amount', 'Amount x2'], [1, '=[@Amount]*2'], [2.5, '=[@Amount]*2'], [null, '=[@Amount]*2']]);
    // the DAX now names the table the way MeeBI does
    expect(back.measures.find(m => m.name === 'Total Amount')!.formula).toBe('SUM(Order_Items[Amount])');
    expect(back.measures.find(m => m.name === 'Total Amount')!.folder).toBe('Money');
    expect(measureValue(back, 'Total Amount')).toBe(3.5);
  });
});

describe('Power BI Enter data and outside sources', () => {
  const schema = (expr: string, cols = ['Name', 'Units']) => JSON.stringify({ model: { tables: [{ name: 'Typed', columns: cols.map(c => ({ name: c, dataType: c === 'Units' ? 'int64' : 'string', sourceColumn: c })), partitions: [{ source: { type: 'm', expression: expr } }] }] } });
  it('reads rows typed into Power BI (Enter data)', async () => {
    const { deflateSync } = await import('fflate');
    const rows = [['Apple', '3'], ['Pear', '5']];
    const b64 = btoa(String.fromCharCode(...deflateSync(new TextEncoder().encode(JSON.stringify(rows)))));
    const expr = `let\n    Source = Table.FromRows(Json.Document(Binary.Decompress(Binary.FromText("${b64}", BinaryEncoding.Base64), Compression.Deflate)), let _t = ((type nullable text) meta [Serialized.Text = true]) in type table [Name = _t, Units = _t]),\n    #"Changed Type" = Table.TransformColumnTypes(Source,{{"Units", Int64.Type}})\nin\n    #"Changed Type"`;
    const files: PbiFiles = new Map([['DataModelSchema', async () => bytes(schema(expr))]]);
    const { wb: back } = await importPowerBi(files, 'T');
    expect(back.sheets[0].rows.slice(0, 3)).toEqual([['Name', 'Units'], ['Apple', 3], ['Pear', 5]]);
  });
  it('reads a CSV file that travels with the project', async () => {
    const expr = 'let\n    Source = Csv.Document(File.Contents("C:\\\\Data\\\\sales.csv"),[Delimiter=",", Encoding=65001]),\n    #"Promoted Headers" = Table.PromoteHeaders(Source, [PromoteAllScalars=true])\nin\n    #"Promoted Headers"';
    const files: PbiFiles = new Map([['p/model.bim', async () => bytes(schema(expr))], ['p/Data/Sales.csv', async () => bytes('Name,Units\nFig,7\n')]]);
    const { wb: back } = await importPowerBi(files, 'T');
    expect(back.sheets[0].rows.slice(0, 2)).toEqual([['Name', 'Units'], ['Fig', 7]]);
  });
  it('says where a table loads from when its rows are not in the file', async () => {
    const expr = 'let\n    Source = Sql.Database("server01", "Sales"),\n    t = Source{[Schema="dbo",Item="Orders"]}[Data]\nin\n    t';
    const res = await importPowerBi(new Map([['DataModelSchema', async () => bytes(schema(expr))]]), 'T');
    expect(res.tablesWithoutRows).toEqual(['Typed']);
    expect(JSON.stringify(res.report.items)).toContain('Sql.Database');
    expect(res.wb.tables[0].name).toBe('Typed');
  });
});

describe('a measure with the name of a table', () => {
  it('COUNTROWS and FILTER still mean the table ("Orders" counting Orders[Order_ID])', async () => {
    const { createWorkbook, addSheet, createTable } = await import('../workbook');
    let w = createWorkbook('x');
    const a = addSheet(w, 'Orders', [['Order_ID', 'Service_Level'], ['a', 'Express'], ['b', 'Standard'], ['c', 'Standard'], ['d', 'Standard']]);
    const made = createTable(a.wb, a.sheet.id, { r1: 0, c1: 0, r2: 4, c2: 1 }, 'Orders');
    w = { ...made.wb, measures: [{ id: 'm1', name: 'Orders', tableId: made.table.id, formula: 'COUNTA(Orders[Order_ID])' }, { id: 'm2', name: '% Express', tableId: made.table.id, formula: 'DIVIDE(CALCULATE(COUNTROWS(Orders), Orders[Service_Level] = "Express"), COUNTROWS(Orders))' }, { id: 'm3', name: 'Express', tableId: made.table.id, formula: 'COUNTROWS(FILTER(Orders, Orders[Service_Level] = "Express"))' }] };
    expect(measureValue(w, '% Express')).toBe(0.25);
    expect(measureValue(w, 'Express')).toBe(1);
    expect(measureValue(w, 'Orders')).toBe(4);
  });
});

describe('space-padded text (.prn)', () => {
  it('splits the columns where every line has a space', async () => {
    const { fixedWidthToTsv } = await import('../../io/importer');
    expect(fixedWidthToTsv('Region     Units     \nNorth      3         \nSouth West 5.5       ')).toBe('Region\tUnits\nNorth\t3\nSouth West\t5.5');
  });
});
