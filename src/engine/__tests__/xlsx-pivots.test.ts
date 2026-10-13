import { describe, it, expect } from 'vitest';
import JSZip from 'jszip';
import { createWorkbook, createSheet, createTable } from '../workbook';
import { CalcEngine } from '../calc';
import { exportXlsx } from '../../io/exporter';
import { importSpreadsheet } from '../../io/importer';
import { dateToSerial } from '../values';
import type { PivotDef, Workbook } from '../types';

export function book(): Workbook {
  let wb = createWorkbook('pivots');
  const d = (y: number, m: number, day: number) => dateToSerial(y, m, day);
  const rows = [
    ['Region', 'Product', 'Date', 'Units', 'Price'],
    ['North', 'Apples', d(2024, 1, 5), 10, 2.5],
    ['South', 'Pears', d(2024, 2, 9), 4, 3],
    ['North', 'Pears', d(2024, 4, 1), 6, 3.25],
    ['East', 'Apples', d(2025, 7, 3), 8, 2.75],
    ['South', 'Apples', d(2025, 11, 20), 12, 2.5],
    ['North', 'Plums', d(2025, 12, 1), 3, 4],
  ];
  const sh = createSheet('Sales', rows);
  for (let r = 1; r < rows.length; r++) sh.styles[`${r}:2`] = { nf: 'dd-mm-yyyy' };
  wb = { ...wb, sheets: [sh] };
  const made = createTable(wb, sh.id, { r1: 0, c1: 0, r2: rows.length - 1, c2: 4 }, 'Sales');
  wb = made.wb;
  const T = made.table.id;
  const base = (id: string, name: string, p: Partial<PivotDef>): PivotDef => ({ id, name, tableId: T, rows: [], cols: [], values: [], filters: [], showRowTotals: true, showColTotals: true, showSubtotals: true, ...p });
  wb.pivots = [
    base('p1', 'Units by region', { rows: [{ table: T, column: 'Region' }], cols: [{ table: T, column: 'Product' }], values: [{ table: T, column: 'Units', agg: 'sum' }, { table: T, column: 'Price', agg: 'avg' }], filters: [{ field: { table: T, column: 'Product' }, values: ['sapples', 'spears'] }] }),
    base('p2', 'By year', { rows: [{ table: T, column: 'Date', dateLevel: 'year' }], values: [{ table: T, column: 'Units', agg: 'count' }], filters: [{ field: { table: T, column: 'Region' }, values: ['snorth'] }], valueDisplay: 'pctGrand' }),
    base('p3', 'By quarter', { rows: [{ table: T, column: 'Date', dateLevel: 'quarter' }], values: [{ table: T, column: 'Units', agg: 'max' }] }),
    base('p4', 'Distinct', { rows: [{ table: T, column: 'Region' }], values: [{ table: T, column: 'Product', agg: 'countDistinct' }] }),
  ];
  return wb;
}

async function exported(wb: Workbook) {
  const blob = await exportXlsx(wb, new CalcEngine(wb));
  const buf = new Uint8Array(await blob.arrayBuffer());
  return { buf, zip: await JSZip.loadAsync(buf) };
}
const text = (zip: JSZip, p: string) => zip.file(p)!.async('string');

describe('Excel PivotTables', () => {
  it('round trips a workbook with a chart and a pivot together', async () => {
    const wb = book();
    wb.sheets[0].charts = [{ id: 'ch', type: 'column', source: { sheetId: wb.sheets[0].id, range: { r1: 0, c1: 3, r2: 6, c2: 4 } }, x: 400, y: 10, w: 400, h: 240, title: 'Units and price' }];
    wb.pivots = wb.pivots.slice(0, 1);
    const { buf, zip } = await exported(wb);
    expect(zip.file('xl/charts/chart1.xml')).toBeTruthy();
    expect(zip.file('xl/pivotTables/pivotTable1.xml')).toBeTruthy();
    // the cache records hold the table rows: Region, Product, Date, Units, Price
    const recs = await text(zip, 'xl/pivotCache/pivotCacheRecords1.xml');
    const first = /<r>(.*?)<\/r>/.exec(recs)![1];
    expect(first).toBe('<x v="0"/><x v="0"/><d v="2024-01-05T00:00:00"/><n v="10"/><n v="2.5"/>');
    const def = await text(zip, 'xl/pivotCache/pivotCacheDefinition1.xml');
    expect(def).toContain('<s v="North"/><s v="South"/><s v="East"/>');
    const mod = await import('exceljs');
    const ExcelJS = (mod as unknown as { default?: typeof mod }).default ?? mod;
    const x = new ExcelJS.Workbook();
    await x.xlsx.load(buf as unknown as ArrayBuffer);
    expect(x.getWorksheet('Sales')!.getCell('D2').value).toBe(10);
    const res = importSpreadsheet(buf);
    expect(res.sheets[0].charts?.[0]).toMatchObject({ type: 'column', title: 'Units and price', source: { range: { r1: 0, c1: 3, r2: 6, c2: 4 } } });
    expect(res.sheets.map(s => s.name)).toContain('Pivot Units by region');
  });

  it('writes pivot caches, records and pivot tables', async () => {
    const { zip } = await exported(book());
    const defs = Object.keys(zip.files).filter(f => /pivotCacheDefinition\d+\.xml$/.test(f));
    const tables = Object.keys(zip.files).filter(f => /pivotTables\/pivotTable\d+\.xml$/.test(f));
    expect(defs.length).toBe(3);
    expect(tables.length).toBe(3);
    const ct = await text(zip, '[Content_Types].xml');
    expect(ct).toContain('spreadsheetml.pivotTable+xml');
    expect(ct).toContain('spreadsheetml.pivotCacheDefinition+xml');
    expect(ct).toContain('spreadsheetml.pivotCacheRecords+xml');
    const wbXml = await text(zip, 'xl/workbook.xml');
    expect(wbXml.match(/<pivotCache cacheId/g)?.length).toBe(3);
    const def1 = await text(zip, defs[0]);
    expect(def1).toContain('<worksheetSource ref="A1:E7" sheet="Sales"/>');
    expect(def1).toContain('refreshOnLoad="1"');
    expect(def1).toContain('<cacheField name="Region" numFmtId="0"><sharedItems ');
    const rec1 = await text(zip, defs[0].replace('Definition', 'Records'));
    expect(rec1.match(/<r>/g)?.length).toBe(6);
    const pt = await Promise.all(tables.map(t => text(zip, t)));
    const p1 = pt.find(x => x.includes('<dataField name="Sum of Units"'))!;
    expect(p1).toContain('subtotal="sum"');
    expect(p1).toContain('<dataField name="Average of Price" fld="4" subtotal="average"');
    expect(p1).toMatch(/<rowFields count="1"><field x="0"\/><\/rowFields>/);
    expect(p1).toMatch(/<colFields count="2"><field x="1"\/><field x="-2"\/><\/colFields>/);
    expect(p1).toContain('h="1"'); // Plums hidden by the filter
    const p2 = pt.find(x => x.includes('percentOfTotal'))!;
    expect(p2).toContain('<pageField fld="0" item=');
    expect(p2).toContain('subtotal="count"');
    const def2 = await text(zip, defs[1]);
    expect(def2).toContain('groupBy="years"');
    const def3 = await text(zip, defs[2]);
    expect(def3).toContain('groupBy="quarters"');
    expect(def3).toContain('databaseField="0"');
    const p3 = pt.find(x => x.includes('subtotal="max"'))!;
    expect(p3).toMatch(/<rowFields count="2"><field x="5"\/><field x="2"\/><\/rowFields>/);
  });

  it('keeps the numbers on each pivot sheet and reopens in ExcelJS', async () => {
    const { buf } = await exported(book());
    const mod = await import('exceljs');
    const ExcelJS = (mod as unknown as { default?: typeof mod }).default ?? mod;
    const x = new ExcelJS.Workbook();
    await x.xlsx.load(buf as unknown as ArrayBuffer);
    expect(x.worksheets.map(w => w.name)).toEqual(['Sales', 'Pivot Units by region', 'Pivot By year', 'Pivot By quarter', 'Pivot Distinct']);
    const res = importSpreadsheet(buf);
    const s1 = res.sheets.find(s => s.name === 'Pivot Units by region')!;
    // header then North: Apples units 10, Pears units 6
    const north = s1.rows.find(r => r[0] === 'North')!;
    expect(north.slice(1, 5)).toEqual([10, 2.5, 6, 3.25]);
    const s4 = res.sheets.find(s => s.name === 'Pivot Distinct')!;
    expect(s4.rows.flat().some(v => typeof v === 'string' && v.startsWith('Saved as values: Excel cannot rebuild this pivot because Excel PivotTables over cells have no distinct count'))).toBe(true);
    const s2 = res.sheets.find(s => s.name === 'Pivot By year')!;
    expect(s2.rows[0]).toEqual(['Region', 'North']);
  });

  it('writes a PivotTable placed on a sheet over its own cells', async () => {
    const wb = book();
    const sid = wb.sheets[0].id;
    const T = wb.tables[0].id;
    wb.pivots = [{ ...wb.pivots[0], id: 'pp', name: 'Placed', filters: [], place: { sheetId: sid, r: 2, c: 7 }, layout: 'tabular',
      values: [{ table: T, column: 'Units', agg: 'sum', showAs: { kind: 'runningTotal', base: 'Region|' } }] }];
    const { syncPivots } = await import('../pivotLayout');
    const { Model } = await import('../model');
    const drawn = syncPivots(wb, new Model(wb, new CalcEngine(wb))).wb;
    expect(drawn.sheets[0].rows[2][7]).toBe('Sum of Units');
    const { zip } = await exported(drawn);
    expect(Object.keys(zip.files).filter(f => /worksheets\/sheet\d+\.xml$/.test(f)).length).toBe(1);
    const rels = await text(zip, 'xl/worksheets/_rels/sheet1.xml.rels');
    expect(rels).toContain('pivotTables/pivotTable1.xml');
    const pt = await text(zip, 'xl/pivotTables/pivotTable1.xml');
    expect(pt).toMatch(/<location ref="H3:/);
    expect(pt).toContain('showDataAs="runTotal" baseField="0"');
    expect(pt).toContain('outline="0" outlineData="0"');
  });
});
