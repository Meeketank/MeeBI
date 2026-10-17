import { describe, it, expect } from 'vitest';
import JSZip from 'jszip';
import { CalcEngine } from '../calc';
import { Model } from '../model';
import { syncPivots } from '../pivotLayout';
import { exportXlsx } from '../../io/exporter';
import { importSpreadsheet, mergeImport } from '../../io/importer';
import { createWorkbook, createSheet } from '../workbook';
import { book } from './xlsx-pivots.test';
import type { PivotDef, Workbook } from '../types';

async function roundTrip(wb: Workbook, edit?: (zip: JSZip) => Promise<void>) {
  const drawn = syncPivots(wb, new Model(wb, new CalcEngine(wb))).wb;
  const blob = await exportXlsx(drawn, new CalcEngine(drawn));
  let buf: Uint8Array = new Uint8Array(await blob.arrayBuffer());
  if (edit) {
    const zip = await JSZip.loadAsync(buf);
    await edit(zip);
    buf = await zip.generateAsync({ type: 'uint8array' });
  }
  const res = importSpreadsheet(buf);
  const out = mergeImport(createWorkbook('back'), res, true);
  return { drawn, res, out };
}

function placed(wb: Workbook, p: Partial<PivotDef>): Workbook {
  const host = createSheet('Report');
  const T = wb.tables[0].id;
  const def: PivotDef = { id: 'pp', name: 'Placed', tableId: T, rows: [], cols: [], values: [], filters: [], showRowTotals: true, showColTotals: true, showSubtotals: true, layout: 'compact', place: { sheetId: host.id, r: 2, c: 1 }, ...p };
  return { ...wb, sheets: [...wb.sheets, host], pivots: [def] };
}

describe('Importing Excel PivotTables', () => {
  it('reads rows, columns, values, filters, layout and totals back into a placed pivot', async () => {
    const wb0 = book();
    const T = wb0.tables[0].id;
    const wb = placed(wb0, {
      rows: [{ table: T, column: 'Region' }, { table: T, column: 'Product' }],
      cols: [{ table: T, column: 'Date', dateLevel: 'year' }],
      values: [{ table: T, column: 'Units', agg: 'sum' }, { table: T, column: 'Price', agg: 'avg', label: 'Avg price', showAs: { kind: 'pctCol' } }],
      filters: [{ field: { table: T, column: 'Product' }, values: ['sapples', 'spears'], axis: true }],
      layout: 'tabular', showSubtotals: false, showRowTotals: false,
    });
    const { out, res } = await roundTrip(wb);
    expect(res.pivots?.length).toBe(1);
    expect(out.pivots).toHaveLength(1);
    const p = out.pivots[0];
    const table = out.tables.find(t => t.id === p.tableId)!;
    expect(out.sheets.find(s => s.id === table.sheetId)!.name).toBe('Sales');
    expect(p.rows.map(f => f.column)).toEqual(['Region', 'Product']);
    expect(p.cols).toEqual([{ table: table.id, column: 'Date', dateLevel: 'year' }]);
    expect(p.values.map(v => [v.column, v.agg, v.label, v.showAs?.kind])).toEqual([['Units', 'sum', undefined, undefined], ['Price', 'avg', 'Avg price', 'pctCol']]);
    expect(p.layout).toBe('tabular');
    expect(p.showSubtotals).toBe(false);
    expect(p.showRowTotals).toBe(false);
    expect(p.showColTotals).toBe(true);
    // the hidden Plums item comes back as a filter on the row field, not a report filter
    expect(p.filters).toHaveLength(1);
    expect(p.filters[0].field.column).toBe('Product');
    expect(p.filters[0].axis).toBe(true);
    expect([...p.filters[0].values!].sort()).toEqual(['sapples', 'spears']);
    const host = out.sheets.find(s => s.id === p.place!.sheetId)!;
    expect(host.name).toBe('Report');
    expect(p.place).toMatchObject({ r: 2, c: 1 });
    // no table was detected over the pivot's own cells
    expect(out.tables.filter(t => t.sheetId === host.id)).toHaveLength(0);
  });

  it('keeps report filters with the picked item, date groupings and Show Values As with a base field', async () => {
    const wb0 = book();
    const T = wb0.tables[0].id;
    const wb = placed(wb0, {
      rows: [{ table: T, column: 'Date', dateLevel: 'quarter' }],
      values: [{ table: T, column: 'Units', agg: 'sum', showAs: { kind: 'runningTotal', base: 'Date|quarter' } }, { table: T, column: 'Units', agg: 'max' }],
      filters: [{ field: { table: T, column: 'Region' }, values: ['snorth'] }],
      layout: 'outline',
    });
    const { drawn, out } = await roundTrip(wb);
    const p = out.pivots[0];
    expect(p.rows).toEqual([{ table: p.tableId, column: 'Date', dateLevel: 'quarter' }]);
    expect(p.filters).toEqual([{ field: { table: p.tableId, column: 'Region' }, values: ['snorth'] }]);
    expect(p.filters[0].axis).toBeUndefined();
    expect(p.values[0].showAs).toEqual({ kind: 'runningTotal', base: 'Date|quarter' });
    expect(p.values[1].agg).toBe('max');
    expect(p.layout).toBe('outline');
    // one report filter and a blank row above the table, as before
    expect({ r: p.place!.r, c: p.place!.c }).toEqual({ r: drawn.pivots[0].place!.r, c: drawn.pivots[0].place!.c });
  });

  it('draws the imported pivot from its source when the workbook opens', async () => {
    const wb0 = book();
    const T = wb0.tables[0].id;
    const wb = placed(wb0, { rows: [{ table: T, column: 'Region' }], values: [{ table: T, column: 'Units', agg: 'sum' }] });
    const { drawn, out } = await roundTrip(wb);
    const again = syncPivots(out, new Model(out, new CalcEngine(out))).wb;
    const host = again.sheets.find(s => s.name === 'Report')!;
    const was = drawn.sheets.find(s => s.name === 'Report')!;
    expect(host.rows.slice(2, 8).map(r => r.slice(1, 3))).toEqual(was.rows.slice(2, 8).map(r => r.slice(1, 3)));
  });

  it('keeps the saved values when the source cannot be found', async () => {
    const wb0 = book();
    const T = wb0.tables[0].id;
    const wb = placed(wb0, { rows: [{ table: T, column: 'Region' }], values: [{ table: T, column: 'Units', agg: 'sum' }] });
    const { drawn, out, res } = await roundTrip(wb, async zip => {
      const p = Object.keys(zip.files).find(f => /pivotCacheDefinition\d+\.xml$/.test(f))!;
      const xml = await zip.file(p)!.async('string');
      zip.file(p, xml.replace(/<cacheSource type="worksheet">[\s\S]*?<\/cacheSource>/, '<cacheSource type="external" connectionId="1"/>'));
    });
    expect(out.pivots).toHaveLength(0);
    expect(res.warnings.some(w => /keeps its saved values only: it reads from a data connection/.test(w))).toBe(true);
    const host = out.sheets.find(s => s.name === 'Report')!;
    const was = drawn.sheets.find(s => s.name === 'Report')!;
    expect(host.rows[3]?.[1]).toBe(was.rows[3][1]);
    expect(host.rows[3]?.[2]).toBe(was.rows[3][2]);
  });

  it('makes the source range a table when the file has none over it, and reads Excel 2010 Show Values As', async () => {
    const wb0 = book();
    const T = wb0.tables[0].id;
    const wb = placed(wb0, { rows: [{ table: T, column: 'Region' }], values: [{ table: T, column: 'Units', agg: 'sum' }] });
    const { out } = await roundTrip(wb, async zip => {
      // drop the table part so the source is a plain range, and give the value an extension Show Values As
      for (const f of Object.keys(zip.files).filter(f => /tables\/table\d+\.xml$/.test(f))) zip.remove(f);
      const s1 = await zip.file('xl/worksheets/sheet1.xml')!.async('string');
      zip.file('xl/worksheets/sheet1.xml', s1.replace(/<tableParts[\s\S]*?<\/tableParts>/, ''));
      const pt = Object.keys(zip.files).find(f => /pivotTables\/pivotTable\d+\.xml$/.test(f))!;
      const xml = await zip.file(pt)!.async('string');
      zip.file(pt, xml.replace(/<dataField ([^>]*?)\/>/, '<dataField $1><extLst><ext uri="{E15A36E0-9728-4e99-A89B-3F7291B0FE68}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"><x14:dataField pivotShowAs="percentOfParentRow"/></ext></extLst></dataField>'));
    });
    const p = out.pivots[0];
    expect(p).toBeTruthy();
    const t = out.tables.find(x => x.id === p.tableId)!;
    expect(t).toMatchObject({ headerRow: 0, c1: 0, c2: 4, endRow: 6 });
    expect(p.values[0].showAs?.kind).toBe('pctParentRow');
  });
});
