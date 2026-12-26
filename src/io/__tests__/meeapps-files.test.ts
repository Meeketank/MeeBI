// MeeSite and MeeForms keep their data in Drive as .meebi workbooks, so MeeBI is where the MeeBuilds Applications meet for analysis.
// These fixtures are what those apps write (MeeSite: site/meebi.ts, MeeForms: packages/form-schema/src/meebi.ts),
// before gzip. MeeBI must open them as they are, and keep every sheet (the hidden app sheets too) when it saves.
import { describe, it, expect } from 'vitest';
import { gzipSync } from 'fflate';
import { readFileSync } from 'node:fs';
import { workbookFromFile, workbookToBlob } from '../persist';

const fixture = (name: string) => new Blob([gzipSync(new Uint8Array(readFileSync(new URL(`./fixtures/${name}`, import.meta.url))))]);

describe('.meebi files written by MeeSite and MeeForms', () => {
  it('opens a MeeSite site: the Products table, the details and the hidden site sheet', async () => {
    const { wb } = await workbookFromFile(fixture('meesite-site.meebi.json'));
    expect(wb.sheets.map(s => s.name)).toEqual(['Products', 'Site details', 'MeeSite site']);
    expect(wb.sheets[2]!.hidden).toBe(true);
    const t = wb.tables.find(x => x.name === 'Products')!;
    expect(t.sheetId).toBe(wb.sheets[0]!.id);
    const products = wb.sheets[0]!;
    expect(products.rows[0]![1]).toBe('name');
    expect(typeof products.rows[1]![3]).toBe('number'); // prices are numbers, ready for sums and charts
    expect(t.endRow).toBe(products.rows.length - 1);
    expect(wb.relationships).toEqual([]); expect(wb.measures).toEqual([]);
  });

  it('opens MeeForms responses with the form kept in a hidden sheet', async () => {
    const { wb } = await workbookFromFile(fixture('meeforms-responses.meebi.json'));
    expect(wb.sheets.map(s => s.name)).toEqual(['Responses', 'MeeForms form']);
    expect(wb.sheets[0]!.rows.map(r => r?.[1])).toEqual(['Name', 'Asha', 'Ravi']);
    expect(wb.tables[0]!.endRow).toBe(2);
    expect(wb.sheets[1]!.hidden).toBe(true);
  });

  it('saving in MeeBI keeps the app sheets exactly, so the app reads its data back', async () => {
    for (const f of ['meesite-site.meebi.json', 'meeforms-responses.meebi.json']) {
      const { wb } = await workbookFromFile(fixture(f));
      const again = (await workbookFromFile(await workbookToBlob(wb))).wb;
      const app = again.sheets[again.sheets.length - 1]!;
      expect(app.hidden).toBe(true);
      expect(app.rows).toEqual(wb.sheets[wb.sheets.length - 1]!.rows);
      expect(JSON.parse(app.rows.slice(1).map(r => String(r?.[0] ?? '')).join(''))).toBeTruthy();
    }
  });
});
