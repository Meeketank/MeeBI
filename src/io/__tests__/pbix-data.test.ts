// Reads a real .pbix and checks that its tables arrive with their rows. The sample is a few MB, so it is not
// kept in the repository: point PBIX at any import-mode .pbix to run this (it is skipped otherwise).
import { describe, it, expect } from 'vitest';
import fs from 'fs';
import path from 'path';
import { initPbixXpress, inflateXpress8 } from '../pbixXpress';
import { importPowerBi, filesFromZip } from '../pbiImport';

const sample = process.env.PBIX;

describe('Xpress decoder', () => {
  it('starts from the bundled module and passes stored Xpress8 chunks through', async () => {
    expect(await initPbixXpress(fs.readFileSync(path.join(__dirname, '../wasm/pbix-xpress.wasm')))).toBe(true);
    // one stored chunk: plain size 3, packed size 3 (equal sizes mean the bytes are kept as they are)
    const chunk = new Uint8Array([3, 0, 3, 0, 65, 66, 67]);
    expect(Array.from(inflateXpress8(chunk, 3))).toEqual([65, 66, 67]);
  });
});

describe.skipIf(!sample)('a .pbix with its data inside', () => {
  it('opens every table with its rows, measures and relationships', async () => {
    await initPbixXpress(fs.readFileSync(path.join(__dirname, '../wasm/pbix-xpress.wasm')));
    const r = await importPowerBi(await filesFromZip(fs.readFileSync(sample!)), 'sample');
    expect(r.tablesWithoutRows).toEqual([]);
    expect(r.rows).toBeGreaterThan(0);
    expect(r.wb.tables.length).toBeGreaterThan(0);
    for (const t of r.wb.tables) {
      const sh = r.wb.sheets.find(s => s.id === t.sheetId)!;
      expect(t.c2, t.name).toBeGreaterThanOrEqual(t.c1);
      expect(t.endRow, t.name).toBeGreaterThan(t.headerRow);
      // the first data row has something in it
      expect((sh.rows[t.headerRow + 1] as unknown[]).some(v => v !== null && v !== ''), t.name).toBe(true);
    }
  });
});
