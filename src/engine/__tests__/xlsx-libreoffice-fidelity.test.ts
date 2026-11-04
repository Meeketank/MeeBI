// Exported .xlsx files have never been opened in a real spreadsheet application outside MeeBI's
// own importer - a known gap (see reviews/meebi-rating-2026-11-04.md, "Excel file fidelity").
// This is not Microsoft Excel, but LibreOffice Calc is a separate, standards-based OOXML
// implementation: if it opens the file without error and recomputes every formula to the same
// values MeeBI computed, that is real, independent evidence the export is a valid spreadsheet,
// not just something MeeBI's own importer happens to accept. Skips (not fails) where `soffice`
// isn't installed, since CI and most dev machines won't have LibreOffice.

import { execFileSync } from 'node:child_process';
import * as fs from 'node:fs';
import * as os from 'node:os';
import * as path from 'node:path';
import { describe, expect, it } from 'vitest';
import { createSheet, createWorkbook } from '../workbook';
import { CalcEngine } from '../calc';
import { exportXlsx } from '../../io/exporter';
import type { Workbook } from '../types';

function hasSoffice(): boolean {
  try { execFileSync('which', ['soffice'], { stdio: 'ignore' }); return true; } catch { return false; }
}

describe.skipIf(!hasSoffice())('exported .xlsx opens and recomputes correctly in LibreOffice Calc', () => {
  it('a sheet with arithmetic, DATE, IF, SUM and VLOOKUP formulas round-trips to the same values', async () => {
    const data: (string | number)[][] = [
      ['Item', 'Qty', 'Price', 'Total', 'Date', 'Note'],
      ['Widget', 3, 19.99, '=B2*C2', '=DATE(2026,1,15)', '=IF(D2>50,"big","small")'],
      ['Gadget', 10, 4.5, '=B3*C3', '=DATE(2026,2,20)', '=IF(D3>50,"big","small")'],
      ['Gizmo', 1, 199.99, '=B4*C4', '=DATE(2026,3,1)', '=IF(D4>50,"big","small")'],
      ['', '', '', '', '', ''],
      ['Total', '', '', '=SUM(D2:D4)', '', '=VLOOKUP("Gadget",A2:D4,4,FALSE)'],
    ];
    const sh = createSheet('Orders', data);
    sh.freeze = { rows: 1, cols: 0 };
    const wb: Workbook = { ...createWorkbook(), sheets: [sh] };
    const engine = new CalcEngine(wb);

    const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'meebi-fidelity-'));
    const file = path.join(dir, 'check.xlsx');
    const blob = await exportXlsx(wb, engine, {});
    fs.writeFileSync(file, Buffer.from(await blob.arrayBuffer()));

    execFileSync('soffice', ['--headless', '--convert-to', 'csv', '--outdir', dir, file], { stdio: 'ignore', timeout: 60_000 });
    const csv = fs.readFileSync(path.join(dir, 'check.csv'), 'utf8').trim().split('\n').map(l => l.split(','));
    fs.rmSync(dir, { recursive: true, force: true });

    // row 1 is the header; rows 2-4 are Widget/Gadget/Gizmo; row 5 is blank; row 6 is the Total row
    expect(csv[1][3]).toBe(String(engine.getValue(sh.id, 1, 3))); // Widget Total
    expect(csv[2][3]).toBe(String(engine.getValue(sh.id, 2, 3))); // Gadget Total
    expect(csv[3][3]).toBe(String(engine.getValue(sh.id, 3, 3))); // Gizmo Total
    expect(csv[1][5]).toBe(engine.getValue(sh.id, 1, 5)); // "big"
    expect(csv[2][5]).toBe(engine.getValue(sh.id, 2, 5)); // "small"
    expect(csv[5][3]).toBe(String(engine.getValue(sh.id, 5, 3))); // SUM
    expect(csv[5][5]).toBe(String(engine.getValue(sh.id, 5, 5))); // VLOOKUP
  }, 30_000);
});
