// Regression tests for the export problems found in the failure-point audit (X1, X2, X6, X8).
import { describe, it, expect } from 'vitest';
import { CalcEngine } from '../calc';
import { createWorkbook } from '../workbook';
import { exportCsvReport, EXCEL_CELL_MAX } from '../../io/exporter';
import { isRiskyCsvText, guardCsvText } from '../../security/csvSafety';
import { bigTableGaps } from '../../ui/shell/fileActions';
import type { Workbook } from '../types';

describe('audit: export', () => {
  it('leaves hidden rows out of a CSV unless asked (X1)', () => {
    const wb: Workbook = createWorkbook();
    wb.sheets[0] = { ...wb.sheets[0], rows: [['A', 'B'], ['shown', 1], ['hidden', 2], ['shown too', 3]], hiddenRows: { 2: true } };
    const e = new CalcEngine(wb); e.fullRecalc(wb);
    const r = exportCsvReport(wb.sheets[0], e, 'protect');
    expect(r.skipped).toBe(1);
    expect(r.csv).not.toContain('hidden');
    expect(exportCsvReport(wb.sheets[0], e, 'protect', { includeHidden: true }).csv).toContain('hidden');
  });
  it('writes phone numbers and a lone dash as they are (X2)', () => {
    for (const t of ['+91 98765 43210', '-', '+1 (555) 010-2000', '--']) {
      expect(isRiskyCsvText(t), t).toBe(false);
      expect(guardCsvText(t)).toBe(t);
    }
    for (const t of ['=1+1', '+cmd|"/C calc"!A0', '-2+3+cmd|x', '@SUM(1)']) expect(isRiskyCsvText(t), t).toBe(true);
  });
  it('knows Excel\'s cell limit (X6)', () => {
    expect(EXCEL_CELL_MAX).toBe(32_767);
  });
  it('says when a big table holds more rows than its sheet (X8)', () => {
    const gaps = bigTableGaps({ sheets: [], tables: [{ name: 'Orders', big: { rows: 2_000_000 } }, { name: 'Small' }] }, () => 1000);
    expect(gaps).toHaveLength(1);
    expect(gaps[0]).toMatch(/Orders has 2,000,000 rows; the file gets the 1,000 on its sheet \(Excel holds at most 1,048,576 rows a sheet\)/);
  });
});
