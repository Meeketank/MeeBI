// Second audit, part E: limits are said where they are hit, never silent.
import { describe, it, expect } from 'vitest';
import * as XLSX from 'xlsx';
import { planForecast, FORECAST_POINT_LIMIT } from '../forecastSheet';
import { autoRelateSkipped, AUTO_RELATE_TABLE_LIMIT } from '../autoRelate';
import { importSpreadsheet, mergeImport } from '../../io/importer';
import { createWorkbook, createTable, addSheet } from '../workbook';
import { Model } from '../model';
import { CalcEngine } from '../calc';
import type { Workbook } from '../types';

describe('forecast sheet past its point cap', () => {
  it('says where it stopped short of the end', () => {
    const p = planForecast({ timeline: [1, 2, 3, 4], values: [10, 12, 14, 16], hasEts: false, end: 50_000 });
    expect(p.future).toBe(FORECAST_POINT_LIMIT);
    expect(p.stoppedAt).toBe(4 + FORECAST_POINT_LIMIT);
  });
  it('a forecast that reaches its end has no note', () => {
    expect(planForecast({ timeline: [1, 2, 3, 4], values: [10, 12, 14, 16], hasEts: false, end: 10 }).stoppedAt).toBeUndefined();
  });
});

describe('automatic links above the table cap', () => {
  it('say they were not guessed', () => {
    let wb: Workbook = createWorkbook();
    wb.sheets[0] = { ...wb.sheets[0], rows: [['A'], [1]] };
    wb = createTable(wb, wb.sheets[0].id, { r1: 0, c1: 0, r2: 1, c2: 0 }, 'T0').wb;
    expect(autoRelateSkipped(new Model(wb, new CalcEngine(wb)))).toBeNull();
    for (let i = 1; i <= AUTO_RELATE_TABLE_LIMIT; i++) {
      const r = addSheet(wb, `S${i}`, [['A'], [i]]);
      wb = createTable(r.wb, r.sheet.id, { r1: 0, c1: 0, r2: 1, c2: 0 }, `T${i}`).wb;
    }
    expect(autoRelateSkipped(new Model(wb, new CalcEngine(wb)))).toMatch(/121 tables, more than the 120/);
  }, 60_000);
});

describe('Excel names that belong to one sheet', () => {
  it('a name used on one sheet only keeps working', () => {
    const book = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(book, XLSX.utils.aoa_to_sheet([['Rate', 0.2], ['Price', 100]]), 'Inputs');
    const calc = XLSX.utils.aoa_to_sheet([['Tax']]);
    calc.A2 = { t: 'n', f: 'Inputs!B2*TaxRate', v: 20 };
    calc['!ref'] = 'A1:A2';
    XLSX.utils.book_append_sheet(book, calc, 'Calc');
    book.Workbook = { Names: [{ Name: 'TaxRate', Ref: 'Inputs!$B$1', Sheet: 1 }, { Name: 'Dup', Ref: 'Inputs!$B$1', Sheet: 0 }, { Name: 'Dup', Ref: 'Inputs!$B$2', Sheet: 1 }] };
    const res = importSpreadsheet(new Uint8Array(XLSX.write(book, { type: 'array', bookType: 'xlsx' })));
    expect(res.names?.map(n => n.name)).toContain('TaxRate');
    expect(res.names?.map(n => n.name)).not.toContain('Dup');
    const wb = mergeImport(createWorkbook(), res, true);
    const sh = wb.sheets.find(s => s.name === 'Calc')!;
    expect(new CalcEngine(wb).getValue(sh.id, 1, 0)).toBe(20);
  });
});
