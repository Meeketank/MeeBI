// QA release blocker (P1, calculation and file fidelity): unsupported formulas are named when a
// file is opened, and an export says what the target file can't carry.

import { describe, it, expect } from 'vitest';
import * as XLSX from 'xlsx';
import { importSpreadsheet } from '../importer';
import { exportNotes, exportNotesSummary } from '../exportCheck';
import { createWorkbook, setCells } from '../../engine/workbook';
import { UNAVAILABLE } from '../../engine/formula/unavailable';
import '../../engine/formula/functions';

function xlsxWith(cells: Record<string, string | number>): Uint8Array {
  const ws: XLSX.WorkSheet = {};
  for (const [a, v] of Object.entries(cells)) ws[a] = typeof v === 'string' && v.startsWith('=') ? { t: 'n', f: v.slice(1), v: 0 } : { t: typeof v === 'number' ? 'n' : 's', v };
  ws['!ref'] = 'A1:C5';
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, 'Data');
  return new Uint8Array(XLSX.write(wb, { type: 'array', bookType: 'xlsx' }));
}

describe('opening a file', () => {
  it('names functions MeeBI cannot work out here, with the reason and the cells', () => {
    const res = importSpreadsheet(xlsxWith({ A1: 'Price', A2: '=STOCKHISTORY("MSFT",TODAY())', A3: '=CUBEVALUE("Sales","[Measures].[Revenue]")', A4: '=SUM(1,2)' }));
    const items = res.report!.items.filter(i => i.status === 'unsupported' && i.area === 'formulas');
    const labels = items.map(i => i.label);
    expect(labels).toContain('Function STOCKHISTORY');
    expect(labels).toContain('Function CUBEVALUE');
    expect(items.find(i => i.label === 'Function STOCKHISTORY')!.detail).toMatch(/#N\/A.*stock service/);
    expect(items.find(i => i.label === 'Function STOCKHISTORY')!.where).toEqual(['Data!A2']);
    expect(labels.some(l => l.includes('SUM'))).toBe(false);
  });
  it('DETECTLANGUAGE works offline, so it is not listed as unavailable', () => {
    expect(UNAVAILABLE.has('DETECTLANGUAGE')).toBe(false);
    expect(UNAVAILABLE.has('WEBSERVICE')).toBe(true);
  });
});

describe('exporting a file', () => {
  const wb0 = createWorkbook('Sales');
  const wb = {
    ...wb0,
    sheets: [setCells(wb0.sheets[0], [{ r: 0, c: 0, v: 'Total' }, { r: 0, c: 1, v: '=CAGR(100,200,5)' }, { r: 1, c: 1, v: '=SUM(1,2)' }])],
    measures: [{ id: 'm1', name: 'Revenue', table: 't', expression: 'SUM(Sales[Amount])' } as never],
    reports: [{ id: 'r', name: 'Report', pages: [{ id: 'p', name: 'Page 1', visuals: [], filters: [] }] }],
  };
  it('xlsx: MeeBI-only functions arrive as values; dashboards and measures are not in the file', () => {
    const notes = exportNotes(wb, 'xlsx');
    expect(notes.find(n => n.label === 'Function CAGR')).toMatchObject({ level: 'changed', count: 1, where: ['Sheet1!B1'] });
    expect(notes.find(n => n.label === 'Dashboards')).toMatchObject({ level: 'lost', count: 1 });
    expect(notes.find(n => n.label === 'Measures')).toMatchObject({ level: 'lost', count: 1 });
    expect(notes.some(n => n.label.includes('SUM'))).toBe(false);
    expect(exportNotesSummary(notes, 'xlsx')).toMatch(/^Not in the Excel file: dashboards \(1\), measures \(1\)\. Arrives as values only: function cagr \(1\)\. Save as \.meebi/);
  });
  it('a plain workbook exports with nothing to say', () => {
    const plain = { ...wb0, sheets: [setCells(wb0.sheets[0], [{ r: 0, c: 0, v: '=SUM(1,2)' }])] };
    expect(exportNotes(plain, 'xlsx')).toEqual([]);
  });
  it('Power BI: sheet formulas go as values; csv: one sheet, values only', () => {
    expect(exportNotes({ ...wb, tables: [{ id: 't' } as never] }, 'pbit').find(n => n.label === 'Sheet formulas')).toBeDefined();
    expect(exportNotes({ ...wb, sheets: [...wb.sheets, { ...wb.sheets[0], id: 's2', name: 'Two' }] }, 'csv').map(n => n.label)).toEqual(['Other sheets', 'Formulas and formatting']);
  });
});
