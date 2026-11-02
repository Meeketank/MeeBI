// Regression tests for the import problems found in the failure-point audit (I1–I19).
import { describe, it, expect } from 'vitest';
import * as XLSX from 'xlsx';
import { importCsv, importSpreadsheet } from '../../io/importer';
import { parseInput } from '../values';

const rows = (csv: string) => importCsv(csv, 'T', 'dmy');

describe('audit: reading CSV files', () => {
  it('keeps one table across a blank line', () => {
    const r = rows('Name,Sales\nA,1\nB,2\n\nC,3\nD,4\n');
    expect(r.sheets[0].rows).toEqual([['Name', 'Sales'], ['A', 1], ['B', 2], ['C', 3], ['D', 4]]);
    expect(r.tables.length).toBe(1);
    expect(r.warnings.join(' ')).toMatch(/blank line/);
  });
  it('does not let an unclosed quote swallow the rest of the file', () => {
    const r = rows('Name,Note\nA,"oops\nB,fine\nC,ok\n');
    expect(r.sheets[0].rows.length).toBe(4);
    expect(r.warnings.join(' ')).toMatch(/line 2/);
  });
  it('warns about a row with more values than headings', () => {
    expect(rows('Name,Sales\nA,1\nB,Smith, Jr,2\nC,3\n').warnings.join(' ')).toMatch(/row 3/);
  });
  it('reads quoted decimal commas in a comma file, and dotted thousands in a semicolon file', () => {
    expect(rows('Name,Price\nA,"12,50"\nB,"3,75"\n').sheets[0].rows.slice(1)).toEqual([['A', 12.5], ['B', 3.75]]);
    expect(rows('Name;Price\nA;1.500\nB;2.300\nC;4.100\n').sheets[0].rows.slice(1).map(x => x[1])).toEqual([1500, 2300, 4100]);
  });
  it('keeps long numbers and codes as text', () => {
    expect(rows('ID,Amt\n1234567890123456789,5\n4111111111111111,6\n').sheets[0].rows.slice(1).map(x => x[0])).toEqual(['1234567890123456789', '4111111111111111']);
    expect(rows('Code,Amt\n12E4,5\n3E10,6\n').sheets[0].rows.slice(1).map(x => x[0])).toEqual(['12E4', '3E10']);
  });
  it('keeps a real row whose name starts with Total', () => {
    expect(rows('Store,Sales\nA,1\nB,2\nTotal Wine,5\n').sheets[0].rows.length).toBe(4);
  });
  it('names blank and repeated headings', () => {
    expect(rows('Sales,Sales,,x\n1,2,3,4\n').sheets[0].rows[0]).toEqual(['Sales', 'Sales (2)', 'Column 3', 'x']);
  });
  it('turns time zone offsets into one clock', () => {
    const r = rows('When,V\n2025-01-01T23:30:00Z,1\n2025-01-01T23:30:00+05:30,2\n').sheets[0].rows;
    expect(r[1][0] as number).toBeCloseTo(45658 + 23.5 / 24, 5);
    expect(r[2][0] as number).toBeCloseTo(45658 + 18 / 24, 5);
  });
  it('reads a trailing minus, space-grouped thousands and currency after the number', () => {
    expect(rows('A,B\nx,100-\ny,"1 234"\nz,12 €\n').sheets[0].rows.slice(1).map(x => x[1])).toEqual([-100, 1234, 12]);
  });
  it('does not read "1,23" as 123', () => {
    expect(parseInput('1,23').value).toBe('1,23');
  });
});

describe('audit: reading Excel files', () => {
  it('fills the label of a merged cell down its rows', () => {
    const ws = XLSX.utils.aoa_to_sheet([['Region', 'Sales'], ['East', 1], [null, 2], [null, 3], ['West', 4]]);
    ws['!merges'] = [{ s: { r: 1, c: 0 }, e: { r: 3, c: 0 } }];
    const wb = XLSX.utils.book_new(); XLSX.utils.book_append_sheet(wb, ws, 'M');
    const r = importSpreadsheet(new Uint8Array(XLSX.write(wb, { type: 'array', bookType: 'xlsx' })));
    expect(r.sheets[0].rows.slice(1).map(x => x[0])).toEqual(['East', 'East', 'East', 'West']);
  });
  it('uses a SheetJS version without the known security holes', () => {
    const [maj, min] = XLSX.version.split('.').map(Number);
    expect(maj > 0 || min >= 20).toBe(true);
  });
});

describe('audit: Mac (1904) workbooks', () => {
  it('moves dates of a 1904 workbook to the right day', () => {
    const wb = XLSX.utils.book_new();
    const ws = XLSX.utils.aoa_to_sheet([['Date', 'V'], [new Date(Date.UTC(2024, 0, 15)), 1]], { cellDates: true });
    XLSX.utils.book_append_sheet(wb, ws, 'S');
    (wb as unknown as { Workbook: object }).Workbook = { WBProps: { date1904: true } };
    const r = importSpreadsheet(new Uint8Array(XLSX.write(wb, { type: 'array', bookType: 'xlsx' })));
    // 15 Jan 2024 is serial 45306 in the usual (1900) system
    expect(Math.floor(r.sheets[0].rows[1][0] as number)).toBe(45306);
  });
});
