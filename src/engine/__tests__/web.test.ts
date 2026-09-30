import { describe, it, expect } from 'vitest';
import { normalizeWebUrl, parseWebPayload, nameFromUrl } from '../../io/web';
import { autoFormatSheet } from '../autoformat';
import { createWorkbook, createSheet } from '../workbook';

describe('web data connector', () => {
  it('turns share links into data links', () => {
    expect(normalizeWebUrl('https://docs.google.com/spreadsheets/d/abc_123/edit#gid=42')).toBe('https://docs.google.com/spreadsheets/d/abc_123/export?format=csv&gid=42');
    expect(normalizeWebUrl('https://github.com/o/r/blob/main/data/sales.csv')).toBe('https://raw.githubusercontent.com/o/r/main/data/sales.csv');
    expect(normalizeWebUrl('https://www.dropbox.com/s/x/a.csv?dl=0')).toContain('dl=1');
    expect(normalizeWebUrl('example.com/a.csv')).toBe('https://example.com/a.csv');
  });
  it('parses CSV and JSON records (nested objects flattened)', () => {
    expect(parseWebPayload('Region,Sales\nNorth,10\nSouth,20\n')).toEqual([['Region', 'Sales'], ['North', '10'], ['South', '20']]);
    const g = parseWebPayload(JSON.stringify({ meta: { n: 2 }, data: [{ id: 1, city: { name: 'Pune' } }, { id: 2, city: { name: 'Delhi' }, extra: true }] }), 'application/json');
    expect(g).toEqual([['id', 'city.name', 'extra'], ['1', 'Pune', ''], ['2', 'Delhi', 'true']]);
    expect(() => parseWebPayload('<!doctype html><html></html>')).toThrow(/web page/);
    expect(nameFromUrl('https://x.org/files/monthly_sales-2025.csv')).toBe('Monthly Sales 2025');
  });
});

describe('auto-format sheet', () => {
  it('removes empty rows on top, freezes the header and formats numbers', () => {
    const wb0 = createWorkbook();
    const sh = createSheet('Data', [[], [], [null, 'Date', 'Region', 'Revenue', 'Growth %'], [null, 45000, 'North', 12500.5, 0.12], [null, 45031, 'South', 9800, 0.08]]);
    const wb = { ...wb0, sheets: [sh] };
    const { wb: out, changes } = autoFormatSheet(wb, sh.id, () => null, '$');
    const s = out.sheets[0];
    expect(s.rows[0]).toEqual(['Date', 'Region', 'Revenue', 'Growth %']);
    expect(s.freeze.rows).toBe(1);
    expect(s.styles['1:0']?.nf).toBe('dd-mmm-yyyy');
    expect(s.styles['1:2']?.nf).toBe('"$"#,##0.00');
    expect(s.styles['1:3']?.nf).toBe('0.0%');
    expect(changes.join(' ')).toMatch(/removed 2 empty rows/);
  });
});
