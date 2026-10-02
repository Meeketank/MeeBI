import { describe, it, expect } from 'vitest';
import { normalizeWebUrl, parseWebPayload, nameFromUrl } from '../../io/web';
import { autoFormatSheet } from '../autoformat';
import { createWorkbook, createSheet, getStyle, currentRegion, insertOrDelete } from '../workbook';
import { detectTables } from '../../io/detect';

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
    expect(getStyle(s, 1, 0)?.nf).toBe('dd-mmm-yyyy');
    expect(getStyle(s, 1, 2)?.nf).toBe('"$"#,##0.00');
    expect(getStyle(s, 1, 3)?.nf).toBe('0.0%');
    expect(changes.join(' ')).toMatch(/removed 2 empty rows/);
  });

  it('formats every table on a sheet, not just the biggest one', () => {
    // the user's case: a Name list, a blank row, then an Age list underneath
    const wb0 = createWorkbook();
    const sh = createSheet('Data', [['Name'], ['Meeket'], ['Aryan'], ['Dhruv'], ['Kanishk'], [], ['Age'], [12], [14], [16], [17]]);
    const { wb: out, changes } = autoFormatSheet({ ...wb0, sheets: [sh] }, sh.id, () => null, '$');
    const s = out.sheets[0];
    expect(s.styles['0:0']?.b).toBe(true);
    expect(s.styles['6:0']?.b).toBe(true);           // the second heading is a heading too
    expect(getStyle(s, 7, 0)?.b).toBeFalsy();
    expect(getStyle(s, 7, 0)?.ha).toBe('right');      // ages line up as numbers
    expect(s.headerBlocks).toEqual([{ r1: 0, c1: 0, r2: 4, c2: 0 }, { r1: 6, c1: 0, r2: 10, c2: 0 }]);
    expect(s.freeze.rows).toBe(0);                    // one frozen row can't serve both tables
    expect(changes.join(' ')).toMatch(/2 tables/);
  });

  it('splits a table stacked right under another and adds a blank row between them', () => {
    const wb0 = createWorkbook();
    const sh = createSheet('Data', [['Name'], ['Meeket'], ['Aryan'], ['Age'], [12], [14], [16]]);
    expect(detectTables(sh).map(d => d.range)).toEqual([{ r1: 0, c1: 0, r2: 2, c2: 0 }, { r1: 3, c1: 0, r2: 6, c2: 0 }]);
    const { wb: out, changes } = autoFormatSheet({ ...wb0, sheets: [sh] }, sh.id, () => null, '$');
    const s = out.sheets[0];
    expect(s.rows.map(r => r?.[0] ?? null)).toEqual(['Name', 'Meeket', 'Aryan', null, 'Age', 12, 14, 16]);
    expect(s.styles['4:0']?.b).toBe(true);
    expect(changes.join(' ')).toMatch(/blank row/);
    // wide tables: a second heading row under numbers starts a new table
    const wide = createSheet('W', [['Region', 'Sales'], ['North', 10], ['South', 20], ['Region', 'Cost'], ['North', 4], ['South', 5]]);
    expect(detectTables(wide).map(d => d.range.r1)).toEqual([0, 3]);
    // but a text-only data row ("N/A") or a totals row is not a heading
    const na = createSheet('N', [['Region', 'Sales'], ['North', 10], ['South', 'N/A'], ['East', 5], ['Total', 15]]);
    expect(detectTables(na)).toHaveLength(1);
  });

  it('keeps big columns cheap: one column format instead of one per cell', () => {
    const rows: unknown[][] = [['Order ID', 'Region', 'Revenue']];
    for (let i = 0; i < 30000; i++) rows.push([100000 + i, i % 2 ? 'North' : 'South', i * 1.5]);
    const sh = createSheet('Big', rows as never);
    expect(currentRegion(sh, 0, 0)).toEqual({ r1: 0, c1: 0, r2: 30000, c2: 2 });   // used to stop at 10,001 rows
    const wb0 = createWorkbook();
    const { wb: out } = autoFormatSheet({ ...wb0, sheets: [sh] }, sh.id, () => null, '$');
    const s = out.sheets[0];
    expect(Object.keys(s.styles).length).toBeLessThan(20);
    expect(getStyle(s, 29999, 2)?.nf).toBe('"$"#,##0.00');
    expect(getStyle(s, 29999, 0)?.nf).toBe('0');
  });

  it('moves the kept headings when rows are inserted or deleted', () => {
    const wb0 = createWorkbook();
    const sh = { ...createSheet('Data', [['A'], ['x'], [], ['B'], [1], [2]]), headerBlocks: [{ r1: 0, c1: 0, r2: 1, c2: 0 }, { r1: 3, c1: 0, r2: 5, c2: 0 }] };
    let wb = insertOrDelete({ ...wb0, sheets: [sh] }, sh.id, 'row', 2, 2);
    expect(wb.sheets[0].headerBlocks).toEqual([{ r1: 0, c1: 0, r2: 1, c2: 0 }, { r1: 5, c1: 0, r2: 7, c2: 0 }]);
    wb = insertOrDelete(wb, sh.id, 'row', 5, -1);
    expect(wb.sheets[0].headerBlocks).toEqual([{ r1: 0, c1: 0, r2: 1, c2: 0 }]);
  });
});
