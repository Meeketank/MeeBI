import { describe, it, expect } from 'vitest';
import * as XLSX from 'xlsx';
import { importSpreadsheet, mergeImport } from '../../io/importer';
import { detectTables } from '../../io/detect';
import { createWorkbook, createSheet } from '../workbook';
import { CalcEngine } from '../calc';
import { Model } from '../model';
import { profileWorkbook } from '../understand';
import { answer } from '../nlq';
import { learnShortForms, spellOutHeading, shortenHeading } from '../shortForms';
import type { Raw } from '../types';

// Workbooks the way people really keep them: titles and notes around the data,
// several tables on one sheet, lookup lists side by side, headings made by
// formulas or typed as months, hidden working sheets and short-form headings.
// None of the names here are known to the importer.

type Cell = XLSX.CellObject;
const book = (sheets: { name: string; cells: Record<string, Cell | string | number>; hidden?: boolean }[]) => {
  const wb = XLSX.utils.book_new();
  for (const s of sheets) {
    const ws: XLSX.WorkSheet = {};
    let maxR = 0, maxC = 0;
    for (const [addr, v] of Object.entries(s.cells)) {
      ws[addr] = typeof v === 'string' ? { t: 's', v } : typeof v === 'number' ? { t: 'n', v } : v;
      const a = XLSX.utils.decode_cell(addr);
      maxR = Math.max(maxR, a.r); maxC = Math.max(maxC, a.c);
    }
    ws['!ref'] = XLSX.utils.encode_range({ s: { r: 0, c: 0 }, e: { r: maxR, c: maxC } });
    XLSX.utils.book_append_sheet(wb, ws, s.name);
  }
  wb.Workbook = { Sheets: sheets.map(s => ({ name: s.name, Hidden: s.hidden ? 1 : 0 })) } as XLSX.WorkBook['Workbook'];
  return new Uint8Array(XLSX.write(wb, { type: 'array', bookType: 'xlsx' }));
};
/** Rows from a grid, placed with their top-left at `at` (A1 style). */
const grid = (at: string, rows: (string | number | null)[][]): Record<string, string | number> => {
  const o = XLSX.utils.decode_cell(at);
  const out: Record<string, string | number> = {};
  rows.forEach((row, r) => row.forEach((v, c) => { if (v !== null) out[XLSX.utils.encode_cell({ r: o.r + r, c: o.c + c })] = v; }));
  return out;
};
const sheetOf = (rows: Raw[][]) => createSheet('S', rows);

describe('finding tables in messy sheets', () => {
  it('skips a title, a note under the heading area and a note and total under the data', () => {
    const cells = {
      ...grid('B2', [['Monthly sales report'], ['All figures in lakhs'], [null]]),
      ...grid('B5', [['Region', 'Rep', 'Units', 'Amt'], ['North', 'Asha', 4, 40], ['South', 'Ravi', 6, 66], ['East', 'Meena', 2, 21], ['Total', null, 12, 127], ['Note: provisional numbers, subject to audit']]),
    };
    const res = importSpreadsheet(book([{ name: 'Report', cells }]));
    expect(res.tables).toHaveLength(1);
    expect(res.tables[0].range).toEqual({ r1: 4, c1: 1, r2: 7, c2: 4 });
  });

  it('finds tables side by side and stacked on one sheet', () => {
    const cells = {
      ...grid('A1', [['Product', 'Price'], ['Pen', 10], ['Book', 50]]),
      ...grid('E1', [['City', 'Stores', 'Staff'], ['Pune', 3, 30], ['Delhi', 5, 41], ['Agra', 1, 6]]),
      ...grid('A8', [['Expenses for the quarter'], ['Head', 'Q1', 'Q2'], ['Rent', 100, 100], ['Power', 20, 25]]),
    };
    const res = importSpreadsheet(book([{ name: 'Mixed', cells }]));
    const ranges = res.tables.map(t => XLSX.utils.encode_range({ s: { r: t.range.r1, c: t.range.c1 }, e: { r: t.range.r2, c: t.range.c2 } })).sort();
    expect(ranges).toEqual(['A1:B3', 'A9:C11', 'E1:G4']);
    expect(res.tables.find(t => t.range.r1 === 8)?.name).toBe('Expenses for the quarter');
  });

  it('splits drop-down lists kept side by side into one table each', () => {
    const cells = grid('B3', [
      ['Instrument', 'Lender', 'Currency', 'Security', 'Reset'],
      ['Bond', 'Bank A', 'INR', 'Secured', 'Fixed'],
      ['Loan', 'Bank B', 'USD', 'Unsecured', 'Floating'],
      ['Debenture', 'Bank C', 'EUR', null, null],
      ['Paper', 'Bank D', null, null, null],
      [null, 'Bank E', null, null, null], [null, 'Bank F', null, null, null], [null, 'Bank G', null, null, null], [null, 'Bank H', null, null, null],
    ]);
    const res = importSpreadsheet(book([{ name: 'Lists', cells }]));
    const got = res.tables.map(t => [t.name, t.range.c1, t.range.c2, t.range.r2 - t.range.r1]);
    expect(got).toEqual([['Instrument', 1, 1, 4], ['Lender', 2, 2, 8], ['Currency', 3, 3, 3], [undefined, 4, 5, 2]]);
  });

  it('keeps a table whose later columns are just not filled in yet as one table', () => {
    const rows: Raw[][] = [['Name', 'Dept', 'Phone', 'Email']];
    for (let i = 0; i < 20; i++) rows.push([`P${i}`, 'Ops', i < 8 ? `98${i}` : null, i < 5 ? `p${i}@x.in` : null]);
    const found = detectTables(sheetOf(rows));
    expect(found).toHaveLength(1);
    expect(found[0].range).toEqual({ r1: 0, c1: 0, r2: 20, c2: 3 });
  });

  it('reads headings made by formulas by the value they show', () => {
    const cells: Record<string, Cell | string | number> = {
      ...grid('A1', [['Lender', 'Amount'], ['Bank A', 5], ['Bank B', 7]]),
      A5: { t: 's', v: 'Lender', f: 'Main!A1' } as Cell, B5: { t: 's', v: 'Amount', f: 'Main!B1' } as Cell,
      A6: { t: 's', v: 'Bank A', f: 'Main!A2' } as Cell, B6: { t: 'n', v: 5, f: 'Main!B2' } as Cell,
      A7: { t: 's', v: 'Bank B', f: 'Main!A3' } as Cell, B7: { t: 'n', v: 7, f: 'Main!B3' } as Cell,
    };
    const res = importSpreadsheet(book([{ name: 'Main', cells }]));
    expect(res.tables.map(t => t.range.r1).sort()).toEqual([0, 4]);
  });

  it('takes month headings (numbers shown as Apr-24) as headings', () => {
    const cells: Record<string, Cell | string | number> = { A1: 'Lender', B1: { t: 'n', v: 45383, z: 'mmm-yy' } as Cell, C1: { t: 'n', v: 45413, z: 'mmm-yy' } as Cell, D1: { t: 'n', v: 45444, z: 'mmm-yy' } as Cell };
    Object.assign(cells, grid('A2', [['Bank A', 10, 12, 9], ['Bank B', 4, 5, 6]]));
    const res = importSpreadsheet(book([{ name: 'Repay', cells }]));
    expect(res.tables).toHaveLength(1);
    const wb = mergeImport(createWorkbook(), res, true);
    const model = new Model(wb, new CalcEngine(wb));
    expect(model.dataset(wb.tables[0].id)!.headers).toEqual(['Lender', 'Apr-24', 'May-24', 'Jun-24']);
  });

  it('does not make a second table out of the totals line under a table the file already defines', () => {
    const rows: Raw[][] = [['Bank', 'Amount', 'Rate'], ['A', 5, 0.1], ['B', 7, 0.2], [null, 12, null]];
    const found = detectTables(sheetOf(rows), [{ r1: 0, c1: 0, r2: 2, c2: 2 }]);
    expect(found).toEqual([]);
  });

  it('leaves hidden sheets out of the analysis but keeps them for formulas', () => {
    const res = importSpreadsheet(book([
      { name: 'Data', cells: grid('A1', [['Region', 'Sales'], ['North', 5], ['South', 7], ['East', 3]]) },
      { name: 'Workings', hidden: true, cells: grid('A1', [['Key', 'Rate'], ['x', 1], ['y', 2]]) },
    ]));
    expect(res.sheets.find(s => s.name === 'Workings')?.hidden).toBe(true);
    expect(res.tables.map(t => t.sheetName)).toEqual(['Data']);
  });

  it('copes with a big sheet that has a title and a note', () => {
    const rows: Raw[][] = [['Ledger extract'], [null], ['Txn Id', 'Date', 'Account', 'Amt', 'Bal']];
    for (let i = 0; i < 150_000; i++) rows.push([`T${i}`, 45000 + (i % 365), `AC${i % 97}`, i % 1000, i]);
    rows.push(['Source: core banking system']);
    const t0 = Date.now();
    const found = detectTables(sheetOf(rows));
    expect(Date.now() - t0).toBeLessThan(5000);
    expect(found).toHaveLength(1);
    expect(found[0].range).toEqual({ r1: 2, c1: 0, r2: 150_002, c2: 4 });
  });
});

describe('short forms in headings', () => {
  it('spells out everyday business short forms', () => {
    expect(spellOutHeading('Base O/s - Rs.')).toEqual([['base', 'outstanding', 'rupees']]);
    expect(spellOutHeading('Qty Sold YTD')).toEqual([['quantity', 'sold', 'year', 'to', 'date']]);
    expect(spellOutHeading('Region')).toEqual([]);
  });

  it('learns short forms and misspellings from the workbook itself', () => {
    const book = learnShortForms(['Int Pmt link', 'Interest terms', 'Exchage Gain/Loss', 'Currecy', 'Reset - excl. IFRIC', 'Vendor Quality Score', 'VQS Band']);
    expect(book.learned.get('int')).toBe('interest');
    expect(book.learned.get('exchage')).toBe('exchange');
    expect(book.learned.get('currecy')).toBe('currency');
    expect(book.learned.get('vqs')).toBe('vendor quality score');   // a short form no list knows, learned from the file
    expect(book.learned.has('ifric')).toBe(false);   // an acronym in capitals is no misspelling
    expect(spellOutHeading('Int Pmt link', book)).toEqual([['interest', 'payment', 'link']]);
  });

  it('answers plain-word questions about short-form headings', () => {
    const rows = [['Lender', 'Instrument', 'Sanctioned - Rs.', 'Base O/s - Rs.', 'Current O/s - Rs.', 'Exchage Gain/Loss']];
    const banks = ['Bank A', 'Bank B', 'Bank C'], kinds = ['Bond', 'Loan'];
    for (let i = 0; i < 12; i++) rows.push([banks[i % 3], kinds[i % 2], String(100 + i), String(50 + i), String(40 + i), String(i - 5)]);
    const buf = book([{ name: 'Debt', cells: grid('A1', rows.map(r => r.map((v, i) => (i >= 2 && /^-?\d+$/.test(v) ? +v : v)))) }]);
    const wb = mergeImport(createWorkbook(), importSpreadsheet(buf), true);
    const model = new Model(wb, new CalcEngine(wb));
    expect(answer('total sanctioned rupees by lender', model)?.interpretation).toMatch(/Sanctioned - Rs\. by Lender/);
    expect(answer('base outstanding by instrument', model)?.interpretation).toMatch(/Base O\/s - Rs\. by Instrument/);
    expect(answer('exchange gain loss by lender', model)?.interpretation).toMatch(/Exchage Gain\/Loss by Lender/);
    expect(profileWorkbook(model)).toHaveLength(1);
  });

  it('knows finance, tax, banking, HR and sales short forms', () => {
    const say = (h: string) => spellOutHeading(h)[0]?.join(' ');
    expect(say('GST Amt')).toBe('goods and services tax amount');
    expect(say('TDS Deducted')).toBe('tax deducted at source deducted');
    expect(say('EMI Due Dt')).toBe('equated monthly instalment due date');
    expect(say('NPA Bal (Rs. Lacs)')).toBe('non performing asset balance rupees lakhs');
    expect(say('DSO')).toBe('days sales outstanding');
    expect(say('HRA')).toBe('house rent allowance');
    expect(say('CTC p.a.')).toBe('cost to company per annum');
    expect(say('EBITDA Mrgn %')).toBe('earnings before interest tax depreciation and amortisation margin');
    expect(say('Cust Ord Qty')).toBe('customer order quantity');
    expect(say('Category')).toBeUndefined();
    // an everyday word is left alone unless written as a short form
    expect(say('Cat Name')).toBeUndefined();
    expect(say('Cat. Name')).toBe('category name');
  });

  it('finds spelled-out headings from short forms typed in a question', () => {
    expect(shortenHeading('Goods and Services Tax Amount').map(w => w.join(' '))).toContain('gst amount');
    expect(shortenHeading('Sales Year to Date').map(w => w.join(' '))).toContain('sales ytd');
    const rows: (string | number)[][] = [['Branch', 'Goods and Services Tax Amount', 'Days Past Due']];
    for (let i = 0; i < 9; i++) rows.push([['Pune', 'Delhi', 'Agra'][i % 3], 100 + i, i * 3]);
    const wb = mergeImport(createWorkbook(), importSpreadsheet(book([{ name: 'Ledger', cells: grid('A1', rows) }])), true);
    const model = new Model(wb, new CalcEngine(wb));
    expect(answer('total gst by branch', model)?.interpretation).toMatch(/Goods and Services Tax Amount by Branch/);
    expect(answer('average dpd by branch', model)?.interpretation).toMatch(/Days Past Due by Branch/);
  });
});

