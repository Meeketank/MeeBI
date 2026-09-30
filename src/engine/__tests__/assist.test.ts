import { describe, it, expect } from 'vitest';
import { useStore } from '../../store/store';
import { createWorkbook, createSheet } from '../workbook';
import { CalcEngine } from '../calc';
import { CellError, isError, type Workbook } from '../types';
import { suggestFunctions, fixFormula, nearestFunctions } from '../formula/intent';
import { currencyFormat, parseCurrencyFormat, crossRate, fetchFxRates, CURRENCIES, defaultCurrencyCode } from '../currency';
import { formatValue } from '../format';
import { translateEnglish } from '../../macros/english';
import { runMacro } from '../../macros/runtime';
import { exportXlsx } from '../../io/exporter';
import { importSpreadsheet, mergeImport } from '../../io/importer';

function open(sheets: [string, (string | number | null)[][]][]) {
  const wb: Workbook = { ...createWorkbook('t'), sheets: sheets.map(([n, rows]) => createSheet(n, rows)) };
  useStore.getState().openWorkbook(wb);
  return useStore.getState;
}

describe('hidden sheets', () => {
  it('hides and unhides a sheet, keeping one visible', () => {
    const s = open([['A', [[1]]], ['B', [[2]]], ['C', [[3]]]]);
    const [a, b, c] = s().wb.sheets;
    s().setActiveSheet(b.id);
    s().hideSheet(b.id, true);
    expect(s().wb.sheets.find(x => x.id === b.id)!.hidden).toBe(true);
    expect(s().activeSheetId).toBe(c.id);                 // moved to the next visible sheet
    s().setActiveSheet(b.id);                             // hidden sheets can't be opened
    expect(s().activeSheetId).toBe(c.id);
    s().hideSheet(a.id, true);
    s().hideSheet(c.id, true);                            // last visible one stays
    expect(s().wb.sheets.filter(x => !x.hidden).map(x => x.name)).toEqual(['C']);
    s().deleteSheet(c.id);                                // and can't be deleted either
    expect(s().wb.sheets.length).toBe(3);
    s().hideSheet(b.id, false);
    expect(s().activeSheetId).toBe(b.id);
    s().undo();
    expect(s().wb.sheets.find(x => x.id === b.id)!.hidden).toBe(true);
    expect(s().activeSheetId).not.toBe(b.id);
    // formulas can still read a hidden sheet
    s().setCellInput(c.id, 1, 0, '=B!A1*10');
    expect(s().engine.getValue(c.id, 1, 0)).toBe(20);
  });

  it('keeps sheets hidden through .xlsx', async () => {
    let wb: Workbook = { ...createWorkbook('t'), sheets: [createSheet('Shown', [[1]]), createSheet('Secret', [[2]])] };
    wb = { ...wb, sheets: wb.sheets.map(x => (x.name === 'Secret' ? { ...x, hidden: true } : x)) };
    const blob = await exportXlsx(wb, new CalcEngine(wb));
    const back = mergeImport(createWorkbook(), importSpreadsheet(new Uint8Array(await blob.arrayBuffer())), true);
    expect(back.sheets.map(x => [x.name, !!x.hidden])).toEqual([['Shown', false], ['Secret', true]]);
  });
});

describe('plain-English formulas', () => {
  it('finds functions from everyday words and typos', () => {
    expect(suggestFunctions('biggestvalue')[0].fn).toBe('MAX');
    expect(suggestFunctions('smallest')[0].fn).toBe('MIN');
    expect(suggestFunctions('weighted average')[0]).toMatchObject({ fn: 'SUMPRODUCT', example: '=SUMPRODUCT(B2:B10, C2:C10)/SUM(C2:C10)' });
    expect(suggestFunctions('count blank')[0].fn).toBe('COUNTBLANK');
    expect(suggestFunctions('emi')[0].fn).toBe('PMT');
    expect(suggestFunctions('age')[0].fn).toBe('DATEDIF');
    expect(suggestFunctions('dollar to rupee')[0].fn).toBe('FXCONVERT');
    expect(suggestFunctions('vlokup')[0].fn).toBe('VLOOKUP');
    expect(nearestFunctions('AVRAGE')[0]).toBe('AVERAGE');
  });

  it('proposes corrected formulas', () => {
    const f = (formula: string, v?: unknown, parse?: string) => fixFormula(formula, v as never, parse).map(x => x.formula);
    expect(f('=SUM(A1:A5', undefined, 'x')).toContain('=SUM(A1:A5)');
    expect(f('=SUM(A1;A5)', undefined, 'x')).toContain('=SUM(A1,A5)');
    expect(f('=A1+', undefined, 'x')).toContain('=A1');
    expect(f('=VLOKUP(A1,B:C,2,FALSE)', new CellError('#NAME?'))[0]).toBe('=VLOOKUP(A1,B:C,2,FALSE)');
    expect(f('=biggestvalue', new CellError('#NAME?'))[0]).toBe('=MAX()');
    expect(f('=A1/B1', new CellError('#DIV/0!'))[0]).toBe('=IFERROR(A1/B1, 0)');
    expect(f('=VLOOKUP(E2,A2:C100,3)', new CellError('#N/A'))).toContain('=VLOOKUP(E2,A2:C100,3, FALSE)');
    // better ways for formulas that work
    expect(f('=VLOOKUP(E2,A2:C100,3,FALSE)', 1)[0]).toBe('=XLOOKUP(E2, A2:A100, C2:C100, "Not found")');
    expect(f('=A1+A2+A3+A4', 5)[0]).toBe('=SUM(A1:A4)');
    expect(f('=IF(ISERROR(A1/B1),0,A1/B1)', 1)[0]).toBe('=IFERROR(A1/B1, 0)');
    // every proposed fix actually parses
    const s = open([['S', [[1, 0]]]]);
    for (const fx of fixFormula('=A1/B1', new CellError('#DIV/0!'))) expect(s().setCellInput(s().activeSheetId, 3, 3, fx.formula!)).toBeNull();
  });
});

describe('currencies', () => {
  it('builds and reads currency formats for any currency', () => {
    expect(CURRENCIES.length).toBeGreaterThan(150);
    expect(currencyFormat({ code: 'INR' })).toBe('"₹"#,##0.00');
    expect(currencyFormat({ code: 'JPY' })).toBe('"¥"#,##0');
    expect(currencyFormat({ code: 'EUR', negative: 'red' })).toBe('"€"#,##0.00;[Red]-"€"#,##0.00');
    expect(formatValue(1234567.5, currencyFormat({ code: 'INR', lakh: true })).text).toBe('₹12,34,567.50');
    expect(formatValue(-42, currencyFormat({ code: 'USD', display: 'code', negative: 'parens' })).text).toBe('(USD 42.00)');
    for (const o of [{ code: 'GBP', decimals: 1, negative: 'red' as const }, { code: 'AED', accounting: true, decimals: 2 }, { code: 'USD', display: 'code' as const, lakh: true }]) {
      expect(parseCurrencyFormat(currencyFormat(o))).toMatchObject(o);
    }
    expect(parseCurrencyFormat('#,##0.00')).toBeNull();
    expect(defaultCurrencyCode({ currency: '₹' })).toBe('INR');
  });

  it('converts with stored rates and never fetches on its own', () => {
    const s = open([['S', [['USD', 100]]]]);
    const sid = s().activeSheetId;
    s().setCellInput(sid, 1, 0, '=FXCONVERT(B1, "USD", "INR")');
    expect(isError(s().engine.getValue(sid, 1, 0))).toBe(true);     // no rates yet → #N/A
    s().setFxRates({ base: 'USD', rates: { USD: 1, INR: 83, EUR: 0.9 }, at: '2026-09-30T10:00:00Z', source: 'test' });
    expect(s().engine.getValue(sid, 1, 0)).toBe(8300);
    s().setCellInput(sid, 2, 0, '=ROUND(FXRATE("EUR", "INR"), 4)');
    expect(s().engine.getValue(sid, 2, 0)).toBe(92.2222);
    s().setCellInput(sid, 3, 0, '=FXRATE("USD", "XYZ")');
    expect(isError(s().engine.getValue(sid, 3, 0))).toBe(true);
    expect(crossRate(s().wb.fx, 'inr', 'eur')).toBeCloseTo(0.9 / 83);
  });

  it('downloads rates from the first source that answers', async () => {
    const calls: string[] = [];
    const fake = (async (url: string) => {
      calls.push(url);
      if (url.includes('er-api')) return { ok: false, status: 503, json: async () => ({}) };
      return { ok: true, status: 200, json: async () => ({ rates: { INR: 83.1, EUR: 0.92 } }) };
    }) as unknown as typeof fetch;
    const fx = await fetchFxRates('USD', fake);
    expect(calls.length).toBe(2);
    expect(fx.rates).toMatchObject({ USD: 1, INR: 83.1 });
    expect(fx.source).toMatch(/frankfurter/);
  });
});

describe('English macros', () => {
  it('filters a column and saves the results in a new sheet', async () => {
    // a stray note off to the side is not part of the data
    const s = open([['a', [['id', 'name', 'amount'], [1, 'Raju', 100, null, null, 'stray note'], [2, 'Sita', 50], [3, 'raju', 70], [4, 'Amit', 20]]]]);
    const prog = translateEnglish('go to sheet a there shall be a column name as "name" go there and add a filter of "raju" and save the results in a new sheet called b', ['a']);
    expect(prog.problems).toEqual([]);
    expect(prog.steps.map(x => x.say)).toEqual([
      'Go to sheet "a"', 'Use the column "name"', 'Filter to rows where name is "raju"', 'Copy rows where name is "raju" to a new sheet "b"',
    ]);
    const res = await runMacro({ name: 'x', code: prog.code });
    expect(res.error).toBeUndefined();
    const b = s().wb.sheets.find(x => x.name === 'b')!;
    expect(b.rows.slice(0, 3).map(r => r.slice(0, 3))).toEqual([['id', 'name', 'amount'], [1, 'Raju', 100], [3, 'raju', 70]]);
    expect(b.rows[3]?.some(v => v !== null)).toBeFalsy();
    expect(b.rows.some(r => r?.includes('stray note'))).toBe(false);
    const a = s().wb.sheets.find(x => x.name === 'a')!;
    expect(a.filter?.criteria[1]).toMatchObject({ kind: 'condition', op: 'eq', value: 'raju' });
    s().undo();                                              // the whole macro is one undo step
    expect(s().wb.sheets.some(x => x.name === 'b')).toBe(false);
  });

  it('understands several kinds of steps', async () => {
    const s = open([['Sales', [['Region', 'Qty', 'Amount'], ['North', 5, 900], ['South', null, 50], ['North', 5, 900], ['East', 12, 3000]]]]);
    const prog = translateEnglish('remove duplicates, delete rows where Qty is empty. sort by Amount descending then keep rows where Amount between 500 and 5000 and copy them to a new sheet called Big deals', ['Sales']);
    expect(prog.problems).toEqual([]);
    const res = await runMacro({ name: 'x', code: prog.code });
    expect(res.error).toBeUndefined();
    const sales = s().wb.sheets.find(x => x.name === 'Sales')!;
    expect(sales.rows.slice(1, 3).map(r => r[0])).toEqual(['East', 'North']);
    const big = s().wb.sheets.find(x => x.name === 'Big deals')!;
    expect(big.rows.filter(r => r?.some(v => v !== null)).length).toBe(3);
    expect(translateEnglish('blah blah').problems[0]).toMatch(/didn't understand/);
    expect(translateEnglish('format column Amount as currency in USD').steps[0].code).toBe('sheet.formatColumn("Amount", "currency", "USD");');
  });
});
