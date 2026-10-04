import { describe, it, expect } from 'vitest';
import { useStore } from '../../store/store';
import { createWorkbook, createSheet, createTable } from '../workbook';
import { suggestFixes, describeFormula, closest, type FixContext } from '../fixFormula';
import { explainFormula } from '../explain';

function load() {
  let wb = createWorkbook('t');
  const sh = createSheet('Data', [
    ['Code', 'Price', 'Qty', 'Typed'],
    ['A1 ', 10, 0, '12'],
    ['B2', 20, 4, '8'],
    [101, 5, 2, 'x'],
  ]);
  wb = { ...wb, sheets: [sh, createSheet('Prices', [['Item', 'Cost'], ['Pens', 3]])] };
  wb = createTable(wb, sh.id, { r1: 0, c1: 0, r2: 3, c2: 3 }, 'Stock').wb;
  useStore.getState().openWorkbook(wb);
  return useStore.getState().wb.sheets[0].id;
}

const ctx = (): FixContext => {
  const s = useStore.getState();
  return { sheets: s.wb.sheets.map(x => x.name), names: (s.wb.names ?? []).map(n => n.name), tables: s.wb.tables.map(t => ({ name: t.name, columns: s.model.dataset(t.id)?.headers ?? [] })) };
};
const fix = (f: string, r = 6, c = 0) => { const sid = load(); return suggestFixes(f, useStore.getState().engine, sid, r, c, ctx()); };

describe('Formula error fixer', () => {
  it('fixes a misspelled function name', () => {
    const out = fix('=SUMM(B2:B4)');
    expect(out[0]).toMatchObject({ formula: '=SUM(B2:B4)', title: 'Use SUM instead of SUMM', value: '35', repair: true });
  });
  it('guards a division by zero', () => {
    const out = fix('=B2/C2');
    expect(out[0]).toMatchObject({ formula: '=IF(C2=0, 0, B2/C2)', value: '0' });
    expect(out.at(-1)!.formula).toBe('=IFERROR(B2/C2, "")');
  });
  it('finds the lookup that works: extra spaces, numbers as text', () => {
    const spaces = fix('=VLOOKUP("A1",A2:B4,2,FALSE)');
    expect(spaces.find(f => f.repair)).toBeUndefined();   // the key itself is fine; the list has the space
    const viaTrim = fix('=XLOOKUP(A2,A2:A4,B2:B4)');
    expect(viaTrim.length).toBe(0);                      // no error, nothing to fix
    const asText = fix('=VLOOKUP("101",A2:B4,2,FALSE)');
    expect(asText[0]).toMatchObject({ title: 'Look it up as a number', value: '5' });
    expect(asText.some(f => f.formula === '=IFNA(VLOOKUP("101", A2:B4, 2, FALSE), "Not found")')).toBe(true);
  });
  it('reads numbers stored as text and skips text in sums', () => {
    const sum = fix('=B4+D4');
    expect(sum.some(f => f.formula === '=SUM(B4, D4)' && f.value === '5')).toBe(true);
  });
  it('drops a deleted cell and fixes sheet and column names', () => {
    expect(fix('=SUM(B2,#REF!,B3)')[0]).toMatchObject({ formula: '=SUM(B2, B3)', value: '30' });
    expect(fix("=Prices2!B2")[0]).toMatchObject({ formula: '=Prices!B2', value: '3' });
    expect(fix('=SUM(Stock[Prise])')[0]).toMatchObject({ formula: '=SUM(Stock[Price])', value: '35' });
  });
  it('explains a formula that names a missing sheet instead of crashing', () => {
    const sid = load();
    const tree = explainFormula('=SUM(Pricez!B2:B3)/2', useStore.getState().engine, sid, 6, 0);
    expect(tree.error).toBe('#REF!');
  });
  it('spots typos only when they are close', () => {
    expect(closest('VLOKUP', ['VLOOKUP', 'HLOOKUP'])).toBe('VLOOKUP');
    expect(closest('ZZZZZZ', ['VLOOKUP'])).toBeNull();
  });
});

describe('Formula in plain English', () => {
  it('reads common formulas as sentences', () => {
    expect(describeFormula('=IF(B2>100,"High","Low")')).toBe('This formula says: if B2 is more than 100, "High", otherwise "Low".');
    expect(describeFormula('=SUMIFS(C:C,A:A,"North",B:B,">=10")')).toBe('This formula works out the total of C:C where A:A is "North" and B:B is at least 10.');
    expect(describeFormula('=IFERROR(VLOOKUP(A2,Prices!A:B,2,FALSE),0)')).toBe('This formula works out A2 looked up in the first column of Prices!A:B, giving column 2 of the matching row (exact match), or 0 if that gives an error.');
    expect(describeFormula('=INDEX(B:B,MATCH(E2,A:A,0))')).toBe('This formula works out the value in B:B on the row where A:A matches E2.');
    expect(describeFormula('=ROUND((B2-C2)/B2,2)')).toBe('This formula works out (B2 minus C2) divided by B2 rounded to 2 decimal places.');
    for (const f of ['=SUM(A1:A3)', '=XLOOKUP(A2,B:B,C:C,"none")', '=TEXT(TODAY(),"dd-mm-yyyy")']) expect(describeFormula(f)).not.toMatch(/[–—]/);
  });
});
