import { describe, it, expect } from 'vitest';
import { createWorkbook, createSheet } from '../workbook';
import { CalcEngine } from '../calc';
import { crossRate, normalizeCurrencyCode, isCurrencyName } from '../currency';
import { suggestFunctions } from '../formula/intent';
import { fnAtCaret } from '../../ui/grid/autocomplete';
import { FUNCTION_HELP } from '../formula/help';

describe('EXCHANGERATE Formula and Currency Intelligence', () => {
  it('normalizes common currency names, aliases and typos', () => {
    expect(normalizeCurrencyCode('Rupee')).toBe('INR');
    expect(normalizeCurrencyCode('ruppee')).toBe('INR');
    expect(normalizeCurrencyCode('rupees')).toBe('INR');
    expect(normalizeCurrencyCode('INR')).toBe('INR');
    expect(normalizeCurrencyCode('Dollar')).toBe('USD');
    expect(normalizeCurrencyCode('dollar')).toBe('USD');
    expect(normalizeCurrencyCode('dollars')).toBe('USD');
    expect(normalizeCurrencyCode('USD')).toBe('USD');
    expect(normalizeCurrencyCode('Euro')).toBe('EUR');
    expect(normalizeCurrencyCode('Pound')).toBe('GBP');
    expect(normalizeCurrencyCode('Dirham')).toBe('AED');
    expect(isCurrencyName('Rupee')).toBe(true);
    expect(isCurrencyName('ruppee')).toBe(true);
    expect(isCurrencyName('Dollar')).toBe(true);
    expect(isCurrencyName('NonExistentThing')).toBe(false);
  });

  it('computes crossRate for Rupee to Dollar and Dollar to Rupee using defaults or live rates', () => {
    const rupeeToDollar = crossRate(undefined, 'Rupee', 'Dollar', true);
    expect(rupeeToDollar).not.toBeNull();
    expect(rupeeToDollar!).toBeLessThan(0.02);
    expect(rupeeToDollar!).toBeGreaterThan(0.01);

    const dollarToRupee = crossRate(undefined, 'Dollar', 'Rupee', true);
    expect(dollarToRupee).not.toBeNull();
    expect(dollarToRupee!).toBeGreaterThan(80);
    expect(dollarToRupee!).toBeLessThan(90);

    // Identity
    expect(crossRate(undefined, 'USD', 'Dollar')).toBe(1);
    expect(crossRate(undefined, 'Rupee', 'INR')).toBe(1);
  });

  it('evaluates =EXCHANGERATE("Rupee", "Dollar") and unquoted =EXCHANGERATE(Rupee, Dollar)', () => {
    let wb = createWorkbook('CurrencyBook');
    const sheet = createSheet('Sheet1', [
      [100],
      ['=EXCHANGERATE("Rupee", "Dollar")'],
      ['=EXCHANGERATE(Rupee, Dollar)'],
      ['=EXCHANGERATE("Dollar", "Rupee")'],
      ['=EXCHANGERATE(Dollar, Rupee)'],
    ]);
    wb = { ...wb, sheets: [sheet] };
    const engine = new CalcEngine(wb);

    const r2 = engine.getValue(sheet.id, 1, 0);
    expect(typeof r2).toBe('number');
    expect(r2 as number).toBeCloseTo(1 / 84.07, 4);

    const r3 = engine.getValue(sheet.id, 2, 0);
    expect(typeof r3).toBe('number');
    expect(r3 as number).toBeCloseTo(1 / 84.07, 4);

    const r4 = engine.getValue(sheet.id, 3, 0);
    expect(typeof r4).toBe('number');
    expect(r4 as number).toBeCloseTo(84.07, 2);

    const r5 = engine.getValue(sheet.id, 4, 0);
    expect(typeof r5).toBe('number');
    expect(r5 as number).toBeCloseTo(84.07, 2);
  });

  it('evaluates =EXCHANGERATE(A1, Dollar, Rupee) to convert cell amount', () => {
    let wb = createWorkbook('CurrencyBook2');
    const sheet = createSheet('Sheet1', [
      [50],
      ['=EXCHANGERATE(A1, Dollar, Rupee)'],
      ['=EXCHANGERATE(A1, "Dollar", "Rupee")'],
    ]);
    wb = { ...wb, sheets: [sheet] };
    const engine = new CalcEngine(wb);

    const conv1 = engine.getValue(sheet.id, 1, 0) as number;
    const conv2 = engine.getValue(sheet.id, 2, 0) as number;
    expect(conv1).toBeCloseTo(50 * 84.07, 1);
    expect(conv2).toBeCloseTo(50 * 84.07, 1);
  });

  it('suggests EXCHANGERATE when typing "exchange rate" or "exhcange rate" (with typo)', () => {
    const ideasTypo = suggestFunctions('exhcange rate');
    expect(ideasTypo.length).toBeGreaterThan(0);
    expect(ideasTypo[0].fn).toBe('EXCHANGERATE');

    const ideasNormal = suggestFunctions('exchange rate');
    expect(ideasNormal.length).toBeGreaterThan(0);
    expect(ideasNormal[0].fn).toBe('EXCHANGERATE');

    const ideasRupeeDollar = suggestFunctions('rupee to dollar');
    expect(ideasRupeeDollar.some(x => x.fn === 'EXCHANGERATE')).toBe(true);
  });

  it('has FUNCTION_HELP registered for EXCHANGERATE and tracks argument index correctly', () => {
    expect(FUNCTION_HELP['EXCHANGERATE']).toBeDefined();
    expect(FUNCTION_HELP['EXCHANGERATE'].sig).toContain('EXCHANGERATE');

    const pos0 = fnAtCaret('=EXCHANGERATE(', 14);
    expect(pos0).toEqual({ name: 'EXCHANGERATE', argIndex: 0 });

    const pos1 = fnAtCaret('=EXCHANGERATE(Rupee, ', 20);
    expect(pos1).toEqual({ name: 'EXCHANGERATE', argIndex: 1 });

    const pos2 = fnAtCaret('=EXCHANGERATE(C1, Dollar, ', 25);
    expect(pos2).toEqual({ name: 'EXCHANGERATE', argIndex: 2 });
  });
});
