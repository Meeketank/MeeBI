// Regression tests for the data-cleaning problems found in the failure-point audit (C1–C10).
import { describe, it, expect } from 'vitest';
import { fixData, isoDate, DEFAULT_FIX } from '../tools/dataFixer';
import { applyStep } from '../pipeline';

const fix = (headers: string[], rows: (string | number | null)[][], o = DEFAULT_FIX) => fixData({ name: 'T', headers, rows }, o);

describe('audit: Data Fixer', () => {
  it('does not turn one real name into another (C1)', () => {
    const r = fix(['Country'], [['Iran'], ['Iran'], ['Iran'], ['Iraq'], ['Mumbay'], ['Mumbai'], ['Mumbai'], ['Pnue'], ['Pune'], ['Pune']]);
    const out = r.data.rows.map(x => x[0]);
    expect(out[3]).toBe('Iraq');
    expect(out[4]).toBe('Mumbai');          // a vowel for a vowel: a typing slip
    expect(out[7]).toBe('Pune');            // two letters swapped: a typing slip
    expect(r.suggestions.some(s => s.before === 'Iraq' && s.after === 'Iran')).toBe(true);
  });
  it('reads two-digit years the way Excel does, and birth dates never in the future (C2)', () => {
    expect(isoDate('15/08/85')).toBe('1985-08-15');
    expect(isoDate('01/01/70')).toBe('1970-01-01');
    expect(isoDate('01/01/24')).toBe('2024-01-01');
    expect(fix(['DOB'], [['15/08/85'], ['01/01/70'], ['02/03/28']]).data.rows.map(x => x[0])).toEqual(['1985-08-15', '1970-01-01', '1928-03-02']);
  });
  it('does not accept impossible dates (C3)', () => {
    expect(isoDate('31/02/1990')).toBeNull();
    expect(isoDate('29/02/2023')).toBeNull();
    expect(isoDate('29/02/2024')).toBe('2024-02-29');
    const r = fix(['Date'], [['31/02/1990'], ['01/03/1990'], ['02/03/1990']]);
    expect(r.data.rows[0][0]).toBe('31/02/1990');
    expect(r.suggestions.some(s => /not a real date/.test(s.why))).toBe(true);
  });
  it('keeps identical rows unless asked, and tells you about them (C4)', () => {
    const r = fix(['Item', 'Amt'], [['Pen', 5], ['Pen', 5]]);
    expect(r.data.rows.length).toBe(2);
    expect(r.counts['duplicates found']).toBe(1);
    expect(fix(['Item', 'Amt'], [['Pen', 5], ['Pen', 5]], { ...DEFAULT_FIX, duplicates: true }).data.rows.length).toBe(1);
  });
  it('treats codes that differ in case as different (C5)', () => {
    expect(fix(['Code'], [['AbC1'], ['ABC1']], { ...DEFAULT_FIX, duplicates: true }).data.rows.length).toBe(2);
  });
  it('keeps acronyms in capitals (C6)', () => {
    const out = fix(['Category'], [['NASDAQ'], ['UNICEF'], ['Retail'], ['retail'], ['MUMBAI'], ['Mumbai']]).data.rows.map(x => x[0]);
    expect(out.slice(0, 2)).toEqual(['NASDAQ', 'UNICEF']);
    expect(out[3]).toBe('Retail');
    expect(out[4]).toBe('Mumbai');
  });
  it('converts the numbers of a column even when one value is odd (C7)', () => {
    const r = fix(['Amount'], [[100], [200], ['1,200'], ['(500)'], ['about 7'], [300], [400]]);
    expect(r.data.rows.map(x => x[0])).toEqual([100, 200, 1200, -500, 'about 7', 300, 400]);
    expect(r.suggestions.some(s => s.before === 'about 7')).toBe(true);
  });
  it('does not take Region or Total for a date heading (C8)', () => {
    const r = fix(['Region'], [['1-2-3'], ['4-5-6']]);
    expect(r.data.rows.map(x => x[0])).toEqual(['1-2-3', '4-5-6']);
  });
  it('lists more than 5,000 changes (C9)', () => {
    const rows = Array.from({ length: 6000 }, (_, i) => [` x${i} `]);
    expect(fix(['Note'], rows).changes.length).toBe(6000);
  });
});

describe('audit: merging queries', () => {
  it('does not pair up blank keys (C10)', () => {
    const left = { headers: ['K', 'A'], rows: [['1', 'a'], [null, 'b'], [null, 'c']] };
    const right = { headers: ['K', 'B'], rows: [['1', 'x'], [null, 'y'], [null, 'z']] };
    const out = applyStep(left as never, { kind: 'merge', table: 'R', leftKey: 'K', rightKey: 'K', join: 'left', columns: ['B'] }, { table: () => right as never });
    expect(out.rows.length).toBe(3);
    expect(out.rows.map(r => r[2])).toEqual(['x', null, null]);
  });
});
