import { describe, it, expect, afterEach } from 'vitest';
import { detectSeries, setCustomLists } from '../fill';

const next = (vals: (string | number)[], k = 5) => { const g = detectSeries(vals)!; return Array.from({ length: k }, (_, i) => g(i)); };

describe('fill handle series, as Excel', () => {
  afterEach(() => setCustomLists([]));
  it('goes round the quarters', () => {
    expect(next(['Q1'])).toEqual(['Q2', 'Q3', 'Q4', 'Q1', 'Q2']);
    expect(next(['Qtr 3'], 3)).toEqual(['Qtr 4', 'Qtr 1', 'Qtr 2']);
    expect(next(['Q3 2024'], 3)).toEqual(['Q4 2024', 'Q1 2025', 'Q2 2025']);
  });
  it('counts ordinals', () => {
    expect(next(['1st'], 4)).toEqual(['2nd', '3rd', '4th', '5th']);
    expect(next(['10th'], 3)).toEqual(['11th', '12th', '13th']);
    expect(next(['20th'], 3)).toEqual(['21st', '22nd', '23rd']);
  });
  it('continues a custom list from one item, round and round', () => {
    setCustomLists([['North', 'South', 'East', 'West']]);
    expect(next(['east'], 3)).toEqual(['West', 'North', 'South']);
    expect(next(['North', 'East'], 2)).toEqual(['North', 'East']);
  });
  it('keeps the built-in series', () => {
    expect(next(['Mon'], 2)).toEqual(['Tue', 'Wed']);
    expect(next(['Item 1'], 2)).toEqual(['Item 2', 'Item 3']);
  });
});
