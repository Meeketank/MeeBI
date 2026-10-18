import { describe, it, expect } from 'vitest';
import { createSheet } from '../workbook';
import { fitColumnWidths } from '../../ui/grid/autofit';
import { computeSelectionStats } from '../../ui/grid/statusBarStats';
import type { Value } from '../types';

describe('autofit on a long column', () => {
  it('counts a long value far down the column and a cell with a format of its own', () => {
    const rows = Array.from({ length: 20_000 }, (_, r) => [r === 0 ? 'Rev' : r]);
    rows[19_999] = [123456789012.5];
    const sheet = createSheet('S', rows);
    const value = (r: number, c: number) => (sheet.rows[r]?.[c] ?? null) as Value | null;
    const plain = fitColumnWidths(sheet, [0], value)[0];
    expect(plain).toBeGreaterThan(64);
    const styled = { ...sheet, styles: { '19999:0': { indent: 5 } } };
    expect(fitColumnWidths(styled, [0], value)[0]).toBeGreaterThan(plain);
  });
});

describe('status bar stats', () => {
  it('skips the costly median and distinct count when those are not shown', () => {
    const s = computeSelectionStats([3, 1, 2], [3, 1, 2, 'x'], 4, undefined, new Set(['sum', 'count']));
    expect(s.sum).toBe(6);
    expect(s.count).toBe(4);
    expect(s.median).toBeNull();
    const all = computeSelectionStats([3, 1, 2, 10], [3, 1, 2, 10], 4);
    expect(all.median).toBe(2.5);
    expect(all.distinct).toBe(4);
  });
});
