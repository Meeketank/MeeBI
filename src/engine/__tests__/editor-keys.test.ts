import { describe, it, expect } from 'vitest';
import { typedRangeStart, typedCellOrRangeRef, toggleAbsolute } from '../../ui/grid/edit';
import { argNamesAt } from '../../ui/grid/autocomplete';

describe('formula editor keys', () => {
  it('finds a typed range start before the caret', () => {
    expect(typedRangeStart('=SUM(N100001:', 13)).toEqual({ start: 5, cell: { r: 100000, c: 13 } });
    expect(typedRangeStart('=SUM($B$2:', 10)).toEqual({ start: 5, cell: { r: 1, c: 1 } });
    expect(typedRangeStart('=SUM(N1', 7)).toBeNull();
    expect(typedRangeStart('=SUM(Data!A1:', 13)).toBeNull();
  });
  it('finds a typed cell or range ref before caret for Shift+click point mode', () => {
    expect(typedCellOrRangeRef('=SMALL(I159', 11)).toEqual({ start: 7, end: 11, cell: { r: 158, c: 8 } });
    expect(typedCellOrRangeRef('=SMALL(I159)', 11)).toEqual({ start: 7, end: 11, cell: { r: 158, c: 8 } });
    expect(typedCellOrRangeRef('=SMALL(I1:I161', 14)).toEqual({ start: 7, end: 14, cell: { r: 0, c: 8 } });
    expect(typedCellOrRangeRef('=SUM(A1', 7)).toEqual({ start: 5, end: 7, cell: { r: 0, c: 0 } });
    expect(typedCellOrRangeRef('=SUM(', 5)).toBeNull();
  });
  it('fills in argument names', () => {
    expect(argNamesAt('=SUM', 4)).toMatch(/^\(.+\)$/);
    expect(argNamesAt('=SUM(', 5)).toMatch(/^[^(].*\)$/);
    expect(argNamesAt('=NOTAFUNCTION(', 14)).toBeNull();
  });
  it('cycles absolute references with toggleAbsolute (F4)', () => {
    expect(toggleAbsolute('=G5000001', 5)?.text).toBe('=$G$5000001');
    expect(toggleAbsolute('=$G$5000001', 5)?.text).toBe('=G$5000001');
    expect(toggleAbsolute('=G$5000001', 5)?.text).toBe('=$G5000001');
    expect(toggleAbsolute('=$G5000001', 5)?.text).toBe('=G5000001');
  });
});
