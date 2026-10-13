import { describe, it, expect } from 'vitest';
import { typedRangeStart } from '../../ui/grid/edit';
import { argNamesAt } from '../../ui/grid/autocomplete';

describe('formula editor keys', () => {
  it('finds a typed range start before the caret', () => {
    expect(typedRangeStart('=SUM(N100001:', 13)).toEqual({ start: 5, cell: { r: 100000, c: 13 } });
    expect(typedRangeStart('=SUM($B$2:', 10)).toEqual({ start: 5, cell: { r: 1, c: 1 } });
    expect(typedRangeStart('=SUM(N1', 7)).toBeNull();
    expect(typedRangeStart('=SUM(Data!A1:', 13)).toBeNull();
  });
  it('fills in argument names', () => {
    expect(argNamesAt('=SUM', 4)).toMatch(/^\(.+\)$/);
    expect(argNamesAt('=SUM(', 5)).toMatch(/^[^(].*\)$/);
    expect(argNamesAt('=NOTAFUNCTION(', 14)).toBeNull();
  });
});
