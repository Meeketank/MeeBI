import { describe, it, expect } from 'vitest';
import { parseSeriesCellRefs } from '../../ui/data/DerivedKpiDialog';

describe('Derived KPI series cells parsing and regex', () => {
  it('parses range series like a1:a17', () => {
    const refs = parseSeriesCellRefs('a1:a17');
    expect(refs).toHaveLength(1);
    expect(refs[0].type).toBe('range');
    expect(refs[0].rows).toHaveLength(17);
    expect(refs[0].rows[0]).toBe(1);
    expect(refs[0].rows[16]).toBe(17);
    expect(refs[0].col).toBe('A');
  });

  it('parses discrete comma-separated cells like a1, a5, a7', () => {
    const refs = parseSeriesCellRefs('a1, a5, a7');
    expect(refs).toHaveLength(3);
    expect(refs[0]).toEqual({ type: 'cell', rows: [1], col: 'A' });
    expect(refs[1]).toEqual({ type: 'cell', rows: [5], col: 'A' });
    expect(refs[2]).toEqual({ type: 'cell', rows: [7], col: 'A' });
  });

  it('parses mixed series like a1:a3, a5, a10:a12', () => {
    const refs = parseSeriesCellRefs('a1:a3, a5, a10:a12');
    expect(refs).toHaveLength(3);
    expect(refs[0].rows).toEqual([1, 2, 3]);
    expect(refs[1].rows).toEqual([5]);
    expect(refs[2].rows).toEqual([10, 11, 12]);
  });

  it('differentiates SumAll from series SUM', () => {
    const sumAllRegex = /^(SUMALL|SUMALLC|SUMALLR)\s*\(\s*(\{.+?\})\s*\)$/i;
    const seriesRegex = /^(SUM|AVERAGE|COUNT|MAX|MIN|MEDIAN)\s*\(\s*(\{.+?\})\s*,\s*([^)]+)\s*\)$/i;
    const singleArgRegex = /^(SUM|AVERAGE|COUNT|MAX|MIN|MEDIAN)\s*\(\s*(\{.+?\})\s*\)$/i;

    // SumAllC should match sumAllRegex
    expect(sumAllRegex.test('SumAllC({Employees[Salary]})')).toBe(true);
    expect(sumAllRegex.test('SUMALL({Employees[Salary]})')).toBe(true);

    // SUM with range series
    const rangeMatch = 'SUM({Employees[Salary]}, a1:a17)'.match(seriesRegex);
    expect(rangeMatch).not.toBeNull();
    expect(rangeMatch![1].toUpperCase()).toBe('SUM');
    expect(rangeMatch![2]).toBe('{Employees[Salary]}');
    expect(rangeMatch![3].trim()).toBe('a1:a17');

    // SUM with discrete cell series
    const cellsMatch = 'SUM({Employees[Salary]},  a1, a5, a7)'.match(seriesRegex);
    expect(cellsMatch).not.toBeNull();
    expect(cellsMatch![1].toUpperCase()).toBe('SUM');
    expect(cellsMatch![2]).toBe('{Employees[Salary]}');
    expect(cellsMatch![3].trim()).toBe('a1, a5, a7');

    // Bare SUM without series should match singleArgRegex (which triggers the user warning)
    expect(seriesRegex.test('SUM({Employees[Salary]})')).toBe(false);
    expect(singleArgRegex.test('SUM({Employees[Salary]})')).toBe(true);
  });
});
