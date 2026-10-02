import { describe, it, expect } from 'vitest';
import { shapePath, SHAPES, sparkGeometry, planSparklines, slicerValues, timelinePeriods, headerFooterText, headerFooterCss } from '../objects';
import { dateToSerial } from '../values';

describe('sheet objects', () => {
  it('draws every shape inside its box', () => {
    for (const s of SHAPES) {
      const d = shapePath(s.kind, 100, 60);
      expect(d.startsWith('M'), s.kind).toBe(true);
      const nums = (d.match(/-?\d+(\.\d+)?/g) ?? []).map(Number);
      expect(Math.min(...nums), s.kind).toBeGreaterThanOrEqual(0);
      expect(Math.max(...nums), s.kind).toBeLessThanOrEqual(100);
    }
  });

  it('lays out sparklines: line path, columns from zero, win/loss halves', () => {
    const line = sparkGeometry('line', [1, 3, null, 2], 100, 20, 0);
    expect(line.path).toMatch(/^M0.0,20.0 L33.3,0.0 M100.0,10.0$/);
    expect(line.marks.find(m => m.kind === 'high')?.v).toBe(3);
    const col = sparkGeometry('column', [2, -2], 40, 20, 0);
    expect(col.marks[0].y + col.marks[0].h).toBeCloseTo(10);
    expect(col.marks[1].y).toBeCloseTo(10);
    const wl = sparkGeometry('winloss', [5, 0, -1], 30, 20, 0);
    expect(wl.marks).toHaveLength(2);
    expect(wl.marks[1].kind).toBe('negative');
    expect(sparkGeometry('line', [null], 10, 10).marks).toEqual([]);
  });

  it('plans one sparkline per data row, and explains a size mismatch', () => {
    let n = 0;
    const id = () => `s${++n}`;
    const plan = planSparklines({ r1: 1, c1: 1, r2: 3, c2: 12 }, { r1: 1, c1: 13, r2: 3, c2: 13 }, 'line', '#000', id);
    expect(Array.isArray(plan) && plan.map(p => [p.at.r, p.data.r1, p.data.c2])).toEqual([[1, 1, 12], [2, 2, 12], [3, 3, 12]]);
    expect(typeof planSparklines({ r1: 1, c1: 1, r2: 3, c2: 12 }, { r1: 1, c1: 13, r2: 2, c2: 13 }, 'line', '#000', id)).toBe('string');
    const across = planSparklines({ r1: 1, c1: 1, r2: 10, c2: 3 }, { r1: 11, c1: 1, r2: 11, c2: 3 }, 'column', '#000', id);
    expect(Array.isArray(across) && across.map(p => p.data.c1)).toEqual([1, 2, 3]);
  });

  it('lists slicer values and timeline periods for the filter', () => {
    const grid: (string | number)[][] = [['Region', 'Date'], ['North', dateToSerial(2026, 1, 5)], ['South', dateToSerial(2026, 1, 20)], ['North', dateToSerial(2026, 4, 2)], ['', dateToSerial(2025, 12, 31)]];
    const value = (r: number, c: number) => grid[r]?.[c] ?? null;
    const text = (r: number, c: number) => { const v = grid[r]?.[c]; return typeof v === 'number' ? `serial${v}` : String(v ?? ''); };
    const rg = { r1: 0, c1: 0, r2: 4, c2: 1 };
    expect(slicerValues(rg, 0, text)).toEqual(['North', 'South', '']);
    const months = timelinePeriods(rg, 1, value, text, 'months');
    expect(months.map(p => `${p.year}-${p.label}`)).toEqual(['2025-Dec', '2026-Jan', '2026-Apr']);
    expect(months[1].texts).toHaveLength(2);
    expect(timelinePeriods(rg, 1, value, text, 'quarters').map(p => p.key)).toEqual(['2025-Q4', '2026-Q1', '2026-Q2']);
    expect(timelinePeriods(rg, 1, value, text, 'years').map(p => p.label)).toEqual(['2025', '2026']);
  });

  it('fills header and footer codes with two-digit dates and live page counters', () => {
    const now = new Date(2026, 2, 7, 9, 5);
    expect(headerFooterText('Page &[Page] of &[Pages] · &[Date] &[Time] · &[Sheet]', { sheet: 'Sales', file: 'Book', page: 2, pages: 5, now })).toBe('Page 2 of 5 · 07-03-2026 09:05 · Sales');
    expect(headerFooterCss('Page &[Page] of &[Pages]', { sheet: 'S', file: 'F' })).toBe('"Page " counter(page) " of " counter(pages)');
  });
});
