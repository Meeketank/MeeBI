import { describe, it, expect } from 'vitest';
import { useStore } from '../../store/store';
import { createWorkbook, createSheet, createTable } from '../workbook';
import { scanAnomalies, levelShift, robustZ, autocorrelation, pearson } from '../anomaly';
import type { Raw } from '../types';

// a seeded random so the data is the same every run
function rng(seed: number) { return () => { seed = (seed * 1103515245 + 12345) % 2147483648; return seed / 2147483648; }; }

function load(rows: Raw[][], name = 'Orders', dateCol?: number) {
  let wb = createWorkbook('t');
  const sh = createSheet(name, rows);
  if (dateCol !== undefined) sh.colStyles[dateCol] = { nf: 'dd-mm-yyyy' };
  wb = { ...wb, sheets: [sh] };
  wb = createTable(wb, sh.id, { r1: 0, c1: 0, r2: rows.length - 1, c2: rows[0].length - 1 }, name).wb;
  useStore.getState().openWorkbook(wb);
  return useStore.getState().model;
}

describe('Anomaly and trend scan', () => {
  it('has sound building blocks', () => {
    expect(robustZ([1, 2, 3, 2, 1, 2, 50]).at(-1)!).toBeGreaterThan(10);
    expect(levelShift([10, 11, 9, 10, 12, 10, 30, 31, 29, 30, 32, 30])).toMatchObject({ at: 6 });
    expect(levelShift([1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12])).toBeNull();   // a steady trend is not a jump
    const seasonal = Array.from({ length: 36 }, (_, i) => 100 + i + (i % 12 === 11 ? 60 : 0));
    expect(autocorrelation(seasonal, 12)).toBeGreaterThan(0.8);
    expect(pearson([1, 2, 3, 4], [2, 4, 6, 8])).toBeCloseTo(1);
  });

  it('finds an outlier row, a jump, seasonality, a weekday pattern and correlated numbers', () => {
    const r = rng(7);
    const rows: Raw[][] = [['Order No', 'Store', 'Order Date', 'Units', 'Amount']];
    const start = 44927;   // 01-01-2023
    let n = 1;
    for (let d = 0; d < 365 * 3; d++) {
      const serial = start + d;
      const date = new Date(Date.UTC(1899, 11, 30) + serial * 86400000);
      const weekend = date.getUTCDay() === 0 ? 0.3 : 1;
      const december = date.getUTCMonth() === 11 ? 2 : 1;
      const jump = d >= 365 * 2 ? 1.8 : 1;
      for (let k = 0; k < 2; k++) {
        const units = Math.max(1, Math.round((3 + r() * 4) * weekend * december * jump));
        rows.push([`SO-${n++}`, ['Ash', 'Birch', 'Cedar'][Math.floor(r() * 3)], serial, units, units * (90 + r() * 20)]);
      }
    }
    rows[500][4] = 250_000;   // one order far bigger than the rest
    const model = load(rows, 'Orders', 2);
    const found = scanAnomalies(model);
    const kinds = new Set(found.map(a => a.kind));
    for (const k of ['outlier', 'shift', 'seasonality', 'weekday', 'correlation'] as const) expect(kinds, k).toContain(k);
    const out = found.find(a => a.kind === 'outlier' && /Amount/.test(a.title))!;
    expect(out.detail).toMatch(/row 501/);
    expect(out.goto).toMatchObject({ r: 500, c: 4 });
    expect(found.find(a => a.kind === 'seasonality')!.title).toMatch(/peaks in Dec/);
    expect(found.find(a => a.kind === 'weekday')!.title).toMatch(/lowest on Sundays/);
    expect(found.find(a => a.kind === 'shift')!.title).toMatch(/from (Dec 2024|Jan 2025)/);
    expect(found.some(a => a.kind === 'correlation' && /Units and Amount|Amount and Units/.test(a.title))).toBe(true);
    // the ID column is never treated as a number to analyse
    expect(found.some(a => /Order No/.test(a.title))).toBe(false);
    for (const a of found) expect(a.title + a.detail).not.toMatch(/[–—]/);
  });

  it('keeps a one-off month out of the yearly pattern and still finds a jump hidden by the season', () => {
    const build = (months: number) => {
    const rows: Raw[][] = [['Month', 'Region', 'Revenue']];
    for (let m = 0; m < months; m++) {
      const serial = Math.round(Date.UTC(2023, m, 1) / 86400000) + 25569;
      ['North', 'South', 'East', 'West'].forEach((region, i) => {
        const season = 1 + 0.35 * Math.sin(((m % 12) / 12) * 2 * Math.PI);   // highest in April, lowest in October
        let rev = Math.round((1000 + i * 150) * season * (m >= 24 ? 1.3 : 1) + ((m * 7 + i * 13) % 40));
        if (m === 17 && region === 'East') rev *= 4;   // one June far above the others
        rows.push([serial, region, rev]);
      });
    }
    return rows;
    };
    const two = scanAnomalies(load(build(24), 'Sales', 0));
    expect(two.filter(a => a.kind === 'spike' || a.kind === 'dip').map(a => a.title)).toEqual([expect.stringMatching(/^Spike in Revenue in Jun 2024/)]);
    const found = scanAnomalies(load(build(36), 'Sales', 0));
    const season = found.find(a => a.kind === 'seasonality')!;
    expect(season.title).toMatch(/peaks in Apr/);
    expect(season.detail).toMatch(/^Apr runs about \d+% above an ordinary month and Oct/);
    expect(found.filter(a => a.kind === 'spike' && /Revenue/.test(a.title)).map(a => a.title)).toEqual([expect.stringMatching(/Jun 2024/)]);
    expect(found.some(a => a.kind === 'dip')).toBe(false);   // the ordinary Junes are not dips
    expect(found.find(a => a.kind === 'shift')?.title).toMatch(/from Jan 2025/);
  });

  it('stays quiet on calm data', () => {
    const r = rng(3);
    const rows: Raw[][] = [['Name', 'Score']];
    for (let i = 0; i < 60; i++) rows.push([`P${i}`, 50 + Math.round(r() * 10)]);
    expect(scanAnomalies(load(rows, 'People'))).toEqual([]);
  });
});
