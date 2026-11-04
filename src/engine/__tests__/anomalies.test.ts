import { describe, expect, it } from 'vitest';
import { findAnomalies } from '../vizStats';
import { bumpRanks } from '../../ui/report/MeeVisuals';

describe('Find anomalies', () => {
  it('marks the spike and the dip, and nothing else', () => {
    const ys = [100, 102, 98, 101, 99, 180, 100, 103, 97, 101, 40, 100, 102, 99];
    const a = findAnomalies(ys);
    expect(a.at).toEqual([5, 10]);
    expect(a.lo[5]! < 100 && a.hi[5]! > 100 && a.hi[5]! < 180).toBe(true);
  });
  it('a seasonal peak is expected, not an anomaly', () => {
    // every December is high; one June is not
    const ys = Array.from({ length: 36 }, (_, i) => (i % 12 === 11 ? 200 : 100) + (i % 3) - (i === 17 ? 70 : 0));
    const a = findAnomalies(ys, { season: 12 });
    expect(a.at).toEqual([17]);
    expect(findAnomalies(ys).at).toContain(11);
  });
  it('sensitivity changes how far out a point must be', () => {
    const ys = [10, 11, 10, 12, 10, 14, 10, 11, 10, 11];
    expect(findAnomalies(ys, { sensitivity: 100 }).at.length).toBeGreaterThanOrEqual(findAnomalies(ys, { sensitivity: 0 }).at.length);
    expect(findAnomalies([1, 2, 3]).at).toEqual([]);
    expect(findAnomalies([5, 5, 5, 5, 5, 5]).at).toEqual([]);
  });
});

describe('MeeBump ranks', () => {
  it('ranks each period, largest first, keeping the largest series', () => {
    const rows = [
      { cat: 'Jan', series: 'A', n: 10 }, { cat: 'Jan', series: 'B', n: 20 }, { cat: 'Jan', series: 'C', n: 5 },
      { cat: 'Feb', series: 'A', n: 30 }, { cat: 'Feb', series: 'B', n: 15 },
    ];
    const r = bumpRanks(rows);
    expect(r.cats).toEqual(['Jan', 'Feb']);
    expect(r.series).toEqual(['A', 'B', 'C']);
    expect(r.rank.get('A')).toEqual([2, 1]);
    expect(r.rank.get('B')).toEqual([1, 2]);
    expect(r.rank.get('C')).toEqual([3, null]);
    expect(bumpRanks(rows, 2).series).toEqual(['A', 'B']);
  });
});
