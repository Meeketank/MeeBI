import { describe, it, expect } from 'vitest';
import { findPlace, readPlaces, coordRole, placeKey, iso3OfNumeric, stateOfFips, US_STATES } from '../geo';
import { histogram, boxStats, quantile, linearFit, forecast, kmeans, autoClusters, silhouette, refValue, niceStep, tValue } from '../vizStats';
import { keyInfluencers, numberRanges, sayInfluencer } from '../influencers';
import { readRows } from '../rows';
import { CalcEngine } from '../calc';
import { Model } from '../model';
import type { Workbook, Raw } from '../types';

describe('place names', () => {
  it('reads country names, ISO codes and common short forms', () => {
    expect(findPlace('India')?.id).toBe('IND');
    expect(findPlace('IN', 'country')?.id).toBe('IND');
    expect(findPlace('DEU')?.id).toBe('DEU');
    expect(findPlace('United States')?.id).toBe('USA');
    expect(findPlace('U.S.A.')?.id).toBe('USA');
    expect(findPlace('UK')?.id).toBe('GBR');
    expect(findPlace('England')?.id).toBe('GBR');
    expect(findPlace('côte d’ivoire')?.id).toBe('CIV');
    expect(findPlace("Cote d'Ivoire")?.id).toBe('CIV');
    expect(findPlace('south korea')?.id).toBe('KOR');
    expect(findPlace('Russia')?.id).toBe('RUS');
    expect(findPlace('the netherlands')?.id).toBe('NLD');
    expect(findPlace('Paris, France')?.id).toBe('FRA');
    expect(findPlace('Kosovo')?.name).toBe('Kosovo');
    expect(findPlace('Atlantis')).toBeNull();
    expect(findPlace(42)).toBeNull();
  });
  it('reads US states by name and postal code', () => {
    expect(findPlace('California', 'state')?.id).toBe('CA');
    expect(findPlace('tx', 'state')?.id).toBe('TX');
    expect(findPlace('Austin, TX', 'state')?.id).toBe('TX');
    expect(findPlace('Washington DC', 'state')?.id).toBe('DC');
    expect(US_STATES).toHaveLength(52);
  });
  it('normalises spelling', () => {
    expect(placeKey('  São Tomé & Príncipe ')).toBe('sao tome and principe');
    expect(placeKey('St. Lucia')).toBe('saint lucia');
  });
  it('maps the shape ids of the bundled maps', () => {
    expect(iso3OfNumeric('840')).toBe('USA');
    expect(iso3OfNumeric(36)).toBe('AUS');
    expect(stateOfFips('06')).toBe('CA');
    expect(stateOfFips(6)).toBe('CA');
  });
  it('decides whether a column holds countries or states', () => {
    expect(readPlaces(['India', 'Brazil', 'Japan', 'Germany', 'Kenya'])?.kind).toBe('country');
    expect(readPlaces(['TX', 'NY', 'CA', 'WA', 'OH'])?.kind).toBe('state');
    expect(readPlaces(['IN', 'FR', 'DE', 'JP', 'BR'])?.kind).toBe('country');
    // CA, IN and GA are both: the heading settles it
    expect(readPlaces(['CA', 'IN', 'GA'], 'State')?.kind).toBe('state');
    expect(readPlaces(['CA', 'IN', 'GA'], 'Country')?.kind).toBe('country');
    const mixed = readPlaces(['Texas', 'Ohio', 'Florida', 'Utah', 'Unknown']);
    expect(mixed?.kind).toBe('state');
    expect(mixed?.matched).toBe(4);
  });
  it('does not take ordinary words for places', () => {
    expect(readPlaces(['Yes', 'No'])).toBeNull();
    expect(readPlaces(['OK', 'Pending', 'Failed', 'Retry'])).toBeNull();
    expect(readPlaces(['Furniture', 'Technology', 'Office Supplies'])).toBeNull();
    expect(readPlaces(['North', 'South', 'East', 'West'])).toBeNull();
  });
  it('recognises latitude and longitude columns', () => {
    expect(coordRole('Latitude', [12.9, 51.5, -33.8])).toBe('lat');
    expect(coordRole('store_lng', [77.5, -0.12, 151.2])).toBe('lon');
    expect(coordRole('Long', [77.5, -0.12, 151.2])).toBe('lon');
    expect(coordRole('Latitude', [120, 300, 500])).toBeNull();
    expect(coordRole('Revenue', [12, 13])).toBeNull();
  });
});

describe('histogram bins', () => {
  it('picks round bins automatically', () => {
    const xs = Array.from({ length: 1000 }, (_, i) => (i * 7919) % 1000 / 10);
    const bins = histogram(xs);
    expect(bins.length).toBeGreaterThanOrEqual(5);
    expect(bins.length).toBeLessThanOrEqual(40);
    expect(bins.reduce((a, b) => a + b.count, 0)).toBe(1000);
    const step = bins[0].hi - bins[0].lo;
    expect(niceStep(step)).toBeCloseTo(step, 9);
    for (let i = 1; i < bins.length; i++) expect(bins[i].lo).toBeCloseTo(bins[i - 1].hi, 9);
    expect(bins[0].lo).toBeLessThanOrEqual(0);
    expect(bins[bins.length - 1].hi).toBeGreaterThan(99.9);
  });
  it('gives small whole numbers one bin each', () => {
    const bins = histogram([1, 2, 2, 3, 3, 3, 5]);
    expect(bins.map(b => [b.lo, b.count])).toEqual([[1, 1], [2, 2], [3, 3], [4, 0], [5, 1]]);
  });
  it('honours a chosen number of bins and keeps the maximum', () => {
    const bins = histogram([0, 1, 2, 3, 4, 5, 6, 7, 8, 10], 5);
    expect(bins).toHaveLength(5);
    expect(bins[4].count).toBe(2);
    expect(bins.reduce((a, b) => a + b.count, 0)).toBe(10);
  });
  it('handles one value and no values', () => {
    expect(histogram([4, 4, 4])).toEqual([{ lo: 4, hi: 4, count: 3 }]);
    expect(histogram([])).toEqual([]);
  });
});

describe('box plot statistics', () => {
  it('matches Excel quartiles', () => {
    const b = boxStats([1, 2, 3, 4, 5, 6, 7, 8, 9, 10])!;
    expect(b.q1).toBeCloseTo(3.25);
    expect(b.median).toBeCloseTo(5.5);
    expect(b.q3).toBeCloseTo(7.75);
    expect(b.mean).toBeCloseTo(5.5);
    expect(b.outliers).toEqual([]);
    expect(b.lowWhisker).toBe(1);
    expect(b.highWhisker).toBe(10);
  });
  it('separates outliers beyond 1.5 times the box', () => {
    const b = boxStats([10, 11, 12, 12, 13, 13, 14, 15, 60])!;
    expect(b.outliers).toEqual([60]);
    expect(b.highWhisker).toBe(15);
    expect(b.max).toBe(60);
  });
  it('quantiles ignore blanks', () => {
    expect(quantile([NaN, 1, 3], 0.5)).toBe(2);
    expect(boxStats([])).toBeNull();
  });
});

describe('trend and forecast', () => {
  it('fits a straight line', () => {
    const f = linearFit([0, 1, 2, 3], [1, 3, 5, 7])!;
    expect(f.slope).toBeCloseTo(2);
    expect(f.intercept).toBeCloseTo(1);
    expect(f.r2).toBeCloseTo(1);
  });
  it('forecasts a trend with a band that widens', () => {
    const ys = [10, 12, 13, 15, 18, 19, 21, 22, 25, 26];
    const f = forecast(ys, 3)!;
    expect(f.future).toHaveLength(3);
    expect(f.future[0].y).toBeGreaterThan(26);
    expect(f.future[0].lo).toBeLessThan(f.future[0].y);
    expect(f.future[0].hi).toBeGreaterThan(f.future[0].y);
    const w = (p: { lo: number; hi: number }) => p.hi - p.lo;
    expect(w(f.future[2])).toBeGreaterThan(w(f.future[0]));
    expect(f.method).toBe('linear trend');
  });
  it('carries a seasonal pattern forward', () => {
    const season = [5, 3, 0, -2, -4, -2, 0, 2, 4, 6, 3, -1];
    const ys = Array.from({ length: 36 }, (_, i) => 100 + i + season[i % 12]);
    const f = forecast(ys, 12, { season: 12 })!;
    expect(f.season).toBe(12);
    f.future.forEach((p, h) => expect(p.y).toBeCloseTo(100 + 36 + h + season[(36 + h) % 12], 6));
    // a perfect fit leaves no uncertainty
    expect(f.future[0].hi - f.future[0].lo).toBeLessThan(1e-6);
  });
  it('needs at least three points', () => {
    expect(forecast([1, null, 2], 2)).toBeNull();
  });
  it('t values approach the normal ones', () => {
    expect(tValue(0.95, 1000)).toBeCloseTo(1.96, 2);
    expect(tValue(0.95, 10)).toBeGreaterThan(2.1);
    expect(tValue(0.95, 10)).toBeLessThan(2.3);
  });
});

describe('reference lines', () => {
  const xs = [1, 2, 3, 4, 100];
  it('work out where each line sits', () => {
    expect(refValue({ kind: 'average' }, xs)).toBe(22);
    expect(refValue({ kind: 'median' }, xs)).toBe(3);
    expect(refValue({ kind: 'percentile', pct: 75 }, xs)).toBe(4);
    expect(refValue({ kind: 'constant', value: 50 }, xs)).toBe(50);
    expect(refValue({ kind: 'min' }, xs)).toBe(1);
    expect(refValue({ kind: 'max' }, xs)).toBe(100);
    expect(refValue({ kind: 'average' }, [])).toBeNull();
  });
});

describe('k-means clusters', () => {
  const blob = (cx: number, cy: number, n: number, seed: number) => Array.from({ length: n }, (_, i) => [cx + Math.sin(i * 12.9898 + seed) * 2, cy + Math.cos(i * 78.233 + seed) * 2]);
  const pts = [...blob(0, 0, 30, 1), ...blob(50, 50, 20, 2), ...blob(0, 60, 10, 3)];
  it('finds well separated groups, biggest first', () => {
    const c = kmeans(pts, 3);
    expect(c.labels.slice(0, 30).every(l => l === 0)).toBe(true);
    expect(c.labels.slice(30, 50).every(l => l === 1)).toBe(true);
    expect(c.labels.slice(50).every(l => l === 2)).toBe(true);
    expect(c.centroids[1][0]).toBeCloseTo(50, 0);
  });
  it('is the same every time', () => {
    expect(kmeans(pts, 3).labels).toEqual(kmeans(pts, 3).labels);
  });
  it('picks the number of clusters itself', () => {
    const c = autoClusters(pts);
    expect(c.k).toBe(3);
    expect(silhouette(pts, kmeans(pts, 3).labels)).toBeGreaterThan(0.7);
  });
  it('copes with fewer points than clusters', () => {
    expect(kmeans([[1, 1]], 3).k).toBe(1);
    expect(kmeans([], 3).labels).toEqual([]);
  });
});

/** A one-table workbook from rows (header first). */
function wbOf(rows: Raw[][]): Workbook {
  const sheet = { id: 's1', name: 'Data', rows, styles: {}, colStyles: {}, colWidths: {}, rowHeights: {}, hiddenCols: {}, hiddenRows: {}, merges: [], freeze: { rows: 0, cols: 0 }, condFormats: [], rowCount: rows.length + 5, colCount: rows[0].length + 2 };
  return {
    id: 'w', name: 'T', sheets: [sheet], relationships: [], measures: [], reports: [], pivots: [], version: 2,
    tables: [{ id: 't1', name: 'Sales', sheetId: 's1', headerRow: 0, c1: 0, c2: rows[0].length - 1, endRow: rows.length - 1 }],
    settings: { dateOrder: 'dmy', currency: '$', locale: 'en-US' },
  };
}

describe('key influencers', () => {
  // profit is high in the West and with Express shipping; Segment makes no difference
  const rows: Raw[][] = [['Region', 'Ship', 'Segment', 'Discount', 'Profit', 'Returned']];
  for (let i = 0; i < 400; i++) {
    const region = ['West', 'East', 'North', 'South'][i % 4];
    const ship = i % 5 === 0 ? 'Express' : 'Standard';
    const segment = ['A', 'B'][Math.floor(i / 4) % 2];
    const discount = (i % 10) / 10;
    const noise = ((i * 37) % 11) - 5;
    const profit = 100 + (region === 'West' ? 80 : 0) + (ship === 'Express' ? 40 : 0) - discount * 100 + noise;
    rows.push([region, ship, segment, discount, profit, discount >= 0.7 ? 'Yes' : 'No']);
  }
  const wb = wbOf(rows);
  const model = new Model(wb, new CalcEngine(wb));
  const f = (column: string) => ({ table: 't1', column });
  it('finds what raises and lowers a number', () => {
    const r = keyInfluencers(model, f('Profit'), [f('Region'), f('Ship'), f('Segment'), f('Discount')], []);
    expect(r.error).toBeUndefined();
    expect(r.kind).toBe('number');
    expect(r.up[0].fieldLabel).toBe('Region');
    expect(r.up[0].label).toBe('West');
    expect(r.up.some(x => x.label === 'Express')).toBe(true);
    expect([...r.up, ...r.down].some(x => x.fieldLabel === 'Segment')).toBe(false);
    expect(r.down.some(x => x.fieldLabel === 'Discount' && x.range)).toBe(true);
    expect(sayInfluencer(r, r.up[0])).toMatch(/^When Region is West, the average Profit is/);
  });
  it('analyses the share of a yes/no column', () => {
    const r = keyInfluencers(model, f('Returned'), [f('Discount'), f('Region')], []);
    expect(r.kind).toBe('rate');
    expect(r.positive).toBe('Yes');
    expect(r.up[0].fieldLabel).toBe('Discount');
    expect(r.up[0].inside).toBe(1);
  });
  it('follows filters', () => {
    const r = keyInfluencers(model, f('Profit'), [f('Region')], [{ field: f('Ship'), values: ['sexpress'] }]);
    expect(r.rows).toBe(80);
  });
  it('explains what it needs', () => {
    expect(keyInfluencers(model, { measure: 'm' }, [f('Region')], []).error).toMatch(/column/);
    expect(keyInfluencers(model, f('Profit'), [], []).error).toMatch(/Explain by/);
  });
  it('splits numbers into ranges', () => {
    expect(numberRanges([1, 2, 3, 4, 5, 6, 7, 8]).length).toBeGreaterThan(1);
    expect(numberRanges([1, 2])).toEqual([]);
  });
  it('reads rows with filters', () => {
    const set = readRows(model, [f('Region'), f('Profit')], [{ field: f('Region'), values: ['swest'] }]);
    expect(set.rows).toHaveLength(100);
    expect(set.cols[0].values.every(v => v === 'West')).toBe(true);
  });
});
