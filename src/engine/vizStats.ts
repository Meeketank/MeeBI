// The numbers behind the analytical visuals: histogram bins, box plot summaries, reference
// lines, linear trends and forecasts with a confidence band, and k-means clusters. All plain
// functions over arrays so they are quick to test and run on any data.

/** The q-th quantile (0 to 1) of numbers already sorted ascending, by linear interpolation (Excel's PERCENTILE.INC). */
export function quantileSorted(sorted: number[], q: number): number {
  if (!sorted.length) return NaN;
  const pos = (sorted.length - 1) * Math.max(0, Math.min(1, q));
  const lo = Math.floor(pos), hi = Math.ceil(pos);
  return sorted[lo] + (sorted[hi] - sorted[lo]) * (pos - lo);
}
export const quantile = (xs: number[], q: number) => quantileSorted(xs.filter(Number.isFinite).sort((a, b) => a - b), q);

export interface BoxStats { n: number; min: number; q1: number; median: number; q3: number; max: number; mean: number; lowWhisker: number; highWhisker: number; outliers: number[] }

/** Box plot summary: quartiles, whiskers at the furthest points within 1.5 times the box height, and the points beyond them. */
export function boxStats(values: number[]): BoxStats | null {
  const s = values.filter(Number.isFinite).sort((a, b) => a - b);
  if (!s.length) return null;
  const q1 = quantileSorted(s, 0.25), median = quantileSorted(s, 0.5), q3 = quantileSorted(s, 0.75);
  const iqr = q3 - q1, lo = q1 - 1.5 * iqr, hi = q3 + 1.5 * iqr;
  const inside = s.filter(x => x >= lo && x <= hi);
  return {
    n: s.length, min: s[0], q1, median, q3, max: s[s.length - 1], mean: s.reduce((a, b) => a + b, 0) / s.length,
    lowWhisker: inside[0] ?? q1, highWhisker: inside[inside.length - 1] ?? q3, outliers: s.filter(x => x < lo || x > hi),
  };
}

export interface Bin { lo: number; hi: number; count: number }

/** A round step close to `raw` (1, 2, 2.5 or 5 times a power of ten). */
export function niceStep(raw: number): number {
  if (!(raw > 0) || !isFinite(raw)) return 1;
  const p = Math.pow(10, Math.floor(Math.log10(raw)));
  const f = raw / p;
  return (f <= 1 ? 1 : f <= 2 ? 2 : f <= 2.5 ? 2.5 : f <= 5 ? 5 : 10) * p;
}

/**
 * Histogram bins with round edges. The number of bins comes from the Freedman-Diaconis rule
 * (wide spread, few bins for skewed data), bounded by Sturges' rule and 5 to 40, unless `want` is set.
 * Whole numbers with few distinct values get one bin per value.
 */
export function histogram(values: number[], want?: number): Bin[] {
  const s = values.filter(Number.isFinite).sort((a, b) => a - b);
  if (!s.length) return [];
  const min = s[0], max = s[s.length - 1];
  if (min === max) return [{ lo: min, hi: max, count: s.length }];
  let k: number;
  if (want && want > 0) k = Math.min(200, Math.round(want));
  else {
    const iqr = quantileSorted(s, 0.75) - quantileSorted(s, 0.25);
    const fd = iqr > 0 ? (max - min) / (2 * iqr * Math.pow(s.length, -1 / 3)) : 0;
    const sturges = Math.ceil(Math.log2(s.length)) + 1;
    k = Math.max(5, Math.min(40, Math.round(fd > 0 ? Math.min(fd, sturges * 2) : sturges)));
    if (s.every(Number.isInteger) && max - min + 1 <= 30) k = max - min + 1;
  }
  const ints = s.every(Number.isInteger);
  let step = want ? (max - min) / k : niceStep((max - min) / k);
  if (ints && !want) step = Math.max(1, Math.round(step));
  const start = want ? min : Math.floor(min / step) * step;
  const n = want ? k : Math.floor((max - start) / step + 1e-9) + 1;
  const bins: Bin[] = Array.from({ length: n }, (_, i) => ({ lo: start + i * step, hi: start + (i + 1) * step, count: 0 }));
  for (const x of s) bins[Math.max(0, Math.min(n - 1, Math.floor((x - start) / step + 1e-9)))].count++;
  // drop empty bins at the ends that come from rounding
  while (bins.length > 1 && bins[bins.length - 1].count === 0) bins.pop();
  while (bins.length > 1 && bins[0].count === 0) bins.shift();
  return bins;
}

export interface LineFit { slope: number; intercept: number; r2: number; se: number; n: number; meanX: number; sxx: number }

/** Least squares line through points (x, y). `se` is the standard error of the residuals. */
export function linearFit(xs: number[], ys: number[]): LineFit | null {
  const pts = xs.map((x, i) => [x, ys[i]] as const).filter(p => Number.isFinite(p[0]) && Number.isFinite(p[1]));
  const n = pts.length;
  if (n < 2) return null;
  const mx = pts.reduce((a, p) => a + p[0], 0) / n, my = pts.reduce((a, p) => a + p[1], 0) / n;
  let sxx = 0, sxy = 0, syy = 0;
  for (const [x, y] of pts) { sxx += (x - mx) ** 2; sxy += (x - mx) * (y - my); syy += (y - my) ** 2; }
  const slope = sxx ? sxy / sxx : 0, intercept = my - slope * mx;
  let sse = 0;
  for (const [x, y] of pts) sse += (y - (intercept + slope * x)) ** 2;
  return { slope, intercept, r2: syy ? 1 - sse / syy : 1, se: n > 2 ? Math.sqrt(sse / (n - 2)) : 0, n, meanX: mx, sxx };
}

/** Two-sided Student t value for a confidence level (0.8, 0.9, 0.95 or 0.99) and degrees of freedom. */
export function tValue(level: number, df: number): number {
  const z = level >= 0.99 ? 2.576 : level >= 0.95 ? 1.96 : level >= 0.9 ? 1.645 : 1.282;
  if (df <= 0) return z * 4;
  // Cornish-Fisher style correction: close to tables from about 3 degrees of freedom up
  const g1 = (z ** 3 + z) / 4, g2 = (5 * z ** 5 + 16 * z ** 3 + 3 * z) / 96;
  return z + g1 / df + g2 / (df * df);
}

export interface ForecastPoint { y: number; lo: number; hi: number }
export interface Forecast { fit: number[]; future: ForecastPoint[]; season: number; method: string }

/**
 * Forecast `horizon` periods after a series of evenly spaced values: a linear trend, plus a
 * repeating seasonal pattern when the series covers at least two full seasons of `season`
 * periods (12 for months, 4 for quarters). The band is the prediction interval at `level`.
 */
export function forecast(ys: (number | null)[], horizon: number, opts: { season?: number; level?: number } = {}): Forecast | null {
  const idx: number[] = [], vals: number[] = [];
  ys.forEach((y, i) => { if (typeof y === 'number' && Number.isFinite(y)) { idx.push(i); vals.push(y); } });
  if (vals.length < 3) return null;
  const level = opts.level ?? 0.95;
  const m = opts.season && opts.season > 1 && vals.length >= opts.season * 2 ? opts.season : 0;
  // seasonal indices: the average gap from the trend at each position in the season
  let seasonal = new Array<number>(m).fill(0);
  let base = linearFit(idx, vals)!;
  if (m) {
    for (let pass = 0; pass < 30; pass++) {
      const sums = new Array<number>(m).fill(0), counts = new Array<number>(m).fill(0);
      idx.forEach((x, j) => { sums[x % m] += vals[j] - (base.intercept + base.slope * x); counts[x % m]++; });
      seasonal = sums.map((s, i) => (counts[i] ? s / counts[i] : 0));
      const mean = seasonal.reduce((a, b) => a + b, 0) / m;
      seasonal = seasonal.map(s => s - mean);
      base = linearFit(idx, vals.map((y, j) => y - seasonal[idx[j] % m]))!;
    }
  }
  const at = (x: number) => base.intercept + base.slope * x + (m ? seasonal[x % m] : 0);
  // residual spread of the full model (trend plus season)
  let sse = 0;
  idx.forEach((x, j) => { sse += (vals[j] - at(x)) ** 2; });
  const df = vals.length - 2 - (m ? m - 1 : 0);
  const se = df > 0 ? Math.sqrt(sse / df) : 0;
  const t = tValue(level, df);
  const last = ys.length - 1;
  const future: ForecastPoint[] = [];
  for (let h = 1; h <= horizon; h++) {
    const x = last + h, y = at(x);
    const w = t * se * Math.sqrt(1 + 1 / base.n + (base.sxx ? (x - base.meanX) ** 2 / base.sxx : 0));
    future.push({ y, lo: y - w, hi: y + w });
  }
  return { fit: ys.map((_, i) => at(i)), future, season: m, method: m ? `linear trend with a ${m}-period season` : 'linear trend' };
}

/** The season length of a date level used as the X axis: 12 for months, 4 for quarters, 7 for days. */
export const seasonOfKey = (key: string | undefined): number => (!key ? 0 : /^ym\d/.test(key) ? 12 : /^q\d/.test(key) ? 4 : /^d\d/.test(key) ? 7 : 0);

export type RefKind = 'constant' | 'average' | 'median' | 'percentile' | 'min' | 'max';
export interface RefLine { kind: RefKind; value?: number; pct?: number; label?: string; color?: string; axis?: 'x' | 'y' }

/** Where a reference line sits for these values. */
export function refValue(line: RefLine, values: number[]): number | null {
  const xs = values.filter(Number.isFinite);
  switch (line.kind) {
    case 'constant': return typeof line.value === 'number' && Number.isFinite(line.value) ? line.value : null;
    case 'average': return xs.length ? xs.reduce((a, b) => a + b, 0) / xs.length : null;
    case 'median': return xs.length ? quantile(xs, 0.5) : null;
    case 'percentile': return xs.length ? quantile(xs, Math.max(0, Math.min(100, line.pct ?? 90)) / 100) : null;
    case 'min': return xs.length ? Math.min(...xs) : null;
    case 'max': return xs.length ? Math.max(...xs) : null;
  }
}

export const refLabel = (l: RefLine) => l.label || (l.kind === 'constant' ? 'Constant' : l.kind === 'average' ? 'Average' : l.kind === 'median' ? 'Median' : l.kind === 'percentile' ? `${l.pct ?? 90}th percentile` : l.kind === 'min' ? 'Minimum' : 'Maximum');

// ── k-means ──────────────────────────────────────────────────────────────

/** A small seeded random number generator, so the same data always gives the same clusters. */
export function seeded(seed: number): () => number {
  let s = seed >>> 0 || 1;
  return () => { s ^= s << 13; s >>>= 0; s ^= s >>> 17; s ^= s << 5; s >>>= 0; return s / 4294967296; };
}

export interface Clusters { k: number; labels: number[]; centroids: number[][]; sse: number }

const dist2 = (a: number[], b: number[]) => { let d = 0; for (let i = 0; i < a.length; i++) d += (a[i] - b[i]) ** 2; return d; };

/** Columns scaled to mean 0 and spread 1, so a measure in millions does not outweigh one in percent. */
export function standardize(points: number[][]): number[][] {
  if (!points.length) return [];
  const d = points[0].length;
  const mean = Array.from({ length: d }, (_, j) => points.reduce((a, p) => a + p[j], 0) / points.length);
  const sd = Array.from({ length: d }, (_, j) => Math.sqrt(points.reduce((a, p) => a + (p[j] - mean[j]) ** 2, 0) / points.length) || 1);
  return points.map(p => p.map((x, j) => (x - mean[j]) / sd[j]));
}

/** k-means with k-means++ starting points (seeded), a few restarts, keeping the tightest result. */
export function kmeans(points: number[][], k: number, opts: { seed?: number; restarts?: number; maxIter?: number } = {}): Clusters {
  const n = points.length;
  k = Math.max(1, Math.min(k, n));
  if (!n) return { k: 0, labels: [], centroids: [], sse: 0 };
  const rnd = seeded(opts.seed ?? 7);
  let best: Clusters | null = null;
  for (let run = 0; run < (opts.restarts ?? 4); run++) {
    // k-means++: each next centre is picked with probability proportional to its squared distance
    const cents: number[][] = [points[Math.floor(rnd() * n)].slice()];
    const d = points.map(p => dist2(p, cents[0]));
    while (cents.length < k) {
      const total = d.reduce((a, b) => a + b, 0);
      let r = rnd() * total, i = 0;
      if (total === 0) i = Math.floor(rnd() * n);
      else while (i < n - 1 && (r -= d[i]) > 0) i++;
      cents.push(points[i].slice());
      points.forEach((p, j) => { d[j] = Math.min(d[j], dist2(p, cents[cents.length - 1])); });
    }
    const labels = new Array<number>(n).fill(0);
    for (let it = 0; it < (opts.maxIter ?? 100); it++) {
      let moved = false;
      points.forEach((p, i) => {
        let bi = 0, bd = Infinity;
        cents.forEach((c, j) => { const dd = dist2(p, c); if (dd < bd) { bd = dd; bi = j; } });
        if (labels[i] !== bi || it === 0) { if (labels[i] !== bi) moved = true; labels[i] = bi; }
      });
      const sums = cents.map(c => c.map(() => 0)), counts = new Array<number>(k).fill(0);
      points.forEach((p, i) => { counts[labels[i]]++; p.forEach((x, j) => { sums[labels[i]][j] += x; }); });
      sums.forEach((s, j) => { if (counts[j]) cents[j] = s.map(x => x / counts[j]); });
      if (!moved && it > 0) break;
    }
    const sse = points.reduce((a, p, i) => a + dist2(p, cents[labels[i]]), 0);
    if (!best || sse < best.sse - 1e-12) best = { k, labels: labels.slice(), centroids: cents.map(c => c.slice()), sse };
  }
  // number the clusters by size, biggest first, so colours stay stable
  const sizes = Array.from({ length: k }, (_, j) => best!.labels.filter(l => l === j).length);
  const order = sizes.map((_, j) => j).sort((a, b) => sizes[b] - sizes[a]);
  const rank = new Map(order.map((j, r) => [j, r]));
  return { k, labels: best!.labels.map(l => rank.get(l)!), centroids: order.map(j => best!.centroids[j]), sse: best!.sse };
}

/** Mean silhouette width of a clustering (1 is perfectly separated, 0 overlapping). */
export function silhouette(points: number[][], labels: number[]): number {
  const n = points.length;
  if (n < 3) return 0;
  const ks = new Set(labels);
  if (ks.size < 2) return 0;
  let total = 0;
  for (let i = 0; i < n; i++) {
    const by = new Map<number, { s: number; c: number }>();
    for (let j = 0; j < n; j++) { if (i === j) continue; const e = by.get(labels[j]) ?? { s: 0, c: 0 }; e.s += Math.sqrt(dist2(points[i], points[j])); e.c++; by.set(labels[j], e); }
    const own = by.get(labels[i]);
    const a = own && own.c ? own.s / own.c : 0;
    let b = Infinity;
    for (const [l, e] of by) if (l !== labels[i] && e.c) b = Math.min(b, e.s / e.c);
    total += own && own.c ? (b - a) / Math.max(a, b) : 0;
  }
  return total / n;
}

/** Clusters with k picked automatically (2 to `maxK`) by the best silhouette, on standardised points. */
export function autoClusters(points: number[][], maxK = 6, seed = 7): Clusters {
  const z = standardize(points);
  if (z.length < 4) return kmeans(z, Math.min(2, z.length), { seed });
  // silhouette is quadratic in points; a sample decides k on big data
  const sample = z.length > 600 ? z.filter((_, i) => i % Math.ceil(z.length / 600) === 0) : z;
  let bestK = 2, bestS = -Infinity;
  for (let k = 2; k <= Math.min(maxK, sample.length - 1); k++) {
    const c = kmeans(sample, k, { seed });
    const s = silhouette(sample, c.labels);
    if (s > bestS + 0.01) { bestS = s; bestK = k; }
  }
  return kmeans(z, bestK, { seed });
}


export interface Anomalies { expected: (number | null)[]; lo: (number | null)[]; hi: (number | null)[]; at: number[] }

/**
 * Points far from what their neighbours lead you to expect (Power BI's "Find anomalies").
 * The expected value is the median of the points around each one, plus the seasonal pattern when
 * a season length is given and there are three full seasons (with two, one odd year would set the pattern). A point is an anomaly when it lies
 * outside the expected range, whose width is a robust spread of the gaps (1.4826 times their
 * median absolute size). Sensitivity 0 to 100: higher flags more points.
 */
export function findAnomalies(ys: (number | null)[], opts: { sensitivity?: number; season?: number } = {}): Anomalies {
  const n = ys.length;
  const s = Math.max(0, Math.min(100, opts.sensitivity ?? 70));
  const k = 2 + ((100 - s) / 100) * 3;
  const med = (xs: number[]) => { if (!xs.length) return NaN; const a = [...xs].sort((p, q) => p - q), m = a.length >> 1; return a.length % 2 ? a[m] : (a[m - 1] + a[m]) / 2; };
  const known = ys.map(y => (typeof y === 'number' && Number.isFinite(y) ? y : null));
  // seasonal pattern: each position's median gap from the overall level, when there are two seasons
  const p = opts.season && opts.season > 1 && known.filter(y => y !== null).length >= 3 * opts.season ? opts.season : 0;
  const level = med(known.filter((y): y is number => y !== null));
  const seasonal = Array.from({ length: p }, (_, j) => med(known.filter((y, i): y is number => y !== null && i % p === j).map(y => y - level)) || 0);
  const adj = known.map((y, i) => (y === null ? null : y - (p ? seasonal[i % p] : 0)));
  const w = 3;
  const expected = adj.map((_, i) => {
    const near: number[] = [];
    for (let j = Math.max(0, i - w); j <= Math.min(n - 1, i + w); j++) if (j !== i && adj[j] !== null) near.push(adj[j]!);
    return near.length >= 2 ? med(near) + (p ? seasonal[i % p] : 0) : null;
  });
  const gaps = known.map((y, i) => (y === null || expected[i] === null ? null : y - expected[i]!));
  const g = gaps.filter((x): x is number => x !== null);
  const spread = 1.4826 * med(g.map(Math.abs));
  const floor = Math.abs(level) * 1e-6 || 1e-9;
  const width = k * Math.max(spread, floor);
  const lo = expected.map(e => (e === null ? null : e - width)), hi = expected.map(e => (e === null ? null : e + width));
  const at = g.length >= 4 ? gaps.flatMap((x, i) => (x !== null && Math.abs(x) > width ? [i] : [])) : [];
  return { expected, lo, hi, at };
}
