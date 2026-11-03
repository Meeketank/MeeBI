// MeeStats Pack: the tests an analysis add-in gives a spreadsheet (descriptive statistics, t, z
// and F tests, ANOVA, correlation, regression, chi-square, rank, random numbers and sampling).
// The numbers match Excel's own worksheet functions (T.TEST, F.TEST, CORREL, LINEST, CHISQ.TEST).

import { anova as anovaCore } from '../analyst/stats';
import { LabError } from './quant';
import { chiCrit, chiSquareP, fCrit, fP, invert, mean, median, normCdf, normInv, rng, stdev, sum, tCrit, tP, tidy, variance } from './math';

const fail = (m: string): never => { throw new LabError(m); };
const need = (a: number[], n: number, what: string) => { if (a.length < n) fail(`${what} needs at least ${n} numbers.`); };

// ── Descriptive statistics ──────────────────────────────────────────────

export interface Describe { mean: number; se: number; median: number; mode: number | null; sd: number; variance: number; kurtosis: number; skewness: number; range: number; min: number; max: number; sum: number; count: number; confidence: number; q1: number; q3: number }

export function describe(a: number[], level = 0.95): Describe {
  need(a, 1, 'The column');
  const n = a.length, m = mean(a), sd = n > 1 ? stdev(a) : NaN;
  const s = [...a].sort((x, y) => x - y);
  const counts = new Map<number, number>();
  a.forEach(x => counts.set(x, (counts.get(x) ?? 0) + 1));
  let mode: number | null = null, top = 1;
  for (const x of a) { const c = counts.get(x)!; if (c > top) { top = c; mode = x; } }
  const m2 = sum(a.map(x => (x - m) ** 2)), m3 = sum(a.map(x => (x - m) ** 3)), m4 = sum(a.map(x => (x - m) ** 4));
  const skew = n > 2 && sd > 0 ? (n / ((n - 1) * (n - 2))) * (m3 / sd ** 3) : NaN;
  const kurt = n > 3 && sd > 0 ? ((n * (n + 1)) / ((n - 1) * (n - 2) * (n - 3))) * (m4 / sd ** 4) - (3 * (n - 1) ** 2) / ((n - 2) * (n - 3)) : NaN;
  const q = (p: number) => { const h = (n - 1) * p, lo = Math.floor(h); return s[lo] + (h - lo) * ((s[lo + 1] ?? s[lo]) - s[lo]); };
  void m2;
  return {
    mean: tidy(m), se: tidy(sd / Math.sqrt(n)), median: tidy(median(a)), mode, sd: tidy(sd), variance: tidy(n > 1 ? variance(a) : NaN), kurtosis: tidy(kurt), skewness: tidy(skew),
    range: tidy(s[n - 1] - s[0]), min: s[0], max: s[n - 1], sum: tidy(sum(a)), count: n, confidence: tidy(n > 1 ? tCrit(1 - level, n - 1) * (sd / Math.sqrt(n)) : NaN), q1: tidy(q(0.25)), q3: tidy(q(0.75)),
  };
}

// ── Comparing two groups ────────────────────────────────────────────────

export type TTestKind = 'paired' | 'equal' | 'unequal';
export interface TestResult { stat: number; df: number; pOne: number; pTwo: number; critOne: number; critTwo: number; mean1: number; mean2: number; var1: number; var2: number; n1: number; n2: number; pooled?: number }

export function tTest(a: number[], b: number[], kind: TTestKind, hypDiff = 0, alpha = 0.05): TestResult {
  need(a, 2, 'Group 1'); need(b, 2, 'Group 2');
  const n1 = a.length, n2 = b.length, m1 = mean(a), m2 = mean(b), v1 = variance(a), v2 = variance(b);
  let t: number, df: number, pooled: number | undefined;
  if (kind === 'paired') {
    if (n1 !== n2) fail('A paired test needs the same number of values in both groups.');
    const d = a.map((x, i) => x - b[i]);
    const sd = stdev(d);
    if (!(sd > 0)) fail('Every pair differs by the same amount, so there is no spread to test.');
    t = (mean(d) - hypDiff) / (sd / Math.sqrt(n1)); df = n1 - 1;
  } else if (kind === 'equal') {
    pooled = ((n1 - 1) * v1 + (n2 - 1) * v2) / (n1 + n2 - 2);
    t = (m1 - m2 - hypDiff) / Math.sqrt(pooled * (1 / n1 + 1 / n2)); df = n1 + n2 - 2;
  } else {
    const se2 = v1 / n1 + v2 / n2;
    t = (m1 - m2 - hypDiff) / Math.sqrt(se2);
    df = se2 ** 2 / ((v1 / n1) ** 2 / (n1 - 1) + (v2 / n2) ** 2 / (n2 - 1));
  }
  if (!Number.isFinite(t)) fail('Both groups have no spread, so the test cannot be worked out.');
  const pTwo = tP(Math.abs(t), df);
  return { stat: tidy(t), df: tidy(df), pOne: tidy(pTwo / 2), pTwo: tidy(pTwo), critOne: tidy(tCrit(2 * alpha, df)), critTwo: tidy(tCrit(alpha, df)), mean1: tidy(m1), mean2: tidy(m2), var1: tidy(v1), var2: tidy(v2), n1, n2, ...(pooled !== undefined ? { pooled: tidy(pooled) } : {}) };
}

/** Two-sample z-test with known variances (Excel's "z-Test: Two Sample for Means"). */
export function zTest(a: number[], b: number[], var1: number, var2: number, hypDiff = 0, alpha = 0.05): TestResult {
  need(a, 1, 'Group 1'); need(b, 1, 'Group 2');
  if (!(var1 > 0 && var2 > 0)) fail('Give the known variance of each group (more than 0).');
  const z = (mean(a) - mean(b) - hypDiff) / Math.sqrt(var1 / a.length + var2 / b.length);
  const pOne = 1 - normCdf(Math.abs(z));
  return { stat: tidy(z), df: NaN, pOne: tidy(pOne), pTwo: tidy(2 * pOne), critOne: tidy(normInv(1 - alpha)), critTwo: tidy(normInv(1 - alpha / 2)), mean1: tidy(mean(a)), mean2: tidy(mean(b)), var1, var2, n1: a.length, n2: b.length };
}

/** F-test for two variances (Excel's "F-Test Two-Sample for Variances"): one-tailed, F = var1 / var2. */
export function fTest(a: number[], b: number[], alpha = 0.05): { F: number; df1: number; df2: number; pOne: number; crit: number; var1: number; var2: number } {
  need(a, 2, 'Group 1'); need(b, 2, 'Group 2');
  const v1 = variance(a), v2 = variance(b);
  if (!(v2 > 0)) fail('Group 2 has no spread, so the ratio cannot be worked out.');
  const F = v1 / v2, d1 = a.length - 1, d2 = b.length - 1;
  const upper = fP(F, d1, d2);
  return { F: tidy(F), df1: d1, df2: d2, pOne: tidy(F >= 1 ? upper : 1 - upper), crit: tidy(F >= 1 ? fCrit(alpha, d1, d2) : 1 / fCrit(alpha, d2, d1)), var1: tidy(v1), var2: tidy(v2) };
}

/** One-way ANOVA with the full table. */
export function anovaOneWay(groups: number[][], alpha = 0.05): { ssb: number; ssw: number; dfb: number; dfw: number; msb: number; msw: number; F: number; p: number; crit: number; summary: { n: number; sum: number; mean: number; variance: number }[] } {
  const gs = groups.filter(g => g.length);
  if (gs.length < 2) fail('Add at least two groups.');
  if (gs.some(g => g.length < 2) && gs.every(g => g.length < 2)) fail('Each group needs at least two values.');
  const all = gs.flat(), gm = mean(all);
  const ssb = sum(gs.map(g => g.length * (mean(g) - gm) ** 2)), ssw = sum(gs.map(g => sum(g.map(x => (x - mean(g)) ** 2))));
  const dfb = gs.length - 1, dfw = all.length - gs.length;
  if (dfw < 1) fail('There are not enough values to compare the groups.');
  const r = anovaCore(gs);
  const F = (ssb / dfb) / (ssw / dfw);
  return { ssb: tidy(ssb), ssw: tidy(ssw), dfb, dfw, msb: tidy(ssb / dfb), msw: tidy(ssw / dfw), F: tidy(F), p: tidy(r?.p ?? fP(F, dfb, dfw)), crit: tidy(fCrit(alpha, dfb, dfw)), summary: gs.map(g => ({ n: g.length, sum: tidy(sum(g)), mean: tidy(mean(g)), variance: tidy(g.length > 1 ? variance(g) : NaN) })) };
}

// ── Relationships ───────────────────────────────────────────────────────

/** Pairs where both columns have a number. */
function paired(a: (number | null)[], b: (number | null)[]): [number[], number[]] {
  const x: number[] = [], y: number[] = [];
  for (let i = 0; i < Math.min(a.length, b.length); i++) if (a[i] !== null && b[i] !== null && Number.isFinite(a[i]) && Number.isFinite(b[i])) { x.push(a[i]!); y.push(b[i]!); }
  return [x, y];
}

export function correlationMatrix(cols: (number | null)[][]): number[][] {
  return cols.map((a, i) => cols.map((b, j) => {
    if (i === j) return 1;
    const [x, y] = paired(a, b);
    if (x.length < 2) return NaN;
    const mx = mean(x), my = mean(y);
    const sxy = sum(x.map((v, k) => (v - mx) * (y[k] - my))), sxx = sum(x.map(v => (v - mx) ** 2)), syy = sum(y.map(v => (v - my) ** 2));
    return sxx > 0 && syy > 0 ? tidy(sxy / Math.sqrt(sxx * syy)) : NaN;
  }));
}

/** Covariance matrix (population, as the analysis add-in in Excel gives it). */
export function covarianceMatrix(cols: (number | null)[][]): number[][] {
  return cols.map(a => cols.map(b => {
    const [x, y] = paired(a, b);
    if (!x.length) return NaN;
    const mx = mean(x), my = mean(y);
    return tidy(sum(x.map((v, k) => (v - mx) * (y[k] - my))) / x.length);
  }));
}

export interface Regression {
  coef: { name: string; b: number; se: number; t: number; p: number; lower: number; upper: number }[];
  r2: number; adjR2: number; multipleR: number; se: number; n: number; F: number; pF: number;
  ss: { reg: number; res: number; total: number }; df: { reg: number; res: number };
  fitted: number[]; residuals: number[];
}

/** Ordinary least squares with an intercept (Excel's Regression tool and LINEST). Rows with a gap are left out. */
export function regression(y0: (number | null)[], xs0: (number | null)[][], names: string[], level = 0.95): Regression {
  const k = xs0.length;
  if (!k) fail('Pick at least one column to explain the number with.');
  const rows: number[] = [];
  for (let i = 0; i < y0.length; i++) if (y0[i] !== null && Number.isFinite(y0[i]) && xs0.every(c => c[i] !== null && Number.isFinite(c[i]))) rows.push(i);
  const n = rows.length;
  if (n < k + 2) fail(`Regression with ${k} input${k > 1 ? 's' : ''} needs at least ${k + 2} complete rows; there are ${n}.`);
  const X = rows.map(i => [1, ...xs0.map(c => c[i]!)]), y = rows.map(i => y0[i]!);
  const p = k + 1;
  const XtX = Array.from({ length: p }, (_, a) => Array.from({ length: p }, (_, b) => sum(X.map(r => r[a] * r[b]))));
  const inv = invert(XtX);
  if (!inv) fail('Two or more input columns move together exactly (or one never changes), so their effects cannot be separated. Remove one.');
  const Xty = Array.from({ length: p }, (_, a) => sum(X.map((r, i) => r[a] * y[i])));
  const beta = inv!.map(r => sum(r.map((v, j) => v * Xty[j])));
  const fitted = X.map(r => sum(r.map((v, j) => v * beta[j])));
  const residuals = y.map((v, i) => v - fitted[i]);
  const my = mean(y);
  const ssRes = sum(residuals.map(e => e * e)), ssTot = sum(y.map(v => (v - my) ** 2)), ssReg = ssTot - ssRes;
  const dfRes = n - p, dfReg = k;
  const s2 = ssRes / dfRes;
  const tc = tCrit(1 - level, dfRes);
  const coef = beta.map((b, j) => {
    const se = Math.sqrt(Math.max(0, s2 * inv![j][j]));
    const t = se > 0 ? b / se : NaN;
    return { name: j === 0 ? 'Intercept' : names[j - 1] ?? `X${j}`, b: tidy(b), se: tidy(se), t: tidy(t), p: tidy(Number.isFinite(t) ? tP(Math.abs(t), dfRes) : NaN), lower: tidy(b - tc * se), upper: tidy(b + tc * se) };
  });
  const r2 = ssTot > 0 ? ssReg / ssTot : NaN;
  const F = (ssReg / dfReg) / s2;
  return {
    coef, r2: tidy(r2), adjR2: tidy(1 - (1 - r2) * (n - 1) / dfRes), multipleR: tidy(Math.sqrt(Math.max(0, r2))), se: tidy(Math.sqrt(s2)), n, F: tidy(F), pF: tidy(fP(F, dfReg, dfRes)),
    ss: { reg: tidy(ssReg), res: tidy(ssRes), total: tidy(ssTot) }, df: { reg: dfReg, res: dfRes }, fitted: fitted.map(tidy), residuals: residuals.map(tidy),
  };
}

/** Chi-square test of independence on a table of counts. */
export function chiSquareTest(table: number[][], alpha = 0.05): { stat: number; df: number; p: number; crit: number; expected: number[][]; smallExpected: number } {
  const r = table.length, c = table[0]?.length ?? 0;
  if (r < 2 || c < 2) fail('The table of counts needs at least two rows and two columns.');
  table.forEach((row, i) => { if (row.length !== c) fail('Every row needs the same number of columns.'); row.forEach(v => { if (!(v >= 0)) fail(`Row ${i + 1} has a count below 0.`); }); });
  const rs = table.map(sum), cs = table[0].map((_, j) => sum(table.map(row => row[j]))), N = sum(rs);
  if (!(N > 0)) fail('The table is empty.');
  const expected = table.map((_, i) => cs.map(cj => (rs[i] * cj) / N));
  let stat = 0, small = 0;
  table.forEach((row, i) => row.forEach((o, j) => { const e = expected[i][j]; if (e > 0) stat += (o - e) ** 2 / e; if (e < 5) small++; }));
  const df = (r - 1) * (c - 1);
  return { stat: tidy(stat), df, p: tidy(chiSquareP(stat, df)), crit: tidy(chiCrit(alpha, df)), expected: expected.map(row => row.map(tidy)), smallExpected: small };
}

/** Rank (largest = 1) and percentile, as Excel's "Rank and Percentile" tool lists them. */
export function rankPercentile(a: number[]): { point: number; value: number; rank: number; percent: number }[] {
  need(a, 1, 'The column');
  const n = a.length;
  const sorted = a.map((value, i) => ({ point: i + 1, value })).sort((x, y) => y.value - x.value || x.point - y.point);
  const asc = [...a].sort((x, y) => x - y);
  return sorted.map(r => {
    const rank = 1 + a.filter(v => v > r.value).length;
    const below = asc.findIndex(v => v >= r.value);
    return { ...r, rank, percent: n > 1 ? Math.floor((below / (n - 1)) * 1000) / 1000 : 1 };
  });
}

// ── Random numbers and sampling ─────────────────────────────────────────

export type Distribution = 'uniform' | 'normal' | 'bernoulli' | 'binomial' | 'poisson' | 'integers';

export function randomNumbers(dist: Distribution, count: number, a: number, b: number, seed = 1): number[] {
  const n = Math.min(Math.max(1, Math.round(count)), 1_000_000);
  const r = rng(seed);
  const gauss = () => { let u = 0; while (u === 0) u = r(); return Math.sqrt(-2 * Math.log(u)) * Math.cos(2 * Math.PI * r()); };
  const out: number[] = [];
  for (let i = 0; i < n; i++) {
    switch (dist) {
      case 'uniform': if (!(b > a)) fail('"To" must be more than "from".'); out.push(a + r() * (b - a)); break;
      case 'integers': if (!(b >= a)) fail('"To" must be at least "from".'); out.push(Math.floor(Math.ceil(a) + r() * (Math.floor(b) - Math.ceil(a) + 1))); break;
      case 'normal': if (!(b >= 0)) fail('The standard deviation must be 0 or more.'); out.push(a + b * gauss()); break;
      case 'bernoulli': if (!(a >= 0 && a <= 1)) fail('The chance of a 1 must be between 0 and 1.'); out.push(r() < a ? 1 : 0); break;
      case 'binomial': {
        if (!(a >= 0 && a <= 1) || !(b >= 1)) fail('Give a chance between 0 and 1 and at least one trial.');
        let k = 0; for (let t = 0; t < Math.round(b); t++) if (r() < a) k++;
        out.push(k); break;
      }
      case 'poisson': {
        if (!(a > 0)) fail('The average (lambda) must be more than 0.');
        if (a > 500) { out.push(Math.max(0, Math.round(a + Math.sqrt(a) * gauss()))); break; }
        const L = Math.exp(-a); let k = 0, p = 1;
        do { k++; p *= r(); } while (p > L);
        out.push(k - 1); break;
      }
    }
  }
  return dist === 'uniform' || dist === 'normal' ? out.map(x => Math.round(x * 1e6) / 1e6) : out;
}

/** Every `step`-th item (periodic) or `size` items picked at random without repeats. Returns positions. */
export function sampleRows(total: number, how: 'periodic' | 'random', k: number, seed = 1): number[] {
  if (!(total > 0)) fail('There are no rows to sample.');
  const n = Math.round(k);
  if (!(n >= 1)) fail(how === 'periodic' ? 'The step must be 1 or more.' : 'Pick at least one row.');
  if (how === 'periodic') { const out: number[] = []; for (let i = n - 1; i < total; i += n) out.push(i); return out; }
  const size = Math.min(n, total);
  const r = rng(seed);
  const idx = [...Array(total).keys()];
  for (let i = 0; i < size; i++) { const j = i + Math.floor(r() * (total - i)); [idx[i], idx[j]] = [idx[j], idx[i]]; }
  return idx.slice(0, size).sort((a, b) => a - b);
}
