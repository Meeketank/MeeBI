// More MeeStats Pack: logistic regression, Tukey's HSD after ANOVA, Levene's test, chi-square
// goodness of fit, proportion tests, power and sample size, and principal components.

import { LabError } from './quant';
import { chiSquareP, fP, normCdf, normInv, sum, tidy } from './math';
import { lnGamma } from '../analyst/stats';

const fail = (m: string): never => { throw new LabError(m); };
const mean = (a: number[]) => sum(a) / a.length;
const median = (a: number[]) => { const s = [...a].sort((x, y) => x - y), n = s.length; return n % 2 ? s[(n - 1) / 2] : (s[n / 2 - 1] + s[n / 2]) / 2; };

// ── Logistic regression ────────────────────────────────────────────────

export interface LogitResult {
  names: string[]; coef: number[]; se: number[]; z: number[]; p: number[]; odds: number[];
  logLik: number; nullLogLik: number; pseudoR2: number; lrChi: number; lrP: number; aic: number;
  n: number; iterations: number; accuracy: number; confusion: { tp: number; fp: number; tn: number; fn: number };
}

/** Binary logistic regression by iteratively reweighted least squares (Newton's method). */
export function logisticRegression(y: number[], xs: number[][], names: string[], maxIter = 50): LogitResult {
  const n = y.length;
  if (n < 5) fail('Logistic regression needs at least 5 rows.');
  if (y.some(v => v !== 0 && v !== 1)) fail('The outcome column should hold only 0 and 1 (or two labels such as Yes and No).');
  if (!y.some(v => v === 1) || !y.some(v => v === 0)) fail('The outcome has only one value; it needs both 0s and 1s.');
  const k = xs.length + 1;
  const X = y.map((_, i) => [1, ...xs.map(c => c[i])]);
  let b = new Array(k).fill(0);
  let it = 0, cov: number[][] = [];
  const ll = (beta: number[]) => sum(y.map((yi, i) => { const e = X[i].reduce((s, x, j) => s + x * beta[j], 0); return yi * e - Math.log1p(Math.exp(-Math.abs(e))) - Math.max(e, 0); }));
  for (; it < maxIter; it++) {
    const p = X.map(r => 1 / (1 + Math.exp(-r.reduce((s, x, j) => s + x * b[j], 0))));
    const g = new Array(k).fill(0), H = Array.from({ length: k }, () => new Array(k).fill(0));
    for (let i = 0; i < n; i++) {
      const w = p[i] * (1 - p[i]);
      for (let a = 0; a < k; a++) { g[a] += (y[i] - p[i]) * X[i][a]; for (let c = 0; c < k; c++) H[a][c] += w * X[i][a] * X[i][c]; }
    }
    const inv = invertM(H);
    if (!inv) fail('The predictors are perfectly related to each other (or one never changes), so the model cannot be fitted.');
    cov = inv!;
    const step = cov.map(r => r.reduce((s, v, j) => s + v * g[j], 0));
    b = b.map((v, j) => v + step[j]);
    if (b.some(v => Math.abs(v) > 50)) fail('A predictor separates the outcome perfectly, so its coefficient grows without limit. Remove it or add more data.');
    if (Math.max(...step.map(Math.abs)) < 1e-10) { it++; break; }
  }
  const se = cov.map((r, j) => Math.sqrt(r[j]));
  const z = b.map((v, j) => v / se[j]);
  const logLik = ll(b);
  const pbar = mean(y);
  const nullLogLik = n * (pbar * Math.log(pbar) + (1 - pbar) * Math.log(1 - pbar));
  const lrChi = 2 * (logLik - nullLogLik);
  const prob = X.map(r => 1 / (1 + Math.exp(-r.reduce((s, x, j) => s + x * b[j], 0))));
  const conf = { tp: 0, fp: 0, tn: 0, fn: 0 };
  prob.forEach((q, i) => { const hat = q >= 0.5 ? 1 : 0; if (hat && y[i]) conf.tp++; else if (hat) conf.fp++; else if (y[i]) conf.fn++; else conf.tn++; });
  return {
    names: ['Intercept', ...names], coef: b.map(tidy), se: se.map(tidy), z: z.map(tidy), p: z.map(v => tidy(2 * (1 - normCdf(Math.abs(v))))), odds: b.map(v => tidy(Math.exp(v))),
    logLik: tidy(logLik), nullLogLik: tidy(nullLogLik), pseudoR2: tidy(1 - logLik / nullLogLik), lrChi: tidy(lrChi), lrP: tidy(chiSquareP(lrChi, k - 1)), aic: tidy(2 * k - 2 * logLik),
    n, iterations: it, accuracy: tidy((conf.tp + conf.tn) / n), confusion: conf,
  };
}

function invertM(A: number[][]): number[][] | null {
  const n = A.length, m = A.map((r, i) => [...r, ...Array.from({ length: n }, (_, j) => (i === j ? 1 : 0))]);
  for (let i = 0; i < n; i++) {
    let p = i;
    for (let r = i + 1; r < n; r++) if (Math.abs(m[r][i]) > Math.abs(m[p][i])) p = r;
    if (Math.abs(m[p][i]) < 1e-12) return null;
    [m[p], m[i]] = [m[i], m[p]];
    const d = m[i][i];
    for (let c = 0; c < 2 * n; c++) m[i][c] /= d;
    for (let r = 0; r < n; r++) if (r !== i) { const f = m[r][i]; for (let c = 0; c < 2 * n; c++) m[r][c] -= f * m[i][c]; }
  }
  return m.map(r => r.slice(n));
}

// ── Tukey's HSD (studentized range) ─────────────────────────────────────

/** Gauss-Legendre nodes and weights on [-1, 1], 32 points (computed once by Newton's method). */
const GL = (() => {
  const N = 32, x: number[] = [], w: number[] = [];
  for (let i = 1; i <= N; i++) {
    let z = Math.cos((Math.PI * (i - 0.25)) / (N + 0.5)), pp = 0;
    for (let it = 0; it < 100; it++) {
      let p1 = 1, p2 = 0;
      for (let j = 1; j <= N; j++) { const p3 = p2; p2 = p1; p1 = ((2 * j - 1) * z * p2 - (j - 1) * p3) / j; }
      pp = (N * (z * p1 - p2)) / (z * z - 1);
      const z1 = z; z = z1 - p1 / pp;
      if (Math.abs(z - z1) < 1e-15) break;
    }
    x.push(z); w.push(2 / ((1 - z * z) * pp * pp));
  }
  return { x, w };
})();
const integrate = (f: (t: number) => number, a: number, b: number, pieces = 8) => {
  let s = 0;
  const h = (b - a) / pieces;
  for (let k = 0; k < pieces; k++) { const lo = a + k * h, mid = lo + h / 2; for (let i = 0; i < GL.x.length; i++) s += GL.w[i] * f(mid + (h / 2) * GL.x[i]); }
  return (s * h) / 2;
};
const phi = (z: number) => Math.exp(-0.5 * z * z) / Math.sqrt(2 * Math.PI);

/** P(range of k standard normals < w). */
function rangeCdf(w: number, k: number): number {
  if (w <= 0) return 0;
  return Math.min(1, k * integrate(z => phi(z) * Math.max(0, normCdf(z) - normCdf(z - w)) ** (k - 1), -8, 8, 8));
}

/** Cumulative probability of the studentized range q for k groups and df error degrees of freedom. */
export function ptukey(q: number, k: number, df: number): number {
  if (q <= 0) return 0;
  if (!Number.isFinite(df) || df > 5000) return rangeCdf(q, k);
  // average rangeCdf(q·s) over s, where s² df ~ chi-square(df): density of s
  const lc = Math.log(df) * (df / 2) - lnGamma(df / 2) - (df / 2 - 1) * Math.log(2);
  const dens = (s: number) => (s <= 0 ? 0 : Math.exp(lc + (df - 1) * Math.log(s) - (df * s * s) / 2));
  const sd = 1 / Math.sqrt(2 * df);
  const lo = Math.max(1e-9, 1 - 12 * sd), hi = 1 + 12 * sd + (df < 5 ? 6 : 0);
  return Math.min(1, integrate(s => dens(s) * rangeCdf(q * s, k), lo, hi, 12) + (lo > 1e-9 ? integrate(s => dens(s) * rangeCdf(q * s, k), 1e-9, lo, 8) : 0));
}

export function qtukey(p: number, k: number, df: number): number {
  let lo = 0, hi = 50;
  for (let i = 0; i < 40; i++) { const mid = (lo + hi) / 2; if (ptukey(mid, k, df) < p) lo = mid; else hi = mid; }
  return (lo + hi) / 2;
}

/** Tukey's honestly significant difference (Tukey-Kramer for unequal groups) after one-way ANOVA. */
export function tukeyHsd(groups: number[][], names: string[], alpha = 0.05) {
  const gs = groups.map((g, i) => ({ g, name: names[i] })).filter(x => x.g.length);
  const k = gs.length;
  if (k < 2) fail('Tukey needs at least two groups.');
  const N = sum(gs.map(x => x.g.length));
  const df = N - k;
  if (df < 1) fail('Tukey needs more values than groups.');
  const mse = sum(gs.map(x => { const m = mean(x.g); return sum(x.g.map(v => (v - m) ** 2)); })) / df;
  const qCrit = qtukey(1 - alpha, k, df);
  const pairs: { a: string; b: string; diff: number; lower: number; upper: number; q: number; p: number; significant: boolean }[] = [];
  for (let i = 0; i < k; i++) for (let j = i + 1; j < k; j++) {
    const A = gs[i], B = gs[j];
    const diff = mean(B.g) - mean(A.g);
    const se = Math.sqrt((mse / 2) * (1 / A.g.length + 1 / B.g.length));
    const q = Math.abs(diff) / se;
    const p = 1 - ptukey(q, k, df);
    pairs.push({ a: A.name, b: B.name, diff: tidy(diff), lower: tidy(diff - qCrit * se), upper: tidy(diff + qCrit * se), q: tidy(q), p: tidy(Math.max(0, p)), significant: p < alpha });
  }
  return { pairs, mse: tidy(mse), df, qCrit: tidy(qCrit) };
}

// ── Levene's test ───────────────────────────────────────────────────────

/** Levene's test for equal variances; center "median" is the Brown-Forsythe version. */
export function levene(groups: number[][], center: 'mean' | 'median' = 'median') {
  const gs = groups.filter(g => g.length);
  const k = gs.length, N = sum(gs.map(g => g.length));
  if (k < 2) fail('Levene needs at least two groups.');
  const z = gs.map(g => { const c = center === 'mean' ? mean(g) : median(g); return g.map(v => Math.abs(v - c)); });
  const zbar = sum(z.flat()) / N;
  const between = sum(z.map(g => g.length * (mean(g) - zbar) ** 2));
  const within = sum(z.map(g => { const m = mean(g); return sum(g.map(v => (v - m) ** 2)); }));
  const W = ((N - k) / (k - 1)) * (between / within);
  return { W: tidy(W), df1: k - 1, df2: N - k, p: tidy(fP(W, k - 1, N - k)) };
}

// ── Chi-square goodness of fit ──────────────────────────────────────────

export function goodnessOfFit(observed: number[], expected?: number[], estimatedParams = 0) {
  const n = sum(observed), k = observed.length;
  if (k < 2) fail('Give at least two categories.');
  let exp = expected && expected.length === k ? expected.slice() : new Array(k).fill(n / k);
  const es = sum(exp);
  // expected shares or counts: scale to the observed total
  if (Math.abs(es - n) > 1e-9) exp = exp.map(e => (e * n) / es);
  const stat = sum(observed.map((o, i) => (o - exp[i]) ** 2 / exp[i]));
  const df = k - 1 - estimatedParams;
  if (df < 1) fail('There are no degrees of freedom left.');
  return { stat: tidy(stat), df, p: tidy(chiSquareP(stat, df)), expected: exp.map(tidy), small: exp.filter(e => e < 5).length };
}

// ── Proportions ─────────────────────────────────────────────────────────

export function proportionTest(k1: number, n1: number, p0OrK2: number, n2?: number) {
  if (!(n1 > 0) || k1 < 0 || k1 > n1) fail('Successes should be between 0 and the number of trials.');
  const p1 = k1 / n1;
  if (n2 === undefined) {
    const p0 = p0OrK2;
    if (!(p0 > 0 && p0 < 1)) fail('The share to test against should be between 0% and 100%.');
    const se = Math.sqrt((p0 * (1 - p0)) / n1), z = (p1 - p0) / se;
    const seCi = Math.sqrt((p1 * (1 - p1)) / n1);
    return { p1, z: tidy(z), p: tidy(2 * (1 - normCdf(Math.abs(z)))), ci: [tidy(p1 - 1.959963985 * seCi), tidy(p1 + 1.959963985 * seCi)] as [number, number] };
  }
  const k2 = p0OrK2;
  if (!(n2 > 0) || k2 < 0 || k2 > n2) fail('Successes should be between 0 and the number of trials.');
  const p2 = k2 / n2, pool = (k1 + k2) / (n1 + n2);
  const z = (p1 - p2) / Math.sqrt(pool * (1 - pool) * (1 / n1 + 1 / n2));
  const seD = Math.sqrt((p1 * (1 - p1)) / n1 + (p2 * (1 - p2)) / n2);
  return { p1, p2, z: tidy(z), p: tidy(2 * (1 - normCdf(Math.abs(z)))), ci: [tidy(p1 - p2 - 1.959963985 * seD), tidy(p1 - p2 + 1.959963985 * seD)] as [number, number] };
}

// ── Power and sample size (normal approximation) ────────────────────────

/** Sample size per group to detect a difference in means (two-sided). */
export function sampleSizeMeans(diff: number, sd: number, alpha = 0.05, power = 0.8, groups: 1 | 2 = 2) {
  if (!(diff > 0) || !(sd > 0)) fail('The difference and the standard deviation should be more than 0.');
  const za = normInv(1 - alpha / 2), zb = normInv(power);
  return Math.ceil(groups * ((za + zb) * sd / diff) ** 2 - 1e-9);
}
/** Sample size per group to detect p1 against p2 (two-sided). */
export function sampleSizeProportions(p1: number, p2: number, alpha = 0.05, power = 0.8) {
  if (!(p1 > 0 && p1 < 1 && p2 > 0 && p2 < 1) || p1 === p2) fail('Give two different shares between 0% and 100%.');
  const za = normInv(1 - alpha / 2), zb = normInv(power), pb = (p1 + p2) / 2;
  return Math.ceil(((za * Math.sqrt(2 * pb * (1 - pb)) + zb * Math.sqrt(p1 * (1 - p1) + p2 * (1 - p2))) / (p1 - p2)) ** 2 - 1e-9);
}
/** Power of a two-sample test of means with n per group. */
export function powerMeans(diff: number, sd: number, n: number, alpha = 0.05, groups: 1 | 2 = 2) {
  const za = normInv(1 - alpha / 2), d = diff / (sd * Math.sqrt(groups / n));
  return tidy(normCdf(d - za) + normCdf(-d - za));
}

// ── Principal components ────────────────────────────────────────────────

/** Eigenvalues and vectors of a symmetric matrix (Jacobi rotations). */
export function symEigen(A0: number[][]): { values: number[]; vectors: number[][] } {
  const n = A0.length, A = A0.map(r => r.slice());
  const V: number[][] = Array.from({ length: n }, (_, i) => Array.from({ length: n }, (_, j) => (i === j ? 1 : 0)));
  for (let sweep = 0; sweep < 100; sweep++) {
    let off = 0;
    for (let i = 0; i < n; i++) for (let j = i + 1; j < n; j++) off += A[i][j] ** 2;
    if (off < 1e-22) break;
    for (let p = 0; p < n; p++) for (let q = p + 1; q < n; q++) {
      if (Math.abs(A[p][q]) < 1e-300) continue;
      const th = (A[q][q] - A[p][p]) / (2 * A[p][q]);
      const t = Math.sign(th || 1) / (Math.abs(th) + Math.sqrt(th * th + 1));
      const c = 1 / Math.sqrt(t * t + 1), s = t * c;
      for (let k = 0; k < n; k++) { const akp = A[k][p], akq = A[k][q]; A[k][p] = c * akp - s * akq; A[k][q] = s * akp + c * akq; }
      for (let k = 0; k < n; k++) { const apk = A[p][k], aqk = A[q][k]; A[p][k] = c * apk - s * aqk; A[q][k] = s * apk + c * aqk; }
      for (let k = 0; k < n; k++) { const vkp = V[k][p], vkq = V[k][q]; V[k][p] = c * vkp - s * vkq; V[k][q] = s * vkp + c * vkq; }
    }
  }
  const order = A.map((r, i) => ({ v: r[i], i })).sort((a, b) => b.v - a.v);
  return { values: order.map(o => o.v), vectors: order.map(o => V.map(r => r[o.i])) };
}

/** PCA on the correlation matrix (standardised columns): variance explained and loadings. */
export function pca(cols: number[][], names: string[]) {
  const p = cols.length, n = cols[0]?.length ?? 0;
  if (p < 2) fail('PCA needs at least two columns.');
  if (n < p + 1) fail('PCA needs more rows than columns.');
  const z = cols.map(c => { const m = mean(c), s = Math.sqrt(sum(c.map(v => (v - m) ** 2)) / (n - 1)); if (!(s > 0)) fail('A column has the same value in every row.'); return c.map(v => (v - m) / s); });
  const R = z.map(a => z.map(b => sum(a.map((v, i) => v * b[i])) / (n - 1)));
  const { values, vectors } = symEigen(R);
  // sign: largest loading positive, as most packages show it
  const vecs = vectors.map(v => { const big = v.reduce((m, x) => (Math.abs(x) > Math.abs(m) ? x : m), 0); return big < 0 ? v.map(x => -x) : v; });
  let run = 0;
  return {
    components: values.map((ev, i) => { run += ev; return { eigen: tidy(ev), share: tidy(ev / p), cumulative: tidy(run / p), loadings: vecs[i].map(x => tidy(x * Math.sqrt(Math.max(0, ev)))), weights: vecs[i].map(tidy) }; }),
    names,
    scores: Array.from({ length: n }, (_, r) => vecs.map(v => tidy(sum(v.map((w, j) => w * z[j][r]))))),
  };
}
