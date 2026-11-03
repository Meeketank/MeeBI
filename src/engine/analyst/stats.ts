// The tests behind "this is not chance": chi-square for rates across groups, a two-proportion
// test for one group against the rest, one-way ANOVA for averages across groups, and the
// significance of a correlation. Plain maths, no outside library, so every p-value can be
// checked by hand in a textbook or a spreadsheet (CHISQ.TEST, T.TEST, F.DIST.RT).

/** log of the gamma function (Lanczos approximation, good to about 15 digits). */
export function lnGamma(x: number): number {
  const g = [676.5203681218851, -1259.1392167224028, 771.32342877765313, -176.61502916214059, 12.507343278686905, -0.13857109526572012, 9.9843695780195716e-6, 1.5056327351493116e-7];
  if (x < 0.5) return Math.log(Math.PI / Math.abs(Math.sin(Math.PI * x))) - lnGamma(1 - x);
  x -= 1;
  let a = 0.99999999999980993;
  const t = x + 7.5;
  for (let i = 0; i < 8; i++) a += g[i] / (x + i + 1);
  return 0.5 * Math.log(2 * Math.PI) + (x + 0.5) * Math.log(t) - t + Math.log(a);
}

/** Upper regularized incomplete gamma Q(a, x). */
export function gammaQ(a: number, x: number): number {
  if (!(x > 0) || !(a > 0)) return 1;
  if (x < a + 1) {
    // series for P, then Q = 1 - P
    let sum = 1 / a, del = sum, ap = a;
    for (let n = 0; n < 500; n++) { ap += 1; del *= x / ap; sum += del; if (Math.abs(del) < Math.abs(sum) * 1e-15) break; }
    return Math.max(0, 1 - sum * Math.exp(-x + a * Math.log(x) - lnGamma(a)));
  }
  // continued fraction for Q
  let b = x + 1 - a, c = 1 / 1e-300, d = 1 / b, h = d;
  for (let i = 1; i < 500; i++) {
    const an = -i * (i - a);
    b += 2;
    d = an * d + b; if (Math.abs(d) < 1e-300) d = 1e-300;
    c = b + an / c; if (Math.abs(c) < 1e-300) c = 1e-300;
    d = 1 / d;
    const del = d * c;
    h *= del;
    if (Math.abs(del - 1) < 1e-15) break;
  }
  return Math.min(1, Math.exp(-x + a * Math.log(x) - lnGamma(a)) * h);
}

function betaCf(a: number, b: number, x: number): number {
  const qab = a + b, qap = a + 1, qam = a - 1;
  let c = 1, d = 1 - qab * x / qap;
  if (Math.abs(d) < 1e-300) d = 1e-300;
  d = 1 / d;
  let h = d;
  for (let m = 1; m <= 500; m++) {
    const m2 = 2 * m;
    let aa = m * (b - m) * x / ((qam + m2) * (a + m2));
    d = 1 + aa * d; if (Math.abs(d) < 1e-300) d = 1e-300;
    c = 1 + aa / c; if (Math.abs(c) < 1e-300) c = 1e-300;
    d = 1 / d; h *= d * c;
    aa = -(a + m) * (qab + m) * x / ((a + m2) * (qap + m2));
    d = 1 + aa * d; if (Math.abs(d) < 1e-300) d = 1e-300;
    c = 1 + aa / c; if (Math.abs(c) < 1e-300) c = 1e-300;
    d = 1 / d;
    const del = d * c;
    h *= del;
    if (Math.abs(del - 1) < 1e-15) break;
  }
  return h;
}

/** Regularized incomplete beta I_x(a, b). */
export function betaI(a: number, b: number, x: number): number {
  if (x <= 0) return 0;
  if (x >= 1) return 1;
  const bt = Math.exp(lnGamma(a + b) - lnGamma(a) - lnGamma(b) + a * Math.log(x) + b * Math.log(1 - x));
  return x < (a + 1) / (a + b + 2) ? bt * betaCf(a, b, x) / a : 1 - bt * betaCf(b, a, 1 - x) / b;
}

/** Right-tail p of a chi-square statistic (Excel: CHISQ.DIST.RT). */
export function chiSquareP(stat: number, df: number): number { return df > 0 && isFinite(stat) ? gammaQ(df / 2, stat / 2) : NaN; }
/** Right-tail p of an F statistic (Excel: F.DIST.RT). */
export function fP(F: number, d1: number, d2: number): number { return d1 > 0 && d2 > 0 && isFinite(F) && F >= 0 ? betaI(d2 / 2, d1 / 2, d2 / (d2 + d1 * F)) : NaN; }
/** Two-tailed p of a t statistic (Excel: T.DIST.2T). */
export function tP(t: number, df: number): number { return df > 0 && isFinite(t) ? betaI(df / 2, 0.5, df / (df + t * t)) : NaN; }
/** Two-tailed p of a z score. */
export function zP(z: number): number { return isFinite(z) ? chiSquareP(z * z, 1) : NaN; }

export interface ChiResult { stat: number; df: number; p: number; v: number; n: number }

/** Do the rates k[i]/n[i] differ across groups more than chance would make them? (2 by g table) */
export function chiSquareRates(k: number[], n: number[]): ChiResult | null {
  const rows = k.map((x, i) => [x, n[i] - x]).filter(r => r[0] >= 0 && r[1] >= 0 && r[0] + r[1] > 0);
  if (rows.length < 2) return null;
  const K = rows.reduce((s, r) => s + r[0], 0), N = rows.reduce((s, r) => s + r[0] + r[1], 0);
  if (!K || K === N) return null;
  let stat = 0;
  for (const [yes, no] of rows) {
    const m = yes + no, ey = m * K / N, en = m * (N - K) / N;
    stat += (yes - ey) ** 2 / ey + (no - en) ** 2 / en;
  }
  const df = rows.length - 1;
  return { stat, df, p: chiSquareP(stat, df), v: Math.sqrt(stat / N), n: N };
}

/** One group's rate against everyone else's (two-proportion z test). */
export function twoProportions(k1: number, n1: number, k2: number, n2: number): { z: number; p: number } | null {
  if (n1 < 1 || n2 < 1) return null;
  const p = (k1 + k2) / (n1 + n2);
  const se = Math.sqrt(p * (1 - p) * (1 / n1 + 1 / n2));
  if (!se) return null;
  const z = (k1 / n1 - k2 / n2) / se;
  return { z, p: zP(z) };
}

/** One-way ANOVA: do the averages of the groups differ more than chance would make them? */
export function anova(groups: number[][]): { F: number; df1: number; df2: number; p: number; eta2: number } | null {
  const gs = groups.map(g => g.filter(isFinite)).filter(g => g.length > 0);
  const N = gs.reduce((s, g) => s + g.length, 0);
  if (gs.length < 2 || N <= gs.length) return null;
  const grand = gs.reduce((s, g) => s + g.reduce((a, b) => a + b, 0), 0) / N;
  let ssb = 0, ssw = 0;
  for (const g of gs) {
    const m = g.reduce((a, b) => a + b, 0) / g.length;
    ssb += g.length * (m - grand) ** 2;
    for (const x of g) ssw += (x - m) ** 2;
  }
  const df1 = gs.length - 1, df2 = N - gs.length;
  // rounding noise in the sums is not a difference: compare against the size of the values themselves
  const scale = gs.reduce((s, g) => s + g.reduce((a, x) => a + x * x, 0), 0) || 1;
  const tiny = scale * 1e-12;
  if (ssb <= tiny) return { F: 0, df1, df2, p: 1, eta2: 0 };   // every group has the same average: no difference
  if (ssw <= tiny) return { F: Infinity, df1, df2, p: 0, eta2: 1 }; // each group is one constant value, and they differ
  const F = (ssb / df1) / (ssw / df2);
  return { F, df1, df2, p: fP(F, df1, df2), eta2: ssb / (ssb + ssw) };
}

/** Is a correlation r on n pairs different from zero? */
export function correlationP(r: number, n: number): number {
  if (!isFinite(r) || n < 4) return NaN;
  if (Math.abs(r) >= 1) return 0;
  const t = r * Math.sqrt((n - 2) / (1 - r * r));
  return tP(t, n - 2);
}

/** "p < 0.001" or "p = 0.04" */
export function pText(p: number): string {
  if (!isFinite(p)) return 'p n/a';
  if (p < 0.001) return 'p < 0.001';
  return `p = ${p < 0.01 ? p.toFixed(3) : p.toFixed(2)}`;
}

/** What a p-value means for the reader. */
export function pMeaning(p: number): string {
  if (!isFinite(p)) return 'could not be tested';
  if (p < 0.01) return 'very unlikely to be chance';
  if (p < 0.05) return 'unlikely to be chance';
  if (p < 0.1) return 'a weak signal that could still be chance';
  return 'small enough to be chance';
}

/** Welch's t test: do two groups' averages differ more than chance would make them? (Excel: T.TEST type 3) */
export function welch(a: number[], b: number[]): { t: number; df: number; p: number } | null {
  const x = a.filter(isFinite), y = b.filter(isFinite);
  if (x.length < 2 || y.length < 2) return null;
  const m = (v: number[]) => v.reduce((s, z) => s + z, 0) / v.length;
  const vr = (v: number[], mu: number) => v.reduce((s, z) => s + (z - mu) ** 2, 0) / (v.length - 1);
  const mx = m(x), my = m(y), vx = vr(x, mx) / x.length, vy = vr(y, my) / y.length;
  if (!(vx + vy)) return null;
  const t = (mx - my) / Math.sqrt(vx + vy);
  const df = (vx + vy) ** 2 / (vx ** 2 / (x.length - 1) + vy ** 2 / (y.length - 1));
  return { t, df, p: tP(t, df) };
}
