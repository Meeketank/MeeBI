// Small numeric helpers shared by the MeeLabs add-ins: the normal and t distributions, a
// seeded random source, matrix solving and tidy rounding. Plain maths, no outside library.

import { tP, fP, chiSquareP } from '../analyst/stats';

export { tP, fP, chiSquareP };

/** Standard normal cumulative probability Φ(z) (Abramowitz and Stegun 26.2.17 via erf, error below 1e-7). */
export function normCdf(z: number): number {
  if (!Number.isFinite(z)) return z > 0 ? 1 : 0;
  const t = 1 / (1 + 0.3275911 * Math.abs(z) / Math.SQRT2);
  const y = 1 - (((((1.061405429 * t - 1.453152027) * t) + 1.421413741) * t - 0.284496736) * t + 0.254829592) * t * Math.exp(-(z * z) / 2);
  return z >= 0 ? 0.5 * (1 + y) : 0.5 * (1 - y);
}

/** Inverse of Φ: the z with Φ(z) = p (Acklam's rational approximation, refined with one Newton step). */
export function normInv(p: number): number {
  if (!(p > 0 && p < 1)) return p === 0 ? -Infinity : p === 1 ? Infinity : NaN;
  const a = [-3.969683028665376e1, 2.209460984245205e2, -2.759285104469687e2, 1.38357751867269e2, -3.066479806614716e1, 2.506628277459239];
  const b = [-5.447609879822406e1, 1.615858368580409e2, -1.556989798598866e2, 6.680131188771972e1, -1.328068155288572e1];
  const c = [-7.784894002430293e-3, -3.223964580411365e-1, -2.400758277161838, -2.549732539343734, 4.374664141464968, 2.938163982698783];
  const d = [7.784695709041462e-3, 3.224671290700398e-1, 2.445134137142996, 3.754408661907416];
  const lo = 0.02425, hi = 1 - lo;
  let x: number;
  if (p < lo) { const q = Math.sqrt(-2 * Math.log(p)); x = (((((c[0] * q + c[1]) * q + c[2]) * q + c[3]) * q + c[4]) * q + c[5]) / ((((d[0] * q + d[1]) * q + d[2]) * q + d[3]) * q + 1); }
  else if (p > hi) { const q = Math.sqrt(-2 * Math.log(1 - p)); x = -(((((c[0] * q + c[1]) * q + c[2]) * q + c[3]) * q + c[4]) * q + c[5]) / ((((d[0] * q + d[1]) * q + d[2]) * q + d[3]) * q + 1); }
  else { const q = p - 0.5, r = q * q; x = (((((a[0] * r + a[1]) * r + a[2]) * r + a[3]) * r + a[4]) * r + a[5]) * q / (((((b[0] * r + b[1]) * r + b[2]) * r + b[3]) * r + b[4]) * r + 1); }
  const e = normCdf(x) - p;
  return x - e * Math.sqrt(2 * Math.PI) * Math.exp((x * x) / 2);
}

/** Two-tailed critical t: the t with P(|T| > t) = alpha. */
export function tCrit(alpha: number, df: number): number {
  if (!(df > 0) || !(alpha > 0 && alpha < 1)) return NaN;
  let lo = 0, hi = 1;
  while (tP(hi, df) > alpha && hi < 1e7) hi *= 2;
  for (let i = 0; i < 200; i++) { const mid = (lo + hi) / 2; if (tP(mid, df) > alpha) lo = mid; else hi = mid; }
  return (lo + hi) / 2;
}

/** Upper-tail critical F: the F with P(F > f) = alpha. */
export function fCrit(alpha: number, d1: number, d2: number): number {
  if (!(d1 > 0 && d2 > 0) || !(alpha > 0 && alpha < 1)) return NaN;
  let lo = 0, hi = 1;
  while (fP(hi, d1, d2) > alpha && hi < 1e7) hi *= 2;
  for (let i = 0; i < 200; i++) { const mid = (lo + hi) / 2; if (fP(mid, d1, d2) > alpha) lo = mid; else hi = mid; }
  return (lo + hi) / 2;
}

/** Upper-tail critical chi-square. */
export function chiCrit(alpha: number, df: number): number {
  if (!(df > 0) || !(alpha > 0 && alpha < 1)) return NaN;
  let lo = 0, hi = Math.max(1, df);
  while (chiSquareP(hi, df) > alpha && hi < 1e7) hi *= 2;
  for (let i = 0; i < 200; i++) { const mid = (lo + hi) / 2; if (chiSquareP(mid, df) > alpha) lo = mid; else hi = mid; }
  return (lo + hi) / 2;
}

/** A seeded generator (mulberry32), so a simulation or sample can be repeated exactly. */
export function rng(seed: number): () => number {
  let a = (Math.floor(seed) >>> 0) || 1;
  return () => {
    a = (a + 0x6d2b79f5) >>> 0;
    let t = a;
    t = Math.imul(t ^ (t >>> 15), t | 1);
    t ^= t + Math.imul(t ^ (t >>> 7), t | 61);
    return ((t ^ (t >>> 14)) >>> 0) / 4294967296;
  };
}

/** Solve A·x = b by Gaussian elimination with partial pivoting; null when A is singular. */
export function solveSystem(A: number[][], b: number[]): number[] | null {
  const n = A.length;
  const M = A.map((r, i) => [...r, b[i]]);
  for (let col = 0; col < n; col++) {
    let piv = col;
    for (let r = col + 1; r < n; r++) if (Math.abs(M[r][col]) > Math.abs(M[piv][col])) piv = r;
    if (Math.abs(M[piv][col]) < 1e-12) return null;
    [M[col], M[piv]] = [M[piv], M[col]];
    for (let r = 0; r < n; r++) {
      if (r === col) continue;
      const f = M[r][col] / M[col][col];
      if (f) for (let k = col; k <= n; k++) M[r][k] -= f * M[col][k];
    }
  }
  return M.map((r, i) => r[n] / r[i]);
}

/** Inverse of a square matrix; null when it is singular. */
export function invert(A: number[][]): number[][] | null {
  const n = A.length;
  const M = A.map((r, i) => [...r, ...Array.from({ length: n }, (_, j) => (i === j ? 1 : 0))]);
  for (let col = 0; col < n; col++) {
    let piv = col;
    for (let r = col + 1; r < n; r++) if (Math.abs(M[r][col]) > Math.abs(M[piv][col])) piv = r;
    if (Math.abs(M[piv][col]) < 1e-12) return null;
    [M[col], M[piv]] = [M[piv], M[col]];
    const p = M[col][col];
    for (let k = 0; k < 2 * n; k++) M[col][k] /= p;
    for (let r = 0; r < n; r++) {
      if (r === col) continue;
      const f = M[r][col];
      if (f) for (let k = 0; k < 2 * n; k++) M[r][k] -= f * M[col][k];
    }
  }
  return M.map(r => r.slice(n));
}

/** Round away floating-point noise (0.30000000000000004 → 0.3). */
export function tidy(x: number): number {
  if (!Number.isFinite(x)) return x;
  const r = Number(x.toPrecision(12));
  return Math.abs(r) < 1e-10 ? 0 : r;
}

/** A number for a results table: up to `dp` decimals, no trailing zeros. */
export function round(x: number, dp = 4): number {
  if (!Number.isFinite(x)) return x;
  const f = 10 ** dp;
  const r = Math.round(x * f) / f;
  return Object.is(r, -0) ? 0 : r;
}

export const sum = (a: number[]) => a.reduce((s, x) => s + x, 0);
export const mean = (a: number[]) => (a.length ? sum(a) / a.length : NaN);
export function variance(a: number[], sample = true): number {
  const n = a.length;
  if (n < (sample ? 2 : 1)) return NaN;
  const m = mean(a);
  return a.reduce((s, x) => s + (x - m) ** 2, 0) / (sample ? n - 1 : n);
}
export const stdev = (a: number[], sample = true) => Math.sqrt(variance(a, sample));
export function median(a: number[]): number {
  if (!a.length) return NaN;
  const s = [...a].sort((x, y) => x - y), h = s.length >> 1;
  return s.length % 2 ? s[h] : (s[h - 1] + s[h]) / 2;
}
