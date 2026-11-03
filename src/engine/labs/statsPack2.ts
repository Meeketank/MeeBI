// More MeeStats Pack tests: two-way ANOVA, the rank (nonparametric) tests and a normality check.
// Large-sample normal approximations with tie corrections, as statistics packages report them.

import { LabError } from './quant';
import { chiSquareP, fP, normCdf, sum, tidy, tP } from './math';

const fail = (m: string): never => { throw new LabError(m); };
const twoSidedZ = (z: number) => 2 * (1 - normCdf(Math.abs(z)));

/** Ranks with ties given their average rank (1-based). */
export function ranks(a: number[]): number[] {
  const idx = a.map((v, i) => ({ v, i })).sort((x, y) => x.v - y.v);
  const r = new Array(a.length).fill(0);
  for (let i = 0; i < idx.length;) {
    let j = i;
    while (j + 1 < idx.length && idx[j + 1].v === idx[i].v) j++;
    const avg = (i + j) / 2 + 1;
    for (let k = i; k <= j; k++) r[idx[k].i] = avg;
    i = j + 1;
  }
  return r;
}
/** Σ(t³ − t) over groups of tied values, for tie corrections. */
function tieSum(a: number[]): number {
  const counts = new Map<number, number>();
  a.forEach(v => counts.set(v, (counts.get(v) ?? 0) + 1));
  return sum([...counts.values()].map(t => t ** 3 - t));
}

export interface AnovaRow { source: string; ss: number; df: number; ms: number | null; F: number | null; p: number | null }

/**
 * Two-way ANOVA. `cells[i][j]` holds the observations for row level i and column level j.
 * With one observation per cell there is no interaction term (Excel's "without replication").
 */
export function anovaTwoWay(cells: number[][][]): { rows: AnovaRow[]; replicated: boolean; r: number } {
  const a = cells.length, b = cells[0]?.length ?? 0;
  if (a < 2 || b < 2) fail('Two-way ANOVA needs at least two rows and two columns of groups.');
  const r = cells[0][0].length;
  if (!r) fail('Every cell needs at least one value.');
  for (const row of cells) for (const c of row) if (c.length !== r) fail('Every cell needs the same number of values (a balanced design).');
  const all = cells.flat(2), N = all.length, grand = sum(all) / N;
  const rowMean = cells.map(row => sum(row.flat()) / (b * r));
  const colMean = Array.from({ length: b }, (_, j) => sum(cells.map(row => sum(row[j]))) / (a * r));
  const ssA = b * r * sum(rowMean.map(m => (m - grand) ** 2));
  const ssB = a * r * sum(colMean.map(m => (m - grand) ** 2));
  const ssT = sum(all.map(x => (x - grand) ** 2));
  const dfA = a - 1, dfB = b - 1;
  const row = (source: string, ss: number, df: number, msE: number, dfE: number): AnovaRow => {
    const ms = ss / df, F = ms / msE;
    return { source, ss: tidy(ss), df, ms: tidy(ms), F: tidy(F), p: tidy(fP(F, df, dfE)) };
  };
  if (r === 1) {
    const ssE = ssT - ssA - ssB, dfE = dfA * dfB, msE = ssE / dfE;
    return { replicated: false, r, rows: [row('Rows', ssA, dfA, msE, dfE), row('Columns', ssB, dfB, msE, dfE), { source: 'Error', ss: tidy(ssE), df: dfE, ms: tidy(msE), F: null, p: null }, { source: 'Total', ss: tidy(ssT), df: N - 1, ms: null, F: null, p: null }] };
  }
  const ssE = sum(cells.flatMap(rw => rw.map(c => { const m = sum(c) / r; return sum(c.map(x => (x - m) ** 2)); })));
  const ssAB = ssT - ssA - ssB - ssE, dfAB = dfA * dfB, dfE = a * b * (r - 1), msE = ssE / dfE;
  return { replicated: true, r, rows: [row('Rows', ssA, dfA, msE, dfE), row('Columns', ssB, dfB, msE, dfE), row('Interaction', ssAB, dfAB, msE, dfE), { source: 'Within', ss: tidy(ssE), df: dfE, ms: tidy(msE), F: null, p: null }, { source: 'Total', ss: tidy(ssT), df: N - 1, ms: null, F: null, p: null }] };
}

export interface RankTest { name: string; stat: number; statName: string; z?: number; df?: number; p: number; detail: [string, number | string][] }

/** Mann-Whitney U (Wilcoxon rank-sum) for two independent samples. */
export function mannWhitney(x: number[], y: number[]): RankTest {
  const n1 = x.length, n2 = y.length;
  if (n1 < 2 || n2 < 2) fail('Each sample needs at least two values.');
  const rk = ranks([...x, ...y]);
  const R1 = sum(rk.slice(0, n1)), U1 = R1 - (n1 * (n1 + 1)) / 2, U2 = n1 * n2 - U1, U = Math.min(U1, U2);
  const N = n1 + n2, mu = (n1 * n2) / 2;
  const sd = Math.sqrt(((n1 * n2) / 12) * (N + 1 - tieSum([...x, ...y]) / (N * (N - 1))));
  // continuity correction of 0.5 toward the mean
  const z = sd > 0 ? (U - mu + 0.5) / sd : 0;
  return { name: 'Mann-Whitney U', statName: 'U', stat: tidy(U), z: tidy(z), p: tidy(Math.min(1, twoSidedZ(z))), detail: [['Rank sum, sample 1', tidy(R1)], ['Rank sum, sample 2', tidy(sum(rk.slice(n1)))], ['U for sample 1', tidy(U1)], ['U for sample 2', tidy(U2)]] };
}

/** Wilcoxon signed-rank test for paired values (or one sample against a median). */
export function wilcoxonSigned(x: number[], y: number[] | null, median0 = 0): RankTest {
  const d0 = y ? x.map((v, i) => v - y[i]) : x.map(v => v - median0);
  if (y && y.length !== x.length) fail('The two columns need the same number of values for a paired test.');
  const d = d0.filter(v => Math.abs(v) > 1e-12);
  const n = d.length;
  if (n < 2) fail('There are too few non-zero differences to test.');
  const rk = ranks(d.map(Math.abs));
  const Wp = sum(rk.filter((_, i) => d[i] > 0)), Wm = sum(rk.filter((_, i) => d[i] < 0)), W = Math.min(Wp, Wm);
  const mu = (n * (n + 1)) / 4, sd = Math.sqrt((n * (n + 1) * (2 * n + 1)) / 24 - tieSum(d.map(Math.abs)) / 48);
  const z = sd > 0 ? (W - mu + 0.5) / sd : 0;
  return { name: 'Wilcoxon signed-rank', statName: 'W', stat: tidy(W), z: tidy(z), p: tidy(Math.min(1, twoSidedZ(z))), detail: [['Non-zero differences', n], ['Sum of positive ranks', tidy(Wp)], ['Sum of negative ranks', tidy(Wm)], ['Zero differences dropped', d0.length - n]] };
}

/** Kruskal-Wallis H for three or more independent groups. */
export function kruskalWallis(groups: number[][]): RankTest {
  const gs = groups.filter(g => g.length);
  if (gs.length < 2) fail('Kruskal-Wallis needs at least two groups.');
  const all = gs.flat(), N = all.length, rk = ranks(all);
  let k = 0, H = 0;
  const sums = gs.map(g => { const r = sum(rk.slice(k, k + g.length)); k += g.length; H += (r * r) / g.length; return r; });
  H = (12 / (N * (N + 1))) * H - 3 * (N + 1);
  const C = 1 - tieSum(all) / (N ** 3 - N);
  if (C > 0) H /= C;
  const df = gs.length - 1;
  return { name: 'Kruskal-Wallis', statName: 'H', stat: tidy(H), df, p: tidy(chiSquareP(H, df)), detail: gs.map((g, i) => [`Mean rank, group ${i + 1}`, tidy(sums[i] / g.length)] as [string, number]) };
}

/** Sign test for paired values: counts of pluses and minuses against a fair coin. */
export function signTest(x: number[], y: number[] | null, median0 = 0): RankTest {
  const d = (y ? x.map((v, i) => v - y[i]) : x.map(v => v - median0)).filter(v => Math.abs(v) > 1e-12);
  const n = d.length, plus = d.filter(v => v > 0).length, k = Math.min(plus, n - plus);
  if (n < 1) fail('There are no non-zero differences to test.');
  // exact binomial two-sided p
  let tail = 0, c = 1;
  for (let i = 0; i <= k; i++) { if (i) c = (c * (n - i + 1)) / i; tail += c; }
  const p = Math.min(1, 2 * tail / 2 ** n);
  return { name: 'Sign test', statName: 'Fewer signs', stat: k, p: tidy(p), detail: [['Pluses', plus], ['Minuses', n - plus], ['Non-zero differences', n]] };
}

/** Spearman's rank correlation, with a t-test of ρ = 0. */
export function spearman(x: number[], y: number[]): RankTest {
  if (x.length !== y.length) fail('The two columns need the same number of values.');
  const n = x.length;
  if (n < 3) fail('Spearman correlation needs at least three pairs.');
  const rx = ranks(x), ry = ranks(y);
  const mx = sum(rx) / n, my = sum(ry) / n;
  const num = sum(rx.map((v, i) => (v - mx) * (ry[i] - my)));
  const rho = num / Math.sqrt(sum(rx.map(v => (v - mx) ** 2)) * sum(ry.map(v => (v - my) ** 2)));
  const t = Math.abs(rho) < 1 ? rho * Math.sqrt((n - 2) / (1 - rho * rho)) : Infinity;
  return { name: 'Spearman rank correlation', statName: 'ρ', stat: tidy(rho), df: n - 2, p: tidy(Number.isFinite(t) ? tP(t, n - 2) : 0), detail: [['Pairs', n], ['t', Number.isFinite(t) ? tidy(t) : 'infinite']] };
}

/** Jarque-Bera normality test from skewness and excess kurtosis. */
export function jarqueBera(a: number[]): RankTest {
  const n = a.length;
  if (n < 8) fail('A normality check needs at least 8 values.');
  const m = sum(a) / n;
  const m2 = sum(a.map(x => (x - m) ** 2)) / n, m3 = sum(a.map(x => (x - m) ** 3)) / n, m4 = sum(a.map(x => (x - m) ** 4)) / n;
  if (!(m2 > 0)) fail('All the values are the same, so there is no spread to check.');
  const S = m3 / m2 ** 1.5, K = m4 / (m2 * m2) - 3;
  const JB = (n / 6) * (S * S + (K * K) / 4);
  return { name: 'Jarque-Bera normality', statName: 'JB', stat: tidy(JB), df: 2, p: tidy(chiSquareP(JB, 2)), detail: [['Skewness', tidy(S)], ['Excess kurtosis', tidy(K)], ['Values', n]] };
}
