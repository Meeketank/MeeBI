// Number crunching behind the statistical and flow charts: histogram bins,
// box-and-whisker five-number summaries, Pareto ordering, waterfall steps,
// 100% stacking and the squarified treemap layout. Pure functions, so the
// chart code stays about drawing.

import type { ChartSeries, SheetChartData } from './sheetChart';

/** "Nice" step for an axis or bin width: 1, 2, 2.5 or 5 times a power of ten. */
export function niceStep(raw: number): number {
  if (!(raw > 0) || !isFinite(raw)) return 1;
  const p = Math.pow(10, Math.floor(Math.log10(raw)));
  const f = raw / p;
  return (f <= 1 ? 1 : f <= 2 ? 2 : f <= 2.5 ? 2.5 : f <= 5 ? 5 : 10) * p;
}

const tidy = (n: number) => +n.toPrecision(12);
const short = (n: number) => {
  const a = Math.abs(n);
  if (a >= 1e6) return `${tidy(n / 1e6)}M`;
  if (a >= 1e4) return `${tidy(n / 1e3)}K`;
  return String(tidy(n));
};

export interface HistogramBins { edges: number[]; counts: number[]; labels: string[] }

/**
 * Group numbers into equal-width bins like Excel's histogram chart: the bin
 * count follows Sturges' rule unless given, and edges land on round numbers.
 */
export function histogram(values: (number | null)[], bins?: number, width?: number): HistogramBins {
  const xs = values.filter((v): v is number => typeof v === 'number' && isFinite(v));
  if (!xs.length) return { edges: [], counts: [], labels: [] };
  let lo = Math.min(...xs), hi = Math.max(...xs);
  if (lo === hi) return { edges: [lo, hi], counts: [xs.length], labels: [short(lo)] };
  const k = Math.max(1, Math.min(60, bins ?? Math.ceil(Math.log2(xs.length) + 1)));
  const w = width && width > 0 ? width : niceStep((hi - lo) / k);
  lo = Math.floor(lo / w) * w;
  // the largest value goes in the last bin (inclusive), like Excel
  const n = Math.max(1, Math.ceil(tidy((hi - lo) / w)));
  const edges = Array.from({ length: n + 1 }, (_, i) => tidy(lo + i * w));
  const counts = new Array(n).fill(0);
  for (const x of xs) counts[Math.min(n - 1, Math.floor(tidy((x - lo) / w)))]++;
  const labels = counts.map((_, i) => `${short(edges[i])} to ${short(edges[i + 1])}`);
  return { edges, counts, labels };
}

export interface BoxStats { min: number; q1: number; median: number; q3: number; max: number; mean: number; n: number; outliers: number[] }

/** Quartile by Excel's QUARTILE.EXC-style "exclusive median" method (the one its box chart uses by default). */
function quantile(sorted: number[], p: number): number {
  const n = sorted.length;
  if (n === 1) return sorted[0];
  const pos = (n + 1) * p - 1;
  if (pos <= 0) return sorted[0];
  if (pos >= n - 1) return sorted[n - 1];
  const i = Math.floor(pos), f = pos - i;
  return sorted[i] + (sorted[i + 1] - sorted[i]) * f;
}

/** Five-number summary with 1.5×IQR whiskers; points beyond them are outliers. */
export function boxStats(values: (number | null)[]): BoxStats | null {
  const xs = values.filter((v): v is number => typeof v === 'number' && isFinite(v)).sort((a, b) => a - b);
  if (!xs.length) return null;
  const q1 = quantile(xs, 0.25), median = quantile(xs, 0.5), q3 = quantile(xs, 0.75);
  const iqr = q3 - q1;
  const loFence = q1 - 1.5 * iqr, hiFence = q3 + 1.5 * iqr;
  const inside = xs.filter(x => x >= loFence && x <= hiFence);
  return {
    min: inside[0] ?? xs[0], max: inside[inside.length - 1] ?? xs[xs.length - 1], q1, median, q3,
    mean: xs.reduce((a, b) => a + b, 0) / xs.length, n: xs.length,
    outliers: xs.filter(x => x < loFence || x > hiFence),
  };
}

/** Pareto: biggest first, plus the running share of the total (0–100). */
export function pareto(d: SheetChartData): { categories: string[]; values: number[]; cumulative: number[] } {
  const s = d.series[0];
  if (!s) return { categories: [], values: [], cumulative: [] };
  const rows = d.categories.map((c, i) => ({ c, v: s.values[i] ?? 0 })).filter(r => r.v > 0).sort((a, b) => b.v - a.v);
  const total = rows.reduce((t, r) => t + r.v, 0) || 1;
  let run = 0;
  return { categories: rows.map(r => r.c), values: rows.map(r => r.v), cumulative: rows.map(r => { run += r.v; return tidy((run / total) * 100); }) };
}

export interface WaterfallStep { label: string; from: number; to: number; delta: number; kind: 'up' | 'down' | 'total' }

/** Waterfall: each value moves the running total; a Total bar closes it (unless the data already ends in one). */
export function waterfall(categories: string[], values: (number | null)[], addTotal = true): WaterfallStep[] {
  let run = 0;
  const out: WaterfallStep[] = categories.map((label, i) => {
    const v = values[i] ?? 0;
    // a row called "Total" / "Net" sets the bar to the running total instead of adding to it
    if (/^(grand\s+)?(total|net|balance|closing|end(ing)?)\b/i.test(label.trim()) && i === categories.length - 1) return { label, from: 0, to: run, delta: run, kind: 'total' as const };
    const step = { label, from: run, to: run + v, delta: v, kind: v >= 0 ? 'up' as const : 'down' as const };
    run += v;
    return step;
  });
  if (addTotal && out.length && out[out.length - 1].kind !== 'total') out.push({ label: 'Total', from: 0, to: run, delta: run, kind: 'total' });
  return out;
}

/** Each category's series as a share of that category's total (100% stacked charts). */
export function percentOfCategory(series: ChartSeries[]): ChartSeries[] {
  const n = Math.max(0, ...series.map(s => s.values.length));
  const totals = Array.from({ length: n }, (_, i) => series.reduce((t, s) => t + Math.abs(s.values[i] ?? 0), 0));
  return series.map(s => ({ name: s.name, values: s.values.map((v, i) => (v === null ? null : totals[i] ? tidy((Math.abs(v) / totals[i]) * 100) : 0)) }));
}

export interface TreeRect { x: number; y: number; w: number; h: number; i: number }

/** Squarified treemap layout (Bruls et al.) of positive weights inside a box. */
export function squarify(weights: number[], x: number, y: number, w: number, h: number): TreeRect[] {
  const items = weights.map((v, i) => ({ v: Math.max(0, v), i })).filter(t => t.v > 0).sort((a, b) => b.v - a.v);
  const total = items.reduce((t, a) => t + a.v, 0);
  if (!total || w <= 0 || h <= 0) return [];
  const scale = (w * h) / total;
  const out: TreeRect[] = [];
  let rest = items.map(t => ({ a: t.v * scale, i: t.i }));
  let box = { x, y, w, h };
  const worst = (row: { a: number }[], side: number) => {
    const s = row.reduce((t, r) => t + r.a, 0);
    const mx = Math.max(...row.map(r => r.a)), mn = Math.min(...row.map(r => r.a));
    return Math.max((side * side * mx) / (s * s), (s * s) / (side * side * mn));
  };
  while (rest.length) {
    const side = Math.min(box.w, box.h);
    const row = [rest[0]];
    let k = 1;
    while (k < rest.length && worst([...row, rest[k]], side) <= worst(row, side)) { row.push(rest[k]); k++; }
    rest = rest.slice(k);
    const s = row.reduce((t, r) => t + r.a, 0);
    if (box.w >= box.h) {
      const cw = s / box.h; let cy = box.y;
      for (const r of row) { const ch = r.a / cw; out.push({ x: box.x, y: cy, w: cw, h: ch, i: r.i }); cy += ch; }
      box = { x: box.x + cw, y: box.y, w: box.w - cw, h: box.h };
    } else {
      const ch = s / box.w; let cx = box.x;
      for (const r of row) { const cw = r.a / ch; out.push({ x: cx, y: box.y, w: cw, h: ch, i: r.i }); cx += cw; }
      box = { x: box.x, y: box.y + ch, w: box.w, h: box.h - ch };
    }
  }
  return out;
}

/** Total of a series (gauges and KPI cards show one number). */
export const seriesTotal = (s: ChartSeries | undefined) => (s ? s.values.reduce<number>((t, v) => t + (v ?? 0), 0) : 0);

/** A round maximum just above a value, for a gauge with no target typed in. */
export function niceMax(v: number): number {
  if (v <= 0) return 100;
  const step = niceStep(v / 4);
  return tidy(Math.ceil((v * 1.1) / step) * step);
}
