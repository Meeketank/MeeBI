// The analytics pane on charts: reference lines (constant, average, median, percentile, min,
// max), a linear trend line, a forecast with its confidence band, and k-means clusters on
// scatter charts. The numbers come from engine/vizStats; this file puts them on the chart.

import { Chart as ChartJS, type Plugin, type ChartOptions } from 'chart.js';
import type { Visual } from '../../engine/types';
import { refValue, refLabel, forecast, linearFit, seasonOfKey, autoClusters, kmeans, standardize, findAnomalies, type RefLine } from '../../engine/vizStats';

interface DrawLine { value: number; text: string; color: string; axis: 'x' | 'y' }

/** Draws dashed reference lines across the plot, with their label at the end. */
const refLinesPlugin: Plugin = {
  id: 'meebiRefLines',
  afterDatasetsDraw(chart, _args, opts: { lines?: DrawLine[] }) {
    if (!opts?.lines?.length) return;
    const { ctx, chartArea: a } = chart;
    ctx.save();
    ctx.font = '10px "Inter Variable", Inter, system-ui, sans-serif';
    ctx.lineWidth = 1.5;
    ctx.setLineDash([5, 4]);
    for (const l of opts.lines) {
      const sc = chart.scales[l.axis];
      if (!sc) continue;
      const p = sc.getPixelForValue(l.value);
      if (!Number.isFinite(p)) continue;
      ctx.strokeStyle = l.color; ctx.fillStyle = l.color;
      ctx.beginPath();
      if (l.axis === 'y') {
        if (p < a.top - 1 || p > a.bottom + 1) continue;
        ctx.moveTo(a.left, p); ctx.lineTo(a.right, p); ctx.stroke();
        ctx.textAlign = 'right'; ctx.textBaseline = 'bottom';
        ctx.fillText(l.text, a.right - 2, p - 2);
      } else {
        if (p < a.left - 1 || p > a.right + 1) continue;
        ctx.moveTo(p, a.top); ctx.lineTo(p, a.bottom); ctx.stroke();
        ctx.textAlign = 'left'; ctx.textBaseline = 'top';
        ctx.fillText(l.text, p + 3, a.top + 2);
      }
    }
    ctx.restore();
  },
};
ChartJS.register(refLinesPlugin);

/** Default colours for reference lines, in order. */
export const REF_COLORS = ['#e34948', '#4a3aa7', '#008300', '#eda100', '#0f172a'];

/**
 * Puts the visual's reference lines on a chart's options: where each sits for these values,
 * its label, and room on the axis so a line beyond the data still shows. Also hides helper
 * datasets (the forecast band) from the legend.
 */
export function applyAnalytics(opts: ChartOptions<'bar' | 'line' | 'scatter'>, v: Visual, nums: { x?: number[]; y?: number[] }, valueAxis: 'x' | 'y', fmt: (n: number) => string) {
  const lines: DrawLine[] = [];
  (v.format.refLines ?? []).forEach((l, i) => {
    const axis = v.type === 'scatter' ? l.axis ?? 'y' : valueAxis;
    const value = refValue(l as RefLine, (axis === 'x' ? nums.x : nums.y) ?? nums.y ?? nums.x ?? []);
    if (value === null) return;
    lines.push({ value, axis, color: l.color ?? REF_COLORS[i % REF_COLORS.length], text: `${refLabel(l as RefLine)} ${fmt(value)}` });
  });
  const plugins = (opts.plugins ??= {}) as Record<string, unknown>;
  plugins.meebiRefLines = { lines };
  for (const l of lines) {
    const sc = (opts.scales as Record<string, { suggestedMax?: number; suggestedMin?: number }> | undefined)?.[l.axis];
    if (!sc) continue;
    sc.suggestedMax = Math.max(sc.suggestedMax ?? -Infinity, l.value);
    if (l.value < 0) sc.suggestedMin = Math.min(sc.suggestedMin ?? Infinity, l.value);
  }
  const legend = plugins.legend as { labels?: { filter?: unknown } } | undefined;
  if (legend) legend.labels = { ...(legend.labels ?? {}), filter: (item: { datasetIndex?: number }, data: { datasets: { _noLegend?: boolean }[] }) => !data.datasets[item.datasetIndex ?? 0]?._noLegend };
}

// eslint-disable-next-line @typescript-eslint/no-explicit-any
type DS = any;

/**
 * Adds the trend line and the forecast (with its confidence band) after the last category.
 * The forecast follows the trend and repeats a seasonal pattern when the axis is months or
 * quarters and there are at least two years of data.
 */
export function addTrendAndForecast(v: Visual, ys: (number | null)[], styled: DS[], labels: string[], lastKey: string | undefined, future: (n: number) => string, colors: { line: string; muted: string }) {
  const extra = Math.max(0, Math.min(36, v.format.forecast ?? 0));
  const idx: number[] = [], vals: number[] = [];
  ys.forEach((y, i) => { if (typeof y === 'number') { idx.push(i); vals.push(y); } });
  if (vals.length < 2) return;
  const fc = extra ? forecast(ys, extra, { season: seasonOfKey(lastKey) }) : null;
  const n = ys.length, total = n + (fc ? extra : 0);
  if (fc) {
    for (let i = 0; i < extra; i++) labels.push(future(i + 1));
    styled.forEach(d => { d.data = [...d.data, ...Array(extra).fill(null)]; });
  }
  const round = (x: number) => Math.round(x * 100) / 100;
  const dashed = { type: 'line' as const, _fmtIndex: 0, pointRadius: 0, tension: 0, _noLabels: true, borderWidth: 2 };
  if (v.format.trend) {
    const fit = linearFit(idx, vals)!;
    styled.push({ ...dashed, label: 'Trend', data: Array.from({ length: total }, (_, i) => round(fit.intercept + fit.slope * i)), borderColor: colors.muted, backgroundColor: colors.muted, borderDash: [6, 4], fill: false });
  }
  if (fc) {
    const lastI = idx[idx.length - 1], lastY = vals[vals.length - 1];
    const at = (pick: (p: { y: number; lo: number; hi: number }) => number) => Array.from({ length: total }, (_, i) => (i === lastI ? lastY : i >= n ? round(pick(fc.future[i - n])) : null));
    styled.push({ ...dashed, label: 'Forecast', data: at(p => p.y), borderColor: colors.line, backgroundColor: colors.line, borderDash: [3, 3], fill: false, _method: fc.method });
    if (v.format.band !== false) {
      styled.push({ ...dashed, label: 'Forecast high (95%)', data: at(p => p.hi), borderWidth: 0, borderColor: 'transparent', backgroundColor: colors.line + '26', fill: '+1', _noLegend: true });
      styled.push({ ...dashed, label: 'Forecast low (95%)', data: at(p => p.lo), borderWidth: 0, borderColor: 'transparent', backgroundColor: 'transparent', fill: false, _noLegend: true });
    }
  }
}

/** Cluster number of each scatter point, or null when clustering is off. */
export function clusterLabels(v: Visual, pts: { x: number; y: number }[]): number[] | null {
  const c = v.format.clusters;
  if (!c || pts.length < 3) return null;
  const xy = pts.map(p => [p.x, p.y]);
  return (c === 'auto' ? autoClusters(xy) : kmeans(standardize(xy), Math.max(2, Math.min(10, c)))).labels;
}

/**
 * "Find anomalies": the expected range shaded, and the points outside it marked in red. Returns a
 * line for each anomaly, for the note under the chart.
 */
export function addAnomalies(v: Visual, ys: (number | null)[], styled: DS[], labels: string[], lastKey: string | undefined, fmt: (n: number) => string, color: string): string[] {
  if (!v.format.anomalies) return [];
  const a = findAnomalies(ys, { sensitivity: v.format.anomalies.sensitivity, season: seasonOfKey(lastKey) });
  const pad = (xs: (number | null)[]) => [...xs, ...Array(Math.max(0, labels.length - xs.length)).fill(null)];
  const base = { type: 'line' as const, _fmtIndex: 0, pointRadius: 0, tension: 0.25, _noLabels: true, borderWidth: 0, _noLegend: true };
  styled.push({ ...base, label: 'Expected high', data: pad(a.hi), borderColor: 'transparent', backgroundColor: color + '1f', fill: '+1' });
  styled.push({ ...base, label: 'Expected low', data: pad(a.lo), borderColor: 'transparent', backgroundColor: 'transparent', fill: false });
  styled.push({ type: 'line', label: 'Anomalies', data: pad(ys.map((y, i) => (a.at.includes(i) ? y : null))), showLine: false, pointRadius: 6, pointHoverRadius: 8, pointStyle: 'circle', borderColor: '#dc2626', backgroundColor: '#dc2626', _noLabels: true, _fmtIndex: 0 });
  return a.at.slice(0, 5).map(i => `${labels[i]}: ${fmt(ys[i] as number)}, expected ${fmt(a.lo[i]!)} to ${fmt(a.hi[i]!)}`);
}
