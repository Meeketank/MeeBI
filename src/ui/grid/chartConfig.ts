// Every sheet chart type (Excel's Insert Chart gallery plus the Power BI
// visuals that make sense on a sheet) and the Chart.js configuration that
// draws each one. Charts Chart.js has no controller for (treemap, heat map,
// box and whisker, gauge and KPI card) are drawn by small canvas plugins, so
// they look the same on screen and in the picture saved into .xlsx files.

import {
  Chart as ChartJS, BarController, LineController, DoughnutController, ScatterController, BubbleController, RadarController, PolarAreaController,
  CategoryScale, LinearScale, RadialLinearScale, BarElement, LineElement, PointElement, ArcElement, Tooltip, Legend, Filler, Title,
  type ChartConfiguration, type ChartType, type Plugin,
} from 'chart.js';
import type { SheetChart, SheetChartType } from '../../engine/types';
import type { SheetChartData } from '../../engine/sheetChart';
import { formatValue } from '../../engine/format';
import { percentOfCategory, pareto, waterfall, squarify, seriesTotal, niceMax, type BoxStats } from '../../engine/chartMath';
import { PALETTE } from '../report/visualData';

export type ChartFamily = 'Column' | 'Bar' | 'Line' | 'Area' | 'Pie' | 'Hierarchy' | 'Statistic' | 'Scatter' | 'Waterfall' | 'Radar' | 'Combo' | 'Cards';

export interface ChartKind { type: SheetChartType; label: string; family: ChartFamily; hint: string }

export const CHART_FAMILIES: { family: ChartFamily; label: string }[] = [
  { family: 'Column', label: 'Column' }, { family: 'Bar', label: 'Bar' }, { family: 'Line', label: 'Line' }, { family: 'Area', label: 'Area' },
  { family: 'Pie', label: 'Pie & doughnut' }, { family: 'Hierarchy', label: 'Hierarchy' }, { family: 'Statistic', label: 'Statistical' },
  { family: 'Scatter', label: 'Scatter & bubble' }, { family: 'Waterfall', label: 'Waterfall, funnel & stock' }, { family: 'Radar', label: 'Radar' },
  { family: 'Combo', label: 'Combo' }, { family: 'Cards', label: 'Cards, gauges & heat map' },
];

export const CHART_TYPES: ChartKind[] = [
  { type: 'column', label: 'Clustered column', family: 'Column', hint: 'Compare values across categories' },
  { type: 'stackedColumn', label: 'Stacked column', family: 'Column', hint: 'Show parts of each total' },
  { type: 'percentColumn', label: '100% stacked column', family: 'Column', hint: 'Compare the share each part has in every category' },
  { type: 'bar', label: 'Clustered bar', family: 'Bar', hint: 'Best when labels are long' },
  { type: 'stackedBar', label: 'Stacked bar', family: 'Bar', hint: 'Parts of each total, sideways' },
  { type: 'percentBar', label: '100% stacked bar', family: 'Bar', hint: 'Shares of each total, sideways' },
  { type: 'line', label: 'Line', family: 'Line', hint: 'Trends over time or ordered categories' },
  { type: 'lineMarkers', label: 'Line with markers', family: 'Line', hint: 'A line with every point marked' },
  { type: 'smoothLine', label: 'Smooth line', family: 'Line', hint: 'A curved line through the points' },
  { type: 'stepLine', label: 'Step line', family: 'Line', hint: 'Values that change in steps (prices, stock levels)' },
  { type: 'stackedLine', label: 'Stacked line', family: 'Line', hint: 'Lines that add up' },
  { type: 'area', label: 'Area', family: 'Area', hint: 'A trend with the area under it filled' },
  { type: 'stackedArea', label: 'Stacked area', family: 'Area', hint: 'How parts add up to a total over time' },
  { type: 'percentArea', label: '100% stacked area', family: 'Area', hint: 'How the share of each part changes over time' },
  { type: 'pie', label: 'Pie', family: 'Pie', hint: 'Shares of one total (few slices)' },
  { type: 'donut', label: 'Doughnut', family: 'Pie', hint: 'A pie with a hole' },
  { type: 'halfDonut', label: 'Half doughnut', family: 'Pie', hint: 'A semicircle of shares' },
  { type: 'polarArea', label: 'Polar area (rose)', family: 'Pie', hint: 'Slices of equal angle sized by value' },
  { type: 'treemap', label: 'Treemap', family: 'Hierarchy', hint: 'Rectangles sized by value; split by a second column for groups inside groups' },
  { type: 'sunburst', label: 'Sunburst', family: 'Hierarchy', hint: 'Rings: groups inside, sub-groups outside' },
  { type: 'histogram', label: 'Histogram', family: 'Statistic', hint: 'How numbers are spread, grouped into ranges' },
  { type: 'pareto', label: 'Pareto', family: 'Statistic', hint: 'Biggest first, with the running % of the total' },
  { type: 'boxWhisker', label: 'Box and whisker', family: 'Statistic', hint: 'Median, quartiles and outliers of numbers (by group)' },
  { type: 'scatter', label: 'Scatter', family: 'Scatter', hint: 'First value is X, the next is Y' },
  { type: 'scatterLines', label: 'Scatter with lines', family: 'Scatter', hint: 'XY points joined in X order' },
  { type: 'bubble', label: 'Bubble', family: 'Scatter', hint: 'X, Y and a third value as the bubble size' },
  { type: 'waterfall', label: 'Waterfall', family: 'Waterfall', hint: 'How ups and downs build to a total' },
  { type: 'funnel', label: 'Funnel', family: 'Waterfall', hint: 'Values falling through stages' },
  { type: 'stock', label: 'Stock (high-low-close)', family: 'Waterfall', hint: 'Columns High, Low, Close (or Open, High, Low, Close)' },
  { type: 'radar', label: 'Radar', family: 'Radar', hint: 'Compare several values on spokes' },
  { type: 'filledRadar', label: 'Filled radar', family: 'Radar', hint: 'Radar with filled shapes' },
  { type: 'combo', label: 'Column and line', family: 'Combo', hint: 'First value as columns, the rest as lines' },
  { type: 'comboArea', label: 'Column and area', family: 'Combo', hint: 'First value as columns, the rest as areas' },
  { type: 'kpi', label: 'Card (KPI)', family: 'Cards', hint: 'One big number with a small trend' },
  { type: 'gauge', label: 'Gauge', family: 'Cards', hint: 'One number against a maximum or target' },
  { type: 'heatmap', label: 'Heat map', family: 'Cards', hint: 'A grid coloured by value (X axis by a split column)' },
];

export const CHART_LABEL = Object.fromEntries(CHART_TYPES.map(k => [k.type, k.label])) as Record<SheetChartType, string>;

export const CHART_PALETTES: { name: string; colors: string[] }[] = [
  { name: 'MeeBI', colors: PALETTE },
  { name: 'Office', colors: ['#4472c4', '#ed7d31', '#a5a5a5', '#ffc000', '#5b9bd5', '#70ad47', '#264478', '#9e480e'] },
  { name: 'Power BI', colors: ['#118dff', '#12239e', '#e66c37', '#6b007b', '#e044a7', '#744ec2', '#d9b300', '#d64550'] },
  { name: 'Blues', colors: ['#0b3c7d', '#1f5aa6', '#3a7bd5', '#6aa3e8', '#9cc3f2', '#c9defa', '#14325c', '#5a86c5'] },
  { name: 'Greens', colors: ['#0b5d3b', '#178a57', '#2fb47c', '#6fd1a3', '#a8e6c8', '#d4f4e4', '#06402a', '#4fa37f'] },
  { name: 'Warm', colors: ['#b91c1c', '#ea580c', '#f59e0b', '#facc15', '#f472b6', '#9f1239', '#c2410c', '#a16207'] },
  { name: 'Grey', colors: ['#1f2937', '#4b5563', '#6b7280', '#9ca3af', '#d1d5db', '#374151', '#111827', '#e5e7eb'] },
];

/** Pie-like charts: one value per category, no split into series. */
export const ONE_VALUE = new Set<SheetChartType>(['pie', 'donut', 'halfDonut', 'polarArea', 'funnel', 'waterfall', 'pareto', 'gauge', 'kpi']);
/** Charts whose split column makes groups inside groups rather than a legend. */
export const NESTED = new Set<SheetChartType>(['treemap', 'sunburst', 'heatmap']);
/** Charts drawn from raw numbers, not totals per category. */
export const DISTRIBUTION = new Set<SheetChartType>(['histogram', 'boxWhisker']);
const ROUND = new Set<SheetChartType>(['pie', 'donut', 'halfDonut', 'polarArea', 'sunburst']);
const CUSTOM = new Set<SheetChartType>(['treemap', 'heatmap', 'kpi']);

export const alpha = (hex: string, a: number) => hex + Math.round(a * 255).toString(16).padStart(2, '0');
export const compact = (v: number) => formatValue(v, Math.abs(v) >= 1e6 ? '#,##0.0,,"M"' : Math.abs(v) >= 1e4 ? '#,##0.0,"K"' : '#,##0.##').text;
const FONT = '"Inter Variable", Inter, system-ui, sans-serif';
const INK = '#0f172a', MUTED = '#64748b';

/** Lighter or darker version of a colour (t > 0 towards white, t < 0 towards black). */
export function shade(hex: string, t: number): string {
  const c = [1, 3, 5].map(i => parseInt(hex.slice(i, i + 2), 16));
  const to = t > 0 ? 255 : 0, k = Math.abs(t);
  return '#' + c.map(x => Math.round(x + (to - x) * k).toString(16).padStart(2, '0')).join('');
}

/** Black or white, whichever reads better on a fill. */
function inkOn(hex: string): string {
  const [r, g, b] = [1, 3, 5].map(i => parseInt(hex.slice(i, i + 2), 16) / 255);
  return 0.2126 * r + 0.7152 * g + 0.0722 * b > 0.6 ? INK : '#ffffff';
}

function linearTrend(values: (number | null)[]): (number | null)[] {
  const pts = values.map((v, i) => [i, v] as const).filter((p): p is readonly [number, number] => p[1] !== null);
  if (pts.length < 2) return values.map(() => null);
  const n = pts.length, sx = pts.reduce((a, p) => a + p[0], 0), sy = pts.reduce((a, p) => a + p[1], 0);
  const sxy = pts.reduce((a, p) => a + p[0] * p[1], 0), sxx = pts.reduce((a, p) => a + p[0] * p[0], 0);
  const b = (n * sxy - sx * sy) / (n * sxx - sx * sx || 1), a = (sy - b * sx) / n;
  return values.map((_, i) => a + b * i);
}

function fitText(ctx: CanvasRenderingContext2D, text: string, max: number): string {
  if (ctx.measureText(text).width <= max) return text;
  let t = text;
  while (t.length > 1 && ctx.measureText(t + '…').width > max) t = t.slice(0, -1);
  return t.length > 1 ? t + '…' : '';
}

// ── canvas plugins for the charts Chart.js has no controller for ──────────

interface TreeOpts { enabled?: boolean; nodes?: { label: string; value: number; color: string; children?: { label: string; value: number; color: string }[] }[]; labels?: boolean }
const treemapPlugin: Plugin = {
  id: 'meebiTreemap',
  afterDraw(chart, _a, o: TreeOpts) {
    if (!o?.enabled || !o.nodes) return;
    const { ctx, chartArea: a } = chart;
    ctx.save();
    const parents = squarify(o.nodes.map(n => n.value), a.left, a.top, a.right - a.left, a.bottom - a.top);
    for (const p of parents) {
      const node = o.nodes[p.i];
      const kids = node.children?.length ? node.children : null;
      if (kids) {
        const head = p.h > 44 && p.w > 50 ? 16 : 0;
        for (const k of squarify(kids.map(c => c.value), p.x, p.y + head, p.w, p.h - head)) {
          const c = kids[k.i];
          ctx.fillStyle = c.color; ctx.fillRect(k.x, k.y, k.w, k.h);
          ctx.strokeStyle = '#ffffff'; ctx.lineWidth = 1; ctx.strokeRect(k.x, k.y, k.w, k.h);
          if (k.w > 36 && k.h > 18) {
            ctx.fillStyle = inkOn(c.color); ctx.font = `10px ${FONT}`; ctx.textAlign = 'left'; ctx.textBaseline = 'top';
            ctx.fillText(fitText(ctx, c.label, k.w - 8), k.x + 4, k.y + 3);
            if (o.labels && k.h > 30) ctx.fillText(fitText(ctx, compact(c.value), k.w - 8), k.x + 4, k.y + 15);
          }
        }
        ctx.fillStyle = node.color; ctx.fillRect(p.x, p.y, p.w, head);
        if (head) { ctx.fillStyle = inkOn(node.color); ctx.font = `bold 11px ${FONT}`; ctx.textAlign = 'left'; ctx.textBaseline = 'top'; ctx.fillText(fitText(ctx, `${node.label} (${compact(node.value)})`, p.w - 8), p.x + 4, p.y + 2); }
        ctx.strokeStyle = '#ffffff'; ctx.lineWidth = 3; ctx.strokeRect(p.x, p.y, p.w, p.h);
      } else {
        ctx.fillStyle = node.color; ctx.fillRect(p.x, p.y, p.w, p.h);
        ctx.strokeStyle = '#ffffff'; ctx.lineWidth = 2; ctx.strokeRect(p.x, p.y, p.w, p.h);
        if (p.w > 36 && p.h > 18) {
          ctx.fillStyle = inkOn(node.color); ctx.font = `bold 11px ${FONT}`; ctx.textAlign = 'left'; ctx.textBaseline = 'top';
          ctx.fillText(fitText(ctx, node.label, p.w - 10), p.x + 5, p.y + 4);
          if (o.labels !== false && p.h > 34) { ctx.font = `11px ${FONT}`; ctx.fillText(fitText(ctx, compact(node.value), p.w - 10), p.x + 5, p.y + 19); }
        }
      }
    }
    ctx.restore();
  },
};

interface HeatOpts { enabled?: boolean; rows?: string[]; cols?: string[]; values?: (number | null)[][]; color?: string; labels?: boolean }
const heatmapPlugin: Plugin = {
  id: 'meebiHeatmap',
  afterDraw(chart, _a, o: HeatOpts) {
    if (!o?.enabled || !o.rows || !o.cols || !o.values) return;
    const { ctx, chartArea: a } = chart;
    ctx.save();
    ctx.font = `11px ${FONT}`;
    const rowW = Math.min(140, Math.max(40, ...o.rows.map(r => ctx.measureText(r).width + 10)));
    const headH = 18;
    const x0 = a.left + rowW, y0 = a.top + headH;
    const cw = (a.right - x0) / Math.max(1, o.cols.length), rh = (a.bottom - y0) / Math.max(1, o.rows.length);
    const all = o.values.flat().filter((v): v is number => typeof v === 'number');
    const lo = all.length ? Math.min(...all) : 0, hi = all.length ? Math.max(...all) : 1;
    const base = o.color ?? '#2a78d6';
    ctx.textBaseline = 'middle';
    o.cols.forEach((c, j) => { ctx.fillStyle = MUTED; ctx.textAlign = 'center'; ctx.fillText(fitText(ctx, c, cw - 4), x0 + cw * (j + 0.5), a.top + headH / 2); });
    o.rows.forEach((r, i) => {
      ctx.fillStyle = MUTED; ctx.textAlign = 'right'; ctx.fillText(fitText(ctx, r, rowW - 8), x0 - 6, y0 + rh * (i + 0.5));
      o.cols!.forEach((_, j) => {
        const v = o.values![i]?.[j];
        const t = typeof v === 'number' ? (hi === lo ? 0.6 : (v - lo) / (hi - lo)) : -1;
        const fill = t < 0 ? '#f8fafc' : shade(base, 0.9 - t * 0.9);
        ctx.fillStyle = fill; ctx.fillRect(x0 + cw * j, y0 + rh * i, cw, rh);
        ctx.strokeStyle = '#ffffff'; ctx.lineWidth = 1; ctx.strokeRect(x0 + cw * j, y0 + rh * i, cw, rh);
        if (o.labels !== false && typeof v === 'number' && cw > 26 && rh > 12) { ctx.fillStyle = inkOn(fill); ctx.textAlign = 'center'; ctx.fillText(fitText(ctx, compact(v), cw - 4), x0 + cw * (j + 0.5), y0 + rh * (i + 0.5)); }
      });
    });
    ctx.restore();
  },
};

interface BoxOpts { enabled?: boolean; boxes?: (BoxStats | null)[]; color?: string }
const boxPlugin: Plugin = {
  id: 'meebiBox',
  afterDatasetsDraw(chart, _a, o: BoxOpts) {
    if (!o?.enabled || !o.boxes) return;
    const meta = chart.getDatasetMeta(0);
    const y = chart.scales.y;
    if (!meta || !y) return;
    const { ctx } = chart;
    ctx.save();
    o.boxes.forEach((b, i) => {
      const el = meta.data[i] as unknown as { x: number; width: number } | undefined;
      if (!b || !el) return;
      const half = el.width / 2, cx = el.x;
      const py = (v: number) => y.getPixelForValue(v);
      ctx.strokeStyle = '#334155'; ctx.lineWidth = 1.25;
      // whiskers
      ctx.beginPath();
      ctx.moveTo(cx, py(b.q3)); ctx.lineTo(cx, py(b.max)); ctx.moveTo(cx - half / 2, py(b.max)); ctx.lineTo(cx + half / 2, py(b.max));
      ctx.moveTo(cx, py(b.q1)); ctx.lineTo(cx, py(b.min)); ctx.moveTo(cx - half / 2, py(b.min)); ctx.lineTo(cx + half / 2, py(b.min));
      ctx.stroke();
      // median
      ctx.lineWidth = 2; ctx.beginPath(); ctx.moveTo(cx - half, py(b.median)); ctx.lineTo(cx + half, py(b.median)); ctx.stroke();
      // mean: an x
      const my = py(b.mean), s = 4;
      ctx.lineWidth = 1.5; ctx.beginPath(); ctx.moveTo(cx - s, my - s); ctx.lineTo(cx + s, my + s); ctx.moveTo(cx + s, my - s); ctx.lineTo(cx - s, my + s); ctx.stroke();
      // outliers
      ctx.fillStyle = '#ffffff';
      for (const v of b.outliers.slice(0, 200)) { ctx.beginPath(); ctx.arc(cx, py(v), 3, 0, Math.PI * 2); ctx.fill(); ctx.stroke(); }
    });
    ctx.restore();
  },
};

interface CenterOpts { enabled?: boolean; kind?: 'gauge' | 'kpi'; value?: number; label?: string; min?: number; max?: number; target?: number; spark?: (number | null)[]; color?: string }
const centerPlugin: Plugin = {
  id: 'meebiCenter',
  afterDraw(chart, _a, o: CenterOpts) {
    if (!o?.enabled || o.value === undefined) return;
    const { ctx, chartArea: a } = chart;
    const w = a.right - a.left, h = a.bottom - a.top;
    ctx.save();
    ctx.textAlign = 'center';
    if (o.kind === 'gauge') {
      const arc = chart.getDatasetMeta(0).data[0] as unknown as { x: number; y: number; outerRadius: number; innerRadius: number } | undefined;
      if (!arc) { ctx.restore(); return; }
      const big = Math.max(14, Math.min(40, arc.outerRadius * 0.38));
      ctx.fillStyle = INK; ctx.font = `600 ${big}px ${FONT}`; ctx.textBaseline = 'bottom';
      ctx.fillText(compact(o.value), arc.x, arc.y - 2);
      ctx.fillStyle = MUTED; ctx.font = `11px ${FONT}`; ctx.textBaseline = 'top';
      ctx.fillText(compact(o.min ?? 0), arc.x - (arc.outerRadius + arc.innerRadius) / 2, arc.y + 4);
      ctx.fillText(compact(o.max ?? 0), arc.x + (arc.outerRadius + arc.innerRadius) / 2, arc.y + 4);
      if (o.label) ctx.fillText(fitText(ctx, o.label, w - 10), arc.x, arc.y + 18);
      if (o.target !== undefined && o.max) {
        const t = Math.max(0, Math.min(1, (o.target - (o.min ?? 0)) / (o.max - (o.min ?? 0))));
        const ang = Math.PI + t * Math.PI;
        ctx.strokeStyle = INK; ctx.lineWidth = 3; ctx.beginPath();
        ctx.moveTo(arc.x + Math.cos(ang) * (arc.innerRadius - 4), arc.y + Math.sin(ang) * (arc.innerRadius - 4));
        ctx.lineTo(arc.x + Math.cos(ang) * (arc.outerRadius + 4), arc.y + Math.sin(ang) * (arc.outerRadius + 4));
        ctx.stroke();
      }
    } else {
      const big = Math.max(18, Math.min(56, h * 0.32, w / 5));
      const spark = (o.spark ?? []).filter((v): v is number => typeof v === 'number');
      const midY = a.top + h * (spark.length > 1 ? 0.36 : 0.5);
      ctx.fillStyle = INK; ctx.font = `600 ${big}px ${FONT}`; ctx.textBaseline = 'middle';
      ctx.fillText(compact(o.value), a.left + w / 2, midY);
      ctx.fillStyle = MUTED; ctx.font = `12px ${FONT}`; ctx.textBaseline = 'top';
      if (o.label) ctx.fillText(fitText(ctx, o.label, w - 10), a.left + w / 2, midY + big / 2 + 4);
      if (spark.length > 1) {
        const sx = a.left + w * 0.15, sw = w * 0.7, sy = a.top + h * 0.72, sh = Math.min(h * 0.22, 40);
        const lo = Math.min(...spark), hi = Math.max(...spark);
        ctx.strokeStyle = o.color ?? '#2a78d6'; ctx.lineWidth = 2; ctx.beginPath();
        spark.forEach((v, i) => { const x = sx + (sw * i) / (spark.length - 1), yy = sy + sh - (hi === lo ? sh / 2 : ((v - lo) / (hi - lo)) * sh); if (i) ctx.lineTo(x, yy); else ctx.moveTo(x, yy); });
        ctx.stroke();
      }
    }
    ctx.restore();
  },
};

interface ArcNameOpts { enabled?: boolean }
/** Names on sunburst rings (slices big enough to hold them). */
const arcNamesPlugin: Plugin = {
  id: 'meebiArcNames',
  afterDatasetsDraw(chart, _a, o: ArcNameOpts) {
    if (!o?.enabled) return;
    const { ctx } = chart;
    ctx.save();
    ctx.font = `10px ${FONT}`; ctx.textAlign = 'center'; ctx.textBaseline = 'middle';
    chart.data.datasets.forEach((ds, di) => {
      const names = (ds as { _labels?: string[] })._labels;
      const colors = ds.backgroundColor as string[];
      if (!names) return;
      chart.getDatasetMeta(di).data.forEach((el, i) => {
        const arc = el as unknown as { startAngle: number; endAngle: number; innerRadius: number; outerRadius: number };
        const span = arc.endAngle - arc.startAngle, mid = (arc.innerRadius + arc.outerRadius) / 2;
        if (span * mid < 34 || arc.outerRadius - arc.innerRadius < 14) return;
        const p = el.tooltipPosition(true);
        ctx.fillStyle = inkOn(colors?.[i] ?? '#2a78d6');
        ctx.fillText(fitText(ctx, names[i], Math.min(span * mid - 6, 90)), p.x ?? 0, p.y ?? 0);
      });
    });
    ctx.restore();
  },
};

ChartJS.register(
  BarController, LineController, DoughnutController, ScatterController, BubbleController, RadarController, PolarAreaController,
  CategoryScale, LinearScale, RadialLinearScale, BarElement, LineElement, PointElement, ArcElement, Tooltip, Legend, Filler, Title,
  treemapPlugin, heatmapPlugin, boxPlugin, centerPlugin, arcNamesPlugin,
);

// ── configuration ─────────────────────────────────────────────────────────

/** Chart.js configuration for a sheet chart (used on screen and for xlsx export images). */
export function chartConfig(ch: SheetChart, d: SheetChartData, forExport = false): ChartConfiguration {
  const t = ch.type;
  const pal = (CHART_PALETTES[ch.palette ?? 0] ?? CHART_PALETTES[0]).colors;
  const color = (i: number) => ch.colors?.[i] || pal[i % pal.length];
  const horizontal = t === 'bar' || t === 'stackedBar' || t === 'percentBar' || t === 'funnel';
  const percent = t === 'percentColumn' || t === 'percentBar' || t === 'percentArea';
  const stacked = percent || t === 'stackedColumn' || t === 'stackedBar' || t === 'stackedLine' || t === 'stackedArea';
  const round = ROUND.has(t) || t === 'gauge';
  const many = d.series.length > 1;
  const legendPos = ch.legend ?? (t === 'pie' || t === 'donut' || t === 'halfDonut' || t === 'polarArea' ? 'right' : many && !NESTED.has(t) && t !== 'stock' && t !== 'bubble' && t !== 'scatter' && t !== 'scatterLines' ? 'bottom' : 'none');
  const fmt = percent ? (v: number) => `${Math.round(v)}%` : compact;
  let type: ChartType = 'bar';
  let labels: string[] | undefined = d.categories;
  let datasets: ChartConfiguration['data']['datasets'] = [];
  const plugins: Record<string, unknown> = {};
  let scales: Record<string, unknown> | undefined;
  let extra: Record<string, unknown> = {};
  let tooltip: Record<string, unknown> = {};

  const valueAxis = (opts: Record<string, unknown> = {}) => ({
    stacked, beginAtZero: true, ...(ch.dataLabels ? { grace: '8%' } : {}), ...(percent ? { max: 100 } : {}),
    grid: { display: !ch.noGridlines, color: '#eef1f5' }, border: { display: false },
    ticks: { color: MUTED, font: { size: 11 }, callback: (v: string | number) => (percent ? `${v}%` : compact(+v)) },
    title: { display: !!ch.yTitle, text: ch.yTitle ?? '', color: MUTED, font: { size: 11, weight: 'bold' } }, ...opts,
  });
  const catAxis = (opts: Record<string, unknown> = {}) => ({
    stacked, grid: { display: false }, border: { display: false },
    ticks: { color: MUTED, font: { size: 11 }, autoSkip: true, maxRotation: 45, callback: function (this: { getLabelForValue(n: number): string }, v: string | number) { const s = String(this.getLabelForValue(Number(v)) ?? ''); return s.length > 24 ? s.slice(0, 23) + '…' : s; } },
    title: { display: !!ch.xTitle, text: ch.xTitle ?? '', color: MUTED, font: { size: 11, weight: 'bold' } }, ...opts,
  });
  const xyScales = () => horizontal ? { x: valueAxis(), y: catAxis() } : { x: catAxis(), y: valueAxis() };

  switch (t) {
    case 'pie': case 'donut': case 'halfDonut': {
      type = 'doughnut';
      const s = d.series[0] ?? { name: '', values: [] };
      datasets = [{ label: s.name, data: s.values.map(v => Math.max(0, v ?? 0)), backgroundColor: d.categories.map((_, i) => color(i)), borderColor: '#fff', borderWidth: 2 }];
      extra = { cutout: t === 'pie' ? 0 : '55%', ...(t === 'halfDonut' ? { rotation: -90, circumference: 180 } : {}) };
      break;
    }
    case 'polarArea': {
      type = 'polarArea';
      const s = d.series[0] ?? { name: '', values: [] };
      datasets = [{ label: s.name, data: s.values.map(v => Math.max(0, v ?? 0)), backgroundColor: d.categories.map((_, i) => alpha(color(i), 0.75)), borderColor: '#fff', borderWidth: 1 }];
      scales = { r: { grid: { color: '#eef1f5', display: !ch.noGridlines }, ticks: { display: false }, beginAtZero: true } };
      break;
    }
    case 'sunburst': {
      type = 'doughnut';
      const totals = d.categories.map((_, i) => d.series.reduce((sum, s) => sum + Math.max(0, s.values[i] ?? 0), 0));
      const inner = { data: totals, backgroundColor: d.categories.map((_, i) => color(i)), _labels: d.categories, borderColor: '#fff', borderWidth: 2, label: 'Groups' };
      if (many) {
        const vals: number[] = [], cols: string[] = [], names: string[] = [];
        d.categories.forEach((c, i) => d.series.forEach((s, j) => { vals.push(Math.max(0, s.values[i] ?? 0)); cols.push(shade(color(i), 0.25 + (0.5 * j) / Math.max(1, d.series.length))); names.push(s.name); }));
        datasets = [{ data: vals, backgroundColor: cols, _labels: names, borderColor: '#fff', borderWidth: 1, label: 'Sub-groups' } as never, inner as never];
      } else datasets = [inner as never];
      labels = undefined;
      extra = { cutout: '22%' };
      plugins.meebiArcNames = { enabled: true };
      tooltip = { callbacks: { label: (c: { dataset: { _labels?: string[] }; dataIndex: number; parsed: number }) => `${c.dataset._labels?.[c.dataIndex] ?? ''}: ${compact(c.parsed)}`, title: () => '' } };
      break;
    }
    case 'radar': case 'filledRadar': {
      type = 'radar';
      datasets = d.series.map((s, i) => ({ label: s.name, data: s.values, borderColor: color(i), backgroundColor: alpha(color(i), t === 'filledRadar' ? 0.3 : 0.05), fill: t === 'filledRadar', pointRadius: 2.5, borderWidth: 2 }));
      scales = { r: { beginAtZero: true, grid: { color: '#e2e8f0', display: !ch.noGridlines }, angleLines: { color: '#e2e8f0' }, pointLabels: { color: MUTED, font: { size: 11 } }, ticks: { display: false } } };
      break;
    }
    case 'scatter': case 'scatterLines': case 'bubble': {
      type = t === 'bubble' ? 'bubble' : 'scatter';
      const xs = d.series[0]?.values ?? [];
      const hasX = d.series.length > 1;
      if (t === 'bubble') {
        const ys = (hasX ? d.series[1] : d.series[0])?.values ?? [];
        const sz = d.series[2]?.values ?? [];
        const big = Math.max(1, ...sz.map(v => Math.abs(v ?? 0)));
        datasets = [{
          label: d.series[2] ? `${d.series[1]?.name} by ${d.series[0]?.name}, sized by ${d.series[2].name}` : d.series[0]?.name ?? '',
          data: ys.map((y, j) => ({ x: hasX ? xs[j] ?? 0 : j + 1, y: y ?? NaN, r: sz.length ? 4 + 22 * Math.sqrt(Math.abs(sz[j] ?? 0) / big) : 8, _label: d.categories[j] })),
          backgroundColor: d.categories.map((_, j) => alpha(color(j), 0.6)), borderColor: d.categories.map((_, j) => color(j)), borderWidth: 1,
        } as never];
      } else {
        datasets = (hasX ? d.series.slice(1) : d.series).map((s, i) => {
          const pts = s.values.map((y, j) => ({ x: hasX ? xs[j] ?? 0 : j + 1, y: y ?? NaN, _label: d.categories[j] }));
          if (t === 'scatterLines') pts.sort((a, b) => a.x - b.x);
          return { label: s.name, data: pts, backgroundColor: color(i), borderColor: color(i), pointRadius: 4, showLine: t === 'scatterLines', borderWidth: 2 } as never;
        });
      }
      labels = undefined;
      scales = { x: { ...valueAxis({ stacked: false, beginAtZero: false }), title: { display: !!(ch.xTitle ?? (hasX ? d.series[0]?.name : '')), text: ch.xTitle ?? (hasX ? d.series[0]?.name : ''), color: MUTED, font: { size: 11, weight: 'bold' } } }, y: valueAxis({ stacked: false, beginAtZero: false }) };
      tooltip = { callbacks: { label: (c: { raw: { x: number; y: number; r?: number; _label?: string } }) => `${c.raw._label ? c.raw._label + ': ' : ''}(${compact(c.raw.x)}, ${compact(c.raw.y)})` } };
      break;
    }
    case 'waterfall': {
      const steps = waterfall(d.categories, d.series[0]?.values ?? []);
      labels = steps.map(s => s.label);
      const up = '#1baf7a', down = '#e34948', tot = color(0);
      datasets = [{
        label: d.series[0]?.name ?? 'Value', data: steps.map(s => [Math.min(s.from, s.to), Math.max(s.from, s.to)]),
        backgroundColor: steps.map(s => (s.kind === 'total' ? tot : s.kind === 'up' ? up : down)), borderRadius: 2, maxBarThickness: 56, _labelValues: steps.map(s => s.delta),
      } as never];
      scales = { x: catAxis({ stacked: false }), y: valueAxis({ stacked: false }) };
      tooltip = { callbacks: { label: (c: { dataIndex: number }) => { const s = steps[c.dataIndex]; return s.kind === 'total' ? `Total: ${compact(s.to)}` : `${s.delta >= 0 ? '+' : ''}${compact(s.delta)} (now ${compact(s.to)})`; } } };
      break;
    }
    case 'funnel': {
      const s = d.series[0] ?? { name: '', values: [] };
      const first = s.values.find(v => v !== null && v > 0) ?? 1;
      datasets = [{ label: s.name, data: s.values.map(v => [-(Math.max(0, v ?? 0)) / 2, Math.max(0, v ?? 0) / 2]), backgroundColor: s.values.map((_, i) => color(ch.palette ? i : 0)), borderRadius: 2, barPercentage: 0.9, categoryPercentage: 1, _labelValues: s.values.map(v => v ?? 0) } as never];
      scales = { x: { display: false, stacked: false }, y: catAxis({ stacked: false }) };
      tooltip = { callbacks: { label: (c: { dataIndex: number }) => { const v = s.values[c.dataIndex] ?? 0; return `${compact(v)} (${Math.round((v / first) * 100)}% of the first stage)`; } } };
      break;
    }
    case 'histogram': {
      const s = d.series[0] ?? { name: 'Count', values: [] };
      datasets = [{ label: s.name, data: s.values, backgroundColor: color(0), borderColor: '#ffffff', borderWidth: 1, barPercentage: 1, categoryPercentage: 1 } as never];
      scales = { x: catAxis({ stacked: false, title: { display: true, text: ch.xTitle ?? d.series[0]?.name.replace(/^Count of /, '') ?? '', color: MUTED, font: { size: 11, weight: 'bold' } } }), y: valueAxis({ stacked: false, title: { display: true, text: ch.yTitle ?? 'Count', color: MUTED, font: { size: 11, weight: 'bold' } } }) };
      break;
    }
    case 'pareto': {
      const p = pareto(d);
      labels = p.categories;
      datasets = [
        { type: 'bar', label: d.series[0]?.name ?? 'Value', data: p.values, backgroundColor: color(0), borderRadius: 2, maxBarThickness: 56, order: 1, yAxisID: 'y' } as never,
        { type: 'line', label: 'Cumulative %', data: p.cumulative, borderColor: color(1), backgroundColor: color(1), pointRadius: 3, borderWidth: 2, order: 0, yAxisID: 'y1', _noLabels: true, clip: false } as never,
      ];
      scales = { x: catAxis({ stacked: false }), y: valueAxis({ stacked: false }), y1: { position: 'right', min: 0, max: 100, grid: { display: false }, border: { display: false }, ticks: { color: MUTED, font: { size: 11 }, callback: (v: string | number) => `${v}%` } } };
      break;
    }
    case 'boxWhisker': {
      const boxes = d.boxes ?? [];
      datasets = [{ label: 'Middle half (Q1 to Q3)', data: boxes.map(b => (b ? [b.q1, b.q3] : null)), backgroundColor: d.categories.map((_, i) => alpha(color(i), 0.35)), borderColor: d.categories.map((_, i) => color(i)), borderWidth: 1.5, maxBarThickness: 64, _noLabels: true } as never];
      const all = boxes.flatMap(b => (b ? [b.min, b.max, ...b.outliers] : []));
      const lo = all.length ? Math.min(...all) : 0, hi = all.length ? Math.max(...all) : 1, pad = (hi - lo) * 0.06 || 1;
      scales = { x: catAxis({ stacked: false }), y: valueAxis({ stacked: false, beginAtZero: false, suggestedMin: lo - pad, suggestedMax: hi + pad }) };
      plugins.meebiBox = { enabled: true, boxes };
      tooltip = { callbacks: { label: (c: { dataIndex: number }) => { const b = boxes[c.dataIndex]; return b ? [`Max ${compact(b.max)}`, `Q3 ${compact(b.q3)}`, `Median ${compact(b.median)}`, `Mean ${compact(b.mean)}`, `Q1 ${compact(b.q1)}`, `Min ${compact(b.min)}`, `${b.n} values${b.outliers.length ? `, ${b.outliers.length} outliers` : ''}`] : ''; } } };
      break;
    }
    case 'stock': {
      const ohlc = d.series.length >= 4;
      const [o, h, l, c] = ohlc ? d.series : [undefined, d.series[0], d.series[1], d.series[2]];
      const hi = h?.values ?? [], lo = l?.values ?? [], cl = c?.values ?? [];
      datasets = [{ label: 'High to low', data: hi.map((v, i) => (v === null || lo[i] === null ? null : [lo[i]!, v])), backgroundColor: '#64748b', barPercentage: 0.12, categoryPercentage: 1, grouped: false, _noLabels: true, order: 2 } as never];
      if (ohlc && o) {
        datasets.push({ label: 'Open to close', data: o.values.map((v, i) => (v === null || cl[i] === null ? null : [v, cl[i]!])), backgroundColor: o.values.map((v, i) => ((cl[i] ?? 0) >= (v ?? 0) ? '#1baf7a' : '#e34948')), barPercentage: 0.6, categoryPercentage: 1, grouped: false, _noLabels: true, order: 1 } as never);
      } else if (c) {
        datasets.push({ type: 'line', label: c.name || 'Close', data: cl, showLine: false, pointStyle: 'line', pointRadius: 7, pointBorderWidth: 2.5, borderColor: color(0), backgroundColor: color(0), order: 0, _noLabels: true } as never);
      }
      scales = { x: catAxis({ stacked: false }), y: valueAxis({ stacked: false, beginAtZero: false }) };
      break;
    }
    case 'gauge': {
      type = 'doughnut';
      const value = seriesTotal(d.series[0]);
      const max = ch.max ?? Math.max(niceMax(value), ch.target ?? 0);
      const v = Math.max(0, Math.min(value, max));
      datasets = [{ data: [v, Math.max(0, max - v)], backgroundColor: [color(0), '#e5e7eb'], borderWidth: 0 }];
      labels = ['Value', 'Remaining'];
      extra = { rotation: -90, circumference: 180, cutout: '70%' };
      plugins.meebiCenter = { enabled: true, kind: 'gauge', value, min: 0, max, target: ch.target, label: d.series[0]?.name };
      tooltip = { enabled: false };
      break;
    }
    case 'kpi': {
      datasets = [];
      labels = [];
      scales = { x: { display: false }, y: { display: false } };
      plugins.meebiCenter = { enabled: true, kind: 'kpi', value: seriesTotal(d.series[0]), label: d.series[0]?.name, spark: d.categories.length > 2 ? d.series[0]?.values : undefined, color: color(0) };
      tooltip = { enabled: false };
      break;
    }
    case 'treemap': {
      datasets = [];
      labels = [];
      scales = { x: { display: false }, y: { display: false } };
      const nodes = d.categories.map((c, i) => {
        const children = many ? d.series.map((s, j) => ({ label: s.name, value: Math.max(0, s.values[i] ?? 0), color: shade(color(i), 0.12 + (0.45 * j) / d.series.length) })).filter(k => k.value > 0) : undefined;
        return { label: c, value: many ? children!.reduce((x, k) => x + k.value, 0) : Math.max(0, d.series[0]?.values[i] ?? 0), color: color(i), children };
      });
      plugins.meebiTreemap = { enabled: true, nodes, labels: ch.dataLabels !== false };
      tooltip = { enabled: false };
      break;
    }
    case 'heatmap': {
      datasets = [];
      labels = [];
      scales = { x: { display: false }, y: { display: false } };
      plugins.meebiHeatmap = { enabled: true, rows: d.categories, cols: d.series.map(s => s.name), values: d.categories.map((_, i) => d.series.map(s => s.values[i] ?? null)), color: color(0), labels: ch.dataLabels !== false };
      tooltip = { enabled: false };
      break;
    }
    default: {
      // column, bar, line and area families, and the combos
      const lineKind = t === 'line' || t === 'lineMarkers' || t === 'smoothLine' || t === 'stepLine' || t === 'stackedLine';
      const areaKind = t === 'area' || t === 'stackedArea' || t === 'percentArea';
      type = lineKind || areaKind ? 'line' : 'bar';
      const series = percent ? percentOfCategory(d.series) : d.series;
      datasets = series.map((s, i) => {
        const c = color(i);
        const comboLine = (t === 'combo' || t === 'comboArea') && i > 0;
        const asLine = lineKind || areaKind || comboLine;
        const filled = areaKind || (t === 'comboArea' && i > 0);
        return {
          type: asLine ? 'line' : 'bar', label: s.name, data: s.values,
          backgroundColor: filled ? alpha(c, stacked ? 0.55 : 0.2) : c, borderColor: c,
          borderWidth: asLine ? 2 : 0, fill: filled ? (stacked && i > 0 ? '-1' : 'origin') : false,
          tension: t === 'smoothLine' ? 0.4 : 0, cubicInterpolationMode: t === 'smoothLine' ? 'monotone' : 'default', stepped: t === 'stepLine' ? 'middle' : false,
          pointRadius: t === 'lineMarkers' ? 4 : areaKind ? 0 : d.categories.length > 40 ? 0 : 2.5, pointHoverRadius: 5,
          borderRadius: asLine ? 0 : 3, maxBarThickness: 48, order: asLine ? 0 : 1, _noLabels: asLine && stacked,
        } as never;
      });
      if (ch.trendline && d.series[0] && !stacked) {
        datasets.push({ type: 'line', label: `Trend (${d.series[0].name})`, data: linearTrend(d.series[0].values), borderColor: '#475569', borderDash: [6, 4], borderWidth: 1.5, pointRadius: 0, fill: false, _noLabels: true, order: -1 } as never);
      }
      scales = xyScales();
    }
  }

  return {
    type,
    data: { labels, datasets },
    options: {
      responsive: !forExport, maintainAspectRatio: false, animation: false,
      indexAxis: horizontal ? 'y' : 'x',
      layout: { padding: { right: ch.dataLabels && horizontal ? 36 : 8, top: ch.dataLabels ? 14 : 4, left: 4, bottom: t === 'gauge' ? 40 : 4 } },
      ...extra,
      plugins: {
        legend: { display: legendPos !== 'none' && !CUSTOM.has(t), position: legendPos === 'none' ? 'bottom' : legendPos, labels: { boxWidth: 10, boxHeight: 10, font: { size: 11 }, color: '#334155' } },
        tooltip: { enabled: !forExport, ...tooltip },
        meebiLabels: { enabled: !!ch.dataLabels && !CUSTOM.has(t) && t !== 'sunburst' && t !== 'gauge' && !((t === 'radar' || t === 'filledRadar') && many), fmt },
        ...plugins,
      },
      scales: round ? scales ?? {} : scales ?? xyScales(),
    } as never,
  };
}
