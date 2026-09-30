import React, { useEffect, useMemo, useRef, useState } from 'react';
import {
  Chart as ChartJS, CategoryScale, LinearScale, BarElement, LineElement, PointElement, ArcElement, Tooltip, Legend, Filler,
  type ChartOptions, type Plugin, type ChartData,
} from 'chart.js';
import { Bar, Line, Doughnut, Scatter } from 'react-chartjs-2';
import { ArrowUpDown, Search, AlertTriangle } from 'lucide-react';
import { useStore, type CrossFilter } from '../../store/store';
import type { Visual, VisualFilter, Value, PivotDef, FieldRef } from '../../engine/types';
import { isError } from '../../engine/types';
import { runPivot, distinctValues, cmpSort, type QueryResult } from '../../engine/query';
import { formatValue } from '../../engine/format';
import { colorAt, useVisualQuery, VISUAL_LABEL } from './visualData';
import { cx } from '../common';
import { BLANK_KEY, type CatKey } from '../../engine/model';
import { narrative } from '../../engine/insights';

ChartJS.register(CategoryScale, LinearScale, BarElement, LineElement, PointElement, ArcElement, Tooltip, Legend, Filler);

const INK = '#334155', MUTED = '#64748b', GRID = '#eef1f5';

/** Draws selective value labels on bars/points/slices when enabled. */
const valueLabels: Plugin = {
  id: 'meebiLabels',
  afterDatasetsDraw(chart, _args, opts: { enabled?: boolean; fmt?: (v: number) => string }) {
    if (!opts?.enabled || !opts.fmt) return;
    const ctx = chart.ctx;
    ctx.save();
    ctx.font = '11px "Inter Variable", Inter, system-ui, sans-serif';
    ctx.fillStyle = INK;
    const type = (chart.config as { type?: string }).type;
    chart.data.datasets.forEach((ds, di) => {
      const meta = chart.getDatasetMeta(di);
      if (meta.hidden || (ds as { _noLabels?: boolean })._noLabels) return;
      meta.data.forEach((el, i) => {
        let raw = ds.data[i] as unknown;
        if (Array.isArray(raw)) raw = (ds as { _labelValues?: number[] })._labelValues?.[i] ?? raw[1] - raw[0];
        if (typeof raw !== 'number' || raw === 0) return;
        const text = opts.fmt!(raw);
        const p = el.tooltipPosition(true);
        if (type === 'doughnut' || type === 'pie') {
          const total = (ds.data as number[]).reduce((a, b) => a + (typeof b === 'number' ? b : 0), 0);
          if (total && raw / total < 0.05) return;
          ctx.fillStyle = '#ffffff'; ctx.textAlign = 'center'; ctx.textBaseline = 'middle';
          ctx.fillText(text, p.x ?? 0, p.y ?? 0);
          ctx.fillStyle = INK;
          return;
        }
        const horizontal = (chart.options as { indexAxis?: string }).indexAxis === 'y';
        const stacked = chart.data.datasets.length > 1 && (chart.options.scales?.x as { stacked?: boolean })?.stacked;
        if (stacked) return;
        ctx.textAlign = horizontal ? 'left' : 'center';
        ctx.textBaseline = horizontal ? 'middle' : 'bottom';
        ctx.fillText(text, (p.x ?? 0) + (horizontal ? 4 : 0), (p.y ?? 0) - (horizontal ? 0 : 4));
      });
    });
    ctx.restore();
  },
};
ChartJS.register(valueLabels);

export interface BodyProps {
  visual: Visual;
  filters: VisualFilter[];
  cross?: CrossFilter;
  onCross: (cf?: CrossFilter) => void;
  showTable?: boolean;
}

export function VisualBody(props: BodyProps) {
  const { visual: v } = props;
  if (v.type === 'text') return <TextVisual v={v} />;
  if (v.type === 'narrative') return <NarrativeVisual filters={props.filters} />;
  if (v.type === 'slicer') return <SlicerVisual {...props} />;
  if (v.type === 'matrix') return <MatrixVisual {...props} />;
  return <QueryVisual {...props} />;
}

function Placeholder({ v, text }: { v: Visual; text?: string }) {
  return (
    <div className="flex h-full flex-col items-center justify-center px-4 text-center text-xs text-slate-400">
      <div className="mb-1 font-medium text-slate-500">{VISUAL_LABEL[v.type]}</div>
      {text ?? 'Select this visual, then add fields from the pane on the right.'}
    </div>
  );
}

const MONTHS3 = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
/** Label for the n-th period after a date-level category (for forecasts). */
function futureLabel(last: CatKey | undefined, n: number): string {
  const k = last?.key ?? '';
  let m: RegExpExecArray | null;
  if ((m = /^ym(\d+)-(\d+)$/.exec(k))) { const t = +m[1] * 12 + (+m[2] - 1) + n; return `${MONTHS3[t % 12]} ${Math.floor(t / 12)}`; }
  if ((m = /^q(\d+)-(\d)$/.exec(k))) { const t = +m[1] * 4 + (+m[2] - 1) + n; return `${Math.floor(t / 4)} Q${(t % 4) + 1}`; }
  if ((m = /^y(\d+)$/.exec(k))) return String(+m[1] + n);
  return `+${n}`;
}

let measureCanvas: HTMLCanvasElement | undefined;
function measure(text: string, font: string) {
  const ctx = (measureCanvas ??= document.createElement('canvas')).getContext('2d')!;
  ctx.font = font;
  return ctx.measureText(text).width;
}

function compactFmt(n: number, locale: string) {
  try { return new Intl.NumberFormat(locale, { notation: 'compact', maximumFractionDigits: 1 }).format(n); } catch { return String(n); }
}

function QueryVisual({ visual: v, filters, cross, onCross, showTable }: BodyProps) {
  const model = useStore(s => s.model);
  const locale = useStore(s => s.wb.settings.locale);
  const res = useVisualQuery(v, filters);
  if (!res) return <Placeholder v={v} />;
  if (res.error) return <div className="flex h-full items-center justify-center gap-2 px-4 text-center text-xs text-amber-700"><AlertTriangle className="h-4 w-4 shrink-0" />{res.error}</div>;
  const allValues = [...v.values, ...(v.type === 'combo' || v.type === 'scatter' || v.type === 'gauge' || v.type === 'card' ? v.secondary ?? [] : [])];
  const fmts = allValues.map(f => model.fieldFormat(f) ?? '#,##0.##');
  const fmt = (x: Value, i = 0) => (x === null ? '' : formatValue(x, v.format.numberFormat || fmts[i]).text);

  if (showTable || v.type === 'table') return <TableVisual v={v} res={res} fmt={fmt} labels={[...v.category.map(c => model.fieldLabel(c)), ...(v.series && v.type !== 'table' ? [model.fieldLabel(v.series)] : []), ...allValues.map(f => model.fieldLabel(f))]} cross={cross} onCross={onCross} />;
  if (v.type === 'card') return <CardVisual v={v} value={res.totals[0]} compare={v.secondary?.length ? res.totals[1] : undefined} compareLabel={v.secondary?.[0] ? model.fieldLabel(v.secondary[0]) : ''} label={model.fieldLabel(v.values[0])} fmt={fmt} />;
  if (v.type === 'multiCard') {
    return (
      <div className="grid h-full grid-cols-[repeat(auto-fit,minmax(120px,1fr))] items-center gap-3 px-3">
        {v.values.map((f, i) => (
          <div key={i} className="min-w-0">
            <div className="truncate text-2xl font-semibold tabular-nums text-slate-900">{isError(res.totals[i]) ? <span className="text-red-600">{(res.totals[i] as { code: string }).code}</span> : fmt(res.totals[i], i)}</div>
            <div className="truncate text-xs text-slate-500">{model.fieldLabel(f)}</div>
          </div>
        ))}
      </div>
    );
  }
  if (v.type === 'gauge') return <GaugeVisual v={v} res={res} fmt={fmt} label={model.fieldLabel(v.values[0])} />;
  if (!res.rows.length) return <Placeholder v={v} text="No data for the current filters." />;
  if (v.type === 'treemap') return <TreemapVisual v={v} res={res} fmt={fmt} cross={cross} onCross={onCross} />;
  return <ChartVisual v={v} res={res} fmt={fmt} compact={n => compactFmt(n, locale)} cross={cross} onCross={onCross} />;
}

function CardVisual({ v, value, label, fmt, compare, compareLabel }: { v: Visual; value: Value; label: string; fmt: (x: Value) => string; compare?: Value; compareLabel?: string }) {
  const ref = useRef<HTMLDivElement>(null);
  const [width, setWidth] = useState(240);
  useEffect(() => {
    const el = ref.current; if (!el) return;
    const ro = new ResizeObserver(() => setWidth(el.clientWidth));
    ro.observe(el);
    return () => ro.disconnect();
  }, []);
  const text = isError(value) ? value.code : value === null ? '(blank)' : fmt(value);
  // shrink the number to fit the card instead of truncating it
  const max = v.format.fontSize ?? 32;
  const size = Math.max(12, Math.min(max, (max * (width - 28)) / Math.max(1, measure(text, `600 ${max}px "Inter Variable", Inter, system-ui, sans-serif`))));
  return (
    <div ref={ref} className="flex h-full flex-col items-center justify-center px-3 text-center">
      <div className="max-w-full truncate font-semibold tabular-nums leading-tight text-slate-900" style={{ fontSize: size }}>
        {isError(value) ? <span className="text-red-600" title={value.detail}>{value.code}</span> : value === null ? '(blank)' : fmt(value)}
      </div>
      <span className="sr-only">{label}</span>
      {typeof value === 'number' && typeof compare === 'number' && compare !== 0 && (() => {
        const d = (value - compare) / Math.abs(compare);
        return <div className={cx('mt-1 text-xs font-medium', d >= 0 ? 'text-emerald-700' : 'text-red-700')}>{d >= 0 ? '▲' : '▼'} {Math.abs(d * 100).toFixed(1)}% vs {compareLabel}</div>;
      })()}
    </div>
  );
}

function GaugeVisual({ v, res, fmt, label }: { v: Visual; res: QueryResult; fmt: (x: Value, i?: number) => string; label: string }) {
  const val = typeof res.totals[0] === 'number' ? (res.totals[0] as number) : 0;
  const targetRaw = v.secondary?.length ? res.totals[1] : v.format.target;
  const target = typeof targetRaw === 'number' && targetRaw > 0 ? targetRaw : Math.max(val * 1.25, 1);
  const pct = Math.max(0, Math.min(1, val / target));
  const data: ChartData<'doughnut'> = { labels: [label, 'Remaining'], datasets: [{ data: [pct, 1 - pct], backgroundColor: [v.format.color ?? colorAt(0), '#e5e7eb'], borderWidth: 0 }] };
  return (
    <div className="relative h-full">
      <Doughnut data={data} options={{ responsive: true, maintainAspectRatio: false, rotation: -90, circumference: 180, cutout: '72%', plugins: { legend: { display: false }, tooltip: { enabled: false } }, animation: { duration: 300 } }} />
      <div className="pointer-events-none absolute inset-x-0 bottom-[18%] text-center">
        <div className="text-2xl font-semibold tabular-nums text-slate-900">{fmt(val)}</div>
        <div className="text-xs text-slate-500">{Math.round(pct * 100)}% of {fmt(target, v.secondary?.length ? 1 : 0)}</div>
      </div>
    </div>
  );
}

function ChartVisual({ v, res, fmt, compact, cross, onCross }: { v: Visual; res: QueryResult; fmt: (x: Value, i?: number) => string; compact: (n: number) => string; cross?: CrossFilter; onCross: (cf?: CrossFilter) => void }) {
  const model = useStore(s => s.model);
  const categories: CatKey[] = [];
  const seen = new Set<string>();
  for (const r of res.rows) { const k = r.keys[0]?.key ?? 'all'; if (!seen.has(k)) { seen.add(k); categories.push(r.keys.length ? r.keys[0] : { key: 'all', label: 'Total', sort: 0 }); } }
  const catIndex = new Map(categories.map((c, i) => [c.key, i]));
  const labels = categories.map(c => c.label);
  const crossKeys = cross?.visualId === v.id ? new Set(cross.filters[0]?.values ?? []) : null;
  const dim = (color: string, i: number) => (crossKeys && !crossKeys.has(categories[i]?.key) ? color + '55' : color);
  const num = (x: Value) => (typeof x === 'number' ? x : null);

  const horizontal = v.type === 'bar' || v.type === 'stackedBar' || v.type === 'funnel';
  const stacked = v.type === 'stackedBar' || v.type === 'stackedColumn' || v.type === 'percentColumn';

  const onClick = (idx: number | null) => {
    const cat = v.category[0];
    if (idx === null || !cat || !categories[idx]) { onCross(undefined); return; }
    const key = categories[idx].key;
    if (crossKeys && crossKeys.size === 1 && crossKeys.has(key)) { onCross(undefined); return; }
    onCross({ visualId: v.id, filters: [{ field: cat, values: [key] }] });
  };

  let chart: JSX.Element;
  const tooltipLabel = (label: string, value: number, i = 0) => `${label}: ${fmt(value, i)}`;
  const baseOpts = (): ChartOptions<'bar' | 'line'> => ({
    responsive: true, maintainAspectRatio: false, animation: { duration: 250 },
    indexAxis: horizontal ? 'y' : 'x',
    // leave room for value labels outside the bars
    layout: { padding: v.format.showLabels ? (horizontal ? { right: 44 } : { top: 16 }) : 0 },
    interaction: { mode: v.type === 'line' || v.type === 'area' ? 'index' : 'nearest', intersect: v.type !== 'line' && v.type !== 'area' },
    onClick: (_e, els) => onClick(els.length ? els[0].index : null),
    onHover: (e, els) => { const t = e.native?.target as HTMLElement | undefined; if (t) t.style.cursor = els.length && v.category.length ? 'pointer' : 'default'; },
    plugins: {
      legend: { display: false, position: 'bottom', labels: { boxWidth: 10, boxHeight: 10, usePointStyle: true, color: INK, font: { size: 11 } } },
      tooltip: { backgroundColor: '#0f172a', padding: 8, cornerRadius: 6, titleFont: { size: 12 }, bodyFont: { size: 12 }, callbacks: { label: c => tooltipLabel(c.dataset.label ?? '', (c.dataset as { _labelValues?: number[] })._labelValues?.[c.dataIndex] ?? (typeof c.raw === 'number' ? c.raw : Array.isArray(c.raw) ? (c.raw as number[])[1] - (c.raw as number[])[0] : 0), (c.dataset as { _fmtIndex?: number })._fmtIndex ?? 0) } },
      meebiLabels: { enabled: !!v.format.showLabels, fmt: (n: number) => (v.type === 'percentColumn' ? `${Math.round(n)}%` : compact(n)) },
    } as ChartOptions<'bar'>['plugins'],
    scales: {
      x: { stacked, grid: { display: horizontal, color: GRID }, border: { display: false }, ticks: { color: MUTED, font: { size: 11 }, maxRotation: 45, autoSkip: true, ...(horizontal ? { callback: (val: string | number) => compact(Number(val)) } : {}) } },
      y: { stacked, grid: { display: !horizontal, color: GRID }, border: { display: false }, ticks: { color: MUTED, font: { size: 11 }, callback: horizontal ? function (this: { getLabelForValue(n: number): string }, val: string | number) { const s = this.getLabelForValue(Number(val)); return s.length > 22 ? s.slice(0, 21) + '…' : s; } : (val: string | number) => compact(Number(val)) }, beginAtZero: true, max: v.type === 'percentColumn' ? 100 : undefined },
    },
  });

  if (v.type === 'pie' || v.type === 'donut') {
    const vals = categories.map(c => num(res.rows.find(r => r.keys[0]?.key === c.key)?.values[0] ?? null) ?? 0);
    // fold beyond 8 slices into Other so colours never cycle
    let lbls = labels, data = vals;
    if (vals.length > 8) {
      const order = vals.map((_x, i) => i).sort((a, b) => vals[b] - vals[a]);
      lbls = [...order.slice(0, 7).map(i => labels[i]), 'Other'];
      data = [...order.slice(0, 7).map(i => vals[i]), order.slice(7).reduce((a, i) => a + vals[i], 0)];
    }
    const d: ChartData<'doughnut'> = { labels: lbls, datasets: [{ label: model.fieldLabel(v.values[0]), data, backgroundColor: data.map((_, i) => dim(i === 7 && vals.length > 8 ? '#9ca3af' : colorAt(i, v.format.palette), i)), borderColor: '#ffffff', borderWidth: 2 }] };
    const opts: ChartOptions<'doughnut'> = {
      responsive: true, maintainAspectRatio: false, animation: { duration: 250 }, cutout: v.type === 'donut' ? '60%' : 0,
      onClick: (_e, els) => onClick(els.length && !(vals.length > 8 && els[0].index === 7) ? (vals.length > 8 ? vals.map((x, i) => i).sort((a, b) => vals[b] - vals[a])[els[0].index] : els[0].index) : null),
      plugins: {
        legend: { display: v.format.showLegend !== false, position: 'right', labels: { boxWidth: 10, boxHeight: 10, usePointStyle: true, color: INK, font: { size: 11 } } },
        tooltip: { backgroundColor: '#0f172a', callbacks: { label: c => { const tot = data.reduce((a, b) => a + b, 0); return `${c.label}: ${fmt(c.raw as number)} (${tot ? Math.round(((c.raw as number) / tot) * 1000) / 10 : 0}%)`; } } },
        meebiLabels: { enabled: !!v.format.showLabels, fmt: (n: number) => compact(n) },
      } as ChartOptions<'doughnut'>['plugins'],
    };
    chart = <Doughnut data={d} options={opts} />;
  } else if (v.type === 'scatter') {
    const pts = res.rows.map(r => ({ x: num(r.values[0]) ?? 0, y: num(r.values[1]) ?? 0, label: r.keys.map(k => k.label).join(' / ') }));
    const d = { datasets: [{ label: model.fieldLabel(v.category[0] ?? {}), data: pts, backgroundColor: colorAt(0) + 'cc', borderColor: '#ffffff', borderWidth: 1, pointRadius: 5, pointHoverRadius: 7 }] };
    chart = <Scatter data={d} options={{
      responsive: true, maintainAspectRatio: false, animation: { duration: 250 },
      plugins: { legend: { display: false }, tooltip: { backgroundColor: '#0f172a', callbacks: { label: c => { const p = c.raw as { x: number; y: number; label: string }; return `${p.label}: ${fmt(p.x, 0)}, ${fmt(p.y, 1)}`; } } } },
      scales: { x: { title: { display: true, text: model.fieldLabel(v.values[0] ?? {}), color: MUTED }, grid: { color: GRID }, ticks: { color: MUTED, callback: val => compact(Number(val)) } }, y: { title: { display: true, text: model.fieldLabel(v.secondary?.[0] ?? {}), color: MUTED }, grid: { color: GRID }, ticks: { color: MUTED, callback: val => compact(Number(val)) } } },
      onClick: (_e, els) => onClick(els.length ? catIndex.get(res.rows[els[0].index]?.keys[0]?.key) ?? null : null),
    }} />;
  } else if (v.type === 'waterfall') {
    let run = 0;
    const floats: [number, number][] = [], raw: number[] = [], colors: string[] = [];
    categories.forEach((c, i) => {
      const x = num(res.rows.find(r => r.keys[0]?.key === c.key)?.values[0] ?? null) ?? 0;
      floats.push([run, run + x]); raw.push(x); run += x;
      colors.push(dim(x >= 0 ? '#1baf7a' : '#e34948', i));
    });
    floats.push([0, run]); raw.push(run); colors.push(colorAt(0));
    const d = { labels: [...labels, 'Total'], datasets: [{ label: model.fieldLabel(v.values[0]), data: floats, _labelValues: raw, backgroundColor: colors, borderRadius: 4, borderSkipped: false } as never] };
    chart = <Bar data={d} options={baseOpts() as ChartOptions<'bar'>} />;
  } else if (v.type === 'funnel') {
    const vals = categories.map(c => num(res.rows.find(r => r.keys[0]?.key === c.key)?.values[0] ?? null) ?? 0);
    const max = Math.max(...vals, 1);
    const d = { labels, datasets: [{ label: model.fieldLabel(v.values[0]), data: vals.map(x => [(max - x) / 2, (max + x) / 2]), _labelValues: vals, backgroundColor: vals.map((_, i) => dim(v.format.color ?? colorAt(0), i)), borderRadius: 4, borderSkipped: false } as never] };
    const o = baseOpts() as ChartOptions<'bar'>;
    (o.scales!.x as { display?: boolean }).display = false;
    chart = <Bar data={d} options={o} />;
  } else {
    // bar / column / stacked / line / area / combo
    type DS = { label: string; data: (number | null)[]; _fmtIndex: number; _labelValues?: number[]; type?: 'bar' | 'line' };
    let datasets: DS[] = [];
    if (v.series && res.seriesKeys.length) {
      const keys = res.seriesKeys.slice(0, 8);
      const other = res.seriesKeys.length > 8;
      datasets = keys.map(sk => ({ label: sk.label, _fmtIndex: 0, data: categories.map(c => num(res.rows.find(r => r.series?.key === sk.key && r.keys[0]?.key === c.key)?.values[0] ?? null)) }));
      if (other) {
        const rest = new Set(res.seriesKeys.slice(8).map(k => k.key));
        datasets.push({ label: 'Other', _fmtIndex: 0, data: categories.map(c => res.rows.filter(r => r.series && rest.has(r.series.key) && r.keys[0]?.key === c.key).reduce((a, r) => a + (num(r.values[0]) ?? 0), 0)) });
      }
    } else {
      const vals = v.type === 'combo' ? [...v.values, ...(v.secondary ?? [])] : v.values;
      datasets = vals.map((f, vi) => ({ label: model.fieldLabel(f), _fmtIndex: vi, type: v.type === 'combo' ? (vi < v.values.length ? 'bar' : 'line') : undefined, data: categories.map(c => num(res.rows.find(r => (r.keys[0]?.key ?? 'all') === c.key)?.values[vi] ?? null)) }));
    }
    if (v.type === 'percentColumn') {
      const totals = categories.map((_, i) => datasets.reduce((a, d) => a + Math.abs(d.data[i] ?? 0), 0));
      datasets = datasets.map(d => ({ ...d, _labelValues: d.data.map(x => x ?? 0), data: d.data.map((x, i) => (totals[i] ? ((x ?? 0) / totals[i]) * 100 : 0)) }));
    }
    const isLine = v.type === 'line' || v.type === 'area';
    const styled = datasets.map((d, i) => {
      const color = datasets.length === 1 && v.format.color ? v.format.color : d.label === 'Other' ? '#9ca3af' : colorAt(i, v.format.palette);
      const asLine = isLine || d.type === 'line';
      return asLine
        ? { ...d, type: 'line' as const, borderColor: color, backgroundColor: v.type === 'area' ? color + '33' : color, fill: v.type === 'area' ? (stacked ? 'stack' : 'origin') : false, tension: 0.25, borderWidth: 2, pointRadius: categories.length > 40 ? 0 : 3, pointHoverRadius: 5, pointBackgroundColor: color, _noLabels: datasets.length > 1 }
        : { ...d, type: 'bar' as const, backgroundColor: categories.map((_, ci) => dim(color, ci)), borderRadius: 4, borderSkipped: 'start' as const, maxBarThickness: 48, categoryPercentage: 0.8, barPercentage: 0.9, borderColor: '#ffffff', borderWidth: stacked ? { top: 2 } : 0 };
    });
    // linear trend line and forecast (single series)
    const trendable = !v.series && datasets.length >= 1 && !stacked && v.type !== 'percentColumn';
    if (trendable && (v.format.trend || v.format.forecast)) {
      const ys = datasets[0].data;
      const pts = ys.map((y, i) => [i, y] as const).filter((p): p is readonly [number, number] => typeof p[1] === 'number');
      if (pts.length >= 2) {
        const n = pts.length, sx = pts.reduce((a, p) => a + p[0], 0), sy = pts.reduce((a, p) => a + p[1], 0);
        const sxx = pts.reduce((a, p) => a + p[0] * p[0], 0), sxy = pts.reduce((a, p) => a + p[0] * p[1], 0);
        const slope = (n * sxy - sx * sy) / (n * sxx - sx * sx || 1), icpt = (sy - slope * sx) / n;
        const extra = Math.max(0, Math.min(36, v.format.forecast ?? 0));
        for (let i = 0; i < extra; i++) labels.push(futureLabel(categories[categories.length - 1], i + 1));
        const total = ys.length + extra;
        styled.forEach(d => { d.data = [...d.data, ...Array(extra).fill(null)]; });
        styled.push({
          label: extra ? 'Trend & forecast' : 'Trend', _fmtIndex: 0, type: 'line' as const,
          data: Array.from({ length: total }, (_, i) => (v.format.trend || i >= ys.length - 1 ? Math.round((icpt + slope * i) * 100) / 100 : null)),
          borderColor: '#64748b', backgroundColor: '#64748b', borderDash: [6, 4], borderWidth: 2, pointRadius: 0, fill: false, tension: 0, _noLabels: true,
        } as never);
      }
    }
    const opts = baseOpts();
    (opts.plugins!.legend as { display: boolean }).display = v.format.showLegend !== false && styled.length > 1;
    if (isLine) (opts.scales!.x as { grid: { display: boolean } }).grid.display = false;
    if (v.type === 'percentColumn') (opts.scales!.y as { ticks: { callback: (x: string | number) => string } }).ticks.callback = x => `${x}%`;
    const d = { labels, datasets: styled } as unknown as ChartData<'bar'>;
    chart = isLine ? <Line data={d as unknown as ChartData<'line'>} options={opts as ChartOptions<'line'>} /> : <Bar data={d} options={opts as ChartOptions<'bar'>} />;
  }
  return (
    <div className="flex h-full flex-col">
      <div className="relative min-h-0 flex-1 px-2 pb-1">{chart}</div>
      {res.truncated && <div className="px-3 pb-1 text-[10px] text-amber-700">Showing the first 5,000 categories — add a filter or Top N.</div>}
    </div>
  );
}

function TableVisual({ v, res, fmt, labels, cross, onCross }: { v: Visual; res: QueryResult; fmt: (x: Value, i?: number) => string; labels: string[]; cross?: CrossFilter; onCross: (cf?: CrossFilter) => void }) {
  const [sort, setSort] = useState<{ col: number; dir: 1 | -1 } | null>(null);
  const nCat = v.type === 'table' ? v.category.length : res.rows[0]?.keys.length ?? 0;
  const hasSeries = v.type !== 'table' && !!v.series;
  const rows = useMemo(() => {
    const r = [...res.rows];
    if (sort) r.sort((a, b) => {
      const cells = (x: typeof a) => [...x.keys.map(k => k.sort), ...(hasSeries ? [x.series?.sort ?? ''] : []), ...x.values.map(y => (typeof y === 'number' ? y : -Infinity))];
      return cmpSort(cells(a)[sort.col] as number | string, cells(b)[sort.col] as number | string) * sort.dir;
    });
    return r;
  }, [res, sort, hasSeries]);
  const crossKeys = cross?.visualId === v.id ? new Set(cross.filters[0]?.values ?? []) : null;
  // sequential colour scale per value column (one hue, light → dark)
  const ranges = useMemo(() => res.rows[0]?.values.map((_, j) => {
    let lo = Infinity, hi = -Infinity;
    for (const r of res.rows) { const x = r.values[j]; if (typeof x === 'number') { lo = Math.min(lo, x); hi = Math.max(hi, x); } }
    return [lo, hi] as const;
  }) ?? [], [res]);
  const scaleBg = (x: Value, j: number): React.CSSProperties | undefined => {
    if (!v.format.colorScale || typeof x !== 'number' || !ranges[j]) return undefined;
    const [lo, hi] = ranges[j];
    const t = hi === lo ? 0.5 : (x - lo) / (hi - lo);
    return { background: `rgba(42, 120, 214, ${0.06 + t * 0.5})` };
  };
  const sortBy = (col: number) => setSort(s => (s?.col === col ? (s.dir === 1 ? { col, dir: -1 } : null) : { col, dir: col < nCat ? 1 : -1 }));
  return (
    <div className="h-full overflow-auto px-1">
      <table className="w-full text-xs">
        <thead className="sticky top-0 bg-white">
          <tr>{labels.map((l, i) => (
            <th key={i} onClick={() => sortBy(i)} className={cx('cursor-pointer select-none whitespace-nowrap border-b-2 border-slate-200 px-2 py-1.5 font-semibold text-slate-600 hover:text-slate-900', i >= nCat + (hasSeries ? 1 : 0) ? 'text-right' : 'text-left')}>
              {l}{sort?.col === i ? (sort.dir === 1 ? ' ▲' : ' ▼') : <ArrowUpDown className="ml-1 inline h-3 w-3 opacity-30" />}
            </th>
          ))}</tr>
        </thead>
        <tbody>
          {rows.slice(0, 2000).map((r, i) => {
            const key = r.keys[0]?.key;
            return (
              <tr key={i} onClick={() => { if (!v.category[0] || !key) return; onCross(crossKeys?.has(key) ? undefined : { visualId: v.id, filters: [{ field: v.category[0], values: [key] }] }); }}
                className={cx('cursor-pointer border-b border-slate-100 hover:bg-blue-50/50', crossKeys && !crossKeys.has(key ?? '') && 'opacity-40')}>
                {r.keys.map((k, j) => <td key={j} className="whitespace-nowrap px-2 py-1 text-slate-700">{k.label}</td>)}
                {hasSeries && <td className="whitespace-nowrap px-2 py-1 text-slate-700">{r.series?.label}</td>}
                {r.values.map((x, j) => <td key={j} style={scaleBg(x, j)} className={cx('whitespace-nowrap px-2 py-1 text-right tabular-nums', isError(x) ? 'text-red-600' : 'text-slate-900')}>{fmt(x, j)}</td>)}
              </tr>
            );
          })}
        </tbody>
        {res.rows.length > 1 && res.totals.length > 0 && (
          <tfoot className="sticky bottom-0 bg-slate-50 font-semibold">
            <tr>
              <td className="px-2 py-1.5 text-slate-700" colSpan={Math.max(1, nCat + (hasSeries ? 1 : 0))}>Total</td>
              {res.totals.map((x, j) => <td key={j} className="whitespace-nowrap px-2 py-1.5 text-right tabular-nums text-slate-900">{fmt(x, j)}</td>)}
            </tr>
          </tfoot>
        )}
      </table>
      {rows.length > 2000 && <div className="p-2 text-[11px] text-slate-500">Showing 2,000 of {rows.length.toLocaleString()} rows.</div>}
    </div>
  );
}

function MatrixVisual({ visual: v, filters }: BodyProps) {
  const model = useStore(s => s.model);
  const gen = useStore(s => s.gen);
  const base = useMemo(() => {
    for (const f of v.values) { if (f.table) return f.table; if (f.measure) { const m = model.measure(f.measure); if (m) return m.tableId; } }
    return v.category[0]?.table;
  }, [v.values, v.category, model]);
  const res = useMemo(() => {
    if (!base || !v.values.length) return null;
    const def: PivotDef = { id: v.id, name: '', tableId: base, rows: v.category, cols: v.series ? [v.series] : [], values: v.values, filters, showRowTotals: true, showColTotals: true, showSubtotals: false };
    return runPivot(model, def);
  }, [base, v, filters, model, gen]); // eslint-disable-line react-hooks/exhaustive-deps
  if (!res) return <Placeholder v={v} />;
  if (res.error) return <div className="flex h-full items-center justify-center px-4 text-center text-xs text-amber-700">{res.error}</div>;
  const fmts = v.values.map(f => v.format.numberFormat || model.fieldFormat(f) || '#,##0.##');
  const nv = v.values.length;
  return (
    <div className="h-full overflow-auto px-1">
      <table className="w-full border-collapse text-xs">
        <thead className="sticky top-0 bg-white">
          <tr>
            <th className="border-b-2 border-slate-200 px-2 py-1.5 text-left font-semibold text-slate-600">{v.category.map(c => model.fieldLabel(c)).join(' / ')}</th>
            {res.cols.map((c, j) => v.values.map((f, vi) => (
              <th key={`${j}-${vi}`} className={cx('whitespace-nowrap border-b-2 border-slate-200 px-2 py-1.5 text-right font-semibold', c.kind === 'grand' ? 'text-slate-900' : 'text-slate-600')}>
                {c.kind === 'grand' ? (v.series ? 'Total' : '') : c.keys.map(k => k.label).join(' / ')}{nv > 1 || !v.series ? `${v.series && c.kind !== 'grand' ? ' · ' : c.kind === 'grand' && v.series ? ' · ' : ''}${model.fieldLabel(f)}` : ''}
              </th>
            )))}
          </tr>
        </thead>
        <tbody>
          {res.rows.map((r, i) => (
            <tr key={i} className={cx('border-b border-slate-100', r.kind !== 'item' && 'bg-slate-50 font-semibold')}>
              <td className="whitespace-nowrap px-2 py-1 text-slate-700" style={{ paddingLeft: 8 + r.level * 14 }}>{r.kind === 'grand' ? 'Total' : r.keys[r.keys.length - 1]?.label}</td>
              {res.cols.map((_, j) => res.cells[i][j].map((x, vi) => <td key={`${j}-${vi}`} className="whitespace-nowrap px-2 py-1 text-right tabular-nums text-slate-900">{x === null ? '' : formatValue(x, fmts[vi]).text}</td>))}
            </tr>
          ))}
        </tbody>
      </table>
    </div>
  );
}

function SlicerVisual({ visual: v, filters }: BodyProps) {
  const model = useStore(s => s.model);
  const gen = useStore(s => s.gen);
  const [q, setQ] = useState('');
  const field: FieldRef | undefined = v.category[0];
  const options = useMemo(() => (field ? distinctValues(model, field, filters, 3000) : []), [field, filters, model, gen]); // eslint-disable-line react-hooks/exhaustive-deps
  if (!field) return <Placeholder v={v} text="Add a field to filter the page by." />;
  const selected = new Set(v.filters[0]?.values ?? []);
  const setSel = (keys: string[] | undefined) => useStore.getState().setVisualFiltersSilently(v.id, keys && keys.length ? [{ field, values: keys }] : []);
  const toggle = (k: string, multi: boolean) => {
    if (multi) { const n = new Set(selected); if (n.has(k)) n.delete(k); else n.add(k); setSel([...n]); return; }
    setSel(selected.size === 1 && selected.has(k) ? undefined : [k]);
  };
  const style = v.format.slicerStyle ?? 'list';
  if (style === 'between') return <RangeSlicer v={v} field={field} />;
  const shown = options.filter(o => o.label.toLowerCase().includes(q.toLowerCase()));
  if (style === 'dropdown') {
    return (
      <div className="px-3 py-1">
        <select multiple={false} value={selected.size === 1 ? [...selected][0] : ''} onChange={e => setSel(e.target.value ? [e.target.value] : undefined)} className="h-8 w-full rounded-md border border-slate-300 px-2 text-sm">
          <option value="">All</option>
          {options.map(o => <option key={o.key} value={o.key}>{o.key === BLANK_KEY ? '(Blank)' : o.label}</option>)}
        </select>
      </div>
    );
  }
  if (style === 'buttons') {
    return (
      <div className="flex h-full flex-wrap content-start gap-1.5 overflow-auto px-3 py-1">
        <button type="button" onClick={() => setSel(undefined)} className={cx('rounded-full border px-3 py-1 text-xs', !selected.size ? 'border-blue-600 bg-blue-600 text-white' : 'border-slate-300 text-slate-700 hover:bg-slate-50')}>All</button>
        {options.map(o => (
          <button type="button" key={o.key} onClick={e => toggle(o.key, e.ctrlKey || e.metaKey)} title="Ctrl+click to select several"
            className={cx('rounded-full border px-3 py-1 text-xs', selected.has(o.key) ? 'border-blue-600 bg-blue-600 text-white' : 'border-slate-300 text-slate-700 hover:bg-slate-50')}>{o.label}</button>
        ))}
      </div>
    );
  }
  return (
    <div className="flex h-full flex-col px-3 pb-2">
      {options.length > 8 && (
        <div className="relative mb-1">
          <Search className="pointer-events-none absolute left-2 top-1.5 h-3.5 w-3.5 text-slate-400" />
          <input value={q} onChange={e => setQ(e.target.value)} placeholder="Search" className="h-7 w-full rounded border border-slate-200 pl-7 text-xs focus:border-blue-500 focus:outline-none" />
        </div>
      )}
      <div className="min-h-0 flex-1 overflow-auto text-sm">
        <label className="flex items-center gap-2 py-0.5 font-medium text-slate-700">
          <input type="checkbox" checked={!selected.size} onChange={() => setSel(undefined)} className="accent-blue-600" /> Select all
        </label>
        {shown.map(o => (
          <label key={o.key} className="flex items-center gap-2 py-0.5 text-slate-700">
            <input type="checkbox" className="accent-blue-600" checked={selected.has(o.key)} onChange={() => { const n = new Set(selected); if (n.has(o.key)) n.delete(o.key); else n.add(o.key); setSel([...n]); }} />
            <span className="truncate">{o.label}</span>
          </label>
        ))}
      </div>
    </div>
  );
}


/** Squarified treemap layout (Bruls et al.). Returns one rectangle per value, in input order. */
function squarify(values: number[], x: number, y: number, w: number, h: number): { x: number; y: number; w: number; h: number }[] {
  const out: { x: number; y: number; w: number; h: number }[] = new Array(values.length);
  const idx = values.map((v, i) => i).filter(i => values[i] > 0).sort((a, b) => values[b] - values[a]);
  const total = idx.reduce((s, i) => s + values[i], 0);
  if (!total) return values.map(() => ({ x, y, w: 0, h: 0 }));
  const scale = (w * h) / total;
  let rx = x, ry = y, rw = w, rh = h;
  const worst = (row: number[], side: number) => {
    const s = row.reduce((a, b) => a + b, 0), mx = Math.max(...row), mn = Math.min(...row);
    return Math.max((side * side * mx) / (s * s), (s * s) / (side * side * mn));
  };
  let i = 0;
  while (i < idx.length) {
    const side = Math.min(rw, rh);
    const row: number[] = [values[idx[i]] * scale];
    let j = i + 1;
    while (j < idx.length) {
      const next = [...row, values[idx[j]] * scale];
      if (worst(next, side) > worst(row, side)) break;
      row.push(values[idx[j]] * scale); j++;
    }
    const sum = row.reduce((a, b) => a + b, 0);
    if (rw >= rh) { // lay the row out as a column on the left
      const cw = sum / rh; let cy = ry;
      row.forEach((a, k) => { const ch = a / cw; out[idx[i + k]] = { x: rx, y: cy, w: cw, h: ch }; cy += ch; });
      rx += cw; rw -= cw;
    } else {            // as a row along the top
      const chh = sum / rw; let cx = rx;
      row.forEach((a, k) => { const cw2 = a / chh; out[idx[i + k]] = { x: cx, y: ry, w: cw2, h: chh }; cx += cw2; });
      ry += chh; rh -= chh;
    }
    i = j;
  }
  for (let k = 0; k < values.length; k++) out[k] ??= { x, y, w: 0, h: 0 };
  return out;
}

function TreemapVisual({ v, res, fmt, cross, onCross }: { v: Visual; res: QueryResult; fmt: (x: Value, i?: number) => string; cross?: CrossFilter; onCross: (cf?: CrossFilter) => void }) {
  const ref = useRef<HTMLDivElement>(null);
  const [size, setSize] = useState({ w: 300, h: 200 });
  useEffect(() => {
    const el = ref.current; if (!el) return;
    const ro = new ResizeObserver(() => setSize({ w: Math.max(0, el.clientWidth - 16), h: Math.max(0, el.clientHeight - 4) }));
    ro.observe(el);
    return () => ro.disconnect();
  }, []);
  const rows = res.rows.filter(r => typeof r.values[0] === 'number' && (r.values[0] as number) > 0);
  const rects = squarify(rows.map(r => r.values[0] as number), 0, 0, size.w, size.h);
  const crossKeys = cross?.visualId === v.id ? new Set(cross.filters[0]?.values ?? []) : null;
  const total = rows.reduce((s, r) => s + (r.values[0] as number), 0);
  const click = (key: string) => {
    const cat = v.category[0];
    if (!cat) return;
    if (crossKeys && crossKeys.size === 1 && crossKeys.has(key)) onCross(undefined);
    else onCross({ visualId: v.id, filters: [{ field: cat, values: [key] }] });
  };
  return (
    <div ref={ref} className="relative h-full w-full overflow-hidden px-2 pb-1">
      <svg width={size.w} height={size.h} className="block" role="img" aria-label="Treemap">
        {rows.map((r, i) => {
          const b = rects[i], key = r.keys[0]?.key ?? 'all', label = r.keys[0]?.label ?? 'Total';
          const color = colorAt(i, v.format.palette);
          const dimmed = crossKeys && !crossKeys.has(key);
          const big = b.w > 56 && b.h > 34;
          return (
            <g key={key} onClick={() => click(key)} style={{ cursor: 'pointer' }}>
              <rect x={b.x + 1} y={b.y + 1} width={Math.max(0, b.w - 2)} height={Math.max(0, b.h - 2)} rx={3} fill={color} opacity={dimmed ? 0.3 : 1}>
                <title>{`${label}: ${fmt(r.values[0])} (${((r.values[0] as number) / total * 100).toFixed(1)}%)`}</title>
              </rect>
              {big && <text x={b.x + 7} y={b.y + 17} fill="#fff" fontSize={12} fontWeight={600} style={{ pointerEvents: 'none' }}>{label.length * 7 > b.w - 12 ? label.slice(0, Math.max(1, Math.floor((b.w - 12) / 7) - 1)) + '…' : label}</text>}
              {big && b.h > 50 && <text x={b.x + 7} y={b.y + 33} fill="#fff" fillOpacity={0.9} fontSize={11} style={{ pointerEvents: 'none' }}>{fmt(r.values[0])}</text>}
            </g>
          );
        })}
      </svg>
    </div>
  );
}

const EPOCH_MS = Date.UTC(1899, 11, 30);
const serialToIso = (n: number) => new Date(EPOCH_MS + Math.round(n) * 86400000).toISOString().slice(0, 10);
const isoToSerial = (s: string) => { const t = Date.parse(s + 'T00:00:00Z'); return isNaN(t) ? null : Math.round((t - EPOCH_MS) / 86400000); };

/** "Between" slicer: two handles / inputs for a numeric or date range (like Power BI's range slicer). */
function RangeSlicer({ v, field }: { v: Visual; field: FieldRef }) {
  const model = useStore(s => s.model);
  const gen = useStore(s => s.gen);
  const type = model.columnType(field);
  const bounds = useMemo(() => {
    const ds = field.table ? model.dataset(field.table) : null;
    const idx = ds ? ds.headers.findIndex(h => h.toLowerCase() === (field.column ?? '').toLowerCase()) : -1;
    let lo = Infinity, hi = -Infinity;
    if (ds && idx >= 0) for (const x of ds.cols[idx]) if (typeof x === 'number') { if (x < lo) lo = x; if (x > hi) hi = x; }
    return lo <= hi ? { lo, hi } : null;
  }, [model, field, gen]); // eslint-disable-line react-hooks/exhaustive-deps
  if (type !== 'number' && type !== 'date') return <Placeholder v={v} text="A range slicer needs a number or date column." />;
  if (!bounds) return <Placeholder v={v} text="No values to filter." />;
  const cur = v.filters[0]?.op === 'between' ? { lo: Number(v.filters[0].value), hi: Number(v.filters[0].value2) } : bounds;
  const isDate = type === 'date';
  const set = (lo: number, hi: number) => {
    const a = Math.max(bounds.lo, Math.min(lo, hi)), b = Math.min(bounds.hi, Math.max(lo, hi));
    const plain: FieldRef = { table: field.table, column: field.column };
    useStore.getState().setVisualFiltersSilently(v.id, a <= bounds.lo && b >= bounds.hi ? [] : [{ field: plain, op: 'between', value: String(a), value2: String(b) }]);
  };
  const step = isDate ? 1 : Math.max((bounds.hi - bounds.lo) / 200, Number.isInteger(bounds.lo) && Number.isInteger(bounds.hi) ? 1 : 0.01);
  const fmt = model.fieldFormat(field) ?? (isDate ? 'dd-mmm-yyyy' : '#,##0.##');
  const show = (n: number) => (isDate ? serialToIso(n) : String(Math.round(n * 100) / 100));
  const pct = (n: number) => ((n - bounds.lo) / Math.max(1e-9, bounds.hi - bounds.lo)) * 100;
  const inputCls = 'h-8 w-full min-w-0 rounded-md border border-slate-300 px-2 text-xs tabular-nums focus:border-blue-500 focus:outline-none';
  return (
    <div className="flex h-full flex-col justify-center gap-3 px-3 pb-2">
      <div className="flex items-center gap-2">
        <input aria-label="From" type={isDate ? 'date' : 'number'} step={isDate ? undefined : 'any'} className={inputCls} value={show(cur.lo)}
          onChange={e => { const n = isDate ? isoToSerial(e.target.value) : Number(e.target.value); if (n !== null && !isNaN(n)) set(n, cur.hi); }} />
        <span className="text-xs text-slate-400">to</span>
        <input aria-label="To" type={isDate ? 'date' : 'number'} step={isDate ? undefined : 'any'} className={inputCls} value={show(cur.hi)}
          onChange={e => { const n = isDate ? isoToSerial(e.target.value) : Number(e.target.value); if (n !== null && !isNaN(n)) set(cur.lo, n); }} />
      </div>
      <div className="range-slicer relative h-5">
        <div className="absolute inset-x-0 top-2 h-1 rounded bg-slate-200" />
        <div className="absolute top-2 h-1 rounded bg-blue-600" style={{ left: `${pct(cur.lo)}%`, right: `${100 - pct(cur.hi)}%` }} />
        <input aria-label="Lowest" type="range" min={bounds.lo} max={bounds.hi} step={step} value={cur.lo} onChange={e => set(Math.min(+e.target.value, cur.hi), cur.hi)} className="range-thumb absolute inset-0 w-full" />
        <input aria-label="Highest" type="range" min={bounds.lo} max={bounds.hi} step={step} value={cur.hi} onChange={e => set(cur.lo, Math.max(+e.target.value, cur.lo))} className="range-thumb absolute inset-0 w-full" />
      </div>
      <div className="flex justify-between text-[11px] text-slate-500"><span>{formatValue(bounds.lo, fmt).text}</span><span>{formatValue(bounds.hi, fmt).text}</span></div>
    </div>
  );
}

/** Smart narrative: a written summary of the data that follows slicers and cross-filters. */
function NarrativeVisual({ filters }: { filters: VisualFilter[] }) {
  const wb = useStore(s => s.wb);
  const model = useStore(s => s.model);
  const gen = useStore(s => s.gen);
  const key = JSON.stringify(filters);
  const lines = useMemo(() => narrative(wb, model, filters), [wb.tables, wb.measures, model, gen, key]); // eslint-disable-line react-hooks/exhaustive-deps
  if (!lines.length) return <div className="flex h-full items-center justify-center px-4 text-center text-xs text-slate-400">Add a table with numbers to get a written summary.</div>;
  return (
    <div className="h-full overflow-auto px-4 pb-3 text-sm leading-relaxed text-slate-700">
      <p className="font-medium text-slate-900">{lines[0]}</p>
      <ul className="mt-1.5 space-y-1.5">
        {lines.slice(1).map((l, i) => <li key={i} className="flex gap-2"><span className="mt-2 h-1.5 w-1.5 shrink-0 rounded-full bg-blue-500" /><span>{l}</span></li>)}
      </ul>
    </div>
  );
}

function TextVisual({ v }: { v: Visual }) {
  const text = v.format.text ?? '';
  if (!text) return <Placeholder v={v} text="Select this box and type text in the Format pane." />;
  return (
    <div className="h-full overflow-auto px-4 py-2 text-slate-700" style={{ fontSize: v.format.fontSize ?? 14 }}>
      {text.split('\n').map((line, i) => {
        const h = /^(#{1,3})\s+(.*)$/.exec(line);
        const inner = (h ? h[2] : line).split(/(\*\*[^*]+\*\*)/g).map((part, j) => (part.startsWith('**') && part.endsWith('**') ? <b key={j}>{part.slice(2, -2)}</b> : <span key={j}>{part}</span>));
        if (h) return <div key={i} className={cx('font-semibold text-slate-900', h[1].length === 1 ? 'text-xl' : h[1].length === 2 ? 'text-lg' : 'text-base')}>{inner}</div>;
        return <div key={i} className="min-h-[1em]">{inner}</div>;
      })}
    </div>
  );
}
