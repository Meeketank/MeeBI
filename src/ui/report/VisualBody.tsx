import React, { useEffect, useLayoutEffect, useMemo, useRef, useState, type CSSProperties } from 'react';
import { PluginVisualBody } from './PluginVisual';
import { createPortal } from 'react-dom';
import {
  Chart as ChartJS, CategoryScale, LinearScale, LogarithmicScale, BarElement, LineElement, PointElement, ArcElement, Tooltip, Legend, Filler,
  type ChartOptions, type Plugin, type ChartData,
} from 'chart.js';
import { Bar, Line, Doughnut, Scatter } from 'react-chartjs-2';
import { ArrowUpDown, Search, AlertTriangle, TrendingUp, TrendingDown, Plus, Minus, X, Sparkles } from 'lucide-react';
import { useStore, type CrossFilter } from '../../store/store';
import type { Visual, VisualFilter, Value, PivotDef, FieldRef, ReportTheme } from '../../engine/types';
import { isError } from '../../engine/types';
import { runPivot, runQuery, distinctValues, cmpSort, type QueryResult, type QueryRow } from '../../engine/query';
import { useBigPivot } from '../pivot/bigPivot';
import { formatValue, formatCompactNumber, type DisplayUnit, shortLabel } from '../../engine/format';
import { useScheduled } from './schedule';
import { colorAt, LEVEL_DRILL, LEVEL_SEP, useVisualQuery, VISUAL_LABEL, useReportTheme, hasMultiples, fieldKey, queryValues, TOOLTIP_TYPES, valuesOnAxis } from './visualData';
import { mix } from '../../engine/reportTheme';
import { niceMax } from '../../engine/chartMath';
import { toggleSelection, splitMultiples, treeLevels, treeFilters, bestSplit } from '../../engine/reportOps';
import { cx, VisualErrorBoundary } from '../common';
import { BLANK_KEY, type CatKey } from '../../engine/model';
import { narrative } from '../../engine/insights';
import { listItems } from '../../engine/conditions';
import { ExtraVisual, EXTRA_TYPES } from './MoreVisuals';
import { ScriptVisual } from './ScriptVisual';
import { relativeRange, describeRelative, todaySerial, type RelativeDate } from '../../engine/relativeDates';
import { shapePath, sparkGeometry } from '../../engine/objects';
import { addAnomalies, applyAnalytics, addTrendAndForecast, clusterLabels } from './analytics';
import { useBigVisualQuery, useBigTotals } from './bigVisual';
import { bigColumnTotals, bigTotalsVersion } from '../../engine/bigStats';
import { maxOf, minOf } from '../../engine/safeMath';

const coarsePointer = () => { try { return !!window.matchMedia?.('(pointer: coarse)').matches; } catch { return false; } };

/** A slicer reads up to this many values, and lists this many at a time (the rest are found by searching). */
const SLICER_MAX = 100_000, SLICER_LIST = 500;

ChartJS.register(CategoryScale, LinearScale, LogarithmicScale, BarElement, LineElement, PointElement, ArcElement, Tooltip, Legend, Filler);

/** Chart text and gridline colours for the report theme. */
const chartColors = (t: ReportTheme) => ({ INK: mix(t.foreground, t.card, 0.18), MUTED: t.muted, GRID: t.grid });

/** Draws selective value labels on bars/points/slices when enabled. */
const valueLabels: Plugin = {
  id: 'meebiLabels',
  afterDatasetsDraw(chart, _args, opts: { enabled?: boolean; fmt?: (v: number, fmtIndex?: number) => string; ink?: string }) {
    if (!opts?.enabled || !opts.fmt) return;
    const ctx = chart.ctx;
    const INK = opts.ink ?? '#334155';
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
        const text = opts.fmt!(raw, (ds as { _fmtIndex?: number })._fmtIndex ?? 0);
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

/** Error bars (Power BI's analytics pane): a range above and below each bar or point. */
const errorBars: Plugin = {
  id: 'meebiErrorBars',
  afterDatasetsDraw(chart, _args, opts: { kind?: 'percent' | 'value' | 'stddev'; amount?: number; color?: string }) {
    if (!opts?.kind) return;
    const horizontal = (chart.options as { indexAxis?: string }).indexAxis === 'y';
    const scale = chart.scales[horizontal ? 'x' : 'y'];
    if (!scale) return;
    const ctx = chart.ctx;
    ctx.save(); ctx.strokeStyle = opts.color ?? '#334155'; ctx.lineWidth = 1.2;
    chart.data.datasets.forEach((ds, di) => {
      const meta = chart.getDatasetMeta(di);
      if (meta.hidden || (ds as { _noLabels?: boolean })._noLabels || ((ds as { yAxisID?: string }).yAxisID ?? 'y') !== 'y') return;
      const nums = (ds.data as unknown[]).filter((x): x is number => typeof x === 'number');
      const mean = nums.reduce((a, b) => a + b, 0) / (nums.length || 1);
      const sd = Math.sqrt(nums.reduce((a, b) => a + (b - mean) ** 2, 0) / Math.max(1, nums.length - 1));
      meta.data.forEach((el, i) => {
        const raw = ds.data[i];
        if (typeof raw !== 'number') return;
        const d = opts.kind === 'percent' ? Math.abs(raw) * (opts.amount ?? 10) / 100 : opts.kind === 'value' ? Math.abs(opts.amount ?? 0) : sd * (opts.amount ?? 1);
        if (!d) return;
        const p = el.tooltipPosition(true);
        const a = scale.getPixelForValue(raw - d), b = scale.getPixelForValue(raw + d), c = horizontal ? p.y ?? 0 : p.x ?? 0;
        ctx.beginPath();
        if (horizontal) { ctx.moveTo(a, c); ctx.lineTo(b, c); ctx.moveTo(a, c - 4); ctx.lineTo(a, c + 4); ctx.moveTo(b, c - 4); ctx.lineTo(b, c + 4); }
        else { ctx.moveTo(c, a); ctx.lineTo(c, b); ctx.moveTo(c - 4, a); ctx.lineTo(c + 4, a); ctx.moveTo(c - 4, b); ctx.lineTo(c + 4, b); }
        ctx.stroke();
      });
    });
    ctx.restore();
  },
};
ChartJS.register(errorBars);


/** A data point under the pointer: the filters that pick it out, and where the pointer is. */
export interface PointEvent { filters: VisualFilter[]; label: string; x: number; y: number }

export interface BodyProps {
  visual: Visual;
  filters: VisualFilter[];
  cross?: CrossFilter;
  onCross: (cf?: CrossFilter) => void;
  showTable?: boolean;
  /** right-click on a data point (drill-through menu) */
  onPointMenu?: (p: PointEvent) => void;
  /** pointer over a data point, or null when it leaves (tooltip pages) */
  onHoverPoint?: (p: PointEvent | null) => void;
  /** a click in another visual this one highlights instead of being filtered by (its filters) */
  highlight?: VisualFilter[];
  /** synchronous precomputed query result for print/export rendering */
  precomputedResult?: QueryResult | null;
  /** when true, disables animations and non-print features */
  forPrint?: boolean;
}

function VisualBodyInner(props: BodyProps) {
  const { visual: v } = props;
  if (v.type === 'text') return <TextVisual v={v} />;
  if (v.type === 'image') return <ImageVisual v={v} />;
  if (v.type === 'shape') return <ShapeVisual v={v} />;
  // buttons are drawn by the report canvas (ReportNav.tsx); elsewhere, such as a tooltip page, they are inert
  if (v.type === 'button') return <Placeholder v={v} text={v.format.text ?? ''} />;
  if (v.type === 'narrative') return <NarrativeVisual filters={props.filters} table={v.format.narrativeTable} />;
  if (v.type === 'slicer') return <SlicerVisual {...props} />;
  if (v.type === 'matrix') return <MatrixVisual {...props} />;
  if (v.type === 'decomposition') return <DecompositionVisual {...props} />;
  if (EXTRA_TYPES.includes(v.type)) return <ExtraVisual {...props} />;
  if (v.type === 'python' || v.type === 'rScript') return <ScriptVisual {...props} />;
  if (v.type === 'plugin') return <PluginVisualBody {...props} />;
  return <QueryVisual {...props} />;
}

export function VisualBody(props: BodyProps) {
  return (
    <VisualErrorBoundary visualTitle={props.visual.title || VISUAL_LABEL[props.visual.type]}>
      <VisualBodyInner {...props} />
    </VisualErrorBoundary>
  );
}

function Placeholder({ v, text }: { v: Visual; text?: string }) {
  return (
    <div className="flex h-full flex-col items-center justify-center px-4 text-center text-xs text-slate-400">
      <div className="mb-1 font-medium text-slate-500">{VISUAL_LABEL[v.type]}</div>
      {text ?? 'Select this visual, then add fields from the pane on the right.'}
    </div>
  );
}

/** Shown while a visual's numbers are being worked out, shaped like the visual that is coming. */
export function VisualSkeleton({ v }: { v: Visual }) {
  const bars = v.type === 'card' || v.type === 'multiCard' || v.type === 'gauge' || v.type === 'kpi' ? 0 : v.type === 'table' || v.type === 'matrix' || v.type === 'narrative' || v.type === 'slicer' ? -1 : 7;
  return (
    <div className="flex h-full flex-col justify-end gap-2 p-3" role="status" aria-label="Working out this visual">
      {bars === 0 && <div className="m-auto h-9 w-2/3 rounded-md mb-skeleton" />}
      {bars < 0 && Array.from({ length: 5 }, (_, i) => <div key={i} className="h-3 rounded mb-skeleton" style={{ width: `${92 - i * 11}%` }} />)}
      {bars > 0 && (
        <div className="flex h-full items-end gap-2">
          {Array.from({ length: bars }, (_, i) => <div key={i} className="flex-1 rounded-t mb-skeleton" style={{ height: `${30 + ((i * 37) % 60)}%` }} />)}
        </div>
      )}
    </div>
  );
}

/** A thin moving line over a visual whose numbers are being refreshed (it keeps its last picture). */
function Refreshing({ on }: { on: boolean }) {
  return on ? <div className="pointer-events-none absolute inset-x-0 top-0 z-10 h-0.5 overflow-hidden"><div className="mb-progress h-full w-1/3 bg-blue-500/70" /></div> : null;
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

/** True for a number format that shows a percent (0.0%), ignoring quoted text and escaped characters. */
export function isPercentFormat(fmt?: string): boolean {
  return !!fmt && fmt.replace(/"[^"]*"|\\./g, '').includes('%');
}

/** A card's short number: a measure formatted as a percent keeps its percent text (14.0%, not 0.14). */
function cardNumber(n: number, v: Visual, full: string): string {
  if (!v.format.numberFormat && /%\s*$/.test(full)) return full;
  return formatCompactNumber(n, v.format.displayUnits ?? 'auto', v.format.numberFormat);
}

function compactFmt(n: number, locale: string) {
  const opts = { notation: 'compact', maximumFractionDigits: 1 } as const;
  try { return new Intl.NumberFormat(locale, opts).format(n); } catch { /* an unusual locale tag such as en-US@posix */ }
  try { return new Intl.NumberFormat(undefined, opts).format(n); } catch { return String(n); }
}

function QueryVisual(props: BodyProps) {
  const { visual: v, filters, precomputedResult, forPrint } = props;
  const model = useStore(s => s.model);
  const locale = useStore(s => s.wb.settings.locale);
  const query = useVisualQuery(v, filters);
  const res = precomputedResult !== undefined ? precomputedResult : query.res;
  const pending = precomputedResult !== undefined ? false : query.pending;
  // cross-highlighting: the same query again with the click in the other visual added
  const hlOn = !forPrint && !!props.highlight?.length;
  const hl = useVisualQuery(v, hlOn ? [...filters, ...props.highlight!] : filters);
  // a stacked column and line chart split by a legend: its lines are worked out over the whole column
  const lineOn = v.type === 'comboStacked' && !!v.series && !!v.secondary?.length;
  const lines = useVisualQuery(lineOn ? { ...v, type: 'column', series: undefined, values: v.secondary!, secondary: [], tooltips: [] } : { ...v, type: 'text' }, filters);
  if (res === undefined) return <VisualSkeleton v={v} />;
  if (!res) return <Placeholder v={v} />;
  return <div className="relative h-full"><Refreshing on={pending || (hlOn && hl.pending)} /><QueryVisualBody {...props} res={res} hl={hlOn ? hl.res ?? undefined : undefined} lines={lineOn ? lines.res ?? undefined : undefined} model={model} locale={locale} /></div>;
}

function QueryVisualBody(props: BodyProps & { res: QueryResult; hl?: QueryResult; lines?: QueryResult; model: ReturnType<typeof useStore.getState>['model']; locale: string }) {
  const { visual: v, cross, onCross, showTable, onPointMenu, onHoverPoint, res, hl, lines, model, locale } = props;
  if (res.error) return <div className="flex h-full items-center justify-center gap-2 px-4 text-center text-xs text-amber-700"><AlertTriangle className="h-4 w-4 shrink-0" />{res.error}</div>;
  const allValues = queryValues(v);
  const fmts = allValues.map(f => model.fieldFormat(f) ?? '#,##0.##');
  const fmt = (x: Value, i = 0) => (x === null ? '' : formatValue(x, v.format.numberFormat || fmts[i]).text);
  // short axis and label text: a percent measure keeps its percent format (14.0%, not 0.1), others go compact (1.2K)
  const compact = (n: number, i = 0) => { const f = v.format.numberFormat || fmts[i]; return isPercentFormat(f) ? formatValue(n, f).text : compactFmt(n, locale); };

  const point = { onPointMenu, onHoverPoint };
  if (showTable || v.type === 'table') return <TableVisual v={v} res={res} fmt={fmt} labels={[...(hasMultiples(v) && v.type !== 'table' ? [model.fieldLabel(v.multiples!)] : []), ...v.category.map(c => model.fieldLabel(c)), ...(v.series && v.type !== 'table' ? [model.fieldLabel(v.series)] : []), ...allValues.map(f => model.fieldLabel(f))]} cross={cross} onCross={onCross} forPrint={props.forPrint} filters={props.filters} {...point} />;
  if (v.type === 'kpi' || (v.type === 'card' && (v.format.subKpis?.length ?? 0) > 0)) return <KpiVisual v={v} res={res} fmt={fmt} label={v.values[0] ? model.fieldLabel(v.values[0]) : ''} targetLabel={v.secondary?.[0] ? model.fieldLabel(v.secondary[0]) : ''} filters={props.filters} />;
  if (v.type === 'card') return <CardVisual v={v} value={res.totals[0]} compare={v.secondary?.length ? res.totals[1] : undefined} compareLabel={v.secondary?.[0] ? model.fieldLabel(v.secondary[0]) : ''} label={v.values[0] ? model.fieldLabel(v.values[0]) : ''} fmt={fmt} forPrint={props.forPrint} />;
  if (v.type === 'multiCard') {
    return (
      <div className="grid h-full grid-cols-[repeat(auto-fit,minmax(120px,1fr))] items-center gap-3 px-3">
        {v.values.map((f, i) => {
          const raw = res.totals[i];
          const text = isError(raw)
            ? (raw as { code: string }).code
            : raw === null
            ? '(blank)'
            : typeof raw === 'number'
            ? cardNumber(raw, v, fmt(raw, i))
            : fmt(raw, i);
          const fullText = typeof raw === 'number' ? fmt(raw, i) : text;
          return (
            <div key={i} className="min-w-0" title={typeof raw === 'number' ? `Full Value: ${fullText}` : undefined}>
              <div className="truncate text-2xl font-semibold tabular-nums" style={{ color: 'var(--rv-fg)' }}>
                {isError(raw) ? <span className="text-red-600">{(raw as { code: string }).code}</span> : text}
              </div>
              <div className="truncate text-xs" style={{ color: 'var(--rv-muted)' }}>{model.fieldLabel(f)}</div>
            </div>
          );
        })}
      </div>
    );
  }
  if (v.type === 'gauge') return <GaugeVisual v={v} res={res} fmt={fmt} label={model.fieldLabel(v.values[0])} forPrint={props.forPrint} />;
  if (!res.rows.length) return <Placeholder v={v} text="No data for the current filters." />;
  // values drawn as the points of the axis (a bridge, or the same figure for each period)
  const onAxis = valuesOnAxis(v, res, f => model.fieldLabel(f));
  if (onAxis) return <ChartVisual v={onAxis.v} res={onAxis.res} fmt={fmt} compact={compact} cross={undefined} onCross={() => undefined} forPrint={props.forPrint} />;
  if (v.type === 'goals') return <GoalsVisual v={v} res={res} fmt={fmt} labels={allValues.map(f => model.fieldLabel(f))} />;
  if (v.type === 'treemap') return <TreemapVisual v={v} res={res} fmt={fmt} cross={cross} onCross={onCross} {...point} />;
  if (hasMultiples(v)) return <MultiplesVisual v={v} res={res} fmt={fmt} compact={compact} cross={cross} onCross={onCross} forPrint={props.forPrint} {...point} />;
  if (v.category.length > 1 && LEVEL_DRILL.includes(v.type)) return <ChartVisual v={v} res={joinLevels(res)} hl={hl && joinLevels(hl)} lines={lines && joinLevels(lines)} fmt={fmt} compact={compact} cross={cross} onCross={onCross} forPrint={props.forPrint} {...point} />;
  return <ChartVisual v={v} res={res} hl={hl} lines={lines} fmt={fmt} compact={compact} cross={cross} onCross={onCross} forPrint={props.forPrint} {...point} />;
}

function CardVisual({ v, value, label, fmt, compare, compareLabel, forPrint }: { v: Visual; value: Value; label: string; fmt: (x: Value) => string; compare?: Value; compareLabel?: string; forPrint?: boolean }) {
  const theme = useReportTheme();
  const ref = useRef<HTMLDivElement>(null);
  const [width, setWidth] = useState(240);
  useEffect(() => {
    const el = ref.current; if (!el) return;
    const ro = new ResizeObserver(() => setWidth(el.clientWidth));
    ro.observe(el);
    return () => ro.disconnect();
  }, []);
  const text = isError(value)
    ? value.code
    : value === null
    ? '(blank)'
    : typeof value === 'number'
    ? cardNumber(value, v, fmt(value))
    : fmt(value);
  const fullVal = typeof value === 'number' ? fmt(value) : text;
  const effectiveWidth = forPrint ? Math.min(width, 160) : width;
  const max = forPrint ? (compare !== undefined ? 18 : 22) : (v.format.fontSize ?? 32);
  const size = Math.max(11, Math.min(max, (max * (effectiveWidth - 20) * 0.9) / Math.max(1, measure(text, `600 ${max}px "Inter Variable", Inter, system-ui, sans-serif`))));
  return (
    <div ref={ref} className="flex h-full flex-col items-center justify-center px-2 text-center min-w-0 overflow-hidden cursor-default select-none"
      title={typeof value === 'number' ? `Full Value: ${fullVal}` : undefined}>
      <div className="w-full truncate font-semibold tabular-nums" style={{ fontSize: size, color: theme.foreground, lineHeight: 1.25 }}>
        {isError(value) ? <span style={{ color: theme.bad }} title={value.detail}>{value.code}</span> : value === null ? '(blank)' : text}
      </div>
      <span className="sr-only">{label}</span>
      {typeof value === 'number' && typeof compare === 'number' && compare !== 0 && (() => {
        const d = (value - compare) / Math.abs(compare);
        const good = v.format.lowerIsBetter ? d <= 0 : d >= 0;
        return (
          <div className="mt-1 flex items-center justify-center gap-1 text-[11px] font-medium leading-none w-full truncate" style={{ color: good ? theme.good : theme.bad }}>
            {d >= 0 ? <TrendingUp className="h-3 w-3 shrink-0" /> : <TrendingDown className="h-3 w-3 shrink-0" />}
            <span className="truncate">{Math.abs(d * 100).toFixed(1)}% vs {compareLabel}</span>
          </div>
        );
      })()}
    </div>
  );
}

function GaugeVisual({ v, res, fmt, label, forPrint }: { v: Visual; res: QueryResult; fmt: (x: Value, i?: number) => string; label: string; forPrint?: boolean }) {
  const theme = useReportTheme();
  const val = typeof res.totals[0] === 'number' ? (res.totals[0] as number) : 0;
  const targetRaw = v.secondary?.length ? res.totals[1] : v.format.target;
  const target = typeof targetRaw === 'number' && targetRaw > 0 ? targetRaw : Math.max(val * 1.25, 1);
  const pct = Math.max(0, Math.min(1, val / target));
  const data: ChartData<'doughnut'> = { labels: [label, 'Remaining'], datasets: [{ data: [pct, 1 - pct], backgroundColor: [v.format.color ?? colorAt(0, theme.dataColors), theme.grid], borderWidth: 0 }] };
  return (
    <div className="relative h-full">
      <Doughnut data={data} options={{ responsive: true, maintainAspectRatio: false, rotation: -90, circumference: 180, cutout: '72%', plugins: { legend: { display: false }, tooltip: { enabled: false } }, animation: forPrint ? false : { duration: 300 } }} />
      <div className="pointer-events-none absolute inset-x-0 bottom-[18%] text-center">
        <div className="text-2xl font-semibold tabular-nums" style={{ color: theme.foreground }}>{fmt(val)}</div>
        <div className="text-xs" style={{ color: theme.muted }}>{Math.round(pct * 100)}% of {fmt(target, v.secondary?.length ? 1 : 0)}</div>
      </div>
    </div>
  );
}

/** Several fields on a chart's axis shown together ("expand all down one level"): one category per combination, labelled "Market Region". */
function joinLevels(res: QueryResult): QueryResult {
  return { ...res, rows: res.rows.map((r, i) => (r.keys.length > 1 ? { ...r, keys: [{ key: r.keys.map(k => k.key).join(LEVEL_SEP), label: r.keys.map(k => k.label).join(' '), sort: i }] } : r)) };
}

interface ChartProps {
  v: Visual; res: QueryResult; fmt: (x: Value, i?: number) => string; compact: (n: number, fmtIndex?: number) => string;
  cross?: CrossFilter; onCross: (cf?: CrossFilter) => void;
  onPointMenu?: (p: PointEvent) => void; onHoverPoint?: (p: PointEvent | null) => void;
  /** small multiples: the panel's own filter, a shared value axis, and a compact look */
  scope?: { field: FieldRef; key: string; label: string };
  axis?: { min: number; max: number };
  mini?: boolean;
  /** cross-highlighting: the part of each bar picked out by a click in another visual */
  hl?: QueryResult;
  /** a stacked column and line chart split by a legend: its line values per column */
  lines?: QueryResult;
  forPrint?: boolean;
}

function ChartVisual({ v, res, hl, lines, fmt, compact, cross, onCross, onPointMenu, onHoverPoint, scope, axis, mini, forPrint }: ChartProps) {
  const chartLabel = `${v.title || VISUAL_LABEL[v.type]} chart`; // the canvas is role=img: a screen reader needs its name
  const model = useStore(s => s.model);
  const theme = useReportTheme();
  const { INK, MUTED, GRID } = chartColors(theme);
  const palette = v.format.palette ?? theme.dataColors;
  const chartRef = useRef<ChartJS>(null);
  const hoverKey = useRef<string | null>(null);
  const categories: CatKey[] = [];
  const seen = new Set<string>();
  for (const r of res.rows) { const k = r.keys[0]?.key ?? 'all'; if (!seen.has(k)) { seen.add(k); categories.push(r.keys.length ? r.keys[0] : { key: 'all', label: 'Total', sort: 0 }); } }
  const catIndex = new Map(categories.map((c, i) => [c.key, i]));
  const labels = categories.map(c => c.label);
  // what is selected in this visual (in this panel, for small multiples)
  const sel = cross?.visualId === v.id ? cross : undefined;
  const catField = v.category[0];
  const inScope = !scope || !sel || sel.filters.some(f => fieldKey(f.field) === fieldKey(scope.field) && f.values.includes(scope.key));
  const catSel = sel && catField ? sel.filters.find(f => fieldKey(f.field) === fieldKey(catField)) : undefined;
  const crossKeys = sel ? (inScope && catSel ? new Set(catSel.values) : new Set<string>()) : null;
  const dim = (color: string, i: number) => (crossKeys && !crossKeys.has(categories[i]?.key) ? color + '55' : color);
  const num = (x: Value) => (typeof x === 'number' ? x : null);

  const horizontal = v.type === 'bar' || v.type === 'stackedBar' || v.type === 'percentBar' || v.type === 'funnel';
  const stacked = v.type === 'stackedBar' || v.type === 'stackedColumn' || v.type === 'percentColumn' || v.type === 'percentBar' || v.type === 'stackedArea' || v.type === 'percentArea' || v.type === 'comboStacked';
  // 100% charts: each column (or bar, or point of an area) adds up to 100
  const pct = v.type === 'percentColumn' || v.type === 'percentBar' || v.type === 'percentArea';
  const isArea = v.type === 'area' || v.type === 'stackedArea' || v.type === 'percentArea';
  const combo = v.type === 'combo' || v.type === 'comboStacked';
  // extra values shown on hover (the Tooltips well), one row of the result each
  const tipFields = TOOLTIP_TYPES.includes(v.type) ? v.tooltips ?? [] : [];
  const tipStart = queryValues(v).length - tipFields.length;
  // index of a chart element to the category key it shows (pie folds small slices into Other)
  let keyAt = (i: number): string | undefined => categories[i]?.key;

  // an expanded axis (Market and Region together) carries one key per level
  const keyFilters = (key: string): VisualFilter[] => (key.includes(LEVEL_SEP) ? key.split(LEVEL_SEP).map((k, i) => ({ field: v.category[i], values: [k] })) : catField ? [{ field: catField, values: [key] }] : []);
  const pointFilters = (key: string): VisualFilter[] => [...(scope ? [{ field: scope.field, values: [scope.key] }] : []), ...keyFilters(key)];
  const labelOf = (key: string) => [scope?.label, categories[catIndex.get(key) ?? -1]?.label].filter(Boolean).join(', ');

  const onClick = (idx: number | null, multi: boolean) => {
    const key = idx === null ? undefined : keyAt(idx);
    if (key === undefined || !catField) { onCross(undefined); return; }
    if (scope) {
      const same = crossKeys?.size === 1 && crossKeys.has(key) && inScope;
      onCross(same ? undefined : { visualId: v.id, filters: pointFilters(key).map(f => ({ field: f.field, values: f.values! })) });
      return;
    }
    if (key.includes(LEVEL_SEP)) { const same = crossKeys?.size === 1 && crossKeys.has(key.split(LEVEL_SEP)[0]) && cross?.filters.length === v.category.length && cross.filters.every((f, i) => f.values?.[0] === key.split(LEVEL_SEP)[i]); onCross(same ? undefined : { visualId: v.id, filters: keyFilters(key).map(f => ({ field: f.field, values: f.values! })) }); return; }
    onCross(toggleSelection(cross, v.id, catField, key, multi));
  };
  const hover = (idx: number | null, e?: MouseEvent) => {
    if (!onHoverPoint) return;
    const key = idx === null ? null : keyAt(idx) ?? null;
    if (key === hoverKey.current && key !== null && e) { onHoverPoint({ filters: pointFilters(key), label: labelOf(key), x: e.clientX, y: e.clientY }); return; }
    hoverKey.current = key;
    onHoverPoint(key !== null && e && catField ? { filters: pointFilters(key), label: labelOf(key), x: e.clientX, y: e.clientY } : null);
  };
  const onContextMenu = (e: React.MouseEvent) => {
    if (!onPointMenu || !catField) return;
    const chart = chartRef.current;
    const els = chart?.getElementsAtEventForMode(e.nativeEvent, 'nearest', { intersect: true }, false) ?? [];
    const key = els.length ? keyAt(els[0].index) : undefined;
    if (key === undefined) return;
    e.preventDefault();
    onPointMenu({ filters: pointFilters(key), label: labelOf(key), x: e.clientX, y: e.clientY });
  };
  const tooltipOn = !v.format.tooltipPage;

  let chart: JSX.Element;
  // what the chart leaves out, said under it (never silently)
  const notes: string[] = [...(res.notes ?? [])];
  let footer: JSX.Element | null = null;
  const tooltipLabel = (label: string, value: number, i = 0) => `${label}: ${fmt(value, i)}`;
  const tipLines = (i: number | undefined): string[] => {
    if (!tipFields.length || i === undefined) return [];
    const key = keyAt(i);
    const row = res.rows.find(r => (r.keys[0]?.key ?? 'all') === key);
    return row ? tipFields.map((f, j) => `${model.fieldLabel(f)}: ${fmt(row.values[tipStart + j] ?? null, tipStart + j)}`) : [];
  };
  const baseOpts = (): ChartOptions<'bar' | 'line'> => ({
    responsive: true, maintainAspectRatio: false, animation: forPrint ? false : { duration: 250 },
    indexAxis: horizontal ? 'y' : 'x',
    // leave room for value labels outside the bars
    layout: { padding: v.format.showLabels ? (horizontal ? { right: 44 } : { top: 16 }) : 0 },
    // a finger cannot hover or hit a small point exactly: on touch screens the nearest point answers a tap
    interaction: { mode: v.type === 'line' || isArea ? 'index' : 'nearest', intersect: v.type !== 'line' && !isArea && !coarsePointer() },
    onClick: (e, els) => { const ne = e.native as MouseEvent | null; onClick(els.length ? els[0].index : null, !!(ne && (ne.ctrlKey || ne.metaKey))); },
    onHover: (e, els) => { const t = e.native?.target as HTMLElement | undefined; if (t) t.style.cursor = els.length && v.category.length ? 'pointer' : 'default'; hover(els.length ? els[0].index : null, e.native as MouseEvent); },
    plugins: {
      legend: { display: false, position: 'bottom', labels: { boxWidth: 10, boxHeight: 10, usePointStyle: true, color: INK, font: { size: 11 } } },
      tooltip: { enabled: tooltipOn, backgroundColor: '#0f172a', padding: 8, cornerRadius: 6, titleFont: { size: 12 }, bodyFont: { size: 12 }, callbacks: { label: c => tooltipLabel(c.dataset.label ?? '', (c.dataset as { _labelValues?: number[] })._labelValues?.[c.dataIndex] ?? (typeof c.raw === 'number' ? c.raw : Array.isArray(c.raw) ? (c.raw as number[])[1] - (c.raw as number[])[0] : 0), (c.dataset as { _fmtIndex?: number })._fmtIndex ?? 0), afterBody: items => tipLines(items[0]?.dataIndex) } },
      meebiLabels: { enabled: !!v.format.showLabels, ink: INK, fmt: (n: number, i = 0) => (pct ? `${Math.round(n)}%` : compact(n, i)) },
      meebiErrorBars: stacked || mini ? {} : { ...(v.format.errorBars ?? {}), color: INK },
    } as ChartOptions<'bar'>['plugins'],
    scales: {
      x: { stacked, grid: { display: horizontal, color: GRID }, border: { display: false }, ticks: { color: MUTED, font: { size: mini ? 10 : 11 }, maxRotation: 45, autoSkip: true, ...(horizontal ? { callback: (val: string | number) => compact(Number(val)) } : {}) }, ...(horizontal && axis ? { min: axis.min, max: axis.max } : {}), ...(pct && horizontal ? { max: 100 } : {}) },
      y: { stacked, grid: { display: !horizontal, color: GRID }, border: { display: false }, ticks: { color: MUTED, font: { size: mini ? 10 : 11 }, maxTicksLimit: mini ? 4 : undefined, callback: horizontal ? function (this: { getLabelForValue(n: number): string }, val: string | number) { const s = this.getLabelForValue(Number(val)); return shortLabel(s); } : (val: string | number) => compact(Number(val)) }, beginAtZero: true, max: pct && !horizontal ? 100 : !horizontal && axis ? axis.max : undefined, ...(!horizontal && axis && axis.min < 0 ? { min: axis.min } : {}) },
    },
  });

  if (v.type === 'pie' || v.type === 'donut') {
    const raw = categories.map(c => num(res.rows.find(r => r.keys[0]?.key === c.key)?.values[0] ?? null) ?? 0);
    // a pie shows parts of a positive whole: a loss has no slice (Chart.js would draw it as a gain)
    const below = raw.map((x, i) => (x < 0 ? i : -1)).filter(i => i >= 0);
    if (below.length) notes.push(`${below.length} item${below.length > 1 ? 's are' : ' is'} below zero and not shown (${below.slice(0, 3).map(i => labels[i]).join(', ')}${below.length > 3 ? '…' : ''}): a pie can only show parts of a positive total. Use a bar chart to see them.`);
    const vals = raw.map(x => Math.max(0, x));
    // fold beyond 8 slices into Other so colours never cycle
    let lbls = labels, data = vals;
    const order = vals.map((_x, i) => i).sort((a, b) => vals[b] - vals[a]);
    const folded = vals.length > 8;
    if (folded) {
      lbls = [...order.slice(0, 7).map(i => labels[i]), 'Other'];
      data = [...order.slice(0, 7).map(i => vals[i]), order.slice(7).reduce((a, i) => a + vals[i], 0)];
    }
    const sliceToCat = (i: number) => (folded ? (i === 7 ? -1 : order[i]) : i);
    keyAt = i => { const c = sliceToCat(i); return c < 0 ? undefined : categories[c]?.key; };
    const d: ChartData<'doughnut'> = { labels: lbls, datasets: [{ label: model.fieldLabel(v.values[0]), data, backgroundColor: data.map((_, i) => (sliceToCat(i) < 0 ? '#9ca3af' : dim(colorAt(i, palette), sliceToCat(i)))), borderColor: theme.card, borderWidth: 2 }] };
    const opts: ChartOptions<'doughnut'> = {
      responsive: true, maintainAspectRatio: false, animation: forPrint ? false : { duration: 250 }, cutout: v.type === 'donut' ? '60%' : 0,
      onClick: (e, els) => { const ne = e.native as MouseEvent | null; onClick(els.length ? els[0].index : null, !!(ne && (ne.ctrlKey || ne.metaKey))); },
      onHover: (e, els) => hover(els.length ? els[0].index : null, e.native as MouseEvent),
      plugins: {
        legend: { display: v.format.showLegend !== false && !mini, position: 'right', labels: { boxWidth: 10, boxHeight: 10, usePointStyle: true, color: INK, font: { size: 11 } } },
        tooltip: { enabled: tooltipOn, backgroundColor: '#0f172a', callbacks: { label: c => { const tot = data.reduce((a, b) => a + b, 0); return `${c.label}: ${fmt(c.raw as number)} (${tot ? Math.round(((c.raw as number) / tot) * 1000) / 10 : 0}%)`; } } },
        meebiLabels: { enabled: !!v.format.showLabels, ink: INK, fmt: (n: number) => compact(n) },
      } as ChartOptions<'doughnut'>['plugins'],
    };
    chart = <Doughnut ref={chartRef as never} aria-label={chartLabel} data={d} options={opts} />;
  } else if (v.type === 'scatter') {
    // Size well: the bubble's area follows the value; Legend well: one colour per value of that field
    const sizeAt = v.size ? 2 : -1;
    const sizes = sizeAt >= 0 ? res.rows.map(r => Math.abs(num(r.values[sizeAt]) ?? 0)) : [];
    const maxSize = Math.max(1e-9, ...sizes);
    const radius = (i: number) => (sizeAt >= 0 ? Math.max(3, 18 * Math.sqrt(sizes[i] / maxSize)) : 5);
    // a point needs both numbers: a blank is not 0, so rows missing one are left off (and counted)
    const pts = res.rows.map((r, i) => ({ x: num(r.values[0]), y: num(r.values[1]), label: r.keys.map(k => k.label).join(' / '), r: radius(i), row: i }))
      .filter((p): p is { x: number; y: number; label: string; r: number; row: number } => p.x !== null && p.y !== null)
      .filter(p => !(v.format.logX && p.x <= 0) && !(v.format.logY && p.y <= 0));
    const blanks = res.rows.filter(r => num(r.values[0]) === null || num(r.values[1]) === null).length;
    if (blanks) notes.push(`${blanks} point${blanks > 1 ? 's are' : ' is'} missing an x or y value and ${blanks > 1 ? 'are' : 'is'} not drawn (a blank is not 0).`);
    const nonPos = res.rows.filter(r => { const x = num(r.values[0]), y = num(r.values[1]); return x !== null && y !== null && ((v.format.logX && x <= 0) || (v.format.logY && y <= 0)); }).length;
    if (nonPos) notes.push(`${nonPos} point${nonPos > 1 ? 's are' : ' is'} zero or below and cannot sit on a log scale, so ${nonPos > 1 ? 'they are' : 'it is'} not drawn.`);
    const groups = v.series && res.seriesKeys.length ? res.seriesKeys.slice(0, 12) : null;
    if (groups && res.seriesKeys.length > 12) {
      const hidden = res.rows.filter(r => r.series && !groups.some(g => g.key === r.series!.key)).length;
      notes.push(`Only the first 12 ${model.fieldLabel(v.series!)} groups are drawn: ${hidden} point${hidden === 1 ? '' : 's'} in ${res.seriesKeys.length - 12} more group${res.seriesKeys.length - 12 === 1 ? '' : 's'} are left off. Filter the groups to see them.`);
    }
    const cl = mini || groups ? null : clusterLabels(v, pts);
    const order: number[] = [];
    const sets = groups
      ? groups.map((g, gi) => { const mine = pts.filter(p => res.rows[p.row].series?.key === g.key); order.push(...mine.map(p => p.row)); return { label: g.label, data: mine, backgroundColor: mine.map(p => dim(colorAt(gi, palette), catIndex.get(res.rows[p.row].keys[0]?.key) ?? p.row) + 'bb'), borderColor: theme.card, borderWidth: 1, pointRadius: mine.map(p => p.r), pointHoverRadius: mine.map(p => p.r + 2) }; })
      : [{ label: model.fieldLabel(v.category[0] ?? {}), data: pts, backgroundColor: res.rows.map((r, i) => dim(colorAt(cl ? cl[i] : 0, palette), catIndex.get(r.keys[0]?.key) ?? i) + (sizeAt >= 0 ? '99' : 'cc')), borderColor: theme.card, borderWidth: 1, pointRadius: pts.map(p => p.r), pointHoverRadius: pts.map(p => p.r + 2) }];
    keyAt = groups ? (i => res.rows[order[i]]?.keys[0]?.key) : (i => res.rows[i]?.keys[0]?.key);
    const d = { datasets: sets };
    const offsets = sets.map((_, k) => sets.slice(0, k).reduce((a, x) => a + x.data.length, 0));
    const flat = (el: { index: number; datasetIndex: number }) => offsets[el.datasetIndex] + el.index;
    const sOpts: ChartOptions<'scatter'> = {
      responsive: true, maintainAspectRatio: false, animation: forPrint ? false : { duration: 250 },
      plugins: { legend: { display: !!groups && v.format.showLegend !== false && !mini, position: 'bottom', labels: { boxWidth: 10, boxHeight: 10, usePointStyle: true, color: INK, font: { size: 11 } } }, tooltip: { enabled: tooltipOn, backgroundColor: '#0f172a', callbacks: { label: c => { const p = c.raw as { x: number; y: number; label: string; row: number }; const row = res.rows[p.row]; return [`${p.label}${groups && row?.series ? ` (${row.series.label})` : ''}: ${fmt(p.x, 0)}, ${fmt(p.y, 1)}${cl ? ` (cluster ${cl[c.dataIndex] + 1})` : ''}`, ...(sizeAt >= 0 && row ? [`${model.fieldLabel(v.size!)}: ${fmt(row.values[sizeAt] ?? null, sizeAt)}`] : []), ...(row ? tipFields.map((f, j) => `${model.fieldLabel(f)}: ${fmt(row.values[tipStart + j] ?? null, tipStart + j)}`) : [])]; } } } },
      scales: { x: { title: { display: true, text: model.fieldLabel(v.values[0] ?? {}), color: MUTED }, grid: { color: GRID }, ticks: { color: MUTED, callback: val => compact(Number(val), 0) } }, y: { title: { display: true, text: model.fieldLabel(v.secondary?.[0] ?? {}), color: MUTED }, grid: { color: GRID }, ticks: { color: MUTED, callback: val => compact(Number(val), 1) } } },
      onClick: (e, els) => { const ne = e.native as MouseEvent | null; onClick(els.length ? flat(els[0]) : null, !!(ne && (ne.ctrlKey || ne.metaKey))); },
      onHover: (e, els) => hover(els.length ? flat(els[0]) : null, e.native as MouseEvent),
    };
    if (!mini) applyAnalytics(sOpts as never, v, { x: pts.map(p => p.x), y: pts.map(p => p.y) }, 'y', n => compact(n, 1));
    // Power BI's scatter analytics: trend line, ratio line, symmetry shading, log axes, category labels
    const extras = mini ? null : scatterExtras(v, pts);
    if (extras) for (const ln of extras.lines) (d.datasets as unknown[]).push({ type: 'line', label: ln.label, data: ln.pts, showLine: true, pointRadius: 0, borderColor: ln.color, borderWidth: 2, borderDash: ln.dash, fill: false, _noLegend: true, order: -1 });
    if (extras) ((sOpts.plugins as Record<string, unknown>).tooltip as { filter?: unknown }).filter = (it: { dataset: { type?: string } }) => it.dataset.type !== 'line';
    // log axes: labels at 1, 2 and 5 of each power of ten only, so they do not run together
    const logTick = (val: string | number) => { const n = Number(val); if (!(n > 0)) return ''; const m = Math.round((n / 10 ** Math.floor(Math.log10(n))) * 100) / 100; return m === 1 || m === 2 || m === 5 ? compact(n) : ''; };
    for (const ax of [v.format.logX ? 'x' : '', v.format.logY ? 'y' : ''].filter(Boolean)) { const sc = sOpts.scales![ax] as { type?: string; ticks?: Record<string, unknown> }; sc.type = 'logarithmic'; sc.ticks = { ...sc.ticks, callback: logTick, autoSkip: false }; }
    (sOpts.plugins as Record<string, unknown>).meebiScatter = { symmetry: !!v.format.symmetry && !mini, labels: !!v.format.showLabels && !mini, ink: INK, above: theme.good, below: theme.bad, names: pts.map(p => p.label) };
    chart = <Scatter ref={chartRef as never} aria-label={chartLabel} data={d} options={sOpts} plugins={[SCATTER_PLUGIN as never]} />;
    if (cl) {
      const sizes = new Map<number, number>();
      cl.forEach(c => sizes.set(c, (sizes.get(c) ?? 0) + 1));
      footer = <div className="flex flex-wrap gap-x-3 px-3 pb-1 text-[11px]" style={{ color: MUTED }}>{[...sizes.entries()].sort((a, b) => a[0] - b[0]).map(([c, n]) => <span key={c} className="flex items-center gap-1"><span className="h-2.5 w-2.5 rounded-full" style={{ background: colorAt(c, palette) }} />Cluster {c + 1} ({n})</span>)}</div>;
    }
  } else if (v.type === 'waterfall') {
    let run = 0;
    const floats: [number, number][] = [], raw: number[] = [], colors: string[] = [];
    categories.forEach((c, i) => {
      const x = num(res.rows.find(r => r.keys[0]?.key === c.key)?.values[0] ?? null) ?? 0;
      floats.push([run, run + x]); raw.push(x); run += x;
      colors.push(dim(x >= 0 ? theme.good : theme.bad, i));
    });
    floats.push([0, run]); raw.push(run); colors.push(colorAt(0, palette));
    const d = { labels: [...labels, 'Total'], datasets: [{ label: model.fieldLabel(v.values[0]), data: floats, _labelValues: raw, backgroundColor: colors, borderRadius: 4, borderSkipped: false } as never] };
    chart = <Bar ref={chartRef as never} aria-label={chartLabel} data={d} options={baseOpts() as ChartOptions<'bar'>} />;
  } else if (v.type === 'funnel') {
    const vals = categories.map(c => num(res.rows.find(r => r.keys[0]?.key === c.key)?.values[0] ?? null) ?? 0);
    const max = Math.max(...vals, 1);
    const d = { labels, datasets: [{ label: model.fieldLabel(v.values[0]), data: vals.map(x => [(max - x) / 2, (max + x) / 2]), _labelValues: vals, backgroundColor: vals.map((_, i) => dim(v.format.color ?? colorAt(0, palette), i)), borderRadius: 4, borderSkipped: false } as never] };
    const o = baseOpts() as ChartOptions<'bar'>;
    (o.scales!.x as { display?: boolean }).display = false;
    chart = <Bar ref={chartRef as never} aria-label={chartLabel} data={d} options={o} />;
  } else {
    // bar / column / stacked / line / area / combo
    type DS = { label: string; data: (number | null)[]; _fmtIndex: number; _labelValues?: number[]; type?: 'bar' | 'line'; _color?: string };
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
      const vals = combo ? [...v.values, ...(v.secondary ?? [])] : v.values;
      datasets = vals.map((f, vi) => ({ label: model.fieldLabel(f), _fmtIndex: vi, type: combo ? (vi < v.values.length ? 'bar' : 'line') : undefined, data: categories.map(c => num(res.rows.find(r => (r.keys[0]?.key ?? 'all') === c.key)?.values[vi] ?? null)) }));
    }
    // a stacked column and line chart split by a legend: the stacks above, its lines over the whole column
    if (v.type === 'comboStacked' && v.series && v.secondary?.length) {
      const lr = lines;
      datasets.push(...v.secondary.map((f, li) => ({ label: model.fieldLabel(f), _fmtIndex: v.values.length + li, type: 'line' as const, data: categories.map(c => num(lr?.rows.find(r => (r.keys[0]?.key ?? 'all') === c.key)?.values[li] ?? null)) })));
    }
    if (pct) {
      const totals = categories.map((_, i) => datasets.reduce((a, d) => a + Math.abs(d.data[i] ?? 0), 0));
      datasets = datasets.map(d => ({ ...d, _labelValues: d.data.map(x => x ?? 0), data: d.data.map((x, i) => (totals[i] ? ((x ?? 0) / totals[i]) * 100 : 0)) }));
    }
    const isLine = v.type === 'line' || isArea;
    // lines of a combo chart get their own axis on the right (a % beside sales would lie flat)
    const ownAxis = combo && datasets.some(d => d.type === 'line') && datasets.some(d => d.type !== 'line');
    const vary = !!v.format.varyColors;
    const customColors = v.format.customColors ?? {};
    const styled = datasets.map((d, i) => {
      const color = datasets.length === 1 && v.format.color ? v.format.color : d.label === 'Other' ? '#9ca3af' : colorAt(i, palette);
      const asLine = isLine || d.type === 'line';
      const singleBar = datasets.length === 1 && !asLine;
      const barColors = singleBar && vary
        ? categories.map((c, ci) => {
            const lbl = c.label ?? labels[ci] ?? '';
            const custom = customColors[lbl] || customColors[c.key];
            const base = custom || colorAt(ci, palette);
            return dim(base, ci);
          })
        : categories.map((c, ci) => {
            const lbl = c.label ?? labels[ci] ?? '';
            const custom = customColors[lbl] || customColors[c.key];
            return dim(custom || color, ci);
          });
      return asLine
        ? { ...d, type: 'line' as const, ...(ownAxis && d.type === 'line' ? { yAxisID: 'y1', order: 0 } : {}), borderColor: color, backgroundColor: isArea ? color + (stacked ? '99' : '33') : color, fill: isArea ? (stacked ? (i === 0 ? 'origin' : '-1') : 'origin') : false, tension: 0.25, borderWidth: 2, pointRadius: categories.length > 40 || mini ? 0 : 3, pointHoverRadius: 5, pointBackgroundColor: crossKeys ? categories.map((_, ci) => dim(color, ci)) : color, _noLabels: datasets.length > 1 }
        : { ...d, type: 'bar' as const, backgroundColor: barColors, borderRadius: 4, borderSkipped: 'start' as const, maxBarThickness: 48, categoryPercentage: 0.8, barPercentage: 0.9, borderColor: theme.card, borderWidth: stacked ? { top: 2 } : 0 };
    });
    // cross-highlighting: the whole bar faint behind the part that matches the click elsewhere
    const highlighted = !!hl && styled.length === 1 && styled[0].type === 'bar' && !pct;
    if (highlighted) {
      const full = styled[0] as Extract<typeof styled[number], { type: 'bar' }>;
      const color = datasets.length === 1 && v.format.color ? v.format.color : colorAt(0, palette);
      const part = categories.map(c => num(hl!.rows.find(r => (r.keys[0]?.key ?? 'all') === c.key)?.values[0] ?? null));
      styled[0] = { ...full, backgroundColor: categories.map(() => color + '40'), grouped: false, order: 2 } as typeof full;
      styled.push({ ...full, label: `${full.label} (highlighted)`, data: part, backgroundColor: categories.map(() => color), grouped: false, order: 1, _noLabels: true } as typeof full);
    }
    // linear trend line, and a forecast with its confidence band (single series)
    const trendable = !v.series && datasets.length >= 1 && !stacked && !pct && !mini;
    if (trendable && (v.format.trend || v.format.forecast)) addTrendAndForecast(v, datasets[0].data, styled, labels, categories[categories.length - 1]?.key, n => futureLabel(categories[categories.length - 1], n), { line: v.format.color ?? colorAt(0, palette), muted: MUTED });
    if (trendable && isLine && v.format.anomalies) {
      const found = addAnomalies(v, datasets[0].data, styled, labels, categories[categories.length - 1]?.key, n => compact(n), v.format.color ?? colorAt(0, palette));
      notes.push(found.length ? `Anomalies: ${found.join('; ')}.` : 'No anomalies: every point is inside its expected range.');
    }
    const opts = baseOpts();
    (opts.plugins!.legend as { display: boolean }).display = v.format.showLegend !== false && styled.length > 1 && !mini && !highlighted;
    if (isLine) (opts.scales!.x as { grid: { display: boolean } }).grid.display = false;
    if (pct) (opts.scales![horizontal ? 'x' : 'y'] as { ticks: { callback: (x: string | number) => string } }).ticks.callback = x => `${x}%`;
    if (ownAxis) {
      const li = datasets.findIndex(d => d.type === 'line');
      (opts.scales as Record<string, unknown>).y1 = { position: 'right', stacked: false, grid: { display: false }, border: { display: false }, beginAtZero: true, ticks: { color: MUTED, font: { size: mini ? 10 : 11 }, maxTicksLimit: mini ? 4 : undefined, callback: (val: string | number) => fmt(Number(val), datasets[li]?._fmtIndex ?? 0) } };
    }
    if (!mini) applyAnalytics(opts, v, { y: stacked ? categories.map((_, i) => datasets.reduce((a, d) => a + (d.type === 'line' && combo ? 0 : d.data[i] ?? 0), 0)) : datasets.filter(d => !ownAxis || d.type !== 'line').flatMap(d => d.data.filter((x): x is number => x !== null)) }, horizontal ? 'x' : 'y', n => (pct ? `${Math.round(n)}%` : compact(n)));
    const d = { labels, datasets: styled } as unknown as ChartData<'bar'>;
    // a dataset that turns from bars to a line (a field moved between wells) needs a fresh chart
    const shape = styled.map(x => x.type).join() + (ownAxis ? '|y1' : '');
    chart = isLine ? <Line key={shape} ref={chartRef as never} aria-label={chartLabel} data={d as unknown as ChartData<'line'>} options={opts as ChartOptions<'line'>} /> : <Bar key={shape} ref={chartRef as never} aria-label={chartLabel} data={d} options={opts as ChartOptions<'bar'>} />;
  }
  return (
    <div className="flex h-full flex-col">
      <div className="relative min-h-0 flex-1 px-2 pb-1" onContextMenu={onContextMenu} onMouseLeave={() => { hoverKey.current = null; onHoverPoint?.(null); }}>{chart}</div>
      {footer}
      {res.truncated && <div className="px-3 pb-1 text-xs font-medium text-amber-700" role="note">Only the first 5,000 groups are drawn, so the chart does not add up to the totals. Add a filter or Top N to see the rest.</div>}
      {notes.map(n => <div key={n} className="px-3 pb-1 text-xs text-amber-700" role="note">{n}</div>)}
    </div>
  );
}

/** One small chart per value of the "small multiples" field, on a shared axis so they compare fairly. */
function MultiplesVisual(props: Omit<ChartProps, 'scope' | 'axis' | 'mini'>) {
  const { v, res } = props;
  const model = useStore(s => s.model);
  const theme = useReportTheme();
  const split = useMemo(() => splitMultiples(res, 12), [res]);
  if (!split.panels.length) return <Placeholder v={v} text="No data for the current filters." />;
  const n = split.panels.length;
  const cols = Math.max(1, Math.min(n, v.format.multiplesCols || Math.ceil(Math.sqrt(n * 1.6))));
  const shared = v.type === 'pie' || v.type === 'donut' || v.type === 'percentColumn' ? undefined : { min: split.yMin < 0 ? -niceMax(-split.yMin) : 0, max: split.yMax > 0 ? niceMax(split.yMax) : 1 };
  return (
    <div className="flex h-full flex-col">
      <div className="grid min-h-0 flex-1 gap-x-2 gap-y-1 px-2" style={{ gridTemplateColumns: `repeat(${cols}, minmax(0, 1fr))`, gridAutoRows: `minmax(0, 1fr)` }}>
        {split.panels.map(p => (
          <div key={p.key.key} className="flex min-h-0 min-w-0 flex-col rounded-md" style={{ border: `1px solid ${theme.grid}` }}>
            <div className="truncate px-2 pt-1 text-[11px] font-semibold" style={{ color: theme.foreground }} title={p.key.label}>{p.key.label}</div>
            <div className="min-h-0 flex-1">
              <ChartVisual {...props} v={{ ...v, format: { ...v.format, showLabels: v.format.showLabels && n <= 4 } }} res={p.res} scope={{ field: v.multiples!, key: p.key.key, label: p.key.label }} axis={shared} mini />
            </div>
          </div>
        ))}
      </div>
      {split.hidden > 0 && <div className="px-3 pb-1 text-[10px]" style={{ color: theme.muted }}>Showing the largest 12 of {(n + split.hidden).toLocaleString()} {model.fieldLabel(v.multiples!)} values. Add a filter to see others.</div>}
    </div>
  );
}

/**
 * Background colour scale, diverging colours (red below zero, green above) and data bars for a
 * number cell, from its column's range. A rule set for one column by name (conditional formatting
 * on "% Late Deliveries") wins over the visual's own.
 */
function cellDecor(v: Visual, x: Value, range: readonly [number, number] | undefined, color: string, bad: string, label?: string, good = '#16a34a'): CSSProperties | undefined {
  if (typeof x !== 'number' || !range) return undefined;
  const [lo, hi] = range;
  const rules = v.format.cfColumns;
  const own = label && rules ? rules[label] ?? Object.entries(rules).find(([k]) => k.toLowerCase() === label.toLowerCase())?.[1] : undefined;
  const mode = own ?? (rules && Object.keys(rules).length ? undefined : v.format.dataBars ? 'bars' : v.format.colorScale ? (v.format.diverging ? 'diverging' : 'scale') : v.format.diverging ? 'diverging' : undefined);
  const alpha = (t: number) => Math.round(Math.max(0, Math.min(1, t)) * 255).toString(16).padStart(2, '0');
  if (mode === 'bars') {
    const span = Math.max(Math.abs(lo), Math.abs(hi)) || 1;
    const neg = Math.min(0, lo) < 0;
    const w = (Math.abs(x) / span) * (neg ? 50 : 100);
    const c = x < 0 ? bad : color;
    // bars grow right from the left edge, or both ways from the middle when there are negatives
    const start = neg ? (x < 0 ? 50 - w : 50) : 0;
    return { backgroundImage: `linear-gradient(to right, transparent ${start}%, ${c}40 ${start}%, ${c}40 ${start + w}%, transparent ${start + w}%)` };
  }
  if (mode === 'diverging') {
    const t = x < 0 ? (lo < 0 ? x / lo : 0) : hi > 0 ? x / hi : 0;
    return { background: `${x < 0 ? bad : good}${alpha(0.08 + t * 0.5)}` };
  }
  if (mode === 'scale') {
    const t = hi === lo ? 0.5 : (x - lo) / (hi - lo);
    return { background: `${color}${alpha(0.06 + t * 0.5)}` };
  }
  return undefined;
}


/**
 * Print fit for tables: shrinks a wide table to the box width (never cuts columns) and shows as
 * many rows as fit the box height, instead of a fixed count that cuts or leaves blank space.
 */
const PRINT_ROW_CAP = 400;
/** `key` and `key2` are compared one by one: pass the values themselves, never a new array of them (that reset the fit on every render, in a loop). */
function usePrintFit(enabled: boolean, total: number, key: unknown, key2?: unknown) {
  const box = useRef<HTMLDivElement>(null);
  const table = useRef<HTMLTableElement>(null);
  const [fit, setFit] = useState({ limit: Math.min(total, PRINT_ROW_CAP), scale: 1 });
  const passes = useRef(0);
  useEffect(() => {
    passes.current = 0;
    const limit = Math.min(total, PRINT_ROW_CAP);
    setFit(f => (f.limit === limit && f.scale === 1 ? f : { limit, scale: 1 }));
  }, [total, key, key2]);
  useLayoutEffect(() => {
    if (!enabled || !box.current || !table.current || passes.current > 4) return;
    const b = box.current, t = table.current;
    const cw = b.clientWidth, ch = b.clientHeight;
    if (!cw || !ch) return;
    const tw = t.scrollWidth, th = t.offsetHeight;
    const scale = Math.max(0.4, Math.min(1, cw / Math.max(1, tw)));
    const body = t.tBodies[0];
    const shown = body?.rows.length ?? 0;
    let limit = fit.limit;
    if (shown > 0 && body) {
      const rowH = body.offsetHeight / shown;
      const fixed = th - body.offsetHeight;
      const room = ch / scale - fixed;
      let n = Math.floor(room / rowH);
      if (n < total) n = Math.floor((room - 18) / rowH); // leave room for the "first N of M" note
      limit = Math.max(1, Math.min(total, PRINT_ROW_CAP, n));
    }
    if (limit !== fit.limit || Math.abs(scale - fit.scale) > 0.005) { passes.current++; setFit({ limit, scale }); }
  });
  const style: CSSProperties | undefined = enabled && fit.scale < 1 ? { transform: `scale(${fit.scale})`, transformOrigin: 'top left', width: `${100 / fit.scale}%` } : undefined;
  return { box, table, limit: enabled ? fit.limit : Infinity, style };
}

export function TableVisual({ v, res, fmt, labels, cross, onCross, onPointMenu, onHoverPoint, forPrint, filters }: { filters?: VisualFilter[]; v: Visual; res: QueryResult; fmt: (x: Value, i?: number) => string; labels: string[]; cross?: CrossFilter; onCross: (cf?: CrossFilter) => void; onPointMenu?: (p: PointEvent) => void; onHoverPoint?: (p: PointEvent | null) => void; forPrint?: boolean }) {
  const theme = useReportTheme();
  const [sort, setSort] = useState<{ col: number; dir: 1 | -1 } | null>(null);
  const multiples = hasMultiples(v) && v.type !== 'table';
  const dims = [...(multiples ? [v.multiples!] : []), ...v.category];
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
  const field = dims[0];
  const sel = cross?.visualId === v.id && field ? cross.filters.find(f => fieldKey(f.field) === fieldKey(field)) : undefined;
  const crossKeys = cross?.visualId === v.id ? new Set(sel?.values ?? []) : null;
  const ranges = useMemo(() => res.rows[0]?.values.map((_, j) => {
    let lo = Infinity, hi = -Infinity;
    for (const r of res.rows) { const x = r.values[j]; if (typeof x === 'number') { lo = Math.min(lo, x); hi = Math.max(hi, x); } }
    return [lo, hi] as const;
  }) ?? [], [res]);
  const sortBy = (col: number) => setSort(s => (s?.col === col ? (s.dir === 1 ? { col, dir: -1 } : null) : { col, dir: col < nCat ? 1 : -1 }));
  const point = (r: QueryRow, e: React.MouseEvent): PointEvent => ({ filters: r.keys.slice(0, dims.length).map((k, i) => ({ field: dims[i], values: [k.key] })), label: r.keys.map(k => k.label).join(', '), x: e.clientX, y: e.clientY });
  const pf = usePrintFit(!!forPrint, rows.length, res);
  const rowLimit = forPrint ? pf.limit : 2000;
  const spark = useTableSparklines(v, filters);
  return (
    <div ref={pf.box} className={cx('h-full px-1', forPrint ? 'overflow-hidden' : 'overflow-auto')} onMouseLeave={() => onHoverPoint?.(null)}>
      <div style={pf.style}>
      <table ref={pf.table} className={cx('w-full', forPrint ? 'text-[10px]' : 'text-xs')}>
        <thead className="sticky top-0" style={{ background: theme.card }}>
          <tr>{labels.map((l, i) => (
            <th key={i} onClick={() => sortBy(i)} style={{ color: theme.muted, borderColor: theme.border }} className={cx('cursor-pointer select-none border-b-2 font-semibold', forPrint ? 'px-1.5 py-1 align-bottom' : 'whitespace-nowrap px-2 py-1.5', i >= nCat + (hasSeries ? 1 : 0) ? 'text-right' : 'text-left')}>
              {l}{forPrint ? null : sort?.col === i ? (sort.dir === 1 ? ' ▲' : ' ▼') : <ArrowUpDown className="ml-1 inline h-3 w-3 opacity-30" />}
            </th>
          ))}{spark && <th className={cx('border-b-2 font-semibold', forPrint ? 'px-1.5 py-1' : 'px-2 py-1.5')} style={{ color: theme.muted, borderColor: theme.border }}>{spark.label}</th>}</tr>
        </thead>
        <tbody>
          {rows.slice(0, rowLimit).map((r, i) => {
            const key = r.keys[0]?.key;
            return (
              <tr key={i} onClick={e => { if (!field || !key) return; onCross(toggleSelection(cross, v.id, field, key, e.ctrlKey || e.metaKey)); }}
                onContextMenu={e => { if (!onPointMenu || !field || !key) return; e.preventDefault(); onPointMenu(point(r, e)); }}
                onMouseMove={e => { if (onHoverPoint && field && key) onHoverPoint(point(r, e)); }}
                style={{ borderColor: theme.grid }}
                className={cx('cursor-pointer border-b hover:bg-blue-500/5', crossKeys && !crossKeys.has(key ?? '') && 'opacity-40')}>
                {r.keys.map((k, j) => <td key={j} className={cx('whitespace-nowrap', forPrint ? 'px-1.5 py-0.5' : 'px-2 py-1')} style={{ color: theme.foreground }}>{k.label}</td>)}
                {hasSeries && <td className={cx('whitespace-nowrap', forPrint ? 'px-1.5 py-0.5' : 'px-2 py-1')} style={{ color: theme.foreground }}>{r.series?.label}</td>}
                {r.values.map((x, j) => <td key={j} style={{ color: isError(x) ? theme.bad : theme.foreground, ...cellDecor(v, x, ranges[j], theme.dataColors[0] ?? theme.accent, theme.bad, labels[nCat + (hasSeries ? 1 : 0) + j], theme.good) }} className={cx('whitespace-nowrap text-right tabular-nums', forPrint ? 'px-1.5 py-0.5' : 'px-2 py-1')}>{fmt(x, j)}</td>)}
                {spark && <td className="px-2 py-0.5"><Spark vals={spark.byRow.get(r.keys.map(k => k.key).join('\u0001')) ?? []} kind={spark.kind} color={theme.dataColors[0] ?? theme.accent} bad={theme.bad} /></td>}
              </tr>
            );
          })}
        </tbody>
        {res.rows.length > 1 && res.totals.length > 0 && (
          <tfoot className="sticky bottom-0 font-semibold" style={{ background: mix(theme.card, theme.foreground, 0.05), color: theme.foreground }}>
            <tr>
              <td className="px-2 py-1.5" colSpan={Math.max(1, nCat + (hasSeries ? 1 : 0))}>Total</td>
              {res.totals.map((x, j) => <td key={j} className="whitespace-nowrap px-2 py-1.5 text-right tabular-nums">{fmt(x, j)}</td>)}
              {spark && <td />}
            </tr>
          </tfoot>
        )}
      </table>
      {forPrint && rows.length > rowLimit && <div className="p-1 text-center text-[10px] italic text-slate-400">Showing the first {rowLimit.toLocaleString()} of {rows.length.toLocaleString()} rows.</div>}
      </div>
      {!forPrint && rows.length > 2000 && <div className="p-2 text-[11px]" style={{ color: theme.muted }}>Showing 2,000 of {rows.length.toLocaleString()} rows.</div>}
    </div>
  );
}

/**
 * Matrix: rows by the row fields, columns by the column field. Stepped layout indents child rows
 * under their parent with a button to expand or collapse it; the outline layout gives each row
 * field its own column. Data bars and a colour scale are optional.
 */
function MatrixVisual({ visual: v, filters, cross, onCross, onPointMenu, onHoverPoint, forPrint }: BodyProps) {
  const model = useStore(s => s.model);
  const theme = useReportTheme();
  const [collapsed, setCollapsed] = useState<Set<string>>(() => new Set());
  const base = useMemo(() => {
    for (const f of v.values) { if (f.table) return f.table; if (f.measure) { const m = model.measure(f.measure); if (m) return m.tableId; } }
    return v.category[0]?.table;
  }, [v.values, v.category, model]);
  const def: PivotDef | null = base && v.values.length ? { id: v.id, name: '', tableId: base, rows: v.category, cols: v.series ? [v.series] : [], values: v.values, filters, showRowTotals: true, showColTotals: true, showSubtotals: false } : null;
  const mkey = 'm' + JSON.stringify([base, v.category, v.series, v.values, filters]);
  const big = useBigPivot(def, mkey);
  const job = useScheduled(mkey, () => (def ? runPivot(model, def) : null), !!def && !(big.active && big.res));
  const res = def ? (big.active && big.res ? big.res : job.value ?? null) : null;
  // ranges per value and column, from the detail rows only (totals would flatten the bars)
  const ranges = useMemo(() => {
    if (!res || res.error) return [] as (readonly [number, number])[][];
    return res.cols.map((_, j) => v.values.map((_f, vi) => {
      let lo = Infinity, hi = -Infinity;
      res.rows.forEach((r, i) => { if (r.kind !== 'item') return; const x = res.cells[i][j][vi]; if (typeof x === 'number') { lo = Math.min(lo, x); hi = Math.max(hi, x); } });
      return [lo, hi] as const;
    }));
  }, [res, v.values]);
  const pf = usePrintFit(!!forPrint, res?.rows.length ?? 0, res, collapsed);
  if (def && !res) return <VisualSkeleton v={v} />;
  if (!res) return <Placeholder v={v} />;
  if (res.error) return <div className="flex h-full items-center justify-center px-4 text-center text-xs text-amber-700">{res.error}</div>;
  const fmts = v.values.map(f => v.format.numberFormat || model.fieldFormat(f) || '#,##0.##');
  const nv = v.values.length;
  const stepped = v.format.stepped !== false;
  const subtotals = v.format.subtotals !== false;
  const depth = v.category.length;
  const pathKey = (keys: CatKey[]) => keys.map(k => k.key).join('\u0001');
  // hide rows under a collapsed parent
  const visible = res.rows.map((r, i) => ({ r, i })).filter(({ r }) => {
    if (!stepped && r.kind === 'subtotal' && !subtotals) return false;
    for (let n = 1; n < r.keys.length; n++) if (collapsed.has(pathKey(r.keys.slice(0, n)))) return false;
    return true;
  });
  const toggle = (keys: CatKey[]) => setCollapsed(c => { const n = new Set(c); const k = pathKey(keys); if (n.has(k)) n.delete(k); else n.add(k); return n; });
  const setAll = (open: boolean) => setCollapsed(open ? new Set() : new Set(res.rows.filter(r => r.kind === 'subtotal').map(r => pathKey(r.keys))));
  const sel = cross?.visualId === v.id ? cross : undefined;
  const isSelected = (keys: CatKey[]) => !!sel && keys.length > 0 && keys.every((k, i) => sel.filters.some(f => fieldKey(f.field) === fieldKey(v.category[i]) && f.values.includes(k.key)));
  const rowFilters = (keys: CatKey[]) => keys.map((k, i) => ({ field: v.category[i], values: [k.key] }));
  const click = (keys: CatKey[]) => {
    if (!keys.length) { onCross(undefined); return; }
    onCross(isSelected(keys) && sel!.filters.length === keys.length ? undefined : { visualId: v.id, filters: rowFilters(keys) });
  };
  const color = theme.dataColors[0] ?? theme.accent;
  const headBg = mix(theme.card, theme.foreground, 0.05);
  const colHeader = (c: typeof res.cols[number], f: FieldRef) => `${c.kind === 'grand' ? (v.series ? 'Total' : '') : c.keys.map(k => k.label).join(' / ')}${nv > 1 || !v.series ? `${v.series ? ' · ' : ''}${model.fieldLabel(f)}` : ''}`;
  return (
    <div className="flex h-full flex-col">
      {stepped && depth > 1 && (
        <div className="no-print flex gap-2 px-2 pb-1 text-[10px]" style={{ color: theme.muted }}>
          <button type="button" className="hover:underline" onClick={() => setAll(true)}>Expand all</button>
          <button type="button" className="hover:underline" onClick={() => setAll(false)}>Collapse all</button>
        </div>
      )}
      <div ref={pf.box} className={cx('min-h-0 flex-1 px-1', forPrint ? 'overflow-hidden' : 'overflow-auto')} onMouseLeave={() => onHoverPoint?.(null)}>
        <div style={pf.style}>
        <table ref={pf.table} className={cx('w-full border-collapse', forPrint ? 'text-[10px]' : 'text-xs')}>
          <thead className="sticky top-0" style={{ background: theme.card }}>
            <tr>
              {stepped
                ? <th className="border-b-2 px-2 py-1.5 text-left font-semibold" style={{ color: theme.muted, borderColor: theme.border }}>{v.category.map(c => model.fieldLabel(c)).join(' / ')}</th>
                : v.category.map((c, i) => <th key={i} className="border-b-2 px-2 py-1.5 text-left font-semibold" style={{ color: theme.muted, borderColor: theme.border }}>{model.fieldLabel(c)}</th>)}
              {res.cols.map((c, j) => v.values.map((f, vi) => (
                <th key={`${j}-${vi}`} className="whitespace-nowrap border-b-2 px-2 py-1.5 text-right font-semibold" style={{ color: c.kind === 'grand' ? theme.foreground : theme.muted, borderColor: theme.border }}>{colHeader(c, f)}</th>
              )))}
            </tr>
          </thead>
          <tbody>
            {(forPrint ? visible.slice(0, pf.limit) : visible).map(({ r, i }) => {
              const parent = r.kind === 'subtotal';
              const open = !collapsed.has(pathKey(r.keys));
              const showValues = r.kind !== 'subtotal' || subtotals;
              const dimmed = sel && r.kind !== 'grand' && !isSelected(r.keys.slice(0, Math.min(r.keys.length, sel.filters.length)));
              return (
                <tr key={i} onClick={() => click(r.kind === 'grand' ? [] : r.keys)}
                  onContextMenu={e => { if (!onPointMenu || r.kind === 'grand') return; e.preventDefault(); onPointMenu({ filters: rowFilters(r.keys), label: r.keys.map(k => k.label).join(', '), x: e.clientX, y: e.clientY }); }}
                  onMouseMove={e => { if (onHoverPoint && r.kind !== 'grand') onHoverPoint({ filters: rowFilters(r.keys), label: r.keys.map(k => k.label).join(', '), x: e.clientX, y: e.clientY }); }}
                  className={cx('cursor-pointer border-b', r.kind !== 'item' && 'font-semibold', dimmed && 'opacity-40')}
                  style={{ borderColor: theme.grid, background: r.kind === 'grand' ? headBg : parent ? mix(theme.card, theme.foreground, 0.025) : undefined, color: theme.foreground }}>
                  {stepped ? (
                    <td className="whitespace-nowrap px-2 py-1" style={{ paddingLeft: 6 + r.level * 16 }}>
                      {parent && <button type="button" className="no-print mr-1 inline-flex h-4 w-4 items-center justify-center rounded align-[-3px]" style={{ border: `1px solid ${theme.border}`, color: theme.muted }} onClick={e => { e.stopPropagation(); toggle(r.keys); }} aria-label={open ? 'Collapse' : 'Expand'}>{open ? <Minus className="h-3 w-3" /> : <Plus className="h-3 w-3" />}</button>}
                      {r.kind === 'grand' ? 'Total' : r.keys[r.keys.length - 1]?.label}
                    </td>
                  ) : v.category.map((_c, ci) => (
                    <td key={ci} className="whitespace-nowrap px-2 py-1">{r.kind === 'grand' ? (ci === 0 ? 'Total' : '') : ci < r.keys.length ? (r.kind === 'subtotal' && ci === r.keys.length - 1 ? `${r.keys[ci].label} total` : r.keys[ci].label) : ''}</td>
                  ))}
                  {res.cols.map((_, j) => res.cells[i][j].map((x, vi) => (
                    <td key={`${j}-${vi}`} className="whitespace-nowrap px-2 py-1 text-right tabular-nums"
                      style={r.kind === 'item' ? cellDecor(v, x, ranges[j]?.[vi], color, theme.bad, model.fieldLabel(v.values[vi]), theme.good) : undefined}>{x === null || !showValues ? '' : formatValue(x, fmts[vi]).text}</td>
                  )))}
                </tr>
              );
            })}
          </tbody>
        </table>
        {forPrint && visible.length > pf.limit && <div className="p-1 text-center text-[10px] italic text-slate-400">Showing the first {pf.limit.toLocaleString()} of {visible.length.toLocaleString()} rows.</div>}
        </div>
      </div>
    </div>
  );
}

function SlicerVisual({ visual: v, filters }: BodyProps) {
  const model = useStore(s => s.model);
  const [q, setQ] = useState('');
  const [open, setOpen] = useState<DOMRect | null>(null);
  const field: FieldRef | undefined = v.category[0];
  // on a big table the slicer's values come from DuckDB
  const big = useBigVisualQuery(field ? { category: [field], values: [], filters, maxGroups: SLICER_MAX, sort: { by: 'category', dir: 'asc' } } : null, 's' + JSON.stringify([field, filters]));
  const job = useScheduled('s' + JSON.stringify([field, filters]), () => (field ? distinctValues(model, field, filters, SLICER_MAX) : []), !!field && !big.active);
  const bigKeys = useMemo(() => big.res?.rows.map(r => r.keys[0]), [big.res]);
  const loaded = big.active ? bigKeys : job.value;
  const raw = loaded ?? [];
  // cells that hold lists ("Testing, Selenium, Java"): the slicer offers the items, and keeps rows holding any picked one
  const items = useMemo(() => (raw.length ? listItems(raw.map(o => o.label)) : undefined), [raw]);
  const options = useMemo(() => (items ? [...items].sort(cmpText).map(x => ({ key: x, label: x })) : raw), [items, raw]);
  if (!field) return <Placeholder v={v} text="Add a field to filter the page by." />;
  if (loaded === undefined) return <VisualSkeleton v={v} />;
  const f0 = v.filters[0];
  const selected = new Set(items ? (f0?.op === 'has' && f0.value ? f0.value.split('|') : []) : f0?.values ?? []);
  const single = !!v.format.singleSelect;
  const setSel = (keys: string[] | undefined) => useStore.getState().setVisualFiltersSilently(v.id, keys && keys.length ? [items ? { field, op: 'has', value: keys.join('|') } : { field, values: keys }] : []);
  const toggle = (k: string, multi: boolean) => {
    if (multi && !single) { const n = new Set(selected); if (n.has(k)) n.delete(k); else n.add(k); setSel([...n]); return; }
    setSel(selected.size === 1 && selected.has(k) ? undefined : [k]);
  };
  const labelOf = (o: { key: string; label: string }) => (o.key === BLANK_KEY ? '(Blank)' : o.label);
  const style = v.format.slicerStyle ?? 'list';
  if (style === 'between') return <RangeSlicer v={v} field={field} />;
  if (style === 'relative') return <RelativeSlicer v={v} field={field} />;
  // every value can be found by searching; only the first SLICER_LIST are listed at once, so a long list stays fast
  const matching = options.filter(o => o.label.toLowerCase().includes(q.toLowerCase()));
  const shown = matching.slice(0, SLICER_LIST);
  const more = matching.length - shown.length;
  const search = (
    <div className="relative mb-1">
      <Search className="pointer-events-none absolute left-2 top-1.5 h-3.5 w-3.5 text-slate-400" />
      <input value={q} onChange={e => setQ(e.target.value)} placeholder="Search" className="h-7 w-full rounded border border-slate-200 pl-7 text-xs focus:border-blue-500 focus:outline-none" />
    </div>
  );
  const showSearch = !!v.format.slicerSearch || options.length > 8;
  const showSelectAll = !single && v.format.slicerSelectAll !== false;
  const checks = (
    <>
      {showSelectAll && (
        <label className="flex items-center gap-2 py-0.5 font-medium text-slate-700">
          <input type="checkbox" checked={!selected.size} onChange={() => setSel(undefined)} className="accent-blue-600" /> Select all
        </label>
      )}
      {shown.map(o => (
        <label key={o.key} className="flex items-center gap-2 py-0.5 text-slate-700">
          <input type={single ? 'radio' : 'checkbox'} name={`sl-${v.id}`} className="accent-blue-600" checked={selected.has(o.key)} onChange={() => toggle(o.key, true)} onClick={() => { if (single && selected.has(o.key)) setSel(undefined); }} />
          <span className="truncate">{labelOf(o)}</span>
        </label>
      ))}
      {more > 0 && <div className="py-1 text-xs text-amber-700" role="note">{more.toLocaleString()} more value{more === 1 ? '' : 's'}: type in Search to find {more === 1 ? 'it' : 'them'}.</div>}
      {options.length >= SLICER_MAX && <div className="py-1 text-xs text-amber-700" role="note">This column has more than {SLICER_MAX.toLocaleString()} different values; the slicer offers the first {SLICER_MAX.toLocaleString()}. Use a filter with a condition (contains, begins with) for the rest.</div>}
    </>
  );
  if (style === 'dropdown') {
    const said = !selected.size ? 'All' : selected.size === 1 ? labelOf(options.find(o => selected.has(o.key)) ?? { key: [...selected][0], label: [...selected][0] }) : `${selected.size} selected`;
    return (
      <div className="relative px-3 py-1">
        <button type="button" onClick={e => { const r = e.currentTarget.getBoundingClientRect(); setOpen(o => (o ? null : r)); }} aria-expanded={!!open} className="flex h-8 w-full items-center justify-between rounded-md border border-slate-300 bg-white px-2 text-left text-sm text-slate-800 hover:border-slate-400">
          <span className="truncate">{said}</span><span className="text-slate-400" aria-hidden>▾</span>
        </button>
        {open && (
          <FloatingPanel at={open} onClose={() => setOpen(null)}>
            {showSearch && search}
            {checks}
          </FloatingPanel>
        )}
      </div>
    );
  }
  if (style === 'buttons' || style === 'horizontal') {
    return (
      <div className={cx('flex h-full gap-1.5 px-3 py-1', style === 'horizontal' ? 'items-start overflow-x-auto overflow-y-hidden whitespace-nowrap' : 'flex-wrap content-start overflow-auto')}>
        {showSelectAll && <button type="button" onClick={() => setSel(undefined)} className={cx('shrink-0 rounded-full border px-3 py-1 text-xs', !selected.size ? 'border-blue-600 bg-blue-600 text-white' : 'border-slate-300 text-slate-700 hover:bg-slate-50')}>All</button>}
        {options.map(o => (
          <button type="button" key={o.key} onClick={e => toggle(o.key, e.ctrlKey || e.metaKey)} title={single ? undefined : 'Ctrl+click to select several'}
            className={cx('shrink-0 rounded-full border px-3 py-1 text-xs', selected.has(o.key) ? 'border-blue-600 bg-blue-600 text-white' : 'border-slate-300 text-slate-700 hover:bg-slate-50')}>{labelOf(o)}</button>
        ))}
      </div>
    );
  }
  return (
    <div className="flex h-full flex-col px-3 pb-2">
      {showSearch && search}
      <div className="min-h-0 flex-1 overflow-auto text-sm">{checks}</div>
    </div>
  );
}

/** A list that opens below a button, drawn over the page so the visual's frame doesn't cut it off. */
function FloatingPanel({ at, onClose, children }: { at: DOMRect; onClose: () => void; children: React.ReactNode }) {
  const ref = useRef<HTMLDivElement>(null);
  useEffect(() => {
    const away = (e: MouseEvent) => { if (ref.current && !ref.current.contains(e.target as Node)) onClose(); };
    const key = (e: KeyboardEvent) => { if (e.key === 'Escape') onClose(); };
    const t = window.setTimeout(() => document.addEventListener('mousedown', away), 0);
    document.addEventListener('keydown', key);
    return () => { window.clearTimeout(t); document.removeEventListener('mousedown', away); document.removeEventListener('keydown', key); };
  }, [onClose]);
  const below = window.innerHeight - at.bottom > 220;
  return createPortal(
    <div ref={ref} role="listbox" onMouseDown={e => e.stopPropagation()} className="fixed z-[60] max-h-64 overflow-auto rounded-md border border-slate-200 bg-white p-2 text-sm shadow-lg"
      style={{ left: at.left, width: Math.max(at.width, 180), ...(below ? { top: at.bottom + 4 } : { bottom: window.innerHeight - at.top + 4 }) }}>
      {children}
    </div>, document.body);
}

const cmpText = (a: string, b: string) => a.localeCompare(b, undefined, { sensitivity: 'base', numeric: true });

/** Squarified treemap layout (Bruls et al.). Returns one rectangle per value, in input order. */
function squarify(values: number[], x: number, y: number, w: number, h: number): { x: number; y: number; w: number; h: number }[] {
  const out: { x: number; y: number; w: number; h: number }[] = new Array(values.length);
  const idx = values.map((v, i) => i).filter(i => values[i] > 0).sort((a, b) => values[b] - values[a]);
  const total = idx.reduce((s, i) => s + values[i], 0);
  if (!total) return values.map(() => ({ x, y, w: 0, h: 0 }));
  const scale = (w * h) / total;
  let rx = x, ry = y, rw = w, rh = h;
  const worst = (row: number[], side: number) => {
    const s = row.reduce((a, b) => a + b, 0), mx = maxOf(row), mn = minOf(row);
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

function TreemapVisual({ v, res, fmt, cross, onCross, onPointMenu, onHoverPoint }: { v: Visual; res: QueryResult; fmt: (x: Value, i?: number) => string; cross?: CrossFilter; onCross: (cf?: CrossFilter) => void; onPointMenu?: (p: PointEvent) => void; onHoverPoint?: (p: PointEvent | null) => void }) {
  const theme = useReportTheme();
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
  const cat = v.category[0];
  const click = (key: string, multi: boolean) => { if (cat) onCross(toggleSelection(cross, v.id, cat, key, multi)); };
  const point = (key: string, label: string, e: React.MouseEvent): PointEvent => ({ filters: cat ? [{ field: cat, values: [key] }] : [], label, x: e.clientX, y: e.clientY });
  return (
    <div ref={ref} className="relative h-full w-full overflow-hidden px-2 pb-1" onMouseLeave={() => onHoverPoint?.(null)}>
      <svg width={size.w} height={size.h} className="block" role="img" aria-label="Treemap">
        {rows.map((r, i) => {
          const b = rects[i], key = r.keys[0]?.key ?? 'all', label = r.keys[0]?.label ?? 'Total';
          const color = colorAt(i, v.format.palette ?? theme.dataColors);
          const dimmed = crossKeys && !crossKeys.has(key);
          const big = b.w > 56 && b.h > 34;
          return (
            <g key={key} onClick={e => click(key, e.ctrlKey || e.metaKey)} style={{ cursor: 'pointer' }}
              onContextMenu={e => { if (!onPointMenu || !cat) return; e.preventDefault(); onPointMenu(point(key, label, e)); }}
              onMouseMove={e => { if (onHoverPoint && cat) onHoverPoint(point(key, label, e)); }}>
              <rect x={b.x + 1} y={b.y + 1} width={Math.max(0, b.w - 2)} height={Math.max(0, b.h - 2)} rx={3} fill={color} opacity={dimmed ? 0.3 : 1}>
                {!v.format.tooltipPage && <title>{`${label}: ${fmt(r.values[0])} (${((r.values[0] as number) / total * 100).toFixed(1)}%)`}</title>}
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
  // a big table: the range of every row (its sheet holds only a preview)
  const ready = useBigTotals();
  const bounds = useMemo(() => {
    const t = model.table(field.table);
    const big = t?.big && field.column ? bigColumnTotals(t, field.column) : undefined;
    if (big?.min !== undefined && big.max !== undefined) return { lo: big.min, hi: big.max };
    const ds = field.table ? model.dataset(field.table) : null;
    const idx = ds ? ds.headers.findIndex(h => h.toLowerCase() === (field.column ?? '').toLowerCase()) : -1;
    let lo = Infinity, hi = -Infinity;
    if (ds && idx >= 0) for (const x of ds.cols[idx]) if (typeof x === 'number') { if (x < lo) lo = x; if (x > hi) hi = x; }
    return lo <= hi ? { lo, hi } : null;
  }, [model, field, gen, ready, bigTotalsVersion()]); // eslint-disable-line react-hooks/exhaustive-deps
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

/** Table sparklines (Power BI's "Add a sparkline"): the value over time for each row, from one extra query. */
function useTableSparklines(v: Visual, filters: VisualFilter[] | undefined) {
  const model = useStore(s => s.model);
  const gen = useStore(s => s.gen);
  const sp = v.type === 'table' ? v.format.sparkline : undefined;
  return useMemo(() => {
    if (!sp || !v.category.length || !sp.date?.column) return null;
    const t = model.table(sp.date.table);
    if (t?.big) return null;
    const date: FieldRef = { table: sp.date.table, column: sp.date.column, dateLevel: sp.level ?? 'yearMonth' };
    const res = runQuery(model, { category: [...v.category, date], values: [sp.value], filters: filters ?? [], sort: { by: 'category', dir: 'asc' }, maxGroups: 100_000 });
    if (res.error) return null;
    const n = v.category.length;
    const periods = [...new Set(res.rows.map(r => r.keys[n]?.sort ?? r.keys[n]?.key))].sort((a, b) => cmpSort(a as never, b as never));
    const at = new Map(periods.map((p, i) => [p, i]));
    const byRow = new Map<string, (number | null)[]>();
    for (const r of res.rows) {
      const k = r.keys.slice(0, n).map(x => x.key).join('\u0001');
      let list = byRow.get(k); if (!list) byRow.set(k, list = Array(periods.length).fill(null));
      const x = r.values[0];
      list[at.get(r.keys[n]?.sort ?? r.keys[n]?.key)!] = typeof x === 'number' ? x : null;
    }
    return { byRow, kind: sp.kind ?? 'line', label: `${model.fieldLabel(sp.value)} by ${model.fieldLabel(date)}` };
  }, [sp, v.category, filters, model, gen]); // eslint-disable-line react-hooks/exhaustive-deps
}

function Spark({ vals, kind, color, bad }: { vals: (number | null)[]; kind: 'line' | 'column'; color: string; bad: string }) {
  const w = 90, h = 20;
  const g = sparkGeometry(kind, vals, w, h);
  return (
    <svg width={w} height={h} className="block" role="img" aria-label="Sparkline">
      {g.path && <path d={g.path} fill="none" stroke={color} strokeWidth={1.5} />}
      {kind === 'line' && g.marks.filter(m => m.kind === 'high' || m.kind === 'low').map((m, i) => <circle key={i} cx={m.x} cy={m.y} r={2} fill={m.kind === 'low' ? bad : color} />)}
      {kind === 'column' && g.marks.map((m, i) => <rect key={i} x={m.x} y={m.y} width={Math.max(1, m.w)} height={m.h} fill={m.v < 0 ? bad : color} />)}
    </svg>
  );
}

/** Trend and ratio lines of a scatter chart, as two-point line datasets. */
function scatterExtras(v: Visual, pts: { x: number; y: number }[]): { lines: { label: string; pts: { x: number; y: number }[]; color: string; dash?: number[] }[] } | null {
  if (pts.length < 2 || (!v.format.trend && !v.format.ratioLine)) return null;
  const xs = pts.map(p => p.x), lo = minOf(xs), hi = maxOf(xs);
  const lines: { label: string; pts: { x: number; y: number }[]; color: string; dash?: number[] }[] = [];
  if (v.format.trend) {
    const n = pts.length, mx = xs.reduce((a, b) => a + b, 0) / n, my = pts.reduce((a, p) => a + p.y, 0) / n;
    let sxy = 0, sxx = 0;
    for (const p of pts) { sxy += (p.x - mx) * (p.y - my); sxx += (p.x - mx) ** 2; }
    const slope = sxx ? sxy / sxx : 0, icpt = my - slope * mx;
    lines.push({ label: 'Trend line', pts: [{ x: lo, y: icpt + slope * lo }, { x: hi, y: icpt + slope * hi }], color: '#475569', dash: [6, 4] });
  }
  if (v.format.ratioLine) {
    const sx = xs.reduce((a, b) => a + b, 0), sy = pts.reduce((a, p) => a + p.y, 0);
    if (sx) { const r = sy / sx; lines.push({ label: 'Ratio line', pts: [{ x: Math.min(0, lo), y: Math.min(0, lo) * r }, { x: hi, y: hi * r }], color: '#7c3aed', dash: [2, 3] }); }
  }
  return { lines };
}

/** Symmetry shading (above and below y = x) and a name beside each dot. */
const SCATTER_PLUGIN = {
  id: 'meebiScatter',
  beforeDatasetsDraw(chart: { ctx: CanvasRenderingContext2D; chartArea: { left: number; right: number; top: number; bottom: number }; scales: Record<string, { getPixelForValue(n: number): number; getValueForPixel(n: number): number | undefined }> }, _a: unknown, o: { symmetry?: boolean; above: string; below: string }) {
    if (!o?.symmetry) return;
    const { ctx, chartArea: c, scales } = chart;
    const x = scales.x, y = scales.y;
    if (!x || !y) return;
    // the line y = x across the plot, then the two sides of it
    const at = (px: number) => y.getPixelForValue(x.getValueForPixel(px) ?? 0);
    ctx.save();
    ctx.beginPath(); ctx.rect(c.left, c.top, c.right - c.left, c.bottom - c.top); ctx.clip();
    for (const [side, color] of [[c.top, o.above], [c.bottom, o.below]] as const) {
      ctx.beginPath(); ctx.moveTo(c.left, at(c.left)); ctx.lineTo(c.right, at(c.right)); ctx.lineTo(c.right, side); ctx.lineTo(c.left, side); ctx.closePath();
      ctx.fillStyle = color + '14'; ctx.fill();
    }
    ctx.restore();
  },
  afterDatasetsDraw(chart: { ctx: CanvasRenderingContext2D; getDatasetMeta(i: number): { data: { x: number; y: number }[]; type?: string }; data: { datasets: { data: unknown[]; type?: string }[] } }, _a: unknown, o: { labels?: boolean; ink: string; names: string[] }) {
    if (!o?.labels) return;
    const { ctx } = chart;
    ctx.save(); ctx.font = '10px system-ui, sans-serif'; ctx.fillStyle = o.ink; ctx.textBaseline = 'middle';
    chart.data.datasets.forEach((ds, i) => {
      if (ds.type === 'line') return;
      chart.getDatasetMeta(i).data.forEach((el, j) => { const raw = ds.data[j] as { label?: string } | undefined; if (raw?.label) ctx.fillText(raw.label.length > 18 ? raw.label.slice(0, 17) + '\u2026' : raw.label, el.x + 7, el.y); });
    });
    ctx.restore();
  },
};

/** Relative date slicer: last, this or next N days, weeks, months or years. */
function RelativeSlicer({ v, field }: { v: Visual; field: FieldRef }) {
  const model = useStore(s => s.model);
  const gen = useStore(s => s.gen);
  const latest = useMemo(() => {
    const ds = field.table ? model.dataset(field.table) : null;
    const idx = ds ? ds.headers.findIndex(h => h.toLowerCase() === (field.column ?? '').toLowerCase()) : -1;
    let hi = -Infinity;
    if (ds && idx >= 0) for (const x of ds.cols[idx]) if (typeof x === 'number' && x > hi) hi = x;
    return hi > -Infinity ? Math.floor(hi) : null;
  }, [model, field, gen]); // eslint-disable-line react-hooks/exhaustive-deps
  if (model.columnType(field) !== 'date') return <Placeholder v={v} text="A relative date slicer needs a date column." />;
  const rel: RelativeDate = v.format.relative ?? { when: 'last', n: 1, unit: 'year', anchor: 'today' };
  const anchor = rel.anchor === 'data' && latest !== null ? latest : todaySerial();
  const range = relativeRange(rel, anchor);
  const set = (r: RelativeDate) => {
    const { lo, hi } = relativeRange(r, r.anchor === 'data' && latest !== null ? latest : todaySerial());
    const plain: FieldRef = { table: field.table, column: field.column };
    const st = useStore.getState();
    st.updateVisual(v.id, x => ({ ...x, format: { ...x.format, relative: r } }), 'Relative date');
    st.setVisualFiltersSilently(v.id, [{ field: plain, op: 'between', value: String(lo), value2: String(hi + 0.99999) }]);
  };
  // the filter follows the slicer's setting: write it when it is missing or out of date (a new day, new data)
  const f0 = v.filters[0];
  const want = [String(range.lo), String(range.hi + 0.99999)];
  useEffect(() => {
    if (f0?.op !== 'between' || f0.value !== want[0] || f0.value2 !== want[1]) useStore.getState().setVisualFiltersSilently(v.id, [{ field: { table: field.table, column: field.column }, op: 'between', value: want[0], value2: want[1] }]);
  }, [want[0], want[1]]); // eslint-disable-line react-hooks/exhaustive-deps
  const sel = 'h-8 min-w-0 rounded-md border border-slate-300 bg-white px-1.5 text-xs focus:border-blue-500 focus:outline-none';
  const fmt = model.fieldFormat(field) ?? 'dd-mmm-yyyy';
  return (
    <div className="flex h-full flex-col justify-center gap-2 px-3 pb-2">
      <div className="flex items-center gap-1.5">
        <select aria-label="Last, this or next" className={sel} value={rel.when} onChange={e => set({ ...rel, when: e.target.value as RelativeDate['when'] })}>
          <option value="last">Last</option><option value="this">This</option><option value="next">Next</option>
        </select>
        {rel.when !== 'this' && <input aria-label="How many" type="number" min={1} className={cx(sel, 'w-14 tabular-nums')} value={rel.n} onChange={e => set({ ...rel, n: Math.max(1, +e.target.value || 1) })} />}
        <select aria-label="Unit" className={sel} value={rel.unit} onChange={e => set({ ...rel, unit: e.target.value as RelativeDate['unit'] })}>
          {(['day', 'week', 'month', 'year'] as const).map(u => <option key={u} value={u}>{rel.when === 'this' || rel.n === 1 ? u[0].toUpperCase() + u.slice(1) : u[0].toUpperCase() + u.slice(1) + 's'}</option>)}
        </select>
      </div>
      <label className="flex items-center gap-1.5 text-[11px] text-slate-500">
        <input type="checkbox" checked={rel.anchor === 'data'} onChange={e => set({ ...rel, anchor: e.target.checked ? 'data' : 'today' })} />
        Count from the latest date in the data instead of today
      </label>
      <div className="text-[11px] text-slate-500" title={describeRelative(rel)}>{formatValue(range.lo, fmt).text} to {formatValue(range.hi, fmt).text}</div>
    </div>
  );
}

/** Image visual: a picture from a web address or an upload. */
function ImageVisual({ v }: { v: Visual }) {
  const url = v.format.imageUrl;
  if (!url) return <Placeholder v={v} text="Select the image and add a picture in the Format pane." />;
  const fit = v.format.imageFit ?? 'contain';
  return <img src={url} alt={v.title ?? 'Image'} className="h-full w-full" style={{ objectFit: fit }} draggable={false} />;
}

/** Shape visual: a rectangle, oval, arrow or other shape, with fill and outline. */
function ShapeVisual({ v }: { v: Visual }) {
  const ref = useRef<HTMLDivElement>(null);
  const [size, setSize] = useState({ w: 200, h: 120 });
  useLayoutEffect(() => {
    const el = ref.current;
    if (!el) return;
    const ro = new ResizeObserver(() => setSize({ w: Math.max(4, el.clientWidth), h: Math.max(4, el.clientHeight) }));
    ro.observe(el);
    return () => ro.disconnect();
  }, []);
  const kind = v.format.shape ?? 'rect';
  const line = kind === 'line';
  const lw = v.format.lineWidth ?? (line ? 2 : 0);
  return (
    <div ref={ref} className="h-full w-full">
      <svg width={size.w} height={size.h} viewBox={`${-lw / 2} ${-lw / 2} ${size.w + lw} ${size.h + lw}`} role="img" aria-label={`Shape: ${kind}`}>
        <path d={shapePath(kind, size.w, size.h)} fill={line ? 'none' : v.format.fill ?? '#3b82f6'} stroke={lw ? v.format.lineColor ?? '#334155' : 'none'} strokeWidth={lw} />
      </svg>
    </div>
  );
}

/** Smart narrative: a written summary of the data that follows slicers and cross-filters. */
function NarrativeVisual({ filters, table }: { filters: VisualFilter[]; table?: string }) {
  const wb = useStore(s => s.wb);
  const model = useStore(s => s.model);
  // each page tells the story of its own table, not the same summary of the main table everywhere
  const tid = table && wb.tables.some(t => t.id === table) ? table : undefined;
  const job = useScheduled('n' + (tid ?? '') + JSON.stringify(filters), () => narrative(wb, model, filters, tid), true, { big: 6 });
  const lines = job.value ?? [];
  if (job.value === undefined) return <VisualSkeleton v={{ type: 'narrative' } as Visual} />;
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

/**
 * KPI: the latest value of an indicator along a trend axis, how it compares with the target and
 * with the period before, and a sparkline of the trend.
 */
function SubKpiItem({ sub, filters, theme, compact, displayUnits }: { sub: { id: string; title: string; field?: FieldRef; targetField?: FieldRef; lowerIsBetter?: boolean }; filters: VisualFilter[]; theme: ReportTheme; compact?: boolean; displayUnits?: DisplayUnit }) {
  const model = useStore(s => s.model);
  const val = sub.field ? model.fieldValue(sub.field, filters) : null;
  const numVal = typeof val === 'number' && Number.isFinite(val) ? val : null;
  const targetVal = sub.targetField ? model.fieldValue(sub.targetField, filters) : null;
  const numTarget = typeof targetVal === 'number' && Number.isFinite(targetVal) ? targetVal : null;
  const fmtStr = sub.field ? (model.fieldFormat(sub.field) || '#,##0.##') : '#,##0.##';
  const text = numVal !== null ? formatCompactNumber(numVal, displayUnits ?? 'auto', fmtStr) : (val !== null ? String(val) : '-');
  const fullText = numVal !== null ? formatValue(numVal, fmtStr).text : text;
  const lower = !!sub.lowerIsBetter;
  const vsTarget = numVal !== null && numTarget !== null && numTarget !== 0 ? (numVal - numTarget) / Math.abs(numTarget) : null;
  const good = vsTarget !== null ? (lower ? vsTarget <= 0 : vsTarget >= 0) : null;
  const statusColor = good === null ? theme.muted : good ? theme.good : theme.bad;

  return (
    <div className={cx('flex-1 min-w-0 rounded-lg border border-slate-100 bg-slate-50/70 text-center dark:border-slate-800 dark:bg-slate-900/40', compact ? 'px-1.5 py-1' : 'p-2')}
      title={numVal !== null ? `Full Value: ${fullText}` : undefined}>
      <div className={cx('truncate font-medium', compact ? 'text-[10px]' : 'text-[11px]')} style={{ color: theme.muted }}>{sub.title || (sub.field ? model.fieldLabel(sub.field) : 'Sub-KPI')}</div>
      <div className="mt-0.5 flex items-center justify-center gap-1">
        <span className={cx('truncate font-semibold tabular-nums', compact ? 'text-xs' : 'text-sm')} style={{ color: theme.foreground }}>{text}</span>
        {good !== null && (good ? <TrendingUp className="h-3 w-3 shrink-0" style={{ color: statusColor }} /> : <TrendingDown className="h-3 w-3 shrink-0" style={{ color: statusColor }} />)}
      </div>
      {vsTarget !== null && (
        <div className="text-[10px] font-medium" style={{ color: statusColor }}>
          {(Math.abs(vsTarget) * 100).toFixed(1)}% {vsTarget >= 0 ? 'above' : 'below'}
        </div>
      )}
    </div>
  );
}

/**
 * KPI: the latest value of an indicator along a trend axis, how it compares with the target and
 * with the period before, a sparkline of the trend, and optional Sub-KPI subsections (e.g. Profit / Cash).
 */
/**
 * Goals (Power BI's Metrics visual): each goal's value against its target, with progress and a
 * status. One row per value of the Goal field, or a single goal when there is none.
 */
function GoalsVisual({ v, res, fmt, labels }: { v: Visual; res: QueryResult; fmt: (x: Value, i?: number) => string; labels: string[] }) {
  const theme = useReportTheme();
  const lower = !!v.format.lowerIsBetter;
  const rows = v.category.length ? res.rows.map(r => ({ name: r.keys.map(k => k.label).join(', '), value: r.values[0], target: r.values[1] })) : [{ name: labels[0] ?? 'Goal', value: res.totals[0], target: res.totals[1] }];
  return (
    <div className="h-full overflow-auto px-2 py-1 text-xs" style={{ color: theme.foreground }}>
      <table className="w-full">
        <thead><tr style={{ color: theme.muted }}><th className="py-1 text-left font-semibold">Goal</th><th className="text-left font-semibold">Status</th><th className="text-right font-semibold">{labels[0] ?? 'Value'}</th><th className="text-right font-semibold">{labels[1] ?? 'Target'}</th><th className="w-1/4 pl-3 text-left font-semibold">Progress</th></tr></thead>
        <tbody>
          {rows.map((r, i) => {
            const val = typeof r.value === 'number' ? r.value : null, tgt = typeof r.target === 'number' ? r.target : null;
            const ratio = val !== null && tgt ? val / tgt : null;
            const done = ratio === null ? null : lower ? ratio <= 1 : ratio >= 1;
            const near = ratio !== null && !done && (lower ? ratio <= 1.1 : ratio >= 0.9);
            const status = ratio === null ? 'No target' : done ? 'On track' : near ? 'At risk' : 'Behind';
            const color = ratio === null ? theme.muted : done ? theme.good : near ? '#d97706' : theme.bad;
            const w = ratio === null ? 0 : Math.max(0, Math.min(100, (lower ? (val && tgt ? tgt / val : 0) : ratio) * 100));
            return (
              <tr key={i} className="border-t" style={{ borderColor: theme.grid }}>
                <td className="py-1.5 pr-2 font-medium">{r.name}</td>
                <td className="pr-2"><span className="rounded-full px-2 py-0.5 text-[10px] font-semibold" style={{ background: color + '22', color }}>{status}</span></td>
                <td className="whitespace-nowrap pr-2 text-right tabular-nums">{fmt(r.value ?? null, 0)}</td>
                <td className="whitespace-nowrap text-right tabular-nums" style={{ color: theme.muted }}>{fmt(r.target ?? null, 1)}</td>
                <td className="pl-3"><div className="h-2 rounded-full" style={{ background: theme.grid }}><div className="h-2 rounded-full" style={{ width: `${w}%`, background: color }} /></div>{ratio !== null && <div className="mt-0.5 text-[10px]" style={{ color: theme.muted }}>{Math.round(ratio * 100)}% of target</div>}</td>
              </tr>
            );
          })}
        </tbody>
      </table>
    </div>
  );
}

function KpiVisual({ v, res, fmt, label, targetLabel, filters = [] }: { v: Visual; res: QueryResult; fmt: (x: Value, i?: number) => string; label: string; targetLabel: string; filters?: VisualFilter[] }) {
  const theme = useReportTheme();
  const ref = useRef<HTMLDivElement>(null);
  const [box, setBox] = useState({ w: 240, h: 120 });
  useEffect(() => {
    const el = ref.current; if (!el) return;
    const ro = new ResizeObserver(() => setBox({ w: el.clientWidth, h: el.clientHeight }));
    ro.observe(el);
    return () => ro.disconnect();
  }, []);
  const hasTrend = v.category.length > 0;
  const hasTarget = !!v.secondary?.length;
  const pts = hasTrend && res.rows ? res.rows.filter(r => r && r.values && typeof r.values[0] === 'number' && Number.isFinite(r.values[0])) : [];
  const last = hasTrend ? pts[pts.length - 1] : undefined;
  const prev = hasTrend ? pts[pts.length - 2] : undefined;
  const rawValue = hasTrend ? (last?.values?.[0] ?? null) : (res.totals?.[0] ?? null);
  const value = typeof rawValue === 'number' && Number.isFinite(rawValue) ? rawValue : null;
  const rawTarget = hasTarget ? (hasTrend ? last?.values?.[1] ?? null : res.totals?.[1] ?? null) : null;
  const target = typeof rawTarget === 'number' && Number.isFinite(rawTarget) ? rawTarget : null;

  if (value === null) {
    return (
      <Placeholder
        v={v}
        text={hasTrend ? 'No numeric data found for the current filters or trend period.' : 'Add a numeric value to Value, and optionally a date to Trend axis.'}
      />
    );
  }

  const lower = !!v.format.lowerIsBetter;
  const vsTarget = target !== null && target !== 0 ? (value - target) / Math.abs(target) : null;
  const prevVal = prev && typeof prev.values?.[0] === 'number' && Number.isFinite(prev.values[0]) ? prev.values[0] : null;
  const vsPrev = prevVal !== null && prevVal !== 0 ? (value - prevVal) / Math.abs(prevVal) : null;
  const goodOf = (d: number) => (lower ? d <= 0 : d >= 0);
  const status = vsTarget !== null ? goodOf(vsTarget) : vsPrev !== null ? goodOf(vsPrev) : null;
  const statusColor = status === null ? theme.dataColors[0] : status ? theme.good : theme.bad;
  const text = typeof value === 'number' ? cardNumber(value, v, fmt(value)) : fmt(value);
  const fullText = typeof value === 'number' ? fmt(value) : text;
  const targetFormatted = target !== null ? (typeof target === 'number' ? cardNumber(target, v, fmt(target, 1)) : fmt(target, 1)) : '';
  const max = v.format.fontSize ?? 32;
  const subKpis = v.format.subKpis ?? [];
  const compact = box.h < 190;
  const targetMax = subKpis.length > 0 ? (box.h < 150 ? 22 : box.h < 200 ? 26 : max) : max;
  const size = Math.max(14, Math.min(targetMax, (targetMax * (box.w - 32)) / Math.max(1, measure(text, `600 ${targetMax}px "Inter Variable", Inter, system-ui, sans-serif`))));
  const pct = (d: number) => `${Math.abs(d * 100).toFixed(1)}%`;
  
  // sparkline
  const sw = Math.max(40, box.w - 24);
  const sh = subKpis.length > 0 ? Math.max(0, Math.min(36, box.h - size - 95)) : Math.max(0, Math.min(80, box.h - size - 64));
  const ys = pts.map(r => r.values[0] as number);
  const ts = hasTarget ? pts.map(r => (typeof r.values[1] === 'number' ? (r.values[1] as number) : null)) : [];
  const all = [...ys, ...ts.filter((t): t is number => t !== null)];
  const lo = all.length ? minOf(all) : 0;
  const hi = all.length ? maxOf(all) : 0;
  const X = (i: number) => (ys.length < 2 ? sw / 2 : 4 + (i / (ys.length - 1)) * (sw - 8));
  const Y = (y: number) => (hi === lo ? sh / 2 : 4 + (1 - (y - lo) / (hi - lo || 1)) * (sh - 8));
  const line = ys.map((y, i) => `${i ? 'L' : 'M'}${X(i).toFixed(1)},${Y(y).toFixed(1)}`).join('');
  const targetLine = ts.map((t, i) => (t === null ? '' : `${i && ts[i - 1] !== null ? 'L' : 'M'}${X(i).toFixed(1)},${Y(t).toFixed(1)}`)).join('');

  return (
    <div ref={ref} className="flex h-full flex-col justify-between items-center text-center px-3 pb-2 overflow-hidden cursor-default select-none">
      <div className="flex-1 flex flex-col justify-center items-center w-full min-h-0">
        <div className="flex items-center justify-center gap-2" title={typeof value === 'number' ? `Full Value: ${fullText}` : undefined}>
          <div className="truncate font-semibold tabular-nums leading-tight" style={{ fontSize: size, color: theme.foreground }}>{text}</div>
          {status !== null && (status ? <TrendingUp className="h-5 w-5 shrink-0" style={{ color: statusColor }} /> : <TrendingDown className="h-5 w-5 shrink-0" style={{ color: statusColor }} />)}
        </div>
        <span className="sr-only">{label}</span>
        <div className="mt-0.5 flex flex-wrap items-center justify-center gap-x-2 text-xs" style={{ color: theme.muted }}>
          {last?.keys?.[0]?.label && <span>{last.keys[0].label}</span>}
          {vsTarget !== null && <span style={{ color: goodOf(vsTarget) ? theme.good : theme.bad }} className="font-medium">{pct(vsTarget)} {vsTarget >= 0 ? 'above' : 'below'} {targetLabel || 'target'} ({targetFormatted})</span>}
          {vsPrev !== null && <span style={{ color: goodOf(vsPrev) ? theme.good : theme.bad }}>{vsPrev >= 0 ? 'Up' : 'Down'} {pct(vsPrev)} on {prev?.keys?.[0]?.label ?? 'previous'}</span>}
        </div>
        {ys.length > 1 && sh > 14 && (
          <svg width={sw} height={sh} className="mt-1 block mx-auto shrink-0" role="img" aria-label={`${label} trend`}>
            <path d={`${line}L${X(ys.length - 1).toFixed(1)},${sh}L${X(0).toFixed(1)},${sh}Z`} fill={statusColor} fillOpacity={0.12} />
            {targetLine && <path d={targetLine} fill="none" stroke={theme.muted} strokeWidth={1.5} strokeDasharray="4 3" />}
            <path d={line} fill="none" stroke={statusColor} strokeWidth={2} strokeLinejoin="round" />
            <circle cx={X(ys.length - 1)} cy={Y(ys[ys.length - 1])} r={3.5} fill={statusColor} />
          </svg>
        )}
      </div>
      {subKpis.length > 0 && (
        <div className="w-full shrink-0 flex items-stretch justify-center gap-2 pt-2 border-t border-slate-100 dark:border-slate-800">
          {subKpis.map(sub => (
            <SubKpiItem key={sub.id} sub={sub} filters={filters} theme={theme} compact={compact} displayUnits={v.format.displayUnits} />
          ))}
        </div>
      )}
    </div>
  );
}

const NODE_W = 176, NODE_H = 36, NODE_GAP = 8, COL_GAP = 56, HEAD_H = 30;

/**
 * Decomposition tree: start from a total and split it by any field, one level at a time, to see
 * what makes it up. "High value" and "Low value" pick the field that explains the most.
 */
function DecompositionVisual({ visual: v, filters, cross, onCross }: BodyProps) {
  const model = useStore(s => s.model);
  const theme = useReportTheme();
  const [menu, setMenu] = useState<{ x: number; y: number; at: number } | null>(null);
  const value = v.values[0];
  const dims = v.category;
  const path = useMemo(() => (v.format.treePath ?? []).filter(p => p.dim < dims.length), [v.format.treePath, dims.length]);
  const job = useScheduled('d' + JSON.stringify([value, dims, filters, path]), () => (value && dims.length ? treeLevels(model, value, dims, filters, path) : null), !!value && dims.length > 0, { big: 4 });
  const tree = job.value ?? null;
  if (value && dims.length && job.value === undefined) return <VisualSkeleton v={v} />;
  const fmtStr = v.format.numberFormat || (value ? model.fieldFormat(value) : undefined) || '#,##0.##';
  const fmt = (n: number) => formatValue(n, fmtStr).text;
  if (!value || !dims.length || !tree) return <Placeholder v={v} text="Add a value to Analyse and one or more fields to Explain by." />;

  const setPath = (next: { dim: number; key?: string }[]) => {
    useStore.getState().setVisualFormatSilently(v.id, { treePath: next });
    const f = treeFilters(dims, next).map(x => ({ field: x.field, values: x.values! }));
    if (f.length) onCross({ visualId: v.id, filters: f });
    else if (cross?.visualId === v.id) onCross(undefined);
  };
  // the column that can be split next: after the last selected node (or the root)
  const levels = tree.levels;
  const open = levels.length === 0 || levels[levels.length - 1].selected !== undefined ? levels.length : -1;
  const used = path.slice(0, levels.length).map(p => p.dim);
  const unused = dims.map((_, i) => i).filter(i => !used.includes(i));
  const nodeY = (i: number) => HEAD_H + i * (NODE_H + NODE_GAP);
  const colX = (c: number) => c * (NODE_W + COL_GAP);
  const selIndex = (l: number) => (l < 0 ? 0 : levels[l].nodes.findIndex(n => n.key === levels[l].selected));
  const width = colX(levels.length + (open >= 0 && unused.length ? 1 : 0)) + NODE_W + 8;
  const height = Math.max(nodeY(1), ...levels.map(l => nodeY(l.nodes.length + (l.more ? 1 : 0)))) + 4;
  const color = theme.dataColors[0] ?? theme.accent;
  const choose = (dim: number | 'high' | 'low', at: number) => {
    setMenu(null);
    const base = path.slice(0, at);
    if (dim === 'high' || dim === 'low') {
      const f = [...filters, ...treeFilters(dims, base)];
      const best = bestSplit(model, value, dims, base.map(p => p.dim), f, dim);
      if (best) setPath([...base, best]);
      return;
    }
    setPath([...base, { dim }]);
  };
  const node = (x: number, y: number, label: string, val: number, ratio: number, selected: boolean, onClick?: () => void, key?: string) => (
    <g key={key} transform={`translate(${x},${y})`} onClick={onClick} style={{ cursor: onClick ? 'pointer' : 'default' }}>
      <rect width={NODE_W} height={NODE_H} rx={6} fill={selected ? mix(theme.card, theme.accent, 0.14) : theme.card} stroke={selected ? theme.accent : theme.border} strokeWidth={selected ? 1.5 : 1} />
      <text x={8} y={15} fontSize={11} fill={theme.foreground}>{label.length > 17 ? label.slice(0, 16) + '…' : label}<title>{label}</title></text>
      <text x={NODE_W - 8} y={15} fontSize={11} fontWeight={600} textAnchor="end" fill={theme.foreground}>{fmt(val)}</text>
      <rect x={8} y={23} width={NODE_W - 16} height={6} rx={3} fill={theme.grid} />
      <rect x={8} y={23} width={Math.max(0, Math.min(1, ratio)) * (NODE_W - 16)} height={6} rx={3} fill={val < 0 ? theme.bad : color} />
    </g>
  );
  const link = (fromCol: number, fromIdx: number, toIdx: number, key: string) => {
    const x1 = colX(fromCol) + NODE_W, y1 = nodeY(fromIdx) + NODE_H / 2, x2 = colX(fromCol + 1), y2 = nodeY(toIdx) + NODE_H / 2;
    return <path key={key} d={`M${x1},${y1}C${x1 + COL_GAP / 2},${y1} ${x2 - COL_GAP / 2},${y2} ${x2},${y2}`} fill="none" stroke={theme.border} strokeWidth={1.5} />;
  };
  return (
    <div className="relative h-full overflow-auto px-3 pb-2" onMouseDown={() => setMenu(null)}>
      <svg width={width} height={height} className="block" role="img" aria-label="Decomposition tree">
        <text x={0} y={18} fontSize={11} fontWeight={600} fill={theme.muted}>{model.fieldLabel(value)}</text>
        {node(0, nodeY(0), 'Total', tree.total, 1, false)}
        {levels.map((l, li) => {
          const maxAbs = Math.max(...l.nodes.map(n => Math.abs(n.value)), 1e-9);
          const from = li === 0 ? 0 : selIndex(li - 1);
          return (
            <g key={li}>
              <text x={colX(li + 1)} y={18} fontSize={11} fontWeight={600} fill={theme.muted}>{model.fieldLabel(l.field)}</text>
              <g className="no-print" onClick={() => setPath(path.slice(0, li))} style={{ cursor: 'pointer' }}>
                <title>Remove this level</title>
                <rect x={colX(li + 1) + NODE_W - 18} y={6} width={16} height={16} rx={3} fill="transparent" />
                <path d={`M${colX(li + 1) + NODE_W - 14},10l8,8m0,-8l-8,8`} stroke={theme.muted} strokeWidth={1.4} />
              </g>
              {l.nodes.map((n, ni) => link(li, from, ni, `l${li}-${ni}`))}
              {l.nodes.map((n, ni) => node(colX(li + 1), nodeY(ni), n.label, n.value, Math.abs(n.value) / maxAbs, n.key === l.selected,
                () => setPath([...path.slice(0, li), { dim: l.dim, key: n.key === l.selected ? undefined : n.key }]), `n${li}-${n.key}`))}
              {l.more > 0 && <text x={colX(li + 1) + 8} y={nodeY(l.nodes.length) + 16} fontSize={10} fill={theme.muted}>and {l.more.toLocaleString()} more</text>}
            </g>
          );
        })}
        {open >= 0 && unused.length > 0 && (() => {
          const fromIdx = open === 0 ? 0 : selIndex(open - 1);
          const cx0 = colX(open) + NODE_W + 14, cy0 = nodeY(fromIdx) + NODE_H / 2;
          return (
            <g className="no-print" style={{ cursor: 'pointer' }} onMouseDown={e => e.stopPropagation()}
              onClick={e => { const r = (e.currentTarget.ownerSVGElement?.parentElement as HTMLElement).getBoundingClientRect(); setMenu({ x: e.clientX - r.left + 8, y: e.clientY - r.top, at: open }); }}>
              <title>Split by another field</title>
              <circle cx={cx0} cy={cy0} r={10} fill={theme.card} stroke={theme.accent} strokeWidth={1.5} />
              <path d={`M${cx0 - 5},${cy0}h10M${cx0},${cy0 - 5}v10`} stroke={theme.accent} strokeWidth={1.6} />
            </g>
          );
        })()}
      </svg>
      {menu && (
        <div className="no-print absolute z-10 min-w-[180px] rounded-md border bg-white py-1 text-xs text-slate-700 shadow-lg" style={{ left: menu.x, top: menu.y }} onMouseDown={e => e.stopPropagation()}>
          <div className="px-3 py-1 text-[10px] font-semibold uppercase tracking-wide text-slate-400">Split by</div>
          <button type="button" className="flex w-full items-center gap-2 px-3 py-1.5 text-left hover:bg-slate-100" onClick={() => choose('high', menu.at)}><Sparkles className="h-3.5 w-3.5 text-amber-500" />High value</button>
          <button type="button" className="flex w-full items-center gap-2 px-3 py-1.5 text-left hover:bg-slate-100" onClick={() => choose('low', menu.at)}><Sparkles className="h-3.5 w-3.5 text-amber-500" />Low value</button>
          <div className="my-1 border-t border-slate-100" />
          {unused.map(i => <button type="button" key={i} className="block w-full px-3 py-1.5 text-left hover:bg-slate-100" onClick={() => choose(i, menu.at)}>{model.fieldLabel(dims[i])}</button>)}
          <div className="my-1 border-t border-slate-100" />
          <button type="button" className="flex w-full items-center gap-2 px-3 py-1.5 text-left text-slate-500 hover:bg-slate-100" onClick={() => setMenu(null)}><X className="h-3.5 w-3.5" />Cancel</button>
        </div>
      )}
    </div>
  );
}
