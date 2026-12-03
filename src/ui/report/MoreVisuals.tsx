// The visuals added beside the classic charts: maps, Sankey, Gantt, box plot, histogram,
// highlight table, bullet, radar, ribbon, key influencers and Q&A. They use the same field wells,
// filters, cross-filtering, drill-through and export paths as the other visuals.

import React, { useMemo, useState } from 'react';
import { Chart as ChartJS, RadialLinearScale, type ChartData, type ChartOptions } from 'chart.js';
import { Radar, Bar } from 'react-chartjs-2';
import { TrendingUp, TrendingDown, Send, MessageSquare, Plus } from 'lucide-react';
import { useStore, type CrossFilter } from '../../store/store';
import type { Visual, VisualType, Value, FieldRef, VisualFilter } from '../../engine/types';
import { runQuery, cmpSort, type QueryResult } from '../../engine/query';
import type { Model, CatKey } from '../../engine/model';
import { formatValue, shortLabel } from '../../engine/format';
import { mix, luminance } from '../../engine/reportTheme';
import { toggleSelection } from '../../engine/reportOps';
import { histogram, boxStats, niceStep, quantile, type BoxStats, type Bin } from '../../engine/vizStats';
import { readRows } from '../../engine/rows';
import { keyInfluencers, sayInfluencer, type InfluenceResult, type Influencer } from '../../engine/influencers';
import { sampleNote } from '../../engine/bigStats';
import { converse, starters } from '../../engine/assistant';
import { serialToParts } from '../../engine/values';
import { useScheduled } from './schedule';
import { colorAt, useVisualQuery, VISUAL_LABEL, useReportTheme, fieldKey, visualQueryInput } from './visualData';
import { VisualSkeleton, TableVisual, VisualBody, type BodyProps, type PointEvent } from './VisualBody';
import { MapVisual } from './MapVisual';
import { useBox, Note, Tip, useTip, type ExtraProps } from './extraParts';
import { cx } from '../common';
import { MEE_VISUAL_TYPES } from './meeVisualInfo';
import { MeeVisualBody, MEE_HINT, MEE_TOTAL_ONLY } from './MeeVisuals';

ChartJS.register(RadialLinearScale);

export const EXTRA_TYPES: VisualType[] = ['filledMap', 'map', 'sankey', 'gantt', 'boxPlot', 'histogram', 'heatmap', 'bullet', 'radar', 'ribbon', 'keyInfluencers', 'qa', ...MEE_VISUAL_TYPES];
/** New visuals that have no date drill-down (their axis is not a single category). */
export const NO_DRILL: VisualType[] = ['filledMap', 'map', 'sankey', 'gantt', 'boxPlot', 'histogram', 'bullet', 'keyInfluencers', 'qa', 'python', 'rScript', 'plugin', ...MEE_VISUAL_TYPES];

const plain = (f: FieldRef): FieldRef => ({ table: f.table, column: f.column, dateLevel: f.dateLevel });
const num = (x: Value | undefined) => (typeof x === 'number' && Number.isFinite(x) ? x : null);
type Filters = { field: FieldRef; values: string[] }[];

export function ExtraVisual(props: BodyProps) {
  const v = props.visual;
  if (v.type === 'qa') return <QaVisual {...props} />;
  if (v.type === 'boxPlot' || v.type === 'histogram' || v.type === 'keyInfluencers') return <RowVisual {...props} />;
  return <ExtraQueryVisual {...props} />;
}

const HINT: Partial<Record<VisualType, string>> = {
  filledMap: 'Add a location: countries, states, provinces or cities. Add a value to shade by if you like.',
  map: 'Add a location (countries, states, provinces or cities) or latitude and longitude, and a value for the bubble size if you like.',
  sankey: 'Add two or more fields to Source, then destination, and a value for the weight.',
  gantt: 'Add a task, a start date and an end date.',
  heatmap: 'Add rows, columns and a value to colour by.',
  bullet: 'Add an actual value and a target.',
  radar: 'Add categories for the axis and one or more values.',
  ribbon: 'Add an X-axis (often a date), a legend to rank and a value.',
  ...MEE_HINT,
};

function ExtraQueryVisual(props: BodyProps) {
  const { visual: v, filters, showTable, cross, onCross, onPointMenu, onHoverPoint } = props;
  const model = useStore(s => s.model);
  const { res, pending } = useVisualQuery(v, filters);
  if (res === undefined) return <VisualSkeleton v={v} />;
  if (!res) return <Note text={HINT[v.type] ?? `Add fields to the ${VISUAL_LABEL[v.type]} in the pane on the right.`} />;
  if (res.error) return <Note warn text={res.error} />;
  const q = visualQueryInput(model, v, filters)!;
  const fmts = q.values.map(f => model.fieldFormat(f) ?? (model.columnType(f) === 'date' ? 'dd-mmm-yyyy' : '#,##0.##'));
  const fmt = (x: Value, i = 0) => (x === null ? '' : formatValue(x, (v.type === 'gantt' ? undefined : v.format.numberFormat) || fmts[i]).text);
  if (showTable) return <TableVisual v={{ ...v, type: 'table' }} res={res} fmt={fmt} labels={[...q.category.map(c => model.fieldLabel(c)), ...(q.series ? [model.fieldLabel(q.series)] : []), ...q.values.map(f => model.fieldLabel(f))]} cross={cross} onCross={onCross} onPointMenu={onPointMenu} onHoverPoint={onHoverPoint} />;
  const totalOnly = v.type === 'bullet' || MEE_TOTAL_ONLY.includes(v.type);
  if (!res.rows.length || (!totalOnly && !res.rows.some(r => r.keys.length))) return <Note text={totalOnly ? HINT[v.type] ?? 'Add a value.' : 'No data for the current filters.'} />;
  const p: ExtraProps = { v, res, fmt, cross, onCross, onPointMenu, onHoverPoint };
  let body: JSX.Element;
  switch (v.type) {
    case 'filledMap': case 'map': body = <MapVisual {...p} />; break;
    case 'sankey': body = <SankeyVisual {...p} />; break;
    case 'gantt': body = <GanttVisual {...p} />; break;
    case 'heatmap': body = <HeatmapVisual {...p} />; break;
    case 'bullet': body = <BulletVisual {...p} />; break;
    case 'radar': body = <RadarVisual {...p} />; break;
    case 'ribbon': body = <RibbonVisual {...p} />; break;
    default: body = MEE_VISUAL_TYPES.includes(v.type) ? <MeeVisualBody {...p} /> : <Note text="This visual can't be drawn." />;
  }
  return (
    <div className="relative h-full">
      {pending && <div className="pointer-events-none absolute inset-x-0 top-0 z-10 h-0.5 overflow-hidden"><div className="mb-progress h-full w-1/3 bg-blue-500/70" /></div>}
      {body}
      {res.truncated && <div role="note" className="absolute bottom-0 left-3 text-[10px] text-amber-700">Showing the first groups only. Add a filter or Top N.</div>}
    </div>
  );
}

/** Categories in the order the query gave them. */
function catsOf(res: QueryResult, i = 0): CatKey[] {
  const seen = new Map<string, CatKey>();
  for (const r of res.rows) { const k = r.keys[i]; if (k && !seen.has(k.key)) seen.set(k.key, k); }
  return [...seen.values()];
}

/** The keys selected in this visual for a field, or null when nothing in it is selected. */
function selectedKeys(cross: CrossFilter | undefined, v: Visual, f: FieldRef | undefined): Set<string> | null {
  if (cross?.visualId !== v.id) return null;
  const hit = f ? cross.filters.find(x => fieldKey(x.field) === fieldKey(f)) : undefined;
  return new Set(hit?.values ?? []);
}

/** Select the point picked out by these filters, or clear it when it is already the selection. */
function pick(cross: CrossFilter | undefined, v: Visual, filters: Filters, onCross: (cf?: CrossFilter) => void) {
  const same = cross?.visualId === v.id && cross.filters.length === filters.length && filters.every(f => cross.filters.some(c => fieldKey(c.field) === fieldKey(f.field) && c.values.length === 1 && c.values[0] === f.values[0]));
  onCross(same ? undefined : { visualId: v.id, filters });
}

function pointEvent(filters: Filters, label: string, e: React.MouseEvent): PointEvent { return { filters, label, x: e.clientX, y: e.clientY }; }

// ── Highlight table ──────────────────────────────────────────────────────

/** Text that reads on a colour: white or near-black, whichever contrasts more (never the theme's own text, which can match the fill). */
function inkOn(bg: string, fallback: string): string {
  const L = luminance(bg);
  if (!Number.isFinite(L)) return fallback;
  return 1.05 / (L + 0.05) > (L + 0.05) / 0.06 ? '#ffffff' : '#111827';
}

function HeatmapVisual({ v, res, fmt, cross, onCross, onPointMenu, onHoverPoint }: ExtraProps) {
  const model = useStore(s => s.model);
  const theme = useReportTheme();
  const rows = catsOf(res);
  const bySeries = !!v.series && res.seriesKeys.length > 0;
  const cols = bySeries ? res.seriesKeys.slice(0, 60) : v.values.map((f, i) => ({ key: String(i), label: model.fieldLabel(f), sort: i }));
  const cell = new Map<string, Value>();
  for (const r of res.rows) {
    if (bySeries) cell.set(`${r.keys[0]?.key}\u0001${r.series?.key}`, r.values[0]);
    else r.values.forEach((x, i) => cell.set(`${r.keys[0]?.key}\u0001${i}`, x));
  }
  // one colour scale for the whole table, or one per value when the columns are different values
  const range = (ci?: number) => {
    let lo = Infinity, hi = -Infinity;
    for (const [k, x] of cell) { if (ci !== undefined && !k.endsWith(`\u0001${ci}`)) continue; if (typeof x === 'number') { lo = Math.min(lo, x); hi = Math.max(hi, x); } }
    return [lo, hi] as const;
  };
  const ranges = bySeries ? [range()] : cols.map((_, i) => range(i));
  const color = v.format.color ?? colorAt(0, v.format.palette ?? theme.dataColors);
  const bg = (x: Value, ci: number) => {
    if (typeof x !== 'number') return theme.card;
    const [lo, hi] = ranges[bySeries ? 0 : ci];
    const t = hi === lo ? 0.6 : (x - lo) / (hi - lo);
    return mix(theme.card, color, 0.06 + t * 0.88);
  };
  const catField = v.category[0];
  const rowSel = selectedKeys(cross, v, catField), colSel = bySeries ? selectedKeys(cross, v, v.series) : null;
  const filtersOf = (rk: string, ck?: string): Filters => [...(bySeries && ck !== undefined ? [{ field: v.series!, values: [ck] }] : []), ...(catField ? [{ field: catField, values: [rk] }] : [])];
  const labelOf = (r: CatKey, c?: { label: string }) => [r.label, c?.label].filter(Boolean).join(', ');
  return (
    <div className="h-full overflow-auto px-1" onMouseLeave={() => onHoverPoint?.(null)}>
      <table className="w-full border-collapse text-xs">
        <thead className="sticky top-0 z-[1]" style={{ background: theme.card }}>
          <tr>
            <th className="px-2 py-1.5 text-left font-semibold" style={{ color: theme.muted }}>{catField ? model.fieldLabel(catField) : ''}</th>
            {cols.map(c => <th key={c.key} className="whitespace-nowrap px-2 py-1.5 text-right font-semibold" style={{ color: theme.muted }}>{c.label}</th>)}
          </tr>
        </thead>
        <tbody>
          {rows.slice(0, 500).map(r => (
            <tr key={r.key} className={cx(!!rowSel?.size && !rowSel.has(r.key) && 'opacity-40')}>
              <td className="cursor-pointer whitespace-nowrap px-2 py-1 font-medium" style={{ color: theme.foreground }} onClick={e => catField && onCross(toggleSelection(cross, v.id, catField, r.key, e.ctrlKey || e.metaKey))}>{r.label}</td>
              {cols.map((c, ci) => {
                const x = cell.get(`${r.key}\u0001${bySeries ? c.key : ci}`) ?? null;
                const b = bg(x, ci);
                const off = !!colSel?.size && !colSel.has(c.key);
                return (
                  <td key={c.key} title={v.format.tooltipPage ? undefined : `${labelOf(r, c)}: ${fmt(x, bySeries ? 0 : ci)}`}
                    className="cursor-pointer whitespace-nowrap border px-2 py-1 text-right tabular-nums"
                    style={{ background: b, color: inkOn(b, theme.foreground), borderColor: theme.card, opacity: off ? 0.4 : 1 }}
                    onClick={() => pick(cross, v, filtersOf(r.key, bySeries ? c.key : undefined), onCross)}
                    onContextMenu={e => { if (!onPointMenu) return; e.preventDefault(); onPointMenu(pointEvent(filtersOf(r.key, bySeries ? c.key : undefined), labelOf(r, c), e)); }}
                    onMouseMove={e => onHoverPoint?.(pointEvent(filtersOf(r.key, bySeries ? c.key : undefined), labelOf(r, c), e))}>
                    {v.format.showLabels === false ? '' : fmt(x, bySeries ? 0 : ci)}
                  </td>
                );
              })}
            </tr>
          ))}
        </tbody>
      </table>
    </div>
  );
}

// ── Radar ────────────────────────────────────────────────────────────────

function RadarVisual({ v, res, fmt, cross, onCross }: ExtraProps) {
  const model = useStore(s => s.model);
  const theme = useReportTheme();
  const palette = v.format.palette ?? theme.dataColors;
  const cats = catsOf(res).slice(0, 30);
  const catField = v.category[0];
  const sel = selectedKeys(cross, v, catField);
  const bySeries = !!v.series && res.seriesKeys.length > 0;
  const sets = bySeries
    ? res.seriesKeys.slice(0, 8).map((sk, i) => ({ label: sk.label, fi: 0, i, data: cats.map(c => num(res.rows.find(r => r.keys[0]?.key === c.key && r.series?.key === sk.key)?.values[0]) ?? 0) }))
    : v.values.map((f, i) => ({ label: model.fieldLabel(f), fi: i, i, data: cats.map(c => num(res.rows.find(r => r.keys[0]?.key === c.key)?.values[i]) ?? 0) }));
  const data: ChartData<'radar'> = {
    labels: cats.map(c => c.label),
    datasets: sets.map(s => {
      const c = sets.length === 1 && v.format.color ? v.format.color : colorAt(s.i, palette);
      return { label: s.label, data: s.data, borderColor: c, backgroundColor: c + '30', borderWidth: 2, pointRadius: 3, pointBackgroundColor: cats.map(k => (sel && sel.size && !sel.has(k.key) ? c + '40' : c)), fill: true, _fi: s.fi } as never;
    }),
  };
  const opts: ChartOptions<'radar'> = {
    responsive: true, maintainAspectRatio: false, animation: { duration: 250 },
    scales: { r: { beginAtZero: true, grid: { color: theme.grid }, angleLines: { color: theme.grid }, pointLabels: { color: theme.muted, font: { size: 11 } }, ticks: { color: theme.muted, backdropColor: 'transparent', font: { size: 9 }, maxTicksLimit: 5 } } },
    plugins: {
      legend: { display: v.format.showLegend !== false && sets.length > 1, position: 'bottom', labels: { boxWidth: 10, boxHeight: 10, usePointStyle: true, color: theme.foreground, font: { size: 11 } } },
      tooltip: { enabled: !v.format.tooltipPage, backgroundColor: '#0f172a', callbacks: { label: c => `${c.dataset.label}: ${fmt(c.raw as number, (c.dataset as { _fi?: number })._fi ?? 0)}` } },
    },
    onClick: (e, els) => { const k = els.length ? cats[els[0].index]?.key : undefined; const ne = e.native as MouseEvent | null; if (k && catField) onCross(toggleSelection(cross, v.id, catField, k, !!(ne && (ne.ctrlKey || ne.metaKey)))); else if (!els.length) onCross(undefined); },
  };
  return <div className="h-full px-2 pb-1"><Radar data={data} options={opts} /></div>;
}

// ── Ribbon ───────────────────────────────────────────────────────────────

function RibbonVisual({ v, res, fmt, cross, onCross, onPointMenu, onHoverPoint }: ExtraProps) {
  const theme = useReportTheme();
  const [ref, size] = useBox();
  const { tip, show, hide } = useTip();
  const palette = v.format.palette ?? theme.dataColors;
  const cats = catsOf(res).slice(0, 48);
  const series = v.series && res.seriesKeys.length ? res.seriesKeys.slice(0, 12) : [{ key: 'all', label: 'Total', sort: 0 }];
  const val = new Map<string, number>();
  for (const r of res.rows) val.set(`${r.keys[0]?.key}\u0001${r.series?.key ?? 'all'}`, Math.max(0, num(r.values[0]) ?? 0));
  const totals = cats.map(c => series.reduce((a, s) => a + (val.get(`${c.key}\u0001${s.key}`) ?? 0), 0));
  const maxT = Math.max(...totals, 1e-9);
  const legendH = v.format.showLegend !== false && series.length > 1 ? 18 : 0;
  const plotH = Math.max(20, size.h - 22 - legendH), pad = 8;
  const step = (size.w - pad * 2) / Math.max(1, cats.length), colW = Math.max(6, Math.min(56, step * 0.55));
  const x0 = (ci: number) => pad + ci * step + (step - colW) / 2;
  const scale = (plotH - 4) / maxT;
  // in each column the biggest series sits on top
  const pos = cats.map((c, ci) => {
    const order = series.map(s => ({ s, x: val.get(`${c.key}\u0001${s.key}`) ?? 0 })).sort((a, b) => b.x - a.x);
    const out = new Map<string, { y0: number; y1: number; x: number; rank: number }>();
    let y = legendH + (plotH - totals[ci] * scale);
    order.forEach((o, rank) => { const h = o.x * scale; out.set(o.s.key, { y0: y, y1: y + h, x: o.x, rank: rank + 1 }); y += h; });
    return out;
  });
  const catField = v.category[0];
  const sel = cross?.visualId === v.id ? cross : undefined;
  const isOn = (ck: string, sk: string) => !sel || sel.filters.every(f => (catField && fieldKey(f.field) === fieldKey(catField) ? f.values.includes(ck) : v.series && fieldKey(f.field) === fieldKey(v.series) ? f.values.includes(sk) : true));
  const filtersOf = (ck: string | null, sk: string): Filters => [...(v.series && sk !== 'all' ? [{ field: v.series, values: [sk] }] : []), ...(ck && catField ? [{ field: catField, values: [ck] }] : [])];
  const rgb = (i: number) => (series.length === 1 && v.format.color ? v.format.color : colorAt(i, palette));
  return (
    <div ref={ref} data-tipbox className="relative h-full w-full overflow-hidden" onMouseLeave={() => { hide(); onHoverPoint?.(null); }}>
      {legendH > 0 && <div className="absolute inset-x-2 top-0 flex gap-3 overflow-hidden whitespace-nowrap text-[11px]" style={{ color: theme.foreground }}>{series.map((s, i) => <span key={s.key} className="flex items-center gap-1"><span className="h-2.5 w-2.5 rounded-full" style={{ background: rgb(i) }} />{s.label}</span>)}</div>}
      <svg width={size.w} height={size.h} className="block" role="img" aria-label="Ribbon chart">
        {series.map((s, si) => cats.slice(0, -1).map((c, ci) => {
          const a = pos[ci].get(s.key)!, b = pos[ci + 1].get(s.key)!;
          if (a.y1 - a.y0 < 0.5 && b.y1 - b.y0 < 0.5) return null;
          const xa = x0(ci) + colW, xb = x0(ci + 1), mx = (xa + xb) / 2;
          return <path key={`r${s.key}-${ci}`} d={`M${xa},${a.y0}C${mx},${a.y0} ${mx},${b.y0} ${xb},${b.y0}L${xb},${b.y1}C${mx},${b.y1} ${mx},${a.y1} ${xa},${a.y1}Z`} fill={rgb(si)} fillOpacity={isOn(c.key, s.key) || isOn(cats[ci + 1].key, s.key) ? 0.3 : 0.08}
            style={{ cursor: 'pointer' }} onClick={e => (v.series && s.key !== 'all' ? onCross(toggleSelection(cross, v.id, v.series, s.key, e.ctrlKey || e.metaKey)) : undefined)}
            onMouseMove={e => { if (!v.format.tooltipPage) show(e, [s.label, `${c.label}: ${fmt(a.x)} (rank ${a.rank})`, `${cats[ci + 1].label}: ${fmt(b.x)} (rank ${b.rank})`]); }} />;
        }))}
        {series.map((s, si) => cats.map((c, ci) => {
          const p = pos[ci].get(s.key)!;
          if (p.y1 - p.y0 < 0.5) return null;
          return <rect key={`b${s.key}-${ci}`} x={x0(ci)} y={p.y0} width={colW} height={Math.max(0.5, p.y1 - p.y0 - 1)} fill={rgb(si)} opacity={isOn(c.key, s.key) ? 1 : 0.3} style={{ cursor: 'pointer' }}
            onClick={() => pick(cross, v, filtersOf(c.key, s.key), onCross)}
            onContextMenu={e => { if (!onPointMenu) return; e.preventDefault(); onPointMenu(pointEvent(filtersOf(c.key, s.key), `${s.label}, ${c.label}`, e)); }}
            onMouseMove={e => { if (onHoverPoint) onHoverPoint(pointEvent(filtersOf(c.key, s.key), `${s.label}, ${c.label}`, e)); else if (!v.format.tooltipPage) show(e, [`${s.label}, ${c.label}`, `${fmt(p.x)}, rank ${p.rank} of ${series.length}`]); }} />;
        }))}
        {cats.map((c, ci) => (cats.length <= 16 || ci % Math.ceil(cats.length / 16) === 0) && <text key={c.key} x={x0(ci) + colW / 2} y={size.h - 6} fontSize={10} textAnchor="middle" fill={theme.muted}>{c.label.length > 12 ? c.label.slice(0, 11) + '…' : c.label}</text>)}
      </svg>
      <Tip tip={tip} />
    </div>
  );
}

// ── Sankey ───────────────────────────────────────────────────────────────

interface SNode { level: number; key: string; label: string; value: number; y: number; h: number; inOff: number; outOff: number; color: string }
interface SLink { l: number; a: string; b: string; value: number }
const OTHER = '\u0000other';

function SankeyVisual({ v, res, fmt, cross, onCross, onPointMenu, onHoverPoint }: ExtraProps) {
  const model = useStore(s => s.model);
  const theme = useReportTheme();
  const [ref, size] = useBox();
  const { tip, show, hide } = useTip();
  const L = v.category.length;
  const layout = useMemo(() => {
    if (L < 2) return null;
    const palette = v.format.palette ?? theme.dataColors;
    // the biggest 15 values of each field keep their own node; the rest join "Other"
    const totals: Map<string, { label: string; value: number }>[] = Array.from({ length: L }, () => new Map());
    for (const r of res.rows) {
      const w = num(r.values[0]) ?? 0;
      if (w <= 0) continue;
      r.keys.forEach((k, l) => { const t = totals[l].get(k.key) ?? { label: k.label, value: 0 }; t.value += w; totals[l].set(k.key, t); });
    }
    const keep = totals.map(m => new Set([...m.entries()].sort((a, b) => b[1].value - a[1].value).slice(0, 15).map(e => e[0])));
    const nk = (l: number, k: string) => (keep[l].has(k) ? k : OTHER);
    const links = new Map<string, SLink>();
    const nodes: Map<string, SNode>[] = Array.from({ length: L }, () => new Map());
    const node = (l: number, k: string) => {
      let n = nodes[l].get(k);
      if (!n) { n = { level: l, key: k, label: k === OTHER ? 'Other' : totals[l].get(k)!.label, value: 0, y: 0, h: 0, inOff: 0, outOff: 0, color: '' }; nodes[l].set(k, n); }
      return n;
    };
    const flowIn: Map<string, number>[] = Array.from({ length: L }, () => new Map()), flowOut: Map<string, number>[] = Array.from({ length: L }, () => new Map());
    for (const r of res.rows) {
      const w = num(r.values[0]) ?? 0;
      if (w <= 0) continue;
      for (let l = 0; l < L - 1; l++) {
        const a = nk(l, r.keys[l].key), b = nk(l + 1, r.keys[l + 1].key);
        node(l, a); node(l + 1, b);
        const id = `${l}\u0001${a}\u0001${b}`;
        const x = links.get(id) ?? { l, a, b, value: 0 };
        x.value += w; links.set(id, x);
        flowOut[l].set(a, (flowOut[l].get(a) ?? 0) + w); flowIn[l + 1].set(b, (flowIn[l + 1].get(b) ?? 0) + w);
      }
    }
    nodes.forEach((m, l) => m.forEach(n => { n.value = Math.max(flowIn[l].get(n.key) ?? 0, flowOut[l].get(n.key) ?? 0); }));
    const pad = 6, gap = 8, nodeW = 12;
    const H = Math.max(40, size.h - pad * 2);
    const scale = Math.min(...nodes.map(m => { const list = [...m.values()]; const t = list.reduce((a, n) => a + n.value, 0); return t ? (H - gap * Math.max(0, list.length - 1)) / t : Infinity; }));
    const cols = nodes.map(m => [...m.values()].sort((a, b) => (a.key === OTHER ? 1 : b.key === OTHER ? -1 : b.value - a.value)));
    cols.forEach((list, l) => {
      const used = list.reduce((a, n) => a + n.value * scale, 0) + gap * Math.max(0, list.length - 1);
      let y = pad + (H - used) / 2;
      list.forEach((n, i) => { n.y = y; n.h = Math.max(1, n.value * scale); y += n.value * scale + gap; n.color = n.key === OTHER ? '#9ca3af' : colorAt(l === 0 ? i : i + l * 3, palette); });
    });
    const xs = (l: number) => pad + (l * (size.w - pad * 2 - nodeW)) / (L - 1);
    // links leave and arrive in the order of the node at the other end, so they do not cross inside a node
    const list = [...links.values()].sort((p, q) => nodes[p.l + 1].get(p.b)!.y - nodes[q.l + 1].get(q.b)!.y);
    const paths = list.map(k => {
      const s = nodes[k.l].get(k.a)!, t = nodes[k.l + 1].get(k.b)!;
      const h = k.value * scale;
      const sy = s.y + s.outOff; s.outOff += h;
      return { k, s, t, h, sy, ty: 0 };
    });
    [...paths].sort((p, q) => p.s.y - q.s.y).forEach(p => { p.ty = p.t.y + p.t.inOff; p.t.inOff += p.h; });
    return { cols, paths, xs, nodeW };
  }, [res, L, size.w, size.h, theme, v.format.palette]); // eslint-disable-line react-hooks/exhaustive-deps
  if (!layout) return <Note text="Add a second field to Source, then destination: the Sankey shows how the value flows from one to the other." />;
  const sel = cross?.visualId === v.id ? cross : undefined;
  const nodeOn = (n: SNode) => !sel || sel.filters.every(f => fieldKey(f.field) !== fieldKey(v.category[n.level]) || f.values.includes(n.key));
  const linkOn = (k: SLink) => !sel || sel.filters.every(f => (fieldKey(f.field) === fieldKey(v.category[k.l]) ? f.values.includes(k.a) : fieldKey(f.field) === fieldKey(v.category[k.l + 1]) ? f.values.includes(k.b) : true));
  const nodeFilters = (n: SNode): Filters => [{ field: v.category[n.level], values: [n.key] }];
  const linkFilters = (k: SLink): Filters => [{ field: v.category[k.l], values: [k.a] }, { field: v.category[k.l + 1], values: [k.b] }];
  const { cols, paths, xs, nodeW } = layout;
  return (
    <div ref={ref} data-tipbox className="relative h-full w-full overflow-hidden" onMouseLeave={() => { hide(); onHoverPoint?.(null); }}>
      <svg width={size.w} height={size.h} className="block" role="img" aria-label="Sankey diagram">
        {paths.map(({ k, s, t, h, sy, ty }) => {
          const x1 = xs(k.l) + nodeW, x2 = xs(k.l + 1), mx = (x1 + x2) / 2;
          return <path key={`${k.l}${k.a}${k.b}`} d={`M${x1},${sy}C${mx},${sy} ${mx},${ty} ${x2},${ty}L${x2},${ty + h}C${mx},${ty + h} ${mx},${sy + h} ${x1},${sy + h}Z`}
            fill={s.color} fillOpacity={linkOn(k) ? 0.35 : 0.08} style={{ cursor: k.a !== OTHER && k.b !== OTHER ? 'pointer' : 'default' }}
            onClick={() => { if (k.a !== OTHER && k.b !== OTHER) pick(cross, v, linkFilters(k), onCross); }}
            onContextMenu={e => { if (!onPointMenu || k.a === OTHER || k.b === OTHER) return; e.preventDefault(); onPointMenu(pointEvent(linkFilters(k), `${s.label} to ${t.label}`, e)); }}
            onMouseMove={e => { if (onHoverPoint && k.a !== OTHER && k.b !== OTHER) onHoverPoint(pointEvent(linkFilters(k), `${s.label} to ${t.label}`, e)); else if (!v.format.tooltipPage) show(e, [`${s.label} to ${t.label}`, fmt(k.value)]); }} />;
        })}
        {cols.map((list, l) => list.map(n => (
          <g key={`${l}${n.key}`} style={{ cursor: n.key !== OTHER ? 'pointer' : 'default' }}
            onClick={e => { if (n.key !== OTHER) onCross(toggleSelection(cross, v.id, v.category[l], n.key, e.ctrlKey || e.metaKey)); }}
            onContextMenu={e => { if (!onPointMenu || n.key === OTHER) return; e.preventDefault(); onPointMenu(pointEvent(nodeFilters(n), n.label, e)); }}
            onMouseMove={e => { if (onHoverPoint && n.key !== OTHER) onHoverPoint(pointEvent(nodeFilters(n), n.label, e)); else if (!v.format.tooltipPage) show(e, [`${model.fieldLabel(v.category[l])}: ${n.label}`, fmt(n.value)]); }}>
            <rect x={xs(l)} y={n.y} width={nodeW} height={n.h} rx={2} fill={n.color} opacity={nodeOn(n) ? 1 : 0.3} />
            {n.h >= 9 && <text x={l === cols.length - 1 ? xs(l) - 4 : xs(l) + nodeW + 4} y={n.y + n.h / 2} dy="0.35em" fontSize={11} textAnchor={l === cols.length - 1 ? 'end' : 'start'} fill={theme.foreground} style={{ pointerEvents: 'none' }}>
              {shortLabel(n.label)}{v.format.showLabels ? ` ${fmt(n.value)}` : ''}
            </text>}
          </g>
        )))}
      </svg>
      <Tip tip={tip} />
    </div>
  );
}

// ── Gantt ────────────────────────────────────────────────────────────────

const EPOCH_MS = Date.UTC(1899, 11, 30);
const MON = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
const serialOf = (y: number, m: number, d = 1) => Math.round((Date.UTC(y, m - 1, d) - EPOCH_MS) / 86400000);

/** Tick marks for a span of date serials: weeks, months, quarters or years. */
export function dateTicks(lo: number, hi: number, maxTicks = 10): { at: number; label: string }[] {
  const span = hi - lo;
  const a = serialToParts(lo);
  const out: { at: number; label: string }[] = [];
  if (span <= 70) {
    const stepDays = span <= 14 ? 1 : 7;
    for (let t = Math.ceil(lo); t <= hi && out.length < 60; t += stepDays) { const p = serialToParts(t); out.push({ at: t, label: `${String(p.d).padStart(2, '0')} ${MON[p.m - 1]}` }); }
  } else if (span <= 3 * 366) {
    const months = Math.max(1, [1, 2, 3, 6].find(m => span / (30.4 * m) <= maxTicks) ?? 12);
    for (let y = a.y, m = a.m; out.length < 60; m += months) {
      while (m > 12) { m -= 12; y++; }
      const t = serialOf(y, m);
      if (t > hi) break;
      if (t >= lo) out.push({ at: t, label: m === 1 || out.length === 0 ? `${MON[m - 1]} ${y}` : MON[m - 1] });
    }
  } else {
    const yrs = niceStep(span / 365.25 / maxTicks);
    for (let y = Math.ceil(a.y / yrs) * yrs; out.length < 60; y += Math.max(1, yrs)) { const t = serialOf(y, 1); if (t > hi) break; if (t >= lo) out.push({ at: t, label: String(y) }); }
  }
  return out;
}

function GanttVisual({ v, res, fmt, cross, onCross, onPointMenu, onHoverPoint }: ExtraProps) {
  const theme = useReportTheme();
  const [ref, size] = useBox();
  const { tip, show, hide } = useTip();
  const palette = v.format.palette ?? theme.dataColors;
  const bars = res.rows.map(r => {
    let s = num(r.values[0]), e = num(r.values[1]);
    if (s === null) s = e; if (e === null) e = s;
    if (s !== null && e !== null && e < s) [s, e] = [e, s];
    return { task: r.keys[0], series: r.series, s, e, r };
  }).filter((b): b is typeof b & { s: number; e: number } => b.s !== null && b.e !== null && !!b.task);
  if (!bars.length) return <Note text="No start or end dates for the current filters. Start and end must be date or number columns." />;
  const tasks: CatKey[] = [];
  const seen = new Set<string>();
  for (const b of bars) if (!seen.has(b.task.key)) { seen.add(b.task.key); tasks.push(b.task); }
  const shown = tasks.slice(0, 400);
  const lo0 = Math.min(...bars.map(b => b.s)), hi0 = Math.max(...bars.map(b => b.e));
  const padT = Math.max(1, (hi0 - lo0) * 0.03), lo = lo0 - padT, hi = hi0 + padT;
  const labelW = Math.min(180, Math.max(80, size.w * 0.28)), axisH = 20;
  const rowH = Math.max(18, Math.min(30, (size.h - axisH - 4) / Math.max(1, shown.length)));
  const plotW = Math.max(40, size.w - labelW - 12);
  const X = (t: number) => labelW + ((t - lo) / Math.max(1e-9, hi - lo)) * plotW;
  const height = axisH + shown.length * rowH + 4;
  const ticks = dateTicks(lo, hi, Math.max(3, Math.floor(plotW / 70)));
  const today = Math.floor((Date.now() - EPOCH_MS) / 86400000);
  const catField = v.category[0];
  const sel = selectedKeys(cross, v, catField);
  const seriesIdx = new Map(res.seriesKeys.map((k, i) => [k.key, i]));
  const date = (n: number) => formatValue(n, 'dd-mmm-yyyy').text;
  const isDate = (fmt(bars[0].s) ?? '').length > 0 && /[a-z]/i.test(fmt(bars[0].s));
  const show2 = (n: number) => (isDate ? date(n) : fmt(n));
  const filtersOf = (k: string): Filters => (catField ? [{ field: catField, values: [k] }] : []);
  return (
    <div ref={ref} data-tipbox className="relative h-full w-full overflow-y-auto overflow-x-hidden" onMouseLeave={() => { hide(); onHoverPoint?.(null); }}>
      <svg width={size.w} height={Math.max(height, 20)} className="block" role="img" aria-label="Gantt chart">
        {ticks.map(t => (
          <g key={t.at}>
            <line x1={X(t.at)} x2={X(t.at)} y1={axisH - 4} y2={height} stroke={theme.grid} />
            <text x={X(t.at) + 3} y={12} fontSize={10} fill={theme.muted}>{t.label}</text>
          </g>
        ))}
        {today >= lo && today <= hi && <line x1={X(today)} x2={X(today)} y1={axisH - 6} y2={height} stroke={theme.bad} strokeDasharray="3 3"><title>Today</title></line>}
        {shown.map((t, i) => (
          <text key={t.key} x={4} y={axisH + i * rowH + rowH / 2} dy="0.35em" fontSize={11} fill={theme.foreground} opacity={sel && sel.size && !sel.has(t.key) ? 0.4 : 1}
            style={{ cursor: 'pointer' }} onClick={e => catField && onCross(toggleSelection(cross, v.id, catField, t.key, e.ctrlKey || e.metaKey))}>
            {t.label.length * 6.2 > labelW - 8 ? t.label.slice(0, Math.max(3, Math.floor((labelW - 8) / 6.2) - 1)) + '…' : t.label}<title>{t.label}</title>
          </text>
        ))}
        {bars.map((b, i) => {
          const row = shown.findIndex(t => t.key === b.task.key);
          if (row < 0) return null;
          const y = axisH + row * rowH + rowH * 0.18, h = rowH * 0.64;
          const c = b.series ? colorAt(seriesIdx.get(b.series.key) ?? 0, palette) : v.format.color ?? colorAt(0, palette);
          const x1 = X(b.s), w = Math.max(3, X(b.e) - x1);
          const on = !sel || !sel.size || sel.has(b.task.key);
          const lines = [b.task.label + (b.series ? `, ${b.series.label}` : ''), `${show2(b.s)} to ${show2(b.e)}`, ...(isDate ? [`${Math.round(b.e - b.s).toLocaleString()} days`] : [])];
          return (
            <g key={i} style={{ cursor: 'pointer' }} opacity={on ? 1 : 0.3}
              onClick={e => catField && onCross(toggleSelection(cross, v.id, catField, b.task.key, e.ctrlKey || e.metaKey))}
              onContextMenu={e => { if (!onPointMenu || !catField) return; e.preventDefault(); onPointMenu(pointEvent(filtersOf(b.task.key), b.task.label, e)); }}
              onMouseMove={e => { if (onHoverPoint && catField) onHoverPoint(pointEvent(filtersOf(b.task.key), b.task.label, e)); else if (!v.format.tooltipPage) show(e, lines); }}>
              {b.e === b.s
                ? <path d={`M${x1},${y}l${h / 2},${h / 2}l${-h / 2},${h / 2}l${-h / 2},${-h / 2}Z`} fill={c} />
                : <rect x={x1} y={y} width={w} height={h} rx={3} fill={c} />}
              {v.format.showLabels && w > 60 && <text x={x1 + 4} y={y + h / 2} dy="0.35em" fontSize={10} fill="#fff" style={{ pointerEvents: 'none' }}>{show2(b.s)}</text>}
            </g>
          );
        })}
      </svg>
      {tasks.length > shown.length && <div role="note" className="px-2 text-[10px]" style={{ color: theme.muted }}>Showing the first {shown.length} of {tasks.length.toLocaleString()} tasks.</div>}
      <Tip tip={tip} />
    </div>
  );
}

// ── Bullet ───────────────────────────────────────────────────────────────

function BulletVisual({ v, res, fmt, cross, onCross, onPointMenu, onHoverPoint }: ExtraProps) {
  const theme = useReportTheme();
  const [ref, size] = useBox();
  const { tip, show, hide } = useTip();
  const hasTarget = !!v.secondary?.length;
  const items = (v.category.length ? res.rows : [{ keys: [] as CatKey[], values: res.totals }]).slice(0, 40).map(r => ({ key: r.keys[0]?.key, label: r.keys[0]?.label ?? '', actual: num(r.values[0]) ?? 0, target: hasTarget ? num(r.values[1]) : null }));
  const max = Math.max(...items.map(i => Math.max(i.actual, i.target ?? 0) * 1.1), 1e-9);
  const labelW = v.category.length ? Math.min(140, Math.max(60, size.w * 0.25)) : 8, valueW = 92;
  const plotW = Math.max(30, size.w - labelW - valueW - 8);
  const rowH = Math.max(22, Math.min(54, (size.h - 4) / items.length));
  const X = (n: number) => labelW + Math.max(0, Math.min(1, n / max)) * plotW;
  const catField = v.category[0];
  const sel = selectedKeys(cross, v, catField);
  const color = v.format.color ?? colorAt(0, v.format.palette ?? theme.dataColors);
  return (
    <div ref={ref} data-tipbox className="relative h-full w-full overflow-y-auto overflow-x-hidden" onMouseLeave={() => { hide(); onHoverPoint?.(null); }}>
      <svg width={size.w} height={Math.max(items.length * rowH + 4, 20)} className="block" role="img" aria-label="Bullet chart">
        {items.map((it, i) => {
          const y = 2 + i * rowH, h = Math.min(rowH * 0.7, 28), top = y + (rowH - h) / 2;
          const ref0 = it.target && it.target > 0 ? it.target : max / 1.1;
          // grey bands: poor (to 60% of the target), fair (to 90%), good (beyond)
          const bands = [[0, 0.6], [0.6, 0.9], [0.9, max / ref0]].map(([a, b]) => [X(a * ref0), X(Math.min(b * ref0, max))]);
          const good = it.target === null ? null : v.format.lowerIsBetter ? it.actual <= it.target : it.actual >= it.target;
          const barColor = good === null ? color : good ? theme.good : theme.bad;
          const on = !sel || !sel.size || (it.key !== undefined && sel.has(it.key));
          const filters: Filters = catField && it.key ? [{ field: catField, values: [it.key] }] : [];
          const pct = it.target ? Math.round((it.actual / it.target) * 100) : null;
          return (
            <g key={it.key ?? i} opacity={on ? 1 : 0.35} style={{ cursor: catField ? 'pointer' : 'default' }}
              onClick={e => catField && it.key && onCross(toggleSelection(cross, v.id, catField, it.key, e.ctrlKey || e.metaKey))}
              onContextMenu={e => { if (!onPointMenu || !filters.length) return; e.preventDefault(); onPointMenu(pointEvent(filters, it.label, e)); }}
              onMouseMove={e => { if (onHoverPoint && filters.length) onHoverPoint(pointEvent(filters, it.label, e)); else if (!v.format.tooltipPage) show(e, [it.label || 'Total', `Actual: ${fmt(it.actual)}`, ...(it.target !== null ? [`Target: ${fmt(it.target, 1)}`, `${pct}% of target`] : [])]); }}>
              {catField && <text x={4} y={y + rowH / 2} dy="0.35em" fontSize={11} fill={theme.foreground}>{it.label.length * 6.2 > labelW - 8 ? it.label.slice(0, Math.max(3, Math.floor((labelW - 8) / 6.2) - 1)) + '…' : it.label}</text>}
              {bands.map(([a, b], j) => <rect key={j} x={a} y={top} width={Math.max(0, b - a)} height={h} fill={mix(theme.card, theme.foreground, [0.22, 0.13, 0.06][j])} />)}
              <rect x={labelW} y={top + h * 0.32} width={Math.max(0, X(it.actual) - labelW)} height={h * 0.36} fill={barColor} />
              {it.target !== null && <line x1={X(it.target)} x2={X(it.target)} y1={top + h * 0.12} y2={top + h * 0.88} stroke={theme.foreground} strokeWidth={2.5} />}
              <text x={size.w - 4} y={y + rowH / 2} dy="0.35em" fontSize={11} textAnchor="end" fill={theme.foreground} className="tabular-nums">{fmt(it.actual)}{pct !== null ? ` (${pct}%)` : ''}</text>
            </g>
          );
        })}
      </svg>
      <Tip tip={tip} />
    </div>
  );
}

// ── Row-level visuals: histogram, box plot, key influencers ─────────────

type RowOut =
  | { kind: 'histogram'; bins: Bin[]; keys: string[][]; n: number; mean: number; median: number; error?: string; sample?: { n: number; of: number } }
  | { kind: 'boxPlot'; groups: { key?: string; label: string; stats: BoxStats }[]; more: number; error?: string; sample?: { n: number; of: number } }
  | { kind: 'keyInfluencers'; result: InfluenceResult; error?: string }
  | { kind: 'error'; error: string };

/** Works out a row-level visual (shared by drawing it and exporting its data). */
export function rowVisualData(model: Model, v: Visual, filters: VisualFilter[]): RowOut | null {
  const value = v.values[0];
  if (!value) return null;
  if (v.type === 'keyInfluencers') {
    if (!v.category.length) return null;
    const result = keyInfluencers(model, value, v.category, filters, { positive: v.format.positive });
    return result.error ? { kind: 'error', error: result.error } : { kind: 'keyInfluencers', result };
  }
  if (!value.table || !value.column) return { kind: 'error', error: `A ${VISUAL_LABEL[v.type].toLowerCase()} needs a number column as its value, not a measure.` };
  if (model.columnType(value) !== 'number' && model.columnType(value) !== 'date') return { kind: 'error', error: `${value.column} is not a number column.` };
  const fields = [plain(value), ...(v.type === 'boxPlot' && v.category[0] ? [plain(v.category[0])] : [])];
  const set = readRows(model, fields, filters);
  if (set.error) return { kind: 'error', error: set.error };
  const xs = set.cols[0].values;
  if (v.type === 'histogram') {
    const nums = xs.filter((x): x is number => typeof x === 'number' && Number.isFinite(x));
    const bins = histogram(nums, v.format.bins);
    const keys = bins.map(() => new Set<string>());
    const step = bins.length ? bins[0].hi - bins[0].lo : 1;
    xs.forEach((x, i) => {
      if (typeof x !== 'number' || !bins.length) return;
      const bi = Math.max(0, Math.min(bins.length - 1, step ? Math.floor((x - bins[0].lo) / step + 1e-9) : 0));
      const k = set.cols[0].keys?.[i]?.key;
      if (k && keys[bi].size < 20000) keys[bi].add(k);
    });
    return { kind: 'histogram', bins, keys: keys.map(s => [...s]), n: nums.length, mean: nums.reduce((a, b) => a + b, 0) / Math.max(1, nums.length), median: quantile(nums, 0.5), sample: set.sample };
  }
  const groups = new Map<string, { key?: string; label: string; sort: number | string; xs: number[] }>();
  xs.forEach((x, i) => {
    if (typeof x !== 'number') return;
    const k = set.cols[1]?.keys?.[i];
    const id = k?.key ?? 'all';
    let g = groups.get(id);
    if (!g) { g = { key: k?.key, label: k?.label ?? model.fieldLabel(plain(value)), sort: k?.sort ?? 0, xs: [] }; groups.set(id, g); }
    g.xs.push(x);
  });
  const all = [...groups.values()].sort((a, b) => b.xs.length - a.xs.length);
  const kept = all.slice(0, 40).sort((a, b) => cmpSort(a.sort, b.sort));
  return { kind: 'boxPlot', groups: kept.map(g => ({ key: g.key, label: g.label, stats: boxStats(g.xs)! })), more: all.length - kept.length, sample: set.sample };
}

function RowVisual({ visual: v, filters, cross, onCross, showTable, onPointMenu, onHoverPoint }: BodyProps) {
  const model = useStore(s => s.model);
  const ready = !!v.values[0] && (v.type !== 'keyInfluencers' || v.category.length > 0);
  const job = useScheduled('x' + JSON.stringify([v.type, v.values, v.category, filters, v.format.bins, v.format.positive]), () => rowVisualData(model, v, filters), ready, { big: 3 });
  if (!ready) return <Note text={v.type === 'keyInfluencers' ? 'Add a column to Analyse and the fields that might explain it to Explain by.' : `Add a number column as the value of the ${VISUAL_LABEL[v.type].toLowerCase()}.`} />;
  if (job.value === undefined) return <VisualSkeleton v={v} />;
  const out = job.value;
  if (!out) return <Note text="Add fields in the pane on the right." />;
  if (out.kind === 'error') return <Note warn text={out.error} />;
  const fmtStr = v.format.numberFormat || model.fieldFormat({ ...v.values[0], agg: undefined }) || '#,##0.##';
  const fmt = (n: number) => formatValue(n, fmtStr).text;
  if (showTable) {
    const t = rowTable(model, v, out, fmt);
    return <MiniTable head={t[0]} rows={t.slice(1)} />;
  }
  const body = out.kind === 'histogram' ? <HistogramVisual v={v} out={out} fmt={fmt} cross={cross} onCross={onCross} />
    : out.kind === 'boxPlot' ? <BoxPlotVisual v={v} out={out} fmt={fmt} cross={cross} onCross={onCross} onPointMenu={onPointMenu} onHoverPoint={onHoverPoint} />
    : <InfluencersVisual v={v} r={out.result} fmt={fmt} cross={cross} onCross={onCross} />;
  // a big table's rows are read as a random sample: say so
  const note = sampleNote(out.kind === 'keyInfluencers' ? out.result.sample : out.sample);
  if (!note) return body;
  return <div className="relative h-full w-full">{body}<div className="pointer-events-none absolute bottom-0 left-3 text-[10px] text-slate-500">{note}</div></div>;
}

/** A row-level visual as a table (for "Show as table" and CSV export). */
function rowTable(model: Model, v: Visual, out: RowOut, fmt: (n: number) => string = String): string[][] {
  if (out.kind === 'histogram') return [[`${model.fieldLabel({ ...v.values[0], agg: undefined })} from`, 'To', 'Rows'], ...out.bins.map(b => [fmt(b.lo), fmt(b.hi), String(b.count)])];
  if (out.kind === 'boxPlot') return [[v.category[0] ? model.fieldLabel(v.category[0]) : 'Group', 'Rows', 'Minimum', 'Lower quartile', 'Median', 'Upper quartile', 'Maximum', 'Average', 'Outliers'],
    ...out.groups.map(g => [g.label, String(g.stats.n), fmt(g.stats.min), fmt(g.stats.q1), fmt(g.stats.median), fmt(g.stats.q3), fmt(g.stats.max), fmt(g.stats.mean), String(g.stats.outliers.length)])];
  if (out.kind === 'keyInfluencers') {
    const r = out.result;
    const val = (n: number) => (r.kind === 'rate' ? `${Math.round(n * 1000) / 10}%` : fmt(n));
    return [['Effect', 'Field', 'Value', r.kind === 'rate' ? `Share ${r.positive}` : `Average ${r.targetLabel}`, 'Everywhere else', 'Times', 'Rows'],
      ...[...r.up.map(x => ['Raises', x] as const), ...r.down.map(x => ['Lowers', x] as const)].map(([e, x]) => [e, x.fieldLabel, x.label, val(x.inside), val(x.outside), isFinite(x.ratio) ? (Math.round(x.ratio * 100) / 100).toString() : '', String(x.count)])];
  }
  return [];
}

/** The data of a new visual as rows for a CSV file, header first; null for other visuals. */
export function extraCsv(model: Model, v: Visual, filters: VisualFilter[]): string[][] | null {
  if (!EXTRA_TYPES.includes(v.type) || v.type === 'qa') return null;
  if (v.type === 'boxPlot' || v.type === 'histogram' || v.type === 'keyInfluencers') {
    const out = rowVisualData(model, v, filters);
    return out && out.kind !== 'error' ? rowTable(model, v, out) : [];
  }
  const q = visualQueryInput(model, v, filters);
  if (!q) return [];
  const res = runQuery(model, q);
  const head = [...q.category.map(c => model.fieldLabel(c)), ...(q.series ? [model.fieldLabel(q.series)] : []), ...q.values.map(f => model.fieldLabel(f))];
  return [head, ...res.rows.map(r => [...r.keys.map(k => k.label), ...(q.series ? [r.series?.label ?? ''] : []), ...r.values.map((x, i) => (x === null ? '' : typeof x === 'number' && model.columnType(q.values[i]) !== 'date' ? String(x) : formatValue(x, model.fieldFormat(q.values[i]) ?? (typeof x === 'number' ? 'yyyy-mm-dd' : undefined)).text))])];
}

function MiniTable({ head, rows }: { head: string[]; rows: string[][] }) {
  const theme = useReportTheme();
  return (
    <div className="h-full overflow-auto px-1">
      <table className="w-full text-xs">
        <thead className="sticky top-0" style={{ background: theme.card }}><tr>{head.map((h, i) => <th key={i} className={cx('whitespace-nowrap border-b-2 px-2 py-1.5 font-semibold', i ? 'text-right' : 'text-left')} style={{ color: theme.muted, borderColor: theme.border }}>{h}</th>)}</tr></thead>
        <tbody>{rows.map((r, i) => <tr key={i} className="border-b" style={{ borderColor: theme.grid }}>{r.map((c, j) => <td key={j} className={cx('whitespace-nowrap px-2 py-1', j ? 'text-right tabular-nums' : '')} style={{ color: theme.foreground }}>{c}</td>)}</tr>)}</tbody>
      </table>
    </div>
  );
}

function HistogramVisual({ v, out, fmt, cross, onCross }: { v: Visual; out: Extract<RowOut, { kind: 'histogram' }>; fmt: (n: number) => string; cross?: CrossFilter; onCross: (cf?: CrossFilter) => void }) {
  const theme = useReportTheme();
  const field = plain(v.values[0]);
  const sel = cross?.visualId === v.id ? cross.filters[0] : undefined;
  const isSel = (i: number) => !!sel && out.keys[i].length > 0 && out.keys[i].every(k => sel.values.includes(k));
  const color = v.format.color ?? colorAt(0, v.format.palette ?? theme.dataColors);
  const data: ChartData<'bar'> = {
    labels: out.bins.map(b => (b.lo === b.hi ? fmt(b.lo) : `${fmt(b.lo)} to ${fmt(b.hi)}`)),
    datasets: [{ label: 'Rows', data: out.bins.map(b => b.count), backgroundColor: out.bins.map((_, i) => (sel && !isSel(i) ? color + '55' : color)), borderColor: theme.card, borderWidth: 1, barPercentage: 1, categoryPercentage: 1 }],
  };
  const opts: ChartOptions<'bar'> = {
    responsive: true, maintainAspectRatio: false, animation: { duration: 250 },
    plugins: { legend: { display: false }, tooltip: { backgroundColor: '#0f172a', callbacks: { label: c => `${(c.raw as number).toLocaleString()} rows (${Math.round(((c.raw as number) / Math.max(1, out.n)) * 1000) / 10}%)` } }, meebiLabels: { enabled: !!v.format.showLabels, ink: theme.foreground, fmt: (n: number) => n.toLocaleString() } } as ChartOptions<'bar'>['plugins'],
    scales: { x: { grid: { display: false }, ticks: { color: theme.muted, font: { size: 10 }, maxRotation: 45, autoSkip: true } }, y: { beginAtZero: true, grid: { color: theme.grid }, border: { display: false }, ticks: { color: theme.muted, font: { size: 10 }, precision: 0 }, title: { display: true, text: 'Rows', color: theme.muted, font: { size: 10 } } } },
    onClick: (_e, els) => {
      if (!els.length) { onCross(undefined); return; }
      const i = els[0].index;
      if (!out.keys[i].length) return;
      onCross(isSel(i) && sel!.values.length === out.keys[i].length ? undefined : { visualId: v.id, filters: [{ field, values: out.keys[i] }] });
    },
  };
  return (
    <div className="flex h-full flex-col px-2 pb-1">
      <div className="min-h-0 flex-1"><Bar data={data} options={opts} /></div>
      <div className="px-1 text-[10px]" style={{ color: theme.muted }}>{out.n.toLocaleString()} rows · average {fmt(out.mean)} · median {fmt(out.median)} · {out.bins.length} bins</div>
    </div>
  );
}

function BoxPlotVisual({ v, out, fmt, cross, onCross, onPointMenu, onHoverPoint }: { v: Visual; out: Extract<RowOut, { kind: 'boxPlot' }>; fmt: (n: number) => string; cross?: CrossFilter; onCross: (cf?: CrossFilter) => void; onPointMenu?: (p: PointEvent) => void; onHoverPoint?: (p: PointEvent | null) => void }) {
  const theme = useReportTheme();
  const [ref, size] = useBox();
  const { tip, show, hide } = useTip();
  const gs = out.groups;
  const lo = Math.min(...gs.map(g => g.stats.min)), hi = Math.max(...gs.map(g => g.stats.max));
  const span = hi - lo || Math.abs(hi) || 1;
  const yMin = lo - span * 0.05, yMax = hi + span * 0.05;
  const axisW = 52, bottom = 20, top = 8;
  const H = Math.max(20, size.h - bottom - top);
  const Y = (x: number) => top + (1 - (x - yMin) / (yMax - yMin)) * H;
  const step = (size.w - axisW - 8) / Math.max(1, gs.length), bw = Math.max(6, Math.min(48, step * 0.5));
  const cx0 = (i: number) => axisW + i * step + step / 2;
  const catField = v.category[0];
  const sel = selectedKeys(cross, v, catField);
  const color = v.format.color ?? colorAt(0, v.format.palette ?? theme.dataColors);
  const ticks = Array.from({ length: 5 }, (_, i) => yMin + ((yMax - yMin) * i) / 4);
  return (
    <div ref={ref} data-tipbox className="relative h-full w-full overflow-hidden" onMouseLeave={() => { hide(); onHoverPoint?.(null); }}>
      <svg width={size.w} height={size.h} className="block" role="img" aria-label="Box plot">
        {ticks.map((t, i) => <g key={i}><line x1={axisW} x2={size.w - 4} y1={Y(t)} y2={Y(t)} stroke={theme.grid} /><text x={axisW - 4} y={Y(t)} dy="0.35em" fontSize={10} textAnchor="end" fill={theme.muted}>{fmt(t)}</text></g>)}
        {gs.map((g, i) => {
          const s = g.stats, x = cx0(i);
          const on = !sel || !sel.size || (g.key !== undefined && sel.has(g.key));
          const filters: Filters = catField && g.key ? [{ field: catField, values: [g.key] }] : [];
          return (
            <g key={g.key ?? i} opacity={on ? 1 : 0.3} style={{ cursor: catField ? 'pointer' : 'default' }}
              onClick={e => catField && g.key && onCross(toggleSelection(cross, v.id, catField, g.key, e.ctrlKey || e.metaKey))}
              onContextMenu={e => { if (!onPointMenu || !filters.length) return; e.preventDefault(); onPointMenu(pointEvent(filters, g.label, e)); }}
              onMouseMove={e => { if (onHoverPoint && filters.length) onHoverPoint(pointEvent(filters, g.label, e)); else if (!v.format.tooltipPage) show(e, [g.label, `${s.n.toLocaleString()} rows`, `Median ${fmt(s.median)}, average ${fmt(s.mean)}`, `Middle half ${fmt(s.q1)} to ${fmt(s.q3)}`, `Range ${fmt(s.min)} to ${fmt(s.max)}`, ...(s.outliers.length ? [`${s.outliers.length} outlier${s.outliers.length > 1 ? 's' : ''}`] : [])]); }}>
              <rect x={x - step / 2} y={top} width={step} height={H} fill="transparent" />
              <line x1={x} x2={x} y1={Y(s.highWhisker)} y2={Y(s.q3)} stroke={theme.muted} />
              <line x1={x} x2={x} y1={Y(s.q1)} y2={Y(s.lowWhisker)} stroke={theme.muted} />
              <line x1={x - bw / 4} x2={x + bw / 4} y1={Y(s.highWhisker)} y2={Y(s.highWhisker)} stroke={theme.muted} />
              <line x1={x - bw / 4} x2={x + bw / 4} y1={Y(s.lowWhisker)} y2={Y(s.lowWhisker)} stroke={theme.muted} />
              <rect x={x - bw / 2} y={Y(s.q3)} width={bw} height={Math.max(1, Y(s.q1) - Y(s.q3))} fill={color} fillOpacity={0.35} stroke={color} rx={2} />
              <line x1={x - bw / 2} x2={x + bw / 2} y1={Y(s.median)} y2={Y(s.median)} stroke={color} strokeWidth={2.5} />
              <path d={`M${x - 3},${Y(s.mean) - 3}l6,6m0,-6l-6,6`} stroke={theme.foreground} strokeWidth={1.2} />
              {s.outliers.slice(0, 200).map((o, j) => <circle key={j} cx={x + ((j % 5) - 2) * 1.5} cy={Y(o)} r={2.5} fill="none" stroke={color} />)}
              <text x={x} y={size.h - 6} fontSize={10} textAnchor="middle" fill={theme.muted}>{g.label.length > Math.max(4, step / 6.5) ? g.label.slice(0, Math.max(3, Math.floor(step / 6.5) - 1)) + '…' : g.label}</text>
            </g>
          );
        })}
      </svg>
      {out.more > 0 && <div className="absolute right-2 top-0 text-[10px]" style={{ color: theme.muted }}>Largest 40 groups shown</div>}
      <Tip tip={tip} />
    </div>
  );
}

function InfluencersVisual({ v, r, fmt, cross, onCross }: { v: Visual; r: InfluenceResult; fmt: (n: number) => string; cross?: CrossFilter; onCross: (cf?: CrossFilter) => void }) {
  const model = useStore(s => s.model);
  const theme = useReportTheme();
  const [dir, setDir] = useState<'up' | 'down'>('up');
  const [chosen, setChosen] = useState(0);
  const list = dir === 'up' ? r.up : r.down;
  const cur: Influencer | undefined = list[Math.min(chosen, list.length - 1)];
  const val = (n: number) => (r.kind === 'rate' ? `${Math.round(n * 1000) / 10}%` : fmt(n));
  const keysOf = (x: Influencer): string[] => {
    if (x.key) return [x.key];
    if (!x.range) return [];
    const fc = model.fieldCodes(plain(x.field));
    return fc ? fc.keys.filter(k => typeof k.sort === 'number' && k.sort >= x.range![0] && k.sort <= x.range![1]).map(k => k.key) : [];
  };
  const select = (x: Influencer, i: number) => {
    setChosen(i);
    const keys = keysOf(x);
    if (!keys.length) return;
    const same = cross?.visualId === v.id && cross.filters[0] && fieldKey(cross.filters[0].field) === fieldKey(plain(x.field)) && cross.filters[0].values.length === keys.length && keys.every(k => cross.filters[0].values.includes(k));
    onCross(same ? undefined : { visualId: v.id, filters: [{ field: plain(x.field), values: keys }] });
  };
  const goal = r.kind === 'rate' ? `to be ${r.positive}` : dir === 'up' ? 'to increase' : 'to decrease';
  const maxV = cur ? Math.max(cur.inside, cur.outside, 1e-9) : 1;
  const color = v.format.color ?? colorAt(0, v.format.palette ?? theme.dataColors);
  return (
    <div className="flex h-full flex-col px-3 pb-2 text-xs" style={{ color: theme.foreground }}>
      <div className="mb-1.5 flex items-center gap-1">
        <span className="mr-1" style={{ color: theme.muted }}>What influences {r.targetLabel} {goal}</span>
        <div className="ml-auto flex rounded-md border p-0.5" style={{ borderColor: theme.border }}>
          {(['up', 'down'] as const).map(d => (
            <button type="button" key={d} onClick={() => { setDir(d); setChosen(0); }} className={cx('flex items-center gap-1 rounded px-2 py-0.5', dir === d && 'font-semibold')} style={dir === d ? { background: mix(theme.card, theme.accent, 0.15), color: theme.accent } : { color: theme.muted }}>
              {d === 'up' ? <TrendingUp className="h-3 w-3" /> : <TrendingDown className="h-3 w-3" />}{r.kind === 'rate' ? (d === 'up' ? 'More likely' : 'Less likely') : d === 'up' ? 'Raises it' : 'Lowers it'}
            </button>
          ))}
        </div>
      </div>
      {!list.length ? <div className="flex flex-1 items-center justify-center text-center" style={{ color: theme.muted }}>Nothing {dir === 'up' ? 'raises' : 'lowers'} {r.targetLabel} by more than chance in these {r.rows.toLocaleString()} rows.</div> : (
        <div className="flex min-h-0 flex-1 gap-3">
          <div className="min-h-0 w-1/2 overflow-auto">
            {list.map((x, i) => (
              <button type="button" key={`${x.fieldLabel}${x.label}`} onClick={() => select(x, i)} className="mb-1 block w-full rounded-md border px-2 py-1 text-left"
                style={{ borderColor: cur === x ? theme.accent : theme.border, background: cur === x ? mix(theme.card, theme.accent, 0.08) : undefined }}>
                <div className="truncate"><span style={{ color: theme.muted }}>{x.fieldLabel} is</span> <b>{x.label}</b></div>
                <div className="mt-0.5 flex items-center gap-1.5">
                  <div className="h-1.5 flex-1 rounded" style={{ background: theme.grid }}><div className="h-1.5 rounded" style={{ width: `${Math.min(100, (Math.abs(x.diff) / Math.max(...list.map(y => Math.abs(y.diff)), 1e-9)) * 100)}%`, background: dir === 'up' ? theme.good : theme.bad }} /></div>
                  <span className="shrink-0 tabular-nums" style={{ color: theme.muted }}>{isFinite(x.ratio) && x.ratio > 0 ? `${Math.round((x.ratio >= 1 ? x.ratio : 1 / x.ratio) * 10) / 10}x` : ''}</span>
                </div>
              </button>
            ))}
          </div>
          {cur && (
            <div className="flex min-w-0 flex-1 flex-col">
              <p className="leading-snug">{sayInfluencer(r, cur, fmt)}</p>
              <div className="mt-2 space-y-1.5">
                {[[`${cur.fieldLabel} is ${cur.label}`, cur.inside], ['Everything else', cur.outside]].map(([l, n]) => (
                  <div key={l as string}>
                    <div className="flex justify-between gap-2"><span className="truncate" style={{ color: theme.muted }}>{l}</span><span className="tabular-nums font-medium">{val(n as number)}</span></div>
                    <div className="h-3 rounded" style={{ background: theme.grid }}><div className="h-3 rounded" style={{ width: `${Math.max(1, ((n as number) / maxV) * 100)}%`, background: l === 'Everything else' ? theme.muted : color }} /></div>
                  </div>
                ))}
              </div>
              <p className="mt-auto pt-2 text-[10px]" style={{ color: theme.muted }}>{cur.count.toLocaleString()} of {r.rows.toLocaleString()} rows ({Math.round(cur.share * 100)}%). Overall {r.kind === 'rate' ? `share ${val(r.overall)}` : `average ${val(r.overall)}`}. Click a factor to filter the page by it.</p>
            </div>
          )}
        </div>
      )}
    </div>
  );
}

// ── Q&A ──────────────────────────────────────────────────────────────────

function QaVisual({ visual: v, filters }: BodyProps) {
  const model = useStore(s => s.model);
  const theme = useReportTheme();
  const [q, setQ] = useState(v.format.question ?? '');
  const asked = v.format.question?.trim();
  const job = useScheduled('qa' + JSON.stringify([asked]), () => (asked ? converse(asked, model) : null), !!asked, { big: 4 });
  const ideas = useMemo(() => { try { return starters(model).slice(0, 4); } catch { return []; } }, [model]);
  const ask = (text: string) => { setQ(text); useStore.getState().setVisualFormatSilently(v.id, { question: text.trim() || undefined }); };
  const reply = asked ? job.value : null;
  return (
    <div className="flex h-full flex-col gap-1.5 px-3 pb-2">
      <form className="flex gap-1.5" onSubmit={e => { e.preventDefault(); ask(q); }} onMouseDown={e => e.stopPropagation()}>
        <div className="relative flex-1">
          <MessageSquare className="pointer-events-none absolute left-2 top-2 h-3.5 w-3.5" style={{ color: theme.muted }} />
          <input value={q} onChange={e => setQ(e.target.value)} placeholder="Ask a question about your data" aria-label="Question"
            className="h-8 w-full rounded-md border pl-7 pr-2 text-sm focus:outline-none" style={{ borderColor: theme.border, background: theme.card, color: theme.foreground }} />
        </div>
        <button type="submit" className="flex h-8 w-8 items-center justify-center rounded-md text-white" style={{ background: theme.accent }} title="Ask"><Send className="h-3.5 w-3.5" /></button>
      </form>
      {!asked && (
        <div className="flex flex-wrap gap-1.5 pt-1">
          {ideas.map(x => <button type="button" key={x} onClick={() => ask(x)} className="rounded-full border px-2.5 py-0.5 text-xs" style={{ borderColor: theme.border, color: theme.muted }}>{x}</button>)}
        </div>
      )}
      {asked && job.value === undefined && <div className="h-3 w-2/3 rounded mb-skeleton" />}
      {asked && job.value === null && <p className="text-xs" style={{ color: theme.muted }}>No answer for that. Try naming a number and how to split it, for example "sales by region".</p>}
      {reply && (
        <div className="flex min-h-0 flex-1 flex-col gap-1">
          <p className="text-sm leading-snug" style={{ color: theme.foreground }}>{reply.text}</p>
          {reply.points.length > 0 && !reply.visual && <ul className="list-disc space-y-0.5 pl-4 text-xs" style={{ color: theme.foreground }}>{reply.points.slice(0, 4).map((p, i) => <li key={i}>{p}</li>)}</ul>}
          {reply.visual && (
            <div className="relative min-h-0 flex-1">
              <VisualBody visual={{ ...reply.visual, id: `${v.id}:answer`, layout: v.layout, format: { ...reply.visual.format, interactions: undefined } } as Visual} filters={[...filters, ...(reply.visual.filters ?? [])]} onCross={() => undefined} />
              <button type="button" className="no-print absolute right-0 top-0 flex items-center gap-1 rounded border px-1.5 py-0.5 text-[10px]" style={{ borderColor: theme.border, color: theme.muted, background: theme.card }}
                title="Add this chart to the page as a visual of its own" onMouseDown={e => e.stopPropagation()}
                onClick={() => { useStore.getState().addVisual({ ...reply.visual!, title: reply.visual!.title ?? asked }); }}><Plus className="h-3 w-3" />Add as visual</button>
            </div>
          )}
          {reply.followUps.length > 0 && <div className="flex flex-wrap gap-1">{reply.followUps.slice(0, 3).map(x => <button type="button" key={x} onClick={() => ask(x)} className="rounded-full border px-2 py-0.5 text-[11px]" style={{ borderColor: theme.border, color: theme.muted }}>{x}</button>)}</div>}
        </div>
      )}
    </div>
  );
}

export const isExtra = (t: VisualType) => EXTRA_TYPES.includes(t);
