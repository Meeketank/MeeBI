// MeeVisuals: report visuals that other BI tools sell as custom visuals (speedometer, word cloud,
// tornado, sunburst, chord, candlestick, calendar heatmap, Pareto, control chart, dumbbell,
// lollipop, radial bar, waffle, liquid fill, Marimekko, slope and packed bubbles). Each is plain
// SVG drawn from the visual's query, with the same tooltips and cross-filtering as the others.

import React, { useMemo } from 'react';
import { useStore, type CrossFilter } from '../../store/store';
import type { FieldRef, Value, Visual } from '../../engine/types';
import type { CatKey } from '../../engine/model';
import type { QueryResult } from '../../engine/query';
import { mix } from '../../engine/reportTheme';
import { toggleSelection } from '../../engine/reportOps';
import { niceStep } from '../../engine/vizStats';
import { serialToParts, dateToSerial } from '../../engine/values';
import { colorAt, fieldKey, useReportTheme, meeDayField } from './visualData';
import { Note, Tip, useBox, useTip, type ExtraProps } from './extraParts';
import type { PointEvent } from './VisualBody';
import { StreamVisual, RoseVisual, IcicleVisual, ParallelVisual, QuadrantVisual, SwarmVisual } from './MeeVisuals2';
import { maxOf, minOf } from '../../engine/safeMath';

export type Filters = { field: FieldRef; values: string[] }[];
export const num = (x: Value | undefined) => (typeof x === 'number' && Number.isFinite(x) ? x : null);
export const TAU = Math.PI * 2;
export const clip = (s: string, n: number) => (s.length > n ? `${s.slice(0, Math.max(1, n - 1))}…` : s);

/** Keys of `field` selected in this visual, or null when nothing in it is selected. */
function selectedKeys(cross: CrossFilter | undefined, v: Visual, f: FieldRef | undefined): Set<string> | null {
  if (cross?.visualId !== v.id) return null;
  const hit = f ? cross.filters.find(x => fieldKey(x.field) === fieldKey(f)) : undefined;
  return new Set(hit?.values ?? []);
}
export function pick(cross: CrossFilter | undefined, v: Visual, filters: Filters, onCross: (cf?: CrossFilter) => void) {
  const same = cross?.visualId === v.id && cross.filters.length === filters.length && filters.every(f => cross.filters.some(c => fieldKey(c.field) === fieldKey(f.field) && c.values.length === 1 && c.values[0] === f.values[0]));
  onCross(same ? undefined : { visualId: v.id, filters });
}
const pointEvent = (filters: Filters, label: string, e: React.MouseEvent): PointEvent => ({ filters, label, x: e.clientX, y: e.clientY });

/** The visual's category fields as its query groups them (plain dates by day), for click filters. */
export function useCats(v: Visual): FieldRef[] {
  const model = useStore(s => s.model);
  return v.category.map(f => meeDayField(model, f));
}

/** Shared click, right-click and hover handling for one category mark. */
export function useMarks(p: ExtraProps) {
  const { v, cross, onCross, onPointMenu, onHoverPoint } = p;
  const { tip, show, hide } = useTip();
  const cat = useCats(v)[0];
  const model = useStore(st => st.model);
  /** A value field's name as the field list shows it. */
  const name = (f: FieldRef | undefined, fallback: string) => (f ? f.label || model.fieldLabel(f) : fallback);
  const sel = selectedKeys(cross, v, cat);
  const on = (key?: string) => !sel || !sel.size || (key !== undefined && sel.has(key));
  const handlers = (key: string | undefined, label: string, lines: string[], filters?: Filters) => {
    const f: Filters = filters ?? (cat && key ? [{ field: cat, values: [key] }] : []);
    return {
      style: { cursor: f.length ? 'pointer' : 'default' } as React.CSSProperties,
      onClick: (e: React.MouseEvent) => { if (!f.length) return; if (filters) pick(cross, v, f, onCross); else onCross(toggleSelection(cross, v.id, cat!, key!, e.ctrlKey || e.metaKey)); },
      onContextMenu: (e: React.MouseEvent) => { if (!onPointMenu || !f.length) return; e.preventDefault(); onPointMenu(pointEvent(f, label, e)); },
      onMouseMove: (e: React.MouseEvent) => { if (onHoverPoint && f.length) onHoverPoint(pointEvent(f, label, e)); else if (!v.format.tooltipPage) show(e, lines); },
    };
  };
  return { tip, hide, on, handlers, name };
}

export function Frame({ children, label, onLeave, tip, svg = true, size, setRef }: { children: React.ReactNode; label: string; onLeave: () => void; tip: ReturnType<typeof useTip>['tip']; svg?: boolean; size: { w: number; h: number }; setRef: (el: HTMLDivElement | null) => void }) {
  return (
    <div ref={setRef} data-tipbox className="relative h-full w-full overflow-hidden" onMouseLeave={onLeave}>
      {svg ? <svg width={size.w} height={size.h} className="block" role="img" aria-label={label}>{children}</svg> : children}
      <Tip tip={tip} />
    </div>
  );
}

/** Ticks for an axis from lo to hi. */
export function ticks(lo: number, hi: number, want = 5): number[] {
  if (!(hi > lo)) return [lo];
  const step = niceStep((hi - lo) / want);
  const out: number[] = [];
  for (let t = Math.ceil(lo / step) * step; t <= hi + step * 1e-9; t += step) out.push(Math.abs(t) < step * 1e-9 ? 0 : t);
  return out;
}
export const niceMax = (x: number) => { if (!(x > 0)) return 1; const s = niceStep(x / 5); return Math.ceil(x / s) * s; };

/** Points on a circle; angles in radians, 0 at 12 o'clock, clockwise. */
export const polar = (cx: number, cy: number, r: number, a: number) => [cx + r * Math.sin(a), cy - r * Math.cos(a)] as const;
export function arcPath(cx: number, cy: number, r0: number, r1: number, a0: number, a1: number): string {
  const large = a1 - a0 > Math.PI ? 1 : 0;
  const [x0, y0] = polar(cx, cy, r1, a0), [x1, y1] = polar(cx, cy, r1, a1);
  if (r0 <= 0) return `M${cx},${cy}L${x0},${y0}A${r1},${r1} 0 ${large} 1 ${x1},${y1}Z`;
  const [x2, y2] = polar(cx, cy, r0, a1), [x3, y3] = polar(cx, cy, r0, a0);
  return `M${x0},${y0}A${r1},${r1} 0 ${large} 1 ${x1},${y1}L${x2},${y2}A${r0},${r0} 0 ${large} 0 ${x3},${y3}Z`;
}

export function rowsOf(res: QueryResult, limit = 500) {
  return res.rows.filter(r => r.keys.length).slice(0, limit).map(r => ({ key: r.keys[0].key, label: r.keys[0].label, values: r.values, keys: r.keys, series: r.series }));
}

// ── MeeDial (speedometer) ───────────────────────────────────────────────

function DialVisual({ v, res, fmt }: ExtraProps) {
  const theme = useReportTheme();
  const [ref, size] = useBox();
  const { tip, show, hide } = useTip();
  const val = num(res.totals[0]) ?? 0;
  const tgtRaw = v.secondary?.length ? num(res.totals[1]) : v.format.target ?? null;
  const target = tgtRaw && tgtRaw > 0 ? tgtRaw : null;
  const max = niceMax(Math.max(target ? target * 1.2 : 0, val * 1.1, 1e-9));
  const sweep = (240 / 180) * Math.PI, start = -sweep / 2;
  const cx = size.w / 2, R = Math.max(20, Math.min(size.w / 2 - 12, (size.h - 34) / 1.5));
  const cy = 12 + R;
  const ang = (x: number) => start + Math.max(0, Math.min(1, x / max)) * sweep;
  const ref0 = target ?? max;
  const low = v.format.lowerIsBetter;
  const bands: [number, number, string][] = low
    ? [[0, ref0 * 0.9, theme.good], [ref0 * 0.9, ref0, '#f59e0b'], [ref0, max, theme.bad]]
    : [[0, ref0 * 0.6, theme.bad], [ref0 * 0.6, ref0 * 0.9, '#f59e0b'], [ref0 * 0.9, max, theme.good]];
  const w = Math.max(6, R * 0.16);
  const ts = ticks(0, max, 5);
  const [nx, ny] = polar(cx, cy, R - w - 6, ang(val));
  const [bx1, by1] = polar(cx, cy, 5, ang(val) - Math.PI / 2), [bx2, by2] = polar(cx, cy, 5, ang(val) + Math.PI / 2);
  return (
    <Frame setRef={ref} size={size} label={`Speedometer: ${fmt(val)}${target ? ` against ${fmt(target, 1)}` : ''}`} onLeave={hide} tip={tip}>
      <g onMouseMove={e => show(e, [v.title ?? 'Value', `Value: ${fmt(val)}`, ...(target ? [`Target: ${fmt(target, 1)}`, `${Math.round((val / target) * 100)}% of target`] : [])])}>
        {bands.map(([a, b, c], i) => (b > a ? <path key={i} d={arcPath(cx, cy, R - w, R, ang(a), ang(Math.min(b, max)))} fill={c} opacity={0.85} /> : null))}
        {ts.map(t => {
          const [x1, y1] = polar(cx, cy, R - w - 1, ang(t)), [x2, y2] = polar(cx, cy, R - w - 6, ang(t)), [lx, ly] = polar(cx, cy, R - w - 16, ang(t));
          return <g key={t}><line x1={x1} y1={y1} x2={x2} y2={y2} stroke={theme.muted} strokeWidth={1.5} />{R > 60 && <text x={lx} y={ly} dy="0.35em" textAnchor="middle" fontSize={10} fill={theme.muted}>{fmt(t)}</text>}</g>;
        })}
        {target && (() => { const [x1, y1] = polar(cx, cy, R + 3, ang(target)), [x2, y2] = polar(cx, cy, R - w - 3, ang(target)); return <line x1={x1} y1={y1} x2={x2} y2={y2} stroke={theme.foreground} strokeWidth={3} />; })()}
        <polygon points={`${bx1},${by1} ${nx},${ny} ${bx2},${by2}`} fill={theme.foreground} />
        <circle cx={cx} cy={cy} r={7} fill={theme.foreground} />
        <text x={cx} y={cy + R * 0.42} textAnchor="middle" fontSize={Math.max(14, Math.min(30, R * 0.24))} fontWeight={600} fill={theme.foreground} className="tabular-nums">{fmt(val)}</text>
        {target && <text x={cx} y={cy + R * 0.42 + 18} textAnchor="middle" fontSize={11} fill={theme.muted}>{Math.round((val / target) * 100)}% of {fmt(target, 1)}</text>}
      </g>
    </Frame>
  );
}

// ── MeeFill (liquid fill gauge) ─────────────────────────────────────────

function LiquidVisual({ v, res, fmt }: ExtraProps) {
  const theme = useReportTheme();
  const [ref, size] = useBox();
  const val = num(res.totals[0]) ?? 0;
  const tgtRaw = v.secondary?.length ? num(res.totals[1]) : v.format.target ?? null;
  const target = tgtRaw && tgtRaw > 0 ? tgtRaw : null;
  const share = target ? val / target : Math.max(0, Math.min(1, val));
  const level = Math.max(0, Math.min(1, share));
  const r = Math.max(10, Math.min(size.w, size.h) / 2 - 6), cx = size.w / 2, cy = size.h / 2;
  const color = v.format.color ?? colorAt(0, v.format.palette ?? theme.dataColors);
  const y = cy + r - 2 * r * level, amp = r * 0.05;
  let wave = `M${cx - r},${y}`;
  for (let i = 0; i <= 16; i++) { const x = cx - r + (i * 2 * r) / 16; wave += `L${x},${y + amp * Math.sin((i / 16) * TAU * 2)}`; }
  wave += `L${cx + r},${cy + r}L${cx - r},${cy + r}Z`;
  const id = `liq-${v.id}`;
  return (
    <Frame setRef={ref} size={size} label={`Liquid fill: ${Math.round(share * 100)}%`} onLeave={() => undefined} tip={null}>
      <defs><clipPath id={id}><circle cx={cx} cy={cy} r={r - 4} /></clipPath></defs>
      <circle cx={cx} cy={cy} r={r} fill="none" stroke={color} strokeWidth={3} />
      <g clipPath={`url(#${id})`}><rect x={cx - r} y={cy - r} width={2 * r} height={2 * r} fill={mix(theme.card, color, 0.08)} /><path d={wave} fill={color} opacity={0.85} /></g>
      <text x={cx} y={cy} dy="0.1em" textAnchor="middle" fontSize={Math.max(12, r * 0.38)} fontWeight={700} fill={level > 0.55 ? '#fff' : theme.foreground} className="tabular-nums">{Math.round(share * 100)}%</text>
      <text x={cx} y={cy + Math.max(14, r * 0.3)} textAnchor="middle" fontSize={Math.max(10, r * 0.13)} fill={level > 0.35 ? '#fff' : theme.muted}>{fmt(val)}{target ? ` of ${fmt(target, 1)}` : ''}</text>
    </Frame>
  );
}

// ── MeeWords (word cloud) ───────────────────────────────────────────────

function WordCloudVisual(p: ExtraProps) {
  const { v, res, fmt } = p;
  const theme = useReportTheme();
  const [ref, size] = useBox();
  const m = useMarks(p);
  const words = useMemo(() => rowsOf(res, 120).map(r => ({ ...r, n: num(r.values[0]) ?? 0 })).filter(r => r.n > 0 && r.label), [res]);
  const placed = useMemo(() => {
    if (!words.length) return [];
    const hi = Math.max(...words.map(w => w.n)), lo = Math.min(...words.map(w => w.n));
    const maxF = Math.max(14, Math.min(64, size.h / 4, size.w / 8)), minF = 10;
    const boxes: { x: number; y: number; w: number; h: number }[] = [];
    const out: { key: string; label: string; n: number; x: number; y: number; f: number; i: number }[] = [];
    words.forEach((wd, i) => {
      const f = hi === lo ? (maxF + minF) / 2 : minF + (maxF - minF) * Math.sqrt((wd.n - lo) / (hi - lo));
      const bw = wd.label.length * f * 0.56 + 4, bh = f * 1.05;
      for (let t = 0; t < 2400; t++) {
        const a = t * 0.35, rr = 1.6 * a;
        const x = size.w / 2 + rr * Math.cos(a) * 1.5 - bw / 2, y = size.h / 2 + rr * Math.sin(a) - bh / 2;
        if (x < 2 || y < 2 || x + bw > size.w - 2 || y + bh > size.h - 2) { if (rr > Math.max(size.w, size.h)) break; continue; }
        if (boxes.some(b => x < b.x + b.w && x + bw > b.x && y < b.y + b.h && y + bh > b.y)) continue;
        boxes.push({ x, y, w: bw, h: bh });
        out.push({ key: wd.key, label: wd.label, n: wd.n, x: x + bw / 2, y: y + bh / 2, f, i });
        break;
      }
    });
    return out;
  }, [words, size.w, size.h]);
  if (!words.length) return <Note text="No words with a value above zero." />;
  const pal = v.format.palette ?? theme.dataColors;
  return (
    <Frame setRef={ref} size={size} label="Word cloud" onLeave={m.hide} tip={m.tip}>
      {placed.map(w => (
        <text key={w.key} x={w.x} y={w.y} dy="0.35em" textAnchor="middle" fontSize={w.f} fontWeight={w.i < 5 ? 700 : 500} fill={v.format.color ?? colorAt(w.i, pal)} opacity={m.on(w.key) ? 1 : 0.25}
          {...m.handlers(w.key, w.label, [w.label, `${v.values.length ? 'Value' : 'Count'}: ${fmt(w.n)}`])}>{w.label}</text>
      ))}
      {placed.length < words.length && <text x={size.w - 4} y={size.h - 4} textAnchor="end" fontSize={9} fill={theme.muted}>{words.length - placed.length} more did not fit</text>}
    </Frame>
  );
}

// ── MeeTornado ──────────────────────────────────────────────────────────

function TornadoVisual(p: ExtraProps) {
  const { v, res, fmt } = p;
  const theme = useReportTheme();
  const [ref, size] = useBox();
  const m = useMarks(p);
  const rows = rowsOf(res, 40).map(r => ({ ...r, l: num(r.values[0]) ?? 0, r: num(r.values[1]) ?? 0 }));
  if (!v.secondary?.length) return <Note text="Add a right-hand value to compare with." />;
  const labelW = Math.min(130, Math.max(60, size.w * 0.22)), top = 20;
  const plot = size.w - labelW - 8, half = plot / 2, mid = labelW + half;
  const max = Math.max(...rows.map(r => Math.max(Math.abs(r.l), Math.abs(r.r))), 1e-9);
  const rowH = Math.max(12, Math.min(40, (size.h - top - 4) / Math.max(1, rows.length)));
  const pal = v.format.palette ?? theme.dataColors;
  const cl = colorAt(0, pal), cr = colorAt(1, pal);
  const sx = (x: number) => (Math.abs(x) / max) * (half - 40);
  return (
    <Frame setRef={ref} size={size} label="Tornado chart" onLeave={m.hide} tip={m.tip}>
      <text x={mid - 6} y={12} textAnchor="end" fontSize={11} fontWeight={600} fill={cl}>{m.name(v.values[0], 'Left')} ◀</text>
      <text x={mid + 6} y={12} fontSize={11} fontWeight={600} fill={cr}>▶ {m.name(v.secondary[0], 'Right')}</text>
      {rows.map((r, i) => {
        const y = top + i * rowH, h = rowH * 0.72, t = y + (rowH - h) / 2;
        return (
          <g key={r.key} opacity={m.on(r.key) ? 1 : 0.3} {...m.handlers(r.key, r.label, [r.label, `Left: ${fmt(r.l)}`, `Right: ${fmt(r.r, 1)}`, `Difference: ${fmt(r.r - r.l)}`])}>
            <text x={4} y={y + rowH / 2} dy="0.35em" fontSize={11} fill={theme.foreground}>{clip(r.label, Math.floor(labelW / 6.4))}</text>
            <rect x={mid - sx(r.l)} y={t} width={sx(r.l)} height={h} fill={cl} rx={2} />
            <rect x={mid} y={t} width={sx(r.r)} height={h} fill={cr} rx={2} />
            {rowH >= 14 && <><text x={mid - sx(r.l) - 3} y={y + rowH / 2} dy="0.35em" textAnchor="end" fontSize={10} fill={theme.muted}>{fmt(r.l)}</text><text x={mid + sx(r.r) + 3} y={y + rowH / 2} dy="0.35em" fontSize={10} fill={theme.muted}>{fmt(r.r, 1)}</text></>}
          </g>
        );
      })}
      <line x1={mid} x2={mid} y1={top - 2} y2={top + rows.length * rowH} stroke={theme.muted} />
    </Frame>
  );
}

// ── MeeHalo (sunburst) ──────────────────────────────────────────────────

export interface Node { name: string; key: string; value: number; children: Map<string, Node>; path: string[] }

function SunburstVisual(p: ExtraProps) {
  const cats = useCats(p.v);
  const { v, res, fmt, cross, onCross, onPointMenu } = p;
  const theme = useReportTheme();
  const [ref, size] = useBox();
  const { tip, show, hide } = useTip();
  const levels = Math.min(4, Math.max(1, ...res.rows.map(r => r.keys.length)));
  const root = useMemo(() => {
    const top: Node = { name: 'All', key: '', value: 0, children: new Map(), path: [] };
    for (const r of res.rows) {
      const x = num(r.values[0]);
      if (!x || x <= 0) continue;
      let n = top; n.value += x;
      r.keys.slice(0, levels).forEach((k, d) => {
        let c = n.children.get(k.key);
        if (!c) { c = { name: k.label, key: k.key, value: 0, children: new Map(), path: [...n.path, k.key] }; n.children.set(k.key, c); }
        c.value += x; n = c;
        void d;
      });
    }
    return top;
  }, [res, levels]);
  if (!root.value) return <Note text="No positive values to show." />;
  const cx = size.w / 2, cy = size.h / 2, R = Math.max(20, Math.min(size.w, size.h) / 2 - 4), r0 = R * 0.22;
  const ring = (R - r0) / levels;
  const pal = v.format.palette ?? theme.dataColors;
  const sel = cross?.visualId === v.id ? cross.filters : null;
  const arcs: JSX.Element[] = [];
  const walk = (n: Node, a0: number, a1: number, depth: number, colorIdx: number) => {
    let a = a0;
    [...n.children.values()].sort((x, y) => y.value - x.value).forEach((c, i) => {
      const span = ((a1 - a0) * c.value) / n.value;
      const ci = depth === 0 ? i : colorIdx;
      const base = colorAt(ci, pal);
      const fill = depth === 0 ? base : mix(base, theme.card, Math.min(0.6, depth * 0.22));
      const filters: Filters = c.path.map((k, d) => ({ field: cats[d], values: [k] }));
      const on = !sel || filters.every((f, d) => sel[d] && sel[d].values[0] === f.values[0]) || sel.length > filters.length && filters.every((f, d) => sel[d]?.values[0] === f.values[0]);
      const rIn = r0 + depth * ring, rOut = rIn + ring - 1;
      const mid = a + span / 2;
      const [lx, ly] = polar(cx, cy, (rIn + rOut) / 2, mid);
      if (span > 0.002) arcs.push(
        <g key={c.path.join('/')} opacity={on ? 1 : 0.3} style={{ cursor: 'pointer' }}
          onClick={() => pick(cross, v, filters, onCross)}
          onContextMenu={e => { if (!onPointMenu) return; e.preventDefault(); onPointMenu(pointEvent(filters, c.name, e)); }}
          onMouseMove={e => show(e, [c.path.length > 1 ? `${c.name} (in ${n.name})` : c.name, `Value: ${fmt(c.value)}`, `${Math.round((c.value / root.value) * 1000) / 10}% of total`])}>
          <path d={arcPath(cx, cy, rIn, rOut, a, a + span)} fill={fill} stroke={theme.card} strokeWidth={1} />
          {span * ((rIn + rOut) / 2) > 34 && ring > 14 && <text x={lx} y={ly} dy="0.35em" textAnchor="middle" fontSize={10} fill={depth === 0 ? '#fff' : theme.foreground} pointerEvents="none">{clip(c.name, Math.floor((span * (rIn + rOut)) / 2 / 6.5))}</text>}
        </g>,
      );
      if (depth + 1 < levels) walk(c, a, a + span, depth + 1, ci);
      a += span;
    });
  };
  walk(root, 0, TAU, 0, 0);
  return (
    <Frame setRef={ref} size={size} label="Sunburst" onLeave={hide} tip={tip}>
      {arcs}
      <circle cx={cx} cy={cy} r={r0 - 2} fill={theme.card} style={{ cursor: sel ? 'pointer' : 'default' }} onClick={() => sel && onCross(undefined)} />
      <text x={cx} y={cy - 5} textAnchor="middle" fontSize={10} fill={theme.muted}>Total</text>
      <text x={cx} y={cy + 9} textAnchor="middle" fontSize={Math.max(10, r0 * 0.28)} fontWeight={600} fill={theme.foreground}>{fmt(root.value)}</text>
    </Frame>
  );
}

// ── MeeLinks (chord diagram) ────────────────────────────────────────────

function ChordVisual(p: ExtraProps) {
  const cats = useCats(p.v);
  const { v, res, fmt, cross, onCross } = p;
  const theme = useReportTheme();
  const [ref, size] = useBox();
  const { tip, show, hide } = useTip();
  const data = useMemo(() => {
    const names: string[] = [], idx = new Map<string, number>();
    const keyOf: { from: string; to: string }[] = [];
    const id = (label: string) => { let i = idx.get(label); if (i === undefined) { i = names.length; names.push(label); idx.set(label, i); } return i; };
    const links: { a: number; b: number; w: number; fk: string; tk: string }[] = [];
    for (const r of res.rows) {
      const w = num(r.values[0]);
      if (!w || w <= 0 || r.keys.length < 2) continue;
      links.push({ a: id(r.keys[0].label), b: id(r.keys[1].label), w, fk: r.keys[0].key, tk: r.keys[1].key });
    }
    void keyOf;
    return { names: names.slice(0, 40), links: links.filter(l => l.a < 40 && l.b < 40) };
  }, [res]);
  if (!data.links.length) return <Note text="Add a From field, a To field and a value." />;
  const n = data.names.length;
  const out = new Array(n).fill(0), inn = new Array(n).fill(0);
  data.links.forEach(l => { out[l.a] += l.w; inn[l.b] += l.w; });
  const total = out.reduce((a, b) => a + b, 0) + inn.reduce((a, b) => a + b, 0);
  const pad = Math.min(0.04, (TAU * 0.25) / n);
  const avail = TAU - pad * n;
  const starts: number[] = [];
  let a = 0;
  for (let i = 0; i < n; i++) { starts.push(a); a += ((out[i] + inn[i]) / total) * avail + pad; }
  const cursorOut = starts.slice(), cursorIn = starts.map((s, i) => s + (out[i] / total) * avail);
  const R = Math.max(30, Math.min(size.w, size.h) / 2 - 34), cx = size.w / 2, cy = size.h / 2, rib = R - 10;
  const pal = v.format.palette ?? theme.dataColors;
  const selFrom = cross?.visualId === v.id ? cross.filters[0]?.values[0] : undefined;
  const ribbons = data.links.map((l, k) => {
    const sa0 = cursorOut[l.a], sa1 = sa0 + (l.w / total) * avail; cursorOut[l.a] = sa1;
    const ta0 = cursorIn[l.b], ta1 = ta0 + (l.w / total) * avail; cursorIn[l.b] = ta1;
    const [x0, y0] = polar(cx, cy, rib, sa0), [x1, y1] = polar(cx, cy, rib, sa1), [x2, y2] = polar(cx, cy, rib, ta0), [x3, y3] = polar(cx, cy, rib, ta1);
    const d = `M${x0},${y0}A${rib},${rib} 0 0 1 ${x1},${y1}Q${cx},${cy} ${x2},${y2}A${rib},${rib} 0 0 1 ${x3},${y3}Q${cx},${cy} ${x0},${y0}Z`;
    const filters: Filters = [{ field: cats[0], values: [l.fk] }, { field: cats[1], values: [l.tk] }];
    const on = !selFrom || selFrom === l.fk;
    return <path key={k} d={d} fill={colorAt(l.a, pal)} opacity={on ? 0.6 : 0.12} stroke={theme.card} strokeWidth={0.5} style={{ cursor: 'pointer' }}
      onClick={() => pick(cross, v, filters, onCross)} onMouseMove={e => show(e, [`${data.names[l.a]} → ${data.names[l.b]}`, `Value: ${fmt(l.w)}`])} />;
  });
  return (
    <Frame setRef={ref} size={size} label="Chord diagram" onLeave={hide} tip={tip}>
      {ribbons}
      {data.names.map((nm, i) => {
        const a0 = starts[i], a1 = a0 + ((out[i] + inn[i]) / total) * avail, mid = (a0 + a1) / 2;
        const [lx, ly] = polar(cx, cy, R + 8, mid);
        return (
          <g key={nm} onMouseMove={e => show(e, [nm, `Out: ${fmt(out[i])}`, `In: ${fmt(inn[i])}`])}>
            <path d={arcPath(cx, cy, R - 8, R, a0, a1)} fill={colorAt(i, pal)} />
            {a1 - a0 > 0.08 && <text x={lx} y={ly} dy="0.35em" textAnchor={Math.sin(mid) >= 0 ? 'start' : 'end'} fontSize={10} fill={theme.foreground}>{clip(nm, 16)}</text>}
          </g>
        );
      })}
    </Frame>
  );
}

// ── Axis charts: candlestick, Pareto, control chart, lollipop, dumbbell, slope ──

export function useAxisBox(size: { w: number; h: number }, left = 46, bottom = 22) {
  return { x0: left, x1: size.w - 10, y0: 8, y1: size.h - bottom };
}

export function YAxis({ lo, hi, y, x0, x1, fmt, theme }: { lo: number; hi: number; y: (n: number) => number; x0: number; x1: number; fmt: (n: number) => string; theme: ReturnType<typeof useReportTheme> }) {
  return <>{ticks(lo, hi, 5).map(t => <g key={t}><line x1={x0} x2={x1} y1={y(t)} y2={y(t)} stroke={theme.grid} /><text x={x0 - 4} y={y(t)} dy="0.35em" textAnchor="end" fontSize={10} fill={theme.muted} className="tabular-nums">{fmt(t)}</text></g>)}</>;
}

export function XLabels({ labels, x, y, theme }: { labels: string[]; x: (i: number) => number; y: number; theme: ReturnType<typeof useReportTheme> }) {
  const longest = Math.min(12, Math.max(1, ...labels.map(l => l.length)));
  const step = longest * 5.6 + 10;
  const span = labels.length > 1 ? (x(labels.length - 1) - x(0)) / (labels.length - 1) : step;
  const every = Math.max(1, Math.ceil(step / Math.max(1, span)));
  return <>{labels.map((l, i) => (i % every === 0 ? <text key={i} x={x(i)} y={y + 14} textAnchor="middle" fontSize={10} fill={theme.muted}>{clip(l, 12)}</text> : null))}</>;
}

function CandlestickVisual(p: ExtraProps) {
  const { v, res, fmt } = p;
  const theme = useReportTheme();
  const [ref, size] = useBox();
  const m = useMarks(p);
  if (v.values.length < 4) return <Note text="Add four values: open, high, low and close." />;
  const rows = rowsOf(res, 400).map(r => ({ ...r, o: num(r.values[0]), h: num(r.values[1]), l: num(r.values[2]), c: num(r.values[3]) })).filter(r => r.o !== null && r.h !== null && r.l !== null && r.c !== null) as { key: string; label: string; o: number; h: number; l: number; c: number }[];
  if (!rows.length) return <Note text="No complete open, high, low and close values." />;
  const b = useAxisBox(size, 54);
  const lo = Math.min(...rows.map(r => r.l)), hi = Math.max(...rows.map(r => r.h));
  const padv = (hi - lo || 1) * 0.05;
  const y = (n: number) => b.y1 - ((n - (lo - padv)) / (hi - lo + 2 * padv)) * (b.y1 - b.y0);
  const band = (b.x1 - b.x0) / rows.length, x = (i: number) => b.x0 + band * (i + 0.5);
  return (
    <Frame setRef={ref} size={size} label="Candlestick chart" onLeave={m.hide} tip={m.tip}>
      <YAxis lo={lo - padv} hi={hi + padv} y={y} x0={b.x0} x1={b.x1} fmt={n => fmt(n)} theme={theme} />
      {rows.map((r, i) => {
        const up = r.c >= r.o, col = up ? theme.good : theme.bad, w = Math.max(1, Math.min(18, band * 0.65));
        return (
          <g key={r.key} opacity={m.on(r.key) ? 1 : 0.3} {...m.handlers(r.key, r.label, [r.label, `Open: ${fmt(r.o)}`, `High: ${fmt(r.h, 1)}`, `Low: ${fmt(r.l, 2)}`, `Close: ${fmt(r.c, 3)}`])}>
            <line x1={x(i)} x2={x(i)} y1={y(r.h)} y2={y(r.l)} stroke={col} />
            <rect x={x(i) - w / 2} y={y(Math.max(r.o, r.c))} width={w} height={Math.max(1, Math.abs(y(r.o) - y(r.c)))} fill={up ? mix(theme.card, col, 0.25) : col} stroke={col} />
          </g>
        );
      })}
      <XLabels labels={rows.map(r => r.label)} x={x} y={b.y1} theme={theme} />
    </Frame>
  );
}

function ParetoVisual(p: ExtraProps) {
  const { v, res, fmt } = p;
  const theme = useReportTheme();
  const [ref, size] = useBox();
  const m = useMarks(p);
  const rows = rowsOf(res, 60).map(r => ({ ...r, n: Math.max(0, num(r.values[0]) ?? 0) }));
  const total = rows.reduce((s, r) => s + r.n, 0);
  if (!total) return <Note text="No positive values to rank." />;
  const b = { ...useAxisBox(size, 50), x1: size.w - 40 };
  const max = niceMax(Math.max(...rows.map(r => r.n)));
  const y = (n: number) => b.y1 - (n / max) * (b.y1 - b.y0), yp = (q: number) => b.y1 - q * (b.y1 - b.y0);
  const band = (b.x1 - b.x0) / rows.length, x = (i: number) => b.x0 + band * (i + 0.5);
  let run = 0;
  const cum = rows.map(r => (run += r.n) / total);
  const pal = v.format.palette ?? theme.dataColors, color = v.format.color ?? colorAt(0, pal), lineC = colorAt(1, pal);
  const cut = cum.findIndex(c => c >= 0.8);
  return (
    <Frame setRef={ref} size={size} label="Pareto chart" onLeave={m.hide} tip={m.tip}>
      <YAxis lo={0} hi={max} y={y} x0={b.x0} x1={b.x1} fmt={n => fmt(n)} theme={theme} />
      {[0, 0.2, 0.4, 0.6, 0.8, 1].map(q => <text key={q} x={b.x1 + 4} y={yp(q)} dy="0.35em" fontSize={10} fill={theme.muted}>{q * 100}%</text>)}
      {rows.map((r, i) => (
        <rect key={r.key} x={x(i) - band * 0.4} y={y(r.n)} width={band * 0.8} height={b.y1 - y(r.n)} fill={i <= cut ? color : mix(color, theme.card, 0.5)} opacity={m.on(r.key) ? 1 : 0.3} rx={1}
          {...m.handlers(r.key, r.label, [r.label, `Value: ${fmt(r.n)}`, `Share: ${Math.round((r.n / total) * 1000) / 10}%`, `Running share: ${Math.round(cum[i] * 1000) / 10}%`])} />
      ))}
      <line x1={b.x0} x2={b.x1} y1={yp(0.8)} y2={yp(0.8)} stroke={theme.bad} strokeDasharray="4 3" />
      <polyline points={cum.map((c, i) => `${x(i)},${yp(c)}`).join(' ')} fill="none" stroke={lineC} strokeWidth={2} />
      {cum.map((c, i) => <circle key={i} cx={x(i)} cy={yp(c)} r={2.5} fill={lineC} />)}
      <XLabels labels={rows.map(r => r.label)} x={x} y={b.y1} theme={theme} />
    </Frame>
  );
}

function ControlVisual(p: ExtraProps) {
  const { v, res, fmt } = p;
  const theme = useReportTheme();
  const [ref, size] = useBox();
  const m = useMarks(p);
  const rows = rowsOf(res, 1000).map(r => ({ ...r, n: num(r.values[0]) })).filter(r => r.n !== null) as { key: string; label: string; n: number }[];
  if (rows.length < 3) return <Note text="A control chart needs at least three points." />;
  const mean = rows.reduce((s, r) => s + r.n, 0) / rows.length;
  // spread from the average moving range (individuals chart), so a shift does not widen its own limits
  const mr = rows.slice(1).reduce((s, r, i) => s + Math.abs(r.n - rows[i].n), 0) / (rows.length - 1);
  const sigma = mr / 1.128;
  const ucl = mean + 3 * sigma, lcl = mean - 3 * sigma;
  const lo = Math.min(lcl, ...rows.map(r => r.n)), hi = Math.max(ucl, ...rows.map(r => r.n));
  const padv = (hi - lo || 1) * 0.06;
  const b = useAxisBox(size, 54);
  const y = (n: number) => b.y1 - ((n - (lo - padv)) / (hi - lo + 2 * padv)) * (b.y1 - b.y0);
  const x = (i: number) => b.x0 + ((b.x1 - b.x0 - 40) * i) / Math.max(1, rows.length - 1);
  const color = v.format.color ?? colorAt(0, v.format.palette ?? theme.dataColors);
  const outs = rows.filter(r => r.n > ucl || r.n < lcl).length;
  const ref2 = (val: number, label: string, c: string) => <g><line x1={b.x0} x2={b.x1 - 40} y1={y(val)} y2={y(val)} stroke={c} strokeDasharray="5 3" /><text x={b.x1 - 36} y={y(val)} dy="0.35em" fontSize={9} fill={c}>{label}</text></g>;
  return (
    <Frame setRef={ref} size={size} label={`Control chart: ${outs} point${outs === 1 ? '' : 's'} outside the limits`} onLeave={m.hide} tip={m.tip}>
      <YAxis lo={lo - padv} hi={hi + padv} y={y} x0={b.x0} x1={b.x1 - 40} fmt={n => fmt(n)} theme={theme} />
      {ref2(ucl, 'UCL', theme.bad)}{ref2(mean, 'Avg', theme.muted)}{ref2(lcl, 'LCL', theme.bad)}
      <polyline points={rows.map((r, i) => `${x(i)},${y(r.n)}`).join(' ')} fill="none" stroke={color} strokeWidth={1.5} />
      {rows.map((r, i) => {
        const out = r.n > ucl || r.n < lcl;
        return <circle key={r.key} cx={x(i)} cy={y(r.n)} r={out ? 4.5 : 3} fill={out ? theme.bad : color} opacity={m.on(r.key) ? 1 : 0.3}
          {...m.handlers(r.key, r.label, [r.label, `Value: ${fmt(r.n)}`, out ? 'Outside the control limits' : 'Within the limits', `Limits: ${fmt(lcl)} to ${fmt(ucl)}`])} />;
      })}
      <XLabels labels={rows.map(r => r.label)} x={x} y={b.y1} theme={theme} />
    </Frame>
  );
}

function LollipopVisual(p: ExtraProps) {
  const { v, res, fmt } = p;
  const theme = useReportTheme();
  const [ref, size] = useBox();
  const m = useMarks(p);
  const rows = rowsOf(res, 60).map(r => ({ ...r, n: num(r.values[0]) ?? 0 }));
  const labelW = Math.min(140, Math.max(60, size.w * 0.25)), valueW = 60;
  const lo = Math.min(0, ...rows.map(r => r.n)), hi = Math.max(0, ...rows.map(r => r.n));
  const X = (n: number) => labelW + ((n - lo) / (hi - lo || 1)) * (size.w - labelW - valueW);
  const rowH = Math.max(12, Math.min(36, (size.h - 4) / Math.max(1, rows.length)));
  const color = v.format.color ?? colorAt(0, v.format.palette ?? theme.dataColors);
  return (
    <Frame setRef={ref} size={size} label="Lollipop chart" onLeave={m.hide} tip={m.tip}>
      {rows.map((r, i) => {
        const cy = 2 + i * rowH + rowH / 2;
        return (
          <g key={r.key} opacity={m.on(r.key) ? 1 : 0.3} {...m.handlers(r.key, r.label, [r.label, `Value: ${fmt(r.n)}`])}>
            <text x={4} y={cy} dy="0.35em" fontSize={11} fill={theme.foreground}>{clip(r.label, Math.floor(labelW / 6.4))}</text>
            <line x1={X(0)} x2={X(r.n)} y1={cy} y2={cy} stroke={mix(color, theme.card, 0.3)} strokeWidth={2} />
            <circle cx={X(r.n)} cy={cy} r={Math.max(3, Math.min(7, rowH * 0.28))} fill={r.n < 0 ? theme.bad : color} />
            <text x={X(r.n) + (r.n < 0 ? -9 : 9)} y={cy} dy="0.35em" textAnchor={r.n < 0 ? 'end' : 'start'} fontSize={10} fill={theme.muted} className="tabular-nums">{fmt(r.n)}</text>
          </g>
        );
      })}
      <line x1={X(0)} x2={X(0)} y1={0} y2={rows.length * rowH + 4} stroke={theme.grid} />
    </Frame>
  );
}

function DumbbellVisual(p: ExtraProps) {
  const { v, res, fmt } = p;
  const theme = useReportTheme();
  const [ref, size] = useBox();
  const m = useMarks(p);
  if (v.values.length < 2) return <Note text="Add two values: the start and the end." />;
  const rows = rowsOf(res, 60).map(r => ({ ...r, a: num(r.values[0]), b: num(r.values[1]) })).filter(r => r.a !== null && r.b !== null) as { key: string; label: string; a: number; b: number }[];
  const labelW = Math.min(140, Math.max(60, size.w * 0.25)), top = 18;
  const all = rows.flatMap(r => [r.a, r.b]);
  const lo = minOf(all), hi = maxOf(all), pad = (hi - lo || 1) * 0.08;
  const X = (n: number) => labelW + ((n - lo + pad) / (hi - lo + 2 * pad)) * (size.w - labelW - 12);
  const rowH = Math.max(12, Math.min(34, (size.h - top - 4) / Math.max(1, rows.length)));
  const pal = v.format.palette ?? theme.dataColors, ca = mix(colorAt(0, pal), theme.card, 0.35), cb = colorAt(0, pal);
  return (
    <Frame setRef={ref} size={size} label="Dumbbell chart" onLeave={m.hide} tip={m.tip}>
      <circle cx={labelW + 6} cy={8} r={4} fill={ca} /><text x={labelW + 14} y={8} dy="0.35em" fontSize={10} fill={theme.muted}>{m.name(v.values[0], 'Start')}</text>
      <circle cx={labelW + 30 + m.name(v.values[0], 'Start').length * 5.8} cy={8} r={4} fill={cb} /><text x={labelW + 38 + m.name(v.values[0], 'Start').length * 5.8} y={8} dy="0.35em" fontSize={10} fill={theme.muted}>{m.name(v.values[1], 'End')}</text>
      {rows.map((r, i) => {
        const cy = top + i * rowH + rowH / 2;
        return (
          <g key={r.key} opacity={m.on(r.key) ? 1 : 0.3} {...m.handlers(r.key, r.label, [r.label, `Start: ${fmt(r.a)}`, `End: ${fmt(r.b, 1)}`, `Change: ${fmt(r.b - r.a)}`])}>
            <text x={4} y={cy} dy="0.35em" fontSize={11} fill={theme.foreground}>{clip(r.label, Math.floor(labelW / 6.4))}</text>
            <line x1={X(r.a)} x2={X(r.b)} y1={cy} y2={cy} stroke={r.b >= r.a ? theme.good : theme.bad} strokeWidth={3} opacity={0.5} />
            <circle cx={X(r.a)} cy={cy} r={5} fill={ca} /><circle cx={X(r.b)} cy={cy} r={5} fill={cb} />
          </g>
        );
      })}
    </Frame>
  );
}

function SlopeVisual(p: ExtraProps) {
  const { v, res, fmt } = p;
  const theme = useReportTheme();
  const [ref, size] = useBox();
  const m = useMarks(p);
  if (v.values.length < 2) return <Note text="Add two values: before and after." />;
  const rows = rowsOf(res, 20).map(r => ({ ...r, a: num(r.values[0]), b: num(r.values[1]) })).filter(r => r.a !== null && r.b !== null) as { key: string; label: string; a: number; b: number }[];
  const all = rows.flatMap(r => [r.a, r.b]);
  const lo = minOf(all), hi = maxOf(all);
  const top = 24, bot = size.h - 10;
  const Y = (n: number) => bot - ((n - lo) / (hi - lo || 1)) * (bot - top);
  const lx = Math.min(size.w * 0.32, 170), rx = size.w - lx;
  // spread labels so they do not sit on top of each other
  const spread = (ys: number[]) => { const o = ys.map((y, i) => ({ y, i })).sort((a, b) => a.y - b.y); for (let k = 1; k < o.length; k++) if (o[k].y - o[k - 1].y < 12) o[k].y = o[k - 1].y + 12; const limit = size.h - 6; if (o.length && o[o.length - 1].y > limit) { o[o.length - 1].y = limit; for (let k = o.length - 2; k >= 0; k--) if (o[k + 1].y - o[k].y < 12) o[k].y = o[k + 1].y - 12; } const out = new Array(ys.length); o.forEach(x => { out[x.i] = x.y; }); return out as number[]; };
  const la = spread(rows.map(r => Y(r.a))), lb = spread(rows.map(r => Y(r.b)));
  return (
    <Frame setRef={ref} size={size} label="Slope chart" onLeave={m.hide} tip={m.tip}>
      <text x={lx} y={12} textAnchor="middle" fontSize={11} fontWeight={600} fill={theme.foreground}>{m.name(v.values[0], 'Before')}</text>
      <text x={rx} y={12} textAnchor="middle" fontSize={11} fontWeight={600} fill={theme.foreground}>{m.name(v.values[1], 'After')}</text>
      <line x1={lx} x2={lx} y1={top - 4} y2={bot} stroke={theme.grid} /><line x1={rx} x2={rx} y1={top - 4} y2={bot} stroke={theme.grid} />
      {rows.map((r, i) => {
        const c = r.b >= r.a ? theme.good : theme.bad;
        return (
          <g key={r.key} opacity={m.on(r.key) ? 1 : 0.25} {...m.handlers(r.key, r.label, [r.label, `Before: ${fmt(r.a)}`, `After: ${fmt(r.b, 1)}`, `Change: ${r.a ? `${Math.round(((r.b - r.a) / Math.abs(r.a)) * 1000) / 10}%` : fmt(r.b - r.a)}`])}>
            <line x1={lx} x2={rx} y1={Y(r.a)} y2={Y(r.b)} stroke={c} strokeWidth={2} />
            <circle cx={lx} cy={Y(r.a)} r={3.5} fill={c} /><circle cx={rx} cy={Y(r.b)} r={3.5} fill={c} />
            <text x={lx - 7} y={la[i]} dy="0.35em" textAnchor="end" fontSize={10} fill={theme.foreground}>{clip(r.label, Math.floor((lx - 50) / 6))} {fmt(r.a)}</text>
            <text x={rx + 7} y={lb[i]} dy="0.35em" fontSize={10} fill={theme.foreground}>{fmt(r.b, 1)} {clip(r.label, Math.floor((size.w - rx - 50) / 6))}</text>
          </g>
        );
      })}
    </Frame>
  );
}

// ── MeeBump (rank over time) ───────────────────────────────────────────

/** Ranks of each series in each period, 1 for the largest; the ten largest series overall. */
export function bumpRanks(rows: { cat: string; series: string; n: number }[], limit = 10) {
  const cats = [...new Set(rows.map(r => r.cat))];
  const totals = new Map<string, number>();
  for (const r of rows) totals.set(r.series, (totals.get(r.series) ?? 0) + r.n);
  const series = [...totals.entries()].sort((a, b) => b[1] - a[1]).slice(0, limit).map(([k]) => k);
  const rank = new Map<string, (number | null)[]>(series.map(k => [k, cats.map(() => null)]));
  cats.forEach((c, ci) => {
    const here = rows.filter(r => r.cat === c && rank.has(r.series)).sort((a, b) => b.n - a.n);
    here.forEach((r, i) => { rank.get(r.series)![ci] = i + 1; });
  });
  return { cats, series, rank };
}

function BumpVisual(p: ExtraProps) {
  const { v, res, fmt } = p;
  const theme = useReportTheme();
  const [ref, size] = useBox();
  const m = useMarks(p);
  if (!v.series) return <Note text="Add a period on the X-axis, the things to rank in Legend, and a value." />;
  const raw = res.rows.filter(r => r.keys.length && r.series).map(r => ({ cat: r.keys[0].label, series: r.series!.label, key: r.series!.key, n: num(r.values[0]) ?? 0 }));
  const { cats, series, rank } = bumpRanks(raw);
  const keyOf = new Map(raw.map(r => [r.series, r.key]));
  const valueOf = (s: string, c: string) => raw.find(r => r.series === s && r.cat === c)?.n;
  const labelW = Math.min(150, Math.max(70, size.w * 0.22));
  const { x0, x1, y0, y1 } = useAxisBox(size, 28, 22);
  const X = (i: number) => x0 + (cats.length > 1 ? (i / (cats.length - 1)) * (x1 - labelW - x0) : 0);
  const Y = (r: number) => y0 + 8 + ((r - 1) / Math.max(1, series.length - 1)) * (y1 - y0 - 16);
  const pal = v.format.palette ?? theme.dataColors;
  const sf = v.series;
  return (
    <Frame setRef={ref} size={size} label="Bump chart" onLeave={m.hide} tip={m.tip}>
      {series.map((_, i) => <text key={i} x={x0 - 8} y={Y(i + 1)} dy="0.35em" textAnchor="end" fontSize={10} fill={theme.muted}>{i + 1}</text>)}
      <XLabels labels={cats} x={X} y={y1} theme={theme} />
      {series.map((s, si) => {
        const rs = rank.get(s)!, c = colorAt(si, pal), key = keyOf.get(s);
        const pts = rs.map((r, i) => (r === null ? null : [X(i), Y(r)] as const));
        const d = pts.reduce((acc, pt, i) => (pt ? `${acc}${acc && pts[i - 1] ? 'L' : 'M'}${pt[0]},${pt[1]}` : acc), '');
        const last = [...rs].reverse().find(r => r !== null);
        const filters = sf && key ? [{ field: sf, values: [key] }] : undefined;
        return (
          <g key={s} opacity={m.on(key) ? 1 : 0.25} {...m.handlers(key, s, [s, ...cats.flatMap((c2, i) => (rs[i] === null ? [] : [`${c2}: #${rs[i]} (${fmt(valueOf(s, c2) ?? 0)})`])).slice(-8)], filters)}>
            <path d={d} fill="none" stroke={c} strokeWidth={3} strokeLinejoin="round" />
            {pts.map((pt, i) => (pt ? <circle key={i} cx={pt[0]} cy={pt[1]} r={4.5} fill={c} stroke={theme.card} strokeWidth={1.5} /> : null))}
            {last !== undefined && <text x={x1 - labelW + 10} y={Y(last)} dy="0.35em" fontSize={11} fill={theme.foreground}>{clip(s, Math.floor(labelW / 6.4))}</text>}
          </g>
        );
      })}
    </Frame>
  );
}

// ── MeeCalendar ─────────────────────────────────────────────────────────

const MON = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];

function CalendarVisual(p: ExtraProps) {
  const { v, res, fmt } = p;
  const theme = useReportTheme();
  const [ref, size] = useBox();
  const m = useMarks(p);
  const days = rowsOf(res, 4000).filter(r => r.key.startsWith('d')).map(r => ({ key: r.key, serial: Number(r.key.slice(1)), label: r.label, n: num(r.values[0]) })).filter(d => Number.isFinite(d.serial));
  if (!days.length) return <Note text="Add a date field and a value." />;
  const years = [...new Set(days.map(d => serialToParts(d.serial).y))].sort((a, b) => a - b).slice(-4);
  const byDay = new Map(days.map(d => [d.serial, d]));
  const vals = days.map(d => d.n).filter((x): x is number => x !== null);
  const lo = minOf(vals), hi = maxOf(vals);
  const left = 28, yearGap = 22;
  const cell = Math.max(4, Math.min((size.w - left - 4) / 53, (size.h - years.length * yearGap) / (years.length * 7)));
  const color = v.format.color ?? colorAt(0, v.format.palette ?? theme.dataColors);
  const shade = (x: number | null) => (x === null ? theme.grid : mix(mix(theme.card, color, 0.12), color, hi > lo ? (x - lo) / (hi - lo) : 1));
  return (
    <Frame setRef={ref} size={size} label="Calendar heatmap" onLeave={m.hide} tip={m.tip}>
      {years.map((y, yi) => {
        const jan1 = dateToSerial(y, 1, 1), dec31 = dateToSerial(y, 12, 31);
        const off = serialToParts(jan1).dow; // 0 = Sunday
        const top = yi * (cell * 7 + yearGap) + 14;
        const cells: JSX.Element[] = [];
        for (let s = jan1; s <= dec31; s++) {
          const d = byDay.get(s), idx = s - jan1 + off, wk = Math.floor(idx / 7), dow = idx % 7;
          const x = left + wk * cell, yy = top + dow * cell;
          cells.push(d
            ? <rect key={s} x={x} y={yy} width={cell - 1} height={cell - 1} rx={1} fill={shade(d.n)} opacity={m.on(d.key) ? 1 : 0.3} {...m.handlers(d.key, d.label, [d.label, `Value: ${d.n === null ? 'none' : fmt(d.n)}`])} />
            : <rect key={s} x={x} y={yy} width={cell - 1} height={cell - 1} rx={1} fill={theme.grid} opacity={0.5} />);
        }
        return (
          <g key={y}>
            <text x={2} y={top - 4} fontSize={10} fontWeight={600} fill={theme.foreground}>{y}</text>
            {MON.map((mn, mi) => { const s = dateToSerial(y, mi + 1, 1); const wk = Math.floor((s - jan1 + off) / 7); return cell * 4 > 18 || mi % 2 === 0 ? <text key={mn} x={left + wk * cell} y={top - 4} fontSize={9} fill={theme.muted}>{mn}</text> : null; })}
            {['M', 'W', 'F'].map((d, k) => <text key={d} x={left - 4} y={top + (1 + k * 2) * cell + cell / 2} dy="0.35em" textAnchor="end" fontSize={8} fill={theme.muted}>{d}</text>)}
            {cells}
          </g>
        );
      })}
    </Frame>
  );
}

// ── MeeOrbit (radial bar) ───────────────────────────────────────────────

function RadialBarVisual(p: ExtraProps) {
  const { v, res, fmt } = p;
  const theme = useReportTheme();
  const [ref, size] = useBox();
  const m = useMarks(p);
  const rows = rowsOf(res, 12).map(r => ({ ...r, n: Math.max(0, num(r.values[0]) ?? 0) }));
  const max = Math.max(...rows.map(r => r.n), 1e-9);
  const cx = size.w / 2 + Math.min(40, size.w * 0.1), cy = size.h / 2, R = Math.max(20, Math.min(size.w * 0.42, size.h / 2 - 6));
  const inner = R * 0.25, ring = (R - inner) / Math.max(1, rows.length);
  const pal = v.format.palette ?? theme.dataColors;
  const full = TAU * 0.75;
  return (
    <Frame setRef={ref} size={size} label="Radial bar chart" onLeave={m.hide} tip={m.tip}>
      {rows.map((r, i) => {
        const r1 = R - i * ring, r0 = r1 - ring * 0.72;
        return (
          <g key={r.key} opacity={m.on(r.key) ? 1 : 0.3} {...m.handlers(r.key, r.label, [r.label, `Value: ${fmt(r.n)}`])}>
            <path d={arcPath(cx, cy, r0, r1, 0, full)} fill={theme.grid} opacity={0.5} />
            {r.n > 0 && <path d={arcPath(cx, cy, r0, r1, 0, Math.max(0.01, (r.n / max) * full))} fill={v.format.color ?? colorAt(i, pal)} />}
            {ring > 9 && <text x={cx - 6} y={cy - (r0 + r1) / 2} dy="0.35em" textAnchor="end" fontSize={Math.min(11, ring * 0.7)} fill={theme.foreground}>{clip(r.label, 18)} · {fmt(r.n)}</text>}
          </g>
        );
      })}
    </Frame>
  );
}

// ── MeeWaffle ───────────────────────────────────────────────────────────

function WaffleVisual(p: ExtraProps) {
  const { v, res, fmt } = p;
  const theme = useReportTheme();
  const [ref, size] = useBox();
  const m = useMarks(p);
  const all = rowsOf(res, 2000).map(r => ({ ...r, n: Math.max(0, num(r.values[0]) ?? 0) }));
  const total = all.reduce((s, r) => s + r.n, 0);
  if (!total) return <Note text="No positive values to show." />;
  const top = all.slice(0, 6), rest = all.slice(6).reduce((s, r) => s + r.n, 0);
  const parts = [...top.map(r => ({ key: r.key as string | undefined, label: r.label, n: r.n })), ...(rest > 0 ? [{ key: undefined, label: 'Other', n: rest }] : [])];
  // largest remainder, so the squares always add up to 100
  const raw = parts.map(x => (x.n / total) * 100), base = raw.map(Math.floor);
  let left = 100 - base.reduce((a, b) => a + b, 0);
  raw.map((x, i) => ({ i, f: x - Math.floor(x) })).sort((a, b) => b.f - a.f).forEach(({ i }) => { if (left > 0) { base[i]++; left--; } });
  const owner: number[] = [];
  base.forEach((n, i) => { for (let k = 0; k < n; k++) owner.push(i); });
  const legendW = size.w > 320 ? Math.min(170, size.w * 0.38) : 0;
  const side = Math.max(30, Math.min(size.w - legendW - 8, size.h - (legendW ? 4 : 60)));
  const cell = side / 10;
  const pal = v.format.palette ?? theme.dataColors;
  const col = (i: number) => (parts[i].key === undefined ? theme.muted : colorAt(i, pal));
  return (
    <Frame setRef={ref} size={size} label="Waffle chart" onLeave={m.hide} tip={m.tip}>
      {owner.map((o, k) => {
        const part = parts[o];
        return <rect key={k} x={4 + (k % 10) * cell} y={4 + Math.floor(k / 10) * cell} width={cell - 2} height={cell - 2} rx={2} fill={col(o)} opacity={m.on(part.key) ? 1 : 0.3}
          {...m.handlers(part.key, part.label, [part.label, `Value: ${fmt(part.n)}`, `${Math.round((part.n / total) * 1000) / 10}% of total`])} />;
      })}
      {parts.map((x, i) => {
        const lxp = legendW ? side + 16 : 4 + (i % 2) * (size.w / 2), lyp = legendW ? 10 + i * 18 : side + 18 + Math.floor(i / 2) * 16;
        return <g key={i} {...m.handlers(x.key, x.label, [x.label, `Value: ${fmt(x.n)}`])}><rect x={lxp} y={lyp - 5} width={10} height={10} rx={2} fill={col(i)} /><text x={lxp + 14} y={lyp} dy="0.35em" fontSize={11} fill={theme.foreground}>{clip(x.label, 16)} · {base[i]}%</text></g>;
      })}
    </Frame>
  );
}

// ── MeeMosaic (Marimekko) ───────────────────────────────────────────────

function MarimekkoVisual(p: ExtraProps) {
  const cats = useCats(p.v);
  const { v, res, fmt, cross, onCross } = p;
  const theme = useReportTheme();
  const [ref, size] = useBox();
  const { tip, show, hide } = useTip();
  if (!v.series) return <Note text="Add a field to Split by to stack each column." />;
  const cols = new Map<string, { key: string; label: string; total: number; parts: Map<string, number> }>();
  for (const r of res.rows) {
    const k = r.keys[0], s = r.series, n = Math.max(0, num(r.values[0]) ?? 0);
    if (!k || !s || !n) continue;
    const c = cols.get(k.key) ?? { key: k.key, label: k.label, total: 0, parts: new Map() };
    c.total += n; c.parts.set(s.key, (c.parts.get(s.key) ?? 0) + n); cols.set(k.key, c);
  }
  const list = [...cols.values()].sort((a, b) => b.total - a.total).slice(0, 30);
  const grand = list.reduce((s, c) => s + c.total, 0);
  if (!grand) return <Note text="No positive values to show." />;
  const series = res.seriesKeys.slice(0, 12);
  const legendH = 18, b = { x0: 36, x1: size.w - 6, y0: legendH + 4, y1: size.h - 20 };
  const pal = v.format.palette ?? theme.dataColors;
  const sel = cross?.visualId === v.id ? cross.filters : null;
  let x = b.x0;
  return (
    <Frame setRef={ref} size={size} label="Marimekko chart" onLeave={hide} tip={tip}>
      {series.map((s, i) => <g key={s.key}><rect x={b.x0 + i * 90} y={4} width={10} height={10} rx={2} fill={colorAt(i, pal)} /><text x={b.x0 + i * 90 + 14} y={9} dy="0.35em" fontSize={10} fill={theme.foreground}>{clip(s.label, 12)}</text></g>)}
      {[0, 0.25, 0.5, 0.75, 1].map(q => <text key={q} x={b.x0 - 4} y={b.y1 - q * (b.y1 - b.y0)} dy="0.35em" textAnchor="end" fontSize={9} fill={theme.muted}>{q * 100}%</text>)}
      {list.map(c => {
        const w = ((b.x1 - b.x0) * c.total) / grand, x0 = x;
        x += w;
        let y = b.y1;
        return (
          <g key={c.key}>
            {series.map((s, i) => {
              const n = c.parts.get(s.key) ?? 0;
              if (!n) return null;
              const h = ((b.y1 - b.y0) * n) / c.total;
              y -= h;
              const filters: Filters = [{ field: cats[0], values: [c.key] }, { field: v.series!, values: [s.key] }];
              const on = !sel || (sel[0]?.values[0] === c.key && (!sel[1] || sel[1].values[0] === s.key));
              return (
                <g key={s.key} opacity={on ? 1 : 0.3} style={{ cursor: 'pointer' }} onClick={() => pick(cross, v, filters, onCross)}
                  onMouseMove={e => show(e, [`${c.label} · ${s.label}`, `Value: ${fmt(n)}`, `${Math.round((n / c.total) * 1000) / 10}% of ${c.label}`, `${c.label} is ${Math.round((c.total / grand) * 1000) / 10}% of the total`])}>
                  <rect x={x0} y={y} width={Math.max(0, w - 1)} height={Math.max(0, h - 1)} fill={colorAt(i, pal)} />
                  {w > 40 && h > 14 && <text x={x0 + w / 2} y={y + h / 2} dy="0.35em" textAnchor="middle" fontSize={9} fill="#fff" pointerEvents="none">{Math.round((n / c.total) * 100)}%</text>}
                </g>
              );
            })}
            {w > 24 && <text x={x0 + w / 2} y={b.y1 + 13} textAnchor="middle" fontSize={10} fill={theme.muted}>{clip(c.label, Math.floor(w / 6))}</text>}
          </g>
        );
      })}
    </Frame>
  );
}

// ── MeeBubbles (packed bubbles) ─────────────────────────────────────────

/** Pack circles around the centre: each new circle goes to the free spot nearest the middle. */
export function packCircles(radii: number[]): { x: number; y: number; r: number }[] {
  const out: { x: number; y: number; r: number }[] = [];
  const fits = (x: number, y: number, r: number) => out.every(c => Math.hypot(c.x - x, c.y - y) >= c.r + r - 1e-6);
  for (const r of radii) {
    if (!out.length) { out.push({ x: 0, y: 0, r }); continue; }
    let best: { x: number; y: number } | null = null, bestD = Infinity;
    for (const c of out) {
      for (let k = 0; k < 24; k++) {
        const a = (k / 24) * TAU, x = c.x + (c.r + r + 0.5) * Math.cos(a), y = c.y + (c.r + r + 0.5) * Math.sin(a), d = Math.hypot(x, y);
        if (d < bestD && fits(x, y, r)) { bestD = d; best = { x, y }; }
      }
    }
    out.push({ ...(best ?? { x: 0, y: 0 }), r });
  }
  return out;
}

function BubblesVisual(p: ExtraProps) {
  const { v, res, fmt } = p;
  const theme = useReportTheme();
  const [ref, size] = useBox();
  const m = useMarks(p);
  const rows = useMemo(() => rowsOf(res, 60).map(r => ({ ...r, n: Math.max(0, num(r.values[0]) ?? 0) })).filter(r => r.n > 0), [res]);
  const packed = useMemo(() => packCircles(rows.map(r => Math.sqrt(r.n))), [rows]);
  if (!rows.length) return <Note text="No positive values to show." />;
  const ext = packed.reduce((e, c) => ({ x0: Math.min(e.x0, c.x - c.r), x1: Math.max(e.x1, c.x + c.r), y0: Math.min(e.y0, c.y - c.r), y1: Math.max(e.y1, c.y + c.r) }), { x0: Infinity, x1: -Infinity, y0: Infinity, y1: -Infinity });
  const k = Math.min((size.w - 8) / (ext.x1 - ext.x0 || 1), (size.h - 8) / (ext.y1 - ext.y0 || 1));
  const ox = size.w / 2 - ((ext.x0 + ext.x1) / 2) * k, oy = size.h / 2 - ((ext.y0 + ext.y1) / 2) * k;
  const pal = v.format.palette ?? theme.dataColors;
  return (
    <Frame setRef={ref} size={size} label="Packed bubbles" onLeave={m.hide} tip={m.tip}>
      {rows.map((r, i) => {
        const c = packed[i], R = c.r * k;
        return (
          <g key={r.key} opacity={m.on(r.key) ? 1 : 0.3} {...m.handlers(r.key, r.label, [r.label, `Value: ${fmt(r.n)}`])}>
            <circle cx={ox + c.x * k} cy={oy + c.y * k} r={Math.max(1, R - 1)} fill={v.format.color ?? colorAt(i, pal)} opacity={0.88} />
            {R > 18 && <text x={ox + c.x * k} y={oy + c.y * k} dy="-0.1em" textAnchor="middle" fontSize={Math.min(13, R / 3)} fill="#fff" pointerEvents="none">{clip(r.label, Math.floor(R / 4))}</text>}
            {R > 26 && <text x={ox + c.x * k} y={oy + c.y * k} dy="1.1em" textAnchor="middle" fontSize={Math.min(11, R / 3.6)} fill="#fff" opacity={0.9} pointerEvents="none">{fmt(r.n)}</text>}
          </g>
        );
      })}
    </Frame>
  );
}

// ── Router ──────────────────────────────────────────────────────────────

export const MEE_HINT: Partial<Record<Visual['type'], string>> = {
  dial: 'Add a value, and a target or maximum if you like.', liquid: 'Add a value and a target.', wordCloud: 'Add a text field for the words, and a value to size them by if you like.',
  tornado: 'Add categories, a left value and a right value.', sunburst: 'Add one to four levels (such as Region, then Country) and a value.', chord: 'Add a From field, then a To field, and a value.',
  candlestick: 'Add a period and four values: open, high, low and close.', calendar: 'Add a date field and a value.', pareto: 'Add categories and a value.', controlChart: 'Add an X-axis (often a date) and a value.',
  dumbbell: 'Add categories and two values: start and end.', lollipop: 'Add categories and a value.', radialBar: 'Add categories and a value.', waffle: 'Add categories and a value.',
  marimekko: 'Add columns, a field to split by and a value.', slope: 'Add categories and two values: before and after.', bubbles: 'Add categories and a value.',
  bump: 'Add a period on the X-axis, the things to rank in Legend, and a value.',
  stream: 'Add a period on the X-axis, a field in Legend for the layers, and a value.', rose: 'Add categories and a value.', icicle: 'Add one to four levels and a value.',
  parallel: 'Add the items to compare and two or more values.', quadrant: 'Add the items to place and two values: across and up.', beeswarm: 'Add the items to plot and a value.',
};

/** Visuals that show a single total rather than one mark per category. */
export const MEE_TOTAL_ONLY: Visual['type'][] = ['dial', 'liquid'];

export function MeeVisualBody(p: ExtraProps): JSX.Element {
  switch (p.v.type) {
    case 'dial': return <DialVisual {...p} />;
    case 'liquid': return <LiquidVisual {...p} />;
    case 'wordCloud': return <WordCloudVisual {...p} />;
    case 'tornado': return <TornadoVisual {...p} />;
    case 'sunburst': return <SunburstVisual {...p} />;
    case 'chord': return <ChordVisual {...p} />;
    case 'candlestick': return <CandlestickVisual {...p} />;
    case 'calendar': return <CalendarVisual {...p} />;
    case 'pareto': return <ParetoVisual {...p} />;
    case 'controlChart': return <ControlVisual {...p} />;
    case 'dumbbell': return <DumbbellVisual {...p} />;
    case 'lollipop': return <LollipopVisual {...p} />;
    case 'radialBar': return <RadialBarVisual {...p} />;
    case 'waffle': return <WaffleVisual {...p} />;
    case 'marimekko': return <MarimekkoVisual {...p} />;
    case 'slope': return <SlopeVisual {...p} />;
    case 'bubbles': return <BubblesVisual {...p} />;
    case 'bump': return <BumpVisual {...p} />;
    case 'stream': return <StreamVisual {...p} />;
    case 'rose': return <RoseVisual {...p} />;
    case 'icicle': return <IcicleVisual {...p} />;
    case 'parallel': return <ParallelVisual {...p} />;
    case 'quadrant': return <QuadrantVisual {...p} />;
    case 'beeswarm': return <SwarmVisual {...p} />;
    default: return <Note text="This visual can't be drawn." />;
  }
}

export type { CatKey };
