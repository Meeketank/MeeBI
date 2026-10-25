// Filled (choropleth) and bubble maps, drawn from the outlines bundled with the app. Places are
// read from the values (countries, US states, states and provinces of any country, cities), or
// from latitude and longitude. A Country or State column in the same table tells which country
// a state or city is in, as Power BI's location hierarchy does.
// Wheel or the buttons zoom, dragging pans, clicking a place filters the page.

import { useEffect, useMemo, useRef, useState } from 'react';
import { Plus, Minus, RotateCcw } from 'lucide-react';
import { useStore } from '../../store/store';
import type { Value, FieldRef } from '../../engine/types';
import type { CatKey } from '../../engine/model';
import { readPlaces, findPlace, iso2OfIso3, type GeoPlace } from '../../engine/geo';
import { loadGazetteer, readDeep, areaCandidates, type Area, type City, type Gazetteer } from '../../engine/gazetteer';
import type { Model } from '../../engine/model';
import { mix } from '../../engine/reportTheme';
import { formatValue } from '../../engine/format';
import { toggleSelection } from '../../engine/reportOps';
import { useReportTheme, colorAt, fieldKey } from './visualData';
import { loadShapes, project, shapePath, type Shape, type ShapeSet } from './mapShapes';
import { useBox, Note, Tip, useTip, type ExtraProps } from './extraParts';

interface Part { key: string; label: string; value: number }
interface Pt { key: string; keys: CatKey[]; label: string; value: number | null; raw: Value; place?: GeoPlace; shapeId?: string; name?: string; at?: [number, number]; parts?: Part[]; tips?: Value[] }
interface Row { keys: CatKey[]; values: Value[]; parts: Part[] }

type Mode = 'coords' | 'country' | 'usState' | 'area' | 'city';
type Ctx = Map<string, { country?: string; state?: string }>;

/** For each value of a state or city column, the country (and state) the same rows name most often. */
function geoContext(model: Model, f: FieldRef | undefined): Ctx | null {
  if (!f?.table || !f.column) return null;
  const ds = model.dataset(f.table);
  if (!ds) return null;
  const idx = ds.headers.findIndex(h => h.toLowerCase() === f.column!.toLowerCase());
  const find = (re: RegExp) => ds.headers.findIndex((h, i) => i !== idx && re.test(h));
  const ci = find(/^(country|nation)\b|country$/i), si = find(/^(state|province)\b|state$|province$/i);
  if (idx < 0 || (ci < 0 && si < 0)) return null;
  const counts = new Map<string, Map<string, number>>();
  const col = ds.cols[idx], cc = ci >= 0 ? ds.cols[ci] : null, sc = si >= 0 ? ds.cols[si] : null;
  for (let r = 0; r < col.length && r < 300_000; r++) {
    const v = col[r];
    if (v === null || v === '') continue;
    const k = `${cc ? cc[r] ?? '' : ''}\u0001${sc ? sc[r] ?? '' : ''}`;
    let m = counts.get(String(v)); if (!m) counts.set(String(v), m = new Map());
    m.set(k, (m.get(k) ?? 0) + 1);
  }
  const out: Ctx = new Map();
  for (const [v, m] of counts) {
    let best = '', n = -1;
    for (const [k, c] of m) if (c > n) { n = c; best = k; }
    const [country, state] = best.split('\u0001');
    out.set(v, { country: country || undefined, state: state || undefined });
  }
  return out;
}

/** States, provinces or cities of any country, matched once the place data has loaded. */
function useDeepReading(labels: string[] | null, heading: string, ctx: Ctx | null) {
  const [state, setState] = useState<{ key: string; r: ReturnType<typeof readDeep> } | null>(null);
  const key = labels ? heading + '\u0001' + labels.join('\u0002') : '';
  useEffect(() => {
    if (!labels) return;
    let live = true;
    const cityLike = /city|town|village/i.test(heading);
    const run = (g: Gazetteer) => {
      const iso2 = (name?: string) => { const p = name ? findPlace(name, 'country') : null; return p ? iso2OfIso3(p.id) : undefined; };
      const fn = ctx ? (v: string) => { const c = ctx.get(v); if (!c) return undefined; const country = iso2(c.country); return { country, area: c.state ? areaCandidates(g, c.state, country)[0] : undefined }; } : undefined;
      return readDeep(g, labels, heading, fn);
    };
    (async () => {
      let r = cityLike ? null : run(await loadGazetteer(false));
      if (!r || r.rate < 0.8) { const full = run(await loadGazetteer(true)); if (full && (!r || full.matched > r.matched)) r = full; }
      if (live) setState({ key, r });
    })().catch(() => { if (live) setState({ key, r: null }); });
    return () => { live = false; };
  }, [key]); // eslint-disable-line react-hooks/exhaustive-deps
  return !labels ? null : state && state.key === key ? state.r : undefined;
}

function useShapes(set: ShapeSet | null): Shape[] | null | 'failed' {
  const [shapes, setShapes] = useState<{ set: ShapeSet; s: Shape[] } | 'failed' | null>(null);
  useEffect(() => {
    if (!set) return;
    let live = true;
    loadShapes(set).then(s => { if (live) setShapes({ set, s }); }, () => { if (live) setShapes('failed'); });
    return () => { live = false; };
  }, [set]);
  if (shapes === 'failed') return 'failed';
  return shapes && shapes.set === set ? shapes.s : null;
}

const WORLD: [number, number, number, number] = [-275, -140, 275, 140];

export function MapVisual({ v, res, fmt, cross, onCross, onPointMenu, onHoverPoint }: ExtraProps) {
  const model = useStore(s => s.model);
  const theme = useReportTheme();
  const [boxRef, size] = useBox();
  const svgRef = useRef<SVGSVGElement>(null);
  const [zoom, setZoom] = useState({ k: 1, x: 0, y: 0 });
  const drag = useRef<{ x: number; y: number; zx: number; zy: number; moved: boolean } | null>(null);
  const { tip, show, hide } = useTip();
  const catField = v.category[0];
  const coordMode = v.type === 'map' && !!v.secondary?.[0]?.column && !!v.secondary?.[1]?.column;
  const hasSize = v.values.length > 0;

  const tipFields = v.tooltips ?? [];
  const tipStart = coordMode ? 3 : 1;
  // one row per place: a legend field splits each place into parts (added up, the largest part colours it)
  const seriesOn = !!v.series && res.seriesKeys.length > 0;
  const rows: Row[] = useMemo(() => {
    if (!seriesOn) return res.rows.map(r => ({ keys: r.keys, values: r.values, parts: [] }));
    const m = new Map<string, Row>();
    for (const r of res.rows) {
      const k = r.keys.map(x => x.key).join('|');
      let g = m.get(k);
      if (!g) { g = { keys: r.keys, values: [...r.values], parts: [] }; m.set(k, g); }
      else g.values = g.values.map((x, i) => (i === 1 || i === 2) && coordMode ? x : typeof x === 'number' && typeof r.values[i] === 'number' ? x + (r.values[i] as number) : x ?? r.values[i]);
      if (r.series && typeof r.values[0] === 'number') g.parts.push({ key: r.series.key, label: r.series.label, value: r.values[0] });
    }
    return [...m.values()];
  }, [res, seriesOn, coordMode]);
  const seriesIndex = useMemo(() => new Map(res.seriesKeys.map((k, i) => [k.key, i])), [res]);
  const palette = v.format.palette ?? theme.dataColors;
  const partColor = (key: string) => colorAt(seriesIndex.get(key) ?? 0, palette);

  // what each row is: a place, or a point
  const heading = catField ? model.fieldLabel(catField) : '';
  const reading = useMemo(() => (coordMode ? null : readPlaces(rows.map(r => r.keys[0]?.label ?? ''), heading)), [rows, coordMode, heading]);
  // countries and US states are known straight away; states, provinces and cities elsewhere load their data first
  const simple = !!reading && (reading.kind === 'country' || (reading.rate >= 0.9 && !/city|town/i.test(heading)));
  const labels = useMemo(() => (coordMode || simple || !catField ? null : rows.map(r => r.keys[0]?.label ?? '')), [rows, coordMode, simple, catField]);
  const ctx = useMemo(() => (labels ? geoContext(model, catField) : null), [labels, model, catField]);
  const deep = useDeepReading(labels, heading, ctx);
  const mode: Mode | null = coordMode ? 'coords' : simple ? (reading!.kind === 'state' ? 'usState' : 'country') : deep ? (deep.kind === 'area' ? 'area' : 'city') : null;
  const set: ShapeSet | null = mode === 'usState' ? 'states' : mode ? 'world' : null;
  const bubbles = v.type === 'map' || mode === 'city';
  const pts: Pt[] = useMemo(() => rows.map(r => {
    const label = r.keys.map(k => k.label).join(', ');
    const raw = hasSize ? r.values[0] : null;
    const value = typeof raw === 'number' ? raw : null;
    const pt: Pt = { key: r.keys.map(k => k.key).join('|'), keys: r.keys, label, value, raw, ...(r.parts.length ? { parts: r.parts.sort((a, b) => b.value - a.value) } : {}), ...(tipFields.length ? { tips: r.values.slice(tipStart, tipStart + tipFields.length) } : {}) };
    if (coordMode) {
      const lat = r.values[1], lon = r.values[2];
      if (typeof lat === 'number' && typeof lon === 'number' && Math.abs(lat) <= 90 && Math.abs(lon) <= 180) pt.at = project(lon, lat);
    } else if (mode === 'country' || mode === 'usState') {
      pt.place = reading!.places.get(r.keys[0]?.label ?? '') ?? findPlace(r.keys[0]?.label, reading!.kind) ?? undefined;
      pt.shapeId = pt.place?.id; pt.name = pt.place?.name;
    } else if (deep) {
      const hit = deep.places.get(r.keys[0]?.label ?? '');
      if (hit && deep.kind === 'area') { const a = hit as Area; pt.shapeId = a.id; pt.name = a.name; }
      if (hit && deep.kind === 'city') { const c = hit as City; pt.at = project(c.lon, c.lat); pt.name = `${c.name}, ${c.country}`; }
    }
    return pt;
  }), [rows, coordMode, hasSize, reading, mode, deep, tipFields.length, tipStart]);
  // points all inside the United States also get state outlines
  const usOnly = (mode === 'coords' || mode === 'city') && pts.some(p => p.at) && pts.every(p => !p.at || (p.at[0] > -150 && p.at[0] < -55 && p.at[1] > -75 && p.at[1] < -15));
  const shapes = useShapes(set);
  const areaShapes = useShapes(mode === 'area' ? 'admin1' : null);
  const areaList = areaShapes && areaShapes !== 'failed' ? areaShapes : null;
  const stateLines = useShapes(usOnly ? 'statesLonLat' : null);

  const byPlace = useMemo(() => { const m = new Map<string, Pt>(); for (const p of pts) if (p.shapeId && !m.has(p.shapeId)) m.set(p.shapeId, p); return m; }, [pts]);
  const matchedAreas = useMemo(() => (areaList ? areaList.filter(s => byPlace.has(s.id)) : []), [areaList, byPlace]);
  const vals = pts.map(p => p.value).filter((x): x is number => x !== null);
  const lo = Math.min(0, ...vals), hi = Math.max(0, ...vals);
  const maxAbs = Math.max(Math.abs(lo), Math.abs(hi)) || 1;

  // fit the data into the box, then apply the person's zoom on top
  const fit = useMemo(() => {
    if (!shapes || shapes === 'failed' || (mode === 'area' && !areaList)) return null;
    let box: [number, number, number, number];
    if (set === 'states') {
      box = [Infinity, Infinity, -Infinity, -Infinity];
      for (const s of shapes) { box[0] = Math.min(box[0], s.box[0]); box[1] = Math.min(box[1], s.box[1]); box[2] = Math.max(box[2], s.box[2]); box[3] = Math.max(box[3], s.box[3]); }
    } else {
      const boxes = (list: Shape[]) => list.flatMap(s => [[s.box[0], s.box[1]], [s.box[2], s.box[3]]] as [number, number][]);
      const focus: [number, number][] = mode === 'coords' || mode === 'city' ? pts.filter(p => p.at).map(p => p.at!) : mode === 'area' ? boxes(matchedAreas) : boxes(shapes.filter(s => byPlace.has(s.id)));
      if (!focus.length) box = WORLD;
      else {
        const xs = focus.map(p => p[0]), ys = focus.map(p => p[1]);
        box = [Math.min(...xs), Math.min(...ys), Math.max(...xs), Math.max(...ys)];
        // a little room around the data, and never closer than a region
        const w = Math.max(box[2] - box[0], mode === 'area' || mode === 'city' ? 4 : 14), h = Math.max(box[3] - box[1], mode === 'area' || mode === 'city' ? 3 : 10);
        const cx = (box[0] + box[2]) / 2, cy = (box[1] + box[3]) / 2;
        box = [cx - w * 0.6, cy - h * 0.6, cx + w * 0.6, cy + h * 0.6];
        if (box[2] - box[0] > (WORLD[2] - WORLD[0]) * 0.5) box = WORLD;
      }
    }
    const legendH = 28, pad = 8;
    const W = Math.max(10, size.w - pad * 2), H = Math.max(10, size.h - pad * 2 - legendH);
    const k = Math.min(W / (box[2] - box[0]), H / (box[3] - box[1]));
    return { k, dx: pad + (W - (box[2] - box[0]) * k) / 2 - box[0] * k, dy: pad + (H - (box[3] - box[1]) * k) / 2 - box[1] * k };
  }, [shapes, set, mode, areaList, matchedAreas, pts, byPlace, size.w, size.h]);
  const paths = useMemo(() => (fit && shapes && shapes !== 'failed' ? shapes.map(s => ({ s, d: shapePath(s, fit.k, fit.dx, fit.dy) })) : []), [shapes, fit]);
  const areaPaths = useMemo(() => (fit ? matchedAreas.map(s => ({ s, d: shapePath(s, fit.k, fit.dx, fit.dy) })) : []), [matchedAreas, fit]);
  const linePaths = useMemo(() => (fit && stateLines && stateLines !== 'failed' ? stateLines.map(s => shapePath(s, fit.k, fit.dx, fit.dy)) : []), [stateLines, fit]);
  useEffect(() => setZoom({ k: 1, x: 0, y: 0 }), [set, size.w, size.h]);

  // wheel zoom around the pointer (a listener that can stop the page from scrolling)
  useEffect(() => {
    const el = svgRef.current; if (!el) return;
    const wheel = (e: WheelEvent) => {
      e.preventDefault();
      const r = el.getBoundingClientRect(), px = e.clientX - r.left, py = e.clientY - r.top;
      setZoom(z => { const k = Math.max(1, Math.min(40, z.k * (e.deltaY < 0 ? 1.25 : 0.8))); const f = k / z.k; return k === 1 ? { k: 1, x: 0, y: 0 } : { k, x: px - (px - z.x) * f, y: py - (py - z.y) * f }; });
    };
    el.addEventListener('wheel', wheel, { passive: false });
    return () => el.removeEventListener('wheel', wheel);
  }, [fit]);
  const zoomBy = (f: number) => setZoom(z => { const k = Math.max(1, Math.min(40, z.k * f)); const cx = size.w / 2, cy = size.h / 2; return k === 1 ? { k: 1, x: 0, y: 0 } : { k, x: cx - (cx - z.x) * (k / z.k), y: cy - (cy - z.y) * (k / z.k) }; });

  if (!mode) {
    if (deep === undefined) return <Note text="Finding the places on the map…" />;
    const sample = rows.slice(0, 3).map(r => r.keys[0]?.label).filter(Boolean).join(', ');
    return <Note text={`${heading || 'This field'} doesn't look like places${sample ? ` (${sample}…)` : ''}. Use countries, states or provinces, cities, or ISO codes, or put latitude and longitude in the bubble map.`} />;
  }
  if (shapes === 'failed' || areaShapes === 'failed') return <Note text="The map outlines could not be loaded." />;

  // diverging colours: red below zero, green above (the usual profit and loss map)
  const color = v.format.diverging ? theme.good : v.format.color ?? colorAt(0, v.format.palette ?? theme.dataColors);
  const empty = mix(theme.card, theme.foreground, 0.07);
  const fillOf = (x: number | null, placed = false, p?: Pt) => {
    // a legend: the largest part's colour
    if (p?.parts?.length) return partColor(p.parts[0].key);
    // no value to shade by: every place on the map in one colour, as Power BI does
    if (!hasSize && placed) return mix(theme.card, color, 0.6);
    if (x === null) return empty;
    const t = Math.abs(x) / maxAbs;
    return mix(mix(theme.card, x < 0 ? theme.bad : color, 0.12), x < 0 ? theme.bad : color, Math.sqrt(t));
  };
  const sel = cross?.visualId === v.id ? cross : undefined;
  const selKeys = sel ? new Set(coordMode && !catField ? [sel.filters.map(f => f.values[0]).join('|')] : sel.filters.find(f => catField && fieldKey(f.field) === fieldKey(catField))?.values ?? []) : null;
  const dimmed = (p: Pt) => !!selKeys && !selKeys.has(coordMode && !catField ? p.key : p.keys[0]?.key);
  const filtersOf = (p: Pt): { field: FieldRef; values: string[] }[] => (catField ? [{ field: catField, values: [p.keys[0].key] }] : coordMode ? [{ field: { table: v.secondary![0].table, column: v.secondary![0].column }, values: [p.keys[0].key] }, { field: { table: v.secondary![1].table, column: v.secondary![1].column }, values: [p.keys[1].key] }] : []);
  const click = (p: Pt, multi: boolean) => {
    if (drag.current?.moved) return;
    if (catField) { onCross(toggleSelection(cross, v.id, catField, p.keys[0].key, multi)); return; }
    const same = selKeys?.size === 1 && selKeys.has(p.key);
    onCross(same ? undefined : { visualId: v.id, filters: filtersOf(p) });
  };
  const sizeLabel = hasSize ? model.fieldLabel(v.values[0]) : '';
  const enter = (p: Pt, e: React.MouseEvent) => {
    if (onHoverPoint) { onHoverPoint({ filters: filtersOf(p), label: p.name ?? p.label, x: e.clientX, y: e.clientY }); return; }
    if (v.format.tooltipPage) return;
    show(e, [
      p.name && p.name.toLowerCase() !== p.label.toLowerCase() ? `${p.label} (${p.name})` : p.label,
      ...(hasSize ? [`${sizeLabel}: ${p.raw === null ? '(blank)' : fmt(p.raw)}`] : []),
      ...(p.parts ?? []).slice(0, 6).map(x => `${x.label}: ${hasSize ? fmt(x.value) : x.value.toLocaleString()}`),
      ...tipFields.map((f, i) => `${model.fieldLabel(f)}: ${p.tips?.[i] == null ? '(blank)' : formatValue(p.tips[i], model.fieldFormat(f) ?? '#,##0.##').text}`),
    ]);
  };
  const menu = (p: Pt, e: React.MouseEvent) => { if (!onPointMenu || !filtersOf(p).length) return; e.preventDefault(); onPointMenu({ filters: filtersOf(p), label: p.label, x: e.clientX, y: e.clientY }); };
  const maxR = Math.max(8, Math.min(28, Math.min(size.w, size.h) / 15)) * ((v.format.bubbleScale ?? 100) / 100);
  const radius = (p: Pt) => (hasSize ? Math.max(2.5, maxR * Math.sqrt(Math.abs(p.value ?? 0) / maxAbs)) : 4);
  const centerOf = (p: Pt): [number, number] | null => {
    if (!fit) return null;
    if (p.at) return [p.at[0] * fit.k + fit.dx, p.at[1] * fit.k + fit.dy];
    const s = !p.shapeId ? undefined : mode === 'area' ? areaList?.find(x => x.id === p.shapeId) : shapes?.find(x => x.id === p.shapeId);
    return s ? [s.center[0] * fit.k + fit.dx, s.center[1] * fit.k + fit.dy] : null;
  };
  const missing = mode === 'coords' || mode === 'city' ? pts.filter(p => !p.at) : mode === 'area' ? pts.filter(p => !p.shapeId || !byShapeHit(p)) : pts.filter(p => !p.shapeId || (shapes && !shapes.some(s => s.id === p.shapeId)));
  function byShapeHit(p: Pt) { return matchedAreas.some(s => s.id === p.shapeId); }
  const ordered = bubbles ? [...pts].sort((a, b) => Math.abs(b.value ?? 0) - Math.abs(a.value ?? 0)) : [];
  const btn = 'flex h-6 w-6 items-center justify-center rounded border bg-white/90 text-slate-600 hover:bg-white';
  return (
    <div ref={boxRef} data-tipbox className="relative h-full w-full overflow-hidden" onMouseLeave={() => { hide(); onHoverPoint?.(null); }}>
      {!fit && <div className="flex h-full items-center justify-center text-xs" style={{ color: theme.muted }}>Drawing the map…</div>}
      {fit && (
        <svg ref={svgRef} width={size.w} height={size.h} className="block touch-none select-none" role="img" aria-label={v.type === 'filledMap' && !bubbles ? 'Filled map' : 'Bubble map'}
          onPointerDown={e => { drag.current = { x: e.clientX, y: e.clientY, zx: zoom.x, zy: zoom.y, moved: false }; }}
          onPointerMove={e => { const d = drag.current; if (!d || e.buttons !== 1) return; const mx = e.clientX - d.x, my = e.clientY - d.y; if (Math.abs(mx) + Math.abs(my) > 3) d.moved = true; if (d.moved && zoom.k > 1) setZoom(z => ({ ...z, x: d.zx + mx, y: d.zy + my })); }}
          onPointerUp={() => { window.setTimeout(() => { drag.current = null; }, 0); }}
          onDoubleClick={() => setZoom({ k: 1, x: 0, y: 0 })}
          onClick={e => { if (e.target === e.currentTarget && !drag.current?.moved && sel) onCross(undefined); }}>
          <g transform={`translate(${zoom.x},${zoom.y}) scale(${zoom.k})`}>
            {paths.map(({ s, d }) => {
              // states, provinces and cities sit on the countries, which are only the background then
              const p = mode === 'country' || mode === 'usState' ? byPlace.get(s.id) : undefined;
              const fill = v.type === 'filledMap' && !bubbles ? fillOf(p ? p.value : null, !!p, p) : mix(theme.card, theme.foreground, 0.08);
              return (
                <path key={s.id + d.length} d={d} fill={fill} stroke={v.type === 'filledMap' ? theme.card : mix(theme.card, theme.foreground, 0.22)} strokeWidth={0.7} vectorEffect="non-scaling-stroke"
                  opacity={v.type === 'filledMap' && p && dimmed(p) ? 0.35 : 1} style={{ cursor: v.type === 'filledMap' && p ? 'pointer' : undefined }}
                  onClick={v.type === 'filledMap' && p ? e => click(p, e.ctrlKey || e.metaKey) : undefined}
                  onMouseMove={v.type === 'filledMap' && p ? e => enter(p, e) : () => hide()}
                  onContextMenu={v.type === 'filledMap' && p ? e => menu(p, e) : undefined} />
              );
            })}
            {!bubbles && areaPaths.map(({ s, d }) => {
              const p = byPlace.get(s.id)!;
              const handlers = { onClick: (e: React.MouseEvent) => click(p, e.ctrlKey || e.metaKey), onMouseMove: (e: React.MouseEvent) => enter(p, e), onContextMenu: (e: React.MouseEvent) => menu(p, e) };
              // a city state or a capital district is too small to see at this zoom: a dot marks it
              const tiny = fit && Math.max(s.box[2] - s.box[0], s.box[3] - s.box[1]) * fit.k * zoom.k < 5;
              return (
                <g key={s.id} opacity={dimmed(p) ? 0.35 : 1} style={{ cursor: 'pointer' }}>
                  <path d={d} fill={fillOf(p.value, true, p)} stroke={theme.card} strokeWidth={0.6} vectorEffect="non-scaling-stroke" {...handlers} />
                  {tiny && fit && <circle cx={s.center[0] * fit.k + fit.dx} cy={s.center[1] * fit.k + fit.dy} r={3.5 / zoom.k} fill={fillOf(p.value, true, p)} stroke={theme.card} strokeWidth={1} vectorEffect="non-scaling-stroke" {...handlers} />}
                </g>
              );
            })}
            {bubbles && areaPaths.map(({ s, d }) => <path key={s.id} d={d} fill="none" stroke={mix(theme.card, theme.foreground, 0.25)} strokeWidth={0.5} vectorEffect="non-scaling-stroke" />)}
            {linePaths.map((d, i) => <path key={i} d={d} fill="none" stroke={mix(theme.card, theme.foreground, 0.2)} strokeWidth={0.5} vectorEffect="non-scaling-stroke" />)}
            {ordered.map(p => {
              const c = centerOf(p);
              if (!c) return null;
              const neg = (p.value ?? 0) < 0;
              const r0 = radius(p) / zoom.k;
              if (p.parts && p.parts.length > 1) {
                const sum = p.parts.reduce((a, x) => a + Math.max(0, x.value), 0) || 1;
                let a0 = -Math.PI / 2;
                return (
                  <g key={p.key} opacity={dimmed(p) ? 0.25 : 0.85} style={{ cursor: 'pointer' }} onClick={e => click(p, e.ctrlKey || e.metaKey)} onMouseMove={e => enter(p, e)} onContextMenu={e => menu(p, e)}>
                    {p.parts.map(x => {
                      const a1 = a0 + (Math.max(0, x.value) / sum) * Math.PI * 2;
                      const large = a1 - a0 > Math.PI ? 1 : 0;
                      const d = `M${c[0]},${c[1]} L${c[0] + r0 * Math.cos(a0)},${c[1] + r0 * Math.sin(a0)} A${r0},${r0} 0 ${large} 1 ${c[0] + r0 * Math.cos(a1)},${c[1] + r0 * Math.sin(a1)} Z`;
                      a0 = a1;
                      return <path key={x.key} d={d} fill={partColor(x.key)} stroke={theme.card} strokeWidth={0.5} vectorEffect="non-scaling-stroke" />;
                    })}
                  </g>
                );
              }
              return (
                <circle key={p.key} cx={c[0]} cy={c[1]} r={r0} fill={p.parts?.length ? partColor(p.parts[0].key) : neg ? theme.bad : color} fillOpacity={dimmed(p) ? 0.15 : 0.6} stroke={theme.card} strokeWidth={1} vectorEffect="non-scaling-stroke"
                  style={{ cursor: 'pointer' }} onClick={e => click(p, e.ctrlKey || e.metaKey)} onMouseMove={e => enter(p, e)} onContextMenu={e => menu(p, e)} />
              );
            })}
          </g>
        </svg>
      )}
      {fit && (
        <div className="no-print absolute right-2 top-1 flex flex-col gap-1" onMouseDown={e => e.stopPropagation()}>
          <button type="button" className={btn} style={{ borderColor: theme.border }} title="Zoom in" onClick={() => zoomBy(1.5)}><Plus className="h-3.5 w-3.5" /></button>
          <button type="button" className={btn} style={{ borderColor: theme.border }} title="Zoom out" onClick={() => zoomBy(1 / 1.5)}><Minus className="h-3.5 w-3.5" /></button>
          {zoom.k > 1 && <button type="button" className={btn} style={{ borderColor: theme.border }} title="Show the whole map" onClick={() => setZoom({ k: 1, x: 0, y: 0 })}><RotateCcw className="h-3.5 w-3.5" /></button>}
        </div>
      )}
      {fit && (
        <div className="pointer-events-none absolute bottom-1 left-2 right-2 flex items-center gap-2 text-[10px]" style={{ color: theme.muted }}>
          {seriesOn && (
            <span className="flex min-w-0 flex-wrap items-center gap-x-2 gap-y-0.5">
              <span className="font-medium">{model.fieldLabel(v.series!)}</span>
              {res.seriesKeys.slice(0, 8).map(k => <span key={k.key} className="flex items-center gap-1"><span className="h-2 w-2 rounded-full" style={{ background: partColor(k.key) }} />{k.label}</span>)}
              {res.seriesKeys.length > 8 && <span>+{res.seriesKeys.length - 8}</span>}
            </span>
          )}
          {!seriesOn && v.type === 'filledMap' && !bubbles && hasSize && vals.length > 0 && (
            <>
              <span className="tabular-nums">{fmt(lo < 0 ? lo : Math.min(...vals))}</span>
              <span className="h-2 w-28 rounded-sm" style={{ background: lo < 0 ? `linear-gradient(to right, ${theme.bad}, ${mix(theme.card, color, 0.12)}, ${color})` : `linear-gradient(to right, ${mix(theme.card, color, 0.12)}, ${color})` }} />
              <span className="tabular-nums">{fmt(Math.max(...vals))}</span>
            </>
          )}
          {!seriesOn && bubbles && hasSize && vals.length > 0 && <span className="flex items-center gap-1"><svg width={18} height={18}><circle cx={9} cy={9} r={8} fill={color} fillOpacity={0.6} /></svg>{sizeLabel}, largest {fmt(hi > 0 ? hi : lo)}</span>}
          {v.type === 'filledMap' && mode === 'city' && <span>Cities have no outlines, so they are shown as dots.</span>}
          {missing.length > 0 && <span className="ml-auto truncate" title={missing.slice(0, 20).map(p => p.label).join(', ')}>{missing.length.toLocaleString()} not on the map ({missing.slice(0, 3).map(p => p.label).join(', ')}{missing.length > 3 ? ', …' : ''})</span>}
        </div>
      )}
      <Tip tip={tip} />
    </div>
  );
}
