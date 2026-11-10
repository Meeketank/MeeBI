// The Visualizations gallery: every visual the report draws, grouped the way Power BI's pane is,
// as tiles to click or drag onto the canvas. Also what happens when a field is dropped on the
// canvas (a new visual that suits it) or on a visual (the field goes into the right well).

import { useState, type ReactNode } from 'react';
import {
  BarChart3, BarChartHorizontal, LineChart, AreaChart, PieChart, Donut, ScatterChart, Gauge, Table2, LayoutGrid, SlidersHorizontal, Type, Hash,
  Layers, Rows, LayoutDashboard, ScrollText, Lightbulb, Target, Network, Globe, MapPin, Workflow, GanttChart, CandlestickChart, BarChart, Grid3x3,
  Radar, Waves, HelpCircle, AlignStartVertical, MousePointerClick, Code2, Sigma, Image as ImageIcon, Shapes,
  Cloud, ArrowLeftRight, Sun, Disc, CalendarDays, Activity, GripHorizontal, Pin, Orbit, Droplet, LayoutPanelLeft, Spline, Atom, Puzzle, TrendingUp, Flower2, AlignHorizontalDistributeCenter, Grid2x2, CircleDot,
} from 'lucide-react';
import type { FieldRef, Visual, VisualType } from '../../engine/types';
import type { ColType } from '../../engine/model';
import { VISUAL_LABEL, wellsFor, TOOLTIP_TYPES } from './visualData';
import { PLAY_TYPES } from '../../engine/reportOps';
import { defaultFieldFor } from '../fields';
import { cx } from '../common';
import { MEE_VISUALS, MEE_VISUAL_TYPES } from './meeVisualInfo';
import { PLUGIN_VISUALS } from '../../engine/plugins';
import { usePlugins } from '../../store/plugins';

export const VISUAL_ICON: Record<VisualType, ReactNode> = {
  card: <Hash className="h-4 w-4" />, kpi: <Target className="h-4 w-4" />, multiCard: <Rows className="h-4 w-4" />, gauge: <Gauge className="h-4 w-4" />,
  goals: <Target className="h-4 w-4 text-emerald-600" />,
  column: <BarChart3 className="h-4 w-4" />, bar: <BarChartHorizontal className="h-4 w-4" />, stackedColumn: <Layers className="h-4 w-4" />,
  stackedBar: <Layers className="h-4 w-4 -rotate-90" />, percentColumn: <Layers className="h-4 w-4 text-sky-600" />, percentBar: <Layers className="h-4 w-4 -rotate-90 text-sky-600" />,
  waterfall: <BarChart3 className="h-4 w-4 text-emerald-600" />, funnel: <BarChartHorizontal className="h-4 w-4 text-violet-600" />, ribbon: <Waves className="h-4 w-4" />,
  histogram: <BarChart className="h-4 w-4" />,
  line: <LineChart className="h-4 w-4" />, area: <AreaChart className="h-4 w-4" />, stackedArea: <AreaChart className="h-4 w-4 text-emerald-600" />,
  percentArea: <AreaChart className="h-4 w-4 text-sky-600" />, combo: <BarChart3 className="h-4 w-4 text-orange-500" />, comboStacked: <Layers className="h-4 w-4 text-orange-500" />,
  pie: <PieChart className="h-4 w-4" />, donut: <Donut className="h-4 w-4" />, treemap: <LayoutDashboard className="h-4 w-4" />,
  filledMap: <Globe className="h-4 w-4" />, map: <MapPin className="h-4 w-4" />,
  table: <Table2 className="h-4 w-4" />, matrix: <LayoutGrid className="h-4 w-4" />, heatmap: <Grid3x3 className="h-4 w-4" />, slicer: <SlidersHorizontal className="h-4 w-4" />,
  scatter: <ScatterChart className="h-4 w-4" />, boxPlot: <CandlestickChart className="h-4 w-4" />, bullet: <AlignStartVertical className="h-4 w-4" />,
  radar: <Radar className="h-4 w-4" />, sankey: <Workflow className="h-4 w-4" />, gantt: <GanttChart className="h-4 w-4" />,
  keyInfluencers: <Lightbulb className="h-4 w-4 text-amber-500" />, decomposition: <Network className="h-4 w-4 -rotate-90" />, qa: <HelpCircle className="h-4 w-4" />,
  narrative: <ScrollText className="h-4 w-4" />, python: <Code2 className="h-4 w-4 text-sky-600" />, rScript: <Sigma className="h-4 w-4 text-slate-500" />,
  text: <Type className="h-4 w-4" />, button: <MousePointerClick className="h-4 w-4" />,
  image: <ImageIcon className="h-4 w-4" />, shape: <Shapes className="h-4 w-4" />,
  dial: <Gauge className="h-4 w-4 text-violet-600" />, wordCloud: <Cloud className="h-4 w-4 text-violet-600" />, tornado: <ArrowLeftRight className="h-4 w-4 text-violet-600" />,
  sunburst: <Sun className="h-4 w-4 text-violet-600" />, chord: <Disc className="h-4 w-4 text-violet-600" />, candlestick: <CandlestickChart className="h-4 w-4 text-violet-600" />,
  calendar: <CalendarDays className="h-4 w-4 text-violet-600" />, pareto: <BarChart3 className="h-4 w-4 text-violet-600" />, controlChart: <Activity className="h-4 w-4 text-violet-600" />,
  dumbbell: <GripHorizontal className="h-4 w-4 text-violet-600" />, lollipop: <Pin className="h-4 w-4 text-violet-600" />, radialBar: <Orbit className="h-4 w-4 text-violet-600" />,
  waffle: <Grid3x3 className="h-4 w-4 text-violet-600" />, liquid: <Droplet className="h-4 w-4 text-violet-600" />, marimekko: <LayoutPanelLeft className="h-4 w-4 text-violet-600" />,
  slope: <Spline className="h-4 w-4 text-violet-600" />, bubbles: <Atom className="h-4 w-4 text-violet-600" />, bump: <TrendingUp className="h-4 w-4 text-violet-600" />,
  stream: <Waves className="h-4 w-4 text-violet-600" />, rose: <Flower2 className="h-4 w-4 text-violet-600" />, icicle: <AlignHorizontalDistributeCenter className="h-4 w-4 text-violet-600" />,
  parallel: <SlidersHorizontal className="h-4 w-4 rotate-90 text-violet-600" />, quadrant: <Grid2x2 className="h-4 w-4 text-violet-600" />, beeswarm: <CircleDot className="h-4 w-4 text-violet-600" />,
  plugin: <Puzzle className="h-4 w-4 text-emerald-600" />,
};

export const GALLERY: { name: string; types: VisualType[] }[] = [
  { name: 'KPIs & cards', types: ['kpi', 'card', 'multiCard', 'gauge', 'goals'] },
  { name: 'Bar & column', types: ['column', 'bar', 'stackedColumn', 'stackedBar', 'percentColumn', 'percentBar', 'waterfall', 'funnel', 'ribbon', 'histogram'] },
  { name: 'Line & area', types: ['line', 'area', 'stackedArea', 'percentArea', 'combo', 'comboStacked'] },
  { name: 'Parts of a whole', types: ['pie', 'donut', 'treemap'] },
  { name: 'Maps', types: ['filledMap', 'map'] },
  { name: 'Tables & filters', types: ['table', 'matrix', 'heatmap', 'slicer'] },
  { name: 'Distribution & flow', types: ['scatter', 'boxPlot', 'bullet', 'radar', 'sankey', 'gantt'] },
  { name: 'AI visuals', types: ['keyInfluencers', 'decomposition', 'qa', 'narrative'] },
  { name: 'Scripts & elements', types: ['text', 'button', 'image', 'shape', 'python', 'rScript'] },
  { name: 'MeeVisuals (free custom visuals)', types: MEE_VISUAL_TYPES },
];

/** Drag data of a gallery tile. */
export const VISUAL_DND = 'application/x-meebi-visual';
/** Drag data of a visual on the canvas taken to a page tab (its id): dropped on a tab it moves there. */
export const VISUAL_MOVE_DND = 'application/x-meebi-visual-move';
/** Drag data of a field from the field list (the same key the wells read). */
export const FIELD_DND = 'application/x-meebi-field';
/** Asks the report canvas to add a visual: `{ type, at?, fields? }`. */
export const ADD_VISUAL_EVENT = 'meebi:add-visual';
export interface AddVisualDetail { type: VisualType; at?: { x: number; y: number }; patch?: Partial<Visual> }

const GEO = /country|nation|state|province|city|town|county|district|suburb/i;

/** A new visual for one field dropped on an empty part of the canvas, the way Power BI picks one (a place gets a map shaded by its row count). */
export function fieldVisual(field: FieldRef, type: ColType | 'measure'): { type: VisualType; patch: Partial<Visual> } {
  if (type === 'measure' || type === 'number') return { type: 'card', patch: { values: [type === 'measure' ? field : defaultFieldFor(field.table!, field.column!, type, 'value')] } };
  const cat = defaultFieldFor(field.table!, field.column!, type, 'category');
  if (type === 'date') return { type: 'line', patch: { category: [{ ...cat, dateLevel: 'year' }] } };
  // a place: a map (no value yet; the next number tapped or dropped sizes or shades it)
  if (GEO.test(field.column ?? '')) return { type: /country|nation|state|province|county|district/i.test(field.column ?? '') ? 'filledMap' : 'map', patch: { category: [cat], values: [] } };
  return { type: 'table', patch: { category: [cat] } };
}

/** The wells a field can go in. */
export type WellKey = 'category' | 'series' | 'values' | 'secondary' | 'lat' | 'lon' | 'size' | 'tooltips' | 'play';

const LAT = /^\s*(lat|latitude|y)\s*$|\blatitude\b/i, LON = /^\s*(lon|lng|long|longitude|x)\s*$|\blongitude\b/i;

/** The well a field fits best in this visual (numbers to values, places to location …), or null when none takes it. */
export function bestWell(v: Visual, field: FieldRef, type: ColType | 'measure'): WellKey | null {
  const w = wellsFor(v.type);
  const asValue = type === 'measure' || type === 'number';
  const fits = (n: number, max?: number) => !max || n < max;
  if (v.type === 'table') return asValue ? 'values' : 'category';
  if (asValue) {
    if (v.type === 'map' && !field.measure && LAT.test(field.column ?? '')) return 'lat';
    if (v.type === 'map' && !field.measure && LON.test(field.column ?? '')) return 'lon';
    if (w.values && fits(v.values.length, w.maxValues)) return 'values';
    if (w.secondary && fits((v.secondary ?? []).length, w.maxSecondary)) return 'secondary';
    if (v.type === 'scatter' && !v.size) return 'size';
    if (TOOLTIP_TYPES.includes(v.type)) return 'tooltips';
    if (w.values) return 'values';
    return w.secondary ? 'secondary' : null;
  }
  if (w.category && fits(v.category.length, w.maxCategory)) return 'category';
  if (w.series && !v.series) return 'series';
  if (type === 'date' && PLAY_TYPES.includes(v.type) && !v.play) return 'play';
  if (w.category) return 'category';
  return w.series ? 'series' : null;
}

/** The visual with a field put in a well. */
export function putInWell(v: Visual, key: WellKey, field: FieldRef, type: ColType | 'measure'): Visual {
  const w = wellsFor(v.type);
  const asValue = key === 'values' || key === 'secondary' || key === 'size' || key === 'tooltips' || key === 'lat' || key === 'lon';
  const ref: FieldRef = type === 'measure' ? field
    : key === 'lat' || key === 'lon' ? { table: field.table, column: field.column, agg: 'avg' }
    : { ...defaultFieldFor(field.table!, field.column!, type, asValue ? 'value' : 'category'), ...(field.hier ? { hier: field.hier } : {}), ...(field.param ? { param: field.param } : {}) };
  const add = (list: FieldRef[], max?: number) => (max === 1 ? [ref] : max && list.length >= max ? [...list.slice(0, max - 1), ref] : [...list, ref]);
  switch (key) {
    case 'category': return { ...v, category: add(v.category, w.maxCategory) };
    case 'series': return { ...v, series: ref };
    case 'values': return { ...v, values: add(v.values, w.maxValues) };
    case 'secondary': return { ...v, secondary: add(v.secondary ?? [], w.maxSecondary) };
    case 'lat': case 'lon': {
      // latitude first, longitude second (an empty slot keeps the place of one not given yet)
      const sec = [(v.secondary ?? [])[0] ?? {}, (v.secondary ?? [])[1] ?? {}];
      sec[key === 'lat' ? 0 : 1] = ref;
      return { ...v, secondary: sec };
    }
    case 'size': return { ...v, size: ref };
    case 'tooltips': return { ...v, tooltips: [...(v.tooltips ?? []), ref] };
    case 'play': return { ...v, play: ref };
  }
}

/** A visual with a dropped field added to the well it fits: numbers and measures as values, the rest as categories. */
export function addFieldTo(v: Visual, field: FieldRef, type: ColType | 'measure'): Visual | null {
  const key = bestWell(v, field, type);
  return key ? putInWell(v, key, field, type) : null;
}

/**
 * A field tapped in the field list goes to the selected visual's best well; a card that is
 * given a category becomes a chart that suits it (a map for places, a line for dates), as Power BI does.
 */
export function tapField(v: Visual, field: FieldRef, type: ColType | 'measure'): Visual | null {
  const asValue = type === 'measure' || type === 'number';
  if ((v.type === 'card' || v.type === 'multiCard') && !asValue && v.values.length) {
    const made = fieldVisual(field, type);
    const geo = made.type === 'filledMap' || made.type === 'map';
    return { ...v, type: geo ? made.type : type === 'date' ? 'line' : 'column', category: made.patch.category ?? [defaultFieldFor(field.table!, field.column!, type, 'category')], values: v.values.slice(0, geo ? 1 : undefined), title: undefined };
  }
  return addFieldTo(v, field, type);
}

/** The grid of visual tiles: click to add (or to change the selected visual), drag onto the canvas. */
/** Extra words people search with, so "pie" finds the donut and "kpi" finds cards. */
const VISUAL_WORDS: Partial<Record<VisualType, string>> = {
  card: 'kpi number total big', kpi: 'target goal indicator', donut: 'pie ring', pie: 'donut', table: 'grid list rows',
  matrix: 'pivot crosstab', slicer: 'filter dropdown list', map: 'geo location city country bubble', filledMap: 'geo choropleth country state region',
  line: 'trend time', area: 'trend time', scatter: 'xy correlation bubble', gauge: 'dial meter target', funnel: 'pipeline stages',
  treemap: 'hierarchy boxes', waterfall: 'bridge change', combo: 'line and column dual axis', ribbon: 'rank',
  ...Object.fromEntries(MEE_VISUALS.map(m => [m.type, `${m.name} ${m.classic} ${m.words} custom visual`])),
};

export function matchVisuals(q: string): VisualType[] {
  const words = q.toLowerCase().split(/\s+/).filter(Boolean);
  if (!words.length) return [];
  const all = GALLERY.flatMap(g => g.types.map(t => ({ t, text: `${VISUAL_LABEL[t]} ${t} ${g.name} ${VISUAL_WORDS[t] ?? ''}`.toLowerCase() })));
  return all.filter(x => words.every(w => x.text.includes(w))).map(x => x.t).filter((t, i, a) => a.indexOf(t) === i);
}

export function VisualGallery({ current, onPick, title }: { current?: VisualType; onPick: (t: VisualType) => void; title?: string }) {
  const [q, setQ] = useState('');
  const found = q.trim() ? matchVisuals(q) : null;
  // visuals from installed plug-ins: added straight to the page with the plug-in named in the format
  usePlugins(s => s.list);
  const plugins = [...PLUGIN_VISUALS.entries()].filter(([, p]) => !q.trim() || `${p.visual.name} ${p.plugin} ${p.visual.description ?? ''}`.toLowerCase().includes(q.trim().toLowerCase()));
  const addPlugin = (id: string, name: string) => window.dispatchEvent(new CustomEvent<AddVisualDetail>(ADD_VISUAL_EVENT, { detail: { type: 'plugin', patch: { title: name, format: { showLegend: true, plugin: id } } } }));
  const pluginTiles = plugins.length ? (
    <div>
      <div className="mb-1 text-[10px] font-medium uppercase tracking-wide text-slate-400">Plug-ins</div>
      <div className="space-y-1">{plugins.map(([id, p]) => (
        <button type="button" key={id} title={`${p.visual.name} (from ${p.plugin})${p.visual.description ? `: ${p.visual.description}` : ''}`} onClick={() => addPlugin(id, p.visual.name)}
          className="flex w-full items-center gap-2 rounded border border-slate-200 bg-white px-2 py-1 text-left text-xs text-slate-600 hover:border-blue-300 hover:bg-blue-50 hover:text-blue-700">
          <span className="flex h-6 w-6 shrink-0 items-center justify-center">{VISUAL_ICON.plugin}</span><span className="truncate">{p.visual.name}</span>
        </button>
      ))}</div>
    </div>
  ) : null;
  const button = (t: VisualType, wide = false) => (
    <button type="button" key={t} draggable title={`${VISUAL_LABEL[t]}${current ? '' : ': click to add, or drag onto the page'}`} aria-label={VISUAL_LABEL[t]} aria-pressed={current === t}
      onDragStart={e => { e.dataTransfer.setData(VISUAL_DND, t); e.dataTransfer.effectAllowed = 'copy'; }}
      onClick={() => onPick(t)}
      className={cx('flex items-center rounded border text-slate-600 hover:border-blue-300 hover:bg-blue-50 hover:text-blue-700', wide ? 'w-full gap-2 px-2 py-1 text-left text-xs' : 'h-8 w-8 justify-center', current === t ? 'border-blue-500 bg-blue-50 text-blue-700' : 'border-slate-200 bg-white')}>
      <span className="flex h-6 w-6 shrink-0 items-center justify-center">{VISUAL_ICON[t]}</span>{wide && <span className="truncate">{VISUAL_LABEL[t]}</span>}
    </button>
  );
  return (
    <div className="space-y-2">
      {title && <div className="text-[11px] font-semibold uppercase tracking-wide text-slate-500">{title}</div>}
      <input type="search" value={q} onChange={e => setQ(e.target.value)} placeholder="Search visuals (pie, map, KPI...)" aria-label="Search visuals"
        onKeyDown={e => { if (e.key === 'Enter' && found?.length) onPick(found[0]); if (e.key === 'Escape') setQ(''); }}
        className="h-7 w-full rounded border border-slate-200 bg-white px-2 text-xs focus:border-blue-400 focus:outline-none" />
      {found ? (
        found.length ? <div className="space-y-1">{found.map(t => button(t, true))}</div>
          : !plugins.length && <div className="text-xs text-slate-500">No visual matches "{q.trim()}".</div>
      ) : GALLERY.map(g => (
        <div key={g.name}>
          <div className="mb-1 text-[10px] font-medium uppercase tracking-wide text-slate-400">{g.name}</div>
          <div className="flex flex-wrap gap-1">
            {g.types.map(t => button(t))}
          </div>
        </div>
      ))}
      {pluginTiles}
    </div>
  );
}
