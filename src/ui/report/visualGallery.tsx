// The Visualizations gallery: every visual the report draws, grouped the way Power BI's pane is,
// as tiles to click or drag onto the canvas. Also what happens when a field is dropped on the
// canvas (a new visual that suits it) or on a visual (the field goes into the right well).

import type { ReactNode } from 'react';
import {
  BarChart3, BarChartHorizontal, LineChart, AreaChart, PieChart, Donut, ScatterChart, Gauge, Table2, LayoutGrid, SlidersHorizontal, Type, Hash,
  Layers, Rows, LayoutDashboard, ScrollText, Lightbulb, Target, Network, Globe, MapPin, Workflow, GanttChart, CandlestickChart, BarChart, Grid3x3,
  Radar, Waves, HelpCircle, AlignStartVertical, MousePointerClick, Code2, Sigma, Image as ImageIcon, Shapes,
} from 'lucide-react';
import type { FieldRef, Visual, VisualType } from '../../engine/types';
import type { ColType } from '../../engine/model';
import { VISUAL_LABEL, wellsFor } from './visualData';
import { defaultFieldFor } from '../fields';
import { cx } from '../common';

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
];

/** Drag data of a gallery tile. */
export const VISUAL_DND = 'application/x-meebi-visual';
/** Drag data of a field from the field list (the same key the wells read). */
export const FIELD_DND = 'application/x-meebi-field';
/** Asks the report canvas to add a visual: `{ type, at?, fields? }`. */
export const ADD_VISUAL_EVENT = 'meebi:add-visual';
export interface AddVisualDetail { type: VisualType; at?: { x: number; y: number }; patch?: Partial<Visual> }

const GEO = /country|nation|state|province|region|city|county|postal|zip|continent|territory|latitude|longitude/i;

/** A new visual for one field dropped on an empty part of the canvas, the way Power BI picks one (a place gets a map shaded by its row count). */
export function fieldVisual(field: FieldRef, type: ColType | 'measure'): { type: VisualType; patch: Partial<Visual> } {
  if (type === 'measure' || type === 'number') return { type: 'card', patch: { values: [type === 'measure' ? field : defaultFieldFor(field.table!, field.column!, type, 'value')] } };
  const cat = defaultFieldFor(field.table!, field.column!, type, 'category');
  if (type === 'date') return { type: 'line', patch: { category: [{ ...cat, dateLevel: 'year' }] } };
  if (GEO.test(field.column ?? '')) return { type: /country|nation|state|province/i.test(field.column ?? '') ? 'filledMap' : 'map', patch: { category: [cat], values: [defaultFieldFor(field.table!, field.column!, type, 'value')] } };
  return { type: 'table', patch: { category: [cat] } };
}

/** A visual with a dropped field added to the well it fits: numbers and measures as values, the rest as categories. */
export function addFieldTo(v: Visual, field: FieldRef, type: ColType | 'measure'): Visual | null {
  const w = wellsFor(v.type);
  const asValue = type === 'measure' || type === 'number';
  const put = (list: FieldRef[], f: FieldRef, max?: number) => (max === 1 ? [f] : max && list.length >= max ? null : [...list, f]);
  if (v.type === 'table') return { ...v, ...(asValue ? { values: [...v.values, type === 'measure' ? field : defaultFieldFor(field.table!, field.column!, type, 'value')] } : { category: [...v.category, defaultFieldFor(field.table!, field.column!, type as ColType, 'category')] }) };
  if (asValue && w.values) { const vals = put(v.values, type === 'measure' ? field : defaultFieldFor(field.table!, field.column!, type, 'value'), w.maxValues); if (vals) return { ...v, values: vals }; }
  if (asValue && w.secondary) { const sec = put(v.secondary ?? [], type === 'measure' ? field : defaultFieldFor(field.table!, field.column!, type, 'value'), w.maxSecondary); if (sec) return { ...v, secondary: sec }; }
  if (!asValue && w.category) {
    const cat = defaultFieldFor(field.table!, field.column!, type as ColType, 'category');
    const next = put(v.category, cat, w.maxCategory);
    if (next && !(w.maxCategory && v.category.length >= w.maxCategory)) return { ...v, category: next };
    if (w.series && !v.series) return { ...v, series: cat };
    if (next) return { ...v, category: next };
  }
  if (!asValue && w.series) return { ...v, series: defaultFieldFor(field.table!, field.column!, type as ColType, 'category') };
  return null;
}

/** The grid of visual tiles: click to add (or to change the selected visual), drag onto the canvas. */
export function VisualGallery({ current, onPick, title }: { current?: VisualType; onPick: (t: VisualType) => void; title?: string }) {
  return (
    <div className="space-y-2">
      {title && <div className="text-[11px] font-semibold uppercase tracking-wide text-slate-500">{title}</div>}
      {GALLERY.map(g => (
        <div key={g.name}>
          <div className="mb-1 text-[10px] font-medium uppercase tracking-wide text-slate-400">{g.name}</div>
          <div className="flex flex-wrap gap-1">
            {g.types.map(t => (
              <button type="button" key={t} draggable title={`${VISUAL_LABEL[t]}${current ? '' : ': click to add, or drag onto the page'}`} aria-label={VISUAL_LABEL[t]} aria-pressed={current === t}
                onDragStart={e => { e.dataTransfer.setData(VISUAL_DND, t); e.dataTransfer.effectAllowed = 'copy'; }}
                onClick={() => onPick(t)}
                className={cx('flex h-8 w-8 items-center justify-center rounded border text-slate-600 hover:border-blue-300 hover:bg-blue-50 hover:text-blue-700', current === t ? 'border-blue-500 bg-blue-50 text-blue-700' : 'border-slate-200 bg-white')}>
                {VISUAL_ICON[t]}
              </button>
            ))}
          </div>
        </div>
      ))}
    </div>
  );
}
