import { createContext, useContext } from 'react';
import { useStore } from '../../store/store';
import type { Visual, VisualFilter, ReportPage, Report, FieldRef, ReportTheme } from '../../engine/types';
import { runQuery, isActiveFilter, fillDatePeriods, type QueryResult, type QueryInput } from '../../engine/query';
import type { Model } from '../../engine/model';
import { useScheduled, computeNow } from './schedule';
import { DEFAULT_THEME, mix } from '../../engine/reportTheme';
import { useBigVisualQuery } from './bigVisual';

/** The colours of the report being shown. */
export const ThemeContext = createContext<ReportTheme>(DEFAULT_THEME);
export const useReportTheme = () => useContext(ThemeContext);

// Validated categorical palette (fixed order; see the dataviz reference palette).
export const PALETTE = ['#2a78d6', '#eb6834', '#1baf7a', '#eda100', '#e87ba4', '#008300', '#4a3aa7', '#e34948'];
export const OTHER_COLOR = '#9ca3af';
/** The i-th series colour; past the end of the palette it comes round again, lighter then darker, as Power BI does (never a grey that reads as "Other"). */
export const colorAt = (i: number, override?: string[]) => {
  const pal = override?.length ? override : PALETTE;
  const base = pal[i % pal.length];
  const round = Math.floor(i / pal.length);
  return round === 0 ? base : mix(base, round % 2 ? '#ffffff' : '#000000', Math.min(0.6, 0.3 + 0.1 * Math.floor((round - 1) / 2)));
};

export const VISUAL_LABEL: Record<Visual['type'], string> = {
  card: 'Card', multiCard: 'Multi-row card', bar: 'Bar chart', column: 'Column chart', stackedBar: 'Stacked bar', stackedColumn: 'Stacked column',
  percentColumn: '100% stacked column', line: 'Line chart', area: 'Area chart', combo: 'Column & line', pie: 'Pie chart', donut: 'Donut chart',
  scatter: 'Scatter chart', waterfall: 'Waterfall', funnel: 'Funnel', gauge: 'Gauge', table: 'Table', matrix: 'Matrix', slicer: 'Slicer', text: 'Text box', treemap: 'Treemap', narrative: 'Smart narrative',
  kpi: 'KPI', decomposition: 'Decomposition tree',
  filledMap: 'Filled map', map: 'Bubble map', sankey: 'Sankey diagram', gantt: 'Gantt chart', boxPlot: 'Box plot', histogram: 'Histogram',
  heatmap: 'Highlight table', bullet: 'Bullet chart', radar: 'Radar chart', ribbon: 'Ribbon chart', keyInfluencers: 'Key influencers', qa: 'Q&A', button: 'Button', image: 'Image', shape: 'Shape',
  python: 'Python visual', rScript: 'R script visual',
  percentBar: '100% stacked bar', stackedArea: 'Stacked area', percentArea: '100% stacked area', comboStacked: 'Line & stacked column', goals: 'Goals scorecard',
  dial: 'MeeDial speedometer', wordCloud: 'MeeWords word cloud', tornado: 'MeeTornado', sunburst: 'MeeHalo sunburst', chord: 'MeeLinks chord diagram', candlestick: 'MeeCandle candlestick',
  calendar: 'MeeCalendar heatmap', pareto: 'MeePareto', controlChart: 'MeeSPC control chart', dumbbell: 'MeeDumbbell', lollipop: 'MeeLollipop', radialBar: 'MeeOrbit radial bar',
  waffle: 'MeeWaffle', liquid: 'MeeFill gauge', marimekko: 'MeeMosaic', slope: 'MeeSlope', bubbles: 'MeeBubbles', bump: 'MeeBump',
  stream: 'MeeStream streamgraph', rose: 'MeeRose chart', icicle: 'MeeIcicle', parallel: 'MeeParallel coordinates', quadrant: 'MeeQuadrant', beeswarm: 'MeeSwarm beeswarm',
  plugin: 'Plug-in visual',
};

/** Visual types whose second value well is part of the query (targets, Y values, end dates, coordinates). */
export const usesSecondary = (t: Visual['type']) => ['combo', 'comboStacked', 'scatter', 'gauge', 'card', 'kpi', 'bullet', 'gantt', 'map', 'goals', 'dial', 'liquid', 'tornado'].includes(t);
/** Charts that drill through several fields on their axis the way Power BI does (one level shown at a time). */
export const LEVEL_DRILL: Visual['type'][] = ['bar', 'column', 'stackedBar', 'stackedColumn', 'percentColumn', 'percentBar', 'line', 'area', 'stackedArea', 'percentArea', 'combo', 'comboStacked', 'pie', 'donut', 'treemap', 'funnel', 'waterfall', 'ribbon'];
/** Joins the keys of an expanded axis (Market and Region shown together) into one category key. */
export const LEVEL_SEP = '\u0001';
/** Visuals whose points show extra values on hover (the Tooltips well). */
export const TOOLTIP_TYPES: Visual['type'][] = ['filledMap', 'map', 'bar', 'column', 'stackedBar', 'stackedColumn', 'percentColumn', 'percentBar', 'line', 'area', 'stackedArea', 'percentArea', 'combo', 'comboStacked', 'scatter'];
/** Every value a visual's query asks for, in order: values, then the second well, the bubble size, then tooltips. */
export const queryValues = (v: Visual): FieldRef[] => [...v.values, ...(usesSecondary(v.type) ? v.secondary ?? [] : []), ...(v.type === 'scatter' && v.size ? [v.size] : []), ...(TOOLTIP_TYPES.includes(v.type) ? v.tooltips ?? [] : [])];
/** Visual types that read every row instead of a total per group: they have no grouped query. */
export const ROW_VISUALS: Visual['type'][] = ['boxPlot', 'histogram', 'keyInfluencers', 'qa'];

/** Chart types that can be split into small multiples. */
export const MULTIPLES_TYPES: Visual['type'][] = ['column', 'bar', 'stackedColumn', 'stackedBar', 'percentColumn', 'percentBar', 'line', 'area', 'stackedArea', 'percentArea', 'pie', 'donut'];
export const hasMultiples = (v: Visual) => !!v.multiples && MULTIPLES_TYPES.includes(v.type);

/** Charts that can highlight a click in another visual: one bar per category, drawn full and dimmed. */
export const HIGHLIGHT_TYPES: Visual['type'][] = ['bar', 'column'];
/** This visual highlights clicks in other visuals instead of being filtered by them (others fall back to filtering). */
export const highlights = (v: Visual) => v.format.interactions === 'highlight' && HIGHLIGHT_TYPES.includes(v.type) && !v.series && v.values.length <= 1 && !hasMultiples(v);

/**
 * Filters that apply to a visual: report filters (all pages), page filters, a drill-through, other
 * slicers, the selection in another visual (unless this visual is set to ignore or highlight it), and its own filters.
 */
export function effectiveFilters(page: ReportPage, v: Visual, cross?: { visualId: string; filters: VisualFilter[] }, drill?: VisualFilter[], report?: Report): VisualFilter[] {
  const out: VisualFilter[] = [...(report?.filters ?? []).filter(isActiveFilter), ...page.filters.filter(isActiveFilter), ...(drill ?? [])];
  for (const other of page.visuals) {
    if (other.id === v.id || other.type !== 'slicer') continue;
    for (const f of other.filters) if (f.values || f.op) out.push(f);
  }
  // slicers set to filter every page reach the pages they are not on
  if (report) for (const p of report.pages) {
    if (p.id === page.id) continue;
    for (const other of p.visuals) {
      if (other.type !== 'slicer' || !other.format.allPages || other.id === v.id) continue;
      if (other.format.syncGroup && page.visuals.some(x => x.type === 'slicer' && x.format.syncGroup === other.format.syncGroup)) continue;
      for (const f of other.filters) if (f.values || f.op) out.push(f);
    }
  }
  if (cross && cross.visualId !== v.id && v.format.interactions !== 'none' && !highlights(v)) out.push(...cross.filters);
  if (v.type !== 'slicer') for (const f of v.filters) if (isActiveFilter(f)) out.push(f);
  return out;
}

/** What a visual asks of the model, or null when it needs no query. */
export function visualQueryInput(model: Model, v: Visual, filters: VisualFilter[]): QueryInput | null {
  if (v.type === 'slicer' || v.type === 'text' || v.type === 'image' || v.type === 'shape' || v.type === 'matrix' || v.type === 'narrative' || v.type === 'decomposition' || ROW_VISUALS.includes(v.type)) return null;
  const values = queryValues(v);
  if (v.type === 'gantt' || v.type === 'map' || v.type === 'filledMap') return extraQueryInput(model, v, values, filters);
  // a Python visual gets one row per distinct combination of its columns, as Power BI's `dataset`
  if (v.type === 'python') return v.category.length || v.values.length ? { category: v.category, values: v.values, filters, sort: { by: 'category', dir: 'asc' }, maxGroups: 150_000 } : null;
  if (v.type === 'rScript') return null;
  if (v.type === 'wordCloud' && !values.length && v.category[0]?.table && v.category[0]?.column) values.push({ table: v.category[0].table, column: v.category[0].column, agg: 'count', label: 'Count' });
  if (!values.length && v.type !== 'table') return null;
  const mee = meeQueryInput(model, v, values, filters);
  if (mee !== undefined) return mee;
  if (v.type === 'table' && !v.category.length && !values.length) return null;
  const needsSeries = ['bar', 'column', 'stackedBar', 'stackedColumn', 'percentColumn', 'percentBar', 'line', 'area', 'stackedArea', 'percentArea', 'comboStacked', 'scatter', 'heatmap', 'ribbon', 'radar', 'marimekko'].includes(v.type);
  if (v.type === 'kpi') return { category: v.category.slice(0, 1), values, filters, sort: { by: 'category', dir: 'asc' }, maxGroups: 5000 };
  const defaultSort = v.sort ?? defaultSortFor(v, model.columnType(v.category[0] ?? {}));
  const multiples = hasMultiples(v) ? [v.multiples!] : [];
  return {
    category: v.type === 'card' || v.type === 'multiCard' || v.type === 'gauge' ? [] : [...multiples, ...v.category],
    series: needsSeries ? v.series : undefined,
    values, filters, sort: defaultSort, topN: v.topN, maxGroups: 5000,
  };
}

/** The query behind a MeeVisual; undefined for other visuals (they use the general query). */
/** A plain date on a MeeVisual's axis groups by day, so it reads as 15-Jan-2024 and not as a serial number. Filters from clicks use the same field. */
export function meeDayField(model: Model, f: FieldRef): FieldRef {
  return f.column && !f.dateLevel && model.columnType(f) === 'date' ? { ...f, dateLevel: 'day' } : f;
}

function meeQueryInput(model: Model, v0: Visual, values: FieldRef[], filters: VisualFilter[]): QueryInput | null | undefined {
  const base = { values, filters, maxGroups: 5000 };
  const v = { ...v0, category: v0.category.map(f => meeDayField(model, f)) };
  switch (v.type) {
    case 'dial': case 'liquid': return { ...base, category: [] };
    case 'sunburst': case 'icicle': case 'chord': return v.category.length >= (v.type === 'chord' ? 2 : 1) ? { ...base, category: v.category.slice(0, v.type === 'chord' ? 2 : 4), sort: { by: 'value', dir: 'desc' }, maxGroups: 3000 } : null;
    case 'calendar': {
      const cat = v.category[0];
      if (!cat || model.columnType(cat) !== 'date') return null;
      return { ...base, category: [{ ...cat, dateLevel: 'day' }], sort: { by: 'category', dir: 'asc' }, maxGroups: 3700 };
    }
    case 'candlestick': case 'controlChart': return v.category.length ? { ...base, category: v.category.slice(0, 1), sort: v.sort ?? { by: 'category', dir: 'asc' }, topN: v.topN } : null;
    case 'pareto': return v.category.length ? { ...base, category: v.category.slice(0, 1), sort: { by: 'value', dir: 'desc' }, topN: v.topN } : null;
    case 'wordCloud': case 'bubbles': case 'waffle': case 'radialBar': return v.category.length ? { ...base, category: v.category.slice(0, 1), sort: { by: 'value', dir: 'desc' }, topN: v.topN, maxGroups: 2000 } : null;
    case 'rose': return v.category.length ? { ...base, category: v.category.slice(0, 1), sort: v.sort ?? { by: 'category', dir: 'asc' }, topN: v.topN, maxGroups: 60 } : null;
    case 'parallel': case 'quadrant': case 'beeswarm': return v.category.length ? { ...base, category: v.category.slice(0, 1), sort: v.sort ?? { by: 'value', dir: 'desc' }, topN: v.topN, maxGroups: 2000 } : null;
    case 'stream': return v.category.length && v.series ? { ...base, category: [v0.category[0].column && !v0.category[0].dateLevel && model.columnType(v0.category[0]) === 'date' ? { ...v0.category[0], dateLevel: 'yearMonth' } : v.category[0]], series: v.series, sort: { by: 'category', dir: 'asc' }, maxGroups: 5000 } : null;
    case 'tornado': case 'dumbbell': case 'slope': case 'lollipop': return v.category.length ? { ...base, category: v.category.slice(0, 1), sort: v.sort ?? { by: 'value', dir: 'desc' }, topN: v.topN } : null;
    // a plain date groups by month here: ranks by day are noise
    case 'bump': return v.category.length && v.series ? { ...base, category: [v0.category[0].column && !v0.category[0].dateLevel && model.columnType(v0.category[0]) === 'date' ? { ...v0.category[0], dateLevel: 'yearMonth' } : v.category[0]], series: v.series, sort: { by: 'category', dir: 'asc' }, maxGroups: 5000 } : null;
    default: return undefined;
  }
}

/** Gantt bars start at the earliest start date and end at the latest end; bubble maps without a location group by their coordinates. */
function extraQueryInput(model: Model, v: Visual, values: FieldRef[], filters: VisualFilter[]): QueryInput | null {
  if (v.type === 'gantt') {
    if (!v.category.length || values.length < 2) return null;
    const asDate = (f: FieldRef, agg: 'min' | 'max'): FieldRef => (f.measure || model.columnType(f) !== 'date' || f.agg === 'min' || f.agg === 'max' ? f : { ...f, agg });
    return { category: v.category.slice(0, 1), series: v.series, values: [asDate(values[0], 'min'), asDate(values[1], 'max')], filters, sort: v.sort ?? { by: 'value', dir: 'asc' }, topN: v.topN, maxGroups: 2000 };
  }
  const [lat, lon] = v.secondary ?? [];
  const coords = v.type === 'map' && !!(lat?.column && lon?.column);
  const size = v.values.slice(0, 1);
  if (!v.category.length && !coords) return null;
  // a location on its own is enough: every place is drawn the same (filled map) or as a small dot
  const avg = (f: FieldRef): FieldRef => (f.measure ? f : { table: f.table, column: f.column, agg: 'avg' });
  const anchor = v.category[0] ?? lat;
  // values: the size (or a row count, which keeps every place in the result), then latitude and longitude, then the tooltips
  return {
    category: v.category.length ? v.category.slice(0, 1) : [{ table: lat.table, column: lat.column }, { table: lon.table, column: lon.column }],
    series: v.series,
    values: [...(size.length ? size : [{ table: anchor.table, column: anchor.column, agg: 'count' as const }]), ...(coords ? [avg(lat), avg(lon)] : []), ...(v.tooltips ?? [])],
    filters, sort: size.length ? { by: 'value', dir: 'desc' } : { by: 'category', dir: 'asc' }, topN: size.length ? v.topN : undefined, maxGroups: 5000,
  };
}

export const visualQueryKey = (v: Visual, filters: VisualFilter[]) => 'q' + JSON.stringify([v.type, v.category, v.series, v.values, v.secondary, v.size, v.tooltips, v.multiples, v.sort, v.topN, filters]);

/** A visual's result for the current data, worked out by the model (cached per data version). */
export function visualResult(model: Model, gen: number, v: Visual, filters: VisualFilter[]): QueryResult | null {
  const q = visualQueryInput(model, v, filters);
  return q ? computeNow(model, gen, visualQueryKey(v, filters), () => withGaps(v, runQuery(model, q))) : null;
}

/** Line and area charts by month, quarter or year show the periods with no rows as gaps. */
export function withGaps(v: Visual, res: QueryResult): QueryResult {
  if (!['line', 'area', 'stackedArea', 'percentArea', 'combo', 'comboStacked'].includes(v.type) || v.category.length !== 1 || hasMultiples(v)) return res;
  if (v.sort && v.sort.by !== 'category') return res;
  return fillDatePeriods(res, v.category[0].dateLevel);
}

/**
 * A visual's query result. `undefined` while it is first being worked out (the visual shows a
 * skeleton); after that, the last result stays on screen with `pending` set while filters change.
 */
export function useVisualQuery(v: Visual, filters: VisualFilter[]): { res: QueryResult | null | undefined; pending: boolean } {
  const model = useStore(s => s.model);
  const q = visualQueryInput(model, v, filters);
  // a visual on a big table runs in DuckDB
  const big = useBigVisualQuery(q, visualQueryKey(v, filters));
  const { value, pending } = useScheduled(visualQueryKey(v, filters), () => (q ? withGaps(v, runQuery(model, q)) : null), !!q && !big.active);
  if (!q) return { res: null, pending: false };
  if (big.active) return { res: big.res ? withGaps(v, big.res) : big.res, pending: big.pending };
  return { res: value, pending };
}

export function defaultSortFor(v: Visual, catType: string | null): { by: 'category' | 'value'; dir: 'asc' | 'desc' } {
  if (catType === 'date' || catType === 'number' || v.type === 'line' || v.type === 'area' || v.type === 'waterfall') return { by: 'category', dir: 'asc' };
  if (v.type === 'table' || v.type === 'pie' || v.type === 'donut' || v.type === 'bar' || v.type === 'column' || v.type === 'funnel' || v.type === 'stackedBar' || v.type === 'stackedColumn' || v.type === 'sankey' || v.type === 'bullet' || v.type === 'filledMap') return { by: 'value', dir: 'desc' };
  return { by: 'category', dir: 'asc' };
}

/** Which wells a visual type uses. */
export function wellsFor(t: Visual['type']): { category?: string; series?: string; values?: string; secondary?: string; maxCategory?: number; maxValues?: number; maxSecondary?: number } {
  switch (t) {
    case 'card': case 'gauge': return { values: 'Value', maxValues: 1, secondary: t === 'gauge' ? 'Target (optional)' : 'Compare to (optional, e.g. last year or target)', maxSecondary: 1 };
    case 'multiCard': return { values: 'Values' };
    case 'bar': case 'column': case 'stackedBar': case 'stackedColumn': case 'percentColumn': case 'line': case 'area':
      return { category: t === 'bar' || t === 'stackedBar' ? 'Y-axis (categories)' : 'X-axis (categories)', series: 'Legend (split by)', values: 'Values', maxCategory: 1 };
    case 'percentBar': case 'stackedArea': case 'percentArea':
      return { category: t === 'percentBar' ? 'Y-axis (categories)' : 'X-axis (categories)', series: 'Legend (split by)', values: 'Values', maxCategory: 1 };
    case 'combo': return { category: 'X-axis', values: 'Column values', secondary: 'Line values', maxCategory: 1 };
    case 'comboStacked': return { category: 'X-axis', series: 'Column legend (stacks)', values: 'Column values', secondary: 'Line values', maxCategory: 1 };
    case 'goals': return { category: 'Goal (one row each, optional)', values: 'Value', secondary: 'Target', maxCategory: 1, maxValues: 1, maxSecondary: 1 };
    case 'pie': case 'donut': case 'funnel': case 'waterfall': case 'treemap': return { category: 'Categories', values: 'Value', maxCategory: 1, maxValues: 1 };
    case 'scatter': return { category: 'Details (one dot each)', series: 'Legend (colour by)', values: 'X-axis value', secondary: 'Y-axis value', maxCategory: 1, maxValues: 1, maxSecondary: 1 };
    case 'table': return { category: 'Columns (group by)', values: 'Values' };
    case 'matrix': return { category: 'Rows', series: 'Columns', values: 'Values' };
    case 'slicer': return { category: 'Field', maxCategory: 1 };
    case 'kpi': return { values: 'Value', maxValues: 1, category: 'Trend axis (a date, e.g. month)', maxCategory: 1, secondary: 'Target (optional)', maxSecondary: 1 };
    case 'decomposition': return { values: 'Analyse', maxValues: 1, category: 'Explain by' };
    case 'filledMap': return { category: 'Location (countries, states, provinces or cities)', series: 'Legend (colour by, e.g. Segment)', values: 'Values: shade by (e.g. Sales)', maxCategory: 1, maxValues: 1 };
    case 'map': return { category: 'Location (countries, states, provinces, cities) or details', series: 'Legend (colour by, e.g. Segment)', values: 'Bubble size (e.g. Sales)', maxCategory: 1, maxValues: 1 };
    case 'sankey': return { category: 'Source, then destination (two or more fields)', values: 'Weight', maxCategory: 4, maxValues: 1 };
    case 'gantt': return { category: 'Task', series: 'Colour by (optional)', values: 'Start date', secondary: 'End date', maxCategory: 1, maxValues: 1, maxSecondary: 1 };
    case 'boxPlot': return { category: 'Group by (optional)', values: 'Value (a number column)', maxCategory: 1, maxValues: 1 };
    case 'histogram': return { values: 'Value (a number column)', maxValues: 1 };
    case 'heatmap': return { category: 'Rows', series: 'Columns', values: 'Values', maxCategory: 1 };
    case 'bullet': return { category: 'Categories (optional)', values: 'Actual', secondary: 'Target', maxCategory: 1, maxValues: 1, maxSecondary: 1 };
    case 'radar': return { category: 'Axis (categories)', series: 'Legend (split by)', values: 'Values', maxCategory: 1 };
    case 'ribbon': return { category: 'X-axis (often a date)', series: 'Legend (ranked in each column)', values: 'Value', maxCategory: 1, maxValues: 1 };
    case 'keyInfluencers': return { values: 'Analyse (a column)', maxValues: 1, category: 'Explain by' };
    case 'python': case 'rScript': case 'plugin': return { category: 'Values (columns, one dataset column each)', values: 'Values (summarised)' };
    case 'dial': case 'liquid': return { values: 'Value', maxValues: 1, secondary: 'Target or maximum (optional)', maxSecondary: 1 };
    case 'wordCloud': return { category: 'Words', values: 'Size (optional: rows are counted)', maxCategory: 1, maxValues: 1 };
    case 'tornado': return { category: 'Categories', values: 'Left value', secondary: 'Right value', maxCategory: 1, maxValues: 1, maxSecondary: 1 };
    case 'sunburst': return { category: 'Levels, outside last (up to four)', values: 'Size', maxCategory: 4, maxValues: 1 };
    case 'chord': return { category: 'From, then to (two fields)', values: 'Weight', maxCategory: 2, maxValues: 1 };
    case 'candlestick': return { category: 'Period (often a date)', values: 'Open, high, low, close (four values)', maxCategory: 1, maxValues: 4 };
    case 'calendar': return { category: 'Date', values: 'Value', maxCategory: 1, maxValues: 1 };
    case 'pareto': case 'lollipop': case 'radialBar': case 'waffle': case 'bubbles': return { category: 'Categories', values: 'Value', maxCategory: 1, maxValues: 1 };
    case 'controlChart': return { category: 'X-axis (often a date)', values: 'Value', maxCategory: 1, maxValues: 1 };
    case 'stream': return { category: 'X-axis (periods)', series: 'Legend (the layers)', values: 'Value', maxCategory: 1, maxValues: 1 };
    case 'rose': return { category: 'Slices (months, weekdays, categories)', values: 'Value', maxCategory: 1, maxValues: 1 };
    case 'icicle': return { category: 'Levels, left to right (up to four)', values: 'Size', maxCategory: 4, maxValues: 1 };
    case 'parallel': return { category: 'Items (one line each)', values: 'Values (two to eight, one axis each)', maxCategory: 1, maxValues: 8 };
    case 'quadrant': return { category: 'Items (one dot each)', values: 'Across, up, then dot size (optional)', maxCategory: 1, maxValues: 3 };
    case 'beeswarm': return { category: 'Items (one dot each)', values: 'Value', maxCategory: 1, maxValues: 1 };
    case 'bump': return { category: 'X-axis (periods)', series: 'Legend (the things to rank)', values: 'Value to rank by', maxCategory: 1, maxValues: 1 };
    case 'dumbbell': case 'slope': return { category: 'Categories', values: t === 'slope' ? 'Before and after (two values)' : 'Start and end (two values)', maxCategory: 1, maxValues: 2 };
    case 'marimekko': return { category: 'Columns (width)', series: 'Split by (stacks)', values: 'Value', maxCategory: 1, maxValues: 1 };
    case 'text': case 'narrative': case 'qa': case 'button': case 'image': case 'shape': return {};
  }
}

export const fieldKey = (f: FieldRef) => JSON.stringify([f.table, f.column, f.measure, f.dateLevel]);

/**
 * A visual without an axis field whose values are the points on its axis (a bridge of Opening, Drawals,
 * Repayments and Closing; Q1 to Q4 columns of the same figure): the single row of totals is turned into one
 * row per value (or per period of a periods × series grid), so the chart draws them side by side in order.
 */
export function valuesOnAxis(v: Visual, res: QueryResult, labelOf: (f: FieldRef) => string): { v: Visual; res: QueryResult } | null {
  if (!v.format.valuesAxis || v.category.length || v.series || !v.values.length) return null;
  const totals = res.rows[0]?.values ?? res.totals;
  const grid = v.format.valueGrid;
  const S = grid?.series.length ? grid.series.length : 1;
  const periods = grid?.periods.length ? grid.periods : v.values.map(labelOf);
  const P = Math.min(periods.length, Math.floor(v.values.length / S));
  const rows = Array.from({ length: P }, (_, i) => ({ keys: [{ key: `p${i}`, label: periods[i], sort: i }], values: Array.from({ length: S }, (_, s) => totals[i * S + s] ?? null) }));
  const values = grid?.series.length ? v.values.slice(0, S).map((f, s) => ({ ...f, label: grid.series[s] })) : [{ ...v.values[0], label: v.title || labelOf(v.values[0]) }];
  const sums = values.map((_, s) => rows.reduce((a, r) => a + (typeof r.values[s] === 'number' ? (r.values[s] as number) : 0), 0));
  return { v: { ...v, values, sort: undefined, topN: undefined }, res: { ...res, rows, totals: sums, seriesKeys: [] } };
}
