import { createContext, useContext } from 'react';
import { useStore } from '../../store/store';
import type { Visual, VisualFilter, ReportPage, Report, FieldRef, ReportTheme } from '../../engine/types';
import { runQuery, type QueryResult, type QueryInput } from '../../engine/query';
import type { Model } from '../../engine/model';
import { useScheduled, computeNow } from './schedule';
import { DEFAULT_THEME } from '../../engine/reportTheme';

/** The colours of the report being shown. */
export const ThemeContext = createContext<ReportTheme>(DEFAULT_THEME);
export const useReportTheme = () => useContext(ThemeContext);

// Validated categorical palette (fixed order; see the dataviz reference palette).
export const PALETTE = ['#2a78d6', '#eb6834', '#1baf7a', '#eda100', '#e87ba4', '#008300', '#4a3aa7', '#e34948'];
export const OTHER_COLOR = '#9ca3af';
export const colorAt = (i: number, override?: string[]) => (override?.[i] ?? (i < PALETTE.length ? PALETTE[i] : OTHER_COLOR));

export const VISUAL_LABEL: Record<Visual['type'], string> = {
  card: 'Card', multiCard: 'Multi-row card', bar: 'Bar chart', column: 'Column chart', stackedBar: 'Stacked bar', stackedColumn: 'Stacked column',
  percentColumn: '100% stacked column', line: 'Line chart', area: 'Area chart', combo: 'Column & line', pie: 'Pie chart', donut: 'Donut chart',
  scatter: 'Scatter chart', waterfall: 'Waterfall', funnel: 'Funnel', gauge: 'Gauge', table: 'Table', matrix: 'Matrix', slicer: 'Slicer', text: 'Text box', treemap: 'Treemap', narrative: 'Smart narrative',
  kpi: 'KPI', decomposition: 'Decomposition tree',
};

/** Chart types that can be split into small multiples. */
export const MULTIPLES_TYPES: Visual['type'][] = ['column', 'bar', 'stackedColumn', 'stackedBar', 'percentColumn', 'line', 'area', 'pie', 'donut'];
export const hasMultiples = (v: Visual) => !!v.multiples && MULTIPLES_TYPES.includes(v.type);

/**
 * Filters that apply to a visual: page filters, a drill-through, other slicers, the selection in
 * another visual (unless this visual is set to ignore it), and its own filters.
 */
export function effectiveFilters(page: ReportPage, v: Visual, cross?: { visualId: string; filters: VisualFilter[] }, drill?: VisualFilter[], report?: Report): VisualFilter[] {
  const out: VisualFilter[] = [...page.filters.filter(f => f.values || f.op), ...(drill ?? [])];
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
  if (cross && cross.visualId !== v.id && v.format.interactions !== 'none') out.push(...cross.filters);
  if (v.type !== 'slicer') for (const f of v.filters) if (f.values || f.op) out.push(f);
  return out;
}

/** What a visual asks of the model, or null when it needs no query. */
export function visualQueryInput(model: Model, v: Visual, filters: VisualFilter[]): QueryInput | null {
  if (v.type === 'slicer' || v.type === 'text' || v.type === 'matrix' || v.type === 'narrative' || v.type === 'decomposition') return null;
  const values = [...v.values, ...(v.type === 'combo' || v.type === 'scatter' || v.type === 'gauge' || v.type === 'card' || v.type === 'kpi' ? v.secondary ?? [] : [])];
  if (!values.length && v.type !== 'table') return null;
  if (v.type === 'table' && !v.category.length && !values.length) return null;
  const needsSeries = ['bar', 'column', 'stackedBar', 'stackedColumn', 'percentColumn', 'line', 'area'].includes(v.type);
  if (v.type === 'kpi') return { category: v.category.slice(0, 1), values, filters, sort: { by: 'category', dir: 'asc' }, maxGroups: 5000 };
  const defaultSort = v.sort ?? defaultSortFor(v, model.columnType(v.category[0] ?? {}));
  const multiples = hasMultiples(v) ? [v.multiples!] : [];
  return {
    category: v.type === 'card' || v.type === 'multiCard' || v.type === 'gauge' ? [] : [...multiples, ...v.category],
    series: needsSeries ? v.series : undefined,
    values, filters, sort: defaultSort, topN: v.topN, maxGroups: 5000,
  };
}

export const visualQueryKey = (v: Visual, filters: VisualFilter[]) => 'q' + JSON.stringify([v.type, v.category, v.series, v.values, v.secondary, v.multiples, v.sort, v.topN, filters]);

/** A visual's result for the current data, worked out by the model (cached per data version). */
export function visualResult(model: Model, gen: number, v: Visual, filters: VisualFilter[]): QueryResult | null {
  const q = visualQueryInput(model, v, filters);
  return q ? computeNow(model, gen, visualQueryKey(v, filters), () => runQuery(model, q)) : null;
}

/**
 * A visual's query result. `undefined` while it is first being worked out (the visual shows a
 * skeleton); after that, the last result stays on screen with `pending` set while filters change.
 */
export function useVisualQuery(v: Visual, filters: VisualFilter[]): { res: QueryResult | null | undefined; pending: boolean } {
  const model = useStore(s => s.model);
  const q = visualQueryInput(model, v, filters);
  const { value, pending } = useScheduled(visualQueryKey(v, filters), () => (q ? runQuery(model, q) : null), !!q);
  if (!q) return { res: null, pending: false };
  return { res: value, pending };
}

export function defaultSortFor(v: Visual, catType: string | null): { by: 'category' | 'value'; dir: 'asc' | 'desc' } {
  if (catType === 'date' || catType === 'number' || v.type === 'line' || v.type === 'area' || v.type === 'waterfall') return { by: 'category', dir: 'asc' };
  if (v.type === 'table' || v.type === 'pie' || v.type === 'donut' || v.type === 'bar' || v.type === 'column' || v.type === 'funnel' || v.type === 'stackedBar' || v.type === 'stackedColumn') return { by: 'value', dir: 'desc' };
  return { by: 'category', dir: 'asc' };
}

/** Which wells a visual type uses. */
export function wellsFor(t: Visual['type']): { category?: string; series?: string; values?: string; secondary?: string; maxCategory?: number; maxValues?: number; maxSecondary?: number } {
  switch (t) {
    case 'card': case 'gauge': return { values: 'Value', maxValues: 1, secondary: t === 'gauge' ? 'Target (optional)' : 'Compare to (optional, e.g. last year or target)', maxSecondary: 1 };
    case 'multiCard': return { values: 'Values' };
    case 'bar': case 'column': case 'stackedBar': case 'stackedColumn': case 'percentColumn': case 'line': case 'area':
      return { category: t === 'bar' || t === 'stackedBar' ? 'Y-axis (categories)' : 'X-axis (categories)', series: 'Legend (split by)', values: 'Values', maxCategory: 1 };
    case 'combo': return { category: 'X-axis', values: 'Column values', secondary: 'Line values', maxCategory: 1 };
    case 'pie': case 'donut': case 'funnel': case 'waterfall': case 'treemap': return { category: 'Categories', values: 'Value', maxCategory: 1, maxValues: 1 };
    case 'scatter': return { category: 'Details (one dot each)', values: 'X-axis value', secondary: 'Y-axis value', maxCategory: 1, maxValues: 1, maxSecondary: 1 };
    case 'table': return { category: 'Columns (group by)', values: 'Values' };
    case 'matrix': return { category: 'Rows', series: 'Columns', values: 'Values' };
    case 'slicer': return { category: 'Field', maxCategory: 1 };
    case 'kpi': return { values: 'Value', maxValues: 1, category: 'Trend axis (a date, e.g. month)', maxCategory: 1, secondary: 'Target (optional)', maxSecondary: 1 };
    case 'decomposition': return { values: 'Analyse', maxValues: 1, category: 'Explain by' };
    case 'text': case 'narrative': return {};
  }
}

export const fieldKey = (f: FieldRef) => JSON.stringify([f.table, f.column, f.measure, f.dateLevel]);
