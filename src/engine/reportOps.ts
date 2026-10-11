// Report interactions that do not depend on the screen: cross-filter selection, synced slicers,
// drill-through targets, small multiples, the play axis and the decomposition tree.

import type { FieldRef, Report, ReportPage, Visual, VisualFilter, Value } from './types';
import type { Model, CatKey } from './model';
import { BLANK_KEY } from './model';
import { runQuery, type QueryInput, type QueryResult, type QueryRow } from './query';

export interface Selection { visualId: string; filters: { field: FieldRef; values: string[] }[] }

/**
 * Click on a data point. A plain click selects only that point (or clears it when it was the only
 * one selected); Ctrl or Cmd adds or removes it from the selection, like Power BI.
 */
export function toggleSelection(cur: Selection | undefined, visualId: string, field: FieldRef, key: string, multi: boolean): Selection | undefined {
  const mine = cur?.visualId === visualId && cur.filters.length === 1 ? new Set(cur.filters[0].values) : new Set<string>();
  if (multi) {
    if (mine.has(key)) mine.delete(key); else mine.add(key);
    return mine.size ? { visualId, filters: [{ field, values: [...mine] }] } : undefined;
  }
  if (mine.size === 1 && mine.has(key)) return undefined;
  return { visualId, filters: [{ field, values: [key] }] };
}

const sameColumn = (a: FieldRef, b: FieldRef) => !!a.column && !!b.column && a.table === b.table && a.column.toLowerCase() === b.column.toLowerCase();

/** Give every slicer in the same sync group (on any page of the report) the same selection. */
export function syncSlicers(report: Report, visualId: string, filters: VisualFilter[]): Report {
  let group: string | undefined;
  for (const p of report.pages) for (const v of p.visuals) if (v.id === visualId) group = v.format.syncGroup;
  return {
    ...report,
    pages: report.pages.map(p => ({
      ...p,
      visuals: p.visuals.map(v => (v.id === visualId || (group && v.type === 'slicer' && v.format.syncGroup === group) ? { ...v, filters } : v)),
    })),
  };
}

/** Copy a synced slicer onto every page that does not already have one from its group. */
export function addSlicerToAllPages(report: Report, visualId: string, newId: () => string): { report: Report; added: number } {
  let src: Visual | undefined;
  for (const p of report.pages) for (const v of p.visuals) if (v.id === visualId) src = v;
  if (!src) return { report, added: 0 };
  const group = src.format.syncGroup ?? syncGroupFor(src);
  let added = 0;
  const pages = report.pages.map(p => {
    if (p.tooltip) return p;
    const has = p.visuals.some(v => v.id === visualId || (v.type === 'slicer' && v.format.syncGroup === group));
    const visuals = p.visuals.map(v => (v.id === visualId ? { ...v, format: { ...v.format, syncGroup: group } } : v));
    if (has) return { ...p, visuals };
    added++;
    return { ...p, visuals: [...visuals, { ...src!, id: newId(), format: { ...src!.format, syncGroup: group } }] };
  });
  return { report: { ...report, pages }, added };
}

/** A copy of a visual on every other page, at the same place (a heading card, a chart every page should show). */
export function copyVisualToAllPages(report: Report, visualId: string, newId: () => string): { report: Report; added: number } {
  let src: Visual | undefined;
  for (const p of report.pages) for (const v of p.visuals) if (v.id === visualId) src = v;
  if (!src) return { report, added: 0 };
  if (src.type === 'slicer') return addSlicerToAllPages(report, visualId, newId);
  const same = (v: Visual) => v.type === src!.type && JSON.stringify([v.category, v.values, v.series, v.filters]) === JSON.stringify([src!.category, src!.values, src!.series, src!.filters]);
  let added = 0;
  const pages = report.pages.map(p => {
    if (p.tooltip || p.visuals.some(v => v.id === visualId || same(v))) return p;
    added++;
    return { ...p, visuals: [...p.visuals, { ...src!, id: newId() }] };
  });
  return { report: { ...report, pages }, added };
}

export const syncGroupFor = (v: Visual) => {
  const f = v.category[0];
  return f ? `${f.table ?? ''}:${(f.column ?? f.measure ?? '').toLowerCase()}:${f.dateLevel ?? ''}` : v.id;
};

/** Pages a data point can drill through to: pages whose drill-through field is the clicked field. */
export function drillTargets(model: Model | null, report: Report, fromPageId: string, field: FieldRef): ReportPage[] {
  return report.pages.filter(p => p.id !== fromPageId && (p.drillThrough ?? []).some(d => {
    if (sameColumn(d, field)) return true;
    // the same column name on a related table (Orders[Region] and Regions[Region])
    if (!model || !d.column || !field.column || !d.table || !field.table) return false;
    if (d.column.toLowerCase() !== field.column.toLowerCase()) return false;
    return model.reachable(field.table).has(d.table) || model.reachable(d.table).has(field.table);
  }));
}

/** One panel of a small-multiples chart. */
export interface MultiplePanel { key: CatKey; res: QueryResult; total: number }

/**
 * Split a query grouped by [multiples field, axis field] into one result per multiples value.
 * Panels are ordered by their total (largest first), and capped so the charts stay readable.
 */
export function splitMultiples(res: QueryResult, max = 12): { panels: MultiplePanel[]; hidden: number; yMax: number; yMin: number } {
  const map = new Map<string, { key: CatKey; rows: QueryRow[]; total: number }>();
  for (const r of res.rows) {
    const k = r.keys[0];
    if (!k) continue;
    let g = map.get(k.key);
    if (!g) { g = { key: k, rows: [], total: 0 }; map.set(k.key, g); }
    g.rows.push({ ...r, keys: r.keys.slice(1) });
    const x = r.values[0];
    if (typeof x === 'number') g.total += x;
  }
  const all = [...map.values()].sort((a, b) => b.total - a.total);
  const kept = all.slice(0, max);
  // shared axis: the largest (stacked) value in any panel, so the panels compare fairly
  let yMax = 0, yMin = 0;
  for (const g of kept) {
    const stack = new Map<string, number>();
    for (const r of g.rows) {
      const ck = r.keys.map(k => k.key).join('\u0001');
      for (const x of r.values) if (typeof x === 'number') { yMax = Math.max(yMax, x); yMin = Math.min(yMin, x); }
      const x0 = r.values[0];
      if (r.series && typeof x0 === 'number') { const s = (stack.get(ck) ?? 0) + x0; stack.set(ck, s); yMax = Math.max(yMax, s); }
    }
  }
  return {
    panels: kept.map(g => {
      const seen = new Set<string>();
      const seriesKeys = res.seriesKeys.filter(sk => g.rows.some(r => r.series?.key === sk.key) && !seen.has(sk.key) && seen.add(sk.key));
      return { key: g.key, total: g.total, res: { rows: g.rows, totals: [g.total], seriesKeys } };
    }),
    hidden: Math.max(0, all.length - kept.length),
    yMax, yMin,
  };
}

// ── Decomposition tree ─────────────────────────────────────────────────────

export interface TreeNode { key: string; label: string; value: number }
export interface TreeLevel { dim: number; field: FieldRef; nodes: TreeNode[]; selected?: string; more: number }

const num = (v: Value) => (typeof v === 'number' && isFinite(v) ? v : 0);

/** Values of one field under the filters, largest first. */
function split(model: Model, value: FieldRef, field: FieldRef, filters: VisualFilter[], max: number): { nodes: TreeNode[]; more: number } | null {
  const res = runQuery(model, { category: [field], values: [value], filters, sort: { by: 'value', dir: 'desc' } });
  if (res.error) return null;
  const nodes = res.rows.map(r => ({ key: r.keys[0]?.key ?? '', label: r.keys[0]?.label ?? '', value: num(r.values[0]) }));
  return { nodes: nodes.slice(0, max), more: Math.max(0, nodes.length - max) };
}

/** Filters that select a path through the tree (each chosen node on the way down). */
export function treeFilters(dims: FieldRef[], path: { dim: number; key?: string }[]): VisualFilter[] {
  return path.filter(p => p.key !== undefined && dims[p.dim]).map(p => ({ field: dims[p.dim], values: [p.key!] }));
}

/**
 * The expanded levels of a decomposition tree. Each step in the path splits the node selected
 * one level up by a field; a step whose key is set also selects a node to split further.
 */
export function treeLevels(model: Model, value: FieldRef, dims: FieldRef[], filters: VisualFilter[], path: { dim: number; key?: string }[], max = 12): { total: number; levels: TreeLevel[] } {
  const total = num(runQuery(model, { category: [], values: [value], filters }).totals[0] ?? null);
  const levels: TreeLevel[] = [];
  const f = [...filters];
  for (const step of path) {
    const field = dims[step.dim];
    if (!field) break;
    const s = split(model, value, field, f, 100000);
    if (!s) break;
    const nodes = s.nodes.slice(0, max);
    // a chosen node outside the top ones (a "low value" split) is still shown, at the end
    const chosen = step.key !== undefined ? s.nodes.find(n => n.key === step.key) : undefined;
    if (chosen && !nodes.includes(chosen)) nodes.push(chosen);
    const selected = chosen?.key;
    levels.push({ dim: step.dim, field, nodes, selected, more: s.nodes.length - nodes.length });
    if (selected === undefined) break;
    f.push({ field, values: [selected] });
  }
  return { total, levels };
}

/**
 * The field that best explains a high (or low) value under the current node: the one whose
 * largest (or smallest) group stands furthest from the average group.
 */
export function bestSplit(model: Model, value: FieldRef, dims: FieldRef[], used: number[], filters: VisualFilter[], mode: 'high' | 'low'): { dim: number; key: string } | null {
  let best: { dim: number; key: string; score: number } | null = null;
  dims.forEach((field, dim) => {
    if (used.includes(dim)) return;
    const s = split(model, value, field, filters, 1000);
    if (!s || s.nodes.length < 2) return;
    const avg = s.nodes.reduce((a, n) => a + n.value, 0) / s.nodes.length;
    const pick = mode === 'high' ? s.nodes[0] : s.nodes[s.nodes.length - 1];
    const spread = Math.abs(avg) || 1;
    const score = (mode === 'high' ? pick.value - avg : avg - pick.value) / spread;
    if (!best || score > best.score) best = { dim, key: pick.key, score };
  });
  const b = best as { dim: number; key: string; score: number } | null;
  return b ? { dim: b.dim, key: b.key } : null;
}

/** Visuals that can animate along a play axis, like Power BI's scatter play axis. */
export const PLAY_TYPES: Visual['type'][] = ['scatter', 'column', 'bar', 'stackedColumn', 'stackedBar', 'percentColumn', 'pie', 'donut', 'treemap', 'filledMap', 'map', 'funnel', 'card', 'multiCard', 'gauge', 'table'];

/** The query for a play axis's frames: each value of the field, in order. */
export function playQuery(field: FieldRef, filters: VisualFilter[]): QueryInput {
  return { category: [field], values: [{ table: field.table, column: field.column, agg: 'count' }], filters: filters.filter(f => !sameField(f.field, field)), sort: { by: 'category', dir: 'asc' }, maxGroups: 5000 };
}

/** The frames of a play axis, blanks left out. */
export function playFrames(res: QueryResult | null | undefined): CatKey[] {
  return (res?.rows ?? []).map(r => r.keys[0]).filter(k => k && k.key !== BLANK_KEY);
}

/** The filter that shows one frame of the play axis. */
export function playFilter(field: FieldRef, key: string): VisualFilter {
  return { field, values: [key] };
}

function sameField(a: FieldRef, b: FieldRef) {
  return a.table === b.table && a.column === b.column && (a.dateLevel ?? '') === (b.dateLevel ?? '');
}
