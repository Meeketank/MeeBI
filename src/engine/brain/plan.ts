// The "brain" plan: what a request means, written as a small JSON plan that MeeBI's own engine
// carries out. The plan names columns by their headings only. It is made either from what MeeBI
// has learned before (see learn.ts) or by Gemini on the server (api/plan.ts), which is shown the
// request and the table and column headings with their types. Never a value from the data.

import type { Agg, DateLevel, VisualType } from '../types';

// ── the outline of the data sent to the planner ──────────────────────────────

export interface SchemaColumn { name: string; type: 'number' | 'text' | 'date' | 'bool' }
export interface SchemaTable { name: string; columns: SchemaColumn[] }
export interface BrainSchema { tables: SchemaTable[] }

export const SCHEMA_LIMITS = { tables: 8, columns: 80, name: 60, request: 2000 };

const clip = (s: string, n: number) => (s.length > n ? s.slice(0, n) : s);

/**
 * Only what the planner needs: table and column headings and each column's type. Anything else
 * (values, counts, samples) is dropped here, on the server as well as in the app, so no data can
 * reach the planner even if a client sends it.
 */
export function trimSchema(s: BrainSchema): BrainSchema {
  return {
    tables: (Array.isArray(s?.tables) ? s.tables : []).slice(0, SCHEMA_LIMITS.tables).map(t => ({
      name: clip(String(t?.name ?? ''), SCHEMA_LIMITS.name),
      columns: (Array.isArray(t?.columns) ? t.columns : []).slice(0, SCHEMA_LIMITS.columns).map(c => ({
        name: clip(String(c?.name ?? ''), SCHEMA_LIMITS.name),
        type: (['number', 'text', 'date', 'bool'] as const).includes(c?.type) ? c.type : 'text',
      })),
    })),
  };
}

/** A stable key for a set of columns, so a learned plan is only reused on data with the same headings. */
export function schemaKey(s: BrainSchema): string {
  const names = s.tables.flatMap(t => t.columns.map(c => c.name.toLowerCase().trim())).sort();
  let h = 2166136261;
  for (const ch of names.join('|')) { h ^= ch.charCodeAt(0); h = Math.imul(h, 16777619); }
  return (h >>> 0).toString(36);
}

// ── the plan ─────────────────────────────────────────────────────────────────

export const CHART_TYPES = [
  'column', 'bar', 'stackedColumn', 'stackedBar', 'percentColumn', 'line', 'area', 'combo', 'pie', 'donut', 'scatter',
  'table', 'matrix', 'heatmap', 'card', 'treemap', 'funnel', 'waterfall', 'filledMap', 'map', 'gauge', 'histogram', 'boxPlot',
] as const satisfies readonly VisualType[];
export type ChartType = typeof CHART_TYPES[number];
export const AGGS = ['sum', 'avg', 'count', 'countDistinct', 'min', 'max', 'median'] as const satisfies readonly Agg[];
export const FILTER_OPS = ['eq', 'neq', 'gt', 'gte', 'lt', 'lte', 'contains', 'in', 'blank', 'notBlank'] as const;
export const DATE_LEVELS = ['year', 'quarter', 'month', 'yearMonth', 'day', 'weekday'] as const satisfies readonly DateLevel[];

export interface PlanValue { column?: string; agg: typeof AGGS[number]; label?: string }
export interface PlanFilter { column: string; op: typeof FILTER_OPS[number]; value?: string | number; values?: string[] }
export interface PlanChart {
  type: ChartType;
  title?: string;
  table?: string;
  /** the axis (or rows) columns; empty for a card */
  x: string[];
  /** the legend: one bar or line per value of this column */
  series?: string;
  values: PlanValue[];
  filters?: PlanFilter[];
  dateLevel?: typeof DATE_LEVELS[number];
  sort?: 'asc' | 'desc';
  top?: number;
}

/**
 * A number the answer needs, named by columns only. MeeBI works it out from the data; the planner
 * never sees it. With "by" it is a ranked list of groups.
 */
export interface PlanFigure {
  id: string;
  value: PlanValue;
  by?: string[];
  filters?: PlanFilter[];
  dateLevel?: typeof DATE_LEVELS[number];
  /** ascending ranks the smallest first (default: largest first) */
  sort?: 'asc' | 'desc';
}

/** Where a figure goes in the planner's sentence: {f1.top}, {f1.topValue}, {f1.total}... */
export const FIGURE_PARTS = ['top', 'topValue', 'topShare', 'second', 'secondValue', 'gap', 'bottom', 'bottomValue', 'bottomShare', 'total', 'count', 'list', 'value'] as const;

export type PlanStep =
  | { kind: 'chart'; chart: PlanChart }
  | { kind: 'answer'; text: string; figures: PlanFigure[]; chart?: PlanChart }
  | { kind: 'sheet'; command: string; table?: string }
  | { kind: 'dashboard'; title: string; charts: PlanChart[] }
  | { kind: 'renameTable'; from?: string; to: string }
  | { kind: 'renameColumn'; table?: string; from: string; to: string }
  | { kind: 'measure'; name: string; formula: string; table?: string }
  | { kind: 'ask'; question: string };

export interface BrainPlan {
  version: 1;
  /** the request said back in one plain sentence */
  understood: string;
  steps: PlanStep[];
  /** a question to put back when the request can't be read safely */
  clarify?: string;
}

export const PLAN_LIMITS = { steps: 12, charts: 12, values: 6, filters: 6, text: 300, figures: 8 };

const isObj = (x: unknown): x is Record<string, unknown> => !!x && typeof x === 'object' && !Array.isArray(x);
const str = (x: unknown, n = PLAN_LIMITS.text): string | undefined => (typeof x === 'string' && x.trim() ? clip(x.trim(), n) : undefined);
const oneOf = <T extends string>(x: unknown, xs: readonly T[]): T | undefined => {
  if (typeof x !== 'string') return undefined;
  const k = x.replace(/[\s_-]+/g, '').toLowerCase();
  return xs.find(v => v.toLowerCase() === k);
};

/** Every column heading in the outline, found by name whatever its case, spaces or underscores. */
export function columnFinder(schema: BrainSchema) {
  const key = (s: string) => s.toLowerCase().replace(/[\s_\-.]+/g, '');
  const all = schema.tables.flatMap(t => t.columns.map(c => ({ table: t.name, col: c })));
  return (name: unknown, table?: string): { table: string; col: SchemaColumn } | undefined => {
    if (typeof name !== 'string' || !name.trim()) return undefined;
    const k = key(name.replace(/^.*\[(.+)\]$/, '$1'));
    const inTable = table ? all.filter(a => key(a.table) === key(table)) : [];
    return (inTable.length ? inTable : all).find(a => key(a.col.name) === k) ?? all.find(a => key(a.col.name) === k);
  };
}

const CHART_ALIASES: Record<string, ChartType> = {
  heat: 'heatmap', heatmaps: 'heatmap', clusteredcolumn: 'column', columnchart: 'column', barchart: 'bar', clusteredbar: 'bar',
  stacked: 'stackedColumn', linechart: 'line', piechart: 'pie', doughnut: 'donut', kpi: 'card', number: 'card', crosstab: 'matrix', pivot: 'matrix',
};

/**
 * Read a plan from the planner (or the learned file), keeping only what can be carried out on this
 * data: known chart types, columns that are in the outline, sizes within limits. Problems found are
 * returned so the answer can say what was dropped and why.
 */
export function normalizePlan(raw: unknown, schema: BrainSchema): { plan: BrainPlan | null; problems: string[] } {
  const problems: string[] = [];
  if (!isObj(raw)) return { plan: null, problems: ['the plan was not readable'] };
  const find = columnFinder(schema);
  const chart = (c: unknown, where: string): PlanChart | null => {
    if (!isObj(c)) { problems.push(`${where}: not a chart`); return null; }
    const type = oneOf(c.type, CHART_TYPES) ?? CHART_ALIASES[String(c.type ?? '').replace(/[\s_-]+/g, '').toLowerCase()] ?? 'column';
    const table = str(c.table, SCHEMA_LIMITS.name);
    const col = (n: unknown, what: string) => { const f = find(n, table); if (!f && n !== undefined && n !== null && n !== '') problems.push(`${where}: there is no column called ${String(n)} (${what})`); return f; };
    const xs = (Array.isArray(c.x) ? c.x : c.x !== undefined ? [c.x] : []).map(n => col(n, 'axis')).filter(Boolean).map(f => f!.col.name);
    const series = c.series ? col(c.series, 'legend')?.col.name : undefined;
    const values: PlanValue[] = [];
    for (const v of (Array.isArray(c.values) ? c.values : []).slice(0, PLAN_LIMITS.values)) {
      if (!isObj(v)) continue;
      const agg = oneOf(v.agg, AGGS) ?? (v.agg === 'average' || v.agg === 'mean' ? 'avg' : v.agg === 'distinctCount' ? 'countDistinct' : undefined);
      const f = v.column ? col(v.column, 'value') : undefined;
      if (v.column && !f) continue;
      // a count with no column counts rows; any other sum needs a number column
      const a = agg ?? (f && f.col.type === 'number' ? 'sum' : 'count');
      if (f && f.col.type !== 'number' && !['count', 'countDistinct', 'min', 'max'].includes(a)) { values.push({ column: f.col.name, agg: 'count', ...(str(v.label) ? { label: str(v.label) } : {}) }); continue; }
      values.push({ ...(f ? { column: f.col.name } : {}), agg: a, ...(str(v.label) ? { label: str(v.label) } : {}) });
    }
    if (!values.length) values.push({ agg: 'count' });
    const filters: PlanFilter[] = [];
    for (const fl of (Array.isArray(c.filters) ? c.filters : []).slice(0, PLAN_LIMITS.filters)) {
      if (!isObj(fl)) continue;
      const f = col(fl.column, 'filter');
      const op = oneOf(fl.op, FILTER_OPS) ?? (fl.op === '=' || fl.op === '==' ? 'eq' : fl.op === '!=' ? 'neq' : fl.op === '>' ? 'gt' : fl.op === '<' ? 'lt' : fl.op === '>=' ? 'gte' : fl.op === '<=' ? 'lte' : undefined);
      if (!f || !op) continue;
      const vs = Array.isArray(fl.values) ? fl.values.filter(x => typeof x === 'string' || typeof x === 'number').map(String).slice(0, 50) : undefined;
      const value = typeof fl.value === 'string' || typeof fl.value === 'number' ? fl.value : undefined;
      if (op === 'in' && !vs?.length) continue;
      if (!['in', 'blank', 'notBlank'].includes(op) && value === undefined) continue;
      filters.push({ column: f.col.name, op, ...(value !== undefined ? { value } : {}), ...(vs?.length ? { values: vs } : {}) });
    }
    const dateLevel = oneOf(c.dateLevel, DATE_LEVELS);
    const top = Number.isFinite(Number(c.top)) && Number(c.top) > 0 ? Math.min(100, Math.round(Number(c.top))) : undefined;
    const sort = c.sort === 'asc' || c.sort === 'desc' ? c.sort : undefined;
    if (!xs.length && !['card', 'gauge'].includes(type) && !values.some(v => v.column)) { problems.push(`${where}: nothing to show`); return null; }
    const out: PlanChart = { type: xs.length ? type : (type === 'gauge' ? 'gauge' : 'card'), x: xs, values, ...(str(c.title) ? { title: str(c.title, 120) } : {}), ...(table ? { table } : {}) };
    if (series && !xs.includes(series)) out.series = series;
    if (filters.length) out.filters = filters;
    if (dateLevel) out.dateLevel = dateLevel;
    if (sort) out.sort = sort;
    if (top) out.top = top;
    return out;
  };
  const steps: PlanStep[] = [];
  for (const [i, s] of (Array.isArray(raw.steps) ? raw.steps : []).slice(0, PLAN_LIMITS.steps).entries()) {
    if (!isObj(s)) continue;
    const where = `step ${i + 1}`;
    const kind = String(s.kind ?? '').replace(/[\s_-]+/g, '').toLowerCase();
    if (kind === 'chart' || kind === 'visual' || kind === 'heatmap') {
      const c = chart(s.chart ?? s, where);
      if (c) steps.push({ kind: 'chart', chart: c });
    } else if (kind === 'dashboard' || kind === 'page' || kind === 'report') {
      const cs = (Array.isArray(s.charts) ? s.charts : []).slice(0, PLAN_LIMITS.charts).map((c, j) => chart(c, `${where} chart ${j + 1}`)).filter((c): c is PlanChart => !!c);
      if (cs.length) steps.push({ kind: 'dashboard', title: str(s.title, 80) ?? 'Dashboard', charts: cs });
      else problems.push(`${where}: the dashboard had no charts that fit this data`);
    } else if (kind === 'answer') {
      const text = str(s.text, 1200);
      const figures: PlanFigure[] = [];
      for (const [j, f] of (Array.isArray(s.figures) ? s.figures : []).slice(0, PLAN_LIMITS.figures).entries()) {
        if (!isObj(f)) continue;
        const id = typeof f.id === 'string' && /^f\d{1,2}$/.test(f.id) ? f.id : `f${j + 1}`;
        // a figure reads like a chart of one value: the same checks on its columns and filters
        const as = chart({ type: Array.isArray(f.by) && f.by.length ? 'table' : 'card', x: f.by ?? [], values: [f.value ?? { agg: 'count' }], filters: f.filters, dateLevel: f.dateLevel, table: f.table }, `${where} figure ${id}`);
        if (!as) continue;
        figures.push({ id, value: as.values[0], ...(as.x.length ? { by: as.x } : {}), ...(as.filters ? { filters: as.filters } : {}), ...(as.dateLevel ? { dateLevel: as.dateLevel } : {}), ...(f.sort === 'asc' ? { sort: 'asc' as const } : {}) });
      }
      const c = s.chart ? chart(s.chart, `${where} chart`) : null;
      if (text && figures.length) steps.push({ kind: 'answer', text, figures, ...(c ? { chart: c } : {}) });
      else problems.push(`${where}: an answer needs a sentence and the figures in it`);
    } else if (kind === 'sheet' || kind === 'command' || kind === 'edit') {
      const command = str(s.command, 400);
      if (command) steps.push({ kind: 'sheet', command: command.replace(/[\r\n]+/g, ' '), ...(str(s.table) ? { table: str(s.table) } : {}) });
    } else if (kind === 'renametable') {
      const to = str(s.to, SCHEMA_LIMITS.name);
      if (to) steps.push({ kind: 'renameTable', to, ...(str(s.from, SCHEMA_LIMITS.name) ? { from: str(s.from, SCHEMA_LIMITS.name) } : {}) });
    } else if (kind === 'renamecolumn') {
      const f = find(s.from, str(s.table)), to = str(s.to, SCHEMA_LIMITS.name);
      if (f && to) steps.push({ kind: 'renameColumn', table: f.table, from: f.col.name, to });
      else problems.push(`${where}: there is no column called ${String(s.from)} to rename`);
    } else if (kind === 'measure') {
      const name = str(s.name, 80), formula = str(s.formula, 600);
      if (name && formula) steps.push({ kind: 'measure', name, formula, ...(str(s.table) ? { table: str(s.table) } : {}) });
    } else if (kind === 'ask' || kind === 'question' || kind === 'answer') {
      const q = str(s.question, 400);
      if (q) steps.push({ kind: 'ask', question: q });
    } else problems.push(`${where}: "${clip(String(s.kind ?? ''), 30)}" is not something MeeBI can do yet`);
  }
  const clarify = str(raw.clarify, 300);
  const understood = str(raw.understood, 300) ?? '';
  if (!steps.length && !clarify) return { plan: null, problems: problems.length ? problems : ['the plan had no steps'] };
  return { plan: { version: 1, understood, steps, ...(clarify && !steps.length ? { clarify } : {}) }, problems };
}

/** Every column a plan uses. */
export function planColumns(p: BrainPlan): string[] {
  const out = new Set<string>();
  const ofChart = (c: PlanChart) => { c.x.forEach(x => out.add(x)); if (c.series) out.add(c.series); c.values.forEach(v => v.column && out.add(v.column)); c.filters?.forEach(f => out.add(f.column)); };
  for (const s of p.steps) {
    if (s.kind === 'chart') ofChart(s.chart);
    else if (s.kind === 'answer') { s.figures.forEach(f => { f.by?.forEach(x => out.add(x)); if (f.value.column) out.add(f.value.column); f.filters?.forEach(x => out.add(x.column)); }); if (s.chart) ofChart(s.chart); }
    else if (s.kind === 'dashboard') s.charts.forEach(ofChart);
    else if (s.kind === 'renameColumn') out.add(s.from);
  }
  return [...out];
}

/** The plan in a sentence per step, for the answer. */
export function describeStep(s: PlanStep): string {
  const chartWords = (c: PlanChart) => {
    const what = c.values.map(v => (v.column ? `${v.agg === 'avg' ? 'average' : v.agg === 'countDistinct' ? 'distinct count of' : v.agg === 'count' ? 'count of' : v.agg} ${v.column}` : 'number of rows')).join(' and ');
    const by = c.x.length ? ` by ${c.x.join(' and ')}` : '';
    const split = c.series ? `, split by ${c.series}` : '';
    const kind = c.type.replace(/([A-Z])/g, ' $1').toLowerCase();
    return `${kind} of ${what}${by}${split}`;
  };
  switch (s.kind) {
    case 'chart': return `Make a ${chartWords(s.chart)}.`;
    case 'dashboard': return `Make a page "${s.title}" with ${s.charts.length} visual${s.charts.length === 1 ? '' : 's'}: ${s.charts.map(chartWords).join('; ')}.`;
    case 'renameTable': return `Rename the table${s.from ? ` ${s.from}` : ''} to ${s.to}.`;
    case 'renameColumn': return `Rename the column ${s.from} to ${s.to}.`;
    case 'measure': return `Make the measure ${s.name}.`;
    case 'ask': return `Answer: ${s.question}`;
    case 'answer': return `Work out ${s.figures.map(f => `${f.value.column ? `${f.value.agg === 'avg' ? 'average' : f.value.agg} ${f.value.column}` : 'number of rows'}${f.by?.length ? ` by ${f.by.join(' and ')}` : ''}`).join(', ')} from the data.`;
    case 'sheet': return `On the sheet: ${s.command}.`;
  }
}
