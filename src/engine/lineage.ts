// Lineage: where every number in the workbook comes from and what depends on it, like Power BI's
// lineage view and dbt's DAG. Sources feed queries, queries load tables, tables feed measures,
// pivots, visuals and saved code. Built from the workbook alone, so it is always current.
//
// It answers three questions:
//   - where does this visual (or measure) come from?          upstream(id)
//   - what breaks if I change or delete this table/column?    downstream(id), columnImpact()
//   - what is broken or unused right now?                     graph.problems, graph.unused

import type { Workbook, FieldRef, Visual, PivotDef } from './types';
import { daxRefs } from './daxRefs';
import { describeSource, type SavedQuery } from './queries';

export type LineageKind = 'source' | 'query' | 'table' | 'measure' | 'pivot' | 'visual' | 'script';

export interface LineageNode {
  id: string;
  kind: LineageKind;
  label: string;
  /** a second line: the source address, the formula, the page a visual is on */
  detail?: string;
  /** what to open: a table id, measure id, pivot id, report+page+visual, script id, query id */
  ref: { tableId?: string; measureId?: string; pivotId?: string; reportId?: string; pageId?: string; visualId?: string; scriptId?: string; queryId?: string };
}

export interface LineageEdge {
  from: string;
  to: string;
  /** the columns of the `from` table this link reads, when it reads columns */
  columns?: string[];
}

export interface LineageProblem { nodeId: string; text: string }

export interface LineageGraph {
  nodes: LineageNode[];
  edges: LineageEdge[];
  byId: Map<string, LineageNode>;
  /** references to tables, columns or measures that do not exist */
  problems: LineageProblem[];
  /** measures and tables that nothing uses */
  unused: string[];
}

export const nodeId = {
  source: (q: SavedQuery) => `src:${describeSource(q.source)}`,
  query: (id: string) => `q:${id}`,
  table: (id: string) => `t:${id}`,
  measure: (id: string) => `m:${id}`,
  pivot: (id: string) => `p:${id}`,
  visual: (id: string) => `v:${id}`,
  script: (id: string) => `s:${id}`,
};

const VISUAL_NAMES: Record<string, string> = {
  bar: 'Bar chart', column: 'Column chart', line: 'Line chart', area: 'Area chart', pie: 'Pie chart', donut: 'Donut chart',
  card: 'Card', table: 'Table', matrix: 'Matrix', slicer: 'Slicer', scatter: 'Scatter chart', map: 'Map', gauge: 'Gauge', kpi: 'KPI',
  combo: 'Combo chart', waterfall: 'Waterfall', funnel: 'Funnel', treemap: 'Treemap',
};

function fieldRefsOfVisual(v: Visual): FieldRef[] {
  const out: FieldRef[] = [...v.category, ...v.values, ...(v.secondary ?? []), ...(v.tooltips ?? [])];
  for (const f of [v.series, v.size, v.multiples, v.play]) if (f) out.push(f);
  for (const f of v.filters) { out.push(f.field); if (f.topN) out.push(f.topN.by); }
  return out;
}

function fieldRefsOfPivot(p: PivotDef): FieldRef[] {
  const out: FieldRef[] = [...p.rows, ...p.cols, ...p.values];
  for (const f of p.filters) { out.push(f.field); if (f.topN) out.push(f.topN.by); }
  return out;
}

/** A short name for a visual: its title, or its type and what it shows. */
export function visualLabel(v: Visual, wb: Workbook): string {
  if (v.title?.trim()) return v.title.trim();
  const name = VISUAL_NAMES[v.type] ?? v.type.replace(/^./, c => c.toUpperCase());
  const what = [...v.values, ...v.category].map(f => f.label ?? (f.measure ? wb.measures.find(m => m.id === f.measure)?.name : f.column)).filter(Boolean).slice(0, 2);
  return what.length ? `${name}: ${what.join(' by ')}` : name;
}

/**
 * Build the lineage graph of a workbook.
 * `columnsOf` gives a table's column names, so references to columns that are gone show up as problems
 * (leave it out to skip that check).
 */
export function buildLineage(wb: Workbook, columnsOf?: (tableId: string) => string[] | undefined): LineageGraph {
  const nodes: LineageNode[] = [];
  const byId = new Map<string, LineageNode>();
  const edgeMap = new Map<string, LineageEdge>();
  const problems: LineageProblem[] = [];
  const add = (n: LineageNode) => { if (!byId.has(n.id)) { byId.set(n.id, n); nodes.push(n); } return n; };
  const link = (from: string, to: string, column?: string) => {
    if (from === to) return;
    const k = `${from}>${to}`;
    let e = edgeMap.get(k);
    if (!e) { e = { from, to }; edgeMap.set(k, e); }
    if (column) { e.columns ??= []; if (!e.columns.includes(column)) e.columns.push(column); }
  };
  const tableByName = new Map(wb.tables.map(t => [t.name.toLowerCase(), t]));
  for (const t of wb.tables) for (const n of t.formerNames ?? []) if (!tableByName.has(n.toLowerCase())) tableByName.set(n.toLowerCase(), t);
  const measureByName = new Map(wb.measures.map(m => [m.name.toLowerCase(), m]));
  const hasColumn = (tableId: string, col: string) => {
    const cols = columnsOf?.(tableId);
    return !cols || cols.some(c => c.toLowerCase() === col.toLowerCase());
  };

  // tables
  for (const t of wb.tables) {
    const kind = t.big ? 'big table (DuckDB)' : t.calcTable ? 'calculated table' : t.web ? 'from the web' : t.dateTable ? 'date table' : undefined;
    add({ id: nodeId.table(t.id), kind: 'table', label: t.name, detail: kind, ref: { tableId: t.id } });
  }

  // sources and queries
  for (const q of wb.queries ?? []) {
    const src = describeSource(q.source);
    const srcNode = add({ id: nodeId.source(q), kind: 'source', label: src.length > 60 ? src.slice(0, 57) + '…' : src, detail: q.source.kind, ref: { queryId: q.id } });
    add({ id: nodeId.query(q.id), kind: 'query', label: q.name, detail: `${q.steps.length} step${q.steps.length === 1 ? '' : 's'}${q.rows != null ? `, ${q.rows.toLocaleString()} rows` : ''}`, ref: { queryId: q.id } });
    if (q.source.kind === 'table') {
      const from = tableByName.get(q.source.table.toLowerCase());
      if (from) link(nodeId.table(from.id), nodeId.query(q.id));
      else link(srcNode.id, nodeId.query(q.id));
    } else link(srcNode.id, nodeId.query(q.id));
    if (q.tableId && byId.has(nodeId.table(q.tableId))) link(nodeId.query(q.id), nodeId.table(q.tableId));
  }

  // DAX: what a formula reads, as links into `to`
  const linkDax = (formula: string, to: string, homeTable?: string) => {
    const refs = daxRefs(formula);
    for (const c of refs.columns) {
      const t = tableByName.get(c.table.toLowerCase());
      if (!t) { problems.push({ nodeId: to, text: `reads ${c.table}[${c.column}], but there is no table ${c.table}` }); continue; }
      if (!hasColumn(t.id, c.column)) problems.push({ nodeId: to, text: `reads ${t.name}[${c.column}], but ${t.name} has no column ${c.column}` });
      link(nodeId.table(t.id), to, c.column);
    }
    for (const name of refs.tables) {
      const t = tableByName.get(name.toLowerCase());
      if (t) link(nodeId.table(t.id), to);
      else if (!wb.calcGroups?.some(g => g.name.toLowerCase() === name.toLowerCase()) && !refs.columns.some(c => c.table === name)) {
        // a bare word in brackets may be a variable or a function argument: only flag quoted names
        if (/'/.test(formula) && formula.includes(`'${name}'`)) problems.push({ nodeId: to, text: `reads table ${name}, which does not exist` });
      }
    }
    for (const name of refs.measures) {
      const m = measureByName.get(name.toLowerCase());
      if (m) { link(nodeId.measure(m.id), to); continue; }
      // [Column] inside the home table's row context
      if (homeTable && hasColumn(homeTable, name)) { link(nodeId.table(homeTable), to, name); continue; }
      if (homeTable && columnsOf && !columnsOf(homeTable)) continue;
      if (!homeTable || columnsOf) problems.push({ nodeId: to, text: `uses [${name}], which is not a measure${homeTable ? ' or a column of its table' : ''}` });
    }
  };

  // measures
  for (const m of wb.measures) {
    add({ id: nodeId.measure(m.id), kind: 'measure', label: m.name, detail: m.formula.length > 80 ? m.formula.slice(0, 77) + '…' : m.formula, ref: { measureId: m.id, tableId: m.tableId } });
  }
  for (const m of wb.measures) linkDax(m.formula, nodeId.measure(m.id), m.tableId);

  // calculated tables read other tables
  for (const t of wb.tables) if (t.calcTable) linkDax(t.calcTable, nodeId.table(t.id));

  // field references from visuals and pivots
  const linkField = (f: FieldRef, to: string) => {
    if (f.measure) {
      if (byId.has(nodeId.measure(f.measure))) link(nodeId.measure(f.measure), to);
      else problems.push({ nodeId: to, text: 'uses a measure that was deleted' });
      return;
    }
    if (f.param || f.hier && !f.table) return;
    if (!f.table) return;
    if (!byId.has(nodeId.table(f.table))) { problems.push({ nodeId: to, text: `uses ${f.column ?? 'a column'} from a table that was deleted` }); return; }
    if (f.column && !hasColumn(f.table, f.column)) {
      const t = wb.tables.find(x => x.id === f.table)!;
      problems.push({ nodeId: to, text: `uses ${t.name}[${f.column}], which is no longer a column` });
    }
    link(nodeId.table(f.table), to, f.column);
  };

  for (const p of wb.pivots) {
    const id = nodeId.pivot(p.id);
    const sheet = p.place ? wb.sheets.find(s => s.id === p.place!.sheetId)?.name : undefined;
    add({ id, kind: 'pivot', label: p.name, detail: sheet ? `on sheet ${sheet}` : 'pivot view', ref: { pivotId: p.id } });
    if (byId.has(nodeId.table(p.tableId))) link(nodeId.table(p.tableId), id);
    for (const f of fieldRefsOfPivot(p)) linkField(f, id);
  }

  for (const r of wb.reports) for (const pg of r.pages) for (const v of pg.visuals) {
    const refs = fieldRefsOfVisual(v);
    if (!refs.length) continue; // text boxes, shapes, images
    const id = nodeId.visual(v.id);
    add({ id, kind: 'visual', label: visualLabel(v, wb), detail: wb.reports.length > 1 ? `${r.name} › ${pg.name}` : pg.name, ref: { reportId: r.id, pageId: pg.id, visualId: v.id } });
    for (const f of refs) linkField(f, id);
  }

  // saved code: DAX by its references, SQL and Python by the table names they mention
  for (const s of wb.codeScripts ?? []) {
    const id = nodeId.script(s.id);
    add({ id, kind: 'script', label: s.name, detail: s.lang.toUpperCase(), ref: { scriptId: s.id } });
    if (s.lang === 'dax') { const before = problems.length; linkDax(s.code, id); problems.length = before; continue; }
    for (const t of wb.tables) {
      const esc = t.name.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
      if (new RegExp(`(^|[^\\w])["'\`\\[]?${esc}["'\`\\]]?([^\\w]|$)`, 'i').test(s.code)) link(nodeId.table(t.id), id);
    }
  }

  const edges = [...edgeMap.values()];
  const hasOut = new Set(edges.map(e => e.from));
  const unused = nodes.filter(n => (n.kind === 'measure' || n.kind === 'table') && !hasOut.has(n.id)).map(n => n.id);
  return { nodes, edges, byId, problems, unused };
}

function walk(g: LineageGraph, start: string, dir: 'up' | 'down'): Set<string> {
  const next = new Map<string, string[]>();
  for (const e of g.edges) {
    const [a, b] = dir === 'down' ? [e.from, e.to] : [e.to, e.from];
    const l = next.get(a); if (l) l.push(b); else next.set(a, [b]);
  }
  const seen = new Set<string>();
  const stack = [start];
  while (stack.length) {
    const n = stack.pop()!;
    for (const m of next.get(n) ?? []) if (!seen.has(m) && m !== start) { seen.add(m); stack.push(m); }
  }
  return seen;
}

/** Everything a node is built from. */
export const upstream = (g: LineageGraph, id: string) => walk(g, id, 'up');
/** Everything built from a node: what would change or break with it. */
export const downstream = (g: LineageGraph, id: string) => walk(g, id, 'down');

/** What reads one column of a table directly, and everything built from those. */
export function columnImpact(g: LineageGraph, tableId: string, column: string): { direct: string[]; all: string[] } {
  const from = nodeId.table(tableId);
  const lc = column.toLowerCase();
  const direct = g.edges.filter(e => e.from === from && e.columns?.some(c => c.toLowerCase() === lc)).map(e => e.to);
  const all = new Set(direct);
  for (const d of direct) for (const x of downstream(g, d)) all.add(x);
  return { direct, all: [...all] };
}

/** One plain sentence on what depends on a node, for menus and toasts. */
export function impactSentence(g: LineageGraph, id: string): string {
  const down = [...downstream(g, id)].map(x => g.byId.get(x)!).filter(Boolean);
  if (!down.length) return 'Nothing uses this yet.';
  const count = (k: LineageKind) => down.filter(n => n.kind === k).length;
  const parts = ([['measure', 'measure'], ['visual', 'visual'], ['pivot', 'pivot'], ['table', 'table'], ['script', 'saved script']] as const)
    .map(([k, w]) => [count(k), w] as const).filter(([n]) => n > 0).map(([n, w]) => `${n} ${w}${n === 1 ? '' : 's'}`);
  return `Used by ${parts.join(', ')}.`;
}
