// Business definitions: reading, changing and applying them. See types.ts for what each one means.
//
// A definition changes how requests are read (interpret/), so it is only ever written by a person:
// typed in the Definitions panel, accepted from a suggestion, or saved from a correction the person
// approved. Suggestions (suggest.ts) are worked out from the data and kept apart until accepted.

import type { Measure, Workbook } from '../types';
import { newId } from '../address';
import type { BusinessDefinitions, ColumnDefinition, MetricDefinition, MetricFilter, MetricPart, TableDefinition, TermDefinition } from './types';

export type * from './types';

const stamp = (d: BusinessDefinitions): BusinessDefinitions => ({ ...d, updated: new Date().toISOString() });
const tableId = (wb: Workbook, nameOrId: string) => wb.tables.find(t => t.id === nameOrId || t.name.toLowerCase() === nameOrId.toLowerCase())?.id;

export function definitionsOf(wb: Workbook): BusinessDefinitions { return wb.definitions ?? {}; }

export function tableDefinition(wb: Workbook, table: string): TableDefinition | undefined {
  const id = tableId(wb, table);
  return id ? wb.definitions?.tables?.[id] : undefined;
}

export function columnDefinition(wb: Workbook, table: string, column: string): ColumnDefinition | undefined {
  const cols = tableDefinition(wb, table)?.columns ?? {};
  const key = Object.keys(cols).find(k => k.toLowerCase() === column.toLowerCase());
  return key ? cols[key] : undefined;
}

/** The table's definition with `patch` merged in (undefined values remove a field). */
export function setTableDefinition(wb: Workbook, table: string, patch: Partial<TableDefinition>): Workbook {
  const id = tableId(wb, table);
  if (!id) throw new Error(`There is no table ${table}.`);
  const defs = definitionsOf(wb);
  const next: TableDefinition = clean({ ...(defs.tables?.[id] ?? {}), ...patch });
  return { ...wb, definitions: stamp({ ...defs, tables: { ...(defs.tables ?? {}), [id]: next } }) };
}

/** One column's definition with `patch` merged in. */
export function setColumnDefinition(wb: Workbook, table: string, column: string, patch: Partial<ColumnDefinition>): Workbook {
  const t = tableDefinition(wb, table) ?? {};
  const cols = { ...(t.columns ?? {}) };
  const key = Object.keys(cols).find(k => k.toLowerCase() === column.toLowerCase()) ?? column;
  const merged = clean({ ...(cols[key] ?? {}), ...patch });
  if (Object.keys(merged).length) cols[key] = merged; else delete cols[key];
  return setTableDefinition(wb, table, { columns: cols });
}

function clean<T extends object>(o: T): T {
  const out = { ...o } as Record<string, unknown>;
  for (const k of Object.keys(out)) if (out[k] === undefined || out[k] === '' || (Array.isArray(out[k]) && !(out[k] as unknown[]).length)) delete out[k];
  return out as T;
}

/** A word of the workbook's vocabulary, replacing any earlier meaning of the same word. */
export function setTerm(wb: Workbook, term: TermDefinition): Workbook {
  const defs = definitionsOf(wb);
  const phrase = term.phrase.trim();
  if (!phrase || !term.means.trim()) throw new Error('A word and its meaning are both needed.');
  const terms = (defs.terms ?? []).filter(t => t.phrase.toLowerCase() !== phrase.toLowerCase());
  return { ...wb, definitions: stamp({ ...defs, terms: [...terms, { ...term, phrase, means: term.means.trim() }] }) };
}

export function removeTerm(wb: Workbook, phrase: string): Workbook {
  const defs = definitionsOf(wb);
  return { ...wb, definitions: stamp({ ...defs, terms: (defs.terms ?? []).filter(t => t.phrase.toLowerCase() !== phrase.toLowerCase()) }) };
}

const esc = (s: string) => s.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');

/**
 * A request with the workbook's own words said the way the data says them ("bookings" → Billed).
 * Each word is replaced once, as a whole word; the notes say which definitions were used.
 */
export function applyTerms(text: string, terms: TermDefinition[] | undefined): { text: string; used: TermDefinition[] } {
  if (!terms?.length) return { text, used: [] };
  let out = text;
  const used: TermDefinition[] = [];
  // longer phrases first, so "net sales" wins over "sales"
  for (const t of [...terms].sort((a, b) => b.phrase.length - a.phrase.length)) {
    const re = new RegExp(`(^|[^\\w])${esc(t.phrase)}(?=$|[^\\w])`, 'gi');
    if (!re.test(out)) continue;
    out = out.replace(re, (_, pre: string) => `${pre}${t.means}`);
    used.push(t);
  }
  return { text: out, used };
}

// ── metrics ────────────────────────────────────────────────────────────────

const ref = (table: string, column: string) => `'${table.replace(/'/g, "''")}'[${column}]`;
const lit = (v: string) => (/^-?\d+(?:\.\d+)?$/.test(v.trim()) ? v.trim() : `"${v.replace(/"/g, '""')}"`);

function filterDax(table: string, f: MetricFilter): string {
  const c = ref(table, f.column);
  switch (f.op) {
    case 'eq': return `${c} = ${lit(f.value ?? '')}`;
    case 'neq': return `${c} <> ${lit(f.value ?? '')}`;
    case 'in': return `${c} IN {${(f.values ?? []).map(lit).join(', ')}}`;
    case 'notIn': return `NOT(${c} IN {${(f.values ?? []).map(lit).join(', ')}})`;
    case 'blank': return `ISBLANK(${c})`;
    case 'notBlank': return `NOT(ISBLANK(${c}))`;
    case 'gt': return `${c} > ${lit(f.value ?? '0')}`;
    case 'gte': return `${c} >= ${lit(f.value ?? '0')}`;
    case 'lt': return `${c} < ${lit(f.value ?? '0')}`;
    case 'lte': return `${c} <= ${lit(f.value ?? '0')}`;
  }
}

function partDax(table: string, p: MetricPart, shared: MetricFilter[]): string {
  const base = p.agg === 'rows' ? `COUNTROWS('${table.replace(/'/g, "''")}')`
    : p.agg === 'countDistinct' ? `DISTINCTCOUNT(${ref(table, p.column!)})`
      : `${({ sum: 'SUM', avg: 'AVERAGE', min: 'MIN', max: 'MAX' } as const)[p.agg]}(${ref(table, p.column!)})`;
  const filters = [...shared, ...(p.filters ?? [])].map(f => filterDax(table, f));
  return filters.length ? `CALCULATE(${base}, ${filters.join(', ')})` : base;
}

/** The DAX a metric definition computes: numerator, divided by the denominator when there is one. */
export function metricDax(def: MetricDefinition): string {
  if (def.numerator.agg !== 'rows' && !def.numerator.column) throw new Error(`${def.name}: the numerator needs a column.`);
  if (def.denominator && def.denominator.agg !== 'rows' && !def.denominator.column) throw new Error(`${def.name}: the denominator needs a column.`);
  const shared = def.filters ?? [];
  const num = partDax(def.table, def.numerator, shared);
  const body = def.denominator ? `DIVIDE(${num}, ${partDax(def.table, def.denominator, shared)})` : num;
  return def.multiplier && def.multiplier !== 1 ? `${body} * ${def.multiplier}` : body;
}

/** A metric in plain words: "Account ID counted once, where Status is Cancelled, divided by Account ID counted once". */
export function describeMetric(def: MetricDefinition): string {
  const f = (x: MetricFilter) => `${x.column} ${({ eq: 'is', neq: 'is not', in: 'is one of', notIn: 'is none of', blank: 'is blank', notBlank: 'is filled', gt: 'above', gte: 'at least', lt: 'below', lte: 'at most' } as const)[x.op]}${x.values ? ` ${x.values.join(', ')}` : x.value !== undefined ? ` ${x.value}` : ''}`;
  const part = (p: MetricPart) => `${p.agg === 'rows' ? 'the number of rows' : p.agg === 'countDistinct' ? `the number of different ${p.column}` : `the ${({ sum: 'total', avg: 'average', min: 'lowest', max: 'highest' } as const)[p.agg]} ${p.column}`}${p.filters?.length ? ` where ${p.filters.map(f).join(' and ')}` : ''}`;
  const all = def.filters?.length ? `, counting only rows where ${def.filters.map(f).join(' and ')}` : '';
  const time = def.timeBasis ? `, dated by ${def.timeBasis}` : '';
  return `${def.name} = ${part(def.numerator)}${def.denominator ? ` divided by ${part(def.denominator)}` : ''}${def.multiplier && def.multiplier !== 1 ? `, times ${def.multiplier}` : ''}${all}${time}${def.percent ? ', shown as a percentage' : ''}.`;
}

export const METRIC_FOLDER = 'Business definitions';

/**
 * Save a metric definition and the measure that computes it (created, or updated in place when a
 * measure of that name was made from a definition before). A measure of the same name that a
 * person wrote is never overwritten.
 */
export function saveMetric(wb: Workbook, def: MetricDefinition): Workbook {
  const t = wb.tables.find(x => x.name.toLowerCase() === def.table.toLowerCase());
  if (!t) throw new Error(`There is no table ${def.table}.`);
  const clean: MetricDefinition = { ...def, table: t.name, name: def.name.trim() };
  if (!clean.name) throw new Error('A metric needs a name.');
  const formula = metricDax(clean);
  const existing = wb.measures.find(m => m.name.toLowerCase() === clean.name.toLowerCase());
  if (existing && existing.folder !== METRIC_FOLDER) throw new Error(`There is already a measure called ${existing.name}. Pick another name, or rename that measure first.`);
  const measure: Measure = { id: existing?.id ?? newId('m'), name: clean.name, tableId: t.id, formula, folder: METRIC_FOLDER, description: describeMetric(clean), ...(clean.percent ? { format: '0.0%' } : {}) };
  const measures = existing ? wb.measures.map(m => (m.id === existing.id ? measure : m)) : [...wb.measures, measure];
  const defs = definitionsOf(wb);
  const metrics = [...(defs.metrics ?? []).filter(m => m.name.toLowerCase() !== clean.name.toLowerCase()), clean];
  return { ...wb, measures, definitions: stamp({ ...defs, metrics }) };
}

/** Remove a metric definition and the measure it made. */
export function removeMetric(wb: Workbook, name: string): Workbook {
  const defs = definitionsOf(wb);
  const measures = wb.measures.filter(m => !(m.name.toLowerCase() === name.toLowerCase() && m.folder === METRIC_FOLDER));
  return { ...wb, measures, definitions: stamp({ ...defs, metrics: (defs.metrics ?? []).filter(m => m.name.toLowerCase() !== name.toLowerCase()) }) };
}

/** Save several definitions at once (tables by name or id); metrics also make their measures. */
export function saveDefinitions(wb: Workbook, defs: Omit<BusinessDefinitions, 'tables'> & { tables?: Record<string, TableDefinition> }): Workbook {
  let out = wb;
  for (const [table, def] of Object.entries(defs.tables ?? {})) out = setTableDefinition(out, table, def);
  for (const term of defs.terms ?? []) out = setTerm(out, term);
  for (const m of defs.metrics ?? []) out = saveMetric(out, m);
  return out;
}

/** Save a correction the person chose to remember (a word's meaning, or a column's definition). */
export function applyLearning(wb: Workbook, learn: { term?: TermDefinition; column?: { table: string; column: string; patch: Partial<ColumnDefinition> } }): Workbook {
  let out = wb;
  if (learn.term) out = setTerm(out, { ...learn.term, source: 'correction' });
  if (learn.column) out = setColumnDefinition(out, learn.column.table, learn.column.column, learn.column.patch);
  return out;
}
