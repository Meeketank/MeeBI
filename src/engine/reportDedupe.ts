// The report's memory of what it already shows. Auto-built reports used to repeat themselves: the
// same "Gross value by Region" as a bar and as a funnel on one page, the same split again on the
// regional page and once more on the consolidated page, and "Order_Items: Gross value by
// Delay_Band" next to "Orders: Gross value by Delay_Band" (the same number, summed from another
// table). This works out what a visual MEANS, not how it is drawn: which number (the measure,
// read from its formula and the table it reads, so "Total Amount" and "Total Amount 2" over the
// same table are one number) split by which fields of which table. Two visuals that mean the same
// thing are one visual, whatever chart type or title they have. The source table is part of the
// meaning: Amount on Actuals and Amount on Budget, or Region on billing and shipping addresses,
// are different charts even when the column names match.
//
// Rules, per kind of visual:
// - charts and tables: shown once in the whole report (the first page to show one keeps it);
// - cards and KPIs: once per page (a headline strip may repeat on another page, it is context);
// - slicers: once per page (each page needs its own filters);
// - text, narratives, shapes, images and buttons: never treated as repeats.

import type { FieldRef, Measure, Visual, VisualType } from './types';

/** A visual's meaning: its kind and what it shows (null when it is never a repeat: text, shapes). */
export type VisualMeaning = { scope: 'report' | 'page'; key: string } | null;

const NEVER: ReadonlySet<VisualType> = new Set<VisualType>(['text', 'narrative', 'shape', 'image', 'button', 'qa', 'python', 'rScript', 'plugin']);
const NUMBER: ReadonlySet<VisualType> = new Set<VisualType>(['card', 'multiCard', 'kpi', 'gauge', 'dial', 'bullet', 'liquid', 'goals']);

const AGG_FN: Record<string, string> = {
  SUM: 'sum', SUMX: 'sum', AVERAGE: 'avg', AVERAGEX: 'avg', AVG: 'avg', MIN: 'min', MAX: 'max', COUNT: 'count', COUNTA: 'count',
  DISTINCTCOUNT: 'countDistinct', MEDIAN: 'median',
};

const norm = (s: string) => s.trim().toLowerCase().replace(/[\s_]+/g, ' ');

/**
 * What number a measure gives, in words a person would use: "sum gross item value inr" for
 * SUM(Orders[Gross_Item_Value_INR]) and SUM(Order_Items[Gross_Item_Value_INR]) alike; "rows orders"
 * for COUNTROWS(Orders). Anything else: its formula with spaces and table quotes taken out.
 */
export function measureMeaning(m: Pick<Measure, 'name' | 'formula'>): string {
  const f = m.formula.trim();
  const simple = /^([A-Z]+)\s*\(\s*(?:'[^']*'|[A-Za-z_][\w.]*)?\s*\[([^\]]+)\]\s*\)$/i.exec(f);
  if (simple && AGG_FN[simple[1].toUpperCase()]) return `${AGG_FN[simple[1].toUpperCase()]} ${norm(simple[2])}`;
  const rows = /^COUNTROWS\s*\(\s*'?([^')]+?)'?\s*\)$/i.exec(f);
  if (rows) return `rows ${norm(rows[1])}`;
  return `f ${f.replace(/\s+/g, '').replace(/'/g, '').toLowerCase()}`;
}

/** The tables a formula reads, by name: "orders" for SUM(Orders[x]) / COUNTROWS(Orders). */
export function formulaTables(formula: string): string {
  const out = new Set<string>();
  for (const m of formula.matchAll(/(?:'([^']+)'|([A-Za-z_][\w.]*))\s*\[/g)) out.add((m[1] ?? m[2]).toLowerCase());
  for (const m of formula.matchAll(/COUNTROWS\s*\(\s*(?:'([^']+)'|([A-Za-z_][\w.]*))\s*\)/gi)) out.add((m[1] ?? m[2]).toLowerCase());
  return [...out].sort().join(',');
}

/** Turns a value field into the number it stands for. */
export type MeasureLookup = (id: string) => Pick<Measure, 'name' | 'formula'> | undefined;
/** A table's name from its id, so a column's table and a formula's table compare alike ("Orders"). */
export type TableNameLookup = (id: string) => string | undefined;

const tableKey = (id: string | undefined, tableName?: TableNameLookup) => ((id && tableName?.(id)) || id || '').toLowerCase();

/**
 * Which number a value field gives: what is worked out (sum, count…) of which column, AND the
 * table it comes from. "Amount" on Actuals and "Amount" on Budget are two numbers; so are a gross
 * value summed on Orders and on Order_Items. Two measures with different names but the same
 * formula over the same table are one number.
 */
function valueMeaning(f: FieldRef, measureOf: MeasureLookup, tableName?: TableNameLookup): string {
  let base: string;
  if (f.measure) {
    const m = measureOf(f.measure);
    base = m ? `${measureMeaning(m)} @${formulaTables(m.formula)}` : `m ${f.measure}`;
  } else if (f.column) {
    const agg = f.agg ?? 'sum';
    base = `${agg} ${norm(f.column)} @${tableKey(f.table, tableName)}`;
  } else base = '?';
  // a running total or a % of total of the same number is another view of it
  const extra = [f.calc?.kind, f.showAs?.kind, f.calcItem].filter(Boolean).join('/');
  return extra ? `${base} [${extra}]` : base;
}

/** A grouping field, with its table: Region on Billing_Address and Region on Shipping_Address split by different places. */
function fieldMeaning(f: FieldRef, tableName?: TableNameLookup): string {
  const name = f.column ?? f.measure ?? f.param ?? '';
  return `${norm(name)}${f.table && f.column ? `@${tableKey(f.table, tableName)}` : ''}${f.dateLevel ? `|${f.dateLevel}` : ''}`;
}

const sorted = (xs: string[]) => [...new Set(xs)].sort().join(',');

/** What a visual means (see the notes at the top), with the parts it is made of. */
export function visualParts(v: Visual, measureOf: MeasureLookup, tableName?: TableNameLookup): { family: string; dims: string[]; values: string[]; filters: string } | null {
  if (NEVER.has(v.type)) return null;
  const values = [...v.values, ...(v.secondary ?? []), ...(v.size ? [v.size] : [])].map(f => valueMeaning(f, measureOf, tableName));
  // a ranking is part of what a chart shows: Top 3, Bottom 3 and all of them are three views of one number
  // (with no limit, a sort only changes the order the same bars are drawn in)
  const rank = v.topN ? `|rank:${v.topN}:${v.sort ? `${v.sort.by}-${v.sort.dir}` : ''}` : '';
  const filters = (v.filters?.length ? JSON.stringify(v.filters) : '') + rank;
  if (v.type === 'slicer') return { family: 'slicer', dims: v.category.map(f => fieldMeaning(f, tableName)), values: [], filters: '' };
  if (NUMBER.has(v.type)) return { family: 'number', dims: [], values, filters };
  if (!values.length && !v.category.length) return null;
  const dims = [...v.category, ...(v.series ? [v.series] : []), ...(v.multiples ? [v.multiples] : [])].map(f => fieldMeaning(f, tableName));
  // a decomposition tree or key influencers explains a number by its fields: a different question
  // from a chart of the same fields, so it only repeats another tree
  const family = v.type === 'decomposition' || v.type === 'keyInfluencers' ? v.type : v.type === 'table' || v.type === 'matrix' ? 'grid' : 'chart';
  return { family, dims, values, filters };
}

export function visualMeaning(v: Visual, measureOf: MeasureLookup, tableName?: TableNameLookup): VisualMeaning {
  const p = visualParts(v, measureOf, tableName);
  if (!p) return null;
  if (p.family === 'slicer') return { scope: 'page', key: `slicer:${sorted(p.dims)}` };
  if (p.family === 'number') return { scope: 'page', key: `number:${sorted(p.values)}${p.filters}` };
  return { scope: 'report', key: `${p.family}:${sorted(p.dims)}=>${sorted(p.values)}${p.filters}` };
}

/** The charts a table already answers: one per number in it, by the same fields ("top 10 customers" as a table and as a bar). */
function coveredBy(p: NonNullable<ReturnType<typeof visualParts>>): string[] {
  return p.family === 'grid' ? p.values.map(x => `chart:${sorted(p.dims)}=>${x}${p.filters}`) : [];
}
function chartKeys(p: NonNullable<ReturnType<typeof visualParts>>): string[] {
  return p.family === 'chart' ? p.values.map(x => `chart:${sorted(p.dims)}=>${x}${p.filters}`) : [];
}

export const isChartSlot = (v: Visual) => !NEVER.has(v.type) && !NUMBER.has(v.type) && v.type !== 'slicer';

/** What the report already shows, page by page. */
export class ReportMemory {
  private shown = new Set<string>();
  private numbers = new Set<string>();
  /** single numbers by fields that a table on some page already lists */
  private covered = new Set<string>();
  constructor(private measureOf: MeasureLookup, private tableName?: TableNameLookup) {}

  meaning(v: Visual): VisualMeaning { return visualMeaning(v, this.measureOf, this.tableName); }
  parts(v: Visual) { return visualParts(v, this.measureOf, this.tableName); }
  valueMeaning(f: FieldRef) { return valueMeaning(f, this.measureOf, this.tableName); }
  /** The table(s) a number is worked out from: a column's table, or the tables its measure's formula reads. */
  homeOf(f: FieldRef): string {
    if (!f.measure) return tableKey(f.table, this.tableName);
    const m = this.measureOf(f.measure);
    return m ? formulaTables(m.formula) : `?${f.measure}`;
  }

  /** Remembers every visual of pages already in the report. */
  seed(pages: { visuals: Visual[] }[]) { for (const p of pages) this.remember(p.visuals); }

  remember(visuals: Visual[]) {
    for (const v of visuals) {
      const m = this.meaning(v);
      if (!m) continue;
      if (m.scope === 'report') { this.shown.add(m.key); for (const k of coveredBy(this.parts(v)!)) this.covered.add(k); }
      else if (m.key.startsWith('number:')) this.numbers.add(m.key);
    }
  }

  /** True when another page already shows what this visual shows (charts and tables only). */
  shownElsewhere(v: Visual): boolean {
    const m = this.meaning(v);
    if (!m || m.scope !== 'report') return false;
    if (this.shown.has(m.key)) return true;
    const keys = chartKeys(this.parts(v)!);
    return keys.length > 0 && keys.every(k => this.covered.has(k));
  }

  /** True when the visual tells the report something it does not show yet (a new chart or a new number). */
  isNew(v: Visual): boolean {
    const m = this.meaning(v);
    if (!m) return false;
    if (m.scope === 'report') return !this.shownElsewhere(v);
    return m.key.startsWith('number:') && !this.numbers.has(m.key);
  }
}

export interface PageDedupe<V extends Visual = Visual> {
  visuals: V[];
  /** visuals left out because they repeat one on this page or another page */
  repeats: V[];
  /** repeats kept in place, showing another number by the same fields */
  reshaped: V[];
  /** spare charts brought in where repeats were taken out */
  added: V[];
  /** true when the page shows something the report does not show yet */
  addsSomething: boolean;
}

export interface DedupeOptions<V extends Visual> {
  /** the chart check (every bar the same, one group): a chart is used only as it returns it, and not at all when it returns null */
  check?: (v: V) => V | null;
  /** a value field's name for a title ("Orders", "Average Delivery_Lead_Days") */
  labelOf?: (f: FieldRef) => string;
}

/** Charts that add their parts up to a whole: only a number that adds up (a total or a count) belongs in them. */
const PART_OF_WHOLE: ReadonlySet<VisualType> = new Set<VisualType>(['pie', 'donut', 'funnel', 'waterfall', 'treemap', 'stackedBar', 'stackedColumn', 'percentColumn', 'percentBar', 'stackedArea', 'percentArea', 'sunburst', 'icicle', 'waffle', 'marimekko', 'filledMap']);
const ADDS_UP = /^(sum|rows|count|countDistinct) /;

/**
 * Takes repeats off one page (against itself and against the pages in memory) and remembers what
 * the page shows. A repeated chart first tries to stay where it is with another number of the page
 * by the same fields (the regional page keeps its funnel by Region, now of Orders instead of the
 * Gross value the overview already split by Region); what is left is filled from the spares.
 */
export function dedupePage<V extends Visual>(visuals: V[], memory: ReportMemory, spares: V[] = [], opts: DedupeOptions<V> = {}): PageDedupe<V> {
  const check = opts.check ?? (v => v);
  const onPage = new Set<string>();
  const coveredOnPage = new Set<string>();
  // tables first: a bar of what a table on the same page already lists is the repeat, not the table
  const order = [...visuals].sort((a, b) => Number(memory.parts(b)?.family === 'grid') - Number(memory.parts(a)?.family === 'grid'));
  const keep = new Set<V>(), repeats: V[] = [];
  const repeatOnPage = (v: V) => {
    const m = memory.meaning(v), p = memory.parts(v);
    if (!m || !p) return false;
    if (onPage.has(m.key) || (m.scope === 'report' && memory.shownElsewhere(v))) return true;
    const keys = chartKeys(p);
    return keys.length > 0 && keys.every(k => coveredOnPage.has(k));
  };
  const take = (v: V) => {
    const m = memory.meaning(v), p = memory.parts(v);
    if (m) onPage.add(m.key);
    if (p) for (const k of coveredBy(p)) coveredOnPage.add(k);
  };
  let addsSomething = false;
  for (const v of order) {
    if (repeatOnPage(v)) { repeats.push(v); continue; }
    if (memory.isNew(v)) addsSomething = true;
    take(v);
    keep.add(v);
  }
  // the numbers this page is about: its cards first, then its charts' and the spares' numbers
  const pool: FieldRef[] = [];
  const poolSeen = new Set<string>();
  for (const v of [...visuals.filter(x => NUMBER.has(x.type)), ...visuals, ...spares]) {
    for (const f of v.values) {
      if (f.calc || f.showAs || f.calcItem) continue;
      const k = memory.valueMeaning(f);
      if (!poolSeen.has(k)) { poolSeen.add(k); pool.push(f); }
    }
  }
  const reshaped: V[] = [];
  const replaced = new Map<V, V>();
  for (const v of repeats) {
    if (!isChartSlot(v) || v.values.length !== 1 || v.secondary?.length || v.size || v.type === 'table' || v.type === 'matrix') continue;
    const dims = v.category.map(f => norm(f.column ?? '')).filter(Boolean);
    const old = v.values[0];
    const home = memory.homeOf(old);
    for (const f of pool) {
      // only another number of the same table: "Orders: …" stays about Orders
      if (memory.homeOf(f) !== home) continue;
      const meaning = memory.valueMeaning(f);
      if (meaning === memory.valueMeaning(old)) continue;
      if (PART_OF_WHOLE.has(v.type) && !ADDS_UP.test(meaning)) continue;
      // "Region Count by Region" says nothing
      if (dims.some(d => meaning.includes(d))) continue;
      const next = { ...v, values: [f], title: retitle(v, old, f, opts.labelOf) } as V;
      if (repeatOnPage(next)) continue;
      const ok = check(next);
      if (!ok) continue;
      take(ok);
      replaced.set(v, ok);
      reshaped.push(ok);
      addsSomething = true;
      break;
    }
  }
  const added: V[] = [];
  let slots = repeats.filter(v => isChartSlot(v) && !replaced.has(v)).length;
  for (const sp of spares) {
    if (slots <= 0) break;
    if (!isChartSlot(sp) || repeatOnPage(sp)) continue;
    const ok = check(sp);
    if (!ok) continue;
    take(ok);
    added.push(ok);
    addsSomething = true;
    slots--;
  }
  // the page in its first order, a reshaped chart in the place of the one it stands for
  const out: V[] = [];
  for (const v of visuals) { if (keep.has(v)) out.push(v); else if (replaced.has(v)) out.push(replaced.get(v)!); }
  out.push(...added);
  memory.remember(out);
  return { visuals: out, repeats: repeats.filter(v => !replaced.has(v)), reshaped, added, addsSomething };
}

/** The chart's title with its number's name changed ("Regions Ranked by Orders"). */
function retitle(v: Visual, from: FieldRef, to: FieldRef, labelOf?: (f: FieldRef) => string): string | undefined {
  if (!labelOf) return v.title;
  const a = labelOf(from), b = labelOf(to);
  // the name as a whole word: "Events" in "Tracking_Events: Events by Delay_Band" is only the second one
  const word = a && new RegExp(`(?<![\\w])${a.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')}(?![\\w])`, 'g');
  if (v.title && word && word.test(v.title)) return v.title.replace(word, () => b);
  const by = v.category.map(f => (f.dateLevel ? `${f.dateLevel === 'yearMonth' || f.dateLevel === 'month' ? 'month' : f.dateLevel} (${f.column})` : f.column)).filter(Boolean).join(' and ');
  return by ? `${b} by ${by}` : b;
}
