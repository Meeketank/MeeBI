// The data model: typed column datasets built from tables, relationships,
// filter contexts (with propagation from dimension to fact tables), grouping
// and measure evaluation. This is what pivots and report visuals query.

import { CellError, isError, type Workbook, type Table, type Value, type FieldRef, type VisualFilter, type Agg, type DateLevel, type Measure, type Relationship, type CondOp, type CalcGroup, type CalcItem } from './types';
import type { CalcEngine } from './calc';
import { getStyle } from './workbook';
import { isDateFormat } from './format';
import { serialToParts, compareValues, toNumber, dateToSerial, parseInput } from './values';
import { evaluate, Matrix, scalar, type EvalContext, type Result } from './formula/evaluator';
import { registry } from './formula/functions';
import { parseCached } from './calc';
import { FormulaSyntaxError, isFormula, type Node } from './formula/parser';
import { daxToFormula } from './dax';
import { tableCalcLabel, isPercentCalc } from './tableCalc';
import { calendarRows, modelDateRange, wholeYears, fiscalStart } from './calendar';
import { ITEM_SPLIT } from './conditions';
import { moreDax, type DaxApi } from './daxMore';
import { lettersToCol } from './address';
import { bigColumnTotals } from './bigStats';
import { inferColumn, type InferredColumn } from './infer';

/** Most rows GENERATESERIES makes. */
export const SERIES_LIMIT = 1_000_000;
import { bigFormulaCall } from './bigFormulas';
import { findBridge, unreachedTables, bridgeRows } from './bridge';

/**
 * Answers worked out elsewhere for queries on big tables (rows in DuckDB). Set only while a
 * synchronous pass runs (see io/bigTables withBigAnswers); undefined means use the rows in memory.
 */
export const bigAnswers: { lookup: ((model: Model, input: import('./query').QueryInput) => import('./query').QueryResult | undefined) | null } = { lookup: null };

export type ColType = 'number' | 'date' | 'text' | 'bool';

export interface Dataset {
  table: Table;
  headers: string[];
  cols: Value[][];
  types: ColType[];
  formats: (string | undefined)[];
  rowCount: number;
  colIndex: Map<string, number>;
  /** columns whose values were read as another type than the sheet stored them in (see infer.ts), with why */
  inferred?: (InferredColumn | undefined)[];
  /** when rows inside the table were left out (subtotal lines): the table row (0 = first data row) of each record */
  rowMap?: number[];
  /** table rows left out of the records, with why (0 = first data row) */
  skipped?: { row: number; why: string }[];
}

/** The sheet row of record i of a dataset. */
export const sheetRowOf = (ds: Dataset, i: number) => ds.table.headerRow + 1 + (ds.rowMap ? ds.rowMap[i] ?? i : i);

/** Category keys per dataset (a dataset is rebuilt whenever its data changes, which drops these). */
const keyCache = new WeakMap<Dataset, Map<string, { codes: Int32Array; keys: CatKey[]; rowKeys: CatKey[] }>>();

/** Relationship key codes per lookup dataset (see Model.linkCodes). */
const linkCache = new WeakMap<Dataset, Map<string, { to: Int32Array; from: Int32Array; n: number; fromDs: Dataset }>>();

/** Measures that are a plain aggregate of one column (keyed by the measure object, which changes when edited). */
const simpleCache = new WeakMap<Measure, FieldRef | null>();

export const BLANK_KEY = '\u0000blank';
export const BLANK_LABEL = '(Blank)';

const MONTHS = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
const DAYS = ['Sun', 'Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat'];

export interface CatKey { key: string; label: string; sort: number | string }

export function keyOf(v: Value, type: ColType, level?: DateLevel): CatKey {
  if (v === null || v === '') return { key: BLANK_KEY, label: BLANK_LABEL, sort: '￿' };
  if (isError(v)) return { key: 'e:' + v.code, label: v.code, sort: '￾' };
  if (type === 'date' && typeof v === 'number' && level) {
    const p = serialToParts(v);
    switch (level) {
      case 'year': return { key: 'y' + p.y, label: String(p.y), sort: p.y };
      case 'quarter': { const q = Math.ceil(p.m / 3); return { key: `q${p.y}-${q}`, label: `${p.y} Q${q}`, sort: p.y * 10 + q }; }
      case 'month': return { key: 'm' + p.m, label: MONTHS[p.m - 1], sort: p.m };
      case 'yearMonth': return { key: `ym${p.y}-${p.m}`, label: `${MONTHS[p.m - 1]} ${p.y}`, sort: p.y * 100 + p.m };
      case 'weekday': return { key: 'wd' + p.dow, label: DAYS[p.dow], sort: (p.dow + 6) % 7 };
      case 'day': { const d = Math.floor(v); return { key: 'd' + d, label: `${String(p.d).padStart(2, '0')}-${MONTHS[p.m - 1]}-${p.y}`, sort: d }; }
    }
  }
  if (typeof v === 'number') return { key: 'n' + v, label: String(v), sort: v };
  if (typeof v === 'boolean') return { key: 'b' + v, label: v ? 'TRUE' : 'FALSE', sort: v ? 1 : 0 };
  const s = v.trim();
  return { key: 's' + s.toLowerCase(), label: s, sort: s.toLowerCase() };
}

// ── Aggregation ───────────────────────────────────────────────────────────

export class Acc {
  sum = 0; count = 0; countAll = 0; min = Infinity; max = -Infinity;
  distinct?: Set<string>; vals?: number[]; first: Value = null; hasFirst = false; last: Value = null;
  constructor(public agg: Agg) {
    if (agg === 'countDistinct') this.distinct = new Set();
    if (agg === 'median' || agg === 'stdev' || agg === 'var') this.vals = [];
  }
  add(v: Value) {
    if (!this.hasFirst && v !== null && v !== '') { this.first = v; this.hasFirst = true; }
    if (v === null || v === '') return;
    this.last = v;
    this.countAll++;
    if (this.distinct) this.distinct.add(typeof v === 'string' ? v.trim().toLowerCase() : String(v));
    if (typeof v === 'number') {
      this.sum += v; this.count++;
      if (v < this.min) this.min = v;
      if (v > this.max) this.max = v;
      this.vals?.push(v);
    }
  }
  result(): number | null {
    switch (this.agg) {
      case 'sum': return this.count ? cleanSum(this.sum) : null;
      case 'avg': return this.count ? this.sum / this.count : null;
      case 'count': return this.countAll;
      case 'countDistinct': return this.distinct!.size;
      case 'min': return this.count ? this.min : null;
      case 'max': return this.count ? this.max : null;
      case 'median': {
        const s = this.vals!.sort((a, b) => a - b); if (!s.length) return null;
        const m = s.length >> 1; return s.length % 2 ? s[m] : (s[m - 1] + s[m]) / 2;
      }
      case 'stdev': case 'var': return spread(this.vals!, this.agg);
      case 'last': return typeof this.last === 'number' ? this.last : null;
      case 'first': case 'none': return typeof this.first === 'number' ? this.first : null;
    }
  }
}
const cleanSum = (n: number) => (Number.isInteger(n) ? n : parseFloat(n.toPrecision(15)));

/** The sample standard deviation or variance (Power BI's Standard deviation and Variance). */
export function spread(xs: number[], agg: 'stdev' | 'var'): number | null {
  if (xs.length < 2) return null;
  const mean = xs.reduce((a, b) => a + b, 0) / xs.length;
  const v = xs.reduce((a, b) => a + (b - mean) ** 2, 0) / (xs.length - 1);
  return agg === 'var' ? v : Math.sqrt(v);
}

export const AGG_LABEL: Record<Agg, string> = {
  sum: 'Sum', avg: 'Average', count: 'Count', countDistinct: 'Distinct count', min: 'Min', max: 'Max', median: 'Median', stdev: 'Standard deviation', var: 'Variance', first: 'First', last: 'Last', none: '',
};

export const LEVEL_LABEL: Record<DateLevel, string> = { year: 'Year', quarter: 'Quarter', month: 'Month', yearMonth: 'Year-Month', day: 'Day', weekday: 'Weekday' };

// ── Model ─────────────────────────────────────────────────────────────────

type Mask = Uint8Array;

/** Internal filter columns: rows picked by FILTER or a row context, and relationship overrides. */
const ROWID = '\u0000row';
const RELKEY = '\u0000rel';
/** Internal filter table for calculation groups: column = group id, values = [item id]. */
const CALCKEY = '\u0000calc';
const internal = (t?: string) => t === RELKEY || t === CALCKEY;

const sameCol = (f: VisualFilter, tid: string, col: string) => f.field.table === tid && f.field.column?.toLowerCase() === col.toLowerCase();
const cmp = (a: Value, b: Value) => compareValues(isError(a) || a === null ? 0 : a, isError(b) || b === null ? 0 : b);
const cleanNum = (n: number) => (Number.isInteger(n) ? n : parseFloat(n.toPrecision(12)));

export interface DaxCol { table?: string; column: string; source?: string }

/** A table value inside a measure: rows with known columns, and the model rows they came from when they are whole rows. */
export class DaxTable extends Matrix {
  private index?: Map<string, number>;
  constructor(rows: Value[][], public cols: DaxCol[], public base?: { table: string; idx: number[] }, public totalRowCount?: number) { super(rows); }
  get h() { return this.totalRowCount !== undefined ? this.totalRowCount : this.rows.length; }
  get w() { return this.cols.length; }
  /** Column position by table id and name (or by name alone). */
  find(table: string | undefined, column: string): number {
    if (!this.index) {
      this.index = new Map();
      this.cols.forEach((c, j) => {
        const n = c.column.toLowerCase();
        if (c.table) this.index!.set(c.table + '\u0001' + n, j);
        if (c.source) this.index!.set((c.table ?? '') + '\u0001' + c.source.toLowerCase(), j);
        if (!this.index!.has('\u0001' + n) || !c.table) this.index!.set('\u0001' + n, j);
      });
    }
    return this.index.get((table ?? '') + '\u0001' + column.toLowerCase()) ?? -1;
  }
  subset(keep: number[]): DaxTable {
    return new DaxTable(keep.map(i => this.rows[i]), this.cols, this.base && { table: this.base.table, idx: keep.map(i => this.base!.idx[i]) });
  }
  distinct(): DaxTable {
    const seen = new Set<string>(), keep: number[] = [];
    this.rows.forEach((r, i) => { const k = r.map(v => keyOf(v, 'text').key).join('\u0001'); if (!seen.has(k)) { seen.add(k); keep.push(i); } });
    return new DaxTable(keep.map(i => this.rows[i]), this.cols);
  }
}

/** Functions whose column arguments mean the whole filtered column, even inside a row context. */
const ROW_BLIND = new Set(['SUM', 'AVERAGE', 'AVERAGEA', 'MIN', 'MAX', 'MINA', 'MAXA', 'COUNT', 'COUNTA', 'COUNTBLANK', 'DISTINCTCOUNT', 'DISTINCTCOUNTNOBLANK', 'MEDIAN', 'PRODUCT',
  'STDEV.S', 'STDEV.P', 'VAR.S', 'VAR.P', 'STDEV', 'STDEVP', 'VAR', 'VARP', 'COUNTROWS', 'SELECTEDVALUE', 'HASONEVALUE', 'FIRSTDATE', 'LASTDATE', 'PERCENTILE.INC', 'PERCENTILE.EXC']);

interface RowCtx { t: DaxTable; i: number; outer?: RowCtx }

export interface FilterSpec extends VisualFilter { }

export class Model {
  private cache = new Map<string, { gen: number; wb: Workbook; ds: Dataset }>();
  constructor(public wb: Workbook, public engine: CalcEngine) {}
  /** "View as": a row-level security role (and the user name USERPRINCIPALNAME() returns). */
  viewAs?: { role?: string; user?: string };
  private roleKey = '';
  private roleCache: VisualFilter[] = [];
  private inRole = false;

  /** The rows a role may see, as filters on each table it limits (empty when not viewing as a role). */
  roleFilters(): VisualFilter[] {
    const role = this.viewAs?.role ? this.wb.roles?.find(r => r.id === this.viewAs!.role) : undefined;
    if (!role || this.inRole) return [];
    const key = `${role.id}|${JSON.stringify(role.filters)}|${this.engine.generation}|${this.viewAs?.user ?? ''}|${this.wb.tables.length}`;
    if (key === this.roleKey) return this.roleCache;
    this.inRole = true;
    const out: VisualFilter[] = [];
    try {
      for (const [tid, dax] of Object.entries(role.filters)) {
        if (!dax.trim() || !this.table(tid)) continue;
        const ast = parseCached('=' + daxToFormula(dax));
        const all = this.tableRows(tid, null);
        const keep: string[] = [];
        if (!(ast instanceof FormulaSyntaxError)) for (let i = 0; i < all.h; i++) {
          let v: Value;
          try { v = scalar(evaluate(ast, this.measureCtx([], 1, { t: all, i }), registry)); } catch { v = false; }
          if (v === true || (typeof v === 'number' && v !== 0)) keep.push(String(all.base!.idx[i]));
        }
        out.push({ field: { table: tid, column: ROWID }, values: keep });
      }
    } finally { this.inRole = false; }
    this.roleKey = key; this.roleCache = out;
    return out;
  }

  /** Rows a role leaves of a table when every other filter is cleared (ALL still respects security). */
  private secureMask(tid: string): Mask | undefined {
    return this.viewAs?.role && !this.inRole ? this.masksFor([]).get(tid) : undefined;
  }

  setWorkbook(wb: Workbook) { this.wb = wb; }

  table(id?: string): Table | undefined { return this.wb.tables.find(t => t.id === id); }
  tableByName(name: string): Table | undefined { return this.wb.tables.find(t => t.name.toLowerCase() === name.toLowerCase()); }
  measure(id?: string): Measure | undefined { return this.wb.measures.find(m => m.id === id); }
  measureByName(name: string): Measure | undefined { return this.wb.measures.find(m => m.name.toLowerCase() === name.toLowerCase()); }
  calcGroupByName(name: string): CalcGroup | undefined { return this.wb.calcGroups?.find(g => g.name.toLowerCase() === name.toLowerCase()); }
  /** A calculation item and its group, by item id. */
  calcItem(id?: string): { group: CalcGroup; item: CalcItem } | undefined {
    for (const group of this.wb.calcGroups ?? []) { const item = group.items.find(i => i.id === id); if (item) return { group, item }; }
    return undefined;
  }

  dataset(tableId: string): Dataset | null {
    const t = this.table(tableId);
    if (!t) return null;
    const hit = this.cache.get(tableId);
    // a change to measures, relationships or the report recalculates nothing in the cells: the columns are kept
    if (hit && hit.gen === this.engine.dataGeneration && hit.wb.tables === this.wb.tables && hit.wb.sheets === this.wb.sheets && hit.wb.settings === this.wb.settings) return hit.ds;
    const info = this.engine.tableInfo(t);
    if (!info) return null;
    const sid = t.sheetId;
    const n = Math.max(0, t.endRow - t.headerRow);
    const cols: Value[][] = [], types: ColType[] = [], formats: (string | undefined)[] = [];
    let inferred: (InferredColumn | undefined)[] | undefined;
    for (let c = t.c1; c <= t.c2; c++) {
      const col: Value[] = this.engine.columnValues(sid, t.headerRow + 1, t.headerRow + n, c);
      let nums = 0, texts = 0, bools = 0;
      const fmtCount = new Map<string, number>();
      for (let i = 0; i < n; i++) {
        const v = col[i];
        if (typeof v === 'number') {
          nums++;
          // the column's format is the most common one among its numbers (sampled)
          if (nums <= 400) { const f = getStyle(info.sheet, t.headerRow + 1 + i, c)?.nf; if (f && f !== 'General') fmtCount.set(f, (fmtCount.get(f) ?? 0) + 1); }
        } else if (typeof v === 'string' && v !== '') texts++; else if (typeof v === 'boolean') bools++;
      }
      let fmt: string | undefined = [...fmtCount.entries()].sort((a, b) => b[1] - a[1])[0]?.[0];
      if (!fmt) fmt = info.sheet.colStyles[c]?.nf ?? getStyle(info.sheet, t.headerRow + 1, c)?.nf;
      let type: ColType = 'text';
      if (nums > 0 && nums >= texts) type = isDateFormat(fmt) ? 'date' : 'number';
      else if (bools > texts) type = 'bool';
      // the values decide, not the way they were stored: text numbers ("₹44.20", "1.234,56 €"),
      // text periods ("2006-01", "Q1 2006") and runs of years or 200601-style months
      const inf = !t.big && n >= 3 ? inferColumn(col, type) : null;
      if (inf) { (inferred ??= [])[c - t.c1] = { ...inf, raw: col }; cols.push(inf.values); types.push(inf.type); formats.push(inf.type === 'number' && fmt && !isDateFormat(fmt) ? fmt : inf.format); continue; }
      // a number typed as text ("50") in a column of numbers counts as the number, as Power BI types the whole column
      const typed = type === 'number' && texts > 0 ? col.map(v => (typeof v === 'string' ? textNumber(v) ?? v : v)) : col;
      cols.push(typed); types.push(type); formats.push(fmt);
    }
    // a table that has a date of its own keeps its period labels as they are ("2026-04" beside a
    // Date column is a label for grouping, and filters already made on it keep matching)
    if (inferred) inferred.forEach((inf, k) => {
      if (!inf || inf.type !== 'date' || !inf.raw) return;
      if (types.some((ty, j) => ty === 'date' && j !== k && !inferred![j])) { cols[k] = inf.raw; types[k] = 'text'; formats[k] = undefined; inferred![k] = undefined; }
    });
    if (inferred && !inferred.some(Boolean)) inferred = undefined;
    // rows left over under the data (a blank line, formulas filled down past the last record, or a
    // totals line) are not records: charts, cards and counts leave them out instead of showing a "(Blank)" group
    const kept = t.big ? n : recordRows(info.sheet.rows, t, cols, types);
    if (kept < n) for (let k = 0; k < cols.length; k++) { cols[k] = cols[k].slice(0, kept); const inf = inferred?.[k]; if (inf?.raw) inferred![k] = { ...inf, raw: inf.raw.slice(0, kept) }; }
    // subtotal lines inside the data (East Total, then the West rows …): their figures are the rows
    // above added up, so counting them as records would add every amount twice
    const subs = t.big ? [] : subtotalRows(cols, types, kept);
    let rowMap: number[] | undefined, rowCount = kept;
    if (subs.length) {
      const drop = new Set(subs);
      rowMap = [];
      for (let i = 0; i < kept; i++) if (!drop.has(i)) rowMap.push(i);
      const pick = (xs: Value[]) => rowMap!.map(i => xs[i]);
      for (let k = 0; k < cols.length; k++) { cols[k] = pick(cols[k]); const inf = inferred?.[k]; if (inf?.raw) inferred![k] = { ...inf, raw: pick(inf.raw) }; }
      rowCount = rowMap.length;
    }
    const colIndex = new Map<string, number>();
    info.headers.forEach((h, i) => { colIndex.set(h.toLowerCase(), i); if (!colIndex.has(h.trim().toLowerCase())) colIndex.set(h.trim().toLowerCase(), i); });
    const ds: Dataset = { table: t, headers: info.headers, cols, types, formats, rowCount, colIndex, ...(inferred ? { inferred } : {}), ...(rowMap ? { rowMap, skipped: subs.map(row => ({ row, why: 'subtotal line: its figures add up the rows above it' })) } : {}) };
    this.cache.set(tableId, { gen: this.engine.dataGeneration, wb: this.wb, ds });
    return ds;
  }

  column(tableId: string, name: string): { ds: Dataset; idx: number } | null {
    const ds = this.dataset(tableId);
    if (!ds) return null;
    const idx = ds.colIndex.get(name.toLowerCase()) ?? ds.colIndex.get(name.trim().toLowerCase());
    return idx === undefined ? null : { ds, idx };
  }

  fieldLabel(f?: FieldRef): string {
    if (!f) return '';
    if (f.label) return f.label;
    if (f.calc) return tableCalcLabel(f.calc, this.fieldLabel({ ...f, calc: undefined }));
    if (f.measure) {
      const name = this.measure(f.measure)?.name ?? '(deleted measure)';
      const ci = f.calcItem ? this.calcItem(f.calcItem) : undefined;
      return ci ? `${name} (${ci.item.name})` : name;
    }
    const base = f.column ?? '?';
    if (f.dateLevel) return `${base} (${LEVEL_LABEL[f.dateLevel]})`;
    if (f.agg && f.agg !== 'none') return `${AGG_LABEL[f.agg]} of ${base}`;
    return base;
  }

  columnType(f: FieldRef): ColType | null {
    if (!f.table || !f.column) return null;
    const c = this.column(f.table, f.column);
    return c ? c.ds.types[c.idx] : null;
  }

  fieldFormat(f: FieldRef): string | undefined {
    if (isPercentCalc(f.calc)) return '0.0%';
    if (f.calc?.kind === 'rank') return '0';
    if (f.measure) return (f.calcItem ? this.calcItem(f.calcItem)?.item.format : undefined) || this.measure(f.measure)?.format;
    if (!f.table || !f.column) return undefined;
    const c = this.column(f.table, f.column);
    if (!c) return undefined;
    if (f.agg === 'count' || f.agg === 'countDistinct') return '#,##0';
    const fm = c.ds.formats[c.idx];
    if (c.ds.types[c.idx] === 'date' && (f.agg === 'min' || f.agg === 'max' || f.agg === 'first' || f.agg === 'last')) return fm;
    if (fm && isDateFormat(fm)) return undefined;
    // the average of whole numbers (ratings 1 to 5) is not a whole number: 4.08, not 4
    if (fm && (f.agg === 'avg' || f.agg === 'median' || f.agg === 'stdev' || f.agg === 'var') && /^[#,0]+$/.test(fm.trim())) return fm.trim().includes(',') ? '#,##0.00' : '0.00';
    return fm;
  }

  // ── Relationships ──────────────────────────────────────────────────────

  private activeRels(): Relationship[] { return this.wb.relationships.filter(r => r.active); }

  /** Relationships that filter both ways unless a CROSSFILTER says otherwise: set to Both, or one to one. */
  private bothWays(r: Relationship) { return r.crossFilter === 'both' || r.cardinality === 'oneToOne'; }

  /** Relationships in effect for a filter context: USERELATIONSHIP and CROSSFILTER change them. */
  private relsFor(filters: VisualFilter[]): { rels: Relationship[]; both: Set<string> } {
    let rels = this.activeRels();
    const both = new Set<string>(rels.filter(r => this.bothWays(r)).map(r => r.id));
    for (const f of filters) {
      if (f.field.table !== RELKEY) continue;
      const rel = this.wb.relationships.find(r => r.id === f.field.column);
      if (!rel) continue;
      const pair = (r: Relationship) => [r.fromTable, r.toTable].sort().join('|');
      if (f.value === 'use') { rels = [...rels.filter(r => pair(r) !== pair(rel)), rel]; if (this.bothWays(rel)) both.add(rel.id); }
      else if (f.value === 'none') { rels = rels.filter(r => r.id !== rel.id); both.delete(rel.id); }
      else if (f.value === 'oneway') { if (!rels.includes(rel)) rels = [...rels, rel]; both.delete(rel.id); }
      else if (f.value === 'both') { if (!rels.includes(rel)) rels = [...rels, rel]; both.add(rel.id); }
    }
    return { rels, both };
  }

  /**
   * Path from `base` to `target` following many→one relationships.
   * Returns a function mapping a base row index to a target row index.
   */
  private notesByPath = new Map<string, string[]>();
  /** What the reader should know about the path from `base` to `target` (a lookup key listed twice). */
  pathNotes(base: string, target: string): string[] {
    if (base === target) return [];
    const k = base + '>' + target;
    if (!this.notesByPath.has(k)) this.rowMapper(base, target);
    return this.notesByPath.get(k) ?? [];
  }

  /** Row lookups between tables, built once per data version and set of links (a big table's index takes a moment). */
  private mapperCache = new Map<string, ((row: number) => number) | null>();
  private mapperGen = -1;
  private mapperRels: unknown = null;

  rowMapper(base: string, target: string): ((row: number) => number) | null {
    if (base === target) return r => r;
    if (this.mapperGen !== this.engine.generation || this.mapperRels !== this.wb.relationships || this.mapperTables !== this.wb.tables) {
      this.mapperCache.clear(); this.mapperGen = this.engine.generation; this.mapperRels = this.wb.relationships; this.mapperTables = this.wb.tables;
    }
    const k = base + '>' + target;
    if (this.mapperCache.has(k)) return this.mapperCache.get(k)!;
    const m = this.buildRowMapper(base, target);
    this.mapperCache.set(k, m);
    return m;
  }
  private mapperTables: unknown = null;

  private buildRowMapper(base: string, target: string): ((row: number) => number) | null {
    // BFS over many→one edges (one to one relationships work both ways)
    type Hop = { fromTable: string; fromColumn: string; toTable: string; toColumn: string };
    const prev = new Map<string, Hop>();
    const queue = [base];
    const seen = new Set([base]);
    while (queue.length) {
      const t = queue.shift()!;
      if (t === target) break;
      for (const rel of this.activeRels()) {
        if (rel.fromTable === t && !seen.has(rel.toTable)) { seen.add(rel.toTable); prev.set(rel.toTable, rel); queue.push(rel.toTable); }
        else if (rel.cardinality === 'oneToOne' && rel.toTable === t && !seen.has(rel.fromTable)) {
          seen.add(rel.fromTable); prev.set(rel.fromTable, { fromTable: rel.toTable, fromColumn: rel.toColumn, toTable: rel.fromTable, toColumn: rel.fromColumn }); queue.push(rel.fromTable);
        }
      }
    }
    if (!seen.has(target)) return null;
    const hops: Hop[] = [];
    for (let t = target; t !== base;) { const rel = prev.get(t)!; hops.unshift(rel); t = rel.fromTable; }
    const notes: string[] = [];
    // a second, inactive link between the same tables is not used here, as in Power BI: say which link is
    for (const hop of hops) {
      const other = this.wb.relationships.filter(r => !r.active && [r.fromTable, r.toTable].sort().join() === [hop.fromTable, hop.toTable].sort().join());
      if (!other.length) continue;
      const nm = (id: string) => this.table(id)?.name ?? id;
      notes.push(`${nm(hop.toTable)} is matched through ${nm(hop.fromTable)}[${hop.fromColumn}]; the inactive link${other.length > 1 ? 's' : ''} through ${other.map(r => `${nm(r.fromTable)}[${r.fromColumn}]`).join(', ')} ${other.length > 1 ? 'are' : 'is'} not used. To use ${other.length > 1 ? 'one' : 'it'}, make it active in Data > Relationships or use USERELATIONSHIP in a measure.`);
    }
    const maps = hops.map(rel => {
      const from = this.column(rel.fromTable, rel.fromColumn);
      const to = this.column(rel.toTable, rel.toColumn);
      if (!from || !to) return null;
      const index = new Map<string, number>();
      const toCol = to.ds.cols[to.idx];
      const allCols = to.ds.cols;
      // a repeat that is an exact copy of the first entry changes nothing; one with other details
      // (another name, price or region) means rows only ever get the first entry's details
      const conflicting = new Set<string>();
      let repeated = 0, example: Value = null;
      for (let i = 0; i < toCol.length; i++) {
        const k = keyOf(toCol[i], 'text').key;
        const first = index.get(k);
        if (first === undefined) { index.set(k, i); continue; }
        if (toCol[i] === null || toCol[i] === '') continue;
        if (allCols.some(c => keyOf(c[i], 'text').key !== keyOf(c[first], 'text').key)) { repeated++; conflicting.add(k); example ??= toCol[i]; }
      }
      const fromCol = from.ds.cols[from.idx];
      // the lookup side should list each key once; when it does not, every row goes to the first match
      if (repeated) {
        const name = this.table(rel.toTable)?.name ?? rel.toTable;
        let affected = 0;
        for (let r = 0; r < fromCol.length; r++) if (conflicting.has(keyOf(fromCol[r], 'text').key)) affected++;
        notes.push(`${name}[${rel.toColumn}] lists ${conflicting.size === 1 ? 'a key' : `${conflicting.size.toLocaleString()} keys`} more than once with different details (like ${String(example)}), so ${affected.toLocaleString()} row${affected === 1 ? '' : 's'} of ${this.table(rel.fromTable)?.name ?? rel.fromTable} ${affected === 1 ? 'takes' : 'take'} the first entry's details and the other ${repeated.toLocaleString()} entr${repeated === 1 ? 'y is' : 'ies are'} not used. Remove the repeats or make the relationship many to many.`);
      }
      return (r: number) => (r < 0 ? -1 : index.get(keyOf(fromCol[r], 'text').key) ?? -1);
    });
    if (maps.some(m => !m)) return null;
    this.notesByPath.set(base + '>' + target, notes);
    return (r: number) => { let x = r; for (const m of maps) x = m!(x); return x; };
  }

  /** Which tables can be reached from `base` (for field compatibility hints). */
  reachable(base: string): Set<string> {
    const out = new Set([base]);
    let grew = true;
    while (grew) {
      grew = false;
      for (const rel of this.activeRels()) {
        if (out.has(rel.fromTable) && !out.has(rel.toTable)) { out.add(rel.toTable); grew = true; }
        else if (rel.cardinality === 'oneToOne' && out.has(rel.toTable) && !out.has(rel.fromTable)) { out.add(rel.fromTable); grew = true; }
      }
    }
    return out;
  }

  // ── Filter contexts ────────────────────────────────────────────────────

  /** Row values for a field (with date level) as category keys, for rows of the field's own table. */
  fieldKeys(f: FieldRef): CatKey[] | null {
    return this.fieldCodes(f)?.rowKeys ?? null;
  }

  /**
   * A column's rows as category keys, built once per dataset and shared: `codes[i]` is the position
   * of row i's key in `keys`, and `rowKeys[i]` is that key itself. Repeated values share one key
   * object, so grouping and filtering 50,000 rows does not make 50,000 new objects every time.
   */
  fieldCodes(f: FieldRef): { codes: Int32Array; keys: CatKey[]; rowKeys: CatKey[] } | null {
    if (!f.table || !f.column) return null;
    const c = this.column(f.table, f.column);
    if (!c) return null;
    let perDs = keyCache.get(c.ds);
    if (!perDs) { perDs = new Map(); keyCache.set(c.ds, perDs); }
    const ck = c.idx + '|' + (f.dateLevel ?? '');
    const hit = perDs.get(ck);
    if (hit) return hit;
    const type = c.ds.types[c.idx];
    const col = c.ds.cols[c.idx];
    const n = col.length;
    const codes = new Int32Array(n);
    const keys: CatKey[] = [];
    const rowKeys: CatKey[] = new Array(n);
    const byRaw = new Map<unknown, number>();
    const byKey = new Map<string, number>();
    for (let i = 0; i < n; i++) {
      const v = col[i];
      const raw = isError(v) ? 'e:' + v.code : v;
      let code = byRaw.get(raw);
      if (code === undefined) {
        const k = keyOf(v, type, f.dateLevel);
        code = byKey.get(k.key);
        if (code === undefined) { code = keys.length; keys.push(k); byKey.set(k.key, code); }
        byRaw.set(raw, code);
      }
      codes[i] = code;
      rowKeys[i] = keys[code];
    }
    // Sort by column: Month shows in the order of Month No
    const head = c.ds.headers[c.idx]?.toLowerCase();
    const byName = !f.dateLevel && c.ds.table.sortBy ? Object.entries(c.ds.table.sortBy).find(([k]) => k.toLowerCase() === head)?.[1] : undefined;
    const by = byName ? c.ds.colIndex.get(byName.toLowerCase()) : undefined;
    if (by !== undefined && by !== c.idx) {
      const other = c.ds.cols[by];
      const sv: (number | string | undefined)[] = new Array(keys.length);
      for (let i = 0; i < n; i++) {
        const code = codes[i];
        if (sv[code] !== undefined) continue;
        const v = other[i];
        if (typeof v === 'number') sv[code] = v; else if (typeof v === 'string' && v.trim()) sv[code] = v.trim().toLowerCase();
      }
      for (let k = 0; k < keys.length; k++) if (sv[k] !== undefined && keys[k].key !== BLANK_KEY) keys[k] = { ...keys[k], sort: sv[k]! };
      for (let i = 0; i < n; i++) rowKeys[i] = keys[codes[i]];
    }
    const out = { codes, keys, rowKeys };
    perDs.set(ck, out);
    return out;
  }

  private testFilter(flt: VisualFilter): ((v: Value, key: string) => boolean) | null {
    if (flt.values) { const set = new Set(flt.values); return (_v, k) => set.has(k); }
    if (!flt.op) return null;
    const t1 = makeConditionTest(flt.op, flt.value ?? '', flt.value2);
    if (!flt.and) return t1;
    const t2 = makeConditionTest(flt.and.op, flt.and.value ?? '', flt.and.value2);
    return flt.and.or ? (v, k) => t1(v, k) || t2(v, k) : (v, k) => t1(v, k) && t2(v, k);
  }

  /** Compute a row mask per table for a set of filters, with relationship propagation. */
  /**
   * The two key columns of a relationship as numbers: `to[i]` is the code of the lookup table's
   * row i and `from[i]` the code of the data table's row i (-1 when no lookup row has that key).
   * Built once per data version, so passing a filter along a relationship compares numbers, not
   * text: filtering a 16-sheet workbook of related tables no longer freezes the page.
   */
  private linkCodes(rel: Relationship): { to: Int32Array; from: Int32Array; n: number } | null {
    const to = this.column(rel.toTable, rel.toColumn), from = this.column(rel.fromTable, rel.fromColumn);
    if (!to || !from) return null;
    let perTo = linkCache.get(to.ds);
    if (!perTo) { perTo = new Map(); linkCache.set(to.ds, perTo); }
    const k = to.idx + '|' + rel.fromTable + '|' + from.idx;
    const hit = perTo.get(k);
    if (hit && hit.fromDs === from.ds) return hit;
    const byKey = new Map<string, number>(), byRaw = new Map<unknown, number>();
    const code = (v: Value, add: boolean) => {
      const raw = isError(v) ? 'e:' + v.code : v;
      let c = byRaw.get(raw);
      if (c !== undefined) return c;
      const key = keyOf(v, 'text').key;
      c = byKey.get(key);
      if (c === undefined) { if (!add) return -1; c = byKey.size; byKey.set(key, c); }
      byRaw.set(raw, c);
      return c;
    };
    const tcol = to.ds.cols[to.idx], fcol = from.ds.cols[from.idx];
    const toCodes = new Int32Array(tcol.length);
    for (let i = 0; i < tcol.length; i++) toCodes[i] = code(tcol[i], true);
    const fromCodes = new Int32Array(fcol.length);
    for (let i = 0; i < fcol.length; i++) fromCodes[i] = code(fcol[i], false);
    const out = { to: toCodes, from: fromCodes, n: byKey.size, fromDs: from.ds };
    perTo.set(k, out);
    return out;
  }

  /**
   * Whether a filter step from table a to table b lies on a shortest path from some filtered table:
   * steps go from the one side to the many side, and both ways on links that filter both ways.
   */
  private shortestSteps(sources: string[], rels: Relationship[], both: Set<string>): (a: string, b: string) => boolean {
    const next = new Map<string, string[]>();
    const add = (a: string, b: string) => { const l = next.get(a) ?? []; l.push(b); next.set(a, l); };
    for (const r of rels) { add(r.toTable, r.fromTable); if (both.has(r.id)) add(r.fromTable, r.toTable); }
    const dists = sources.map(src => {
      const d = new Map([[src, 0]]); const q = [src];
      while (q.length) { const x = q.shift()!; for (const y of next.get(x) ?? []) if (!d.has(y)) { d.set(y, d.get(x)! + 1); q.push(y); } }
      return d;
    });
    return (a, b) => dists.some(d => d.has(a) && d.get(b) === d.get(a)! + 1);
  }

  masks(filters: VisualFilter[]): Map<string, Mask> {
    const secure = this.roleFilters();
    if (secure.length) filters = [...secure, ...filters];
    const out = new Map<string, Mask>();
    const get = (tid: string) => {
      let m = out.get(tid);
      if (!m) { const ds = this.dataset(tid); m = new Uint8Array(ds?.rowCount ?? 0).fill(1); out.set(tid, m); }
      return m;
    };
    const constrained = new Set<string>();
    for (const flt of filters) {
      const f = flt.field;
      if (f.measure || f.agg) continue; // measure and summed-value filters are applied on visual results
      if (!f.table || !f.column || internal(f.table)) continue;
      if (f.column === ROWID) {
        // rows picked by FILTER(table, …) or by context transition
        const set = new Set(flt.values ?? []);
        const m = get(f.table);
        for (let i = 0; i < m.length; i++) if (m[i] && !set.has(String(i))) m[i] = 0;
        constrained.add(f.table);
        continue;
      }
      const c = this.column(f.table, f.column);
      const test = this.testFilter(flt);
      if (!c || !test) continue;
      const fc = this.fieldCodes(f)!;
      const col = c.ds.cols[c.idx];
      const m = get(f.table);
      if (flt.values) {
        // test each distinct value once, then every row by its code
        const ok = new Uint8Array(fc.keys.length);
        const set = new Set(flt.values);
        for (let k = 0; k < fc.keys.length; k++) ok[k] = set.has(fc.keys[k].key) ? 1 : 0;
        const codes = fc.codes;
        for (let i = 0; i < m.length; i++) if (m[i] && !ok[codes[i]]) m[i] = 0;
      } else if (flt.op === 'between' && !flt.and && !isNaN(Number(flt.value)) && !isNaN(Number(flt.value2))) {
        const a = Math.min(Number(flt.value), Number(flt.value2)), b = Math.max(Number(flt.value), Number(flt.value2));
        for (let i = 0; i < m.length; i++) if (m[i]) { const v = col[i]; if (typeof v === 'number' ? v < a || v > b : !test(v, fc.rowKeys[i].key)) m[i] = 0; }
      } else for (let i = 0; i < m.length; i++) if (m[i] && !test(col[i], fc.rowKeys[i].key)) m[i] = 0;
      constrained.add(f.table);
    }
    // propagate from one-side to many-side, repeatedly for chains
    const { rels, both } = this.relsFor(filters);
    // when two active paths lead from a filtered table to another (order lines reached from Orders
    // directly and again through Shipments), the filter takes the shortest one, as a person reads the
    // model: a line with no parcel yet is still an order line of the filtered orders
    const onPath = this.shortestSteps([...constrained], rels, both);
    for (let pass = 0; pass < rels.length + 1 && constrained.size; pass++) {
      let changed = false;
      for (const rel of rels) {
        if (both.has(rel.id) && constrained.has(rel.fromTable) && onPath(rel.fromTable, rel.toTable)) {
          // CROSSFILTER(…, BOTH): the many side filters the one side too
          const link = this.linkCodes(rel);
          if (link) {
            const fm = get(rel.fromTable), allowed = new Uint8Array(link.n);
            for (let i = 0; i < fm.length; i++) if (fm[i] && link.from[i] >= 0) allowed[link.from[i]] = 1;
            const tm = get(rel.toTable);
            let any = false;
            for (let i = 0; i < tm.length; i++) if (tm[i] && !allowed[link.to[i]]) { tm[i] = 0; any = true; }
            if (!constrained.has(rel.toTable)) { constrained.add(rel.toTable); changed = true; }
            if (any) changed = true;
          }
        }
        if (!constrained.has(rel.toTable) || !onPath(rel.toTable, rel.fromTable)) continue;
        const link = this.linkCodes(rel);
        if (!link) continue;
        const tm = get(rel.toTable);
        const allowed = new Uint8Array(link.n);
        for (let i = 0; i < tm.length; i++) if (tm[i]) allowed[link.to[i]] = 1;
        const fm = get(rel.fromTable);
        const fcodes = link.from;
        let any = false;
        for (let i = 0; i < fm.length; i++) if (fm[i] && (fcodes[i] < 0 || !allowed[fcodes[i]])) { fm[i] = 0; any = true; }
        if (!constrained.has(rel.fromTable)) { constrained.add(rel.fromTable); changed = true; }
        if (any) changed = true;
      }
      if (!changed) break;
    }
    return this.bridged(out, filters);
  }

  /**
   * A table the filters cannot reach on their own (Orders, filtered by Products[Category], when
   * only the order lines point at both) is filtered through the table that points at both: an
   * order counts under a category when it has a line in it. The column totals of a visual already
   * worked this way (see bridge.ts); measures did not, so COUNTROWS(Orders), COUNTA(Orders[Gift])
   * and DISTINCTCOUNT(Orders[Status]) gave every category the grand total. A table's mask is
   * worked out the first time it is asked for, so tables a calculation never reads cost nothing.
   */
  private bridged(out: Map<string, Mask>, filters: VisualFilter[]): Map<string, Mask> {
    // a calculation that switches relationships (USERELATIONSHIP, CROSSFILTER) keeps its own reading
    if (filters.some(f => f.field.table === RELKEY)) return out;
    const sources = filters.some(f => f.field.table && !internal(f.field.table) && !f.field.measure && !f.field.agg && this.table(f.field.table));
    if (!sources) return out;
    const model = this;
    const own = new Map(out);
    const done = new Set<string>();
    class Bridged extends Map<string, Mask> {
      get(tid: string): Mask | undefined {
        if (!done.has(tid)) {
          done.add(tid);
          const m = model.bridgeMask(tid, filters, t => own.get(t));
          if (m) super.set(tid, m);
        }
        return super.get(tid);
      }
      has(tid: string): boolean { return this.get(tid) !== undefined; }
    }
    return new Bridged(out);
  }

  private bridgeMask(tid: string, filters: VisualFilter[], maskOf: (t: string) => Mask | undefined): Mask | null {
    if (!this.table(tid)) return null;
    const others = unreachedTables(this, tid, [], filters);
    if (!others.length) return null;
    const br = findBridge(this, tid, others);
    if (!br) return null;
    const toV = bridgeRows(this, tid, br);
    const bds = this.dataset(br.table), vds = this.dataset(tid);
    if (!toV || !bds || !vds) return null;
    const bmask = maskOf(br.table);
    const reached = new Uint8Array(vds.rowCount);
    for (let r = 0; r < bds.rowCount; r++) if (!bmask || bmask[r]) toV(r, v => { reached[v] = 1; });
    const mine = maskOf(tid);
    if (mine) for (let i = 0; i < reached.length; i++) reached[i] &= mine[i];
    return reached;
  }

  // ── Measures ───────────────────────────────────────────────────────────

  private maskCache = new Map<string, Map<string, Mask>>();
  private maskGen = -1;

  /** Row masks for a filter context, memoised per recalculation generation. */
  masksFor(filters: VisualFilter[]): Map<string, Mask> {
    if (this.maskGen !== this.engine.generation) { this.maskCache.clear(); this.maskGen = this.engine.generation; }
    const key = (this.viewAs?.role && !this.inRole ? this.viewAs.role + '\u0002' : '') + JSON.stringify(filters);
    let m = this.maskCache.get(key);
    if (!m) {
      m = this.masks(filters);
      if (this.maskCache.size > 500) this.maskCache.clear();
      this.maskCache.set(key, m);
    }
    return m;
  }

  /** Measures whose calculation items are being applied (innermost last), for SELECTEDMEASURE(). */
  private selected: Measure[] = [];

  /** Evaluate a measure formula under a filter context (DAX-style). */
  evalMeasure(m: Measure | string, filters: VisualFilter[], depth = 0): Value {
    if (depth > 30) return new CellError('#CIRC!', 'Measure references itself');
    if (!this.selected.length && !filters.some(x => internal(x.field.table) || x.field.column === ROWID)) {
      // a plain SUM / AVERAGE / MIN / MAX of a column: one pass over the visible rows, no formula
      const simple = this.simpleMeasure(m);
      if (simple) { const v = this.fieldValue(simple, filters); if (v !== null) return v; }
    }
    if (typeof m !== 'string') {
      // a calculation item picked in the context replaces the measure with the item's formula
      const picked = this.pickedCalcItem(filters);
      if (picked) {
        const rest = filters.filter(f => !(f.field.table === CALCKEY && f.field.column === picked.group.id));
        this.selected.push(m);
        try { return this.evalFormula(picked.item.formula, rest, depth + 1); } finally { this.selected.pop(); }
      }
    }
    return this.evalFormula(typeof m === 'string' ? m : m.formula, filters, depth);
  }

  /** The calculation item that applies first (highest precedence) when one item of a group is picked. */
  private pickedCalcItem(filters: VisualFilter[]): { group: CalcGroup; item: CalcItem } | undefined {
    let best: { group: CalcGroup; item: CalcItem } | undefined;
    for (const f of filters) {
      if (f.field.table !== CALCKEY || f.values?.length !== 1) continue;
      const group = this.wb.calcGroups?.find(g => g.id === f.field.column);
      const item = group?.items.find(i => i.id === f.values![0]);
      if (group && item && (!best || (group.precedence ?? 0) > (best.group.precedence ?? 0))) best = { group, item };
    }
    return best;
  }

  private evalFormula(formula: string, filters: VisualFilter[], depth: number): Value {
    const ast = parseCached('=' + daxToFormula(formula));
    if (ast instanceof FormulaSyntaxError) return new CellError('#NAME?', ast.message);
    try {
      const r = evaluate(ast, this.measureCtx(filters, depth), registry);
      // like Power BI: a measure gives one value; a table of several is an error, not its first cell
      if (r instanceof DaxTable && r.h * r.w > 1) return new CellError('#VALUE!', 'A table of multiple values was supplied where a single value was expected.');
      if (r instanceof DaxTable && r.h === 0) return null;
      return scalar(r);
    } catch (e) {
      if (e instanceof CellError) return e;
      return new CellError('#VALUE!', String(e));
    }
  }

  /** Rows of a table visible under a filter context, as a table value. */
  private tableRows(tid: string, filters: VisualFilter[] | null, c1?: number, c2?: number): DaxTable {
    const ds = this.dataset(tid)!;
    const mask = filters ? this.masksFor(filters).get(tid) : this.secureMask(tid);
    const idx: number[] = [];
    for (let i = 0; i < ds.rowCount; i++) if (!mask || mask[i]) idx.push(i);
    const a = c1 ?? 0, b = c2 ?? ds.headers.length - 1;
    const cols: DaxCol[] = [];
    for (let c = a; c <= b; c++) cols.push({ table: tid, column: ds.headers[c] });
    const t = this.table(tid);
    const totalRowCount = (!filters || filters.length === 0) && t?.big ? t.big.rows : undefined;
    return new DaxTable(idx.map(i => { const row: Value[] = []; for (let c = a; c <= b; c++) row.push(ds.cols[c][i]); return row; }), cols, { table: tid, idx }, totalRowCount);
  }

  private tableMatrix(tid: string, c1: number, c2: number, filters: VisualFilter[]): Matrix {
    return this.tableRows(tid, filters, c1, c2);
  }

  private resolveTableRef(n: Node): Table | undefined {
    if (n.k === 'name') return this.tableByName(n.v);
    if (n.k === 'struct' && n.st.table && !n.st.cols) return this.tableByName(n.st.table);
    return undefined;
  }

  private columnOf(n: Node): { table: Table; column: string } | undefined {
    if (n.k !== 'struct' || !n.st.table || !n.st.cols) return undefined;
    const t = this.tableByName(n.st.table);
    if (!t) return undefined;
    const c = this.column(t.id, n.st.cols[0]);
    return { table: t, column: c ? c.ds.headers[c.idx] : n.st.cols[0] };
  }

  /** Every Table[Column] a node mentions. */
  private columnsIn(n: Node, out: { table: Table; column: string }[] = []): { table: Table; column: string }[] {
    const c = this.columnOf(n);
    if (c) out.push(c);
    if (n.k === 'bin') { this.columnsIn(n.l, out); this.columnsIn(n.r, out); }
    else if (n.k === 'un' || n.k === 'pct') this.columnsIn(n.e, out);
    else if (n.k === 'call') n.args.forEach(a => this.columnsIn(a, out));
    return out;
  }

  /** Filter context for one row of an iterated table (context transition, as CALCULATE does in DAX). */
  private transition(filters: VisualFilter[], row: RowCtx): VisualFilter[] {
    const t = row.t;
    if (t.base) {
      const tid = t.base.table;
      return [...filters.filter(f => f.field.table !== tid), { field: { table: tid, column: ROWID }, values: [String(t.base.idx[row.i])] }];
    }
    let out = filters;
    t.cols.forEach((c, j) => {
      if (!c.table) return;
      const col = this.column(c.table, c.column);
      if (!col) return;
      out = out.filter(f => !sameCol(f, c.table!, c.column));
      out = [...out, { field: { table: c.table, column: col.ds.headers[col.idx] }, values: [keyOf(t.rows[row.i][j], col.ds.types[col.idx]).key] }];
    });
    return out;
  }

  /** Value of Table[Column] (or [Column]) in a row context, following relationships like RELATED(). */
  private rowValue(row: RowCtx, tableId: string | undefined, column: string): { v: Value } | undefined {
    const t = row.t;
    const j = t.find(tableId, column);
    if (j >= 0) return { v: t.rows[row.i][j] };
    if (tableId && t.base) {
      const c = this.column(tableId, column);
      const map = c && this.rowMapper(t.base.table, tableId);
      if (c && map) { const r = map(t.base.idx[row.i]); return { v: r < 0 ? null : c.ds.cols[c.idx][r] }; }
    }
    if (tableId) {
      // a virtual row (VALUES, SUMMARIZE) holding a key of a table that relates to tableId
      for (let k = 0; k < t.cols.length; k++) {
        const from = t.cols[k].table;
        if (!from || from === tableId) continue;
        const map = this.rowMapper(from, tableId);
        const src = this.column(from, t.cols[k].column), c = this.column(tableId, column);
        if (!map || !src || !c) continue;
        const key = keyOf(t.rows[row.i][k], 'text').key;
        const srcCol = src.ds.cols[src.idx];
        for (let r = 0; r < srcCol.length; r++) {
          if (keyOf(srcCol[r], 'text').key !== key) continue;
          const m = map(r);
          return { v: m < 0 ? null : c.ds.cols[c.idx][m] };
        }
      }
    }
    return undefined;
  }

  /** Evaluate a table argument (a table name, FILTER(…), VALUES(…), a column…) to a table value. */
  /** A bare name read where a table is expected: when a measure has the same name, the table is meant. */
  private tableNameWanted: string | null = null;

  private tableArg(n: Node, ctx: EvalContext): DaxTable {
    let r: ReturnType<typeof evaluate>;
    const was = this.tableNameWanted;
    this.tableNameWanted = n.k === 'name' ? n.v : null;
    try { r = evaluate(n, ctx, registry); } finally { this.tableNameWanted = was; }
    if (r instanceof DaxTable) return r;
    if (isError(r)) throw r;
    // a DAX list {"a", "b"} is a one column table
    if (r instanceof Matrix && n.k === 'arr' && r.h === 1 && r.w > 1) return new DaxTable(r.rows[0].map(v => [v]), [{ column: 'Value' }]);
    if (r instanceof Matrix) return new DaxTable(r.rows, Array.from({ length: r.w }, (_, i) => ({ column: i ? `Value${i + 1}` : 'Value' })));
    return new DaxTable([[r]], [{ column: 'Value' }]);
  }

  /** Distinct combinations of some columns of one table. */
  private distinctOf(cols: { table: Table; column: string }[], filters: VisualFilter[] | null): DaxTable {
    const tid = cols[0].table.id;
    if (cols.some(c => c.table.id !== tid)) throw new CellError('#VALUE!', 'All columns must come from the same table');
    const ds = this.dataset(tid)!;
    const idx = cols.map(c => { const x = this.column(tid, c.column); if (!x) throw new CellError('#REF!', `No column ${c.table.name}[${c.column}]`); return x.idx; });
    const mask = filters ? this.masksFor(filters).get(tid) : this.secureMask(tid);
    const seen = new Set<string>();
    const rows: Value[][] = [];
    for (let i = 0; i < ds.rowCount; i++) {
      if (mask && !mask[i]) continue;
      const row = idx.map(c => ds.cols[c][i]);
      const k = row.map((v, j) => keyOf(v, ds.types[idx[j]]).key).join('\u0001');
      if (seen.has(k)) continue;
      seen.add(k); rows.push(row);
    }
    return new DaxTable(rows, idx.map(c => ({ table: tid, column: ds.headers[c] })));
  }

  /** Filters that a table value puts on the context when used as a CALCULATE argument. */
  private tableFilter(out: VisualFilter[], t: DaxTable): VisualFilter[] {
    if (t.base) {
      const tid = t.base.table;
      return [...out.filter(f => f.field.table !== tid), { field: { table: tid, column: ROWID }, values: t.base.idx.map(String) }];
    }
    let next = out;
    t.cols.forEach((c, j) => {
      if (!c.table) return;
      const col = this.column(c.table, c.column);
      if (!col) return;
      const type = col.ds.types[col.idx];
      next = [...next.filter(f => !sameCol(f, c.table!, c.column)), { field: { table: c.table, column: col.ds.headers[col.idx] }, values: [...new Set(t.rows.map(r => keyOf(r[j], type).key))] }];
    });
    return next;
  }

  /** Remove filters on a table and on the tables it looks up (DAX's expanded table). `onlyGroup`: just the visual's own rows and columns (ALLSELECTED). */
  private withoutTable(out: VisualFilter[], tid: string, onlyGroup = false): VisualFilter[] {
    const tables = this.reachable(tid);
    return out.filter(f => !(f.field.table && !internal(f.field.table) && tables.has(f.field.table) && (!onlyGroup || f.group)));
  }

  /** The window of dates a time-intelligence call picks, on its date column, under a filter context. */
  private timeRange(a: Node & { k: 'call' }, filters: VisualFilter[], ctx: EvalContext): { field: FieldRef; table: Table; column: string; range: [number, number] | null } {
    const col = a.args[0] ? this.columnOf(a.args[0]) : undefined;
    if (!col) throw new CellError('#VALUE!', `${a.name}() expects a date column, e.g. ${a.name}(Calendar[Date])`);
    const c = this.column(col.table.id, col.column);
    if (!c) throw new CellError('#REF!', `No column ${col.table.name}[${col.column}]`);
    const field = { table: col.table.id, column: c.ds.headers[c.idx] };
    const extra = a.args.slice(1).map(x => (x.k === 'name' ? x.v : scalar(evaluate(x, ctx, registry))));
    if (a.name === 'DATESBETWEEN' || a.name === 'DATESINPERIOD') return { field, table: col.table, column: field.column, range: explicitWindow(a.name, extra, c.ds.cols[c.idx]) };
    const b = this.dateBounds(filters, col.table.id, field.column);
    return { field, table: col.table, column: field.column, range: b ? timeWindow(a.name, b[0], b[1], extra) : null };
  }

  /** Dates of a column inside a window, as a one column table (time-intelligence functions used as tables). */
  private datesIn(table: Table, column: string, range: [number, number] | null): DaxTable {
    const c = this.column(table.id, column)!;
    const seen = new Set<number>(), rows: Value[][] = [];
    if (range) for (const v of c.ds.cols[c.idx]) {
      if (typeof v !== 'number' || v < range[0] || v >= range[1] + 1 || seen.has(v)) continue;
      seen.add(v); rows.push([v]);
    }
    rows.sort((x, y) => (x[0] as number) - (y[0] as number));
    return new DaxTable(rows, [{ table: table.id, column: c.ds.headers[c.idx] }]);
  }

  private relationshipOf(a: Node, b: Node, fn: string): Relationship {
    const x = this.columnOf(a), y = this.columnOf(b);
    if (!x || !y) throw new CellError('#VALUE!', `${fn}() expects two columns, e.g. ${fn}(Sales[ShipDate], Dates[Date])`);
    const same = (t: string, c: string, col: { table: Table; column: string }) => t === col.table.id && c.toLowerCase() === col.column.toLowerCase();
    const rel = this.wb.relationships.find(r => (same(r.fromTable, r.fromColumn, x) && same(r.toTable, r.toColumn, y)) || (same(r.fromTable, r.fromColumn, y) && same(r.toTable, r.toColumn, x)));
    if (!rel) throw new CellError('#VALUE!', `There is no relationship between ${x.table.name}[${x.column}] and ${y.table.name}[${y.column}]. Add it on the Relationships tab first.`);
    return rel;
  }

  /** Apply CALCULATE filter arguments to a filter context. */
  private applyCalcArgs(filters: VisualFilter[], args: Node[], ctx: EvalContext, depth: number): VisualFilter[] {
    const ev = (n: Node) => evaluate(n, ctx, registry);
    let out = [...filters];
    for (const a of args) {
      if (a.k === 'call' && (TIME_FNS.has(a.name) || a.name === 'DATESBETWEEN' || a.name === 'DATESINPERIOD')) {
        const w = this.timeRange(a, out, ctx);
        // the whole date table's filters give way, like DAX does for a marked date table
        out = w.table.dateTable ? out.filter(f => f.field.table !== w.table.id) : out.filter(f => !sameCol(f, w.table.id, w.column));
        if (!w.range) { out.push({ field: w.field, values: [] }); continue; }
        out.push({ field: w.field, op: 'between', value: String(w.range[0]), value2: String(w.range[1] + 0.99999) });
        continue;
      }
      if (a.k === 'bin' && (a.op === '=' || a.op === 'IN') && a.l.k === 'struct' && a.l.st.table && a.l.st.cols && this.calcGroupByName(a.l.st.table)) {
        // a calculation group used as a filter: 'Time Calcs'[Name] = "YTD"
        const g = this.calcGroupByName(a.l.st.table)!;
        const r = ev(a.r);
        const names = (r instanceof Matrix ? r.flat() : [r]).map(v => String(v ?? '').toLowerCase());
        const ids = g.items.filter(i => names.includes(i.name.toLowerCase())).map(i => i.id);
        out = [...out.filter(f => !(f.field.table === CALCKEY && f.field.column === g.id)), { field: { table: CALCKEY, column: g.id }, values: ids }];
        continue;
      }
      if (a.k === 'call' && a.name === 'ALLSELECTED') {
        // only the visual's own rows and columns give way; slicers and page filters stay
        if (!a.args.length) { out = out.filter(f => !f.group); continue; }
        for (const x of a.args) {
          const t = this.resolveTableRef(x);
          if (t) { out = this.withoutTable(out, t.id, true); continue; }
          const col = this.columnOf(x);
          if (col) { out = out.filter(f => !(f.group && sameCol(f, col.table.id, col.column))); continue; }
          throw new CellError('#VALUE!', 'ALLSELECTED() expects a table or column');
        }
        continue;
      }
      if (a.k === 'call' && (a.name === 'ALL' || a.name === 'REMOVEFILTERS' || a.name === 'ALLNOBLANKROW' || a.name === 'ALLCROSSFILTERED')) {
        if (!a.args.length) { out = out.filter(f => internal(f.field.table)); continue; }
        for (const x of a.args) {
          const t = this.resolveTableRef(x);
          if (t) { out = this.withoutTable(out, t.id); continue; }
          const col = this.columnOf(x);
          if (col) { out = out.filter(f => !sameCol(f, col.table.id, col.column)); continue; }
          const g = x.k === 'name' ? this.calcGroupByName(x.v) : x.k === 'struct' && x.st.table ? this.calcGroupByName(x.st.table) : undefined;
          if (g) { out = out.filter(f => !(f.field.table === CALCKEY && f.field.column === g.id)); continue; }
          throw new CellError('#VALUE!', `${a.name}() expects a table or column`);
        }
        continue;
      }
      if (a.k === 'call' && a.name === 'ALLEXCEPT') {
        const t = a.args[0] && this.resolveTableRef(a.args[0]);
        if (!t) throw new CellError('#VALUE!', 'ALLEXCEPT() expects a table, then the columns to keep');
        const keep = a.args.slice(1).map(x => this.columnOf(x)).filter((x): x is { table: Table; column: string } => !!x);
        const tables = this.reachable(t.id);
        out = out.filter(f => !f.field.table || internal(f.field.table) || !tables.has(f.field.table) || keep.some(k => sameCol(f, k.table.id, k.column)));
        continue;
      }
      if (a.k === 'call' && a.name === 'USERELATIONSHIP') {
        const rel = this.relationshipOf(a.args[0], a.args[1], 'USERELATIONSHIP');
        out.push({ field: { table: RELKEY, column: rel.id }, op: 'eq', value: 'use' });
        continue;
      }
      if (a.k === 'call' && a.name === 'CROSSFILTER') {
        const rel = this.relationshipOf(a.args[0], a.args[1], 'CROSSFILTER');
        const d = a.args[2];
        const dir = String(d?.k === 'name' ? d.v : d ? scalar(ev(d)) : 'ONEWAY').toUpperCase();
        out.push({ field: { table: RELKEY, column: rel.id }, op: 'eq', value: dir === 'NONE' || dir === '0' ? 'none' : dir === 'BOTH' || dir === '2' ? 'both' : 'oneway' });
        continue;
      }
      if (a.k === 'call' && a.name === 'TREATAS') {
        const src = this.tableArg(a.args[0], ctx);
        a.args.slice(1).forEach((x, j) => {
          const col = this.columnOf(x);
          if (!col) throw new CellError('#VALUE!', 'TREATAS() expects a table, then the columns it applies to');
          const c = this.column(col.table.id, col.column);
          if (!c) throw new CellError('#REF!', `No column ${col.table.name}[${col.column}]`);
          const type = c.ds.types[c.idx];
          out = [...out.filter(f => !sameCol(f, col.table.id, col.column)), { field: { table: col.table.id, column: c.ds.headers[c.idx] }, values: [...new Set(src.rows.map(r => keyOf(r[j] ?? null, type).key))] }];
        });
        continue;
      }
      if (a.k === 'call' && a.name === 'KEEPFILTERS' && a.args[0]) {
        // add the filter on top of the existing ones instead of replacing them
        const extra = this.applyCalcArgs([], [a.args[0]], ctx, depth).filter(f => !filters.some(g => JSON.stringify(g) === JSON.stringify(f)));
        out = [...out, ...extra];
        continue;
      }
      if (a.k === 'bin' && ['=', '<>', '<', '>', '<=', '>=', 'IN'].includes(a.op) && this.columnOf(a.l) && !this.columnsIn(a.r).length) {
        const col = this.columnOf(a.l)!;
        const c = this.column(col.table.id, col.column);
        if (!c) throw new CellError('#REF!', `No column ${col.table.name}[${col.column}]`);
        const field: FieldRef = { table: col.table.id, column: c.ds.headers[c.idx] };
        const type = c.ds.types[c.idx];
        out = out.filter(f => !sameCol(f, col.table.id, col.column));
        if (a.op === 'IN') {
          const r = ev(a.r);
          const list = r instanceof Matrix ? r.flat() : [r];
          out.push({ field, values: list.map(v => keyOf(v, type).key) });
          continue;
        }
        const v = scalar(ev(a.r));
        if (isError(v)) throw v;
        const opMap: Record<string, CondOp> = { '<>': 'neq', '<': 'lt', '>': 'gt', '<=': 'lte', '>=': 'gte' };
        if (a.op === '=') out.push({ field, values: [keyOf(v, type).key] });
        else out.push({ field, op: opMap[a.op], value: v === null ? '' : String(v) });
        continue;
      }
      const cols = this.columnsIn(a);
      if (a.k === 'bin' || a.k === 'un' || (a.k === 'call' && (a.name === 'NOT' || a.name === 'AND' || a.name === 'OR' || a.name === 'ISBLANK' || a.name === 'CONTAINSSTRING' || a.name === 'SEARCH'))) {
        // a true/false condition: the rows of its table where it holds, ignoring the filters on the columns it uses
        if (!cols.length) {
          const v = scalar(ev(a));
          if (isError(v)) throw v;
          if (!v) out = [...out, { field: { table: this.wb.tables[0]?.id ?? '', column: ROWID }, values: [] }];
          continue;
        }
        const tid = cols[0].table.id;
        if (cols.some(c => c.table.id !== tid)) throw new CellError('#VALUE!', 'A CALCULATE condition can only use columns from one table. Use FILTER() for more.');
        out = out.filter(f => !cols.some(c => sameCol(f, c.table.id, c.column)) && !(f.field.table === tid && f.field.column === ROWID));
        const all = this.tableRows(tid, null);
        const keep: number[] = [];
        for (let i = 0; i < all.h; i++) {
          const v = scalar(evaluate(a, this.measureCtx(filters, depth + 1, { t: all, i }, ctx), registry));
          if (v === true || (typeof v === 'number' && v !== 0)) keep.push(all.base!.idx[i]);
        }
        out.push({ field: { table: tid, column: ROWID }, values: keep.map(String) });
        continue;
      }
      // a table: FILTER(…), VALUES(…), ALL(column) with conditions, CALCULATETABLE(…), a table name…
      const t = this.tableArg(a, ctx);
      out = this.tableFilter(out, t);
    }
    return out;
  }

  /** Earliest and latest date of a column in a filter context (whole periods when grouped by year/quarter/month). */
  private dateBounds(filters: VisualFilter[], tid: string, column: string): [number, number] | null {
    const c = this.column(tid, column);
    if (!c) return null;
    const mask = this.masksFor(filters).get(tid);
    let lo = Infinity, hi = -Infinity;
    c.ds.cols[c.idx].forEach((v, i) => { if (typeof v === 'number' && (!mask || mask[i])) { if (v < lo) lo = v; if (v > hi) hi = v; } });
    for (const f of filters) {
      if (!sameCol(f, tid, column) || !f.field.dateLevel || f.values?.length !== 1) continue;
      const b = periodBounds(f.values[0]);
      if (b) { lo = b[0]; hi = b[1]; }
    }
    return isFinite(lo) ? [lo, hi] : null;
  }

  /** DAX functions that work on tables or need the filter context. Undefined = use the normal function. */
  private daxFn(name: string, args: Node[], caller: EvalContext, filters: VisualFilter[], depth: number, row?: RowCtx): Result | undefined {
    const rowCtx = (t: DaxTable, i: number, f = filters) => this.measureCtx(f, depth + 1, { t, i, outer: row }, caller);
    const evIn = (n: Node, c: EvalContext) => scalar(evaluate(n, c, registry));
    const orderOf = (n: Node | undefined, dflt: 'asc' | 'desc') => {
      if (!n || n.k === 'empty') return dflt;
      const v = n.k === 'name' ? n.v : scalar(evaluate(n, caller, registry));
      const s = String(v).toUpperCase();
      return s === 'ASC' || s === '1' || s === 'TRUE' ? 'asc' : 'desc';
    };
    if (row && ROW_BLIND.has(name) && args.some(a => a.k === 'struct' && a.st.table && a.st.cols)) {
      // aggregations ignore the row context: MAX(Sales[Date]) inside FILTER(ALL(…)) is the max under the filters
      return evaluate({ k: 'call', name, args }, this.measureCtx(filters, depth + 1, undefined, caller), registry);
    }
    switch (name) {
      case 'COUNTROWS': {
        // COUNTROWS(Table): count the visible rows straight from the filter mask, without copying
        // every row and column of the table into a table value first ("% Express" per group)
        const a0 = args[0];
        // a measure that has a table's name ("Orders" counting Orders[Order_ID]): COUNTROWS means the table
        if (args.length !== 1 || !a0 || (a0.k === 'name' && this.measureByName(a0.v) && !this.tableByName(a0.v))) return undefined;
        const t = this.resolveTableRef(a0);
        if (!t || t.big) return undefined;
        const ds = this.dataset(t.id);
        if (!ds) return undefined;
        const mask = this.masksFor(filters).get(t.id);
        if (!mask) return ds.rowCount;
        let n = 0;
        for (let i = 0; i < ds.rowCount; i++) if (mask[i]) n++;
        return n;
      }
      case 'FILTER': {
        if (args.length !== 2) return undefined;
        const t = this.tableArg(args[0], caller);
        const keep: number[] = [];
        for (let i = 0; i < t.h; i++) {
          const v = evIn(args[1], rowCtx(t, i));
          if (isError(v)) return v;
          if (v === true || (typeof v === 'number' && v !== 0)) keep.push(i);
        }
        return t.subset(keep);
      }
      case 'ALL': case 'REMOVEFILTERS': case 'ALLSELECTED': case 'ALLNOBLANKROW': case 'ALLEXCEPT': case 'ALLCROSSFILTERED': {
        if (!args.length) return undefined;
        // ALLSELECTED keeps slicers and page filters, dropping only the visual's own rows and columns
        const keep = name === 'ALLSELECTED' ? filters.filter(f => !f.group) : null;
        const t = this.resolveTableRef(args[0]);
        if (t) return this.tableRows(t.id, keep);
        const cols = args.map(a => this.columnOf(a));
        if (cols.some(c => !c)) return undefined;
        return this.distinctOf(cols as { table: Table; column: string }[], keep);
      }
      case 'CALENDAR': {
        if (args.length < 2) return undefined;
        const a = evIn(args[0], caller), b = evIn(args[1], caller);
        if (typeof a !== 'number' || typeof b !== 'number') return new CellError('#VALUE!', 'CALENDAR needs a start date and an end date');
        return new DaxTable(calendarRows(a, b, 1).slice(1).map(r => [r[0]]), [{ column: 'Date' }]);
      }
      case 'CALENDARAUTO': {
        const range = modelDateRange(this);
        if (!range) return new CellError('#VALUE!', 'CALENDARAUTO found no date columns in the model');
        const endMonth = args[0] ? Number(evIn(args[0], caller)) : (fiscalStart(this.wb) + 10) % 12 + 1;
        const start = endMonth >= 1 && endMonth <= 12 ? (endMonth % 12) + 1 : 1;
        const [a, b] = wholeYears(range[0], range[1], start);
        return new DaxTable(calendarRows(a, b, start).slice(1).map(r => [r[0]]), [{ column: 'Date' }]);
      }
      case 'SELECTEDMEASURE': case 'SELECTEDMEASURENAME': case 'SELECTEDMEASUREFORMATSTRING': case 'ISSELECTEDMEASURE': {
        const m = this.selected[this.selected.length - 1];
        if (!m) return new CellError('#VALUE!', `${name}() only works inside a calculation group item`);
        if (name === 'SELECTEDMEASURENAME') return m.name;
        if (name === 'SELECTEDMEASUREFORMATSTRING') return m.format ?? '';
        if (name === 'ISSELECTEDMEASURE') return args.some(a => a.k === 'struct' && !a.st.table && a.st.cols?.[0]?.toLowerCase() === m.name.toLowerCase());
        // the measure itself, without the item, under the current filters
        this.selected.pop();
        try { return this.evalMeasure(m, row ? this.transition(filters, row) : filters, depth + 1); } finally { this.selected.push(m); }
      }
      case 'VALUES': case 'DISTINCT': {
        if (args.length !== 1) return undefined;
        const t = this.resolveTableRef(args[0]);
        if (t) return this.tableRows(t.id, filters);
        const col = this.columnOf(args[0]);
        if (col) return this.distinctOf([col], filters);
        return this.tableArg(args[0], caller).distinct();
      }
      case 'CALCULATETABLE': {
        if (!args.length) return undefined;
        const base = row ? this.transition(filters, row) : filters;
        const next = this.applyCalcArgs(base, args.slice(1), caller, depth);
        return this.tableArg(args[0], this.measureCtx(next, depth + 1, undefined, caller));
      }
      case 'RELATEDTABLE': {
        if (!args[0]) return undefined;
        return this.tableArg(args[0], row ? this.measureCtx(this.transition(filters, row), depth + 1, undefined, caller) : caller);
      }
      case 'EARLIER': case 'EARLIEST': {
        let r = row?.outer;
        if (name === 'EARLIEST') while (r?.outer) r = r.outer;
        else for (let n = args[1] ? Number(evIn(args[1], caller)) : 1; n > 1 && r; n--) r = r.outer;
        if (!r) throw new CellError('#VALUE!', `${name}() only works inside a nested row context, like FILTER inside SUMX`);
        const n = args[0];
        if (n?.k !== 'struct' || !n.st.cols) throw new CellError('#VALUE!', `${name}() expects a column`);
        const tid = n.st.table ? this.tableByName(n.st.table)?.id : undefined;
        const v = this.rowValue(r, tid, n.st.cols[0]);
        if (!v) throw new CellError('#REF!', `No column ${n.st.cols[0]} in the outer row`);
        return v.v;
      }
      case 'RANKX': {
        if (args.length < 2) return undefined;
        const t = this.tableArg(args[0], caller);
        const vals: number[] = [];
        for (let i = 0; i < t.h; i++) { const v = evIn(args[1], rowCtx(t, i)); if (typeof v === 'number') vals.push(v); else if (v === null) vals.push(0); }
        const cur = args[2] && args[2].k !== 'empty' ? evIn(args[2], caller) : evIn(args[1], caller);
        if (isError(cur)) return cur;
        const x = typeof cur === 'number' ? cur : cur === null ? 0 : NaN;
        if (isNaN(x)) return null;
        const asc = orderOf(args[3], 'desc') === 'asc';
        const dense = args[4]?.k === 'name' ? args[4].v.toUpperCase() === 'DENSE' : String(args[4] ? evIn(args[4], caller) : '').toUpperCase() === 'DENSE';
        const better = (v: number) => (asc ? v < x : v > x);
        return 1 + (dense ? new Set(vals.filter(better)).size : vals.filter(better).length);
      }
      case 'TOPN': {
        if (args.length < 2) return undefined;
        const n = Number(evIn(args[0], caller));
        const t = this.tableArg(args[1], caller);
        if (!args[2]) return t.subset(Array.from({ length: Math.min(n, t.h) }, (_, i) => i));
        const asc = orderOf(args[3], 'desc') === 'asc';
        const keyed = Array.from({ length: t.h }, (_, i) => ({ i, v: evIn(args[2], rowCtx(t, i)) }));
        keyed.sort((a, b) => (asc ? 1 : -1) * cmp(a.v, b.v));
        // ties at the cut-off are kept, like DAX
        let k = Math.min(n, keyed.length);
        while (k > 0 && k < keyed.length && cmp(keyed[k].v, keyed[k - 1].v) === 0) k++;
        return t.subset(keyed.slice(0, k).map(x => x.i).sort((a, b) => a - b));
      }
      case 'ADDCOLUMNS': {
        if (args.length < 3) return undefined;
        const t = this.tableArg(args[0], caller);
        const names: string[] = [], exprs: Node[] = [];
        for (let k = 1; k + 1 < args.length; k += 2) { names.push(String(evIn(args[k], caller))); exprs.push(args[k + 1]); }
        const rows = t.rows.map((r, i) => { const c = rowCtx(t, i); return [...r, ...exprs.map(e => evIn(e, c))]; });
        return new DaxTable(rows, [...t.cols, ...names.map(column => ({ column }))], t.base);
      }
      case 'SELECTCOLUMNS': {
        if (args.length < 3) return undefined;
        const t = this.tableArg(args[0], caller);
        const cols: DaxCol[] = [], exprs: Node[] = [];
        for (let k = 1; k + 1 < args.length; k += 2) {
          const col = this.columnOf(args[k + 1]);
          cols.push({ column: String(evIn(args[k], caller)), table: col?.table.id, source: col?.column });
          exprs.push(args[k + 1]);
        }
        return new DaxTable(t.rows.map((_, i) => { const c = rowCtx(t, i); return exprs.map(e => evIn(e, c)); }), cols);
      }
      case 'SUMMARIZE': case 'SUMMARIZECOLUMNS': case 'GROUPBY': {
        if (name === 'GROUPBY' && !this.resolveTableRef(args[0] ?? { k: 'empty' })) return undefined;
        let k = 0;
        let t: DaxTable | null = null;
        if (name !== 'SUMMARIZECOLUMNS') { t = this.tableArg(args[0], caller); k = 1; }
        const groups: { table: Table; column: string }[] = [];
        for (; k < args.length && this.columnOf(args[k]); k++) groups.push(this.columnOf(args[k])!);
        const names: string[] = [], exprs: Node[] = [];
        for (; k + 1 < args.length; k += 2) { names.push(String(evIn(args[k], caller))); exprs.push(args[k + 1]); }
        if (!groups.length) return undefined;
        if (!t) t = this.tableRows(groups[0].table.id, filters);
        const seen = new Map<string, Value[]>();
        for (let i = 0; i < t.h; i++) {
          const vals = groups.map(g => this.rowValue({ t: t!, i }, g.table.id, g.column)?.v ?? null);
          const key = vals.map(v => keyOf(v, 'text').key).join('\u0001');
          if (!seen.has(key)) seen.set(key, vals);
        }
        const gt = new DaxTable([...seen.values()], groups.map(g => ({ table: g.table.id, column: g.column })));
        const rows = gt.rows.map((r, i) => {
          const c = this.measureCtx(this.transition(filters, { t: gt, i }), depth + 1, undefined, caller);
          return [...r, ...exprs.map(e => evIn(e, c))];
        });
        return new DaxTable(rows, [...gt.cols, ...names.map(column => ({ column }))]);
      }
      case 'GENERATESERIES': {
        if (args.length < 2) return undefined;
        const a = Number(evIn(args[0], caller)), b = Number(evIn(args[1], caller)), step = args[2] ? Number(evIn(args[2], caller)) : 1;
        if (!(step > 0) || !isFinite(a) || !isFinite(b)) return new CellError('#VALUE!', 'GENERATESERIES needs a start, an end and a positive step');
        // a series longer than the cap is an error, not a shorter series that looks complete
        const count = b < a ? 0 : Math.floor((b - a) / step + 1e-9) + 1;
        if (count > SERIES_LIMIT) return new CellError('#NUM!', `GENERATESERIES(${cleanNum(a)}, ${cleanNum(b)}${args[2] ? `, ${cleanNum(step)}` : ''}) would make ${count.toLocaleString()} rows; at most ${SERIES_LIMIT.toLocaleString()} can be made here. Use a bigger step or a shorter range.`);
        const rows: Value[][] = [];
        for (let x = a, n = 0; x <= b + 1e-9 && n < count; n++, x = a + n * step) rows.push([cleanNum(x)]);
        return new DaxTable(rows, [{ column: 'Value' }]);
      }
      case 'CONCATENATEX': {
        if (args.length < 2) return undefined;
        const t = this.tableArg(args[0], caller);
        const delim = args[2] ? String(evIn(args[2], caller) ?? '') : '';
        let items = Array.from({ length: t.h }, (_, i) => ({ v: evIn(args[1], rowCtx(t, i)), o: args[3] ? evIn(args[3], rowCtx(t, i)) : 0 }));
        if (args[3]) { const asc = orderOf(args[4], 'asc') === 'asc'; items = items.sort((x, y) => (asc ? 1 : -1) * cmp(x.o, y.o)); }
        return items.filter(x => x.v !== null && x.v !== '').map(x => String(x.v)).join(delim);
      }
      case 'ISFILTERED': case 'ISCROSSFILTERED': case 'HASONEFILTER': case 'ISINSCOPE': {
        const n = args[0];
        if (!n) return undefined;
        const t = this.resolveTableRef(n), col = this.columnOf(n);
        if (!t && !col) return undefined;
        const tid = (t ?? col!.table).id;
        const hits = filters.filter(f => f.field.table === tid && (t ? true : sameCol(f, tid, col!.column)) && (f.values || f.op));
        if (name === 'ISCROSSFILTERED') { const m = this.masksFor(filters).get(tid); return !!m && m.some(x => !x); }
        if (name === 'ISFILTERED') return hits.length > 0;
        if (name === 'ISINSCOPE' && filters.some(f => f.group)) return hits.some(f => f.group);
        return hits.some(f => f.values?.length === 1 && !f.field.dateLevel);
      }
      case 'FIRSTDATE': case 'LASTDATE': case 'STARTOFMONTH': case 'ENDOFMONTH': case 'STARTOFQUARTER': case 'ENDOFQUARTER': case 'STARTOFYEAR': case 'ENDOFYEAR': case 'FIRSTNONBLANK': case 'LASTNONBLANK': {
        const col = args[0] && this.columnOf(args[0]);
        if (!col) return undefined;
        const b = this.dateBounds(filters, col.table.id, col.column);
        if (!b) return null;
        if (name === 'FIRSTNONBLANK' || name === 'LASTNONBLANK') return name === 'FIRSTNONBLANK' ? b[0] : b[1];
        const [from, to] = timeWindow(name, b[0], b[1], args.slice(1).map(a => evIn(a, caller)));
        return name.startsWith('END') || name === 'LASTDATE' ? to : from;
      }
      case 'DATESYTD': case 'DATESMTD': case 'DATESQTD': case 'SAMEPERIODLASTYEAR': case 'DATEADD': case 'PARALLELPERIOD': case 'DATESBETWEEN': case 'DATESINPERIOD':
      case 'PREVIOUSDAY': case 'PREVIOUSMONTH': case 'PREVIOUSQUARTER': case 'PREVIOUSYEAR': case 'NEXTDAY': case 'NEXTMONTH': case 'NEXTQUARTER': case 'NEXTYEAR': {
        // used as a table (COUNTROWS(DATESYTD(…)), FILTER(DATESINPERIOD(…), …)): the dates of the column in the window
        if (!args[0] || !this.columnOf(args[0])) return undefined;
        const w = this.timeRange({ k: 'call', name, args }, row ? this.transition(filters, row) : filters, caller);
        return this.datesIn(w.table, w.column, w.range);
      }
      case 'USERELATIONSHIP': case 'CROSSFILTER': case 'KEEPFILTERS': case 'TREATAS':
        if (name === 'KEEPFILTERS' && args[0]) return evaluate(args[0], caller, registry);
        return new CellError('#VALUE!', `${name}() only works as a filter inside CALCULATE`);
    }
    return moreDax(this.daxApi(caller, filters, depth, row), name, args);
  }

  /** A DAX table expression (a calculated table) worked out with no filters. */
  evalTable(dax: string): DaxTable | CellError {
    const ast = parseCached('=' + daxToFormula(dax));
    if (ast instanceof FormulaSyntaxError) return new CellError('#NAME?', ast.message);
    try { return this.tableArg(ast, this.measureCtx([], 0)); } catch (e) { return e instanceof CellError ? e : new CellError('#VALUE!', String((e as Error)?.message ?? e)); }
  }

  /** What the extra DAX functions (daxMore.ts) need from the model, for one call. */
  private daxApi(caller: EvalContext, filters: VisualFilter[], depth: number, row?: RowCtx): DaxApi {
    return {
      model: this, filters, row, caller,
      ev: (n, c = caller) => scalar(evaluate(n, c, registry)),
      evRaw: (n, c = caller) => evaluate(n, c, registry),
      table: (n, c = caller) => this.tableArg(n, c),
      rowCtx: (t, i, f = filters) => this.measureCtx(f, depth + 1, { t, i, outer: row }, caller),
      ctxFor: f => this.measureCtx(f, depth + 1, undefined, caller),
      columnOf: n => this.columnOf(n),
      tableOf: n => this.resolveTableRef(n),
      rowValue: (r, tid, col) => this.rowValue(r, tid, col),
      tableRows: (tid, f) => this.tableRows(tid, f),
      distinctOf: (cols, f) => this.distinctOf(cols, f),
      transition: (f, r) => this.transition(f, r),
      user: () => this.viewAs?.user || 'me@meebi.local',
    };
  }

  private measureCtx(filters: VisualFilter[], depth: number, row?: RowCtx, outer?: EvalContext): EvalContext {
    const measureFilters = () => (row ? this.transition(filters, row) : filters);
    const ctx: EvalContext = {
      row: 0, col: 0,
      range: (sheetName, range) => {
        const sh = sheetName ? this.wb.sheets.find(s => s.name.toLowerCase() === sheetName.toLowerCase()) : this.wb.sheets[0];
        if (!sh) throw new CellError('#REF!', `No sheet ${sheetName ?? ''}`);
        const r1 = Math.min(range.r1, range.r2);
        const r2 = Math.max(range.r1, range.r2);
        const c1 = Math.min(range.c1, range.c2);
        const c2 = Math.max(range.c1, range.c2);
        const rows: Value[][] = [];
        for (let r = r1; r <= r2; r++) {
          const rowVals: Value[] = [];
          for (let c = c1; c <= c2; c++) {
            const raw = sh.rows[r]?.[c] ?? null;
            const v = (typeof raw === 'string' && raw.startsWith('=')) && this.engine
              ? this.engine.getValue(sh.id, r, c)
              : raw;
            rowVals.push(v);
          }
          rows.push(rowVals);
        }
        return new Matrix(rows, { sheet: sh.name, range: { r1, c1, r2, c2 } });
      },
      struct: st => {
        if (!st.table) {
          const name = st.cols?.[0];
          if (row && name) {
            // in a row context: a column of the current row (ADDCOLUMNS and SUMMARIZE names too)
            const v = this.rowValue(row, undefined, name);
            if (v) return v.v;
          }
          const mm = name ? this.measureByName(name) : undefined;
          if (mm) return this.evalMeasure(mm, measureFilters(), depth + 1);
          if (row && name && row.t.base) {
            const c = this.column(row.t.base.table, name);
            if (c) return c.ds.cols[c.idx][row.t.base.idx[row.i]];
          }
          throw new CellError('#NAME?', `Unknown measure [${name}]`);
        }
        let t = this.tableByName(st.table);
        if (!t) {
          const sh = this.wb.sheets.find(s => s.name.toLowerCase() === st.table!.toLowerCase());
          if (sh) {
            const sheetTable = this.wb.tables.find(tbl => tbl.sheetId === sh.id);
            if (sheetTable) {
              t = sheetTable;
            } else if (st.cols && st.cols[0]) {
              const targetColName = st.cols[0].trim().toLowerCase();
              let colIdx = -1;
              const headerRow = sh.rows[0] ?? [];
              for (let c = 0; c < Math.max(headerRow.length, sh.colCount); c++) {
                if (String(headerRow[c] ?? '').trim().toLowerCase() === targetColName) {
                  colIdx = c;
                  break;
                }
              }
              if (colIdx === -1 && /^[A-Za-z]+$/.test(st.cols[0])) {
                colIdx = lettersToCol(st.cols[0].toUpperCase());
              }
              if (colIdx >= 0) {
                const vals: Value[][] = [];
                const startR = (sh.rows[0]?.[colIdx] !== null && String(sh.rows[0]?.[colIdx] ?? '').trim().toLowerCase() === targetColName) ? 1 : 0;
                for (let r = startR; r < sh.rows.length; r++) {
                  const raw = sh.rows[r]?.[colIdx] ?? null;
                  const v = (typeof raw === 'string' && raw.startsWith('=')) && this.engine
                    ? this.engine.getValue(sh.id, r, colIdx)
                    : raw;
                  vals.push([v]);
                }
                return new Matrix(vals, { sheet: sh.name, range: { r1: startR, c1: colIdx, r2: Math.max(startR, sh.rows.length - 1), c2: colIdx } });
              }
            }
          }
        }
        if (!t) throw new CellError('#REF!', `No table or sheet ${st.table}`);
        const ds = this.dataset(t.id)!;
        let c1 = 0, c2 = ds.headers.length - 1;
        if (st.cols) {
          const a = ds.colIndex.get(st.cols[0].toLowerCase()) ?? ds.colIndex.get(st.cols[0].trim().toLowerCase());
          if (a === undefined) throw new CellError('#REF!', `No column ${st.table}[${st.cols[0]}]`);
          c1 = c2 = a;
          if (st.cols[1]) { const b = ds.colIndex.get(st.cols[1].toLowerCase()); if (b !== undefined) c2 = b; }
        }
        if (row && st.cols && c1 === c2) {
          // row context: the value in the current row (or the related row, like RELATED())
          const v = this.rowValue(row, t.id, ds.headers[c1]);
          if (v) return v.v;
        }
        return this.tableMatrix(t.id, Math.min(c1, c2), Math.max(c1, c2), filters);
      },
      name: name => {
        if (this.tableNameWanted === name) { const tw = this.tableByName(name); if (tw) return this.tableRows(tw.id, filters); }
        const mm = this.measureByName(name);
        if (mm) return this.evalMeasure(mm, measureFilters(), depth + 1);
        const t = this.tableByName(name);
        if (t) return this.tableRows(t.id, filters);
        if (outer) return outer.name(name);
        return new CellError('#NAME?', `Unknown name ${name}`);
      },
      omitted: outer?.omitted,
      calculate: (nodes, caller) => {
        if (!nodes.length) throw new CellError('#VALUE!');
        const next = this.applyCalcArgs(measureFilters(), nodes.slice(1), caller ?? ctx, depth);
        // the row context became filters, so columns now mean the filtered column again
        return evaluate(nodes[0], this.measureCtx(next, depth + 1, undefined, caller ?? outer), registry);
      },
      iterate: (tableNode, expr, caller) => {
        const t = this.tableArg(tableNode, caller ?? ctx);
        const out: Value[] = [];
        for (let i = 0; i < t.h; i++) out.push(scalar(evaluate(expr, this.measureCtx(filters, depth + 1, { t, i, outer: row }, caller ?? outer), registry)));
        return out;
      },
      big: this.wb.tables.some(t => t.big) ? (name, args, ev) => {
        const v = bigFormulaCall(
          name,
          args,
          n => this.tableByName(n),
          n => ev(n) as Value,
          (col, sheetName) => {
            const sh = sheetName ? this.wb.sheets.find(s => s.name.toLowerCase() === sheetName.toLowerCase()) : this.wb.sheets[0];
            if (!sh) return null;
            const t = this.wb.tables.find(tbl => tbl.big && tbl.sheetId === sh.id && col >= tbl.c1 && col <= tbl.c2);
            if (!t || !t.big) return null;
            const c = t.big.columns[col - t.c1];
            return c ? { t, col: c } : null;
          }
        );
        return v;
      } : undefined,
      dax: (name, args, caller) => this.daxFn(name, args, caller, filters, depth, row),
    };
    return ctx;
  }

  /**
   * A measure that is only SUM, AVERAGE, MIN, MAX or COUNTA of one column, as that column with the
   * same aggregation. Reports can then add it up in one pass over the rows instead of working the
   * formula out again for every bar. Null when calculation groups exist (they can replace a measure).
   */
  simpleMeasure(m: Measure | string): FieldRef | null {
    if (this.wb.calcGroups?.length) return null;
    const hit = typeof m !== 'string' ? simpleCache.get(m) : undefined;
    if (hit !== undefined) return hit;
    let out: FieldRef | null = null;
    const formula = typeof m === 'string' ? m : m.formula;
    const mt = formula.replace(/^\s*=/, '').match(/^\s*(SUM|AVERAGE|MIN|MAX|COUNTA)\s*\(\s*('([^']+)'|([A-Za-z_][\w ]*?))\s*\[([^\]]+)\]\s*\)\s*$/i);
    if (mt) {
      const t = this.tableByName(mt[3] ?? mt[4]);
      const c = t ? this.column(t.id, mt[5]) : null;
      if (t && c && c.ds.types[c.idx] !== 'text') {
        const agg = ({ SUM: 'sum', AVERAGE: 'avg', MIN: 'min', MAX: 'max', COUNTA: 'count' } as const)[mt[1].toUpperCase() as 'SUM'];
        out = { table: t.id, column: c.ds.headers[c.idx], agg };
      }
    }
    if (typeof m !== 'string') simpleCache.set(m, out);
    return out;
  }

  /** Aggregate or measure value for a field under a filter context. */
  fieldValue(f: FieldRef, filters: VisualFilter[]): Value {
    const big = bigAnswers.lookup?.(this, { category: [], values: [f], filters });
    if (big) return big.totals[0] ?? big.rows[0]?.values[0] ?? null;
    if (f.measure) {
      const m = this.measure(f.measure);
      if (!m) return new CellError('#REF!', 'Measure was deleted');
      const ci = f.calcItem ? this.calcItem(f.calcItem) : undefined;
      if (ci) return this.evalMeasure(m, [...filters.filter(x => !(x.field.table === CALCKEY && x.field.column === ci.group.id)), { field: { table: CALCKEY, column: ci.group.id }, values: [ci.item.id] }]);
      return this.evalMeasure(m, filters);
    }
    if (!f.table || !f.column) return null;
    const t = this.table(f.table);
    if (t?.big && (!filters || filters.length === 0)) {
      const bt = bigColumnTotals(t, f.column);
      if (bt) {
        if (f.agg === 'sum') return bt.sum ?? 0;
        if (f.agg === 'avg') return bt.nums ? (bt.sum ?? 0) / bt.nums : null;
        if (f.agg === 'min') return bt.min ?? null;
        if (f.agg === 'max') return bt.max ?? null;
        if (f.agg === 'count') return bt.filled;
        if (f.agg === 'countDistinct') return bt.distinct;
      }
    }
    const c = this.column(f.table, f.column);
    if (!c) return new CellError('#REF!', `Column ${f.column} not found`);
    const acc = new Acc(f.agg ?? 'sum');
    const mask = this.masksFor(filters).get(f.table);
    const col = c.ds.cols[c.idx];
    for (let i = 0; i < col.length; i++) if (!mask || mask[i]) acc.add(col[i]);
    return acc.result();
  }
}

// ── Time intelligence ──────────────────────────────────────────────────

const TIME_FNS = new Set(['DATESYTD', 'DATESMTD', 'DATESQTD', 'SAMEPERIODLASTYEAR', 'DATEADD', 'PREVIOUSMONTH', 'PREVIOUSQUARTER', 'PREVIOUSYEAR', 'PREVIOUSDAY', 'NEXTDAY', 'NEXTMONTH', 'NEXTQUARTER', 'NEXTYEAR', 'PARALLELPERIOD',
  'FIRSTDATE', 'LASTDATE', 'STARTOFMONTH', 'ENDOFMONTH', 'STARTOFQUARTER', 'ENDOFQUARTER', 'STARTOFYEAR', 'ENDOFYEAR',
  // internal windows behind OPENINGBALANCEMONTH / QUARTER / YEAR: the day before the period starts
  'OPENINGMONTH', 'OPENINGQUARTER', 'OPENINGYEAR']);

/** Year end month and day from DAX's year_end_date argument ("03-31", "31-03", "6/30" or a date). Default 31 December. */
export function parseYearEnd(v: Value | undefined): { m: number; d: number } {
  if (typeof v === 'number' && v > 366) { const p = serialToParts(Math.floor(v)); return { m: p.m, d: p.d }; }
  const nums = String(v ?? '').match(/\d+/g)?.map(Number) ?? [];
  if (nums.length >= 2) {
    let [a, b] = nums;
    if (a > 12 && b <= 12) [a, b] = [b, a];
    if (a >= 1 && a <= 12 && b >= 1 && b <= 31) return { m: a, d: b };
  }
  return { m: 12, d: 31 };
}

/** First day of the (fiscal) year holding `serial`, for a year ending on month/day. */
function yearStartFor(serial: number, ye: { m: number; d: number }): number {
  const p = serialToParts(Math.floor(serial));
  const endIn = (y: number) => { const last = serialToParts(dateToSerial(y, ye.m + 1, 0)).d; return dateToSerial(y, ye.m, Math.min(ye.d, last)); };
  const thisEnd = endIn(p.y);
  return Math.floor(serial) > thisEnd ? thisEnd + 1 : endIn(p.y - 1) + 1;
}

/** DATESBETWEEN(dates, start, end) and DATESINPERIOD(dates, start, count, interval). */
function explicitWindow(fn: string, extra: Value[], col: Value[]): [number, number] {
  const nums = col.filter((v): v is number => typeof v === 'number');
  const min = nums.length ? Math.min(...nums) : 0, max = nums.length ? Math.max(...nums) : 0;
  const date = (v: Value, dflt: number) => (typeof v === 'number' ? Math.floor(v) : v === null || v === '' ? dflt : NaN);
  if (fn === 'DATESBETWEEN') {
    const a = date(extra[0], min), b = date(extra[1], max);
    if (isNaN(a) || isNaN(b)) throw new CellError('#VALUE!', 'DATESBETWEEN needs a start and an end date');
    return [a, b];
  }
  const start = date(extra[0], max);
  const n = typeof extra[1] === 'number' ? extra[1] : 0;
  const unit = String(extra[2] ?? 'DAY').toUpperCase();
  if (isNaN(start)) throw new CellError('#VALUE!', 'DATESINPERIOD needs a start date');
  const end = unit.startsWith('DAY') ? start + n : shiftSerial(start, unit.startsWith('YEAR') ? n * 12 : unit.startsWith('QUARTER') ? n * 3 : n);
  return n < 0 ? [end + 1, start] : [start, end - 1];
}

function shiftSerial(serial: number, months: number): number {
  const p = serialToParts(Math.floor(serial));
  const lastDay = serialToParts(dateToSerial(p.y, p.m + months + 1, 0)).d;
  return dateToSerial(p.y, p.m + months, Math.min(p.d, lastDay));
}

/** Serial bounds of a date-level category key (y2025, q2025-2, ym2025-3, d45000). */
function periodBounds(key: string): [number, number] | null {
  let m: RegExpExecArray | null;
  if ((m = /^y(\d+)$/.exec(key))) return [dateToSerial(+m[1], 1, 1), dateToSerial(+m[1], 12, 31)];
  if ((m = /^q(\d+)-(\d)$/.exec(key))) { const q = (+m[2] - 1) * 3 + 1; return [dateToSerial(+m[1], q, 1), dateToSerial(+m[1], q + 3, 0)]; }
  if ((m = /^ym(\d+)-(\d+)$/.exec(key))) return [dateToSerial(+m[1], +m[2], 1), dateToSerial(+m[1], +m[2] + 1, 0)];
  if ((m = /^d(\d+)$/.exec(key))) return [+m[1], +m[1]];
  return null;
}

/** Date window [from, to] (inclusive serials) for a time-intelligence function over the current dates lo..hi. */
function timeWindow(fn: string, lo: number, hi: number, extra: Value[]): [number, number] {
  const L = serialToParts(Math.floor(lo)), H = serialToParts(Math.floor(hi));
  const monthStart = (y: number, m: number) => dateToSerial(y, m, 1);
  const monthEnd = (y: number, m: number) => dateToSerial(y, m + 1, 0);
  const ye = parseYearEnd(extra[0]);
  const fyStart = (d: number) => yearStartFor(d, ye);
  const fyEnd = (d: number) => shiftSerial(fyStart(d), 12) - 1;
  switch (fn) {
    case 'DATESYTD': return [fyStart(hi), Math.floor(hi)];
    case 'PREVIOUSYEAR': { const s0 = shiftSerial(fyStart(lo), -12); return [s0, fyStart(lo) - 1]; }
    case 'NEXTYEAR': { const s1 = fyEnd(hi) + 1; return [s1, fyEnd(s1)]; }
    case 'STARTOFYEAR': { const d = fyStart(lo); return [d, d]; }
    case 'ENDOFYEAR': { const d = fyEnd(hi); return [d, d]; }
    case 'OPENINGMONTH': { const d = monthStart(L.y, L.m) - 1; return [d, d]; }
    case 'OPENINGQUARTER': { const d = monthStart(L.y, Math.floor((L.m - 1) / 3) * 3 + 1) - 1; return [d, d]; }
    case 'OPENINGYEAR': { const d = fyStart(lo) - 1; return [d, d]; }
    case 'DATESMTD': return [monthStart(H.y, H.m), Math.floor(hi)];
    case 'DATESQTD': return [monthStart(H.y, Math.floor((H.m - 1) / 3) * 3 + 1), Math.floor(hi)];
    case 'SAMEPERIODLASTYEAR': return [shiftSerial(lo, -12), shiftSerial(hi, -12)];
    case 'PREVIOUSMONTH': return [monthStart(L.y, L.m - 1), monthEnd(L.y, L.m - 1)];
    case 'NEXTMONTH': return [monthStart(H.y, H.m + 1), monthEnd(H.y, H.m + 1)];
    case 'PREVIOUSQUARTER': { const q = Math.floor((L.m - 1) / 3) * 3 + 1; return [monthStart(L.y, q - 3), monthEnd(L.y, q - 1)]; }
    case 'NEXTQUARTER': { const q = Math.floor((H.m - 1) / 3) * 3 + 1; return [monthStart(H.y, q + 3), monthEnd(H.y, q + 5)]; }
    case 'PREVIOUSDAY': return [Math.floor(lo) - 1, Math.floor(lo) - 1];
    case 'NEXTDAY': return [Math.floor(hi) + 1, Math.floor(hi) + 1];
    case 'FIRSTDATE': return [Math.floor(lo), Math.floor(lo)];
    case 'LASTDATE': return [Math.floor(hi), Math.floor(hi)];
    case 'STARTOFMONTH': { const d = monthStart(L.y, L.m); return [d, d]; }
    case 'ENDOFMONTH': { const d = monthEnd(H.y, H.m); return [d, d]; }
    case 'STARTOFQUARTER': { const d = monthStart(L.y, Math.floor((L.m - 1) / 3) * 3 + 1); return [d, d]; }
    case 'ENDOFQUARTER': { const d = monthEnd(H.y, Math.floor((H.m - 1) / 3) * 3 + 3); return [d, d]; }
    case 'DATEADD': case 'PARALLELPERIOD': {
      const n = typeof extra[0] === 'number' ? extra[0] : 0;
      const unit = String(extra[1] ?? 'MONTH').toUpperCase();
      if (unit.startsWith('DAY')) return [Math.floor(lo) + n, Math.floor(hi) + n];
      const months = unit.startsWith('YEAR') ? n * 12 : unit.startsWith('QUARTER') ? n * 3 : n;
      if (fn === 'PARALLELPERIOD') {
        // whole periods, like DAX
        const a = serialToParts(shiftSerial(lo, months)), b = serialToParts(shiftSerial(hi, months));
        if (unit.startsWith('YEAR')) return [dateToSerial(a.y, 1, 1), dateToSerial(b.y, 12, 31)];
        if (unit.startsWith('QUARTER')) return [monthStart(a.y, Math.floor((a.m - 1) / 3) * 3 + 1), monthEnd(b.y, Math.floor((b.m - 1) / 3) * 3 + 3)];
        return [monthStart(a.y, a.m), monthEnd(b.y, b.m)];
      }
      return [shiftSerial(lo, months), shiftSerial(hi, months)];
    }
  }
  return [lo, hi];
}

// ── Condition filters ──────────────────────────────────────────────────────

export function makeConditionTest(op: CondOp, value: string, value2?: string): (v: Value, key?: string) => boolean {
  const n = Number(value), n2 = Number(value2);
  const num = (v: Value) => { const x = toNumber(v); return isError(x) ? NaN : x; };
  const str = (v: Value) => (v === null ? '' : String(isError(v) ? v.code : v)).toLowerCase();
  const low = value.toLowerCase();
  switch (op) {
    case 'eq': return v => (isNaN(n) || typeof v !== 'number' ? str(v) === low : v === n);
    case 'neq': return v => (isNaN(n) || typeof v !== 'number' ? str(v) !== low : v !== n);
    case 'gt': return v => typeof v === 'number' ? v > n : compareValues(str(v), low) > 0;
    case 'gte': return v => typeof v === 'number' ? v >= n : compareValues(str(v), low) >= 0;
    case 'lt': return v => typeof v === 'number' ? v < n : compareValues(str(v), low) < 0;
    case 'lte': return v => typeof v === 'number' ? v <= n : compareValues(str(v), low) <= 0;
    case 'between': return v => { const x = num(v); return x >= Math.min(n, n2) && x <= Math.max(n, n2); };
    case 'has': case 'hasNot': {
      // list cells ("Testing, Selenium"): one of the items is one of the values asked for
      const want = new Set(value.split('|').map(x => x.trim().toLowerCase()).filter(Boolean));
      const has = (v: Value) => str(v).split(ITEM_SPLIT).some(x => want.has(x.trim()));
      return op === 'has' ? has : v => !has(v);
    }
    case 'contains': return v => str(v).includes(low);
    case 'notContains': return v => !str(v).includes(low);
    case 'begins': return v => str(v).startsWith(low);
    case 'ends': return v => str(v).endsWith(low);
    case 'blank': return v => v === null || v === '';
    case 'notBlank': return v => !(v === null || v === '');
    default: return () => true;
  }
}

export const COND_LABEL: Record<CondOp, string> = {
  eq: 'equals', neq: 'does not equal', has: 'has the item', hasNot: 'lacks the item', gt: 'greater than', gte: 'greater or equal', lt: 'less than', lte: 'less or equal',
  between: 'between', contains: 'contains', notContains: 'does not contain', begins: 'begins with', ends: 'ends with',
  blank: 'is blank', notBlank: 'is not blank', top10: 'top 10', aboveAvg: 'above average', belowAvg: 'below average',
  duplicate: 'duplicate values', unique: 'unique values', bottom10: 'bottom 10', top10pct: 'top 10%', bottom10pct: 'bottom 10%',
};

const blankValue = (v: Value) => v === null || v === undefined || v === '' || (typeof v === 'string' && !v.trim());

/**
 * How many of a table's rows are records. Trailing rows are dropped when nothing is typed in them
 * (cells are empty, or hold only formulas filled down that give nothing, zero or an error) or when the
 * last one is a totals line: no text but a "Total" label, and its numbers are the sum or average of the
 * column above.
 */
/**
 * Lines inside the records that add up the rows above them: a subtotal after each group, or a grand
 * total line. A line counts when each of its figures equals its column added up over the rows since
 * the last such line (or over every record so far, for a grand total), with at least two rows in the
 * run, and something else says it is a total: two or more figures agree, a text cell says "total",
 * or a text column is left blank on it while the records fill it.
 */
/** A plain number held as text ("50", "-1,200.5"); codes with leading zeros and dates stay text. */
function textNumber(v: string): number | null {
  const t = v.trim();
  if (!t || /^[-+]?0\d/.test(t)) return null;
  const p = parseInput(t, 'dmy', '', { codes: true });
  return typeof p.value === 'number' && !(p.format && /[dmyhs]/i.test(p.format.replace(/"[^"]*"/g, ''))) ? p.value : null;
}

export function subtotalRows(cols: Value[][], types: string[], n: number): number[] {
  const numCols = types.map((t, k) => (t === 'number' ? k : -1)).filter(k => k >= 0);
  const textCols = types.map((t, k) => (t === 'text' ? k : -1)).filter(k => k >= 0);
  if (!numCols.length || n < 4) return [];
  const out: number[] = [];
  const near = (a: number, b: number) => Math.abs(a - b) <= Math.max(1e-9, Math.abs(a) * 1e-9);
  const blankAt = (k: number, j: number) => cols[k][j] === null || cols[k][j] === '';
  // running sums since the last subtotal (run) and over every record so far (all), kept as rows go by: one pass
  const run = new Float64Array(numCols.length), all = new Float64Array(numCols.length);
  const runFilled = textCols.map(() => true), allFilled = textCols.map(() => true);
  let runRows = 0, allRows = 0;
  for (let i = 0; i < n; i++) {
    const figs = numCols.map((k, x) => (typeof cols[k][i] === 'number' ? x : -1)).filter(x => x >= 0);
    let hit = false;
    if (i >= 2 && figs.length) {
      const ranges: [Float64Array, number, boolean[]][] = [[run, runRows, runFilled]];
      if (out.length) ranges.push([all, allRows, allFilled]);
      for (const [sums, rows, filled] of ranges) {
        if (rows < 2) continue;
        if (!figs.every(x => near(sums[x], cols[numCols[x]][i] as number))) continue;
        const word = textCols.some(k => typeof cols[k][i] === 'string' && /\b(sub)?totals?\b/i.test(cols[k][i] as string));
        const gap = textCols.some((k, t) => blankAt(k, i) && filled[t]);
        // a record with every label filled in and no "total" word is a record, even when its figures add up
        const blankLabel = !textCols.length || textCols.some(k => blankAt(k, i));
        if ((figs.length >= 2 && blankLabel) || word || gap) { hit = true; break; }
      }
    }
    if (hit) {
      out.push(i);
      run.fill(0); runRows = 0; runFilled.fill(true);
      continue;
    }
    numCols.forEach((k, x) => { const v = cols[k][i]; if (typeof v === 'number') { run[x] += v; all[x] += v; } });
    textCols.forEach((k, t) => { if (blankAt(k, i)) { runFilled[t] = false; allFilled[t] = false; } });
    runRows++; allRows++;
  }
  return out;
}

export function recordRows(rows: unknown[][], t: Table, cols: Value[][], types: string[]): number {
  let n = cols[0]?.length ?? 0;
  const raw = (i: number, k: number) => rows[t.headerRow + 1 + i]?.[t.c1 + k];
  const emptyRow = (i: number) => {
    for (let k = 0; k < cols.length; k++) {
      const r = raw(i, k), v = cols[k][i];
      if (isFormula(r)) { if (!(blankValue(v) || v === 0 || v === false || isError(v))) return false; }
      else if (!blankValue(v)) return false;
    }
    return true;
  };
  while (n > 0 && emptyRow(n - 1)) n--;
  if (n > 2) {
    const i = n - 1;
    let numbers = 0, sums = 0, label = false, blankText = 0, ok = true;
    for (let k = 0; k < cols.length && ok; k++) {
      const v = cols[k][i];
      if (blankValue(v) || (isFormula(raw(i, k)) && (v === 0 || isError(v)))) { if (types[k] === 'text') blankText++; continue; }
      if (typeof v === 'string') { ok = label = /^(grand\s+)?totals?:?$/i.test(v.trim()); continue; }
      if (typeof v !== 'number' || types[k] !== 'number') { ok = false; continue; }
      let sum = 0, count = 0;
      for (let j = 0; j < i; j++) { const x = cols[k][j]; if (typeof x === 'number') { sum += x; count++; } }
      const near = (a: number) => Math.abs(a - v) <= Math.max(1e-9, Math.abs(a) * 1e-6);
      numbers++;
      if (count > 1 && near(sum)) sums++;
      else if (!(count > 1 && near(sum / count))) ok = false;
    }
    // a lone column of numbers can end in a value that happens to equal the ones above it added up
    if (ok && numbers > 0 && sums > 0 && (label || blankText > 0 || sums > 1)) n--;
  }
  return n;
}
