// The data model: typed column datasets built from tables, relationships,
// filter contexts (with propagation from dimension to fact tables), grouping
// and measure evaluation. This is what pivots and report visuals query.

import { CellError, isError, type Workbook, type Table, type Value, type FieldRef, type VisualFilter, type Agg, type DateLevel, type Measure, type Relationship, type CondOp } from './types';
import type { CalcEngine } from './calc';
import { getStyle } from './workbook';
import { isDateFormat } from './format';
import { serialToParts, compareValues, toNumber } from './values';
import { evaluate, Matrix, scalar, type EvalContext, type Result } from './formula/evaluator';
import { registry } from './formula/functions';
import { parseCached } from './calc';
import { FormulaSyntaxError } from './formula/parser';

export type ColType = 'number' | 'date' | 'text' | 'bool';

export interface Dataset {
  table: Table;
  headers: string[];
  cols: Value[][];
  types: ColType[];
  formats: (string | undefined)[];
  rowCount: number;
  colIndex: Map<string, number>;
}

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
  distinct?: Set<string>; vals?: number[]; first: Value = null; hasFirst = false;
  constructor(public agg: Agg) {
    if (agg === 'countDistinct') this.distinct = new Set();
    if (agg === 'median') this.vals = [];
  }
  add(v: Value) {
    if (!this.hasFirst && v !== null && v !== '') { this.first = v; this.hasFirst = true; }
    if (v === null || v === '') return;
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
      case 'first': case 'none': return typeof this.first === 'number' ? this.first : null;
    }
  }
}
const cleanSum = (n: number) => (Number.isInteger(n) ? n : parseFloat(n.toPrecision(15)));

export const AGG_LABEL: Record<Agg, string> = {
  sum: 'Sum', avg: 'Average', count: 'Count', countDistinct: 'Distinct count', min: 'Min', max: 'Max', median: 'Median', first: 'First', none: '',
};

export const LEVEL_LABEL: Record<DateLevel, string> = { year: 'Year', quarter: 'Quarter', month: 'Month', yearMonth: 'Year-Month', day: 'Day', weekday: 'Weekday' };

// ── Model ─────────────────────────────────────────────────────────────────

type Mask = Uint8Array;

export interface FilterSpec extends VisualFilter { }

export class Model {
  private cache = new Map<string, { gen: number; wb: Workbook; ds: Dataset }>();
  constructor(public wb: Workbook, public engine: CalcEngine) {}

  setWorkbook(wb: Workbook) { this.wb = wb; }

  table(id?: string): Table | undefined { return this.wb.tables.find(t => t.id === id); }
  tableByName(name: string): Table | undefined { return this.wb.tables.find(t => t.name.toLowerCase() === name.toLowerCase()); }
  measure(id?: string): Measure | undefined { return this.wb.measures.find(m => m.id === id); }
  measureByName(name: string): Measure | undefined { return this.wb.measures.find(m => m.name.toLowerCase() === name.toLowerCase()); }

  dataset(tableId: string): Dataset | null {
    const t = this.table(tableId);
    if (!t) return null;
    const hit = this.cache.get(tableId);
    if (hit && hit.gen === this.engine.generation && hit.wb.tables === this.wb.tables && hit.wb.sheets === this.wb.sheets) return hit.ds;
    const info = this.engine.tableInfo(t);
    if (!info) return null;
    const sid = t.sheetId;
    const n = Math.max(0, t.endRow - t.headerRow);
    const cols: Value[][] = [], types: ColType[] = [], formats: (string | undefined)[] = [];
    for (let c = t.c1; c <= t.c2; c++) {
      const col: Value[] = new Array(n);
      let nums = 0, texts = 0, bools = 0;
      for (let i = 0; i < n; i++) {
        const v = this.engine.getValue(sid, t.headerRow + 1 + i, c);
        col[i] = v;
        if (typeof v === 'number') nums++; else if (typeof v === 'string' && v !== '') texts++; else if (typeof v === 'boolean') bools++;
      }
      const fmt = getStyle(info.sheet, t.headerRow + 1, c)?.nf ?? info.sheet.colStyles[c]?.nf;
      let type: ColType = 'text';
      if (nums > 0 && nums >= texts) type = isDateFormat(fmt) ? 'date' : 'number';
      else if (bools > texts) type = 'bool';
      cols.push(col); types.push(type); formats.push(fmt);
    }
    const colIndex = new Map<string, number>();
    info.headers.forEach((h, i) => colIndex.set(h.toLowerCase(), i));
    const ds: Dataset = { table: t, headers: info.headers, cols, types, formats, rowCount: n, colIndex };
    this.cache.set(tableId, { gen: this.engine.generation, wb: this.wb, ds });
    return ds;
  }

  column(tableId: string, name: string): { ds: Dataset; idx: number } | null {
    const ds = this.dataset(tableId);
    if (!ds) return null;
    const idx = ds.colIndex.get(name.toLowerCase());
    return idx === undefined ? null : { ds, idx };
  }

  fieldLabel(f: FieldRef): string {
    if (f.label) return f.label;
    if (f.measure) return this.measure(f.measure)?.name ?? '(deleted measure)';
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
    if (f.measure) return this.measure(f.measure)?.format;
    if (!f.table || !f.column) return undefined;
    const c = this.column(f.table, f.column);
    if (!c) return undefined;
    if (f.agg === 'count' || f.agg === 'countDistinct') return '#,##0';
    const fm = c.ds.formats[c.idx];
    if (c.ds.types[c.idx] === 'date' && (f.agg === 'min' || f.agg === 'max' || f.agg === 'first')) return fm;
    if (fm && isDateFormat(fm)) return undefined;
    return fm;
  }

  // ── Relationships ──────────────────────────────────────────────────────

  private activeRels(): Relationship[] { return this.wb.relationships.filter(r => r.active); }

  /**
   * Path from `base` to `target` following many→one relationships.
   * Returns a function mapping a base row index to a target row index.
   */
  rowMapper(base: string, target: string): ((row: number) => number) | null {
    if (base === target) return r => r;
    // BFS over many→one edges
    const prev = new Map<string, Relationship>();
    const queue = [base];
    const seen = new Set([base]);
    while (queue.length) {
      const t = queue.shift()!;
      if (t === target) break;
      for (const rel of this.activeRels()) {
        if (rel.fromTable === t && !seen.has(rel.toTable)) { seen.add(rel.toTable); prev.set(rel.toTable, rel); queue.push(rel.toTable); }
      }
    }
    if (!seen.has(target)) return null;
    const hops: Relationship[] = [];
    for (let t = target; t !== base;) { const rel = prev.get(t)!; hops.unshift(rel); t = rel.fromTable; }
    const maps = hops.map(rel => {
      const from = this.column(rel.fromTable, rel.fromColumn);
      const to = this.column(rel.toTable, rel.toColumn);
      if (!from || !to) return null;
      const index = new Map<string, number>();
      const toCol = to.ds.cols[to.idx];
      for (let i = 0; i < toCol.length; i++) { const k = keyOf(toCol[i], 'text').key; if (!index.has(k)) index.set(k, i); }
      const fromCol = from.ds.cols[from.idx];
      return (r: number) => (r < 0 ? -1 : index.get(keyOf(fromCol[r], 'text').key) ?? -1);
    });
    if (maps.some(m => !m)) return null;
    return (r: number) => { let x = r; for (const m of maps) x = m!(x); return x; };
  }

  /** Which tables can be reached from `base` (for field compatibility hints). */
  reachable(base: string): Set<string> {
    const out = new Set([base]);
    let grew = true;
    while (grew) {
      grew = false;
      for (const rel of this.activeRels()) if (out.has(rel.fromTable) && !out.has(rel.toTable)) { out.add(rel.toTable); grew = true; }
    }
    return out;
  }

  // ── Filter contexts ────────────────────────────────────────────────────

  /** Row values for a field (with date level) as category keys, for rows of the field's own table. */
  fieldKeys(f: FieldRef): CatKey[] | null {
    if (!f.table || !f.column) return null;
    const c = this.column(f.table, f.column);
    if (!c) return null;
    const type = c.ds.types[c.idx];
    return c.ds.cols[c.idx].map(v => keyOf(v, type, f.dateLevel));
  }

  private testFilter(flt: VisualFilter): ((v: Value, key: string) => boolean) | null {
    if (flt.values) { const set = new Set(flt.values); return (_v, k) => set.has(k); }
    if (!flt.op) return null;
    return makeConditionTest(flt.op, flt.value ?? '', flt.value2);
  }

  /** Compute a row mask per table for a set of filters, with relationship propagation. */
  masks(filters: VisualFilter[]): Map<string, Mask> {
    const out = new Map<string, Mask>();
    const get = (tid: string) => {
      let m = out.get(tid);
      if (!m) { const ds = this.dataset(tid); m = new Uint8Array(ds?.rowCount ?? 0).fill(1); out.set(tid, m); }
      return m;
    };
    const constrained = new Set<string>();
    for (const flt of filters) {
      const f = flt.field;
      if (f.measure) continue; // measure filters are applied on visual results
      if (!f.table || !f.column) continue;
      const c = this.column(f.table, f.column);
      const test = this.testFilter(flt);
      if (!c || !test) continue;
      const keys = this.fieldKeys(f)!;
      const col = c.ds.cols[c.idx];
      const m = get(f.table);
      for (let i = 0; i < m.length; i++) if (m[i] && !test(col[i], keys[i].key)) m[i] = 0;
      constrained.add(f.table);
    }
    // propagate from one-side to many-side, repeatedly for chains
    const rels = this.activeRels();
    for (let pass = 0; pass < rels.length + 1 && constrained.size; pass++) {
      let changed = false;
      for (const rel of rels) {
        if (!constrained.has(rel.toTable)) continue;
        const to = this.column(rel.toTable, rel.toColumn);
        const from = this.column(rel.fromTable, rel.fromColumn);
        if (!to || !from) continue;
        const tm = get(rel.toTable);
        const allowed = new Set<string>();
        const tcol = to.ds.cols[to.idx];
        for (let i = 0; i < tcol.length; i++) if (tm[i]) allowed.add(keyOf(tcol[i], 'text').key);
        const fm = get(rel.fromTable);
        const fcol = from.ds.cols[from.idx];
        let any = false;
        for (let i = 0; i < fm.length; i++) if (fm[i] && !allowed.has(keyOf(fcol[i], 'text').key)) { fm[i] = 0; any = true; }
        if (!constrained.has(rel.fromTable)) { constrained.add(rel.fromTable); changed = true; }
        if (any) changed = true;
      }
      if (!changed) break;
    }
    return out;
  }

  // ── Measures ───────────────────────────────────────────────────────────

  /** Evaluate a measure formula under a filter context (DAX-style). */
  evalMeasure(m: Measure | string, masks: Map<string, Mask>, depth = 0): Value {
    const formula = typeof m === 'string' ? m : m.formula;
    if (depth > 20) return new CellError('#CIRC!', 'Measure references itself');
    const ast = parseCached('=' + formula.replace(/^=/, ''));
    if (ast instanceof FormulaSyntaxError) return new CellError('#NAME?', ast.message);
    const colMatrix = (tid: string, c1: number, c2: number) => {
      const ds = this.dataset(tid)!;
      const mask = masks.get(tid);
      const rows: Value[][] = [];
      for (let i = 0; i < ds.rowCount; i++) {
        if (mask && !mask[i]) continue;
        const row: Value[] = [];
        for (let c = c1; c <= c2; c++) row.push(ds.cols[c][i]);
        rows.push(row);
      }
      if (!rows.length) rows.push(Array(c2 - c1 + 1).fill(null));
      return new Matrix(rows);
    };
    const ctx: EvalContext = {
      row: 0, col: 0,
      range: () => { throw new CellError('#REF!', 'Measures cannot use cell references; use Table[Column]'); },
      struct: st => {
        if (!st.table) {
          // [Name] → a measure
          const name = st.cols?.[0];
          const mm = name ? this.measureByName(name) : undefined;
          if (mm) return this.evalMeasure(mm, masks, depth + 1);
          throw new CellError('#NAME?', `Unknown measure [${name}]`);
        }
        const t = this.tableByName(st.table);
        if (!t) throw new CellError('#REF!', `No table ${st.table}`);
        const ds = this.dataset(t.id)!;
        let c1 = 0, c2 = ds.headers.length - 1;
        if (st.cols) {
          const a = ds.colIndex.get(st.cols[0].toLowerCase());
          if (a === undefined) throw new CellError('#REF!', `No column ${st.table}[${st.cols[0]}]`);
          c1 = c2 = a;
          if (st.cols[1]) { const b = ds.colIndex.get(st.cols[1].toLowerCase()); if (b !== undefined) c2 = b; }
        }
        return colMatrix(t.id, Math.min(c1, c2), Math.max(c1, c2));
      },
      name: name => {
        const mm = this.measureByName(name);
        if (mm) return this.evalMeasure(mm, masks, depth + 1);
        const t = this.tableByName(name);
        if (t) { const ds = this.dataset(t.id)!; return colMatrix(t.id, 0, ds.headers.length - 1); }
        return new CellError('#NAME?', `Unknown name ${name}`);
      },
    };
    try {
      const r: Result = evaluate(ast, ctx, registry);
      return scalar(r);
    } catch (e) {
      if (e instanceof CellError) return e;
      return new CellError('#VALUE!', String(e));
    }
  }

  /** Aggregate or measure value for a field over rows allowed by masks. */
  fieldValue(f: FieldRef, masks: Map<string, Mask>): Value {
    if (f.measure) {
      const m = this.measure(f.measure);
      return m ? this.evalMeasure(m, masks) : new CellError('#REF!');
    }
    if (!f.table || !f.column) return null;
    const c = this.column(f.table, f.column);
    if (!c) return new CellError('#REF!', `Column ${f.column} not found`);
    const acc = new Acc(f.agg ?? 'sum');
    const mask = masks.get(f.table);
    const col = c.ds.cols[c.idx];
    for (let i = 0; i < col.length; i++) if (!mask || mask[i]) acc.add(col[i]);
    return acc.result();
  }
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
  eq: 'equals', neq: 'does not equal', gt: 'greater than', gte: 'greater or equal', lt: 'less than', lte: 'less or equal',
  between: 'between', contains: 'contains', notContains: 'does not contain', begins: 'begins with', ends: 'ends with',
  blank: 'is blank', notBlank: 'is not blank', top10: 'top 10', aboveAvg: 'above average', belowAvg: 'below average',
  duplicate: 'duplicate values', unique: 'unique values',
};
