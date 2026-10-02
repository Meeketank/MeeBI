// The data model: typed column datasets built from tables, relationships,
// filter contexts (with propagation from dimension to fact tables), grouping
// and measure evaluation. This is what pivots and report visuals query.

import { CellError, isError, type Workbook, type Table, type Value, type FieldRef, type VisualFilter, type Agg, type DateLevel, type Measure, type Relationship, type CondOp } from './types';
import type { CalcEngine } from './calc';
import { getStyle } from './workbook';
import { isDateFormat } from './format';
import { serialToParts, compareValues, toNumber, dateToSerial } from './values';
import { evaluate, Matrix, scalar, type EvalContext, type Result } from './formula/evaluator';
import { registry } from './formula/functions';
import { parseCached } from './calc';
import { FormulaSyntaxError, type Node } from './formula/parser';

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
      const fmtCount = new Map<string, number>();
      for (let i = 0; i < n; i++) {
        const v = this.engine.getValue(sid, t.headerRow + 1 + i, c);
        col[i] = v;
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
      cols.push(col); types.push(type); formats.push(fmt);
    }
    const colIndex = new Map<string, number>();
    info.headers.forEach((h, i) => { colIndex.set(h.toLowerCase(), i); if (!colIndex.has(h.trim().toLowerCase())) colIndex.set(h.trim().toLowerCase(), i); });
    const ds: Dataset = { table: t, headers: info.headers, cols, types, formats, rowCount: n, colIndex };
    this.cache.set(tableId, { gen: this.engine.generation, wb: this.wb, ds });
    return ds;
  }

  column(tableId: string, name: string): { ds: Dataset; idx: number } | null {
    const ds = this.dataset(tableId);
    if (!ds) return null;
    const idx = ds.colIndex.get(name.toLowerCase()) ?? ds.colIndex.get(name.trim().toLowerCase());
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

  private maskCache = new Map<string, Map<string, Mask>>();
  private maskGen = -1;

  /** Row masks for a filter context, memoised per recalculation generation. */
  masksFor(filters: VisualFilter[]): Map<string, Mask> {
    if (this.maskGen !== this.engine.generation) { this.maskCache.clear(); this.maskGen = this.engine.generation; }
    const key = JSON.stringify(filters);
    let m = this.maskCache.get(key);
    if (!m) {
      m = this.masks(filters);
      if (this.maskCache.size > 500) this.maskCache.clear();
      this.maskCache.set(key, m);
    }
    return m;
  }

  /** Evaluate a measure formula under a filter context (DAX-style). */
  evalMeasure(m: Measure | string, filters: VisualFilter[], depth = 0): Value {
    const formula = typeof m === 'string' ? m : m.formula;
    if (depth > 30) return new CellError('#CIRC!', 'Measure references itself');
    const ast = parseCached('=' + formula.replace(/^=/, ''));
    if (ast instanceof FormulaSyntaxError) return new CellError('#NAME?', ast.message);
    try {
      return scalar(evaluate(ast, this.measureCtx(filters, depth), registry));
    } catch (e) {
      if (e instanceof CellError) return e;
      return new CellError('#VALUE!', String(e));
    }
  }

  private tableMatrix(tid: string, c1: number, c2: number, filters: VisualFilter[]): Matrix {
    const ds = this.dataset(tid)!;
    const mask = this.masksFor(filters).get(tid);
    const rows: Value[][] = [];
    for (let i = 0; i < ds.rowCount; i++) {
      if (mask && !mask[i]) continue;
      const row: Value[] = [];
      for (let c = c1; c <= c2; c++) row.push(ds.cols[c][i]);
      rows.push(row);
    }
    return new Matrix(rows);
  }

  private resolveTableRef(n: Node): Table | undefined {
    if (n.k === 'name') return this.tableByName(n.v);
    if (n.k === 'struct' && n.st.table && !n.st.cols) return this.tableByName(n.st.table);
    return undefined;
  }

  private columnOf(n: Node): { table: Table; column: string } | undefined {
    if (n.k !== 'struct' || !n.st.table || !n.st.cols) return undefined;
    const t = this.tableByName(n.st.table);
    return t ? { table: t, column: n.st.cols[0] } : undefined;
  }

  /** Apply CALCULATE filter arguments to a filter context. */
  private applyCalcArgs(filters: VisualFilter[], args: Node[], ev: (n: Node) => Result): VisualFilter[] {
    let out = [...filters];
    const sameCol = (f: VisualFilter, tid: string, col: string) => f.field.table === tid && f.field.column?.toLowerCase() === col.toLowerCase();
    for (const a of args) {
      if (a.k === 'call' && TIME_FNS.has(a.name)) {
        const col = a.args[0] ? this.columnOf(a.args[0]) : undefined;
        if (!col) throw new CellError('#VALUE!', `${a.name}() expects a date column, e.g. ${a.name}(Sales[Date])`);
        const c = this.column(col.table.id, col.column);
        if (!c) throw new CellError('#REF!', `No column ${col.table.name}[${col.column}]`);
        const mask = this.masksFor(out).get(col.table.id);
        let lo = Infinity, hi = -Infinity;
        c.ds.cols[c.idx].forEach((v, i) => { if (typeof v === 'number' && (!mask || mask[i])) { if (v < lo) lo = v; if (v > hi) hi = v; } });
        // when grouped by year/quarter/month, the context is the whole period (as with a DAX date table)
        for (const f of out) {
          if (!sameCol(f, col.table.id, col.column) || !f.field.dateLevel || f.values?.length !== 1) continue;
          const b = periodBounds(f.values[0]);
          if (b) { lo = b[0]; hi = b[1]; }
        }
        if (!isFinite(lo)) { out = out.filter(f => !sameCol(f, col.table.id, col.column)); out.push({ field: { table: col.table.id, column: c.ds.headers[c.idx] }, values: [] }); continue; }
        const [from, to] = timeWindow(a.name, lo, hi, a.args.slice(1).map(x => scalar(ev(x))));
        out = out.filter(f => !sameCol(f, col.table.id, col.column));
        out.push({ field: { table: col.table.id, column: c.ds.headers[c.idx] }, op: 'between', value: String(from), value2: String(to + 0.99999) });
        continue;
      }
      if (a.k === 'call' && (a.name === 'ALL' || a.name === 'REMOVEFILTERS' || a.name === 'ALLSELECTED')) {
        if (!a.args.length) { out = []; continue; }
        for (const x of a.args) {
          const t = this.resolveTableRef(x);
          if (t) { out = out.filter(f => f.field.table !== t.id); continue; }
          const col = this.columnOf(x);
          if (col) { out = out.filter(f => !sameCol(f, col.table.id, col.column)); continue; }
          throw new CellError('#VALUE!', 'ALL() expects a table or column');
        }
        continue;
      }
      if (a.k === 'call' && a.name === 'KEEPFILTERS' && a.args[0]) { out = [...out, ...this.applyCalcArgs([], [a.args[0]], ev)]; continue; }
      if (a.k === 'bin' && ['=', '<>', '<', '>', '<=', '>='].includes(a.op)) {
        const col = this.columnOf(a.l);
        if (!col) throw new CellError('#VALUE!', 'CALCULATE filters must look like Table[Column] = value');
        const v = scalar(ev(a.r));
        if (isError(v)) throw v;
        const c = this.column(col.table.id, col.column);
        if (!c) throw new CellError('#REF!', `No column ${col.table.name}[${col.column}]`);
        const field: FieldRef = { table: col.table.id, column: c.ds.headers[c.idx] };
        out = out.filter(f => !sameCol(f, col.table.id, col.column));
        const opMap: Record<string, CondOp> = { '<>': 'neq', '<': 'lt', '>': 'gt', '<=': 'lte', '>=': 'gte' };
        if (a.op === '=') out.push({ field, values: [keyOf(v, c.ds.types[c.idx]).key] });
        else out.push({ field, op: opMap[a.op], value: v === null ? '' : String(v) });
        continue;
      }
      throw new CellError('#VALUE!', 'Unsupported CALCULATE argument');
    }
    return out;
  }

  private measureCtx(filters: VisualFilter[], depth: number, rowCtx?: { table: string; row: number }): EvalContext {
    const ctx: EvalContext = {
      row: 0, col: 0,
      range: () => { throw new CellError('#REF!', 'Measures cannot use cell references; use Table[Column]'); },
      struct: st => {
        if (!st.table) {
          const name = st.cols?.[0];
          const mm = name ? this.measureByName(name) : undefined;
          if (mm) return this.evalMeasure(mm, filters, depth + 1);
          if (rowCtx && name) {
            const c = this.column(rowCtx.table, name);
            if (c) return c.ds.cols[c.idx][rowCtx.row];
          }
          throw new CellError('#NAME?', `Unknown measure [${name}]`);
        }
        const t = this.tableByName(st.table);
        if (!t) throw new CellError('#REF!', `No table ${st.table}`);
        const ds = this.dataset(t.id)!;
        let c1 = 0, c2 = ds.headers.length - 1;
        if (st.cols) {
          const a = ds.colIndex.get(st.cols[0].toLowerCase()) ?? ds.colIndex.get(st.cols[0].trim().toLowerCase());
          if (a === undefined) throw new CellError('#REF!', `No column ${st.table}[${st.cols[0]}]`);
          c1 = c2 = a;
          if (st.cols[1]) { const b = ds.colIndex.get(st.cols[1].toLowerCase()); if (b !== undefined) c2 = b; }
        }
        if (rowCtx && st.cols && c1 === c2) {
          // row context: the value in the current row (or the related row, like RELATED())
          const map = this.rowMapper(rowCtx.table, t.id);
          if (map) { const r = map(rowCtx.row); return r < 0 ? null : ds.cols[c1][r]; }
        }
        return this.tableMatrix(t.id, Math.min(c1, c2), Math.max(c1, c2), filters);
      },
      name: name => {
        const mm = this.measureByName(name);
        if (mm) return this.evalMeasure(mm, filters, depth + 1);
        const t = this.tableByName(name);
        if (t) { const ds = this.dataset(t.id)!; return this.tableMatrix(t.id, 0, ds.headers.length - 1, filters); }
        return new CellError('#NAME?', `Unknown name ${name}`);
      },
      calculate: nodes => {
        if (!nodes.length) throw new CellError('#VALUE!');
        const ev = (n: Node) => evaluate(n, ctx, registry);
        const next = this.applyCalcArgs(filters, nodes.slice(1), ev);
        return evaluate(nodes[0], this.measureCtx(next, depth + 1, rowCtx), registry);
      },
      iterate: (tableNode, expr) => {
        const t = this.resolveTableRef(tableNode);
        if (!t) throw new CellError('#VALUE!', 'The first argument must be a table name');
        const ds = this.dataset(t.id)!;
        const mask = this.masksFor(filters).get(t.id);
        const out: Value[] = [];
        for (let r = 0; r < ds.rowCount; r++) {
          if (mask && !mask[r]) continue;
          out.push(scalar(evaluate(expr, this.measureCtx(filters, depth + 1, { table: t.id, row: r }), registry)));
        }
        return out;
      },
    };
    return ctx;
  }

  /** Aggregate or measure value for a field under a filter context. */
  fieldValue(f: FieldRef, filters: VisualFilter[]): Value {
    if (f.measure) {
      const m = this.measure(f.measure);
      return m ? this.evalMeasure(m, filters) : new CellError('#REF!', 'Measure was deleted');
    }
    if (!f.table || !f.column) return null;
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

const TIME_FNS = new Set(['DATESYTD', 'DATESMTD', 'DATESQTD', 'SAMEPERIODLASTYEAR', 'DATEADD', 'PREVIOUSMONTH', 'PREVIOUSQUARTER', 'PREVIOUSYEAR', 'NEXTMONTH', 'NEXTYEAR', 'PARALLELPERIOD']);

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
  switch (fn) {
    case 'DATESYTD': return [dateToSerial(H.y, 1, 1), Math.floor(hi)];
    case 'DATESMTD': return [monthStart(H.y, H.m), Math.floor(hi)];
    case 'DATESQTD': return [monthStart(H.y, Math.floor((H.m - 1) / 3) * 3 + 1), Math.floor(hi)];
    case 'SAMEPERIODLASTYEAR': return [shiftSerial(lo, -12), shiftSerial(hi, -12)];
    case 'PREVIOUSMONTH': return [monthStart(L.y, L.m - 1), monthEnd(L.y, L.m - 1)];
    case 'NEXTMONTH': return [monthStart(H.y, H.m + 1), monthEnd(H.y, H.m + 1)];
    case 'PREVIOUSQUARTER': { const q = Math.floor((L.m - 1) / 3) * 3 + 1; return [monthStart(L.y, q - 3), monthEnd(L.y, q - 1)]; }
    case 'PREVIOUSYEAR': return [dateToSerial(L.y - 1, 1, 1), dateToSerial(L.y - 1, 12, 31)];
    case 'NEXTYEAR': return [dateToSerial(H.y + 1, 1, 1), dateToSerial(H.y + 1, 12, 31)];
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
  duplicate: 'duplicate values', unique: 'unique values', bottom10: 'bottom 10', top10pct: 'top 10%', bottom10pct: 'bottom 10%',
};
