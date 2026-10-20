// The columnar store behind fast visual queries. Each model column is copied
// once into typed arrays: numbers into a Float64Array with a kind byte per row
// (blank, number or other), and categories into dictionary codes (an Int32Array
// pointing into a list of distinct keys). Grouping a million rows is then a
// tight loop over integers instead of objects and string keys.
//
// Everything is cached per dataset. The model rebuilds a dataset whenever its
// table changes, so a changed table drops its columns here by itself.
// Anything this path cannot do exactly the way the classic path does returns
// null, and the caller runs the classic path instead.

import { type Value, type FieldRef, type Agg, type Measure } from './types';
import { BLANK_KEY, spread, type Model, type Dataset, type CatKey } from './model';

// ── Column vectors ──────────────────────────────────────────────────────────

/** kind per row: 0 blank, 1 number, 2 anything else (text, true/false, an error) */
export interface NumVec { nums: Float64Array; kind: Uint8Array; values: Value[] }

const vecCache = new WeakMap<Dataset, Map<number, NumVec>>();
const distCache = new WeakMap<Dataset, Map<string, { codes: Int32Array; size: number }>>();

export function numVec(ds: Dataset, idx: number): NumVec {
  let per = vecCache.get(ds);
  if (!per) { per = new Map(); vecCache.set(ds, per); }
  let v = per.get(idx);
  if (v) return v;
  const col = ds.cols[idx], n = ds.rowCount;
  const nums = new Float64Array(n), kind = new Uint8Array(n);
  for (let i = 0; i < n; i++) {
    const x = col[i];
    if (typeof x === 'number') { nums[i] = x; kind[i] = 1; }
    else if (x === null || x === '' || x === undefined) nums[i] = NaN;
    else { nums[i] = NaN; kind[i] = 2; }
  }
  v = { nums, kind, values: col };
  per.set(idx, v);
  return v;
}

/**
 * Distinct-value codes for a column (-1 for blank). `acc` follows the classic Acc (text by its
 * trimmed lower case, anything else by String(v)); `dax` follows DISTINCTCOUNT (text and other
 * values never share a code).
 */
export function distinctCodes(ds: Dataset, idx: number, mode: 'acc' | 'dax'): { codes: Int32Array; size: number } {
  let per = distCache.get(ds);
  if (!per) { per = new Map(); distCache.set(ds, per); }
  const ck = idx + mode;
  const hit = per.get(ck);
  if (hit) return hit;
  const col = ds.cols[idx], n = ds.rowCount;
  const codes = new Int32Array(n);
  const byNum = new Map<number, number>(), byStr = new Map<string, number>();
  let size = 0;
  for (let i = 0; i < n; i++) {
    const v = col[i];
    if (v === null || v === '' || v === undefined) { codes[i] = -1; continue; }
    if (typeof v === 'number' && mode === 'dax') {
      let c = byNum.get(v);
      if (c === undefined) { c = size++; byNum.set(v, c); }
      codes[i] = c; continue;
    }
    const k = typeof v === 'string' ? (mode === 'dax' ? 's' : '') + v.trim().toLowerCase() : (mode === 'dax' ? typeof v : '') + String(v);
    let c = byStr.get(k);
    if (c === undefined) { c = size++; byStr.set(k, c); }
    codes[i] = c;
  }
  const out = { codes, size };
  per.set(ck, out);
  return out;
}

// ── Per-model caches (relationship maps, dimension codes, query results) ───

interface ModelCache { deps: unknown[]; rel: Map<string, Int32Array | null>; dim: Map<string, DimCodes | null>; results: Map<string, unknown> }
const modelCache = new WeakMap<Model, ModelCache>();

/** Everything a query result depends on; when any of it changes the caches start again. */
const depsOf = (m: Model) => [m.engine.generation, m.wb.tables, m.wb.sheets, m.wb.measures, m.wb.relationships, m.wb.calcGroups, m.wb.aggregations];

function cacheFor(m: Model): ModelCache {
  const deps = depsOf(m);
  let c = modelCache.get(m);
  if (!c || c.deps.some((d, i) => d !== deps[i])) { c = { deps, rel: new Map(), dim: new Map(), results: new Map() }; modelCache.set(m, c); }
  return c;
}

/** Drop every cached query result for a model (used by tests and after a big-table reload). */
export function clearQueryCache(m: Model) { modelCache.delete(m); }

/** The related row (or -1) for every row of `base`, following many to one relationships. */
export function relMap(model: Model, base: string, target: string): Int32Array | null {
  const c = cacheFor(model);
  const k = base + '>' + target;
  if (c.rel.has(k)) return c.rel.get(k)!;
  const ds = model.dataset(base);
  const f = ds ? model.rowMapper(base, target) : null;
  let out: Int32Array | null = null;
  if (ds && f) { out = new Int32Array(ds.rowCount); for (let r = 0; r < ds.rowCount; r++) out[r] = f(r); }
  c.rel.set(k, out);
  return out;
}

/** A dimension as codes per base row; `blank` is the code used for rows with no related row. */
export interface DimCodes { codes: Int32Array; keys: CatKey[]; size: number; related: boolean; missing?: Int32Array }

const blankKey: CatKey = { key: BLANK_KEY, label: '(Blank)', sort: '￿' };

export function dimCodes(model: Model, base: string, d: FieldRef): DimCodes | null {
  if (!d.table || !d.column) return null;
  const c = cacheFor(model);
  const k = base + '|' + JSON.stringify([d.table, d.column, d.dateLevel ?? '']);
  if (c.dim.has(k)) return c.dim.get(k)!;
  let out: DimCodes | null = null;
  const fc = model.fieldCodes(d);
  if (fc) {
    if (base === d.table) out = { codes: fc.codes, keys: fc.keys, size: fc.keys.length, related: false };
    else {
      const map = relMap(model, base, d.table);
      if (map) {
        // rows with no related row join the (Blank) group, as in the classic path
        let blank = fc.keys.findIndex(x => x.key === BLANK_KEY);
        const keys = blank < 0 ? [...fc.keys, blankKey] : fc.keys;
        if (blank < 0) blank = fc.keys.length;
        const codes = new Int32Array(map.length);
        for (let r = 0; r < map.length; r++) { const t = map[r]; codes[r] = t < 0 ? blank : fc.codes[t]; }
        out = { codes, keys, size: keys.length, related: true, missing: map };
      }
    }
  }
  c.dim.set(k, out);
  return out;
}

/** A result kept per query key until the data, measures or relationships change. */
export function cachedResult<T>(model: Model, key: string, compute: () => T): T {
  const c = cacheFor(model);
  if (c.results.has(key)) return c.results.get(key) as T;
  const v = compute();
  if (c.results.size > 500) c.results.clear();
  c.results.set(key, v);
  return v;
}

// ── Measures the store can add up itself ─────────────────────────────────

/** Aggregations of the store: the column ones plus DAX DISTINCTCOUNT and COUNTROWS. */
export type FastAgg = Agg | 'dcount' | 'rows';
export interface FastValue { table: string; column?: string; agg: FastAgg; measure?: boolean }

const fastMeasureCache = new WeakMap<Measure, { table: string; column?: string; agg: FastAgg } | null>();

/** A measure that is only DISTINCTCOUNT(T[c]) or COUNTROWS(T). */
export function fastMeasure(model: Model, m: Measure): { table: string; column?: string; agg: FastAgg } | null {
  if (model.wb.calcGroups?.length) return null;
  const hit = fastMeasureCache.get(m);
  if (hit !== undefined) return hit;
  let out: { table: string; column?: string; agg: FastAgg } | null = null;
  const f = m.formula.replace(/^\s*=/, '');
  const tbl = `('([^']+)'|([A-Za-z_][\\w ]*?))`;
  const dc = f.match(new RegExp(`^\\s*(DISTINCTCOUNT|DISTINCTCOUNTNOBLANK)\\s*\\(\\s*${tbl}\\s*\\[([^\\]]+)\\]\\s*\\)\\s*$`, 'i'));
  const cr = f.match(new RegExp(`^\\s*COUNTROWS\\s*\\(\\s*${tbl}\\s*\\)\\s*$`, 'i'));
  if (dc) {
    const t = model.tableByName(dc[3] ?? dc[4]);
    const c = t ? model.column(t.id, dc[5]) : null;
    if (t && c) out = { table: t.id, column: c.ds.headers[c.idx], agg: 'dcount' };
  } else if (cr) {
    const t = model.tableByName(cr[2] ?? cr[3]);
    if (t) out = { table: t.id, agg: 'rows' };
  }
  fastMeasureCache.set(m, out);
  return out;
}

// ── Grouping ────────────────────────────────────────────────────────────────

const cleanSum = (n: number) => (Number.isInteger(n) ? n : parseFloat(n.toPrecision(15)));

/** One accumulator column per value, sized by the number of groups. */
class FastAcc {
  sum: Float64Array; cnt: Float64Array; all: Float64Array; min: Float64Array; max: Float64Array; first: Int32Array;
  sets?: Set<number>[]; lists?: number[][];
  vec?: NumVec; dist?: Int32Array;
  constructor(public spec: FastValue, ds: Dataset, cap: number, public skipMissing: Int32Array[]) {
    this.sum = new Float64Array(cap); this.cnt = new Float64Array(cap); this.all = new Float64Array(cap);
    this.min = new Float64Array(cap).fill(Infinity); this.max = new Float64Array(cap).fill(-Infinity); this.first = new Int32Array(cap).fill(-1);
    if (spec.column !== undefined) {
      const idx = ds.colIndex.get(spec.column.toLowerCase()) ?? ds.colIndex.get(spec.column.trim().toLowerCase())!;
      this.vec = numVec(ds, idx);
      if (spec.agg === 'countDistinct' || spec.agg === 'dcount') { this.dist = distinctCodes(ds, idx, spec.agg === 'dcount' ? 'dax' : 'acc').codes; this.sets = []; }
    }
    if (spec.agg === 'median' || spec.agg === 'stdev' || spec.agg === 'var') this.lists = [];
  }
  grow(cap: number) {
    const g = <T extends Float64Array | Int32Array>(a: T, fill: number): T => { const b = new (a.constructor as { new(n: number): T })(cap); b.fill(fill); b.set(a); return b; };
    this.sum = g(this.sum, 0); this.cnt = g(this.cnt, 0); this.all = g(this.all, 0);
    this.min = g(this.min, Infinity); this.max = g(this.max, -Infinity); this.first = g(this.first, -1);
  }
  add(g: number, r: number) {
    // measures see only rows that reach every related dimension (the filter on (Blank) does not match them)
    for (const m of this.skipMissing) if (m[r] < 0) return;
    if (this.spec.agg === 'rows') { this.all[g]++; return; }
    const v = this.vec!, k = v.kind[r];
    if (!k) return;
    if (this.first[g] < 0) this.first[g] = r;
    this.all[g]++;
    if (this.dist) { const s = this.sets![g] ?? (this.sets![g] = new Set()); s.add(this.dist[r]); }
    if (k === 1) {
      const x = v.nums[r];
      this.sum[g] += x; this.cnt[g]++;
      if (x < this.min[g]) this.min[g] = x;
      if (x > this.max[g]) this.max[g] = x;
      if (this.lists) (this.lists[g] ?? (this.lists[g] = [])).push(x);
    }
  }
  result(g: number): Value {
    const cnt = this.cnt[g];
    switch (this.spec.agg) {
      case 'rows': return this.all[g];
      case 'dcount': return this.sets![g]?.size ?? 0;
      case 'sum': return cnt ? cleanSum(this.sum[g]) : null;
      case 'avg': return cnt ? this.sum[g] / cnt : null;
      case 'count': return this.all[g];
      case 'countDistinct': return this.sets![g]?.size ?? 0;
      case 'min': return cnt ? this.min[g] : null;
      case 'max': return cnt ? this.max[g] : null;
      case 'median': {
        const s = (this.lists![g] ?? []).sort((a, b) => a - b); if (!s.length) return null;
        const m = s.length >> 1; return s.length % 2 ? s[m] : (s[m - 1] + s[m]) / 2;
      }
      case 'stdev': case 'var': return spread(this.lists![g] ?? [], this.spec.agg);
      case 'last': return null;
      case 'first': case 'none': { const r = this.first[g]; const x = r < 0 ? null : this.vec!.values[r]; return typeof x === 'number' ? x : null; }
    }
  }
}

/** How often the fast path answered (for tests and the performance panel). */
export const fastStats = { hits: 0, fallbacks: 0 };

export interface FastGroups { keys: CatKey[][]; values: (Value | undefined)[][]; truncated: boolean }

/**
 * Group the rows of `base` (after the filter mask) by the dimensions and add up the values that
 * are columns of `base` (or fast measures on it). Groups come out in the order of their first
 * row, like the classic path; values at positions not in `values` are left undefined.
 */
export function fastGroups(model: Model, base: string, dims: FieldRef[], values: (FastValue | null)[], mask: Uint8Array | undefined, maxGroups: number): FastGroups | null {
  const ds = model.dataset(base);
  const no = () => { fastStats.fallbacks++; return null; };
  if (!ds) return no();
  const dc: DimCodes[] = [];
  for (const d of dims) { const x = dimCodes(model, base, d); if (!x) return no(); dc.push(x); }
  let space = 1;
  for (const d of dc) space *= d.size;
  if (!(space < 2 ** 52)) return no();
  for (const v of values) if (v && (v.table !== base || (v.column !== undefined && !ds.colIndex.has(v.column.toLowerCase()) && !ds.colIndex.has(v.column.trim().toLowerCase())))) return no();
  fastStats.hits++;
  const n = ds.rowCount;
  // combined code per row
  const strides = dc.map(() => 1);
  for (let i = dc.length - 2; i >= 0; i--) strides[i] = strides[i + 1] * dc[i + 1].size;
  const dense = space <= 1 << 22;
  const slotOf = dense ? new Int32Array(space).fill(-1) : null;
  const slotMap = dense ? null : new Map<number, number>();
  const missing = dc.filter(d => d.missing).map(d => d.missing!);
  let cap = Math.min(maxGroups, space, 1024) + 1;
  const accs = values.map(v => (v ? new FastAcc(v, ds, cap, v.measure ? missing : []) : null));
  const firstRow: number[] = [];
  let truncated = false;
  const one = dc.length === 1 ? dc[0].codes : null;
  for (let r = 0; r < n; r++) {
    if (mask && !mask[r]) continue;
    let id = 0;
    if (one) id = one[r];
    else for (let i = 0; i < dc.length; i++) id += dc[i].codes[r] * strides[i];
    let g = slotOf ? slotOf[id] : slotMap!.get(id) ?? -1;
    if (g === -1) {
      if (firstRow.length >= maxGroups) { truncated = true; g = -2; }
      else {
        g = firstRow.length; firstRow.push(r);
        if (g >= cap) { cap = Math.min(cap * 2, maxGroups + 1); for (const a of accs) a?.grow(cap); }
      }
      if (slotOf) slotOf[id] = g; else slotMap!.set(id, g);
    }
    if (g < 0) continue;
    for (let j = 0; j < accs.length; j++) accs[j]?.add(g, r);
  }
  const keys = firstRow.map(r => dc.map(d => d.keys[d.codes[r]]));
  const out = firstRow.map((_, g) => accs.map(a => (a ? a.result(g) : undefined)));
  return { keys, values: out, truncated };
}

/** Totals of column values under a mask, in one pass each (same order of adding as the classic path). */
export function fastTotal(model: Model, f: FieldRef, mask: Uint8Array | undefined): Value | undefined {
  if (!f.table || !f.column || f.measure) return undefined;
  const ds = model.dataset(f.table);
  const c = model.column(f.table, f.column);
  if (!ds || !c) return undefined;
  const one = fastGroups(model, f.table, [], [{ table: f.table, column: f.column, agg: f.agg ?? 'sum' }], mask, 1);
  if (!one) return undefined;
  return one.keys.length ? one.values[0][0] : new FastAcc({ table: f.table, column: f.column, agg: f.agg ?? 'sum' }, ds, 1, []).result(0);
}
