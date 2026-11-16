// Grouped queries for report visuals, and pivot tables.

import { isError, type FieldRef, type VisualFilter, type Value, type PivotDef } from './types';
import { Model, Acc, keyOf, BLANK_KEY, bigAnswers, makeConditionTest, type CatKey } from './model';
import { relativeRange, todaySerial } from './relativeDates';
import { naturalCompare } from './understand';
import { bigColumnTotals } from './bigStats';
import { fastGroups, fastTotal, fastMeasure, cachedResult, type FastValue } from './columnar';
import { applyShowAs, resolveShowAs } from './pivotCalc';
import { applyTableCalcs, hasTableCalcs, withoutTableCalcs } from './tableCalc';
import { findBridge, unreachedTables, bridgeNote, bridgeRows, type Bridge } from './bridge';

/** The columnar fast path and the result cache can be turned off (tests compare both paths). */
export const queryOptions = { fast: true, cache: true };

export interface QueryInput {
  category: FieldRef[];
  series?: FieldRef;
  values: FieldRef[];
  filters: VisualFilter[];
  sort?: { by: 'category' | 'value'; dir: 'asc' | 'desc' };
  topN?: number;
  maxGroups?: number;
}

export interface QueryRow { keys: CatKey[]; series?: CatKey; values: Value[] }
export interface QueryResult { rows: QueryRow[]; totals: Value[]; seriesKeys: CatKey[]; error?: string; truncated?: boolean; /** things the reader should know, like a relationship with repeated keys */ notes?: string[] }

const SEP = '\u0001';

interface DimResolver { keys: CatKey[]; codes: Int32Array; uniq: CatKey[]; map: (row: number) => number; same: boolean }

function resolveDims(model: Model, base: string, dims: FieldRef[]): DimResolver[] | string {
  const out: DimResolver[] = [];
  for (const d of dims) {
    if (!d.table || !d.column) return 'Categories must be columns, not measures.';
    const fc = model.fieldCodes(d);
    if (!fc) return `Column ${d.column} no longer exists.`;
    const map = model.rowMapper(base, d.table);
    if (!map) {
      const a = model.table(base)?.name, b = model.table(d.table)?.name;
      return `No relationship path from ${a} to ${b}. Add one in Data > Relationships.`;
    }
    out.push({ keys: fc.rowKeys, codes: fc.codes, uniq: fc.keys, map, same: base === d.table });
  }
  return out;
}

/**
 * A group id per base row for a set of dimensions: a number when the combinations fit (fast),
 * otherwise a joined string. The blank key (a row with no related row) gets its own slot.
 */
function groupIdOf(res: DimResolver[]): (r: number) => number | string {
  let space = 1;
  for (const d of res) space *= d.uniq.length + 1;
  if (space < 2 ** 52) {
    if (res.length === 1 && res[0].same) { const c = res[0].codes; return r => c[r]; }
    return r => {
      let id = 0;
      for (const d of res) { const t = d.same ? r : d.map(r); id = id * (d.uniq.length + 1) + (t < 0 ? d.uniq.length : d.codes[t]); }
      return id;
    };
  }
  return r => res.map(d => { const t = d.map(r); return t < 0 ? BLANK_KEY : d.keys[t].key; }).join(SEP);
}

const rowKeysOf = (res: DimResolver[], r: number): CatKey[] => res.map(d => { const t = d.same ? r : d.map(r); return t < 0 ? blankKey : d.keys[t]; });

const blankKey: CatKey = { key: BLANK_KEY, label: '(Blank)', sort: '￿' };

function eqFilters(dims: FieldRef[], keys: CatKey[]): VisualFilter[] {
  return dims.map((d, i) => ({ field: d, values: [keys[i].key], group: true }));
}

/** Choose a table to enumerate category combinations from when only measures are present. */
export function enumerationBase(model: Model, dims: FieldRef[], values: FieldRef[]): string | null {
  const candidates: string[] = [];
  for (const v of values) { const m = v.measure ? model.measure(v.measure) : undefined; if (m?.tableId) candidates.push(m.tableId); }
  for (const d of dims) if (d.table) candidates.push(d.table);
  for (const t of model.wb.tables) candidates.push(t.id);
  for (const c of candidates) {
    const r = model.reachable(c);
    if (dims.every(d => d.table && r.has(d.table))) return c;
  }
  return null;
}

export { bigAnswers } from './model';

/** A filter that narrows anything: picked values, a condition, a relative date or a Top N. */
export const isActiveFilter = (f: VisualFilter) => !!(f.values || f.op || f.rel || (f.topN && f.topN.n > 0 && f.topN.by));

/** Filters that must be turned into plain ones before a query: Top N and relative dates. */
/** A filter on a measure or a summarised column ("Sum of Sales") filters the visual's items by their value. */
export const isValueFilter = (f: VisualFilter) => !!(f.field.measure || f.field.agg);
const needsResolving = (f: VisualFilter) => !f.values && !isValueFilter(f) && (!!f.topN || (!!f.rel && !f.op));

/** The latest date in a column (relative date filters can count from it instead of today). */
function latestDate(model: Model, f: FieldRef): number | null {
  const ds = f.table ? model.dataset(f.table) : null;
  const idx = ds ? ds.headers.findIndex(h => h.toLowerCase() === (f.column ?? '').toLowerCase()) : -1;
  let hi = -Infinity;
  if (ds && idx >= 0) for (const x of ds.cols[idx]) if (typeof x === 'number' && x > hi) hi = x;
  return hi > -Infinity ? Math.floor(hi) : null;
}

/**
 * Top N filters become plain value filters: the N values of the field with the highest (or
 * lowest) total of the ranking field, worked out under the other filters (not the visual's own
 * groups), the way Power BI does it. Relative date filters become a date range.
 */
export function resolveTopNFilters(model: Model, filters: VisualFilter[]): VisualFilter[] {
  if (!filters.some(needsResolving)) return filters;
  const context = filters.filter(f => !f.topN && !f.group).map(f => (f.rel && !f.op && !f.values ? resolveRelative(model, f) : f));
  return filters.map(f => {
    if (!needsResolving(f)) return f;
    if (!f.topN) return resolveRelative(model, f);
    const { n, by, bottom } = f.topN;
    if (!(n > 0) || !by || !f.field.table || !f.field.column) return { field: f.field };
    const res = runQuery(model, { category: [f.field], values: [by], filters: context, sort: { by: 'value', dir: bottom ? 'asc' : 'desc' }, topN: bottom ? -Math.round(n) : Math.round(n), maxGroups: 100000 });
    return { field: f.field, values: res.rows.map(r => r.keys[0]?.key).filter((k): k is string => k !== undefined), ...(f.group ? { group: true } : {}) };
  });
}

function resolveRelative(model: Model, f: VisualFilter): VisualFilter {
  const r = f.rel!;
  const anchor = r.anchor === 'data' ? latestDate(model, f.field) ?? todaySerial() : todaySerial();
  const { lo, hi } = relativeRange(r, anchor);
  return { field: { table: f.field.table, column: f.field.column }, op: 'between', value: String(lo), value2: String(hi + 0.99999) };
}

/**
 * A measure in a visual's filters ("Total Sales is greater than 1000") keeps the items of the
 * visual's first field whose value passes, worked out under the other filters, as Power BI does.
 * With nothing to group by, the visual shows nothing when its total fails.
 */
function resolveValueFilters(model: Model, input: QueryInput): QueryInput | null {
  const vf = input.filters.filter(f => isValueFilter(f) && (f.op || (f.topN && f.topN.n > 0)));
  const rest = input.filters.filter(f => !isValueFilter(f));
  const cat = input.category[0];
  const test = (f: VisualFilter) => {
    const t1 = makeConditionTest(f.op!, f.value ?? '', f.value2);
    const t2 = f.and ? makeConditionTest(f.and.op, f.and.value ?? '', f.and.value2) : null;
    return (v: Value) => (t2 ? (f.and!.or ? t1(v) || t2(v) : t1(v) && t2(v)) : t1(v));
  };
  const out: VisualFilter[] = [...rest];
  for (const f of vf) {
    // Top N on a value ("Bottom 10 by Sum of Profit"): the items of the visual's first field ranked by it
    if (f.topN) {
      if (!cat) continue;
      const n = Math.round(f.topN.n), by = f.topN.by ?? f.field;
      const res = runQuery(model, { category: [cat], values: [by], filters: rest, sort: { by: 'value', dir: f.topN.bottom ? 'asc' : 'desc' }, topN: f.topN.bottom ? -n : n, maxGroups: 100000 });
      out.push({ field: cat, values: res.rows.map(r => r.keys[0]?.key).filter((k): k is string => k !== undefined) });
      continue;
    }
    const ok = test(f);
    if (!cat) {
      const tot = runQuery(model, { category: [], values: [f.field], filters: rest });
      if (!ok(tot.rows[0]?.values[0] ?? tot.totals[0] ?? null)) return null;
      continue;
    }
    const res = runQuery(model, { category: [cat], values: [f.field], filters: rest, maxGroups: 100000 });
    out.push({ field: cat, values: res.rows.filter(r => ok(r.values[0] ?? null)).map(r => r.keys[0]?.key).filter((k): k is string => k !== undefined) });
  }
  return { ...input, filters: out };
}

/** Run a visual query; results are kept per query until the data, measures or relationships change. */
export function runQuery(model: Model, input: QueryInput): QueryResult {
  // table calculations work on the rows the query gives back (the query itself runs without them)
  if (hasTableCalcs(input.values)) return applyTableCalcs(runQuery(model, { ...input, values: withoutTableCalcs(input.values) }), input.values);
  try {
    if (input.filters.some(needsResolving)) input = { ...input, filters: resolveTopNFilters(model, input.filters) };
    if (input.filters.some(isValueFilter)) {
      const next = resolveValueFilters(model, input);
      if (!next) return { rows: [], totals: input.values.map(() => null), seriesKeys: [] };
      input = next;
    }
    const big = bigAnswers.lookup?.(model, input);
    if (big) return { ...big, rows: big.rows.slice(), totals: big.totals.slice(), seriesKeys: big.seriesKeys.slice() };
    if (!queryOptions.cache) return runQueryNow(model, input);
    const res = cachedResult(model, 'q' + JSON.stringify(input), () => runQueryNow(model, input));
    return { ...res, rows: res.rows.slice(), totals: res.totals.slice(), seriesKeys: res.seriesKeys.slice() };
  } catch (err) {
    return { rows: [], totals: [], seriesKeys: [], error: (err as Error)?.message || 'Query could not be evaluated' };
  }
}

/** Values the columnar store can add up for a query on `base`, or null where it cannot. */
function fastSpecs(model: Model, q: QueryInput, base: string): (FastValue | null)[] {
  const internal = q.filters.some(f => f.field.table?.startsWith('\u0000'));
  return q.values.map(v => {
    if (!v.measure) return v.table && v.column && v.agg !== 'last' ? { table: v.table, column: v.column, agg: v.agg ?? 'sum' } : null;
    const m = !v.calcItem && !internal ? model.measure(v.measure) : undefined;
    const fm = m ? fastMeasure(model, m) : null;
    return fm && fm.table === base ? { ...fm, measure: true } : null;
  });
}

function runQueryNow(model: Model, input: QueryInput): QueryResult {
  // measures that are a plain SUM / AVERAGE / MIN / MAX of a column are added up in the same pass as columns
  const q: QueryInput = { ...input, values: input.values.map(v => {
    const m = v.measure && !v.calcItem ? model.measure(v.measure) : undefined;
    const simple = m && !input.filters.some(f => f.field.table?.startsWith('\u0000')) ? model.simpleMeasure(m) : null;
    return simple ?? v;
  }) };
  const dims = [...q.category, ...(q.series ? [q.series] : [])];
  const nCat = q.category.length;
  const maxGroups = q.maxGroups ?? 5000;
  const masks = model.masksFor(q.filters);
  // a value whose table the filters (or groups) cannot reach on their own is worked out through a
  // table that points at both (the order lines between Orders and Products), never left unfiltered
  const viaFor = new Map<string, { bridge: Bridge; others: string[] } | null>();
  const via = (base: string) => {
    if (!viaFor.has(base)) {
      const others = unreachedTables(model, base, dims, q.filters);
      const br = others.length ? findBridge(model, base, [...dims.map(d => d.table ?? ''), ...others]) : null;
      viaFor.set(base, br ? { bridge: br, others } : null);
    }
    return viaFor.get(base) ?? null;
  };
  const bridgeNotes = new Set<string>();
  const totals = q.values.map(v => {
    const b = !v.measure && v.table && unreachedTables(model, v.table, [], q.filters).length ? via(v.table) : null;
    if (b) { const t = bridgedTotal(model, v, b.bridge, masks); if (t !== undefined) return t; }
    return (queryOptions.fast && v.table ? fastTotal(model, v, masks.get(v.table)) : undefined) ?? model.fieldValue(v, q.filters);
  });
  if (!dims.length) return { rows: [{ keys: [], values: totals }], totals, seriesKeys: [] };

  type Group = { keys: CatKey[]; accs: (Acc | null)[]; fixed?: (Value | undefined)[] };
  const groups = new Map<string, Group>();
  let truncated = false;
  const ensure = (keys: CatKey[]) => {
    const gk = keys.map(k => k.key).join(SEP);
    let g = groups.get(gk);
    if (!g) {
      if (groups.size >= maxGroups) { truncated = true; return null; }
      g = { keys, accs: q.values.map(v => (v.measure ? null : new Acc(v.agg ?? 'sum'))) };
      groups.set(gk, g);
    }
    return g;
  };
  // per base table: rows of one group share a fast id, so keys are only looked at once per group
  const scan = (res: DimResolver[], rowCount: number, mask: Uint8Array | undefined, each?: (g: Group, r: number) => void) => {
    const idOf = groupIdOf(res);
    const local = new Map<number | string, Group | null>();
    for (let r = 0; r < rowCount; r++) {
      if (mask && !mask[r]) continue;
      const id = idOf(r);
      let g = local.get(id);
      if (g === undefined) { g = ensure(rowKeysOf(res, r)); local.set(id, g); }
      if (g && each) each(g, r);
    }
  };

  // 1. column aggregations: one pass per base table
  const byBase = new Map<string, number[]>();
  q.values.forEach((v, i) => { if (!v.measure && v.table) { const l = byBase.get(v.table) ?? []; l.push(i); byBase.set(v.table, l); } });
  const measureIdx = q.values.map((v, i) => (v.measure ? i : -1)).filter(i => i >= 0);
  // the columnar store does it in one tight pass when all the column values share one table
  let fast = false;
  const bases = new Set<string>();
  if (queryOptions.fast && byBase.size <= 1 && ![...byBase.keys()].some(b => via(b))) {
    const base = byBase.size ? [...byBase.keys()][0] : measureIdx.length ? enumerationBase(model, dims, q.values) : null;
    const fg = base ? fastGroups(model, base, dims, fastSpecs(model, q, base), masks.get(base), maxGroups) : null;
    if (fg) {
      bases.add(base!);
      fast = true; truncated = fg.truncated;
      fg.keys.forEach((keys, i) => groups.set(keys.map(k => k.key).join(SEP), { keys, accs: [], fixed: fg.values[i] }));
    }
  }
  if (!fast) for (const [base, idxs] of byBase) {
    const ds = model.dataset(base);
    if (!ds) return { rows: [], totals, seriesKeys: [], error: 'Table not found.' };
    const cols = idxs.map(i => { const c = model.column(base, q.values[i].column!); return c ? c.ds.cols[c.idx] : null; });
    if (cols.some(c => !c)) return { rows: [], totals, seriesKeys: [], error: 'A value column no longer exists.' };
    const b = via(base);
    if (b) {
      // through the bridge: each row of the numbers' table counts once under each group it reaches
      const bres = resolveDims(model, b.bridge.table, dims);
      const toV = bridgeRows(model, base, b.bridge);
      const bds = model.dataset(b.bridge.table);
      if (typeof bres === 'string' || !toV || !bds) return { rows: [], totals, seriesKeys: [], error: typeof bres === 'string' ? bres : 'Table not found.' };
      const vmask = masks.get(base);
      const seenBy = new Map<Group, Set<number>>();
      scan(bres, bds.rowCount, masks.get(b.bridge.table), (g, r) => {
        let seen = seenBy.get(g);
        if (!seen) { seen = new Set(); seenBy.set(g, seen); }
        const s = seen;
        toV(r, v => {
          if ((vmask && !vmask[v]) || s.has(v)) return;
          s.add(v);
          for (let j = 0; j < idxs.length; j++) g.accs[idxs[j]]!.add(cols[j]![v]);
        });
      });
      for (const i of idxs) bridgeNotes.add(bridgeNote(model, q.values[i], b.bridge, b.others));
      continue;
    }
    const res = resolveDims(model, base, dims);
    if (typeof res === 'string') return { rows: [], totals, seriesKeys: [], error: res };
    bases.add(base);
    const mask = masks.get(base);
    scan(res, ds.rowCount, mask, (g, r) => { for (let j = 0; j < idxs.length; j++) g.accs[idxs[j]]!.add(cols[j]![r]); });
  }

  // 2. measures: enumerate groups (from fact rows when there are no column values) then evaluate per group
  if (measureIdx.length) {
    if (!byBase.size && !fast) {
      const base = enumerationBase(model, dims, q.values);
      if (!base) return { rows: [], totals, seriesKeys: [], error: 'These fields are not related. Add a relationship in Data > Relationships.' };
      const res = resolveDims(model, base, dims);
      if (typeof res === 'string') return { rows: [], totals, seriesKeys: [], error: res };
      bases.add(base);
      const ds = model.dataset(base)!;
      const mask = masks.get(base);
      scan(res, ds.rowCount, mask);
    }
    for (const g of groups.values()) {
      const todo = measureIdx.filter(i => g.fixed?.[i] === undefined);
      if (!todo.length) continue;
      const gf = [...q.filters, ...eqFilters(dims, g.keys)];
      (g as { mvals?: Map<number, Value> }).mvals = new Map(todo.map(i => [i, model.fieldValue(q.values[i], gf)]));
    }
  }

  const rows: QueryRow[] = [...groups.values()].map(g => ({
    keys: g.keys.slice(0, nCat),
    series: q.series ? g.keys[nCat] : undefined,
    values: q.values.map((v, i) => (g.fixed?.[i] !== undefined ? g.fixed[i]! : v.measure ? (g as { mvals?: Map<number, Value> }).mvals?.get(i) ?? null : g.accs[i]!.result())),
  }));

  const done = finishQuery(rows, q, totals, truncated);
  const notes = new Set<string>(bridgeNotes);
  for (const b of bases) for (const d of dims) if (d.table) for (const n of model.pathNotes(b, d.table)) notes.add(n);
  return notes.size ? { ...done, notes: [...notes] } : done;
}

/**
 * The total of a value over the rows of its table that some row of the bridge reaches, under
 * the filters (a filter on Products reaches Orders only through the order lines).
 */
function bridgedTotal(model: Model, v: FieldRef, bridge: Bridge, masks: Map<string, Uint8Array>): Value | undefined {
  if (!v.table || !v.column) return undefined;
  const c = model.column(v.table, v.column);
  const toV = bridgeRows(model, v.table, bridge);
  const bds = model.dataset(bridge.table);
  if (!c || !toV || !bds) return undefined;
  const col = c.ds.cols[c.idx];
  const bmask = masks.get(bridge.table), vmask = masks.get(v.table);
  const hit = new Uint8Array(c.ds.rowCount);
  for (let r = 0; r < bds.rowCount; r++) {
    if (bmask && !bmask[r]) continue;
    toV(r, x => { if (!vmask || vmask[x]) hit[x] = 1; });
  }
  const acc = new Acc(v.agg ?? 'sum');
  for (let i = 0; i < hit.length; i++) if (hit[i]) acc.add(col[i]);
  return acc.result();
}

/** Series keys, sorting and top N: the last part of every query, wherever the groups came from. */
export function finishQuery(rows: QueryRow[], q: QueryInput, totals: Value[], truncated: boolean): QueryResult {
  const seriesMap = new Map<string, CatKey>();
  for (const r of rows) if (r.series) seriesMap.set(r.series.key, r.series);
  const seriesKeys = [...seriesMap.values()].sort((a, b) => cmpSort(a.sort, b.sort));

  // sort & top N (by category combination)
  const catTotal = new Map<string, number>();
  for (const r of rows) {
    const k = r.keys.map(x => x.key).join(SEP);
    const v = r.values[0];
    catTotal.set(k, (catTotal.get(k) ?? 0) + (typeof v === 'number' ? v : 0));
  }
  const sort = q.sort ?? { by: 'category', dir: 'asc' };
  const catCmp = (a: QueryRow, b: QueryRow) => {
    for (let i = 0; i < a.keys.length; i++) { const c = cmpSort(a.keys[i].sort, b.keys[i].sort); if (c) return c; }
    return 0;
  };
  rows.sort((a, b) => {
    let c: number;
    if (sort.by === 'value') {
      const va = catTotal.get(a.keys.map(x => x.key).join(SEP)) ?? 0, vb = catTotal.get(b.keys.map(x => x.key).join(SEP)) ?? 0;
      c = va - vb;
      if (!c) c = catCmp(a, b);
    } else c = catCmp(a, b);
    if (sort.dir === 'desc') c = -c;
    if (!c && a.series && b.series) c = cmpSort(a.series.sort, b.series.sort);
    return c;
  });
  if (q.topN) {
    // positive = top N, negative = bottom N
    const ranked = [...catTotal.entries()].sort((a, b) => (q.topN! > 0 ? b[1] - a[1] : a[1] - b[1])).slice(0, Math.abs(q.topN)).map(e => e[0]);
    const keep = new Set(ranked);
    rows = rows.filter(r => keep.has(r.keys.map(x => x.key).join(SEP)));
  }
  return { rows, totals, seriesKeys, truncated };
}

export function cmpSort(a: number | string, b: number | string): number {
  if (typeof a === 'number' && typeof b === 'number') return a - b;
  if (typeof a === 'number') return -1;
  if (typeof b === 'number') return 1;
  return naturalCompare(a, b);
}

/** Distinct values of a field (for slicers and filter pickers), respecting other filters. */
export function distinctValues(model: Model, f: FieldRef, filters: VisualFilter[] = [], limit = 2000): CatKey[] {
  if (!f.table || !f.column) return [];
  // a big table's sheet holds a preview: its values come from every row (the column totals, or DuckDB in a pass)
  filters = resolveTopNFilters(model, filters);
  const big = model.table(f.table)?.big ? bigDistinct(model, f, filters, limit) : null;
  if (big) return big;
  const keys = model.fieldKeys(f);
  if (!keys) return [];
  const mask = model.masksFor(filters).get(f.table);
  const seen = new Map<string, CatKey>();
  for (let i = 0; i < keys.length && seen.size < limit; i++) if (!mask || mask[i]) if (!seen.has(keys[i].key)) seen.set(keys[i].key, keys[i]);
  return [...seen.values()].sort((a, b) => cmpSort(a.sort, b.sort));
}

/** The values of a big table's column over every row, or null when they are not known here. */
function bigDistinct(model: Model, f: FieldRef, filters: VisualFilter[], limit: number): CatKey[] | null {
  const type = model.columnType(f);
  const tot = !filters.length && !f.dateLevel ? bigColumnTotals(model.table(f.table), f.column!) : undefined;
  if (tot?.values && (type === 'text' || type === 'bool')) {
    return tot.values.slice(0, limit).map(v => keyOf(type === 'bool' ? /^true$/i.test(v.label) : v.label, type)).sort((a, b) => cmpSort(a.sort, b.sort));
  }
  const res = bigAnswers.lookup?.(model, { category: [f], values: [], filters, maxGroups: limit });
  return res ? res.rows.map(r => r.keys[0]).filter((k): k is CatKey => !!k).sort((a, b) => cmpSort(a.sort, b.sort)) : null;
}

// ── Pivot tables ──────────────────────────────────────────────────────────

export interface PivotHeader { keys: CatKey[]; level: number; kind: 'item' | 'subtotal' | 'grand' }
export interface PivotResult {
  rows: PivotHeader[];
  cols: PivotHeader[];
  cells: Value[][][];      // [row][col][value]
  error?: string;
  truncated?: boolean;
}

export function runPivot(model: Model, def: PivotDef): PivotResult {
  if (def.filters.some(needsResolving)) def = { ...def, filters: resolveTopNFilters(model, def.filters) };
  const empty: PivotResult = { rows: [], cols: [], cells: [] };
  const base = def.tableId;
  const ds = model.dataset(base);
  if (!ds) return { ...empty, error: 'Choose a source table.' };
  const values = def.values.length ? def.values : [];
  const rowRes = resolveDims(model, base, def.rows);
  const colRes = resolveDims(model, base, def.cols);
  if (typeof rowRes === 'string') return { ...empty, error: rowRes };
  if (typeof colRes === 'string') return { ...empty, error: colRes };
  const masks = model.masksFor(def.filters);
  const mask = masks.get(base);
  const R = def.rows.length, C = def.cols.length;
  const valueCols = values.map(v => (v.measure ? null : v.table === base || !v.table ? model.column(base, v.column!) : null));
  for (let i = 0; i < values.length; i++) if (!values[i].measure && !valueCols[i]) return { ...empty, error: `Value field ${values[i].column} must come from ${ds.table.name}, or use a measure.` };

  // accumulators keyed by rowPrefix|colPrefix
  const accs = new Map<string, (Acc | null)[]>();
  const rowTree = new Map<string, CatKey[]>(); // prefix key → keys
  const colTree = new Map<string, CatKey[]>();
  const MAXK = 200_000;
  let truncated = false;
  // a big table: each level of rows × columns is one grouped query over all its rows (run in DuckDB
  // by withBigAnswers), instead of the preview rows in memory
  const grouped = ds.table.big ? bigPivot(model, def, values) : null;
  if (grouped) {
    truncated = grouped.truncated;
    for (const [k, keys] of grouped.rowTree) rowTree.set(k, keys);
    for (const [k, keys] of grouped.colTree) colTree.set(k, keys);
  }
  for (let r = 0; r < (grouped ? 0 : ds.rowCount); r++) {
    if (mask && !mask[r]) continue;
    const rk = rowRes.map(d => { const t = d.map(r); return t < 0 ? blankKey : d.keys[t]; });
    const ck = colRes.map(d => { const t = d.map(r); return t < 0 ? blankKey : d.keys[t]; });
    for (let i = 0; i <= R; i++) { const p = rk.slice(0, i); const k = p.map(x => x.key).join(SEP); if (!rowTree.has(k)) rowTree.set(k, p); }
    for (let j = 0; j <= C; j++) { const p = ck.slice(0, j); const k = p.map(x => x.key).join(SEP); if (!colTree.has(k)) colTree.set(k, p); }
    for (let i = 0; i <= R; i++) {
      const rp = rk.slice(0, i).map(x => x.key).join(SEP);
      for (let j = 0; j <= C; j++) {
        const cp = ck.slice(0, j).map(x => x.key).join(SEP);
        const key = rp + '|' + cp;
        let a = accs.get(key);
        if (!a) {
          if (accs.size > MAXK) { truncated = true; continue; }
          a = values.map(v => (v.measure ? null : new Acc(v.agg ?? 'sum')));
          accs.set(key, a);
        }
        values.forEach((v, vi) => { if (!v.measure) a![vi]!.add(valueCols[vi]!.ds.cols[valueCols[vi]!.idx][r]); });
      }
    }
  }

  const order = (tree: Map<string, CatKey[]>, depth: number, subtotals: boolean, grand: boolean, subtotalFirst: boolean): PivotHeader[] => {
    const children = new Map<string, CatKey[][]>();
    for (const keys of tree.values()) {
      if (!keys.length) continue;
      const parent = keys.slice(0, -1).map(x => x.key).join(SEP);
      const l = children.get(parent) ?? []; l.push(keys); children.set(parent, l);
    }
    const out: PivotHeader[] = [];
    const walk = (prefix: string, level: number) => {
      const kids = (children.get(prefix) ?? []).sort((a, b) => cmpSort(a[a.length - 1].sort, b[b.length - 1].sort));
      for (const k of kids) {
        const kk = k.map(x => x.key).join(SEP);
        if (level + 1 === depth) out.push({ keys: k, level, kind: 'item' });
        else {
          if (subtotals && subtotalFirst) out.push({ keys: k, level, kind: 'subtotal' });
          else if (!subtotals) out.push({ keys: k, level, kind: 'subtotal' }); // group header row
          walk(kk, level + 1);
          if (subtotals && !subtotalFirst) out.push({ keys: k, level, kind: 'subtotal' });
        }
      }
    };
    if (depth > 0) walk('', 0);
    if (grand || depth === 0) out.push({ keys: [], level: 0, kind: 'grand' });
    return out;
  };
  // every subtotal and grand total is worked out (Show Values As needs them), then hidden as asked
  const allRows = order(rowTree, R, true, true, true);
  const allCols = order(colTree, C, C > 1, true, false);

  const allCells: Value[][][] = allRows.map(rh => allCols.map(ch => {
    const key = rh.keys.map(x => x.key).join(SEP) + '|' + ch.keys.map(x => x.key).join(SEP);
    if (grouped) return grouped.cells.get(key)?.slice() ?? values.map(() => null);
    const a = accs.get(key);
    return values.map((v, vi) => {
      if (v.measure) {
        const f = [...def.filters, ...eqFilters(def.rows.slice(0, rh.keys.length), rh.keys), ...eqFilters(def.cols.slice(0, ch.keys.length), ch.keys)];
        if (!a && (rh.keys.length || ch.keys.length)) return null;
        return model.fieldValue(v, f);
      }
      return a ? a[vi]!.result() : null;
    });
  }));

  // show values as % of …, difference from, running total, rank
  applyShowAs(allRows, allCols, allCells, values.map(v => resolveShowAs(v, def.rows, def.cols, def.valueDisplay)));

  const keepRow = allRows.map(h => h.kind !== 'grand' || R === 0 || def.showColTotals !== false);
  const keepCol = allCols.map(h => (h.kind === 'grand' ? C === 0 || def.showRowTotals !== false : h.kind !== 'subtotal' || !!def.showSubtotals));
  const rows = allRows.filter((_, i) => keepRow[i]);
  const cols = allCols.filter((_, j) => keepCol[j]);
  const cells = allCells.filter((_, i) => keepRow[i]).map(r => r.filter((_, j) => keepCol[j]));
  return { rows, cols, cells, truncated };
}

/**
 * A pivot on a big table from grouped queries, one per level of rows and columns (with every row
 * and column level, subtotals and totals are exact even for averages and distinct counts). Null
 * when an answer isn't in yet or can't be written as SQL: the preview rows are used for now.
 */
function bigPivot(model: Model, def: PivotDef, values: FieldRef[]) {
  if (!bigAnswers.lookup) return null;
  const R = def.rows.length, C = def.cols.length;
  const rowTree = new Map<string, CatKey[]>(), colTree = new Map<string, CatKey[]>();
  const cells = new Map<string, Value[]>();
  let truncated = false, missing = false;
  for (let i = 0; i <= R; i++) for (let j = 0; j <= C; j++) {
    const res = bigAnswers.lookup(model, { category: [...def.rows.slice(0, i), ...def.cols.slice(0, j)], values, filters: def.filters, maxGroups: 200_000 });
    if (!res || res.error) { missing = true; continue; }
    if (res.truncated) truncated = true;
    if (i + j === 0) { cells.set('|', res.totals.slice()); rowTree.set('', []); colTree.set('', []); continue; }
    for (const row of res.rows) {
      const rk = row.keys.slice(0, i), ck = row.keys.slice(i);
      const rp = rk.map(x => x.key).join(SEP), cp = ck.map(x => x.key).join(SEP);
      if (!rowTree.has(rp)) rowTree.set(rp, rk);
      if (!colTree.has(cp)) colTree.set(cp, ck);
      cells.set(rp + '|' + cp, row.values.slice());
    }
  }
  return missing ? null : { rowTree, colTree, cells, truncated };
}

export { keyOf, isError };

/**
 * Periods with no rows put back into a result by month, quarter or year, with no value, so a line
 * does not join February to June as if they were next to each other (and a month-on-month change
 * is never worked out across a gap). Only for one date category, sorted by date; at most 600 periods.
 */
export function fillDatePeriods(res: QueryResult, level: string | undefined): QueryResult {
  if (!res.rows.length || (level !== 'yearMonth' && level !== 'quarter' && level !== 'year')) return res;
  const ordinal = (k: CatKey): number | null => {
    let m: RegExpExecArray | null;
    if ((m = /^ym(\d+)-(\d+)$/.exec(k.key))) return +m[1] * 12 + (+m[2] - 1);
    if ((m = /^q(\d+)-(\d)$/.exec(k.key))) return +m[1] * 4 + (+m[2] - 1);
    if ((m = /^y(\d+)$/.exec(k.key))) return +m[1];
    return null;
  };
  const at = res.rows.map(r => (r.keys.length === 1 ? ordinal(r.keys[0]) : null));
  if (at.some(x => x === null)) return res;
  for (let i = 1; i < at.length; i++) if ((at[i] as number) < (at[i - 1] as number)) return res;   // not in date order
  const lo = at[0] as number, hi = at[at.length - 1] as number;
  if (hi - lo > 600) return res;
  const have = new Set(at);
  if (have.size === hi - lo + 1) return res;
  const MON = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
  const keyFor = (o: number): CatKey => level === 'yearMonth'
    ? { key: `ym${Math.floor(o / 12)}-${(o % 12) + 1}`, label: `${MON[o % 12]} ${Math.floor(o / 12)}`, sort: Math.floor(o / 12) * 100 + (o % 12) + 1 }
    : level === 'quarter'
      ? { key: `q${Math.floor(o / 4)}-${(o % 4) + 1}`, label: `${Math.floor(o / 4)} Q${(o % 4) + 1}`, sort: Math.floor(o / 4) * 10 + (o % 4) + 1 }
      : { key: 'y' + o, label: String(o), sort: o };
  const width = res.rows[0].values.length;
  const series = res.seriesKeys.length ? res.seriesKeys : [undefined];
  const rows: QueryRow[] = [];
  let j = 0;
  for (let o = lo; o <= hi; o++) {
    if (have.has(o)) { while (j < res.rows.length && at[j] === o) rows.push(res.rows[j++]); continue; }
    const k = keyFor(o);
    for (const s of series) rows.push({ keys: [k], ...(s ? { series: s } : {}), values: new Array(width).fill(null) });
  }
  return { ...res, rows };
}
