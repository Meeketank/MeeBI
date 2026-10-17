// More of Power BI's DAX for measures: window functions (OFFSET, INDEX, WINDOW, RANK, ROWNUMBER
// with ORDERBY and PARTITIONBY), parent-child paths (PATH and friends), table functions
// (GENERATE, CROSSJOIN, UNION, EXCEPT, INTERSECT, NATURALINNERJOIN, DATATABLE, ROW…), lookups
// (LOOKUPVALUE, CONTAINS…), security (USERPRINCIPALNAME for row-level security) and the small
// scalar ones (DATEDIFF, QUARTER, COMBINEVALUES…). The model calls this for any function it does
// not handle itself; undefined means "not a DAX function here", so the Excel one runs.

import { CellError, isError, type Table, type Value, type VisualFilter } from './types';
import type { Model, DaxTable as DaxTableT } from './model';
import { DaxTable, keyOf } from './model';
import { Matrix, type EvalContext, type Result } from './formula/evaluator';
import type { Node } from './formula/parser';
import { compareValues, serialToParts } from './values';

export interface DaxRow { t: DaxTableT; i: number; outer?: DaxRow }

export interface DaxApi {
  model: Model;
  filters: VisualFilter[];
  row?: DaxRow;
  caller: EvalContext;
  ev(n: Node, ctx?: EvalContext): Value;
  evRaw(n: Node, ctx?: EvalContext): Result;
  table(n: Node, ctx?: EvalContext): DaxTableT;
  rowCtx(t: DaxTableT, i: number, f?: VisualFilter[]): EvalContext;
  ctxFor(f: VisualFilter[]): EvalContext;
  columnOf(n: Node): { table: Table; column: string } | undefined;
  tableOf(n: Node): Table | undefined;
  rowValue(r: DaxRow, tid: string | undefined, col: string): { v: Value } | undefined;
  tableRows(tid: string, f: VisualFilter[] | null): DaxTableT;
  distinctOf(cols: { table: Table; column: string }[], f: VisualFilter[] | null): DaxTableT;
  transition(f: VisualFilter[], r: DaxRow): VisualFilter[];
  user(): string;
}

const kOf = (v: Value) => keyOf(v, 'text').key;
const rowKey = (r: Value[]) => r.map(kOf).join('\u0001');
const cmp = (a: Value, b: Value) => compareValues(isError(a) || a === null ? 0 : a, isError(b) || b === null ? 0 : b);
const isCall = (n: Node | undefined, ...names: string[]): n is Node & { k: 'call' } => n?.k === 'call' && names.includes(n.name);
const word = (n: Node | undefined) => (n?.k === 'name' ? n.v.toUpperCase() : '');
const truthy = (v: Value) => v === true || (typeof v === 'number' && v !== 0);
const SERIAL_UNIX = 25569;

/** Positions of the pieces of a window function call (OFFSET, INDEX, WINDOW, RANK, ROWNUMBER). */
function windowParts(args: Node[]) {
  const orderBy = args.find(a => isCall(a, 'ORDERBY'));
  const partitionBy = args.find(a => isCall(a, 'PARTITIONBY'));
  const matchBy = args.find(a => isCall(a, 'MATCHBY'));
  const relation = args.find(a => a !== orderBy && a !== partitionBy && a !== matchBy && a.k !== 'empty' && a.k !== 'num' && a.k !== 'un' && !['KEEP', 'FIRST', 'LAST', 'DEFAULT', 'ABS', 'REL', 'SKIP', 'DENSE', 'ASC', 'DESC'].includes(word(a)));
  return { orderBy, partitionBy, matchBy, relation };
}

/**
 * The rows of a window function's relation in order, the partition of each row, and which row
 * the current filter (or row) context is on.
 */
function windowRows(api: DaxApi, parts: ReturnType<typeof windowParts>) {
  const orderNodes: { e: Node; asc: boolean }[] = [];
  if (parts.orderBy?.k === 'call') {
    const a = parts.orderBy.args;
    for (let i = 0; i < a.length; i++) {
      const next = word(a[i + 1]);
      orderNodes.push({ e: a[i], asc: next !== 'DESC' && next !== '0' });
      if (next === 'ASC' || next === 'DESC') i++;
    }
  }
  const partCols = parts.partitionBy?.k === 'call' ? parts.partitionBy.args.map(x => api.columnOf(x)).filter((x): x is { table: Table; column: string } => !!x) : [];
  let t: DaxTableT;
  if (parts.relation) t = api.table(parts.relation);
  else {
    // no relation: the order and partition columns, as ALLSELECTED would give them
    const cols = [...orderNodes.map(o => api.columnOf(o.e)), ...partCols].filter((x): x is { table: Table; column: string } => !!x);
    if (!cols.length) throw new CellError('#VALUE!', 'Give a table or ORDERBY(Table[Column])');
    t = api.distinctOf(cols.filter((c, i) => cols.findIndex(d => d.table.id === c.table.id && d.column === c.column) === i), api.filters.filter(f => !f.group));
  }
  if (!orderNodes.length) orderNodes.push(...t.cols.map((_, j) => ({ e: { k: 'num', v: j } as Node, asc: true })));
  const keys = t.rows.map((_, i) => orderNodes.map(o => (o.e.k === 'num' ? t.rows[i][o.e.v] : api.ev(o.e, api.rowCtx(t, i)))));
  const order = t.rows.map((_, i) => i).sort((a, b) => {
    for (let k = 0; k < orderNodes.length; k++) { const c = cmp(keys[a][k], keys[b][k]); if (c) return orderNodes[k].asc ? c : -c; }
    return a - b;
  });
  const partOf = (i: number) => partCols.map(c => kOf(api.rowValue({ t, i }, c.table.id, c.column)?.v ?? null)).join('\u0001');
  // the current row: every column of the relation that the context pins to one value must match
  const pinned: { j: number; key: string }[] = [];
  t.cols.forEach((c, j) => {
    if (!c.table) return;
    if (api.row) { const v = api.rowValue(api.row, c.table, c.column); if (v) { pinned.push({ j, key: kOf(v.v) }); return; } }
    const f = [...api.filters].reverse().find(x => x.field.table === c.table && x.field.column?.toLowerCase() === c.column.toLowerCase() && !x.field.dateLevel && x.values?.length === 1);
    if (f) pinned.push({ j, key: f.values![0] });
  });
  const hits = pinned.length ? t.rows.map((_, i) => i).filter(i => pinned.every(p => keyOf(t.rows[i][p.j], 'text').key === p.key || keyOf(t.rows[i][p.j], typeof t.rows[i][p.j] === 'number' ? 'number' : 'text').key === p.key)) : [];
  const current = hits.length === 1 ? hits[0] : -1;
  return { t, order, keys, partOf, current, orderNodes };
}

/** A DAX window function (or undefined when it is the Excel function of the same name). */
function windowFn(api: DaxApi, name: string, args: Node[]): Result | undefined {
  const daxForm = args.some(a => isCall(a, 'ORDERBY', 'PARTITIONBY', 'MATCHBY')) || ((name === 'OFFSET' || name === 'INDEX') && args.length >= 2 && (args[1].k === 'name' || args[1].k === 'call') && !!tryTable(api, args[1]))
    || (name === 'RANK' && (['SKIP', 'DENSE'].includes(word(args[0])) || args[0]?.k === 'empty')) || name === 'WINDOW' || name === 'ROWNUMBER';
  if (!daxForm) return undefined;
  const parts = windowParts(name === 'WINDOW' ? args.slice(4) : name === 'RANK' ? args.slice(1) : name === 'ROWNUMBER' ? args : args.slice(1));
  const w = windowRows(api, parts);
  const inPart = (i: number) => { const p = w.partOf(i); return w.order.filter(x => w.partOf(x) === p); };
  if (name === 'RANK' || name === 'ROWNUMBER') {
    if (w.current < 0) return null;
    const rows = inPart(w.current);
    if (name === 'ROWNUMBER') return rows.indexOf(w.current) + 1;
    const same = (a: number, b: number) => w.keys[a].every((v, k) => cmp(v, w.keys[b][k]) === 0);
    const dense = word(args[0]) === 'DENSE';
    let rank = 1, seen = 0;
    for (let k = 0; k < rows.length; k++) {
      if (k > 0 && !same(rows[k], rows[k - 1])) rank = dense ? rank + 1 : k + 1;
      if (rows[k] === w.current || same(rows[k], w.current)) { seen = rank; break; }
    }
    return seen;
  }
  const one = (i: number | undefined) => (i === undefined || i < 0 ? w.t.subset([]) : w.t.subset([i]));
  if (name === 'OFFSET') {
    if (w.current < 0) return w.t.subset([]);
    const delta = Number(api.ev(args[0]));
    const rows = inPart(w.current);
    return one(rows[rows.indexOf(w.current) + delta]);
  }
  if (name === 'INDEX') {
    const pos = Number(api.ev(args[0]));
    const rows = w.current >= 0 ? inPart(w.current) : w.order;
    return one(pos > 0 ? rows[pos - 1] : pos < 0 ? rows[rows.length + pos] : undefined);
  }
  // WINDOW(from, ABS|REL, to, ABS|REL, …)
  const from = Number(api.ev(args[0])), to = Number(api.ev(args[2]));
  const relFrom = word(args[1]) !== 'ABS', relTo = word(args[3]) !== 'ABS';
  const rows = w.current >= 0 ? inPart(w.current) : w.order;
  const at = w.current >= 0 ? rows.indexOf(w.current) : -1;
  if ((relFrom || relTo) && at < 0) return w.t.subset([]);
  const abs = (n: number) => (n > 0 ? n - 1 : rows.length + n);
  const a = Math.max(0, relFrom ? at + from : abs(from)), b = Math.min(rows.length - 1, relTo ? at + to : abs(to));
  return w.t.subset(rows.slice(a, b + 1).sort((x, y) => x - y));
}

function tryTable(api: DaxApi, n: Node): DaxTableT | null {
  if (n.k === 'name' && !api.model.tableByName(n.v)) return null;
  try { const r = api.evRaw(n); return r instanceof DaxTable ? r : null; } catch { return null; }
}

/** A table from plain values (DATATABLE, ROW, joins): columns without a source table. */
const plainTable = (names: string[], rows: Value[][]) => new DaxTable(rows, names.map(column => ({ column })));

/** The text of a parent-child path, from the top of the tree down to the row: "1|4|9". */
function pathOf(api: DaxApi, args: Node[]): Value {
  const idc = api.columnOf(args[0]), pc = api.columnOf(args[1]);
  if (!idc || !pc || idc.table.id !== pc.table.id) throw new CellError('#VALUE!', 'PATH needs the id column and the parent id column of one table, e.g. PATH(Staff[ID], Staff[ManagerID])');
  const all = api.tableRows(idc.table.id, null);
  const ji = all.find(idc.table.id, idc.column), jp = all.find(pc.table.id, pc.column);
  const parent = new Map<string, Value>();
  for (const r of all.rows) parent.set(kOf(r[ji]), r[jp]);
  let cur: Value = api.ev(args[0]);
  if (cur === null || cur === '') return null;
  const out: string[] = [];
  const seen = new Set<string>();
  while (cur !== null && cur !== '' && !isError(cur)) {
    const k = kOf(cur);
    if (seen.has(k)) throw new CellError('#VALUE!', 'PATH found a loop: a row is its own ancestor');
    seen.add(k); out.unshift(String(cur));
    cur = parent.has(k) ? parent.get(k)! : null;
  }
  return out.join('|');
}

const pathItems = (v: Value) => (v === null || v === '' ? [] : String(v).split('|'));

/** Join rows of two tables on the columns they share (the same name; related key columns usually are). */
function join(a: DaxTableT, b: DaxTableT, outer: boolean): DaxTableT {
  const shared: [number, number][] = [];
  a.cols.forEach((c, i) => { const j = b.cols.findIndex(d => c.column.toLowerCase() === d.column.toLowerCase()); if (j >= 0) shared.push([i, j]); });
  if (!shared.length) throw new CellError('#VALUE!', 'The two tables have no column in common to join on');
  const extra = b.cols.map((_, j) => j).filter(j => !shared.some(s => s[1] === j));
  const index = new Map<string, Value[][]>();
  for (const r of b.rows) { const k = shared.map(s => kOf(r[s[1]])).join('\u0001'); (index.get(k) ?? index.set(k, []).get(k)!).push(r); }
  const rows: Value[][] = [];
  for (const r of a.rows) {
    const hits = index.get(shared.map(s => kOf(r[s[0]])).join('\u0001'));
    if (hits) for (const h of hits) rows.push([...r, ...extra.map(j => h[j])]);
    else if (outer) rows.push([...r, ...extra.map(() => null)]);
  }
  return new DaxTable(rows, [...a.cols, ...extra.map(j => b.cols[j])]);
}

/** Whole calendar units between two dates, counted the way DAX does (boundaries crossed). */
function dateDiff(a: number, b: number, unit: string): number {
  const pa = serialToParts(Math.floor(a)), pb = serialToParts(Math.floor(b));
  switch (unit) {
    case 'YEAR': return pb.y - pa.y;
    case 'QUARTER': return (pb.y - pa.y) * 4 + Math.floor((pb.m - 1) / 3) - Math.floor((pa.m - 1) / 3);
    case 'MONTH': return (pb.y - pa.y) * 12 + pb.m - pa.m;
    case 'WEEK': { const sunday = (s: number) => Math.floor(s) - (((Math.floor(s) - 1) % 7) + 7) % 7; return Math.round((sunday(b) - sunday(a)) / 7); }
    case 'HOUR': return Math.floor(b * 24 + 1e-9) - Math.floor(a * 24 + 1e-9);
    case 'MINUTE': return Math.floor(b * 1440 + 1e-7) - Math.floor(a * 1440 + 1e-7);
    case 'SECOND': return Math.round((b - a) * 86400);
    default: return Math.floor(b) - Math.floor(a);
  }
}

export function moreDax(api: DaxApi, name: string, args: Node[]): Result | undefined {
  const ev = (n: Node, c?: EvalContext) => api.ev(n, c);
  switch (name) {
    case 'OFFSET': case 'INDEX': case 'WINDOW': case 'RANK': case 'ROWNUMBER':
      return windowFn(api, name, args);
    case 'ORDERBY': case 'PARTITIONBY': case 'MATCHBY':
      return new CellError('#VALUE!', `${name}() only works inside OFFSET, INDEX, WINDOW, RANK or ROWNUMBER`);
    case 'PATH': return args.length >= 2 ? pathOf(api, args) : undefined;
    case 'PATHLENGTH': return args[0] ? pathItems(ev(args[0])).length : undefined;
    case 'PATHCONTAINS': return args.length >= 2 ? pathItems(ev(args[0])).includes(String(ev(args[1]) ?? '')) : undefined;
    case 'PATHITEM': case 'PATHITEMREVERSE': {
      if (args.length < 2) return undefined;
      const items = pathItems(ev(args[0]));
      if (name === 'PATHITEMREVERSE') items.reverse();
      const v = items[Number(ev(args[1])) - 1];
      if (v === undefined) return null;
      return args[2] && Number(ev(args[2])) === 1 ? Number(v) : v;
    }
    case 'USERPRINCIPALNAME': case 'USERNAME': case 'USEROBJECTID': return api.user();
    case 'CUSTOMDATA': return '';
    case 'USERCULTURE': return api.model.wb.settings.locale || 'en-US';
    case 'APPROXIMATEDISTINCTCOUNT': return args[0] ? api.evRaw({ k: 'call', name: 'DISTINCTCOUNT', args }) : undefined;
    case 'IF.EAGER': return api.evRaw({ k: 'call', name: 'IF', args });
    case 'NONVISUAL': case 'IGNORE': case 'EVALUATEANDLOG': return args[0] ? api.evRaw(args[0]) : null;
    case 'ERROR': return new CellError('#VALUE!', args[0] ? String(ev(args[0]) ?? '') : 'Error');
    case 'CURRENCY': { const v = args[0] ? ev(args[0]) : null; return typeof v === 'number' ? Math.round(v * 10000) / 10000 : v; }
    case 'QUARTER': { const v = args[0] ? ev(args[0]) : null; return typeof v === 'number' ? Math.floor((serialToParts(Math.floor(v)).m - 1) / 3) + 1 : null; }
    case 'UTCNOW': return Date.now() / 86400000 + SERIAL_UNIX;
    case 'UTCTODAY': return Math.floor(Date.now() / 86400000) + SERIAL_UNIX;
    case 'DATEDIFF': {
      if (args.length < 3) return undefined;
      const a = ev(args[0]), b = ev(args[1]);
      if (typeof a !== 'number' || typeof b !== 'number') return null;
      return dateDiff(a, b, word(args[2]) || String(ev(args[2])).toUpperCase());
    }
    case 'COMBINEVALUES': return args.length >= 2 ? args.slice(1).map(a => String(ev(a) ?? '')).join(String(ev(args[0]) ?? '')) : undefined;
    case 'CONTAINSSTRING': case 'CONTAINSSTRINGEXACT': {
      if (args.length < 2) return undefined;
      const a = String(ev(args[0]) ?? ''), b = String(ev(args[1]) ?? '');
      if (name === 'CONTAINSSTRINGEXACT') return a.includes(b);
      // like SEARCH: any case, with ? and * wildcards
      const re = new RegExp(b.toLowerCase().replace(/[.+^${}()|[\]\\]/g, '\\$&').replace(/\*/g, '.*').replace(/\?/g, '.'));
      return re.test(a.toLowerCase());
    }
    case 'ISAFTER': case 'ISONORAFTER': {
      // pairs of values, each optionally followed by ASC or DESC
      for (let i = 0; i + 1 < args.length;) {
        const a = ev(args[i]), b = ev(args[i + 1]);
        const dir = word(args[i + 2]);
        const desc = dir === 'DESC';
        i += dir === 'ASC' || dir === 'DESC' ? 3 : 2;
        const c = cmp(a, b) * (desc ? -1 : 1);
        if (c) return c > 0;
      }
      return name === 'ISONORAFTER';
    }
    case 'ISEMPTY': return args[0] ? api.table(args[0]).h === 0 : undefined;
    case 'ISSUBTOTAL': return false;
    case 'LOOKUPVALUE': {
      if (args.length < 3) return undefined;
      const res = api.columnOf(args[0]);
      if (!res) throw new CellError('#VALUE!', 'LOOKUPVALUE needs the result column first, e.g. LOOKUPVALUE(Products[Price], Products[Name], "Desk")');
      const all = api.tableRows(res.table.id, null);
      const pairs: { j: number; key: string }[] = [];
      for (let i = 1; i + 1 < args.length; i += 2) {
        const c = api.columnOf(args[i]);
        if (!c || c.table.id !== res.table.id) throw new CellError('#VALUE!', 'LOOKUPVALUE search columns must be in the same table as the result column');
        pairs.push({ j: all.find(c.table.id, c.column), key: kOf(ev(args[i + 1])) });
      }
      const alt = args.length % 2 === 0 ? args[args.length - 1] : undefined;
      const jr = all.find(res.table.id, res.column);
      const found = new Map<string, Value>();
      for (const r of all.rows) if (pairs.every(p => kOf(r[p.j]) === p.key)) found.set(kOf(r[jr]), r[jr]);
      if (found.size === 1) return [...found.values()][0];
      if (found.size > 1) return alt ? ev(alt) : new CellError('#VALUE!', 'LOOKUPVALUE found more than one different value');
      return alt ? ev(alt) : null;
    }
    case 'CONTAINS': {
      if (args.length < 3) return undefined;
      const t = api.table(args[0]);
      const pairs: { j: number; key: string }[] = [];
      for (let i = 1; i + 1 < args.length; i += 2) {
        const c = api.columnOf(args[i]);
        const j = c ? t.find(c.table.id, c.column) : -1;
        if (j < 0) throw new CellError('#VALUE!', 'CONTAINS needs columns of the table it searches');
        pairs.push({ j, key: kOf(ev(args[i + 1])) });
      }
      return t.rows.some(r => pairs.every(p => kOf(r[p.j]) === p.key));
    }
    case 'CONTAINSROW': {
      if (args.length < 2) return undefined;
      const t = api.table(args[0]);
      const want = rowKey(args.slice(1).map(a => ev(a)));
      return t.rows.some(r => rowKey(r) === want);
    }
    case 'FILTERS': {
      const c = args[0] && api.columnOf(args[0]);
      if (!c) return undefined;
      const f = [...api.filters].reverse().find(x => x.field.table === c.table.id && x.field.column?.toLowerCase() === c.column.toLowerCase() && !x.field.dateLevel && x.values);
      const all = api.distinctOf([c], null);
      return f ? all.subset(all.rows.map((_, i) => i).filter(i => f.values!.includes(keyOf(all.rows[i][0], typeof all.rows[i][0] === 'number' ? 'number' : 'text').key) || f.values!.includes(kOf(all.rows[i][0])))) : all;
    }
    case 'CROSSJOIN': {
      if (args.length < 2) return undefined;
      const ts = args.map(a => api.table(a));
      let rows: Value[][] = [[]];
      for (const t of ts) rows = rows.flatMap(r => t.rows.map(x => [...r, ...x]));
      return new DaxTable(rows, ts.flatMap(t => t.cols));
    }
    case 'UNION': {
      if (args.length < 2) return undefined;
      const ts = args.map(a => api.table(a));
      if (ts.some(t => t.w !== ts[0].w)) throw new CellError('#VALUE!', 'UNION needs tables with the same number of columns');
      return new DaxTable(ts.flatMap(t => t.rows), ts[0].cols);
    }
    case 'EXCEPT': case 'INTERSECT': {
      if (args.length < 2) return undefined;
      const a = api.table(args[0]), b = api.table(args[1]);
      if (a.w !== b.w) throw new CellError('#VALUE!', `${name} needs tables with the same number of columns`);
      const inB = new Set(b.rows.map(rowKey));
      const keep = a.rows.map((_, i) => i).filter(i => inB.has(rowKey(a.rows[i])) === (name === 'INTERSECT'));
      return a.subset(keep);
    }
    case 'NATURALINNERJOIN': case 'NATURALLEFTOUTERJOIN':
      return args.length >= 2 ? join(api.table(args[0]), api.table(args[1]), name === 'NATURALLEFTOUTERJOIN') : undefined;
    case 'GENERATE': case 'GENERATEALL': {
      if (args.length < 2) return undefined;
      const t = api.table(args[0]);
      const rows: Value[][] = [];
      let cols: DaxTableT['cols'] | null = null;
      for (let i = 0; i < t.h; i++) {
        // the row of the first table filters the second, as if it were a CALCULATETABLE inside it
        const inner = api.table(args[1], api.rowCtx(t, i, api.transition(api.filters, { t, i })));
        cols ??= inner.cols;
        if (!inner.h && name === 'GENERATEALL') rows.push([...t.rows[i], ...inner.cols.map(() => null)]);
        for (const r of inner.rows) rows.push([...t.rows[i], ...r]);
      }
      if (!cols) cols = t.h ? [] : api.table(args[1], api.ctxFor(api.filters)).cols;
      return new DaxTable(rows.map(r => r.length < t.w + cols!.length ? [...r, ...Array(t.w + cols!.length - r.length).fill(null)] : r), [...t.cols, ...cols]);
    }
    case 'ROW': {
      // DAX ROW("Name", expression, …); Excel's ROW() has at most one argument
      if (args.length < 2 || args.length % 2 || args[0].k !== 'str') return undefined;
      const names: string[] = [], vals: Value[] = [];
      for (let i = 0; i < args.length; i += 2) { names.push(String(ev(args[i]))); vals.push(ev(args[i + 1])); }
      return plainTable(names, [vals]);
    }
    case 'DATATABLE': {
      // DATATABLE("Name", STRING, "Qty", INTEGER, {{"a", 1}, {"b", 2}})
      const data = args[args.length - 1];
      if (!data || data.k !== 'arr') return new CellError('#VALUE!', 'DATATABLE needs names, types and the rows, e.g. DATATABLE("Name", STRING, "Qty", INTEGER, {{"a", 1}, {"b", 2}})');
      const names: string[] = [];
      for (let i = 0; i + 1 < args.length - 1; i += 2) names.push(String(ev(args[i])));
      const rows = data.rows.map(r => r.map(c => ev(c)));
      return plainTable(names, rows.map(r => names.map((_, j) => r[j] ?? null)));
    }
    case 'SAMPLE': {
      // SAMPLE(n, table, orderBy, [ASC|DESC]): n rows spread evenly, first and last included
      if (args.length < 2) return undefined;
      const n = Math.max(0, Math.floor(Number(ev(args[0]))));
      const t = api.table(args[1]);
      const idx = t.rows.map((_, i) => i);
      if (args[2]) { const keys = idx.map(i => ev(args[2], api.rowCtx(t, i))); const desc = word(args[3]) === 'DESC'; idx.sort((a, b) => (desc ? -1 : 1) * cmp(keys[a], keys[b]) || a - b); }
      if (n >= idx.length) return t;
      if (n === 1) return t.subset([idx[0]]);
      return t.subset([...new Set(Array.from({ length: n }, (_, k) => idx[Math.round(k * (idx.length - 1) / (n - 1))]))]);
    }
    case 'ADDMISSINGITEMS': {
      // the summarised table is the first table argument; every group already has a row here
      const t = args.map(a => (a.k === 'call' || a.k === 'name' ? tryTable(api, a) : null)).find(x => !!x);
      return t ?? undefined;
    }
    case 'FIRSTNONBLANKVALUE': case 'LASTNONBLANKVALUE': {
      const c = args[0] && api.columnOf(args[0]);
      if (!c || !args[1]) return new CellError('#VALUE!', `${name} needs a column and an expression, e.g. ${name}(Dates[Date], [Sales])`);
      const vals = api.distinctOf([c], api.filters);
      const order = vals.rows.map((_, i) => i).sort((a, b) => cmp(vals.rows[a][0], vals.rows[b][0]));
      if (name === 'LASTNONBLANKVALUE') order.reverse();
      for (const i of order) {
        const v = ev(args[1], api.ctxFor(api.transition(api.filters, { t: vals, i })));
        if (v !== null && v !== '') return v;
      }
      return null;
    }
  }
  return undefined;
}

/** Rows of a table value as a matrix, for checks and tests. */
export const tableRowsOf = (r: Result): Value[][] => (r instanceof Matrix ? r.rows : [[r as Value]]);
export { truthy };
