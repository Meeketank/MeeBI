// Business measures read from plain English, worked out on any table by what its columns mean.
//
// A question names measures ("profit margin", "average order value", "% late deliveries",
// "average discount on loss-making lines", "sales YoY %", "profit rank within its category"),
// the things to split them by ("by market", "each sub-category", "discount band", "by year",
// "category and sub-category combinations"), and the rows to keep ("for Furniture", "in 2025").
// Each measure is built from a small set of recipes (a total, an average, a ratio of totals, a
// count of different orders, days between two dates, a share of rows that meet a condition, last
// year's value, growth, a running total, a rank), so the same reading works on any file that has
// the parts: nothing here knows any file or any question in advance.
//
// Every measure carries the DAX that makes it in a report, so what Ask answers can be added to a
// report as live visuals that follow slicers, exactly like measures written by hand.

import type { Model } from '../model';
import { framesOf, Frame, type Col } from '../analyst/frame';
import { colRef, tableRef } from '../quickMeasures';
import { serialToParts } from '../values';

export type Fmt = 'money' | 'pct' | 'num' | 'days' | 'count';

export interface Metric {
  key: string;
  /** how a person would name it on a report: "Profit Margin %" */
  label: string;
  fmt: Fmt;
  /** the value over a set of rows */
  calc: (idx: number[]) => number;
  /** a DAX measure body; other measures are referenced by their label in brackets */
  dax: string;
  deps: Metric[];
  /** how it is worked out, in words */
  note?: string;
  /** totals of parts add up to the whole (sums and counts of rows) */
  additive?: boolean;
  /** a bigger value is bad (days, late share, cost share, losses) */
  lowerIsBetter?: boolean;
  /** time: this is the base measure moved a year back, or its growth on the year before */
  time?: 'ly' | 'yoy' | 'yoyChange' | 'running' | 'ytd';
  base?: Metric;
  /** rank of the base measure, optionally inside each value of a parent split */
  rank?: { within?: Dim; asc?: boolean };
  /** share of the base measure in the total, optionally inside each value of a parent split */
  share?: { within?: Dim };
}

export interface Dim {
  key: string;
  label: string;
  keyOf: (i: number) => string;
  /** sort order of the keys (years and bands in their natural order) */
  order?: (a: string, b: string) => number;
  col?: Col;
  date?: { col: Col; level: 'year' | 'quarter' | 'month' };
  band?: { col: Col; cuts: { label: string; hi: number }[]; zero: boolean };
  /** a dimension with a natural order (years, months, bands): growth and thresholds read along it */
  ordered?: boolean;
}

/** What the columns of the table mean, found once per question. */
export interface Ctx {
  model: Model;
  f: Frame;
  /** the table name as DAX writes it */
  T: string;
  tableId: string;
  sales?: Col; profit?: Col; discount?: Col; qty?: Col; shipCost?: Col;
  order?: Col; customer?: Col; product?: Col;
  orderDate?: Col; shipDate?: Col; deliveryDate?: Col; shipMode?: Col; target?: Col;
  /** order ids repeat across customers: an order is an order id with its customer */
  orderPairs: boolean;
  /** a marked date table related to the order date: time measures and years come from it */
  calendar?: Calendar;
  /** the rows still in play after the question's filters */
  rows: number[];
  scope: string[];
  /** stated delivery targets in days, by ship mode value (lower case) */
  targets?: Map<string, number>;
  notes: string[];
}

const nrm = (s: string) => s.toLowerCase().replace(/([a-z])[-_/]([a-z])/g, '$1 $2').replace(/%/g, ' percent ').replace(/&/g, ' and ').replace(/[^a-z0-9. ]+/g, ' ').replace(/\s+/g, ' ').trim();
const esc = (s: string) => s.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');

// ── finding the parts ───────────────────────────────────────────────────

function sheetCol(f: Frame, re: RegExp, kind?: 'num' | 'date' | 'cat'): Col | undefined {
  return f.sheetCols.find(c => re.test(c.name) && (!kind || (kind === 'num' ? c.p.type === 'number' && c.p.role !== 'date' : kind === 'date' ? c.p.role === 'date' : c.p.type !== 'number')));
}

/** The table a question is about and what its columns mean. Null when no table has a number column. */
export function contextOf(model: Model, question = ''): Ctx | null {
  const frames = framesOf(model).filter(f => f.sheetCols.some(c => c.p.type === 'number'));
  if (!frames.length) return null;
  const q = nrm(question);
  // the table whose headings the question names most, else the biggest
  const score = (f: Frame) => f.sheetCols.filter(c => q.includes(nrm(c.name))).length * 1e9 + f.n;
  const f = [...frames].sort((a, b) => score(b) - score(a))[0];
  const real = (id: string) => f.findAll(id).find(c => !c.virtual);
  const dates = f.sheetCols.filter(c => c.p.role === 'date');
  const deliveryDate = dates.find(c => /deliver|arriv|receiv/i.test(c.name));
  const shipDate = dates.find(c => c !== deliveryDate && /ship|dispatch|sent/i.test(c.name));
  const orderDate = dates.find(c => c !== deliveryDate && c !== shipDate && /order|purchase|book|transaction|invoice|sale|date/i.test(c.name)) ?? dates.find(c => c !== deliveryDate && c !== shipDate);
  const keyCol = (id: string) => { const all = f.findAll(id, { kinds: ['key', 'cat'] }).filter(c => !c.virtual); return all.find(c => c.p.role === 'id') ?? all[0]; };
  const order = keyCol('order');
  // a customer is counted by its code when there is one, named by its name
  const customer = f.sheetCols.find(c => /customer|client|buyer/i.test(c.name) && /\bid\b|code|key|no\b|number/i.test(c.name)) ?? keyCol('customer');
  // products are told apart by name: codes can be shared by several products
  const product = f.sheetCols.find(c => /product|item|sku/i.test(c.name) && /name|description|title/i.test(c.name)) ?? keyCol('product');
  const sales = real('sales'), profit = real('profit');
  const ctx: Ctx = {
    model, f, T: tableRef(f.profile.table.name), tableId: f.profile.table.id,
    sales, profit: profit && profit !== sales ? profit : undefined, discount: real('discount'), qty: real('quantity'), shipCost: real('shipCost'),
    order, customer, product, orderDate, shipDate, deliveryDate, shipMode: real('shipMode'),
    target: sheetCol(f, /target|promis|\bsla\b|due\s*days|expected\s*days/i, 'num'),
    orderPairs: false, rows: Array.from({ length: f.n }, (_, i) => i), scope: [], notes: [],
  };
  // the same order id used by different customers (a trap in some teaching files)
  if (order && customer && order !== customer) {
    const o = f.txt(order), c = f.txt(customer);
    const owner = new Map<string, string>();
    let shared = 0, ids = 0;
    for (let i = 0; i < f.n; i++) {
      if (!o[i]) continue;
      const had = owner.get(o[i]);
      if (had === undefined) { owner.set(o[i], c[i]); ids++; } else if (had !== c[i] && had !== '\u0000') { owner.set(o[i], '\u0000'); shared++; }
    }
    ctx.orderPairs = ids > 0 && shared / ids > 0.005;
  }
  return ctx;
}

export const colOf = (c: Ctx, col: Col) => colRef(c.f.profile.table.name, col.name);

// ── recipes ─────────────────────────────────────────────────────────────

function sumIdx(v: Float64Array, idx: number[]): number { let t = 0; for (const i of idx) { const x = v[i]; if (x === x) t += x; } return t; }
function avgIdx(v: Float64Array, idx: number[]): number { let t = 0, n = 0; for (const i of idx) { const x = v[i]; if (x === x) { t += x; n++; } } return n ? t / n : NaN; }
const nice = (name: string) => name.replace(/\s+/g, ' ').trim();
const cap = (s: string) => s.charAt(0).toUpperCase() + s.slice(1);

export function fmtOf(c: Ctx, col: Col): Fmt {
  const k = col.p.kind;
  if (k === 'money' || col === c.sales || col === c.profit || col === c.shipCost) return 'money';
  if (k === 'percent' || k === 'rate' || col === c.discount || ((col.p.max ?? 2) <= 1 && (col.p.min ?? -1) >= 0 && /discount|rate|percent|pct|share|ratio/i.test(col.name))) return 'pct';
  if (k === 'duration') return 'days';
  return 'num';
}

const memo = new WeakMap<Ctx, Map<string, Metric>>();
function make(c: Ctx, key: string, build: () => Metric): Metric {
  let m = memo.get(c);
  if (!m) { m = new Map(); memo.set(c, m); }
  const hit = m.get(key);
  if (hit) return hit;
  const out = build();
  m.set(key, out);
  return out;
}

/** "Total Sales": the column added up. */
export function total(c: Ctx, col: Col): Metric {
  return make(c, `sum:${col.name}`, () => {
    const v = c.f.num(col);
    return { key: `sum:${col.name}`, label: `Total ${nice(col.name)}`, fmt: fmtOf(c, col), calc: idx => sumIdx(v, idx), dax: `SUM ( ${colOf(c, col)} )`, deps: [], additive: true, lowerIsBetter: /cost|days|return|refund|loss/i.test(col.name) };
  });
}

/** "Avg Discount": the column's average over rows. */
export function average(c: Ctx, col: Col): Metric {
  return make(c, `avg:${col.name}`, () => {
    const v = c.f.num(col);
    return { key: `avg:${col.name}`, label: `Avg ${nice(col.name)}`, fmt: fmtOf(c, col), calc: idx => avgIdx(v, idx), dax: `AVERAGE ( ${colOf(c, col)} )`, deps: [], lowerIsBetter: /cost|days|discount|return/i.test(col.name) };
  });
}

export function minMax(c: Ctx, col: Col, which: 'min' | 'max'): Metric {
  return make(c, `${which}:${col.name}`, () => {
    const v = c.f.num(col);
    return { key: `${which}:${col.name}`, label: `${which === 'min' ? 'Lowest' : 'Highest'} ${nice(col.name)}`, fmt: fmtOf(c, col), calc: idx => { let r = which === 'min' ? Infinity : -Infinity; for (const i of idx) if (v[i] === v[i]) r = which === 'min' ? Math.min(r, v[i]) : Math.max(r, v[i]); return isFinite(r) ? r : NaN; }, dax: `${which.toUpperCase()} ( ${colOf(c, col)} )`, deps: [] };
  });
}

/** "Profit Margin %": profit over sales, as a ratio of totals (never an average of row margins). */
export function ratio(c: Ctx, num: Metric, den: Metric, label: string, fmt: Fmt = 'pct', note?: string): Metric {
  return make(c, `ratio:${num.key}/${den.key}`, () => ({
    key: `ratio:${num.key}/${den.key}`, label, fmt, calc: idx => { const d = den.calc(idx); return d ? num.calc(idx) / d : NaN; },
    dax: `DIVIDE ( [${num.label}], [${den.label}] )`, deps: [num, den], note: note ?? `${num.label} divided by ${den.label}`, lowerIsBetter: num.lowerIsBetter,
  }));
}

export interface Calendar { tableId: string; name: string; date: string; headers: string[] }

/** The marked date table (Mark as date table) the order date of the context is related to, if there is one. */
export function calendarOf(c: Ctx): Calendar | undefined {
  const d = c.orderDate;
  if (!d) return undefined;
  const wb = c.model.wb;
  for (const r of wb.relationships) {
    const [fact, factCol, dim, dimCol] = r.fromTable === c.tableId ? [r.fromTable, r.fromColumn, r.toTable, r.toColumn] : [r.toTable, r.toColumn, r.fromTable, r.fromColumn];
    if (fact !== c.tableId || factCol.toLowerCase() !== d.name.toLowerCase() || !r.active) continue;
    const t = wb.tables.find(x => x.id === dim);
    if (!t?.dateTable || t.dateTable.column.toLowerCase() !== dimCol.toLowerCase()) continue;
    return { tableId: t.id, name: t.name, date: dimCol, headers: c.model.dataset(t.id)?.headers ?? [] };
  }
  return undefined;
}

export function margin(c: Ctx): Metric | null {
  if (!c.sales || !c.profit) return null;
  return ratio(c, total(c, c.profit), total(c, c.sales), `${nice(c.profit.name)} Margin %`, 'pct', `total ${c.profit.name} divided by total ${c.sales.name}, a ratio of totals so a big sale weighs more than a small one`);
}

/** Different orders: order ids, or order id with customer when ids are reused across customers. */
export function orderCount(c: Ctx): Metric | null {
  const o = c.order;
  if (!o) return null;
  return make(c, 'orders', () => {
    const ot = c.f.txt(o), ct = c.customer ? c.f.txt(c.customer) : null;
    // a separate customer code makes an order the order id with its customer, as reused ids need; where ids are never reused the count is the same
    const pairs = !!ct && (c.orderPairs || (c.customer !== o && /\bid\b|code|key/i.test(c.customer!.name)));
    return {
      key: 'orders', label: 'Order Count', fmt: 'count', additive: false,
      calc: idx => { const s = new Set<string>(); for (const i of idx) if (ot[i]) s.add(pairs ? ot[i] + '\u0001' + ct![i] : ot[i]); return s.size; },
      dax: pairs ? `COUNTROWS ( SUMMARIZE ( ${c.T}, ${colOf(c, o)}, ${colOf(c, c.customer!)} ) )` : `DISTINCTCOUNT ( ${colOf(c, o)} )`, deps: [],
      note: pairs && !c.orderPairs ? `different ${o.name} and ${c.customer!.name} pairs, so an ${o.name} reused for another customer still counts as its own order` : pairs ? `different ${o.name} and ${c.customer!.name} pairs: the same ${o.name} is used for different customers, so ${o.name} alone undercounts` : `different ${o.name}s`,
    };
  });
}

export function distinctOf(c: Ctx, col: Col, label: string): Metric {
  return make(c, `distinct:${col.name}`, () => {
    const t = c.f.txt(col);
    return { key: `distinct:${col.name}`, label, fmt: 'count', calc: idx => { const s = new Set<string>(); for (const i of idx) if (t[i]) s.add(t[i]); return s.size; }, dax: `DISTINCTCOUNT ( ${colOf(c, col)} )`, deps: [], note: `different ${col.name}s` };
  });
}

export function rowCount(c: Ctx): Metric {
  return make(c, 'rows', () => ({ key: 'rows', label: c.order ? 'Order Lines' : 'Rows', fmt: 'count', calc: idx => idx.length, dax: `COUNTROWS ( ${c.T} )`, deps: [], additive: true, note: 'rows of the table' }));
}

/** Average days from one date to another. */
export function daysBetween(c: Ctx, a: Col, b: Col, label: string): Metric {
  return make(c, `days:${a.name}>${b.name}`, () => {
    const x = c.f.num(a), y = c.f.num(b);
    return {
      key: `days:${a.name}>${b.name}`, label, fmt: 'days', lowerIsBetter: true,
      calc: idx => { let t = 0, n = 0; for (const i of idx) { const d = y[i] - x[i]; if (d === d) { t += d; n++; } } return n ? t / n : NaN; },
      dax: `AVERAGEX ( ${c.T}, DATEDIFF ( ${colOf(c, a)}, ${colOf(c, b)}, DAY ) )`, deps: [], note: `days from ${a.name} to ${b.name}, averaged over rows`,
    };
  });
}

// delivery promises of the usual service classes, used only when the data and the question give none
const USUAL_PROMISE: [RegExp, number][] = [[/same\s*day|instant/i, 1], [/next\s*day|overnight/i, 2], [/first|express|priority|premium/i, 5], [/second|two\s*day/i, 9], [/standard|regular|economy|ground|normal/i, 15]];

/** Days a row was promised in: a target column, a target the question gives, or the usual promise for its ship mode. */
function promiseOf(c: Ctx): { days: (i: number) => number; dax: string; note: string } | null {
  if (c.target) {
    const t = c.f.num(c.target);
    return { days: i => t[i], dax: colOf(c, c.target), note: `late means more days than ${c.target.name}` };
  }
  if (!c.shipMode) return null;
  const mt = c.f.txt(c.shipMode);
  const values = [...new Set(mt.filter(Boolean))];
  const map = new Map<string, number>();
  for (const v of values) {
    const said = c.targets?.get(v.toLowerCase());
    const usual = USUAL_PROMISE.find(([re]) => re.test(v))?.[1];
    if (said !== undefined) map.set(v, said); else if (usual !== undefined) map.set(v, usual);
  }
  if (!map.size) return null;
  const pairs = [...map].sort((a, b) => a[1] - b[1]);
  const fallback = pairs[pairs.length - 1][1];
  const stated = !!c.targets?.size;
  return {
    days: i => map.get(mt[i]) ?? fallback,
    dax: `SWITCH ( ${colOf(c, c.shipMode)}, ${pairs.map(([v, d]) => `"${v.replace(/"/g, '""')}", ${d}`).join(', ')}, ${fallback} )`,
    note: `${stated ? 'the targets given' : 'usual delivery promises (assumed; say "late means more than N days" or give targets to change them)'}: ${pairs.map(([v, d]) => `${v} ${d} day${d === 1 ? '' : 's'}`).join(', ')}`,
  };
}

/** Share of rows delivered after their promise. */
export function lateShare(c: Ctx): Metric | null {
  const from = c.orderDate, to = c.deliveryDate ?? c.shipDate;
  if (!from || !to) return null;
  const pr = promiseOf(c);
  if (!pr) return null;
  return make(c, 'late', () => {
    const x = c.f.num(from), y = c.f.num(to);
    const late = (i: number) => y[i] - x[i] > pr.days(i);
    return {
      key: 'late', label: '% Late Deliveries', fmt: 'pct', lowerIsBetter: true,
      calc: idx => { let k = 0, n = 0; for (const i of idx) if (y[i] === y[i] && x[i] === x[i]) { n++; if (late(i)) k++; } return n ? k / n : NaN; },
      dax: `DIVIDE ( COUNTROWS ( FILTER ( ${c.T}, DATEDIFF ( ${colOf(c, from)}, ${colOf(c, to)}, DAY ) > ${pr.dax} ) ), COUNTROWS ( ${c.T} ) )`,
      deps: [], note: `rows where the days from ${from.name} to ${to.name} are more than promised; ${pr.note}`,
    };
  });
}

// ── row conditions ──────────────────────────────────────────────────────

export interface Cond { key: string; label: string; test: (i: number) => boolean; dax: string[]; words: string }

export function condLoss(c: Ctx): Cond | null {
  if (!c.profit) return null;
  const p = c.f.num(c.profit);
  return { key: 'loss', label: 'loss-making', words: `${c.profit.name} below zero`, test: i => p[i] < 0, dax: [`${colOf(c, c.profit)} < 0`] };
}
export function condProfitable(c: Ctx): Cond | null {
  if (!c.profit) return null;
  const p = c.f.num(c.profit);
  return { key: 'gain', label: 'profitable', words: `${c.profit.name} above zero`, test: i => p[i] > 0, dax: [`${colOf(c, c.profit)} > 0`] };
}
export function condNumber(c: Ctx, col: Col, op: '>' | '>=' | '<' | '<=' | '=' | '<>', v: number, label?: string): Cond {
  const x = c.f.num(col);
  const test = op === '>' ? (i: number) => x[i] > v : op === '>=' ? (i: number) => x[i] >= v : op === '<' ? (i: number) => x[i] < v : op === '<=' ? (i: number) => x[i] <= v : op === '=' ? (i: number) => x[i] === v : (i: number) => x[i] !== v;
  const shown = fmtOf(c, col) === 'pct' ? `${+(v * 100).toFixed(2)}%` : String(v);
  return { key: `${col.name}${op}${v}`, label: label ?? `${col.name} ${op} ${shown}`, words: `${col.name} ${op === '>' ? 'above' : op === '>=' ? 'at least' : op === '<' ? 'below' : op === '<=' ? 'at most' : op === '=' ? 'of' : 'not'} ${shown}`, test, dax: [`${colOf(c, col)} ${op} ${v}`] };
}
export function condLate(c: Ctx, late = true): Cond | null {
  const m = lateShare(c);
  if (!m) return null;
  const from = c.orderDate!, to = (c.deliveryDate ?? c.shipDate)!;
  const pr = promiseOf(c)!;
  const x = c.f.num(from), y = c.f.num(to);
  return { key: late ? 'late' : 'ontime', label: late ? 'late' : 'on-time', words: late ? 'delivered later than promised' : 'delivered on time', test: i => (y[i] - x[i] > pr.days(i)) === late, dax: [`DATEDIFF ( ${colOf(c, from)}, ${colOf(c, to)}, DAY ) ${late ? '>' : '<='} ${pr.dax}`] };
}
export function both(a: Cond, b: Cond): Cond {
  return { key: `${a.key}&${b.key}`, label: `${a.label} ${b.label}`.trim(), words: `${a.words} and ${b.words}`, test: i => a.test(i) && b.test(i), dax: [...a.dax, ...b.dax] };
}

/** The measure over only the rows that meet a condition: "average discount on loss-making lines". */
export function where(c: Ctx, m: Metric, cond: Cond, label?: string): Metric {
  return make(c, `where:${m.key}|${cond.key}`, () => ({
    key: `where:${m.key}|${cond.key}`, label: label ?? `${m.label} (${cond.label})`, fmt: m.fmt, additive: m.additive, lowerIsBetter: m.lowerIsBetter,
    calc: idx => m.calc(idx.filter(cond.test)),
    dax: `CALCULATE ( [${m.label}], ${cond.dax.join(', ')} )`, deps: [m], note: `${m.label} counting only rows with ${cond.words}`,
  }));
}

/** The share of a measure that comes from rows that meet a condition: "loss-making sales %". */
export function shareWhere(c: Ctx, m: Metric, cond: Cond, label?: string): Metric {
  const part = where(c, m, cond);
  return make(c, `sharewhere:${m.key}|${cond.key}`, () => ({
    key: `sharewhere:${m.key}|${cond.key}`, label: label ?? `${cap(cond.label)} ${m.label.replace(/^Total /, '')} %`, fmt: 'pct', lowerIsBetter: cond.key === 'loss' || cond.key === 'late',
    calc: idx => { const all = m.calc(idx); return all ? part.calc(idx) / all : NaN; },
    dax: `DIVIDE ( [${part.label}], [${m.label}] )`, deps: [part, m], note: `${part.label} as a share of ${m.label}`,
  }));
}

/** Customers who ordered more than once, as a share of customers. */
export function repeatShare(c: Ctx): Metric | null {
  const cu = c.customer, or = c.order;
  if (!cu || !or) return null;
  const ct = c.f.txt(cu), ot = c.f.txt(or);
  return make(c, 'repeat', () => ({
    key: 'repeat', label: 'Repeat Customer %', fmt: 'pct',
    calc: idx => { const m = new Map<string, Set<string>>(); for (const i of idx) { if (!ct[i]) continue; let s = m.get(ct[i]); if (!s) m.set(ct[i], s = new Set()); s.add(ot[i]); } let k = 0; for (const s of m.values()) if (s.size > 1) k++; return m.size ? k / m.size : NaN; },
    dax: `VAR CustomerOrders = ADDCOLUMNS ( VALUES ( ${colOf(c, cu)} ), "Orders", CALCULATE ( DISTINCTCOUNT ( ${colOf(c, or)} ) ) ) RETURN DIVIDE ( COUNTROWS ( FILTER ( CustomerOrders, [Orders] > 1 ) ), COUNTROWS ( CustomerOrders ) )`,
    deps: [], note: `customers with more than one different ${or.name}, as a share of all customers`,
  }));
}

/** Profit given up on discounted lines that lost money. */
export function lostToDiscounts(c: Ctx): Metric | null {
  if (!c.profit || !c.discount) return null;
  const p = c.f.num(c.profit), d = c.f.num(c.discount);
  return make(c, 'lostdisc', () => ({
    key: 'lostdisc', label: `${nice(c.profit!.name)} Lost to Discounts`, fmt: 'money', lowerIsBetter: true, additive: true,
    calc: idx => { let t = 0; for (const i of idx) if (d[i] > 0 && p[i] < 0) t -= p[i]; return t; },
    dax: `- CALCULATE ( SUM ( ${colOf(c, c.profit!)} ), ${colOf(c, c.discount!)} > 0, ${colOf(c, c.profit!)} < 0 )`, deps: [],
    note: `the losses on lines that had a discount, added up`,
  }));
}

/** Sales before discount: each line's sales grossed up by its discount. */
export function grossSales(c: Ctx): Metric | null {
  if (!c.sales || !c.discount) return null;
  const s = c.f.num(c.sales), d = c.f.num(c.discount);
  return make(c, 'gross', () => ({
    key: 'gross', label: `Gross ${nice(c.sales!.name)} (before discount)`, fmt: 'money', additive: true,
    calc: idx => { let t = 0; for (const i of idx) if (s[i] === s[i]) t += d[i] < 1 && d[i] === d[i] ? s[i] / (1 - d[i]) : s[i]; return t; },
    dax: `SUMX ( ${c.T}, DIVIDE ( ${colOf(c, c.sales!)}, 1 - ${colOf(c, c.discount!)} ) )`, deps: [], note: `each line's ${c.sales!.name} divided by (1 - ${c.discount!.name})`,
  }));
}

/** Share of the total that the N biggest items of a split make up ("top 10 products share of sales"). */
export function topShare(c: Ctx, m: Metric, dim: Dim, n: number): Metric {
  return make(c, `top${n}:${m.key}|${dim.key}`, () => ({
    key: `top${n}:${m.key}|${dim.key}`, label: `Top ${n} ${dim.label} Share %`, fmt: 'pct',
    calc: idx => {
      const g = new Map<string, number[]>(); for (const i of idx) { const k = dim.keyOf(i); let a = g.get(k); if (!a) g.set(k, a = []); a.push(i); }
      const vals = [...g.values()].map(a => m.calc(a)).sort((a, b) => b - a);
      const all = m.calc(idx); return all ? vals.slice(0, n).reduce((s, x) => s + x, 0) / all : NaN;
    },
    dax: dim.col ? `DIVIDE ( CALCULATE ( [${m.label}], KEEPFILTERS ( TOPN ( ${n}, ALL ( ${colOf(c, dim.col)} ), [${m.label}], DESC ) ) ), [${m.label}] )` : `BLANK ()`,
    deps: [m], note: `the ${n} ${dim.label} values with the most ${m.label}, as a share of all ${m.label}`,
  }));
}

// time: these need a date; the table builder works them out along a year split
export function timeOf(c: Ctx, m: Metric, time: NonNullable<Metric['time']>): Metric | null {
  const d = c.orderDate;
  if (!d) return null;
  // the date table is quoted: Calendar is also the name of a DAX function
  const D = c.calendar ? `'${c.calendar.name.replace(/'/g, "''")}'[${c.calendar.date}]` : colOf(c, d);
  const label = time === 'ly' ? `${m.label.replace(/ %$/, '')} LY${/ %$/.test(m.label) ? ' %' : ''}` : time === 'yoy' ? `${m.label.replace(/^Total /, '').replace(/ %$/, '')} YoY %` : time === 'yoyChange' ? `${m.label.replace(/^Total /, '')} YoY Change` : time === 'running' ? `${m.label.replace(/^Total /, '')} Running Total` : `${m.label.replace(/^Total /, '')} YTD`;
  return make(c, `${time}:${m.key}`, () => {
    const ly = time === 'yoy' || time === 'yoyChange' ? timeOf(c, m, 'ly')! : undefined;
    const dax = time === 'ly' ? `CALCULATE ( [${m.label}], SAMEPERIODLASTYEAR ( ${D} ) )`
      : time === 'yoy' ? `DIVIDE ( [${m.label}] - [${ly!.label}], [${ly!.label}] )`
      : time === 'yoyChange' ? `[${m.label}] - [${ly!.label}]`
      : time === 'running' ? `CALCULATE ( [${m.label}], FILTER ( ALL ( ${D} ), ${D} <= MAX ( ${D} ) ) )`
      : `TOTALYTD ( [${m.label}], ${D} )`;
    return { key: `${time}:${m.key}`, label, fmt: time === 'yoy' ? 'pct' : m.fmt, calc: idx => m.calc(idx), dax, deps: ly ? [m, ly] : [m], time, base: m, lowerIsBetter: m.lowerIsBetter, note: time === 'yoy' ? `${m.label} against the same period a year earlier` : undefined };
  });
}

export function rankOf(c: Ctx, m: Metric, dim: Dim, within?: Dim, asc = false): Metric {
  const name = `${dim.label} ${m.label.replace(/^Total /, '').replace(/ %$/, '')} Rank${within ? ` in ${within.label}` : ''}`;
  return make(c, `rank:${m.key}|${dim.key}|${within?.key ?? ''}|${asc}`, () => ({
    key: `rank:${m.key}|${dim.key}|${within?.key ?? ''}|${asc}`, label: name, fmt: 'count', calc: idx => m.calc(idx), rank: { within, asc }, base: m,
    dax: dim.col ? (within?.col ? `RANKX ( CALCULATETABLE ( VALUES ( ${colOf(c, dim.col)} ), ALLEXCEPT ( ${c.T}, ${colOf(c, within.col)} ) ), [${m.label}]${asc ? ', , ASC' : ''} )` : `RANKX ( ALL ( ${colOf(c, dim.col)} ), [${m.label}]${asc ? ', , ASC' : ''} )`) : `BLANK ()`,
    deps: [m], note: asc ? `1 is the lowest ${m.label}` : `1 is the highest ${m.label}`,
  }));
}

export function shareOf(c: Ctx, m: Metric, dim?: Dim, within?: Dim): Metric {
  const name = `% of ${within ? within.label : 'Total'} ${m.label.replace(/^Total /, '')}`;
  return make(c, `share:${m.key}|${dim?.key ?? ''}|${within?.key ?? ''}`, () => ({
    key: `share:${m.key}|${dim?.key ?? ''}|${within?.key ?? ''}`, label: name, fmt: 'pct', calc: idx => m.calc(idx), share: { within }, base: m,
    dax: within?.col ? `DIVIDE ( [${m.label}], CALCULATE ( [${m.label}], ALLEXCEPT ( ${c.T}, ${colOf(c, within.col)} ) ) )` : dim?.col ? `DIVIDE ( [${m.label}], CALCULATE ( [${m.label}], ALL ( ${colOf(c, dim.col)} ) ) )` : `DIVIDE ( [${m.label}], CALCULATE ( [${m.label}], ALLSELECTED ( ${c.T} ) ) )`,
    deps: [m], note: `${m.label} as a share of ${within ? `its ${within.label}` : 'the total'}`,
  }));
}

// ── splits ──────────────────────────────────────────────────────────────

const naturalCmp = (a: string, b: string) => a.localeCompare(b, undefined, { numeric: true });

export function dimOf(c: Ctx, col: Col): Dim {
  const t = c.f.txt(col);
  return { key: col.name, label: nice(col.name), keyOf: i => t[i] || '(Blank)', col };
}

export function dateDim(c: Ctx, col: Col, level: 'year' | 'quarter' | 'month'): Dim {
  const v = c.f.num(col);
  const keyOf = (i: number) => {
    if (!(v[i] === v[i])) return '(Blank)';
    const p = serialToParts(v[i]);
    return level === 'year' ? String(p.y) : level === 'quarter' ? `${p.y} Q${Math.floor((p.m - 1) / 3) + 1}` : `${p.y}-${String(p.m).padStart(2, '0')}`;
  };
  return { key: `${col.name}|${level}`, label: level === 'year' ? 'Year' : level === 'quarter' ? 'Quarter' : 'Month', keyOf, order: naturalCmp, date: { col, level }, ordered: true };
}

/** Bands of a number column: nice cut points (0, 1-20%, 21-40%, over 40% for a discount). */
export function bandDim(c: Ctx, col: Col, stated?: number[]): Dim {
  const v = c.f.num(col);
  const pct = fmtOf(c, col) === 'pct';
  let lo = Infinity, hi = -Infinity, zeros = 0;
  for (let i = 0; i < c.f.n; i++) { const x = v[i]; if (x === x) { if (x < lo) lo = x; if (x > hi) hi = x; if (x === 0) zeros++; } }
  let cuts = stated?.length ? stated : [];
  if (!cuts.length) {
    if (pct && hi <= 1) cuts = [0.2, 0.4];
    else {
      const sorted = c.rows.map(i => v[i]).filter(x => x === x).sort((a, b) => a - b);
      const q = (p: number) => sorted[Math.floor(p * (sorted.length - 1))] ?? 0;
      const round = (x: number) => { const m = Math.pow(10, Math.max(0, Math.floor(Math.log10(Math.abs(x) || 1)))); return Math.round(x / m) * m; };
      cuts = [...new Set([q(0.25), q(0.5), q(0.75)].map(round))].filter(x => x > lo && x < hi);
    }
  }
  const zero = zeros > c.f.n * 0.05 && lo >= 0;
  const show = (x: number) => (pct ? `${+(x * 100).toFixed(1)}%` : x.toLocaleString('en-US'));
  const step = pct ? 0.01 : 1;
  const labels: { label: string; hi: number }[] = [];
  let prev = zero ? 0 : -Infinity;
  for (const cut of cuts) {
    const from = prev === -Infinity ? null : prev === 0 && zero ? step : prev + step;
    labels.push({ label: from === null ? `Up to ${show(cut)}` : `${show(from).replace(/%$/, '')}-${show(cut)}`, hi: cut });
    prev = cut;
  }
  labels.push({ label: `Over ${show(prev)}`, hi: Infinity });
  const names = [...(zero ? [pct ? 'No discount'.replace('discount', /discount|rebate|markdown/i.test(col.name) ? 'discount' : nice(col.name).toLowerCase()) : 'Zero'] : []), ...labels.map(l => l.label)];
  const keyOf = (i: number) => {
    const x = v[i];
    if (!(x === x)) return '(Blank)';
    if (zero && x === 0) return names[0];
    return labels.find(l => x <= l.hi)!.label;
  };
  return { key: `${col.name}|band`, label: `${nice(col.name)} Band`, keyOf, order: (a, b) => names.indexOf(a) - names.indexOf(b), band: { col, cuts: labels, zero }, ordered: true };
}

/** A calculated column (MeeBI table formula) that makes the bands in the sheet, for slicers and axes. */
export function bandFormula(d: Dim): string {
  const b = d.band!;
  const ref = `[@[${b.col.name}]]`;
  const names = [...(b.zero ? [d.order ? '' : ''] : [])];
  void names;
  let out = `"${b.cuts[b.cuts.length - 1].label}"`;
  for (let k = b.cuts.length - 2; k >= 0; k--) out = `IF(${ref}<=${b.cuts[k].hi},"${b.cuts[k].label}",${out})`;
  if (b.zero) { const first = d.keyOf.length >= 0 ? zeroLabel(d) : 'Zero'; out = `IF(${ref}=0,"${first}",${out})`; }
  return '=' + out;
}
function zeroLabel(d: Dim): string { return /discount|rebate|markdown/i.test(d.band!.col.name) ? 'No discount' : 'Zero'; }

/** Several splits read as one: "Category, Sub-Category". */
export function crossDim(dims: Dim[]): Dim {
  return { key: dims.map(d => d.key).join('×'), label: dims.map(d => d.label).join(', '), keyOf: i => dims.map(d => d.keyOf(i)).join(' · ') };
}

// ── tables ──────────────────────────────────────────────────────────────

export interface Row { key: string; parts: string[]; idx: number[]; values: number[] }

/** Group rows by the splits and work out each measure, with time, rank and share measures done along the splits. */
export function tabulate(c: Ctx, dims: Dim[], metrics: Metric[], rows = c.rows): Row[] {
  const groups = new Map<string, Row>();
  for (const i of rows) {
    const parts = dims.map(d => d.keyOf(i));
    if (parts.includes('(Blank)') && dims.some(d => d.date)) continue;
    const key = parts.join('\u0001');
    let g = groups.get(key);
    if (!g) groups.set(key, g = { key, parts, idx: [], values: [] });
    g.idx.push(i);
  }
  const out = [...groups.values()];
  const yearAt = dims.findIndex(d => d.date?.level === 'year');
  for (const m of metrics) {
    const at = out.map(r => r.values.length);
    void at;
    for (const r of out) r.values.push(m.calc(r.idx));
    const k = metrics.indexOf(m);
    if (m.time && m.time !== 'ytd') {
      const base = m.base!;
      if (yearAt >= 0) {
        const byKey = new Map(out.map(r => [r.parts.join('\u0001'), r]));
        for (const r of out) {
          const prevParts = [...r.parts]; prevParts[yearAt] = String(+r.parts[yearAt] - 1);
          const prev = byKey.get(prevParts.join('\u0001'));
          const ly = prev ? base.calc(prev.idx) : NaN, cur = base.calc(r.idx);
          r.values[k] = m.time === 'ly' ? ly : m.time === 'yoy' ? (ly ? (cur - ly) / Math.abs(ly) : NaN) : m.time === 'yoyChange' ? cur - (ly === ly ? ly : 0) : NaN;
        }
        if (m.time === 'running') {
          const others = (r: Row) => r.parts.filter((_, j) => j !== yearAt).join('\u0001');
          const runs = new Map<string, number>();
          for (const r of [...out].sort((a, b) => +a.parts[yearAt] - +b.parts[yearAt])) { const o = others(r); const t = (runs.get(o) ?? 0) + base.calc(r.idx); runs.set(o, t); r.values[k] = t; }
        }
      } else if (m.time === 'running') {
        let t = 0;
        for (const r of out) { t += base.calc(r.idx); r.values[k] = t; }
      }
    }
    if (m.rank) {
      const w = m.rank.within ? dims.indexOf(m.rank.within) : -1;
      const pools = new Map<string, Row[]>();
      for (const r of out) { const pk = w >= 0 ? r.parts[w] : ''; let a = pools.get(pk); if (!a) pools.set(pk, a = []); a.push(r); }
      for (const pool of pools.values()) {
        const sorted = [...pool].sort((a, b) => (m.rank!.asc ? a.values[k] - b.values[k] : b.values[k] - a.values[k]));
        sorted.forEach((r, j) => { r.values[k] = j + 1; });
      }
    }
    if (m.share) {
      const w = m.share.within ? dims.indexOf(m.share.within) : -1;
      const totals = new Map<string, number>();
      if (w >= 0) {
        const pool = new Map<string, number[]>();
        for (const r of out) { let a = pool.get(r.parts[w]); if (!a) pool.set(r.parts[w], a = []); a.push(...r.idx); }
        for (const [pk, idx] of pool) totals.set(pk, m.base!.calc(idx));
      }
      const all = m.base!.calc(rows);
      for (const r of out) { const t = w >= 0 ? totals.get(r.parts[w])! : all; r.values[k] = t ? m.base!.calc(r.idx) / t : NaN; }
    }
  }
  const ord = dims.map(d => d.order);
  if (dims.length && ord.every(Boolean)) out.sort((a, b) => { for (let j = 0; j < dims.length; j++) { const x = ord[j]!(a.parts[j], b.parts[j]); if (x) return x; } return 0; });
  return out;
}

// ── saying numbers ──────────────────────────────────────────────────────

export function say(fmt: Fmt, x: number): string {
  if (!(x === x) || !isFinite(x)) return 'n/a';
  if (fmt === 'pct') { const p = x * 100; return `${Math.abs(p) >= 10 ? p.toFixed(1) : p.toFixed(Math.abs(p) >= 1 ? 1 : 2)}%`.replace(/\.0%$/, '%'); }
  if (fmt === 'days') return `${x.toFixed(1).replace(/\.0$/, '')} day${Math.abs(x - 1) < 0.05 ? '' : 's'}`;
  if (fmt === 'count') return Math.round(x).toLocaleString('en-US');
  const a = Math.abs(x);
  if (fmt === 'money' && a >= 1e6) return `${(x / 1e6).toFixed(2)}M`;
  if (fmt === 'money' && a >= 1e4) return `${(x / 1e3).toFixed(1)}K`;
  return x.toLocaleString('en-US', { maximumFractionDigits: a >= 100 ? 0 : 2 });
}

export const numberFormatOf = (fmt: Fmt) => (fmt === 'pct' ? '0.0%' : fmt === 'money' ? '#,##0' : fmt === 'days' ? '0.0' : fmt === 'count' ? '#,##0' : '#,##0.00');

export { nrm as normText, esc as escapeRe };
