// Excel function library.
//
// Core functions are implemented here with Excel semantics (serial dates,
// range-vs-argument coercion, criteria strings, dynamic arrays). Anything not
// defined here falls back to formula.js, with values converted on the way in
// and out.

import * as formulajs from '@formulajs/formulajs';
import { CellError, isError, type Value, type Scalar } from '../types';
import {
  toNumber, toText, toBool, compareValues, dateToSerial, serialToParts, todaySerial, nowSerial,
  jsDateToSerial, serialToJsDate, parseDateString, parseInput, valueConfig,
} from '../values';
import { formatValue } from '../format';
import { Matrix, lift, scalar, err, cleanFloat, refToRange, evaluate, intersect, type FnImpl, type Result, type EvalContext } from './evaluator';
import { parse, type Node } from './parser';
import { parseRange, colToLetters } from '../address';
import { registerExtra } from './functions-extra';
import { registerMore } from './functions-more';
import { registerFinance } from './functions-finance';
import { register365 } from './functions-365';
import { registerGoogle } from './functions-google';
import { registerMeebi } from './functions-meebi';


const fns = new Map<string, FnImpl>();
const def = (names: string | string[], impl: FnImpl) => {
  for (const n of Array.isArray(names) ? names : [names]) fns.set(n, impl);
};

/** Eager function: all args evaluated first. */
const eager = (f: (args: Result[], ctx: EvalContext) => Result): FnImpl => (nodes, ev, ctx) => f(nodes.map(n => (n.k === 'empty' ? MISSING : ev(n))), ctx);

/** Scalar function lifted elementwise over array args. `min`/`max` arity is checked. */
const sfn = (min: number, max: number, f: (...v: Value[]) => Value): FnImpl =>
  eager(args => {
    if (args.length < min || args.length > max) return err('#VALUE!', 'Wrong number of arguments');
    return lift(args, (...vals) => {
      try { return f(...vals); } catch (e) { if (e instanceof CellError) return e; throw e; }
    });
  });

// Omitted argument marker (distinct from a blank cell).
export const MISSING: Value = null;
const isMissing = (v: Value | undefined) => v === undefined || v === MISSING;

// ── Helpers ────────────────────────────────────────────────────────────────

function num(v: Value): number {
  const n = toNumber(v);
  if (isError(n)) throw n;
  return n;
}
function txt(v: Value): string {
  const t = toText(v);
  if (isError(t)) throw t;
  return t;
}
function bool(v: Value): boolean {
  const b = toBool(v);
  if (isError(b)) throw b;
  return b;
}
const optNum = (v: Value | undefined, d: number) => (isMissing(v) ? d : num(v as Value));

function asMatrix(r: Result): Matrix {
  return r instanceof Matrix ? r : new Matrix([[r]]);
}

/**
 * Collect numbers for aggregate functions. Values inside ranges/arrays count
 * only if numeric; direct arguments are coerced. Errors propagate.
 */
function numbers(args: Result[], opts: { countBoolsInRange?: boolean; textAsZero?: boolean } = {}): number[] {
  const out: number[] = [];
  for (const a of args) {
    if (a instanceof Matrix) {
      for (const row of a.rows) for (const v of row) {
        if (isError(v)) throw v;
        if (typeof v === 'number') out.push(v);
        else if (opts.countBoolsInRange && typeof v === 'boolean') out.push(v ? 1 : 0);
        else if (opts.textAsZero && typeof v === 'string') out.push(0);
      }
    } else {
      if (a === null) continue;
      if (isError(a)) throw a;
      out.push(num(a));
    }
  }
  return out;
}

function allValues(args: Result[]): Value[] {
  const out: Value[] = [];
  for (const a of args) {
    if (a instanceof Matrix) for (const row of a.rows) for (const v of row) out.push(v);
    else out.push(a);
  }
  return out;
}

const sum = (xs: number[]) => { let s = 0; for (const x of xs) s += x; return cleanFloat(s); };
const mean = (xs: number[]) => (xs.length ? sum(xs) / xs.length : NaN);
function variance(xs: number[], sample: boolean) {
  const n = xs.length;
  if (n < (sample ? 2 : 1)) throw err('#DIV/0!');
  const m = xs.reduce((a, b) => a + b, 0) / n;
  let ss = 0; for (const x of xs) ss += (x - m) ** 2;
  return ss / (sample ? n - 1 : n);
}
function median(xs: number[]) {
  if (!xs.length) throw err('#NUM!');
  const s = [...xs].sort((a, b) => a - b);
  const mid = s.length >> 1;
  return s.length % 2 ? s[mid] : (s[mid - 1] + s[mid]) / 2;
}
function percentile(xs: number[], k: number, exclusive = false) {
  if (!xs.length || k < 0 || k > 1) throw err('#NUM!');
  const s = [...xs].sort((a, b) => a - b);
  const n = s.length;
  let pos: number;
  if (exclusive) { pos = k * (n + 1) - 1; if (pos < 0 || pos > n - 1) throw err('#NUM!'); }
  else pos = k * (n - 1);
  const lo = Math.floor(pos), hi = Math.ceil(pos);
  return s[lo] + (s[hi] - s[lo]) * (pos - lo);
}

function round(x: number, d: number, mode: 'half' | 'up' | 'down') {
  const f = Math.pow(10, d);
  const v = Math.abs(x) * f;
  const eps = 1e-9;
  let r: number;
  if (mode === 'half') r = Math.floor(v + 0.5 + eps);
  else if (mode === 'up') r = Math.ceil(v - eps);
  else r = Math.floor(v + eps);
  return cleanFloat((Math.sign(x) * r) / f);
}

// ── Criteria (COUNTIF, SUMIFS, …) ──────────────────────────────────────────

function wildcardToRegex(p: string): RegExp {
  let re = '';
  for (let i = 0; i < p.length; i++) {
    const ch = p[i];
    if (ch === '~' && i + 1 < p.length) { re += p[++i].replace(/[.*+?^${}()|[\]\\]/g, '\\$&'); continue; }
    if (ch === '*') re += '[\\s\\S]*';
    else if (ch === '?') re += '[\\s\\S]';
    else re += ch.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
  }
  return new RegExp(`^${re}$`, 'i');
}

export function makeCriterion(crit: Value): (v: Value) => boolean {
  if (isError(crit)) return v => isError(v) && v.code === crit.code;
  if (typeof crit === 'number') return v => (typeof v === 'number' ? v === crit : typeof v === 'string' && v.trim() !== '' && Number(v) === crit);
  if (typeof crit === 'boolean') return v => v === crit;
  if (crit === null) return v => v === null || v === '';
  const s = crit;
  const m = /^(<=|>=|<>|<|>|=)?([\s\S]*)$/.exec(s)!;
  const op = m[1] || '=';
  const rhs = m[2];
  if (rhs === '') {
    if (op === '=') return v => v === null || v === '';
    if (op === '<>') return v => !(v === null || v === '');
  }
  const parsed = parseInput(rhs, valueConfig.dateOrder);
  const rhsNum = typeof parsed.value === 'number' ? parsed.value : null;
  const rhsBool = typeof parsed.value === 'boolean' ? parsed.value : null;
  if (rhsNum !== null) {
    const cmp = (v: Value): number | null => {
      if (typeof v === 'number') return v - rhsNum;
      if (typeof v === 'string' && op !== '<>' && op !== '=') return null;
      if (typeof v === 'string') { const p = parseInput(v, valueConfig.dateOrder).value; return typeof p === 'number' ? p - rhsNum : null; }
      return null;
    };
    switch (op) {
      case '=': return v => cmp(v) === 0;
      case '<>': return v => cmp(v) !== 0;
      case '<': return v => { const c = cmp(v); return c !== null && c < 0; };
      case '>': return v => { const c = cmp(v); return c !== null && c > 0; };
      case '<=': return v => { const c = cmp(v); return c !== null && c <= 0; };
      case '>=': return v => { const c = cmp(v); return c !== null && c >= 0; };
    }
  }
  if (rhsBool !== null && (op === '=' || op === '<>')) return v => (v === rhsBool) === (op === '=');
  if (op === '=' || op === '<>') {
    const re = /[*?~]/.test(rhs) ? wildcardToRegex(rhs) : null;
    const low = rhs.toLowerCase();
    const eq = (v: Value) => typeof v === 'string' && (re ? re.test(v) : v.toLowerCase() === low);
    return op === '=' ? eq : v => !eq(v);
  }
  return v => {
    if (typeof v !== 'string') return false;
    const c = compareValues(v, rhs);
    return op === '<' ? c < 0 : op === '>' ? c > 0 : op === '<=' ? c <= 0 : c >= 0;
  };
}

/**
 * Criteria given as an array (=SUMIFS(B:B, A:A, D1#)) give one answer per criterion, spilled
 * like Excel. `at` are the argument positions that hold criteria.
 */
function perCriterion(args: Result[], at: number[], fn: (args: Result[]) => Value): Result {
  let h = 1, w = 1, any = false;
  for (const i of at) { const a = args[i]; if (a instanceof Matrix && (a.h > 1 || a.w > 1)) { any = true; h = Math.max(h, a.h); w = Math.max(w, a.w); } }
  if (!any) return fn(args);
  const rows: Value[][] = [];
  for (let r = 0; r < h; r++) {
    const row: Value[] = [];
    for (let c = 0; c < w; c++) {
      const one = args.map((a, i) => {
        if (!at.includes(i) || !(a instanceof Matrix)) return a;
        const rr = a.h === 1 ? 0 : r, cc = a.w === 1 ? 0 : c;
        return rr < a.h && cc < a.w ? a.rows[rr][cc] : err('#N/A');
      });
      row.push(fn(one));
    }
    rows.push(row);
  }
  return new Matrix(rows);
}
const critAt = (n: number, hasTarget: boolean) => Array.from({ length: Math.floor((n - (hasTarget ? 1 : 0)) / 2) }, (_, k) => (hasTarget ? 2 : 1) + 2 * k);

function ifsAggregate(args: Result[], hasTarget: boolean, reduce: (vals: number[], count: number) => Value): Result {
  return perCriterion(args, critAt(args.length, hasTarget), a => ifsAggregateOne(a, hasTarget, reduce));
}

function ifsAggregateOne(args: Result[], hasTarget: boolean, reduce: (vals: number[], count: number) => Value): Value {
  // hasTarget: first arg is the range to aggregate, followed by (range, criterion) pairs
  const target = hasTarget ? asMatrix(args[0]) : null;
  const pairs = hasTarget ? args.slice(1) : args;
  if (pairs.length % 2 !== 0 || pairs.length === 0) return err('#VALUE!');
  const ranges: Matrix[] = [], tests: ((v: Value) => boolean)[] = [];
  for (let i = 0; i < pairs.length; i += 2) {
    ranges.push(asMatrix(pairs[i]));
    tests.push(makeCriterion(scalar(pairs[i + 1])));
  }
  const h = ranges[0].h, w = ranges[0].w;
  for (const r of ranges) if (r.h !== h || r.w !== w) return err('#VALUE!');
  if (target && (target.h !== h || target.w !== w)) return err('#VALUE!');
  const vals: number[] = [];
  let count = 0;
  for (let r = 0; r < h; r++) for (let c = 0; c < w; c++) {
    let ok = true;
    for (let k = 0; k < ranges.length; k++) if (!tests[k](ranges[k].get(r, c))) { ok = false; break; }
    if (!ok) continue;
    count++;
    if (target) {
      const v = target.get(r, c);
      if (isError(v)) return v;
      if (typeof v === 'number') vals.push(v);
    }
  }
  return reduce(vals, count);
}

// Legacy SUMIF(range, crit, [sum_range]) where sum_range is resized to range
function ifLegacy(args: Result[], reduce: (vals: number[], count: number) => Value): Result {
  return perCriterion(args, [1], a => ifLegacyOne(a, reduce));
}

function ifLegacyOne(args: Result[], reduce: (vals: number[], count: number) => Value): Value {
  const range = asMatrix(args[0]);
  const test = makeCriterion(scalar(args[1]));
  const target = args.length > 2 && args[2] !== MISSING ? asMatrix(args[2]) : range;
  const vals: number[] = [];
  let count = 0;
  for (let r = 0; r < range.h; r++) for (let c = 0; c < range.w; c++) {
    if (!test(range.get(r, c))) continue;
    count++;
    const v = target.get(r, c);
    if (isError(v)) return v;
    if (typeof v === 'number') vals.push(v);
  }
  return reduce(vals, count);
}

// ── Math & statistics ──────────────────────────────────────────────────────

def('SUM', eager(a => sum(numbers(a))));
def('PRODUCT', eager(a => { const xs = numbers(a); return xs.length ? cleanFloat(xs.reduce((p, x) => p * x, 1)) : 0; }));
def(['AVERAGE'], eager(a => { const xs = numbers(a); if (!xs.length) return err('#DIV/0!'); return cleanFloat(mean(xs)); }));
def('AVERAGEA', eager(a => { const xs = numbers(a, { countBoolsInRange: true, textAsZero: true }); if (!xs.length) return err('#DIV/0!'); return cleanFloat(mean(xs)); }));
def('COUNT', eager(a => allValues(a).filter(v => typeof v === 'number').length + a.filter(x => !(x instanceof Matrix) && typeof x === 'string' && typeof toNumber(x) === 'number').length));
def('COUNTA', (nodes, ev) => {
  let n = 0;
  for (const node of nodes) {
    if (node.k === 'empty') { n++; continue; }
    const r = ev(node);
    // text that is empty (a formula's "") counts, as in Excel; only truly empty cells do not
    if (r instanceof Matrix) { for (const v of r.values()) if (v !== null) n++; }
    else if (r !== null) n++;
  }
  return n;
});
def('COUNTBLANK', eager(a => allValues(a).filter(v => v === null || v === '').length));
def('MIN', eager(a => { const xs = numbers(a); return xs.length ? Math.min(...xs) : 0; }));
def('MAX', eager(a => { const xs = numbers(a); return xs.length ? Math.max(...xs) : 0; }));
def('MINA', eager(a => { const xs = numbers(a, { countBoolsInRange: true, textAsZero: true }); return xs.length ? Math.min(...xs) : 0; }));
def('MAXA', eager(a => { const xs = numbers(a, { countBoolsInRange: true, textAsZero: true }); return xs.length ? Math.max(...xs) : 0; }));
def('MEDIAN', eager(a => median(numbers(a))));
def(['MODE', 'MODE.SNGL'], eager(a => {
  // Excel gives the most frequent value that comes first in the data
  const xs = numbers(a); const cnt = new Map<number, number>();
  for (const x of xs) cnt.set(x, (cnt.get(x) || 0) + 1);
  const top = Math.max(1, ...cnt.values());
  const best = top > 1 ? xs.find(x => cnt.get(x) === top) : undefined;
  return best === undefined ? err('#N/A') : best;
}));
def(['STDEV', 'STDEV.S'], eager(a => Math.sqrt(variance(numbers(a), true))));
def(['STDEVP', 'STDEV.P'], eager(a => Math.sqrt(variance(numbers(a), false))));
def(['VAR', 'VAR.S'], eager(a => variance(numbers(a), true)));
def(['VARP', 'VAR.P'], eager(a => variance(numbers(a), false)));
def('LARGE', eager(a => { const xs = numbers([a[0]]).sort((x, y) => y - x); const k = num(scalar(a[1])); if (k < 1 || k > xs.length) return err('#NUM!'); return xs[Math.ceil(k) - 1]; }));
def('SMALL', eager(a => { const xs = numbers([a[0]]).sort((x, y) => x - y); const k = num(scalar(a[1])); if (k < 1 || k > xs.length) return err('#NUM!'); return xs[Math.ceil(k) - 1]; }));
def(['PERCENTILE', 'PERCENTILE.INC'], eager(a => percentile(numbers([a[0]]), num(scalar(a[1])))));
def('PERCENTILE.EXC', eager(a => percentile(numbers([a[0]]), num(scalar(a[1])), true)));
def(['QUARTILE', 'QUARTILE.INC'], eager(a => percentile(numbers([a[0]]), Math.floor(num(scalar(a[1]))) / 4)));
const rankOf = (avg: boolean): FnImpl => (nodes, ev) => {
  const x = num(scalar(ev(nodes[0])));
  const xs = numbers([ev(nodes[1])]);
  const asc = nodes[2] && nodes[2].k !== 'empty' ? bool(scalar(ev(nodes[2]))) : false;
  if (!xs.includes(x)) return err('#N/A');
  const first = 1 + xs.filter(v => (asc ? v < x : v > x)).length;
  // RANK.AVG: ties share the average of the places they take
  return avg ? first + (xs.filter(v => v === x).length - 1) / 2 : first;
};
def(['RANK', 'RANK.EQ'], rankOf(false));
def('RANK.AVG', rankOf(true));
def('SUMPRODUCT', eager(a => {
  const ms = a.map(asMatrix);
  const h = ms[0].h, w = ms[0].w;
  for (const m of ms) if (m.h !== h || m.w !== w) return err('#VALUE!');
  let s = 0;
  for (let r = 0; r < h; r++) for (let c = 0; c < w; c++) {
    let p = 1;
    for (const m of ms) { const v = m.get(r, c); if (isError(v)) return v; p *= typeof v === 'number' ? v : typeof v === 'boolean' && a.length === 1 ? (v ? 1 : 0) : 0; }
    s += p;
  }
  return cleanFloat(s);
}));
def(['WEIGHTEDAVG', 'WEIGHTED.AVERAGE', 'WAVG'], eager(a => {
  if (a.length < 2) return err('#VALUE!');
  const mVal = asMatrix(a[0]);
  const mWt = asMatrix(a[1]);
  const count1 = mVal.h * mVal.w;
  const count2 = mWt.h * mWt.w;
  if (count1 !== count2 && (mVal.h !== mWt.h || mVal.w !== mWt.w)) return err('#VALUE!');

  let totalWeight = 0;
  let weightedSum = 0;
  for (let i = 0; i < count1; i++) {
    const r1 = Math.floor(i / mVal.w), c1 = i % mVal.w;
    const r2 = Math.floor(i / mWt.w), c2 = i % mWt.w;
    const v = mVal.get(r1, c1);
    const w = mWt.get(r2, c2);
    if (isError(v)) return v;
    if (isError(w)) return w;
    if (typeof v === 'number' && typeof w === 'number') {
      weightedSum += v * w;
      totalWeight += w;
    }
  }
  if (totalWeight === 0) return err('#DIV/0!');
  return cleanFloat(weightedSum / totalWeight);
}));
def(['DIVIDE', 'SAFE_DIVIDE', 'SAFEDIV'], eager(args => lift(args, (...a) => {
  const bad = a.find(x => isError(x)); if (bad !== undefined) return bad;
  if (a.length < 2) return err('#VALUE!');
  const num = typeof a[0] === 'number' ? a[0] : Number(a[0]);
  const den = typeof a[1] === 'number' ? a[1] : Number(a[1]);
  const alt = a.length >= 3 ? (typeof a[2] === 'number' ? a[2] : Number(a[2])) : 0;
  if (isNaN(num) || isNaN(den)) return err('#VALUE!');
  if (den === 0 || !isFinite(den)) return isNaN(alt) ? 0 : cleanFloat(alt);
  return cleanFloat(num / den);
})));
def(['PCTCHANGE', 'GROWTH_RATE'], eager(args => lift(args, (...a) => {
  const bad = a.find(x => isError(x)); if (bad !== undefined) return bad;
  if (a.length < 2) return err('#VALUE!');
  const oldVal = typeof a[0] === 'number' ? a[0] : Number(a[0]);
  const newVal = typeof a[1] === 'number' ? a[1] : Number(a[1]);
  if (isNaN(oldVal) || isNaN(newVal)) return err('#VALUE!');
  if (oldVal === 0) return err('#DIV/0!');
  return cleanFloat((newVal - oldVal) / oldVal);
})));
def('CAGR', eager(args => lift(args, (...a) => {
  const bad = a.find(x => isError(x)); if (bad !== undefined) return bad;
  if (a.length < 3) return err('#VALUE!');
  const startVal = typeof a[0] === 'number' ? a[0] : Number(a[0]);
  const endVal = typeof a[1] === 'number' ? a[1] : Number(a[1]);
  const periods = typeof a[2] === 'number' ? a[2] : Number(a[2]);
  if (isNaN(startVal) || isNaN(endVal) || isNaN(periods)) return err('#VALUE!');
  if (startVal <= 0 || endVal < 0 || periods <= 0) return err('#NUM!');
  return cleanFloat(Math.pow(endVal / startVal, 1 / periods) - 1);
})));
def('MARGIN', eager(args => lift(args, (...a) => {
  const bad = a.find(x => isError(x)); if (bad !== undefined) return bad;
  if (a.length < 2) return err('#VALUE!');
  const rev = typeof a[0] === 'number' ? a[0] : Number(a[0]);
  const cost = typeof a[1] === 'number' ? a[1] : Number(a[1]);
  if (isNaN(rev) || isNaN(cost)) return err('#VALUE!');
  if (rev === 0) return err('#DIV/0!');
  return cleanFloat((rev - cost) / rev);
})));
def('MARKUP', eager(args => lift(args, (...a) => {
  const bad = a.find(x => isError(x)); if (bad !== undefined) return bad;
  if (a.length < 2) return err('#VALUE!');
  const rev = typeof a[0] === 'number' ? a[0] : Number(a[0]);
  const cost = typeof a[1] === 'number' ? a[1] : Number(a[1]);
  if (isNaN(rev) || isNaN(cost)) return err('#VALUE!');
  if (cost === 0) return err('#DIV/0!');
  return cleanFloat((rev - cost) / cost);
})));
def('SUMSQ', eager(a => sum(numbers(a).map(x => x * x))));
def('SUMIF', eager(a => ifLegacy(a, v => sum(v))));
def('SUMIFS', eager(a => ifsAggregate(a, true, v => sum(v))));
def('COUNTIF', eager(a => (isError(a[1]) ? a[1] : ifLegacy([a[0], a[1]], (_, c) => c))));
def('COUNTIFS', eager(a => ifsAggregate(a, false, (_, c) => c)));
def('AVERAGEIF', eager(a => ifLegacy(a, v => (v.length ? cleanFloat(mean(v)) : err('#DIV/0!')))));
def('AVERAGEIFS', eager(a => ifsAggregate(a, true, v => (v.length ? cleanFloat(mean(v)) : err('#DIV/0!')))));
def('MAXIFS', eager(a => ifsAggregate(a, true, v => (v.length ? Math.max(...v) : 0))));
def('MINIFS', eager(a => ifsAggregate(a, true, v => (v.length ? Math.min(...v) : 0))));

const SUBTOTAL_CELL = /^=.*\b(SUBTOTAL|AGGREGATE)\s*\(/i;
/** What SUBTOTAL and AGGREGATE leave out of a range they are given. */
interface SkipRules { nested: boolean; hidden: boolean; filtered: boolean; errors: boolean }
/** The value of each argument with the cells to skip blanked out (a blank is ignored by every function used). */
function skipCells(nodes: Node[], ev: (n: Node) => Result, ctx: EvalContext | undefined, rules: SkipRules): Map<Node, Result> {
  const raw = ctx?.info?.raw, hidden = ctx?.info?.rowHidden;
  const out = new Map<Node, Result>();
  for (const n of nodes) {
    const v = ev(n);
    if (!(v instanceof Matrix)) { out.set(n, rules.errors && isError(v) ? null : v); continue; }
    const o = v.origin;
    let hit = false;
    const rows = v.rows.map((row, i) => {
      const r = o ? o.range.r1 + i : -1;
      const h = o && hidden && (rules.hidden || rules.filtered) ? hidden(o.sheet, r) : null;
      const rowGone = !!h && ((rules.hidden && h.manual) || (rules.filtered && h.filtered));
      return row.map((x, j) => {
        if (rowGone) { hit = true; return null; }
        if (rules.errors && isError(x)) { hit = true; return null; }
        if (rules.nested && o && raw) {
          const cell = raw(o.sheet, r, o.range.c1 + j);
          if (typeof cell === 'string' && SUBTOTAL_CELL.test(cell)) { hit = true; return null; }
        }
        return x;
      });
    });
    out.set(n, hit ? new Matrix(rows, o) : v);
  }
  return out;
}
def('SUBTOTAL', (nodes, ev, ctx) => {
  const raw = num(scalar(ev(nodes[0])));
  const code = raw % 100;
  const map: Record<number, string> = { 1: 'AVERAGE', 2: 'COUNT', 3: 'COUNTA', 4: 'MAX', 5: 'MIN', 6: 'PRODUCT', 7: 'STDEV', 8: 'STDEVP', 9: 'SUM', 10: 'VAR', 11: 'VARP' };
  const f = fns.get(map[code]);
  if (!f || raw > 111 || (raw > 11 && raw < 101)) return err('#VALUE!');
  // like Excel: cells that hold a SUBTOTAL themselves are left out (so a grand total over a block of
  // subtotals is not counted twice), rows the filter hides always are, and rows hidden by hand
  // only with the 101-111 codes
  const args = nodes.slice(1);
  const seen = skipCells(args, ev, ctx, { nested: true, filtered: true, hidden: raw > 100, errors: false });
  return f(args, n => seen.get(n) ?? ev(n), ctx);
});
// AGGREGATE(function, options, ref1, ...) and AGGREGATE(function, options, array, k)
const AGGREGATE_FNS: Record<number, string> = {
  1: 'AVERAGE', 2: 'COUNT', 3: 'COUNTA', 4: 'MAX', 5: 'MIN', 6: 'PRODUCT', 7: 'STDEV.S', 8: 'STDEV.P', 9: 'SUM', 10: 'VAR.S', 11: 'VAR.P', 12: 'MEDIAN', 13: 'MODE.SNGL',
  14: 'LARGE', 15: 'SMALL', 16: 'PERCENTILE.INC', 17: 'QUARTILE.INC', 18: 'PERCENTILE.EXC', 19: 'QUARTILE.EXC',
};
def('AGGREGATE', (nodes, ev, ctx) => {
  if (nodes.length < 3) return err('#VALUE!', 'AGGREGATE(function, options, ref1, …)');
  const code = Math.trunc(num(scalar(ev(nodes[0]))));
  const opt = nodes[1].k === 'empty' ? 0 : Math.trunc(num(scalar(ev(nodes[1]))));
  const name = AGGREGATE_FNS[code];
  const f = name ? fns.get(name) : undefined;
  if (!f || opt < 0 || opt > 7) return err('#VALUE!');
  // options: 0-3 skip nested SUBTOTAL/AGGREGATE cells; 1, 3, 5, 7 skip hidden rows; 2, 3, 6, 7 skip errors
  const rules: SkipRules = { nested: opt <= 3, hidden: opt % 2 === 1, filtered: opt % 2 === 1, errors: opt === 2 || opt === 3 || opt === 6 || opt === 7 };
  const withK = code >= 14;
  if (withK && nodes.length !== 4) return err('#VALUE!', 'AGGREGATE(function, options, array, k)');
  const data = withK ? [nodes[2]] : nodes.slice(2);
  const seen = skipCells(data, ev, ctx, rules);
  return f(nodes.slice(2), n => seen.get(n) ?? ev(n), ctx);
});

def('ROUND', sfn(1, 2, (x, d) => round(num(x), isMissing(d) ? 0 : Math.trunc(num(d)), 'half')));
def('ROUNDUP', sfn(1, 2, (x, d) => round(num(x), isMissing(d) ? 0 : Math.trunc(num(d)), 'up')));
def('ROUNDDOWN', sfn(1, 2, (x, d) => round(num(x), isMissing(d) ? 0 : Math.trunc(num(d)), 'down')));
def('MROUND', sfn(2, 2, (x, m) => { const a = num(x), b = num(m); if (b === 0) return 0; if (a * b < 0) return err('#NUM!'); return cleanFloat(Math.round(a / b) * b); }));
def('INT', sfn(1, 1, x => Math.floor(num(x))));
def('TRUNC', sfn(1, 2, (x, d) => round(num(x), isMissing(d) ? 0 : num(d), 'down')));
def('ABS', sfn(1, 1, x => Math.abs(num(x))));
def('SIGN', sfn(1, 1, x => Math.sign(num(x))));
def('MOD', sfn(2, 2, (x, y) => { const a = num(x), b = num(y); if (b === 0) return err('#DIV/0!'); return cleanFloat(a - b * Math.floor(a / b)); }));
def('QUOTIENT', sfn(2, 2, (x, y) => { const b = num(y); if (b === 0) return err('#DIV/0!'); return Math.trunc(num(x) / b); }));
def('POWER', sfn(2, 2, (x, y) => { if (num(x) === 0 && num(y) <= 0) return err(num(y) === 0 ? '#NUM!' : '#DIV/0!'); const r = Math.pow(num(x), num(y)); return isFinite(r) ? cleanFloat(r) : err('#NUM!'); }));
def('SQRT', sfn(1, 1, x => { const a = num(x); return a < 0 ? err('#NUM!') : Math.sqrt(a); }));
def('EXP', sfn(1, 1, x => Math.exp(num(x))));

// SINGLE is how a file writes the @ operator (=_xlfn.SINGLE(A1:A10) is =@A1:A10)
def('SINGLE', (nodes, ev, ctx) => (nodes.length === 1 ? intersect(ev(nodes[0]), ctx) : err('#VALUE!', 'Wrong number of arguments')));

// Trigonometry and hyperbolic functions, native so that TRUE/FALSE and blank cells coerce like Excel
// (formula.js gives #VALUE! for TRUE and #NUM! for a blank cell).
const fin = (r: number) => (Number.isFinite(r) ? r : err('#NUM!'));
const trig: [string, (x: number) => number | CellError][] = [
  ['COS', Math.cos], ['SIN', Math.sin], ['TAN', Math.tan],
  ['ACOS', x => (x < -1 || x > 1 ? err('#NUM!') : Math.acos(x))], ['ASIN', x => (x < -1 || x > 1 ? err('#NUM!') : Math.asin(x))], ['ATAN', Math.atan],
  ['COSH', x => fin(Math.cosh(x))], ['SINH', x => fin(Math.sinh(x))], ['TANH', Math.tanh],
  ['ACOSH', x => (x < 1 ? err('#NUM!') : Math.acosh(x))], ['ASINH', Math.asinh], ['ATANH', x => (x <= -1 || x >= 1 ? err('#NUM!') : Math.atanh(x))],
  ['DEGREES', x => (x * 180) / Math.PI], ['RADIANS', x => (x * Math.PI) / 180],
  ['COT', x => (x === 0 ? err('#DIV/0!') : 1 / Math.tan(x))], ['COTH', x => (x === 0 ? err('#DIV/0!') : 1 / Math.tanh(x))],
  ['SEC', x => 1 / Math.cos(x)], ['SECH', x => 1 / Math.cosh(x)],
  ['CSC', x => (x === 0 ? err('#DIV/0!') : 1 / Math.sin(x))], ['CSCH', x => (x === 0 ? err('#DIV/0!') : 1 / Math.sinh(x))],
  ['ACOT', x => Math.PI / 2 - Math.atan(x)], ['ACOTH', x => (Math.abs(x) <= 1 ? err('#NUM!') : 0.5 * Math.log((x + 1) / (x - 1)))],
];
for (const [name, f] of trig) def(name, sfn(1, 1, x => f(num(x))));
// Excel's argument order is ATAN2(x, y), the opposite of Math.atan2.
def('ATAN2', sfn(2, 2, (x, y) => { const a = num(x), b = num(y); return a === 0 && b === 0 ? err('#DIV/0!') : Math.atan2(b, a); }));

// Deviation and paired-sum statistics. In a range only numbers count; text and TRUE/FALSE there are skipped.
const devs = (xs: number[]) => { const m = mean(xs); return xs.map(x => x - m); };
def('DEVSQ', eager(a => { const xs = numbers(a); return xs.length ? cleanFloat(sum(devs(xs).map(d => d * d))) : err('#NUM!'); }));
def('AVEDEV', eager(a => { const xs = numbers(a); return xs.length ? cleanFloat(sum(devs(xs).map(Math.abs)) / xs.length) : err('#NUM!'); }));
const pairSum = (f: (x: number, y: number) => number) => eager(a => {
  if (a.length !== 2) return err('#VALUE!', 'Wrong number of arguments');
  const x = asMatrix(a[0]), y = asMatrix(a[1]);
  if (x.h * x.w !== y.h * y.w) return err('#N/A');
  const xv = x.rows.flat(), yv = y.rows.flat(); let s = 0, n = 0;
  for (let i = 0; i < xv.length; i++) {
    const p = xv[i], q = yv[i];
    if (isError(p)) return p; if (isError(q)) return q;
    if (typeof p !== 'number' || typeof q !== 'number') continue;
    s += f(p, q); n++;
  }
  return n ? cleanFloat(s) : err('#DIV/0!');
});
def('SUMX2MY2', pairSum((x, y) => x * x - y * y));
def('SUMX2PY2', pairSum((x, y) => x * x + y * y));
def('SUMXMY2', pairSum((x, y) => (x - y) * (x - y)));
def('LN', sfn(1, 1, x => { const a = num(x); return a <= 0 ? err('#NUM!') : Math.log(a); }));
def('LOG10', sfn(1, 1, x => { const a = num(x); return a <= 0 ? err('#NUM!') : Math.log10(a); }));
def('LOG', sfn(1, 2, (x, b) => { const a = num(x), base = optNum(b, 10); return a <= 0 || base <= 0 || base === 1 ? err('#NUM!') : cleanFloat(Math.log(a) / Math.log(base)); }));
def('PI', () => Math.PI);
def('RAND', () => Math.random());
def('RANDBETWEEN', sfn(2, 2, (a, b) => { const lo = Math.ceil(num(a)), hi = Math.floor(num(b)); return lo + Math.floor(Math.random() * (hi - lo + 1)); }));
// Excel's rules for negative numbers: CEILING and FLOOR follow the sign of the significance,
// the .MATH forms take a mode, and the .PRECISE forms always go up or down
const toward = (a: number, b: number, up: boolean) => cleanFloat((up ? Math.ceil(a / b) : Math.floor(a / b)) * b) || 0;
def('CEILING', sfn(1, 2, (x, s) => {
  const a = num(x), b = optNum(s, 1);
  if (b === 0) return 0;
  if (a > 0 && b < 0) return err('#NUM!');
  return a < 0 && b < 0 ? -toward(-a, -b, true) : toward(a, Math.abs(b), true);
}));
def('FLOOR', sfn(1, 2, (x, s) => {
  const a = num(x), b = optNum(s, 1);
  if (b === 0) return a === 0 ? 0 : err('#DIV/0!');
  if (a > 0 && b < 0) return err('#NUM!');
  return a < 0 && b < 0 ? -toward(-a, -b, false) : toward(a, Math.abs(b), false);
}));
def('CEILING.MATH', sfn(1, 3, (x, s, m) => {
  const a = num(x), b = Math.abs(optNum(s, 1)), mode = optNum(m, 0);
  if (b === 0) return 0;
  return a < 0 && mode !== 0 ? -toward(-a, b, true) : toward(a, b, true);
}));
def('FLOOR.MATH', sfn(1, 3, (x, s, m) => {
  const a = num(x), b = Math.abs(optNum(s, 1)), mode = optNum(m, 0);
  if (b === 0) return 0;
  return a < 0 && mode !== 0 ? -toward(-a, b, false) : toward(a, b, false);
}));
def(['CEILING.PRECISE', 'ISO.CEILING'], sfn(1, 2, (x, s) => { const b = Math.abs(optNum(s, 1)); return b === 0 ? 0 : toward(num(x), b, true); }));
def('FLOOR.PRECISE', sfn(1, 2, (x, s) => { const b = Math.abs(optNum(s, 1)); return b === 0 ? 0 : toward(num(x), b, false); }));
def('EVEN', sfn(1, 1, x => { const a = num(x); const c = Math.ceil(Math.abs(a) / 2) * 2; return a < 0 ? -c : c; }));
def('ODD', sfn(1, 1, x => { const a = num(x); let c = Math.ceil(Math.abs(a)); if (c % 2 === 0) c++; return a < 0 ? -c : c; }));
def('FACT', sfn(1, 1, x => { let n = Math.floor(num(x)); if (n < 0) return err('#NUM!'); if (n > 170) return err('#NUM!'); let r = 1; while (n > 1) r *= n--; return r; }));

// ── Logical ───────────────────────────────────────────────────────────────

def('IF', (nodes, ev) => {
  if (nodes.length < 1 || nodes.length > 3) return err('#VALUE!');
  const cond = ev(nodes[0]);
  const pickBranch = (b: boolean) => {
    const n = nodes[b ? 1 : 2];
    if (!n) return b ? true : false;
    if (n.k === 'empty') return 0;
    return ev(n);
  };
  if (cond instanceof Matrix && !(cond.h === 1 && cond.w === 1)) {
    const t = nodes[1] ? ev(nodes[1]) : true;
    const f = nodes[2] ? ev(nodes[2]) : false;
    return lift([cond, t, f], (c, x, y) => { const b = toBool(c); if (isError(b)) return b; return b ? x : y; });
  }
  const c = scalar(cond);
  const b = toBool(c);
  if (isError(b)) return b;
  return pickBranch(b);
});
def('IFS', (nodes, ev) => {
  for (let i = 0; i + 1 < nodes.length; i += 2) {
    const b = toBool(scalar(ev(nodes[i])));
    if (isError(b)) return b;
    if (b) return ev(nodes[i + 1]);
  }
  return err('#N/A');
});
def('IFERROR', (nodes, ev) => {
  const v = ev(nodes[0]);
  if (v instanceof Matrix) { const alt = ev(nodes[1]); return lift([v, alt], (x, y) => (isError(x) ? y : x)); }
  return isError(v) ? ev(nodes[1]) : v;
});
def('IFNA', (nodes, ev) => {
  const v = ev(nodes[0]);
  if (v instanceof Matrix) { const alt = ev(nodes[1]); return lift([v, alt], (x, y) => (isError(x) && x.code === '#N/A' ? y : x)); }
  return isError(v) && v.code === '#N/A' ? ev(nodes[1]) : v;
});
// A text argument typed straight into AND/OR/XOR must read as TRUE or FALSE; text inside a range is skipped.
const logicText = (a: Result[]): CellError | undefined => {
  for (const x of a) if (typeof x === 'string') { const b = toBool(x); if (isError(b)) return b; }
  return undefined;
};
def('AND', eager(a => {
  const bad = logicText(a); if (bad) return bad;
  a = a.map(x => (typeof x === 'string' ? toBool(x) as boolean : x));
  let any = false;
  for (const v of allValues(a)) { if (isError(v)) return v; if (v === null || typeof v === 'string') continue; any = true; if (!bool(v)) return false; }
  return any ? true : err('#VALUE!');
}));
def('OR', eager(a => {
  const bad = logicText(a); if (bad) return bad;
  a = a.map(x => (typeof x === 'string' ? toBool(x) as boolean : x));
  let any = false, res = false;
  for (const v of allValues(a)) { if (isError(v)) return v; if (v === null || typeof v === 'string') continue; any = true; if (bool(v)) res = true; }
  return any ? res : err('#VALUE!');
}));
def('XOR', eager(a => { let c = 0; for (const v of allValues(a)) { if (isError(v)) return v; if (v === null || typeof v === 'string') continue; if (bool(v)) c++; } return c % 2 === 1; }));
def('NOT', sfn(1, 1, v => !bool(v)));
def('TRUE', () => true);
def('FALSE', () => false);
def('SWITCH', (nodes, ev) => {
  const x = scalar(ev(nodes[0]));
  if (isError(x)) return x;
  let i = 1;
  for (; i + 1 < nodes.length; i += 2) {
    const v = scalar(ev(nodes[i]));
    if (compareValues(x as Scalar, v as Scalar) === 0 && typeof x === typeof v) return ev(nodes[i + 1]);
  }
  return i < nodes.length ? ev(nodes[i]) : err('#N/A');
});
def('LET', (nodes, _ev, ctx) => {
  const locals = new Map<string, Result>();
  const scoped: EvalContext = {
    ...ctx,
    range: ctx.range.bind(ctx), struct: ctx.struct.bind(ctx), usedExtent: ctx.usedExtent?.bind(ctx),
    name: (n: string) => locals.get(n.toUpperCase()) ?? ctx.name(n),
  };
  let i = 0;
  for (; i + 1 < nodes.length; i += 2) {
    const nm = nodes[i];
    if (nm.k !== 'name') return err('#VALUE!');
    locals.set(nm.v.toUpperCase(), evaluate(nodes[i + 1], scoped, registry));
  }
  return evaluate(nodes[i], scoped, registry);
});

// ── Information ───────────────────────────────────────────────────────────

def('ISBLANK', sfn(1, 1, v => v === null));
def('ISNUMBER', sfn(1, 1, v => typeof v === 'number'));
def('ISTEXT', sfn(1, 1, v => typeof v === 'string'));
def('ISNONTEXT', sfn(1, 1, v => typeof v !== 'string'));
def('ISLOGICAL', sfn(1, 1, v => typeof v === 'boolean'));
def('ISERROR', (n, ev) => lift([ev(n[0])], v => isError(v)));
def('ISERR', (n, ev) => lift([ev(n[0])], v => isError(v) && v.code !== '#N/A'));
def('ISNA', (n, ev) => lift([ev(n[0])], v => isError(v) && v.code === '#N/A'));
def('ISEVEN', sfn(1, 1, v => Math.floor(Math.abs(num(v))) % 2 === 0));
def('ISODD', sfn(1, 1, v => Math.floor(Math.abs(num(v))) % 2 === 1));
def('ISREF', nodes => nodes[0]?.k === 'ref' || nodes[0]?.k === 'struct');
def('ISFORMULA', () => err('#N/A'));
def('NA', () => err('#N/A'));
def('N', sfn(1, 1, v => (typeof v === 'number' ? v : typeof v === 'boolean' ? (v ? 1 : 0) : 0)));
def('T', sfn(1, 1, v => (typeof v === 'string' ? v : '')));
def('TYPE', (n, ev) => { const r = ev(n[0]); if (r instanceof Matrix && (r.h > 1 || r.w > 1)) return 64; const v = scalar(r); return typeof v === 'number' || v === null ? 1 : typeof v === 'string' ? 2 : typeof v === 'boolean' ? 4 : 16; });
def('ERROR.TYPE', (n, ev) => { const v = scalar(ev(n[0])); if (!isError(v)) return err('#N/A'); return ['#NULL!', '#DIV/0!', '#VALUE!', '#REF!', '#NAME?', '#NUM!', '#N/A'].indexOf(v.code) + 1 || err('#N/A'); });

// ── Text ──────────────────────────────────────────────────────────────────

def('CONCAT', eager(a => { let s = ''; for (const v of allValues(a)) { if (isError(v)) return v; s += txt(v); } return s; }));
// CONCATENATE joins one value per argument: a range argument gives one answer per cell (it spills)
def('CONCATENATE', eager(a => lift(a, (...vals) => { let s = ''; for (const v of vals) { if (isError(v)) return v; s += txt(v); } return s; })));
def('TEXTJOIN', eager(a => {
  const delim = txt(scalar(a[0])); const skip = bool(scalar(a[1]));
  const parts: string[] = [];
  for (const v of allValues(a.slice(2))) { if (isError(v)) return v; const t = txt(v); if (skip && t === '') continue; parts.push(t); }
  return parts.join(delim);
}));
// a negative count is an error in Excel, not an empty text
const textCount = (n: Value) => { if (isMissing(n)) return 1; const k = Math.floor(num(n)); if (k < 0) throw err('#VALUE!'); return k; };
def('LEFT', sfn(1, 2, (s, n) => txt(s).slice(0, textCount(n))));
def('RIGHT', sfn(1, 2, (s, n) => { const t = txt(s); const k = textCount(n); return k === 0 ? '' : t.slice(-k); }));
def('MID', sfn(3, 3, (s, st, n) => { const a = Math.floor(num(st)); const k = Math.floor(num(n)); if (a < 1 || k < 0) return err('#VALUE!'); return txt(s).substr(a - 1, k); }));
def('LEN', sfn(1, 1, s => txt(s).length));
def('LOWER', sfn(1, 1, s => txt(s).toLowerCase()));
def('UPPER', sfn(1, 1, s => txt(s).toUpperCase()));
def('PROPER', sfn(1, 1, s => txt(s).toLowerCase().replace(/(^|[^a-z])([a-z])/g, (_, p, c) => p + c.toUpperCase())));
def('TRIM', sfn(1, 1, s => txt(s).replace(/ +/g, ' ').trim()));
def('CLEAN', sfn(1, 1, s => txt(s).replace(/[\x00-\x1f]/g, '')));
// Excel's cell text limit: a longer result is #VALUE! there, and a giant string freezes the grid here
export const CELL_TEXT_MAX = 32_767;
def('REPT', sfn(2, 2, (s, n) => { const t = txt(s), k = Math.max(0, Math.floor(num(n))); return t.length * k > CELL_TEXT_MAX ? err('#VALUE!') : t.repeat(k); }));
def('EXACT', sfn(2, 2, (a, b) => txt(a) === txt(b)));
def('CHAR', sfn(1, 1, n => { const c = Math.trunc(num(n)); return c < 1 || c > 255 ? err('#VALUE!') : String.fromCharCode(c); }));
def('UNICHAR', sfn(1, 1, n => String.fromCodePoint(num(n))));
def('CODE', sfn(1, 1, s => { const t = txt(s); return t ? t.charCodeAt(0) : err('#VALUE!'); }));
def('UNICODE', sfn(1, 1, s => { const t = txt(s); return t ? t.codePointAt(0)! : err('#VALUE!'); }));
def('SUBSTITUTE', sfn(3, 4, (s, o, n, k) => {
  const t = txt(s), old = txt(o), nw = txt(n);
  if (old === '') return t;
  if (isMissing(k)) return t.split(old).join(nw);
  const which = Math.trunc(num(k)); if (which < 1) return err('#VALUE!'); let idx = -1;
  for (let i = 0; i < which; i++) { idx = t.indexOf(old, idx + 1); if (idx < 0) return t; }
  return t.slice(0, idx) + nw + t.slice(idx + old.length);
}));
def('REPLACE', sfn(4, 4, (s, st, n, nw) => { const t = txt(s); const a = Math.trunc(num(st)) - 1, len = Math.trunc(num(n)); if (a < 0 || len < 0) return err('#VALUE!'); return t.slice(0, a) + txt(nw) + t.slice(a + len); }));
def('FIND', sfn(2, 3, (f, s, st) => { const i = txt(s).indexOf(txt(f), optNum(st, 1) - 1); return i < 0 ? err('#VALUE!') : i + 1; }));
def('SEARCH', sfn(2, 3, (f, s, st) => {
  const hay = txt(s); const start = optNum(st, 1) - 1;
  const re = wildcardToRegex(txt(f));
  const src = re.source.slice(1, -1);
  const m = new RegExp(src, 'i').exec(hay.slice(start));
  return m ? m.index + start + 1 : err('#VALUE!');
}));
def('TEXT', sfn(2, 2, (v, f) => formatValue(typeof v === 'string' && typeof toNumber(v) === 'number' ? (toNumber(v) as number) : v, txt(f), true).text));
def('FORMAT', sfn(2, 2, (v, f) => formatValue(typeof v === 'string' && typeof toNumber(v) === 'number' ? (toNumber(v) as number) : v, txt(f)).text));
def('VALUE', sfn(1, 1, v => { if (typeof v === 'number') return v; const p = parseInput(txt(v), valueConfig.dateOrder).value; return typeof p === 'number' ? p : err('#VALUE!'); }));
def('NUMBERVALUE', sfn(1, 3, (v, d, g) => {
  let s = txt(v); const dec = isMissing(d) ? '.' : txt(d); const grp = isMissing(g) ? ',' : txt(g);
  s = s.split(grp).join('').replace(dec, '.').replace(/\s/g, '');
  let pct = 0; while (s.endsWith('%')) { pct++; s = s.slice(0, -1); }
  const n = Number(s); return isNaN(n) ? err('#VALUE!') : n / Math.pow(100, pct);
}));
def('FIXED', sfn(1, 3, (v, d, nc) => { const dd = optNum(d, 2); const x = round(num(v), dd, 'half'); return new Intl.NumberFormat('en-US', { minimumFractionDigits: Math.max(0, dd), maximumFractionDigits: Math.max(0, dd), useGrouping: isMissing(nc) ? true : !bool(nc) }).format(x); }));
// DOLLAR rounds like ROUND (decimals can be negative) and shows a negative amount in brackets
def('DOLLAR', sfn(1, 2, (v, d) => { const dd = Math.trunc(optNum(d, 2)); const x = round(num(v), dd, 'half'); const t = formatValue(Math.abs(x), `"$"#,##0${dd > 0 ? '.' + '0'.repeat(dd) : ''}`).text; return x < 0 ? `(${t})` : t; }));
// TEXTBEFORE / TEXTAFTER (text, delimiter, [instance], [match_mode], [match_end], [if_not_found]);
// the delimiter can be a list, and a negative instance counts from the end
const textCut = (after: boolean): FnImpl => eager(a => {
  if (a.length < 2 || a.length > 6) return err('#VALUE!', 'Wrong number of arguments');
  const opt = (i: number) => (a[i] === undefined ? null : scalar(a[i]));
  const t = txt(scalar(a[0]));
  const dels = asMatrix(a[1]).flat().map(v => txt(v as Value));
  const k = isMissing(opt(2)) ? 1 : Math.trunc(num(opt(2) as Value));
  const nocase = !isMissing(opt(3)) && num(opt(3) as Value) === 1;
  const matchEnd = !isMissing(opt(4)) && num(opt(4) as Value) !== 0;
  const notFound = a[5] === undefined ? undefined : scalar(a[5]);
  if (k === 0 || Math.abs(k) > t.length + 1 || dels.some(x => x === '')) return dels.some(x => x === '') && k !== 0 ? (k > 0 ? (after ? t : '') : (after ? '' : t)) : err('#VALUE!');
  const hay = nocase ? t.toLowerCase() : t;
  const hits: { at: number; len: number }[] = [];
  for (let i = 0; i < hay.length;) {
    const d = dels.find(x => hay.startsWith(nocase ? x.toLowerCase() : x, i));
    if (d) { hits.push({ at: i, len: d.length }); i += d.length; } else i++;
  }
  if (matchEnd) { if (k > 0) hits.push({ at: t.length, len: 0 }); else hits.unshift({ at: 0, len: 0 }); }
  const h = k > 0 ? hits[k - 1] : hits[hits.length + k];
  if (!h) return notFound === undefined ? err('#N/A') : notFound;
  return after ? t.slice(h.at + h.len) : t.slice(0, h.at);
});
def('TEXTBEFORE', textCut(false));
def('TEXTAFTER', textCut(true));
def('TEXTSPLIT', eager(a => {
  const t = txt(scalar(a[0])); const cd = isMissing(scalar(a[1] ?? null)) ? null : txt(scalar(a[1]));
  const rd = a[2] === undefined || isMissing(scalar(a[2])) ? null : txt(scalar(a[2]));
  const rows = rd ? t.split(rd) : [t];
  const m = rows.map(r => (cd ? r.split(cd) : [r]));
  const w = Math.max(...m.map(r => r.length));
  return new Matrix(m.map(r => Array.from({ length: w }, (_, i) => (i < r.length ? r[i] : err('#N/A')))));
}));

// ── Date & time ──────────────────────────────────────────────────────────

def('DATE', sfn(3, 3, (y, m, d) => { let yy = Math.floor(num(y)); if (yy < 1900) yy += 1900; const s = dateToSerial(yy, Math.floor(num(m)), Math.floor(num(d))); return s < 0 ? err('#NUM!') : s; }));
def('TIME', sfn(3, 3, (h, m, s) => { const t = (num(h) * 3600 + num(m) * 60 + num(s)) / 86400; return t - Math.floor(t); }));
def('TODAY', () => todaySerial());
def('NOW', () => nowSerial());
const dp = (v: Value) => { const n = num(v); if (n < 0) throw err('#NUM!'); return serialToParts(n); };
def('YEAR', sfn(1, 1, v => dp(v).y));
def('MONTH', sfn(1, 1, v => dp(v).m));
def('DAY', sfn(1, 1, v => dp(v).d));
def('HOUR', sfn(1, 1, v => dp(v).H));
def('MINUTE', sfn(1, 1, v => dp(v).M));
def('SECOND', sfn(1, 1, v => dp(v).S));
def('WEEKDAY', sfn(1, 2, (v, t) => {
  const dow = dp(v).dow; const type = optNum(t, 1);
  if (type === 1 || type === 17) return dow + 1;
  if (type === 2 || type === 11) return ((dow + 6) % 7) + 1;
  if (type === 3) return (dow + 6) % 7;
  if (type >= 12 && type <= 16) return ((dow - (type - 10) + 7) % 7) + 1;
  return err('#NUM!');
}));
// ISOWEEKNUM is always the ISO week (WEEKNUM type 21); it used to count weeks from Sunday like WEEKNUM
const weekNum = (v: Value, t: Value | undefined, iso: boolean) => {
  const p = dp(v); const type = iso ? 21 : optNum(t, 1);
  if (type === 21) {
    const d = new Date(Date.UTC(p.y, p.m - 1, p.d)); const day = (d.getUTCDay() + 6) % 7;
    d.setUTCDate(d.getUTCDate() - day + 3); const fy = d.getUTCFullYear();
    const ft = new Date(Date.UTC(fy, 0, 4)); return 1 + Math.round(((d.getTime() - ft.getTime()) / 86400000 - 3 + ((ft.getUTCDay() + 6) % 7)) / 7);
  }
  const jan1 = new Date(Date.UTC(p.y, 0, 1)); const start = type === 2 ? 1 : 0;
  const offset = (jan1.getUTCDay() - start + 7) % 7;
  const doy = Math.floor((Date.UTC(p.y, p.m - 1, p.d) - jan1.getTime()) / 86400000);
  return Math.floor((doy + offset) / 7) + 1;
};
def('WEEKNUM', sfn(1, 2, (v, t) => weekNum(v, t, false)));
def('ISOWEEKNUM', sfn(1, 1, v => weekNum(v, undefined, true)));
def('EDATE', sfn(2, 2, (v, m) => { const p = dp(v); const tm = p.m + Math.trunc(num(m)); const last = serialToParts(dateToSerial(p.y, tm + 1, 0)).d; return dateToSerial(p.y, tm, Math.min(p.d, last)); }));
def('EOMONTH', sfn(2, 2, (v, m) => { const p = dp(v); return dateToSerial(p.y, p.m + Math.trunc(num(m)) + 1, 0); }));
def('DAYS', sfn(2, 2, (e, s) => Math.floor(num(e)) - Math.floor(num(s))));
def('DAYS360', sfn(2, 3, (s, e) => { const a = dp(s), b = dp(e); const d1 = Math.min(a.d, 30); const d2 = b.d === 31 && d1 >= 30 ? 30 : b.d; return (b.y - a.y) * 360 + (b.m - a.m) * 30 + (d2 - d1); }));
def('DATEDIF', sfn(3, 3, (s, e, u) => {
  const a = num(s), b = num(e); if (a > b) return err('#NUM!');
  const pa = serialToParts(a), pb = serialToParts(b); const unit = txt(u).toUpperCase();
  let months = (pb.y - pa.y) * 12 + (pb.m - pa.m); if (pb.d < pa.d) months--;
  switch (unit) {
    case 'D': return Math.floor(b) - Math.floor(a);
    case 'M': return months;
    case 'Y': return Math.floor(months / 12);
    case 'YM': return months % 12;
    case 'MD': { let d = pb.d - pa.d; if (d < 0) d += serialToParts(dateToSerial(pb.y, pb.m, 0)).d; return d; }
    case 'YD': { let x = dateToSerial(pb.y, pa.m, pa.d); if (x > b) x = dateToSerial(pb.y - 1, pa.m, pa.d); return Math.floor(b - x); }
  }
  return err('#NUM!');
}));
def('DATEVALUE', sfn(1, 1, v => { const d = parseDateString(txt(v), valueConfig.dateOrder); return d ? Math.floor(d.serial) : err('#VALUE!'); }));
def('TIMEVALUE', sfn(1, 1, v => { const d = parseDateString(txt(v), valueConfig.dateOrder); return d ? d.serial - Math.floor(d.serial) : err('#VALUE!'); }));

// ── Lookup & reference ───────────────────────────────────────────────────

function lookupIndex(needle: Value, arr: Value[], mode: 0 | 1 | -1 | 2, searchMode = 1): number {
  // mode: 0 exact, 1 exact-or-next-smaller (sorted asc), -1 exact-or-next-larger, 2 wildcard
  if (mode === 0 || mode === 2) {
    const test = mode === 2 && typeof needle === 'string' ? makeCriterion(needle) : null;
    const order = searchMode === -1 ? arr.map((_, i) => arr.length - 1 - i) : arr.map((_, i) => i);
    for (const i of order) {
      const v = arr[i];
      if (test ? test(v) : (v !== null && typeof v === typeof needle && compareValues(v as Scalar, needle as Scalar) === 0) || (typeof needle === 'number' && typeof v === 'string' && Number(v) === needle && v.trim() !== '')) return i;
    }
    return -1;
  }
  if (mode === 1) {
    // approximate: binary search on ascending data (Excel's behaviour)
    let lo = 0, hi = arr.length - 1, ans = -1;
    while (lo <= hi) {
      const mid = (lo + hi) >> 1;
      const v = arr[mid];
      if (v === null) { hi = mid - 1; continue; }
      const c = compareValues(v as Scalar, needle as Scalar);
      if (c <= 0 && typeof v === typeof needle) { ans = mid; lo = mid + 1; } else if (c <= 0) lo = mid + 1; else hi = mid - 1;
    }
    return ans;
  }
  // -1: next larger (linear, like XLOOKUP)
  let best = -1;
  for (let i = 0; i < arr.length; i++) {
    const v = arr[i];
    if (v === null || typeof v !== typeof needle) continue;
    const c = compareValues(v as Scalar, needle as Scalar);
    if (c === 0) return i;
    if (c > 0 && (best < 0 || compareValues(v as Scalar, arr[best] as Scalar) < 0)) best = i;
  }
  return best;
}

function nextSmallerLinear(needle: Value, arr: Value[]): number {
  let best = -1;
  for (let i = 0; i < arr.length; i++) {
    const v = arr[i];
    if (v === null || typeof v !== typeof needle) continue;
    const c = compareValues(v as Scalar, needle as Scalar);
    if (c === 0) return i;
    if (c < 0 && (best < 0 || compareValues(v as Scalar, arr[best] as Scalar) > 0)) best = i;
  }
  return best;
}

def('VLOOKUP', eager(a => {
  const table = asMatrix(a[1]); const col = num(scalar(a[2]));
  const approx = a[3] === undefined || isMissing(scalar(a[3])) ? true : bool(scalar(a[3]));
  if (col < 1 || col > table.w) return err('#REF!', `Column index ${col} is outside the table range (range has ${table.w} column${table.w === 1 ? '' : 's'})`);
  const keys = table.rows.map(r => r[0]);
  return lift([a[0]], needle => {
    if (isError(needle)) return needle;
    const i = approx ? lookupIndex(needle, keys, 1) : lookupIndex(needle, keys, typeof needle === 'string' && /[*?]/.test(needle) ? 2 : 0);
    return i < 0 ? err('#N/A') : table.get(i, col - 1);
  });
}));
def('HLOOKUP', eager(a => {
  const table = asMatrix(a[1]); const row = num(scalar(a[2]));
  const approx = a[3] === undefined || isMissing(scalar(a[3])) ? true : bool(scalar(a[3]));
  if (row < 1 || row > table.h) return err('#REF!', `Row index ${row} is outside the table range (range has ${table.h} row${table.h === 1 ? '' : 's'})`);
  const keys = table.rows[0];
  return lift([a[0]], needle => {
    const i = approx ? lookupIndex(needle, keys, 1) : lookupIndex(needle, keys, typeof needle === 'string' && /[*?]/.test(needle) ? 2 : 0);
    return i < 0 ? err('#N/A') : table.get(row - 1, i);
  });
}));
def('XLOOKUP', eager(a => {
  const look = asMatrix(a[1]); const ret = asMatrix(a[2]);
  const ifNotFound = a[3] === undefined || a[3] === MISSING ? undefined : a[3];
  const matchMode = a[4] === undefined || isMissing(scalar(a[4])) ? 0 : num(scalar(a[4]));
  const searchMode = a[5] === undefined || isMissing(scalar(a[5])) ? 1 : num(scalar(a[5]));
  const vertical = look.w === 1;
  const keys = vertical ? look.rows.map(r => r[0]) : look.rows[0];
  const pick = (i: number): Result => {
    if (vertical) return ret.w === 1 ? ret.get(i, 0) : new Matrix([ret.rows[i]]);
    return ret.h === 1 ? ret.get(0, i) : Matrix.col(ret.rows.map(r => r[i]));
  };
  const find = (needle: Value) => {
    if (matchMode === 2) return lookupIndex(needle, keys, 2, searchMode);
    if (matchMode === -1) return nextSmallerLinear(needle, keys);
    if (matchMode === 1) return lookupIndex(needle, keys, -1);
    return lookupIndex(needle, keys, 0, searchMode);
  };
  const needleR = a[0];
  if (needleR instanceof Matrix && (needleR.h > 1 || needleR.w > 1)) {
    return lift([needleR], n => { const i = find(n); return i < 0 ? (ifNotFound !== undefined ? scalar(ifNotFound) : err('#N/A')) : scalar(pick(i)); });
  }
  const i = find(scalar(needleR));
  if (i < 0) return ifNotFound !== undefined ? ifNotFound : err('#N/A');
  return pick(i);
}));
def('MATCH', eager(a => {
  const arr = asMatrix(a[1]).flat();
  const type = a[2] === undefined || isMissing(scalar(a[2])) ? 1 : num(scalar(a[2]));
  return lift([a[0]], needle => {
    let i: number;
    if (type === 0) i = lookupIndex(needle, arr, typeof needle === 'string' && /[*?]/.test(needle) ? 2 : 0);
    else if (type > 0) i = lookupIndex(needle, arr, 1);
    else {
      // descending order: first value >= needle scanning while values >= needle
      i = -1;
      for (let k = 0; k < arr.length; k++) { const v = arr[k]; if (v !== null && compareValues(v as Scalar, needle as Scalar) >= 0) i = k; else break; }
    }
    return i < 0 ? err('#N/A') : i + 1;
  });
}));
def('XMATCH', eager(a => {
  const arr = asMatrix(a[1]).flat();
  const mm = a[2] === undefined || isMissing(scalar(a[2])) ? 0 : num(scalar(a[2]));
  const sm = a[3] === undefined || isMissing(scalar(a[3])) ? 1 : num(scalar(a[3]));
  return lift([a[0]], needle => {
    const i = mm === 2 ? lookupIndex(needle, arr, 2, sm) : mm === -1 ? nextSmallerLinear(needle, arr) : mm === 1 ? lookupIndex(needle, arr, -1) : lookupIndex(needle, arr, 0, sm);
    return i < 0 ? err('#N/A') : i + 1;
  });
}));
def('INDEX', eager(a => {
  const m = asMatrix(a[0]);
  let r = a[1] === undefined || isMissing(scalar(a[1])) ? 0 : num(scalar(a[1]));
  let c = a[2] === undefined || isMissing(scalar(a[2])) ? 0 : num(scalar(a[2]));
  if (m.h === 1 && a[2] === undefined) { c = r; r = 1; }
  if (r < 0 || c < 0 || r > m.h || c > m.w) return err('#REF!');
  if (r === 0 && c === 0) return m;
  if (r === 0) return Matrix.col(m.rows.map(row => row[c - 1]));
  if (c === 0) return m.w === 1 ? m.get(r - 1, 0) : new Matrix([m.rows[r - 1]]);
  return m.get(r - 1, c - 1);
}));
def('CHOOSE', (nodes, ev) => {
  const idx = ev(nodes[0]);
  if (idx instanceof Matrix && (idx.h > 1 || idx.w > 1)) {
    const opts = nodes.slice(1).map(ev);
    return lift([idx], i => { const k = Math.floor(num(i)); return k < 1 || k > opts.length ? err('#VALUE!') : scalar(opts[k - 1]); });
  }
  const k = Math.floor(num(scalar(idx)));
  if (k < 1 || k >= nodes.length) return err('#VALUE!');
  return ev(nodes[k]);
});
def('ROW', (nodes, ev, ctx) => {
  if (!nodes.length || nodes[0].k === 'empty') return ctx.row + 1;
  const r = ev(nodes[0]);
  if (r instanceof Matrix && r.origin) { const o = r.origin.range; return r.h === 1 ? o.r1 + 1 : Matrix.col(Array.from({ length: r.h }, (_, i) => o.r1 + i + 1)); }
  return err('#VALUE!');
});
def('COLUMN', (nodes, ev, ctx) => {
  if (!nodes.length || nodes[0].k === 'empty') return ctx.col + 1;
  const r = ev(nodes[0]);
  if (r instanceof Matrix && r.origin) { const o = r.origin.range; return r.w === 1 ? o.c1 + 1 : Matrix.row(Array.from({ length: r.w }, (_, i) => o.c1 + i + 1)); }
  return err('#VALUE!');
});
// an error passed in (a list too big to build, say) is the answer, not a 1-by-1 list
def('ROWS', eager(a => (isError(a[0]) ? a[0] : asMatrix(a[0]).h)));
def('COLUMNS', eager(a => (isError(a[0]) ? a[0] : asMatrix(a[0]).w)));
def('TRANSPOSE', eager(a => { const m = asMatrix(a[0]); return new Matrix(Array.from({ length: m.w }, (_, c) => m.rows.map(r => r[c]))); }));
def('INDIRECT', (nodes, ev, ctx) => {
  const ref = txt(scalar(ev(nodes[0])));
  const bang = ref.lastIndexOf('!');
  const sheet = bang >= 0 ? ref.slice(0, bang).replace(/^'|'$/g, '').replace(/''/g, "'") : undefined;
  const rng = parseRange(bang >= 0 ? ref.slice(bang + 1) : ref);
  if (rng) return ctx.range(sheet, rng);
  // a table reference (INDIRECT("Sales[Units]")) or a defined name (INDIRECT(A2) where A2 holds "Fruits"),
  // as dependent dropdowns use
  if (bang < 0 && /^[A-Za-z_\\][\w.]*(\[.*\])?$/.test(ref.trim())) {
    try {
      const node = parse(ref.trim());
      if (node.k === 'struct') return ctx.struct(node.st);
      if (node.k === 'name') { const v = ctx.name(node.v); return v instanceof Matrix && v.origin ? v : err('#REF!'); }
    } catch { /* not a reference */ }
  }
  return err('#REF!');
});
def('OFFSET', (nodes, ev, ctx) => {
  const base = nodes[0];
  if (base.k !== 'ref') return err('#VALUE!');
  const rg = refToRange(base.ref, ctx);
  const dr = num(scalar(ev(nodes[1]))), dc = num(scalar(ev(nodes[2])));
  const h = nodes[3] && nodes[3].k !== 'empty' ? num(scalar(ev(nodes[3]))) : rg.r2 - rg.r1 + 1;
  const w = nodes[4] && nodes[4].k !== 'empty' ? num(scalar(ev(nodes[4]))) : rg.c2 - rg.c1 + 1;
  const r1 = rg.r1 + dr, c1 = rg.c1 + dc;
  if (r1 < 0 || c1 < 0 || h < 1 || w < 1) return err('#REF!');
  return ctx.range(base.ref.sheet, { r1, c1, r2: r1 + h - 1, c2: c1 + w - 1 });
});
def('ADDRESS', sfn(2, 5, (r, c, abs, _a1, sh) => {
  const t = optNum(abs, 1); const col = colToLetters(num(c) - 1); const row = String(num(r));
  const a1 = isMissing(_a1) || bool(_a1);
  const R = `R${t === 3 || t === 4 ? `[${row}]` : row}`, C = `C${t === 2 || t === 4 ? `[${num(c)}]` : num(c)}`;
  const s = !a1 ? R + C : t === 1 ? `$${col}$${row}` : t === 2 ? `${col}$${row}` : t === 3 ? `$${col}${row}` : `${col}${row}`;
  return isMissing(sh) ? s : `${txt(sh)}!${s}`;
}));

// ── Dynamic arrays ───────────────────────────────────────────────────────

def('SEQUENCE', eager(a => {
  const rows = num(scalar(a[0])); const cols = a[1] === undefined || isMissing(scalar(a[1])) ? 1 : num(scalar(a[1]));
  const start = a[2] === undefined || isMissing(scalar(a[2])) ? 1 : num(scalar(a[2]));
  const step = a[3] === undefined || isMissing(scalar(a[3])) ? 1 : num(scalar(a[3]));
  if (rows < 1 || cols < 1 || rows * cols > 1_000_000) return err('#VALUE!');
  return new Matrix(Array.from({ length: rows }, (_, r) => Array.from({ length: cols }, (_, c) => start + (r * cols + c) * step)));
}));
def('UNIQUE', eager(a => {
  const m = asMatrix(a[0]); const byCol = a[1] !== undefined && !isMissing(scalar(a[1])) && bool(scalar(a[1]));
  const once = a[2] !== undefined && !isMissing(scalar(a[2])) && bool(scalar(a[2]));
  const items = byCol ? Array.from({ length: m.w }, (_, c) => m.rows.map(r => r[c])) : m.rows;
  const keyOf = (row: Value[]) => row.map(v => (typeof v === 'string' ? 's:' + v.toLowerCase() : typeof v + ':' + String(v))).join('\u0001');
  const counts = new Map<string, number>(); const first = new Map<string, Value[]>();
  for (const it of items) { const k = keyOf(it); counts.set(k, (counts.get(k) || 0) + 1); if (!first.has(k)) first.set(k, it); }
  const out = [...first.entries()].filter(([k]) => !once || counts.get(k) === 1).map(([, v]) => v);
  if (!out.length) return err('#CALC!');
  return byCol ? new Matrix(Array.from({ length: m.h }, (_, r) => out.map(col => col[r]))) : new Matrix(out);
}));
def('SORT', eager(a => {
  const m = asMatrix(a[0]);
  const idx = a[1] === undefined || isMissing(scalar(a[1])) ? 1 : num(scalar(a[1]));
  const ord = a[2] === undefined || isMissing(scalar(a[2])) ? 1 : num(scalar(a[2]));
  const rows = [...m.rows].sort((x, y) => compareValues(x[idx - 1] as Scalar, y[idx - 1] as Scalar) * (ord < 0 ? -1 : 1));
  return new Matrix(rows);
}));
def('SORTBY', eager(a => {
  const m = asMatrix(a[0]);
  const keys: { k: Value[]; dir: number }[] = [];
  for (let i = 1; i < a.length; i += 2) keys.push({ k: asMatrix(a[i]).flat(), dir: a[i + 1] === undefined || isMissing(scalar(a[i + 1])) ? 1 : num(scalar(a[i + 1])) });
  // a by-array that is one row sorts the columns
  const first = asMatrix(a[1]);
  const byCols = first.h === 1 && first.w > 1 && first.w === m.w;
  if (!byCols && keys.some(k => k.k.length !== m.h)) return err('#VALUE!');
  if (byCols) {
    const cols = Array.from({ length: m.w }, (_, i) => i).sort((x, y) => {
      for (const { k, dir } of keys) { const c = compareValues(k[x] as Scalar, k[y] as Scalar); if (c) return c * (dir < 0 ? -1 : 1); }
      return x - y;
    });
    return new Matrix(m.rows.map(r => cols.map(i => r[i])));
  }
  const order = m.rows.map((_, i) => i).sort((x, y) => {
    for (const { k, dir } of keys) { const c = compareValues(k[x] as Scalar, k[y] as Scalar); if (c) return c * (dir < 0 ? -1 : 1); }
    return x - y;
  });
  return new Matrix(order.map(i => m.rows[i]));
}));
def('FILTER', eager(a => {
  const m = asMatrix(a[0]); const inc = asMatrix(a[1]).flat();
  const rows: Value[][] = [];
  if (inc.length === m.h) m.rows.forEach((r, i) => { const b = toBool(inc[i]); if (!isError(b) && b) rows.push(r); });
  else if (inc.length === m.w) {
    const keep = inc.map(v => { const b = toBool(v); return !isError(b) && b; });
    if (keep.some(Boolean)) return new Matrix(m.rows.map(r => r.filter((_, i) => keep[i])));
  } else return err('#VALUE!');
  if (!rows.length) return a[2] !== undefined && a[2] !== MISSING ? a[2] : err('#CALC!');
  return new Matrix(rows);
}));
def('TAKE', eager(a => {
  const m = asMatrix(a[0]); const r = a[1] === undefined || isMissing(scalar(a[1])) ? m.h : num(scalar(a[1]));
  const c = a[2] === undefined || isMissing(scalar(a[2])) ? m.w : num(scalar(a[2]));
  const rows = r >= 0 ? m.rows.slice(0, r) : m.rows.slice(r);
  return new Matrix(rows.map(row => (c >= 0 ? row.slice(0, c) : row.slice(c))));
}));
def('DROP', eager(a => {
  const m = asMatrix(a[0]); const r = a[1] === undefined || isMissing(scalar(a[1])) ? 0 : num(scalar(a[1]));
  const c = a[2] === undefined || isMissing(scalar(a[2])) ? 0 : num(scalar(a[2]));
  const rows = r >= 0 ? m.rows.slice(r) : m.rows.slice(0, r);
  if (!rows.length) return err('#CALC!');
  return new Matrix(rows.map(row => (c >= 0 ? row.slice(c) : row.slice(0, c))));
}));
def('VSTACK', eager(a => { const ms = a.map(asMatrix); const w = Math.max(...ms.map(m => m.w)); return new Matrix(ms.flatMap(m => m.rows.map(r => Array.from({ length: w }, (_, i) => (i < r.length ? r[i] : err('#N/A')))))); }));
def('HSTACK', eager(a => { const ms = a.map(asMatrix); const h = Math.max(...ms.map(m => m.h)); return new Matrix(Array.from({ length: h }, (_, r) => ms.flatMap(m => (r < m.h ? m.rows[r] : Array(m.w).fill(err('#N/A')))))); }));
def('CHOOSEROWS', eager(a => {
  if (a.length < 2) return err('#VALUE!');
  const m = asMatrix(a[0]);
  const indices: number[] = [];
  for (let i = 1; i < a.length; i++) {
    for (const v of asMatrix(a[i]).flat()) {
      if (isError(v)) return v;
      if (isMissing(v)) continue;
      const n = Math.trunc(num(v));
      if (n === 0 || n > m.h || n < -m.h) return err('#VALUE!');
      indices.push(n > 0 ? n - 1 : m.h + n);
    }
  }
  if (!indices.length) return err('#VALUE!');
  return new Matrix(indices.map(r => m.rows[r]));
}));
def('CHOOSECOLS', eager(a => {
  if (a.length < 2) return err('#VALUE!');
  const m = asMatrix(a[0]);
  const indices: number[] = [];
  for (let i = 1; i < a.length; i++) {
    for (const v of asMatrix(a[i]).flat()) {
      if (isError(v)) return v;
      if (isMissing(v)) continue;
      const n = Math.trunc(num(v));
      if (n === 0 || n > m.w || n < -m.w) return err('#VALUE!');
      indices.push(n > 0 ? n - 1 : m.w + n);
    }
  }
  if (!indices.length) return err('#VALUE!');
  return new Matrix(m.rows.map(row => indices.map(c => row[c])));
}));
def('TOCOL', eager(a => {
  if (a.length < 1) return err('#VALUE!');
  const m = asMatrix(a[0]);
  const ignore = a[1] === undefined || isMissing(scalar(a[1])) ? 0 : Math.trunc(num(scalar(a[1])));
  const byCol = a[2] === undefined || isMissing(scalar(a[2])) ? false : bool(scalar(a[2]));
  const vals: Value[] = [];
  if (byCol) {
    for (let c = 0; c < m.w; c++) {
      for (let r = 0; r < m.h; r++) vals.push(m.rows[r][c]);
    }
  } else {
    for (let r = 0; r < m.h; r++) {
      for (let c = 0; c < m.w; c++) vals.push(m.rows[r][c]);
    }
  }
  const filtered = vals.filter(v => {
    const isBlank = v === null || v === '';
    const isErr = isError(v);
    if (ignore === 1 && isBlank) return false;
    if (ignore === 2 && isErr) return false;
    if (ignore === 3 && (isBlank || isErr)) return false;
    return true;
  });
  if (!filtered.length) return err('#CALC!');
  return new Matrix(filtered.map(v => [v]));
}));
def('TOROW', eager(a => {
  if (a.length < 1) return err('#VALUE!');
  const m = asMatrix(a[0]);
  const ignore = a[1] === undefined || isMissing(scalar(a[1])) ? 0 : Math.trunc(num(scalar(a[1])));
  const byCol = a[2] === undefined || isMissing(scalar(a[2])) ? false : bool(scalar(a[2]));
  const vals: Value[] = [];
  if (byCol) {
    for (let c = 0; c < m.w; c++) {
      for (let r = 0; r < m.h; r++) vals.push(m.rows[r][c]);
    }
  } else {
    for (let r = 0; r < m.h; r++) {
      for (let c = 0; c < m.w; c++) vals.push(m.rows[r][c]);
    }
  }
  const filtered = vals.filter(v => {
    const isBlank = v === null || v === '';
    const isErr = isError(v);
    if (ignore === 1 && isBlank) return false;
    if (ignore === 2 && isErr) return false;
    if (ignore === 3 && (isBlank || isErr)) return false;
    return true;
  });
  if (!filtered.length) return err('#CALC!');
  return new Matrix([filtered]);
}));
def('EXPAND', eager(a => {
  if (a.length < 1) return err('#VALUE!');
  const m = asMatrix(a[0]);
  const targetH = a[1] === undefined || isMissing(scalar(a[1])) ? m.h : Math.trunc(num(scalar(a[1])));
  const targetW = a[2] === undefined || isMissing(scalar(a[2])) ? m.w : Math.trunc(num(scalar(a[2])));
  if (targetH < m.h || targetW < m.w) return err('#VALUE!');
  const pad = a[3] === undefined || isMissing(scalar(a[3])) ? err('#N/A') : scalar(a[3]);
  const rows: Value[][] = [];
  for (let r = 0; r < targetH; r++) {
    const row: Value[] = [];
    for (let c = 0; c < targetW; c++) {
      row.push(r < m.h && c < m.w ? m.rows[r][c] : pad);
    }
    rows.push(row);
  }
  return new Matrix(rows);
}));

def('HYPERLINK', sfn(1, 2, (url, label) => (isMissing(label) ? txt(url) : label)));

// ── Data-model (DAX-style) helpers ──────────────────────────────────────
// In measures these get filter/row context from the model; in cells they
// fall back to plain array semantics.

def('CALCULATE', (nodes, ev, ctx) => (ctx.calculate ? ctx.calculate(nodes, ctx) : ev(nodes[0])));
def(['ALL', 'REMOVEFILTERS', 'VALUES'], (nodes, ev) => (nodes[0] ? ev(nodes[0]) : err('#VALUE!')));
def('RELATED', (nodes, ev) => ev(nodes[0]));
def('COUNTROWS', eager(a => { if (isError(a[0])) return a[0]; const m = asMatrix(a[0]); return m.h; }));
def('DISTINCTCOUNT', eager(a => { const s = new Set<string>(); for (const v of allValues(a)) { if (v === null || v === '') continue; s.add(typeof v === 'string' ? 's' + v.trim().toLowerCase() : typeof v + String(v)); } return s.size; }));
def('DIVIDE', sfn(2, 3, (a, b, alt) => { const x = num(a), y = num(b); if (y === 0) return isMissing(alt) ? null : alt; return cleanFloat(x / y); }));
const xAgg = (reduce: (xs: number[], all: Value[]) => Value): FnImpl => (nodes, ev, ctx) => {
  if (nodes.length < 2) return err('#VALUE!');
  const vals = ctx.iterate ? ctx.iterate(nodes[0], nodes[1], ctx) : asMatrix(ev(nodes[1])).flat();
  for (const v of vals) if (isError(v)) return v;
  return reduce(vals.filter((v): v is number => typeof v === 'number'), vals);
};
def('SUMX', xAgg(xs => sum(xs)));
def('AVERAGEX', xAgg(xs => (xs.length ? cleanFloat(mean(xs)) : err('#DIV/0!'))));
def('MINX', xAgg(xs => (xs.length ? Math.min(...xs) : 0)));
def('MAXX', xAgg(xs => (xs.length ? Math.max(...xs) : 0)));
def('COUNTX', xAgg((_xs, all) => all.filter(v => v !== null && v !== '').length));

/** A year end such as "03-31" or "30/6" given to TOTALYTD, DATESYTD and the year balances. */
const isYearEnd = (n: Node | undefined) => n?.k === 'str' && /^\s*\d{1,2}\s*[-/.]\s*\d{1,2}\s*$/.test(n.v);
/** TOTALYTD(expression, dates, [filter], [year_end]) and the like: CALCULATE with a time-intelligence filter. */
const withTime = (fn: string, yearly = false): FnImpl => (nodes, ev, ctx) => {
  if (!ctx.calculate) return ev(nodes[0]);
  const rest = nodes.slice(2).filter(n => n.k !== 'empty');
  const ye = yearly ? rest.find(isYearEnd) : undefined;
  return ctx.calculate([nodes[0], { k: 'call', name: fn, args: ye ? [nodes[1], ye] : [nodes[1]] }, ...rest.filter(n => n !== ye)], ctx);
};
def('TOTALYTD', withTime('DATESYTD', true));
def('TOTALMTD', withTime('DATESMTD'));
def('TOTALQTD', withTime('DATESQTD'));
def('OPENINGBALANCEMONTH', withTime('OPENINGMONTH'));
def('OPENINGBALANCEQUARTER', withTime('OPENINGQUARTER'));
def('OPENINGBALANCEYEAR', withTime('OPENINGYEAR', true));
def('CLOSINGBALANCEMONTH', withTime('ENDOFMONTH'));
def('CLOSINGBALANCEQUARTER', withTime('ENDOFQUARTER'));
def('CLOSINGBALANCEYEAR', withTime('ENDOFYEAR', true));
const spread = (xs: number[], sample: boolean): Value => {
  const n = xs.length; if (n < (sample ? 2 : 1)) return err('#DIV/0!');
  const m = mean(xs); return cleanFloat(xs.reduce((a, x) => a + (x - m) ** 2, 0) / (sample ? n - 1 : n));
};
const root = (r: Value): Value => (typeof r === 'number' ? cleanFloat(Math.sqrt(r)) : r);
def('VARX.S', xAgg(xs => spread(xs, true)));
def('VARX.P', xAgg(xs => spread(xs, false)));
def('STDEVX.S', xAgg(xs => root(spread(xs, true))));
def('STDEVX.P', xAgg(xs => root(spread(xs, false))));
def('GEOMEANX', xAgg(xs => (xs.length && xs.every(x => x > 0) ? cleanFloat(Math.exp(xs.reduce((a, x) => a + Math.log(x), 0) / xs.length)) : err('#NUM!'))));
const pctX = (exc: boolean): FnImpl => (nodes, ev, ctx) => {
  const k = num(scalar(ev(nodes[2])));
  return xAgg(xs => {
    const s = [...xs].sort((a, b) => a - b), n = s.length;
    if (!n || k < 0 || k > 1) return err('#NUM!');
    const pos = exc ? k * (n + 1) - 1 : k * (n - 1);
    if (pos < 0 || pos > n - 1) return err('#NUM!');
    const lo = Math.floor(pos);
    return cleanFloat(s[lo] + (pos - lo) * ((s[lo + 1] ?? s[lo]) - s[lo]));
  })(nodes.slice(0, 2), ev, ctx);
};
def('PERCENTILEX.INC', pctX(false));
def('PERCENTILEX.EXC', pctX(true));
def('SELECTEDVALUE', eager(a => {
  const vals = new Map<string, Value>();
  for (const v of allValues([a[0]])) if (v !== null && v !== '') vals.set(typeof v === 'string' ? v.toLowerCase() : String(v), v);
  return vals.size === 1 ? [...vals.values()][0] : a[1] === undefined ? null : scalar(a[1]);
}));
def('BLANK', () => null);
def('COALESCE', (nodes, ev) => {
  for (const n of nodes) { const v = scalar(ev(n)); if (v !== null && v !== '') return v; }
  return null;
});
def('PRODUCTX', xAgg(xs => xs.reduce((a, b) => a * b, 1)));
def('MEDIANX', xAgg(xs => { if (!xs.length) return null; const s = [...xs].sort((a, b) => a - b), m = s.length >> 1; return s.length % 2 ? s[m] : (s[m - 1] + s[m]) / 2; }));
def('COUNTAX', xAgg((_xs, all) => all.filter(v => v !== null && v !== '').length));
def('DISTINCTCOUNTNOBLANK', eager(a => { const s = new Set<string>(); for (const v of allValues(a)) { if (v === null || v === '') continue; s.add(typeof v === 'string' ? 's' + v.trim().toLowerCase() : typeof v + String(v)); } return s.size; }));
def('COUNTBLANKX', xAgg((_xs, all) => all.filter(v => v === null || v === '').length));
def('HASONEVALUE', eager(a => { const s = new Set<string>(); for (const v of allValues([a[0]])) if (v !== null && v !== '') s.add(String(v).toLowerCase()); return s.size === 1; }));

// ── formula.js fallback ──────────────────────────────────────────────────

function toJs(r: Result): unknown {
  if (r instanceof Matrix) return r.rows.map(row => row.map(v => (isError(v) ? new Error(v.code) : v)));
  if (isError(r)) return new Error(r.code);
  return r;
}

function fromJs(x: unknown): Result {
  if (x === undefined || x === null) return null;
  if (x instanceof Error) {
    const code = /^#[A-Z0-9/!?]+/.exec(x.message)?.[0] as CellError['code'] | undefined;
    return err(code ?? '#VALUE!', x.message);
  }
  if (x instanceof Date) return jsDateToSerial(x);
  if (typeof x === 'number') return isFinite(x) ? cleanFloat(x) : err('#NUM!');
  if (typeof x === 'string' || typeof x === 'boolean') return x;
  if (Array.isArray(x)) {
    const rows = Array.isArray(x[0]) ? (x as unknown[][]) : [x as unknown[]];
    return new Matrix(rows.map(r => r.map(v => scalar(fromJs(v)))));
  }
  return err('#VALUE!');
}

function lookupFormulaJs(name: string): ((...args: unknown[]) => unknown) | undefined {
  let obj: unknown = formulajs;
  for (const part of name.split('.')) {
    if (obj && (typeof obj === 'object' || typeof obj === 'function') && part in (obj as Record<string, unknown>)) obj = (obj as Record<string, unknown>)[part];
    else return undefined;
  }
  return typeof obj === 'function' ? (obj as (...args: unknown[]) => unknown) : undefined;
}

/** formula.js functions whose arguments are all single numbers: a range argument gives one answer per cell. */
const NUMERIC_JS = new Set(['FV', 'PV', 'PMT', 'NPER', 'RATE', 'IPMT', 'PPMT', 'ISPMT', 'CUMIPMT', 'CUMPRINC', 'EFFECT', 'NOMINAL', 'PDURATION', 'RRI', 'SLN', 'SYD', 'DB', 'DDB', 'VDB', 'COMBIN', 'COMBINA', 'PERMUT', 'PERMUTATIONA', 'FACTDOUBLE', 'GAMMA', 'GAMMALN', 'ERF', 'ERFC', 'BESSELI', 'BESSELJ', 'BESSELK', 'BESSELY']);

/** The formula.js version of a function, with values converted both ways. */
function jsImpl(name: string): FnImpl | undefined {
  const f = lookupFormulaJs(name);
  if (!f) return undefined;
  const numeric = NUMERIC_JS.has(name);
  return eager(args => {
    let res: unknown;
    // Excel turns TRUE/FALSE and number-like text into numbers for these; formula.js gives #VALUE!
    if (numeric) {
      return lift(args, (...vals) => {
        const xs: unknown[] = [];
        for (const v of vals) { if (typeof v === 'boolean' || typeof v === 'string') { const n = toNumber(v); if (isError(n)) return n; xs.push(n); } else xs.push(toJs(v)); }
        try { return scalar(fromJs(f(...xs))); } catch (e) { if (e instanceof RangeError) return err('#NUM!', 'The calculation did not converge'); throw e; }
      });
    }
    try { res = f(...args.map(a => toJs(a))); } catch (e) { if (e instanceof RangeError) return err('#NUM!', 'The calculation did not converge'); throw e; }
    return fromJs(res);
  });
}

registerExtra(def, { eager, num, txt, bool, asMatrix, isMissing, registry: () => registry });
registerMore(def, { eager, num, txt, bool, asMatrix, isMissing, registry: () => registry, fallback: jsImpl, makeCriterion });
registerFinance(def, { eager, num, isMissing });
register365(def, { eager, txt, registry: () => registry });
registerGoogle(def, { eager, txt, bool, num, asMatrix, isMissing, registry: () => registry });
registerMeebi(def, { eager, num, txt, asMatrix, isMissing, makeCriterion });

/** Built-in names a plug-in may not replace. */
const builtIn = new Set<string>();

/**
 * A worksheet function from a plug-in. It gets plain values: a number, text, true/false or null for
 * a single cell, and an array of rows for a range. It returns a value or an array of rows (spills).
 */
/** Goes up each time a plug-in adds or removes a function, so lists of function names can refresh. */
export let functionsVersion = 0;

export function registerPluginFunction(name: string, run: (...args: unknown[]) => unknown): void {
  const n = name.toUpperCase();
  functionsVersion++;
  if (!builtIn.size) for (const k of fns.keys()) builtIn.add(k);
  if (builtIn.has(n) || lookupFormulaJs(n)) throw new Error(`${n} is a built-in function; a plug-in cannot replace it.`);
  fns.set(n, eager(args => {
    const plain = args.map(a => (a instanceof Matrix ? (a.h === 1 && a.w === 1 ? a.get(0, 0) : a.rows.map(r => r.slice())) : a));
    let out: unknown;
    try { out = run(...plain); } catch (e) { return err('#VALUE!', `${n}: ${(e as Error)?.message ?? String(e)}`); }
    const cell = (v: unknown): Value => (v === undefined || v === null ? null : typeof v === 'number' ? (Number.isFinite(v) ? cleanFloat(v) : new CellError('#NUM!')) : typeof v === 'string' || typeof v === 'boolean' ? v : v instanceof Date ? jsDateToSerial(v) : String(v));
    if (Array.isArray(out)) {
      if (!out.length) return err('#CALC!', `${n} returned an empty list`);
      const rows = Array.isArray(out[0]) ? (out as unknown[][]) : (out as unknown[]).map(v => [v]);
      const w = Math.max(...rows.map(r => r.length));
      return new Matrix(rows.map(r => Array.from({ length: w }, (_, j) => cell(r[j]))));
    }
    return cell(out);
  }));
}
export function removePluginFunction(name: string): void {
  const n = name.toUpperCase();
  if (!builtIn.has(n)) { fns.delete(n); functionsVersion++; }
}

export const registry = {
  get(name: string): FnImpl | undefined {
    return fns.get(name) ?? jsImpl(name);
  },
  has(name: string) { return fns.has(name) || !!lookupFormulaJs(name); },
};

/** Names of every function we can evaluate (for autocomplete). */
export function allFunctionNames(): string[] {
  const names = new Set(fns.keys());
  const walk = (obj: Record<string, unknown>, prefix: string) => {
    for (const [k, v] of Object.entries(obj)) {
      if (!/^[A-Z][A-Z0-9_.]*$/.test(k)) continue;
      if (typeof v === 'function') names.add(prefix + k);
      if (v && typeof v === 'object') walk(v as Record<string, unknown>, prefix + k + '.');
      if (typeof v === 'function' && Object.keys(v).length) walk(v as unknown as Record<string, unknown>, prefix + k + '.');
    }
  };
  walk(formulajs as unknown as Record<string, unknown>, '');
  return [...names].sort();
}

export { serialToJsDate };
