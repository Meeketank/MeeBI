// Functions added on top of the core library: LAMBDA and its helpers (MAP,
// REDUCE, SCAN, BYROW, BYCOL, MAKEARRAY, ISOMITTED), array reshaping (TOCOL,
// TOROW, WRAPROWS, WRAPCOLS), RANDARRAY, VALUETOTEXT/ARRAYTOTEXT, workbook
// information (SHEET, SHEETS, CELL, INFO, FORMULATEXT, ISFORMULA, AREAS),
// matrix algebra (MDETERM, MINVERSE), compatibility aliases, VDB, AMORLINC,
// AMORDEGRC and the securities functions (PRICE, YIELD, DURATION, COUP*…).

import { CellError, isError, type Value } from '../types';
import { Matrix, Lambda, isLambda, invokeLambda, scalar, err, evaluate, lift, type FnImpl, type Result, type EvalContext, type FunctionRegistry } from './evaluator';
import type { Node } from './parser';
import { formatValue } from '../format';
import { colToLetters } from '../address';
import { crossRate } from '../currency';

interface Helpers {
  eager: (f: (args: Result[], ctx: EvalContext) => Result) => FnImpl;
  num: (v: Value) => number;
  txt: (v: Value) => string;
  bool: (v: Value) => boolean;
  asMatrix: (r: Result) => Matrix;
  isMissing: (v: Value | undefined) => boolean;
  registry: () => FunctionRegistry;
}

// ── date helpers (serial numbers, 1900 system) ────────────────────────────
export const EPOCH = Date.UTC(1899, 11, 30);
export const toYMD = (s: number) => { const d = new Date(EPOCH + Math.floor(s) * 86400000); return { y: d.getUTCFullYear(), m: d.getUTCMonth() + 1, d: d.getUTCDate() }; };
export const fromYMD = (y: number, m: number, d: number) => (Date.UTC(y, m - 1, d) - EPOCH) / 86400000;
export const daysInMonth = (y: number, m: number) => new Date(Date.UTC(y, m, 0)).getUTCDate();
export const isLeap = (y: number) => (y % 4 === 0 && y % 100 !== 0) || y % 400 === 0;
export const lastOfMonth = (s: number) => { const a = toYMD(s); return a.d === daysInMonth(a.y, a.m); };
/** Add months keeping the day (clamped), or snapping to month end when `eom`. */
export function addMonths(s: number, months: number, eom: boolean): number {
  const a = toYMD(s);
  const t = a.y * 12 + (a.m - 1) + months, y = Math.floor(t / 12), m = (t % 12) + 1;
  const dim = daysInMonth(y, m);
  return fromYMD(y, m, eom ? dim : Math.min(a.d, dim));
}

/** Day count between two dates for a basis (0 US 30/360, 1 actual, 2 actual/360, 3 actual/365, 4 EU 30/360). */
export function dayCount(s1: number, s2: number, basis: number): number {
  if (basis === 0 || basis === 4) {
    const a = toYMD(s1), b = toYMD(s2);
    let d1 = a.d, d2 = b.d;
    if (basis === 0) {
      const febEnd = (x: { y: number; m: number; d: number }) => x.m === 2 && x.d === daysInMonth(x.y, 2);
      if (febEnd(a) && febEnd(b)) d2 = 30;
      if (febEnd(a)) d1 = 30;
      if (d2 === 31 && d1 >= 30) d2 = 30;
      if (d1 === 31) d1 = 30;
    } else { d1 = Math.min(d1, 30); d2 = Math.min(d2, 30); }
    return (b.y - a.y) * 360 + (b.m - a.m) * 30 + (d2 - d1);
  }
  return Math.floor(s2) - Math.floor(s1);
}
export function yearDays(s1: number, s2: number, basis: number): number {
  if (basis === 0 || basis === 2 || basis === 4) return 360;
  if (basis === 3) return 365;
  // actual/actual: average year length over the span
  const a = toYMD(s1), b = toYMD(s2);
  if (a.y === b.y) return isLeap(a.y) ? 366 : 365;
  if (s2 - s1 <= 366 && (b.y - a.y === 1) && (b.m < a.m || (b.m === a.m && b.d <= a.d))) {
    const spansLeap = (isLeap(a.y) && s1 <= fromYMD(a.y, 2, 29)) || (isLeap(b.y) && s2 >= fromYMD(b.y, 2, 29));
    return spansLeap ? 366 : 365;
  }
  let days = 0;
  for (let y = a.y; y <= b.y; y++) days += isLeap(y) ? 366 : 365;
  return days / (b.y - a.y + 1);
}
export const yearFrac = (s1: number, s2: number, basis: number) => dayCount(s1, s2, basis) / yearDays(s1, s2, basis);

// ── coupon schedule ───────────────────────────────────────────────────────
export function couponDates(settle: number, mat: number, freq: number) {
  const step = 12 / freq, eom = lastOfMonth(mat);
  let n = 0, pcd = mat;
  while (pcd > settle) { n++; pcd = addMonths(mat, -step * n, eom); }
  const ncd = addMonths(mat, -step * (n - 1), eom);
  return { pcd, ncd, num: n };
}
export function coupDays(settle: number, mat: number, freq: number, basis: number): number {
  if (basis === 1) { const { pcd, ncd } = couponDates(settle, mat, freq); return ncd - pcd; }
  return (basis === 3 ? 365 : 360) / freq;
}
export function coupDayBs(settle: number, mat: number, freq: number, basis: number): number {
  return dayCount(couponDates(settle, mat, freq).pcd, settle, basis);
}
export function coupDaysNc(settle: number, mat: number, freq: number, basis: number): number {
  if (basis === 0 || basis === 4) return coupDays(settle, mat, freq, basis) - coupDayBs(settle, mat, freq, basis);
  return couponDates(settle, mat, freq).ncd - Math.floor(settle);
}
function bondPrice(settle: number, mat: number, rate: number, yld: number, redemption: number, freq: number, basis: number): number {
  const { num: N } = couponDates(settle, mat, freq);
  const E = coupDays(settle, mat, freq, basis), A = coupDayBs(settle, mat, freq, basis), DSC = E - A;
  const cpn = (100 * rate) / freq;
  if (N === 1) {
    const T1 = cpn + redemption, T2 = (yld / freq) * (DSC / E) + 1, T3 = cpn * (A / E);
    return T1 / T2 - T3;
  }
  let p = redemption / Math.pow(1 + yld / freq, N - 1 + DSC / E);
  for (let k = 1; k <= N; k++) p += cpn / Math.pow(1 + yld / freq, k - 1 + DSC / E);
  return p - cpn * (A / E);
}
function macaulay(settle: number, mat: number, cpnRate: number, yld: number, freq: number, basis: number): number {
  const { num: N } = couponDates(settle, mat, freq);
  const E = coupDays(settle, mat, freq, basis), DSC = coupDaysNc(settle, mat, freq, basis);
  const cpn = (100 * cpnRate) / freq, v = 1 + yld / freq;
  let pv = 0, tw = 0;
  for (let k = 1; k <= N; k++) {
    const t = k - 1 + DSC / E, cf = cpn + (k === N ? 100 : 0), d = cf / Math.pow(v, t);
    pv += d; tw += t * d;
  }
  return tw / pv / freq;
}

// ── depreciation ──────────────────────────────────────────────────────────
function gda(cost: number, salvage: number, life: number, period: number, factor: number): number {
  let rate = factor / life, prior: number;
  if (rate >= 1) { rate = 1; prior = period === 1 ? cost : 0; } else prior = cost * Math.pow(1 - rate, period - 1);
  const next = cost * Math.pow(1 - rate, period);
  return Math.max(0, next < salvage ? prior - salvage : prior - next);
}
function interVdb(cost: number, salvage: number, life: number, life1: number, period: number, factor: number): number {
  let vdb = 0, rest = cost - salvage, sl = 0, switched = false;
  const end = Math.ceil(period);
  for (let i = 1; i <= end; i++) {
    let term: number;
    if (!switched) {
      const d = gda(cost, salvage, life, i, factor);
      sl = rest / (life1 - (i - 1));
      if (sl > d) { term = sl; switched = true; } else { term = d; rest -= d; }
    } else term = sl;
    if (i === end) term *= period + 1 - end;
    vdb += term;
  }
  return vdb;
}
function vdb(cost: number, salvage: number, life: number, start: number, end: number, factor: number, noSwitch: boolean): number {
  const is = Math.floor(start), ie = Math.ceil(end);
  if (noSwitch) {
    let out = 0;
    for (let i = is + 1; i <= ie; i++) {
      let t = gda(cost, salvage, life, i, factor);
      if (i === is + 1) t *= Math.min(end, is + 1) - start;
      else if (i === ie) t *= end + 1 - ie;
      out += t;
    }
    return out;
  }
  let part = 0;
  if (start !== is) {
    const v = cost - interVdb(cost, salvage, life, life, is, factor);
    part += (start - is) * interVdb(v, salvage, life, life - is, 1, factor);
  }
  if (end !== ie) {
    const v = cost - interVdb(cost, salvage, life, life, ie - 1, factor);
    part += (ie - end) * interVdb(v, salvage, life, life - (ie - 1), 1, factor);
  }
  const c2 = cost - interVdb(cost, salvage, life, life, is, factor);
  return interVdb(c2, salvage, life, life - is, ie - is, factor) - part;
}

// ── matrices ──────────────────────────────────────────────────────────────
function numericMatrix(m: Matrix, num: (v: Value) => number): number[][] {
  return m.rows.map(r => r.map(v => { if (typeof v !== 'number') throw new CellError('#VALUE!', 'The matrix must contain only numbers'); return num(v); }));
}
function determinant(a: number[][]): number {
  const n = a.length, m = a.map(r => [...r]);
  let det = 1;
  for (let i = 0; i < n; i++) {
    let p = i;
    for (let r = i + 1; r < n; r++) if (Math.abs(m[r][i]) > Math.abs(m[p][i])) p = r;
    if (Math.abs(m[p][i]) < 1e-15) return 0;
    if (p !== i) { [m[p], m[i]] = [m[i], m[p]]; det = -det; }
    det *= m[i][i];
    for (let r = i + 1; r < n; r++) { const f = m[r][i] / m[i][i]; for (let c = i; c < n; c++) m[r][c] -= f * m[i][c]; }
  }
  return det;
}
function inverse(a: number[][]): number[][] | null {
  const n = a.length, m = a.map((r, i) => [...r, ...Array.from({ length: n }, (_, j) => (i === j ? 1 : 0))]);
  for (let i = 0; i < n; i++) {
    let p = i;
    for (let r = i + 1; r < n; r++) if (Math.abs(m[r][i]) > Math.abs(m[p][i])) p = r;
    if (Math.abs(m[p][i]) < 1e-15) return null;
    [m[p], m[i]] = [m[i], m[p]];
    const d = m[i][i];
    for (let c = 0; c < 2 * n; c++) m[i][c] /= d;
    for (let r = 0; r < n; r++) if (r !== i) { const f = m[r][i]; for (let c = 0; c < 2 * n; c++) m[r][c] -= f * m[i][c]; }
  }
  return m.map(r => r.slice(n).map(x => (Math.abs(x) < 1e-15 ? 0 : x)));
}

export function registerExtra(def: (names: string | string[], impl: FnImpl) => void, h: Helpers) {
  const { eager, num, txt, bool, asMatrix, isMissing } = h;
  const opt = (v: Result | undefined, d: number) => (v === undefined || isMissing(scalar(v)) ? d : num(scalar(v)));
  const needLambda = (x: Result): Lambda => { if (!isLambda(x)) throw new CellError('#VALUE!', 'Expected a LAMBDA'); return x; };
  const call = (fn: Lambda, ...args: Result[]) => invokeLambda(fn, args, h.registry());

  // ── LAMBDA family ──
  def('LAMBDA', (nodes, _ev, ctx) => {
    if (!nodes.length) return err('#VALUE!');
    const params: string[] = [];
    for (const n of nodes.slice(0, -1)) {
      // optional parameters are written in brackets: LAMBDA(a, [b], …)
      if (n.k === 'struct' && !n.st.table && n.st.cols?.length === 1 && !n.st.thisRow) { params.push(n.st.cols[0].toUpperCase()); continue; }
      if (n.k !== 'name') return err('#VALUE!', 'LAMBDA parameters must be names');
      params.push(n.v.toUpperCase());
    }
    return new Lambda(params, nodes[nodes.length - 1], ctx) as unknown as Result;
  });
  def('#INVOKE', (nodes, ev) => {
    const fn = ev(nodes[0]);
    if (!isLambda(fn)) return err('#VALUE!', 'Only a LAMBDA can be called');
    return call(fn, ...nodes.slice(1).map(n => (n.k === 'empty' ? null : ev(n))));
  });
  def('ISOMITTED', (nodes, _ev, ctx) => (nodes[0]?.k === 'name' ? !!ctx.omitted?.(nodes[0].v) : false));
  def('MAP', eager(args => {
    if (args.length < 2) return err('#VALUE!');
    const fn = needLambda(args[args.length - 1]);
    const arrs = args.slice(0, -1).map(asMatrix);
    const hgt = Math.max(...arrs.map(a => a.h)), wid = Math.max(...arrs.map(a => a.w));
    const at = (a: Matrix, r: number, c: number) => a.rows[a.h === 1 ? 0 : r]?.[a.w === 1 ? 0 : c] ?? err('#N/A');
    return new Matrix(Array.from({ length: hgt }, (_, r) => Array.from({ length: wid }, (_, c) => scalar(call(fn, ...arrs.map(a => at(a, r, c)))))));
  }));
  def('REDUCE', eager(args => {
    const fn = needLambda(args[2]);
    let acc: Result = isMissing(scalar(args[0])) && !(args[0] instanceof Matrix) ? 0 : args[0];
    for (const v of asMatrix(args[1]).flat()) acc = call(fn, acc, v);
    return acc;
  }));
  def('SCAN', eager(args => {
    const fn = needLambda(args[2]);
    const m = asMatrix(args[1]);
    let acc: Result = isMissing(scalar(args[0])) && !(args[0] instanceof Matrix) ? 0 : args[0];
    return new Matrix(m.rows.map(r => r.map(v => { acc = call(fn, acc, v); return scalar(acc); })));
  }));
  def('BYROW', eager(args => { const fn = needLambda(args[1]); const m = asMatrix(args[0]); return new Matrix(m.rows.map(r => [scalar(call(fn, new Matrix([r])))])); }));
  def('BYCOL', eager(args => {
    const fn = needLambda(args[1]); const m = asMatrix(args[0]);
    return new Matrix([Array.from({ length: m.w }, (_, c) => scalar(call(fn, new Matrix(m.rows.map(r => [r[c]])))))]);
  }));
  def('MAKEARRAY', eager(args => {
    const rows = num(scalar(args[0])), cols = num(scalar(args[1])), fn = needLambda(args[2]);
    if (rows < 1 || cols < 1 || rows * cols > 1_000_000) return err('#VALUE!');
    return new Matrix(Array.from({ length: Math.floor(rows) }, (_, r) => Array.from({ length: Math.floor(cols) }, (_, c) => scalar(call(fn, r + 1, c + 1)))));
  }));

  // ── reshaping ──
  const keep = (v: Value, ignore: number) => !((ignore & 1) && (v === null || v === '')) && !((ignore & 2) && isError(v));
  const toList = (m: Matrix, byCol: boolean) => (byCol ? Array.from({ length: m.w }, (_, c) => m.rows.map(r => r[c])).flat() : m.flat());
  def('TOCOL', eager(args => { const m = asMatrix(args[0]); const out = toList(m, !!(args[2] !== undefined && bool(scalar(args[2])))).filter(v => keep(v, opt(args[1], 0))); return out.length ? new Matrix(out.map(v => [v])) : err('#CALC!'); }));
  def('TOROW', eager(args => { const m = asMatrix(args[0]); const out = toList(m, !!(args[2] !== undefined && bool(scalar(args[2])))).filter(v => keep(v, opt(args[1], 0))); return out.length ? new Matrix([out]) : err('#CALC!'); }));
  const wrap = (byRows: boolean): FnImpl => eager(args => {
    const list = asMatrix(args[0]).flat(), n = Math.floor(num(scalar(args[1])));
    if (n < 1) return err('#NUM!');
    const pad: Value = args[2] === undefined || isMissing(scalar(args[2])) ? err('#N/A') : scalar(args[2]);
    const groups = Math.ceil(list.length / n);
    const grid = Array.from({ length: groups }, (_, g) => Array.from({ length: n }, (_, i) => (g * n + i < list.length ? list[g * n + i] : pad)));
    return new Matrix(byRows ? grid : Array.from({ length: n }, (_, i) => grid.map(g => g[i])));
  });
  def('WRAPROWS', wrap(true));
  def('WRAPCOLS', wrap(false));
  def('RANDARRAY', eager(args => {
    const rows = opt(args[0], 1), cols = opt(args[1], 1), lo = opt(args[2], 0), hi = opt(args[3], 1);
    const whole = args[4] !== undefined && !isMissing(scalar(args[4])) && bool(scalar(args[4]));
    if (rows < 1 || cols < 1 || hi < lo) return err('#VALUE!');
    return new Matrix(Array.from({ length: Math.floor(rows) }, () => Array.from({ length: Math.floor(cols) }, () => (whole ? Math.floor(lo + Math.random() * (hi - lo + 1)) : lo + Math.random() * (hi - lo)))));
  }));
  const valText = (v: Value, strict: boolean) => (isError(v) ? v.code : typeof v === 'string' ? (strict ? `"${v.replace(/"/g, '""')}"` : v) : typeof v === 'boolean' ? (v ? 'TRUE' : 'FALSE') : v === null ? '' : formatValue(v).text);
  def('VALUETOTEXT', eager(args => { const strict = opt(args[1], 0) === 1; return new Matrix(asMatrix(args[0]).rows.map(r => r.map(v => valText(v, strict)))); }));
  def('ARRAYTOTEXT', eager(args => {
    const m = asMatrix(args[0]);
    if (opt(args[1], 0) === 1) return `{${m.rows.map(r => r.map(v => valText(v, true)).join(',')).join(';')}}`;
    return m.flat().map(v => valText(v, false)).join(', ');
  }));

  // ── workbook information ──
  const refOf = (n: Node | undefined) => (n?.k === 'ref' ? n.ref : undefined);
  def('SHEET', (nodes, ev, ctx) => {
    if (!ctx.info) return err('#N/A');
    if (!nodes.length) return ctx.info.sheetIndex();
    const ref = refOf(nodes[0]);
    if (ref) return ctx.info.sheetIndex(ref.sheet);
    const v = scalar(ev(nodes[0]));
    const i = typeof v === 'string' ? ctx.info.sheetIndex(v) : 0;
    return i || err('#N/A');
  });
  // ── currency: rates are stored with the workbook and refreshed only on request ──
  const fxErr = (ctx: EvalContext, from: string, to: string) => new CellError('#N/A', ctx.fx?.()
    ? `No exchange rate from ${from.toUpperCase()} to ${to.toUpperCase()}`
    : 'No exchange rates yet. Use Data > Exchange rates > Refresh to download them');
  const fxRate = (ctx: EvalContext, from: Value, to: Value, allowFallback = false): Value => {
    const f = (from && typeof from === 'object' && 'eta' in (from as any)) ? (from as any).eta : h.txt(from);
    const t = (to && typeof to === 'object' && 'eta' in (to as any)) ? (to as any).eta : h.txt(to);
    const r = crossRate(ctx.fx?.(), f, t, allowFallback);
    return r === null ? fxErr(ctx, f, t) : r;
  };
  def(['FXRATE', 'EXCHANGERATE', 'CURRENCYRATE'], eager((args, ctx) => {
    if (args.length === 2) {
      return lift(args, (a, b) => {
        try { return fxRate(ctx, a, b, true); } catch (e) { if (e instanceof CellError) return e; throw e; }
      });
    }
    if (args.length === 3) {
      return lift(args, (arg0, arg1, arg2) => {
        try {
          // Standard form: EXCHANGERATE(amount, from, to)
          if (typeof arg0 === 'number' || (arg0 !== '' && !isNaN(Number(arg0)) && isNaN(Number(arg1)))) {
            if (arg0 === null || arg0 === '') return null;
            const r = fxRate(ctx, arg1, arg2, true);
            return isError(r) ? r : h.num(arg0) * (r as number);
          }
          // Alternative form: EXCHANGERATE(from, to, amount)
          if (typeof arg2 === 'number' || (arg2 !== '' && !isNaN(Number(arg2)) && isNaN(Number(arg0)))) {
            if (arg2 === null || arg2 === '') return null;
            const r = fxRate(ctx, arg0, arg1, true);
            return isError(r) ? r : h.num(arg2) * (r as number);
          }
          const r = fxRate(ctx, arg1, arg2, true);
          return isError(r) ? r : h.num(arg0) * (r as number);
        } catch (e) { if (e instanceof CellError) return e; throw e; }
      });
    }
    return err('#VALUE!', 'EXCHANGERATE([amount], from_currency, to_currency)');
  }));
  def(['FXCONVERT', 'CONVERTCURRENCY', 'CURRENCYCONVERT'], eager((args, ctx) => {
    if (args.length !== 3) return err('#VALUE!', 'FXCONVERT(amount, from, to)');
    return lift(args, (amt, a, b) => {
      try {
        if (amt === null || amt === '') return null;
        const r = fxRate(ctx, a, b);
        return isError(r) ? r : h.num(amt) * (r as number);
      } catch (e) { if (e instanceof CellError) return e; throw e; }
    });
  }));
  /** When the stored rates were downloaded (a date-time serial), for "rates as of …" labels. */
  def(['FXDATE', 'FXUPDATED'], eager((_args, ctx) => {
    const fx = ctx.fx?.();
    return fx ? (Date.parse(fx.at) - Date.UTC(1899, 11, 30)) / 86400000 - new Date(fx.at).getTimezoneOffset() / 1440 : err('#N/A', 'No exchange rates yet');
  }));
  def('SHEETS', (nodes, _ev, ctx) => (!ctx.info ? err('#N/A') : nodes.length ? 1 : ctx.info.sheetCount()));
  def('AREAS', nodes => (nodes[0]?.k === 'ref' || nodes[0]?.k === 'struct' ? 1 : err('#VALUE!')));
  def('FORMULATEXT', (nodes, _ev, ctx) => {
    const ref = refOf(nodes[0]);
    if (!ref || !ctx.info) return err('#N/A');
    const raw = ctx.info.raw(ref.sheet, ref.a.row ?? 0, ref.a.col ?? 0);
    return typeof raw === 'string' && raw.startsWith('=') ? raw : err('#N/A');
  });
  def('ISFORMULA', (nodes, _ev, ctx) => {
    const ref = refOf(nodes[0]);
    if (!ref || !ctx.info) return err('#VALUE!');
    const raw = ctx.info.raw(ref.sheet, ref.a.row ?? 0, ref.a.col ?? 0);
    return typeof raw === 'string' && raw.startsWith('=');
  });
  def('CELL', (nodes, ev, ctx) => {
    const what = txt(scalar(ev(nodes[0]))).toLowerCase();
    const ref = refOf(nodes[1]);
    const r = ref ? ref.a.row ?? 0 : ctx.row, c = ref ? ref.a.col ?? 0 : ctx.col, sh = ref?.sheet;
    const val = () => (nodes[1] ? scalar(ev(nodes[1])) : null);
    switch (what) {
      case 'address': return `$${colToLetters(c)}$${r + 1}`;
      case 'row': return r + 1;
      case 'col': return c + 1;
      case 'contents': return val();
      case 'type': { const v = val(); return v === null ? 'b' : typeof v === 'string' ? 'l' : 'v'; }
      case 'width': return ctx.info?.colWidth(sh, c) ?? 13;
      case 'filename': case 'sheetname': return ctx.info ? ctx.info.sheetName(sh) : '';
      case 'format': { const f = ctx.info?.format(sh, r, c); return !f || f === 'General' ? 'G' : /%/.test(f) ? 'P0' : /[dmy]/i.test(f) ? 'D1' : /,/.test(f) ? ',0' : 'F0'; }
      case 'protect': return 1;
      case 'prefix': return '';
      default: return err('#VALUE!', `CELL doesn't support "${what}"`);
    }
  });
  def('INFO', eager((args, ctx) => {
    const what = txt(scalar(args[0])).toLowerCase();
    switch (what) {
      case 'numfile': return ctx.info?.sheetCount() ?? 1;
      case 'recalc': return 'Automatic';
      case 'release': return '16.0';
      case 'system': return typeof navigator !== 'undefined' && /Mac/.test(navigator.platform) ? 'mac' : 'pcdos';
      case 'osversion': return typeof navigator !== 'undefined' ? navigator.platform : 'MeeBI';
      case 'origin': return '$A:$A$1';
      case 'directory': return '';
      default: return err('#VALUE!');
    }
  }));
  def('ENCODEURL', eager(args => encodeURIComponent(txt(scalar(args[0])))));

  // ── matrices ──
  def('MDETERM', eager(args => { const m = numericMatrix(asMatrix(args[0]), num); if (m.length !== m[0].length) return err('#VALUE!'); return determinant(m); }));
  def('MINVERSE', eager(args => {
    const m = numericMatrix(asMatrix(args[0]), num);
    if (m.length !== m[0].length) return err('#VALUE!');
    const inv = inverse(m);
    return inv ? new Matrix(inv) : err('#NUM!', 'The matrix cannot be inverted (determinant is 0)');
  }));

  // ── aliases for compatibility names ──
  const alias = (name: string, target: string) => def(name, (nodes, ev, ctx) => { const f = h.registry().get(target); return f ? f(nodes, ev, ctx) : err('#NAME?'); });
  alias('FORECAST.LINEAR', 'FORECAST');
  alias('CONFIDENCE', 'CONFIDENCE.NORM');
  alias('PERCENTRANK', 'PERCENTRANK.INC');
  alias('POISSON', 'POISSON.DIST');
  alias('WEIBULL', 'WEIBULL.DIST');
  alias('ERF.PRECISE', 'ERF');
  alias('ERFC.PRECISE', 'ERFC');

  // ── depreciation ──
  def('VDB', eager(args => {
    const cost = num(scalar(args[0])), salvage = num(scalar(args[1])), life = num(scalar(args[2])), start = num(scalar(args[3])), end = num(scalar(args[4]));
    const factor = opt(args[5], 2), noSwitch = args[6] !== undefined && !isMissing(scalar(args[6])) && bool(scalar(args[6]));
    if (start < 0 || end < start || end > life || cost < 0 || salvage < 0 || factor <= 0) return err('#NUM!');
    return vdb(cost, salvage, life, start, end, factor, noSwitch);
  }));
  def('AMORLINC', eager(args => {
    const [cost, bought, first, salvage, period, rate] = args.slice(0, 6).map(a => num(scalar(a)));
    const basis = opt(args[6], 0);
    const one = cost * rate, delta = cost - salvage, r0 = yearFrac(bought, first, basis) * rate * cost;
    const full = Math.floor((cost - salvage - r0) / one);
    if (period === 0) return r0;
    if (period <= full) return one;
    if (period === full + 1) return delta - one * full - r0;
    return 0;
  }));
  def('AMORDEGRC', eager(args => {
    let [cost, bought, first, salvage, period, rate] = args.slice(0, 6).map(a => num(scalar(a)));
    const basis = opt(args[6], 0);
    const use = 1 / rate, coeff = use < 3 ? 1 : use < 5 ? 1.5 : use <= 6 ? 2 : 2.5;
    rate *= coeff;
    let n = Math.round(yearFrac(bought, first, basis) * rate * cost);
    cost -= n;
    let rest = cost - salvage;
    for (let i = 0; i < period; i++) {
      n = Math.round(rate * cost);
      rest -= n;
      if (rest < 0) return period - i <= 1 ? Math.round(cost * 0.5) : 0;
      cost -= n;
    }
    return n;
  }));

  // ── securities ──
  const dates = (args: Result[], n: number) => args.slice(0, n).map(a => Math.floor(num(scalar(a))));
  const freqBasis = (fa: Result | undefined, ba: Result | undefined, needFreq = true) => {
    const freq = needFreq ? num(scalar(fa!)) : 1, basis = opt(ba, 0);
    if (needFreq && ![1, 2, 4].includes(freq)) throw new CellError('#NUM!', 'Frequency must be 1, 2 or 4');
    if (![0, 1, 2, 3, 4].includes(basis)) throw new CellError('#NUM!', 'Basis must be 0 to 4');
    return { freq, basis };
  };
  const coup = (f: (s: number, m: number, freq: number, basis: number) => number) => eager(args => {
    const [s, m] = dates(args, 2); const { freq, basis } = freqBasis(args[2], args[3]);
    if (s >= m) return err('#NUM!');
    return f(s, m, freq, basis);
  });
  def('COUPDAYBS', coup(coupDayBs));
  def('COUPDAYS', coup(coupDays));
  def('COUPDAYSNC', coup(coupDaysNc));
  def('COUPNCD', coup((s, m, f) => couponDates(s, m, f).ncd));
  def('COUPPCD', coup((s, m, f) => couponDates(s, m, f).pcd));
  def('COUPNUM', coup((s, m, f) => couponDates(s, m, f).num));
  def('PRICE', eager(args => {
    const [s, m] = dates(args, 2); const rate = num(scalar(args[2])), yld = num(scalar(args[3])), red = num(scalar(args[4]));
    const { freq, basis } = freqBasis(args[5], args[6]);
    if (s >= m || rate < 0 || yld < 0 || red <= 0) return err('#NUM!');
    return bondPrice(s, m, rate, yld, red, freq, basis);
  }));
  def('YIELD', eager(args => {
    const [s, m] = dates(args, 2); const rate = num(scalar(args[2])), pr = num(scalar(args[3])), red = num(scalar(args[4]));
    const { freq, basis } = freqBasis(args[5], args[6]);
    if (s >= m || rate < 0 || pr <= 0 || red <= 0) return err('#NUM!');
    const { num: N } = couponDates(s, m, freq);
    if (N === 1) {
      const E = coupDays(s, m, freq, basis), A = coupDayBs(s, m, freq, basis), DSR = E - A;
      return ((red / 100 + rate / freq) - (pr / 100 + (A / E) * (rate / freq))) / (pr / 100 + (A / E) * (rate / freq)) * (freq * E / DSR);
    }
    // price falls as yield rises: bisection then Newton polish
    let lo = -0.99 * freq, hi = 10;
    for (let i = 0; i < 200; i++) {
      const mid = (lo + hi) / 2;
      if (bondPrice(s, m, rate, mid, red, freq, basis) > pr) lo = mid; else hi = mid;
      if (hi - lo < 1e-12) break;
    }
    return (lo + hi) / 2;
  }));
  def('DURATION', eager(args => {
    const [s, m] = dates(args, 2); const cpn = num(scalar(args[2])), yld = num(scalar(args[3]));
    const { freq, basis } = freqBasis(args[4], args[5]);
    if (s >= m || cpn < 0 || yld < 0) return err('#NUM!');
    return macaulay(s, m, cpn, yld, freq, basis);
  }));
  def('MDURATION', eager(args => {
    const [s, m] = dates(args, 2); const cpn = num(scalar(args[2])), yld = num(scalar(args[3]));
    const { freq, basis } = freqBasis(args[4], args[5]);
    if (s >= m || cpn < 0 || yld < 0) return err('#NUM!');
    return macaulay(s, m, cpn, yld, freq, basis) / (1 + yld / freq);
  }));
  def('ACCRINTM', eager(args => {
    const [issue, settle] = dates(args, 2); const rate = num(scalar(args[2])), par = opt(args[3], 1000), basis = opt(args[4], 0);
    if (issue >= settle || rate <= 0 || par <= 0) return err('#NUM!');
    return par * rate * yearFrac(issue, settle, basis);
  }));
  def('INTRATE', eager(args => {
    const [s, m] = dates(args, 2); const inv = num(scalar(args[2])), red = num(scalar(args[3])), basis = opt(args[4], 0);
    if (s >= m || inv <= 0 || red <= 0) return err('#NUM!');
    return (red - inv) / inv / yearFrac(s, m, basis);
  }));
  def('RECEIVED', eager(args => {
    const [s, m] = dates(args, 2); const inv = num(scalar(args[2])), disc = num(scalar(args[3])), basis = opt(args[4], 0);
    if (s >= m || inv <= 0 || disc <= 0) return err('#NUM!');
    return inv / (1 - disc * yearFrac(s, m, basis));
  }));
  def('PRICEMAT', eager(args => {
    const [s, m, issue] = dates(args, 3); const rate = num(scalar(args[3])), yld = num(scalar(args[4])), basis = opt(args[5], 0);
    if (s >= m || rate < 0 || yld < 0) return err('#NUM!');
    const B = yearDays(s, m, basis), DIM = dayCount(issue, m, basis), DSM = dayCount(s, m, basis), A = dayCount(issue, s, basis);
    return (100 + (DIM / B) * rate * 100) / (1 + (DSM / B) * yld) - (A / B) * rate * 100;
  }));
  def('YIELDDISC', eager(args => {
    const [s, m] = dates(args, 2); const pr = num(scalar(args[2])), red = num(scalar(args[3])), basis = opt(args[4], 0);
    if (s >= m || pr <= 0 || red <= 0) return err('#NUM!');
    return (red - pr) / pr / yearFrac(s, m, basis);
  }));
  def('YIELDMAT', eager(args => {
    const [s, m, issue] = dates(args, 3); const rate = num(scalar(args[3])), pr = num(scalar(args[4])), basis = opt(args[5], 0);
    if (s >= m || rate < 0 || pr <= 0) return err('#NUM!');
    const B = yearDays(s, m, basis), DIM = dayCount(issue, m, basis), DSM = dayCount(s, m, basis), A = dayCount(issue, s, basis);
    const top = 1 + (DIM / B) * rate, bot = pr / 100 + (A / B) * rate;
    return ((top - bot) / bot) * (B / DSM);
  }));
}

export { evaluate };
