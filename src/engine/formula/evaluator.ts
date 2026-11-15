import { CellError, isError, type Range, type Value, type Scalar, type ErrorCode } from '../types';
import { compareValues, toNumber, toText } from '../values';
import type { Node, StructInfo, RefInfo } from './parser';
import { MAX_COLS, MAX_ROWS, parseA1 } from '../address';
import { isCurrencyName } from '../currency';

const SKIPS_EMPTY = new Set(['SUM', 'COUNT', 'COUNTA', 'AVERAGE', 'AVERAGEA', 'MAX', 'MIN', 'MAXA', 'MINA', 'PRODUCT', 'SUMSQ', 'STDEV', 'STDEV.S', 'STDEV.P', 'STDEVA', 'VAR', 'VAR.S', 'VAR.P', 'VARA', 'MEDIAN']);

/** The cell a name like AHAJAK272891 stands for, when it is inside the grid. */
function farCellName(name: string): Range | null {
  if (!/^[A-Za-z]{4,7}[1-9]\d*$/.test(name)) return null;
  const a = parseA1(name);
  if (!a || a.r >= MAX_ROWS || a.c >= MAX_COLS) return null;
  return { r1: a.r, c1: a.c, r2: a.r, c2: a.c };
}

/** A 2-D block of values (a range or an array result). */
export class Matrix {
  constructor(public rows: Value[][], public origin?: { sheet?: string; range: Range }) {}
  get h() { return this.rows.length; }
  get w() { return this.rows[0]?.length ?? 0; }
  get(r: number, c: number): Value { return this.rows[r]?.[c] ?? null; }
  /** every value, row by row (an array: a generator here made SUM over a range several times slower) */
  values(): Value[] { return this.flat(); }
  flat(): Value[] { if (this.rows.length === 1) return this.rows[0].slice(); const o: Value[] = []; for (const row of this.rows) for (const v of row) o.push(v); return o; }
  static col(vals: Value[]) { return new Matrix(vals.map(v => [v])); }
  static row(vals: Value[]) { return new Matrix([vals]); }
}

export type Result = Value | Matrix;

export interface EvalContext {
  /** Sheet id/name of the formula cell (for unqualified refs) */
  row: number;
  col: number;
  /** Values of a range; sheet is the name as written (undefined = current). */
  range(sheet: string | undefined, range: Range): Matrix;
  /** Only the filled cells of a big range, as one column (null: read the range whole). */
  filled?(sheet: string | undefined, range: Range): Matrix | null;
  struct(st: StructInfo): Result;
  name(name: string): Result;
  /** The sheets of a 3-D reference, first to last in tab order (null when either is missing). */
  sheetsBetween?(from: string, to: string): string[] | null;
  /** Used by INDIRECT / OFFSET: returns the used extent to clip whole-column refs. */
  usedExtent?(sheet: string | undefined): { rows: number; cols: number };
  /** The range a dynamic array in (r, c) spills into (for A1#); null when nothing spills there. */
  spill?(sheet: string | undefined, r: number, c: number): Range | null;
  /** Data-model hooks (measures): CALCULATE filter modification and X-iterators with row context. */
  calculate?(args: Node[], caller?: EvalContext): Result;
  iterate?(table: Node, expr: Node, caller?: EvalContext): Value[];
  /** Data-model functions that need filter context (FILTER over a table, VALUES, RANKX…). Undefined = not handled. */
  dax?(name: string, args: Node[], caller: EvalContext): Result | undefined;
  /** Calls over a big table's columns (=SUM(Sales[Revenue])), worked out on all its rows. Undefined = not handled. */
  big?(name: string, args: Node[], ev: (n: Node) => Result): Result | undefined;
  /** Workbook information for SHEET, SHEETS, CELL, FORMULATEXT, ISFORMULA. */
  info?: {
    sheetIndex(sheet?: string): number;     // 1-based; 0 = no such sheet
    sheetCount(): number;
    sheetName(sheet?: string): string;
    raw(sheet: string | undefined, r: number, c: number): unknown;   // cell content as typed
    colWidth(sheet: string | undefined, c: number): number;          // in characters
    format(sheet: string | undefined, r: number, c: number): string | undefined;
    /** Whether a row is hidden: by hand (Hide rows) or by the sheet's filter. SUBTOTAL and AGGREGATE skip them. */
    rowHidden?(sheet: string | undefined, r: number): { manual: boolean; filtered: boolean };
  };
  /** Exchange rates stored with the workbook (FXRATE, FXCONVERT). */
  fx?(): import('../types').FxRates | undefined;
  /** Excel-style data table: =TABLE(row_input, col_input) in the first result cell. */
  dataTable?(rowInput: { sheet?: string; r: number; c: number } | null, colInput: { sheet?: string; r: number; c: number } | null): Result;
  /** Workbook settings (fiscal year start for FISCALYEAR and friends). */
  settings?(): import('../types').WorkbookSettings;
  /** Inside a LAMBDA: whether a parameter was left out of the call (ISOMITTED). */
  omitted?(name: string): boolean;
}

/** A LAMBDA value: parameters, body and the context it was created in. */
export class Lambda {
  /** `eta` names a built-in function passed by name: GROUPBY(A2:A9, B2:B9, SUM). */
  constructor(public params: string[], public body: Node, public ctx: EvalContext, public eta?: string) {}
}

export const isLambda = (x: unknown): x is Lambda => x instanceof Lambda;

/** Call a LAMBDA with already evaluated arguments. */
export function invokeLambda(fn: Lambda, args: Result[], fns: FunctionRegistry): Result {
  if (fn.eta) {
    const params = args.map((_, i) => `ETA${i}`);
    fn = new Lambda(params, { k: 'call', name: fn.eta, args: params.map(v => ({ k: 'name', v })) }, fn.ctx);
  }
  if (args.length > fn.params.length) return err('#VALUE!', `Too many arguments (expected ${fn.params.length})`);
  const locals = new Map<string, Result>();
  const missing = new Set<string>();
  fn.params.forEach((p, i) => { if (i < args.length) locals.set(p, args[i]); else { locals.set(p, null); missing.add(p); } });
  const base = fn.ctx;
  const scoped: EvalContext = {
    ...base,
    range: base.range.bind(base), struct: base.struct.bind(base), usedExtent: base.usedExtent?.bind(base),
    name: n => (locals.has(n.toUpperCase()) ? locals.get(n.toUpperCase())! : base.name(n)),
    omitted: n => missing.has(n.toUpperCase()) || (!locals.has(n.toUpperCase()) && !!base.omitted?.(n)),
  };
  return evaluate(fn.body, scoped, fns);
}

export const err = (code: ErrorCode, detail?: string) => new CellError(code, detail);

export function refToRange(ref: RefInfo, ctx?: EvalContext): Range {
  const a = ref.a, b = ref.b ?? ref.a;
  let r1 = a.row ?? 0, r2 = b.row ?? MAX_ROWS - 1;
  let c1 = a.col ?? 0, c2 = b.col ?? MAX_COLS - 1;
  if (a.row === undefined && ctx?.usedExtent) r2 = Math.max(0, ctx.usedExtent(ref.sheet).rows - 1);
  if (a.col === undefined && ctx?.usedExtent) c2 = Math.max(0, ctx.usedExtent(ref.sheet).cols - 1);
  return { r1: Math.min(r1, r2), r2: Math.max(r1, r2), c1: Math.min(c1, c2), c2: Math.max(c1, c2) };
}

/** Reduce a result to a single value (1×1 matrices unwrap; larger → top-left). */
export function scalar(r: Result): Value {
  if (r instanceof Matrix) {
    if (r.h === 0 || r.w === 0) return null;
    return r.rows[0][0];
  }
  return r;
}

/**
 * Per-cell evaluation state. `lifted` counts elementwise operations over arrays (a formula that does
 * array math, so Excel must store it as an array formula to give the same answer). `legacyAt` is set
 * inside @( … ), a formula from a file made before dynamic arrays: there a range given where one value
 * is expected means the cell in the formula's own row or column (implicit intersection).
 */
export const cellEval: { lifted: number; legacyAt: { row: number; col: number } | null } = { lifted: 0, legacyAt: null };

/** Start evaluating a cell's formula; pass the result to leaveCell when done. */
export function enterCell(): { lifted: number; legacyAt: { row: number; col: number } | null } {
  const saved = { lifted: cellEval.lifted, legacyAt: cellEval.legacyAt };
  cellEval.lifted = 0; cellEval.legacyAt = null;
  return saved;
}
/** Restore the outer cell's state; returns whether this cell did array math. */
export function leaveCell(saved: { lifted: number; legacyAt: { row: number; col: number } | null }): boolean {
  const did = cellEval.lifted > 0;
  cellEval.lifted = saved.lifted; cellEval.legacyAt = saved.legacyAt;
  return did;
}

/** Apply fn elementwise over any matrix arguments (dynamic-array lifting). */
export function lift(args: Result[], fn: (...vals: Value[]) => Value): Result {
  const at = cellEval.legacyAt;
  if (at) args = args.map(a => (a instanceof Matrix && a.origin && !(a.h === 1 && a.w === 1) ? intersect(a, at) : a));
  let h = 1, w = 1, any = false;
  for (const a of args) if (a instanceof Matrix && !(a.h === 1 && a.w === 1)) { any = true; h = Math.max(h, a.h); w = Math.max(w, a.w); }
  if (!any) return fn(...args.map(scalar));
  cellEval.lifted++;
  const pick = (a: Result, r: number, c: number): Value => {
    if (!(a instanceof Matrix)) return a;
    if (a.h === 1 && a.w === 1) return a.rows[0][0];
    const rr = a.h === 1 ? 0 : r, cc = a.w === 1 ? 0 : c;
    if (rr >= a.h || cc >= a.w) return err('#N/A');
    return a.rows[rr][cc];
  };
  const out: Value[][] = [];
  for (let r = 0; r < h; r++) {
    const row: Value[] = [];
    for (let c = 0; c < w; c++) row.push(fn(...args.map(a => pick(a, r, c))));
    out.push(row);
  }
  return new Matrix(out);
}

function arith(op: string, a: Value, b: Value): Value {
  const x = toNumber(a); if (isError(x)) return x;
  const y = toNumber(b); if (isError(y)) return y;
  let r: number;
  switch (op) {
    case '+': r = x + y; break;
    case '-': r = x - y; break;
    case '*': r = x * y; break;
    case '/': if (y === 0) return err('#DIV/0!'); r = x / y; break;
    case '^':
      if (x === 0 && y === 0) return err('#NUM!');
      r = Math.pow(x, y); break;
    default: return err('#VALUE!');
  }
  if (!isFinite(r) || isNaN(r)) return err('#NUM!');
  return cleanFloat(r);
}

/** Trim binary floating-point noise (0.1+0.2 → 0.3) like Excel's 15-digit display. */
export function cleanFloat(n: number): number {
  if (Number.isInteger(n)) return n;
  const p = parseFloat(n.toPrecision(15));
  return p;
}

function compareOp(op: string, a: Value, b: Value): Value {
  if (isError(a)) return a;
  if (isError(b)) return b;
  const c = compareValues(a as Scalar, b as Scalar);
  switch (op) {
    case '=': return c === 0;
    case '<>': return c !== 0;
    case '<': return c < 0;
    case '>': return c > 0;
    case '<=': return c <= 0;
    case '>=': return c >= 0;
  }
  return err('#VALUE!');
}

export type FnImpl = (args: Node[], ev: (n: Node) => Result, ctx: EvalContext) => Result;

export interface FunctionRegistry {
  get(name: string): FnImpl | undefined;
}

export function evaluate(node: Node, ctx: EvalContext, fns: FunctionRegistry): Result {
  const ev = (n: Node): Result => evaluate(n, ctx, fns);
  switch (node.k) {
    case 'num': return node.v;
    case 'str': return node.v;
    case 'bool': return node.v;
    case 'err': return err(node.v as ErrorCode);
    case 'empty': return null;
    case 'ref': {
      if (node.ref.spill) {
        const at = ctx.spill?.(node.ref.sheet, node.ref.a.row ?? 0, node.ref.a.col ?? 0);
        if (!at) return err('#REF!', 'There is no spilled array in that cell');
        return ctx.range(node.ref.sheet, at);
      }
      const range = refToRange(node.ref, ctx);
      if (node.ref.sheetTo !== undefined) {
        // 3-D: the same cells on each sheet from the first to the last, one under the other, so
        // SUM, COUNT, AVERAGE, MAX and MIN take them all in
        const names = ctx.sheetsBetween?.(node.ref.sheet!, node.ref.sheetTo);
        if (!names) return err('#REF!', `No sheets from ${node.ref.sheet} to ${node.ref.sheetTo}`);
        const rows: Value[][] = [];
        for (const nm of names) for (const row of ctx.range(nm, range).rows) rows.push(row);
        return new Matrix(rows);
      }
      return ctx.range(node.ref.sheet, range);
    }
    case 'struct': return ctx.struct(node.st);
    case 'name': {
      const r = ctx.name(node.v);
      // a bare function name is a function value (eta lambda): BYROW(A1:C9, SUM)
      if (isError(r) && r.code === '#NAME?') {
        if (fns.get(node.v.toUpperCase())) return new Lambda([], { k: 'empty' }, ctx, node.v.toUpperCase()) as unknown as Result;
        // Recognize unquoted currency names in formulas: e.g. EXCHANGERATE(Rupee, Dollar) or EXCHANGERATE(c1, dollar, ruppee)
        if (isCurrencyName(node.v)) return node.v;
        // a far cell such as AHAJAK272891 (four or more letters) reads as a name when no name has it
        const far = farCellName(node.v);
        if (far) return ctx.range(undefined, far);
      }
      return r;
    }
    case 'arr': {
      const rows = node.rows.map(r => r.map(n => scalar(ev(n))));
      return new Matrix(rows);
    }
    case 'un': {
      if (node.op === '@' && node.legacy) {
        const prev = cellEval.legacyAt;
        cellEval.legacyAt = { row: ctx.row, col: ctx.col };
        try { return intersect(ev(node.e), ctx); } finally { cellEval.legacyAt = prev; }
      }
      const v = ev(node.e);
      if (node.op === '+') return v;
      if (node.op === '@') return intersect(v, ctx);
      return lift([v], a => arith('-', 0, a));
    }
    case 'pct': return lift([ev(node.e)], a => arith('/', a, 100));
    case 'bin': {
      const l = ev(node.l), r = ev(node.r);
      if (node.op === '&') {
        return lift([l, r], (a, b) => {
          const x = toText(a); if (isError(x)) return x;
          const y = toText(b); if (isError(y)) return y;
          return x + y;
        });
      }
      if (['=', '<>', '<', '>', '<=', '>='].includes(node.op)) return lift([l, r], (a, b) => compareOp(node.op, a, b));
      if (node.op === '&&' || node.op === '||') {
        return lift([l, r], (a, b) => {
          const x = truthy(a); if (isError(x)) return x;
          const y = truthy(b); if (isError(y)) return y;
          return node.op === '&&' ? x && y : x || y;
        });
      }
      if (node.op === 'IN') {
        const list = r instanceof Matrix ? r.flat() : [r];
        return lift([l], a => list.some(b => compareOp('=', a, b) === true));
      }
      return lift([l, r], (a, b) => arith(node.op, a, b));
    }
    case 'call': {
      if (ctx.dax) {
        const d = ctx.dax(node.name, node.args, ctx);
        if (d !== undefined) return d;
      }
      if (ctx.big) {
        const d = ctx.big(node.name, node.args, ev);
        if (d !== undefined) return d;
      }
      const f = fns.get(node.name);
      if (!f) {
        // a LAMBDA stored in a LET variable or a defined name: MYFN(x)
        let cand: Result | undefined;
        try { cand = ctx.name(node.name); } catch { cand = undefined; }
        if (isLambda(cand)) return invokeLambda(cand, node.args.map(a => (a.k === 'empty' ? null : ev(a))), fns);
        return err('#NAME?', `Unknown function ${node.name}`);
      }
      try {
        if (ctx.filled && SKIPS_EMPTY.has(node.name)) {
          // these skip empty cells, so a huge sparse range reads just its filled cells
          const evFilled = (n: Node): Result => {
            if (n.k !== 'ref' || n.ref.spill || n.ref.sheetTo !== undefined) return ev(n);
            return ctx.filled!(n.ref.sheet, refToRange(n.ref, ctx)) ?? ev(n);
          };
          return f(node.args, evFilled, ctx);
        }
        return f(node.args, ev, ctx);
      } catch (e) {
        if (e instanceof CellError) return e;
        if (e instanceof RangeError) throw e; // stack overflow etc.
        return err('#VALUE!', (e as Error)?.message);
      }
    }
  }
}

/** Implicit intersection (@): a range gives the cell in the formula's row or column, an array its first value. */
export function intersect(v: Result, ctx: { row: number; col: number }): Result {
  if (!(v instanceof Matrix)) return v;
  if (v.h === 0 || v.w === 0) return null;
  if (v.h === 1 && v.w === 1) return v.rows[0][0];
  const rg = v.origin?.range;
  if (!rg) return v.rows[0][0];
  if (v.w === 1 && ctx.row >= rg.r1 && ctx.row <= rg.r1 + v.h - 1) return v.rows[ctx.row - rg.r1][0];
  if (v.h === 1 && ctx.col >= rg.c1 && ctx.col <= rg.c1 + v.w - 1) return v.rows[0][ctx.col - rg.c1];
  return err('#VALUE!', 'The range does not share a row or column with this cell');
}

function truthy(v: Value): boolean | CellError {
  if (isError(v)) return v;
  if (typeof v === 'boolean') return v;
  if (typeof v === 'number') return v !== 0;
  if (v === null || v === '') return false;
  const u = v.toUpperCase();
  if (u === 'TRUE') return true;
  if (u === 'FALSE') return false;
  return err('#VALUE!');
}
