// Evaluate Formula (Formulas > Evaluate Formula in Excel): the formula worked
// out one piece at a time. Each step underlines the next part (cells first,
// then the innermost calculation, left to right) and replaces it with its
// value, until only the result is left. IF and IFERROR only work out the
// branch they take; LET, LAMBDA and the functions that take a LAMBDA are one
// step, since their pieces need the names they define.

import { parse, refToString, structToString, type Node } from './formula/parser';
import type { CalcEngine } from './calc';
import { Matrix, type Result } from './formula/evaluator';
import { isError, type Value } from './types';

export interface EvalStep {
  /** The formula as it stands before this step */
  text: string;
  /** The part worked out in this step: text.slice(start, end) */
  start: number;
  end: number;
  /** What that part comes to */
  value: string;
  /** The part is one cell ("B2", "Sales!C4"): Step In can open that cell's own formula */
  cell?: { sheet?: string; r: number; c: number };
}
export interface EvalSteps { steps: EvalStep[]; result: string; error?: string }

interface T { n: Node; kids: T[]; done?: string; skip?: boolean }

const PREC: Record<string, number> = { '=': 3, '<>': 3, '<': 3, '>': 3, '<=': 3, '>=': 3, '&': 4, '+': 5, '-': 5, '*': 6, '/': 6, '^': 7 };
const WHOLE = new Set(['LET', 'LAMBDA', '#INVOKE', 'MAP', 'REDUCE', 'SCAN', 'MAKEARRAY', 'BYROW', 'BYCOL', 'ISOMITTED']);

const num = (v: number) => (Number.isInteger(v) ? String(v) : String(+v.toPrecision(15)));
/** A value the way Excel shows it in Evaluate Formula. */
export function showValue(r: Result): string {
  const one = (v: Value): string => {
    if (v === null || v === undefined) return '""';
    if (isError(v)) return v.code;
    if (typeof v === 'string') return `"${v.replace(/"/g, '""')}"`;
    if (typeof v === 'boolean') return v ? 'TRUE' : 'FALSE';
    return num(v as number);
  };
  if (r instanceof Matrix) {
    if (r.h * r.w === 1) return one(r.get(0, 0));
    const rows: string[] = [];
    let n = 0;
    for (let i = 0; i < r.h; i++) {
      const cells: string[] = [];
      for (let j = 0; j < r.w; j++) { if (n++ >= 60) break; cells.push(one(r.get(i, j))); }
      rows.push(cells.join(','));
      if (n >= 60) break;
    }
    return `{${rows.join(';')}${n >= 60 && r.h * r.w > 60 ? ',...' : ''}}`;
  }
  return one(r as Value);
}

function build(n: Node): T {
  switch (n.k) {
    case 'call': return { n, kids: WHOLE.has(n.name.toUpperCase()) || n.args.some(a => a.k === 'call' && a.name.toUpperCase() === 'LAMBDA') ? [] : n.args.map(build) };
    case 'bin': return { n, kids: [build(n.l), build(n.r)] };
    case 'un': case 'pct': return { n, kids: [build(n.e)] };
    default: return { n, kids: [] };
  }
}

/** Text of a (partly worked out) tree; `mark` gets the span of `target`. */
function render(t: T, target: T | null, mark: { s: number; e: number }, out: string[] = [], parent?: number, right?: boolean): string[] {
  const at = () => out.join('').length;
  const s0 = at();
  if (t.done !== undefined) out.push(t.done);
  else {
    const n = t.n;
    switch (n.k) {
      case 'num': out.push(String(n.v)); break;
      case 'str': out.push(`"${n.v.replace(/"/g, '""')}"`); break;
      case 'bool': out.push(n.v ? 'TRUE' : 'FALSE'); break;
      case 'err': out.push(n.v); break;
      case 'empty': break;
      case 'ref': out.push(refToString(n.ref)); break;
      case 'struct': out.push(structToString(n.st)); break;
      case 'name': out.push(n.v); break;
      case 'arr': out.push(`{${n.rows.map(r => r.map(x => render({ n: x, kids: [] }, null, mark).join('')).join(',')).join(';')}}`); break;
      case 'call':
        if (n.name === '#INVOKE') out.push(`${renderPlain(n.args[0])}(${n.args.slice(1).map(renderPlain).join(',')})`);
        else if (!t.kids.length) out.push(`${n.name}(${n.args.map(renderPlain).join(',')})`);
        else {
          out.push(n.name + '(');
          t.kids.forEach((k, i) => { if (i) out.push(','); render(k, target, mark, out); });
          out.push(')');
        }
        break;
      case 'bin': {
        const p = PREC[n.op] ?? 3;
        const wrap = parent !== undefined && (p < parent || (p === parent && right));
        if (wrap) out.push('(');
        render(t.kids[0], target, mark, out, p, false);
        out.push(n.op);
        render(t.kids[1], target, mark, out, p, true);
        if (wrap) out.push(')');
        break;
      }
      case 'un': out.push(n.op); render(t.kids[0], target, mark, out, 8); break;
      case 'pct': render(t.kids[0], target, mark, out, 9); out.push('%'); break;
    }
  }
  if (t === target) { mark.s = s0; mark.e = at(); }
  return out;
}
const renderPlain = (n: Node) => render(build(n), null, { s: 0, e: 0 }).join('');
const isLiteral = (t: T) => t.n.k === 'num' || t.n.k === 'str' || t.n.k === 'bool' || t.n.k === 'err' || t.n.k === 'empty' || t.n.k === 'arr';

/** The next part to work out: the innermost one, left to right (cells as they come). */
function next(t: T): T | null {
  if (t.done !== undefined || t.skip) return null;
  for (const k of t.kids) { const f = next(k); if (f) return f; }
  return isLiteral(t) ? null : t;
}

/** Excel's Evaluate Formula steps for the formula in a cell (or any formula, worked out at that cell). */
export function evaluateSteps(formula: string, engine: CalcEngine, sid: string, r: number, c: number): EvalSteps {
  let ast: Node;
  try { ast = parse(formula.replace(/^=/, '')); } catch (e) { return { steps: [], result: '', error: (e as Error).message }; }
  const root = build(ast);
  const steps: EvalStep[] = [];
  const evalNode = (n: Node) => engine.evaluateFormula('=' + renderPlain(n), sid, r, c);
  for (let guard = 0; guard < 400; guard++) {
    const t = next(root);
    if (!t) break;
    const mark = { s: 0, e: 0 };
    const text = render(root, t, mark).join('');
    const value = showValue(evalNode(t.n));
    const ref = t.n.k === 'ref' ? t.n.ref : null;
    const cell = ref && !ref.b && !ref.spill && ref.a.row !== undefined && ref.a.col !== undefined ? { sheet: ref.sheet, r: ref.a.row, c: ref.a.col } : undefined;
    steps.push({ text: '=' + text, start: mark.s + 1, end: mark.e + 1, value, ...(cell ? { cell } : {}) });
    t.done = value;
    // once an IF test is known, the branch it does not take is left alone
    markBranches(root);
  }
  const final = root.done ?? renderPlain(ast);
  return { steps, result: isLiteral(root) && root.done === undefined ? showValue(evalNode(ast)) : final };
}

function markBranches(t: T) {
  const n = t.n;
  if (n.k === 'call' && t.kids.length && t.done === undefined) {
    const name = n.name.toUpperCase();
    const test = t.kids[0];
    if (name === 'IF' && test.done !== undefined && t.kids.length >= 2) {
      const truth = test.done === 'TRUE' || (/^-?\d/.test(test.done) && +test.done !== 0);
      const fails = /^#/.test(test.done);
      t.kids.forEach((k, i) => { if (i > 0 && (fails || i !== (truth ? 1 : 2))) k.skip = true; });
    }
    if ((name === 'IFERROR' || name === 'IFNA') && test.done !== undefined && t.kids[1]) {
      const err = name === 'IFNA' ? test.done === '#N/A' : /^#/.test(test.done);
      if (!err) t.kids[1].skip = true;
    }
  }
  t.kids.forEach(markBranches);
}
