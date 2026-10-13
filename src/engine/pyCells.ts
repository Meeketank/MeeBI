// Excel-style Python in a cell: =PY("code", [return_type]).
//
// The code runs in the background Python worker. It reads ranges of the sheet
// with xl("A1:B10", headers=True): those ranges are read here, through the
// formula engine, so the cell depends on them like any other formula and is
// worked out again when they change. Until the answer is in the cell shows
// #BUSY!; a Python error shows #PYTHON! with the message. A result that is a
// table, a list or an array spills into the cells around it.
//
// Answers are kept by code + the values it reads, so a recalculation that
// changes nothing the code reads never runs Python again.

import { CellError, isError, type ErrorCode, type Value } from './types';
import { parse, FormulaSyntaxError } from './formula/parser';
import { Matrix, scalar, isLambda, err, type FnImpl, type Result } from './formula/evaluator';

/** A cell value on its way to or from Python. */
export type PyCellValue = string | number | boolean | null | { $date: number } | { $error: string };

/** What the worker gives back for one =PY() cell. */
export type PyCellAnswer =
  | { ok: true; rows?: PyCellValue[][]; value?: PyCellValue; output?: string[] }
  | { ok: false; error: string; output?: string[] };

export interface PyCellJob {
  key: string;
  code: string;
  /** the ranges the code reads, by normalised xl() reference */
  inputs: Record<string, PyCellValue[][]>;
  /** 0: a Python object (shown as a short description), 1: values spilled into the grid */
  returnType: 0 | 1;
}

export interface XlRef { text: string; key: string; headers: boolean }

/** How an xl() reference is matched between the formula and Python: no $, no case, no outer spaces. */
export const normXlRef = (s: string) => s.replace(/\$/g, '').trim().toLowerCase();

/** The xl("…") calls in the code, in order, each reference once. */
export function xlRefs(code: string): XlRef[] {
  const out: XlRef[] = [];
  const seen = new Set<string>();
  const re = /\bxl\s*\(\s*(?:r?)(["'])((?:\\.|(?!\1)[^\\\n])*)\1\s*(?:,\s*(?:headers\s*=\s*)?(True|False|1|0))?/g;
  for (const m of code.matchAll(re)) {
    const text = m[2].replace(/\\(.)/g, '$1');
    const key = normXlRef(text);
    if (!key || seen.has(key)) continue;
    seen.add(key);
    out.push({ text, key, headers: m[3] === 'True' || m[3] === '1' });
  }
  return out;
}

const cellOf = (v: Value): PyCellValue => (isError(v) ? { $error: v.code } : v);

/** A range (or a single value) as rows of cells for Python. */
export function toPyRows(r: Result): PyCellValue[][] {
  if (r instanceof Matrix) return r.rows.map(row => row.map(cellOf));
  return [[cellOf(r)]];
}

const ERROR_CODES = new Set<string>(['#NULL!', '#DIV/0!', '#VALUE!', '#REF!', '#NAME?', '#NUM!', '#N/A', '#SPILL!', '#CALC!', '#CIRC!', '#GETTING_DATA', '#BUSY!', '#PYTHON!']);

/** A cell value from Python as a sheet value (dates become serial numbers). */
export function fromPyCell(v: PyCellValue | undefined): Value {
  if (v === undefined || v === null) return null;
  if (typeof v === 'object') {
    if ('$date' in v) return v.$date;
    if ('$error' in v) return new CellError((ERROR_CODES.has(v.$error) ? v.$error : '#VALUE!') as ErrorCode);
  }
  return v as Value;
}

/** What a =PY() cell shows for an answer: a value, an array that spills, or #PYTHON!. */
export function pyAnswerResult(a: PyCellAnswer): Result {
  if (!a.ok) return new CellError('#PYTHON!', a.error);
  if (a.rows) {
    const rows = a.rows.filter(r => Array.isArray(r));
    const w = rows.reduce((m, r) => Math.max(m, r.length), 0);
    if (!rows.length || !w) return '';
    // ragged rows are padded with blanks, as Excel pads a ragged array with #N/A but blank reads better here
    const m = new Matrix(rows.map(r => Array.from({ length: w }, (_, i) => fromPyCell(r[i]))));
    return m.h === 1 && m.w === 1 ? m.rows[0][0] : m;
  }
  return fromPyCell(a.value);
}

// ── answers and the queue of runs ───────────────────────────────────────

const answers = new Map<string, PyCellAnswer>();
const wanted = new Map<string, PyCellJob>();
const running = new Set<string>();
let onWanted: (() => void) | null = null;
let scheduled = false;

/** Called (once per batch) when =PY() cells need Python to run. */
export function whenPyCellsWanted(fn: (() => void) | null) { onWanted = fn; }

/** The runs waiting, taken off the list (they count as running until their answer is put). */
export function takePyCellJobs(): PyCellJob[] {
  const out = [...wanted.values()];
  wanted.clear();
  for (const j of out) running.add(j.key);
  return out;
}

export function putPyCellAnswer(key: string, a: PyCellAnswer) {
  if (answers.size > 2000) answers.clear();
  answers.set(key, a);
  running.delete(key);
}

/** Forget every answer (Recalculate Python): the cells run again the next time they are worked out. */
export function clearPyCellAnswers() { answers.clear(); }

/** A short, stable fingerprint of a long text (53-bit hash plus its length). */
export function fingerprint(s: string): string {
  let h1 = 0xdeadbeef, h2 = 0x41c6ce57;
  for (let i = 0; i < s.length; i++) {
    const ch = s.charCodeAt(i);
    h1 = Math.imul(h1 ^ ch, 2654435761);
    h2 = Math.imul(h2 ^ ch, 1597334677);
  }
  h1 = Math.imul(h1 ^ (h1 >>> 16), 2246822507) ^ Math.imul(h2 ^ (h2 >>> 13), 3266489909);
  h2 = Math.imul(h2 ^ (h2 >>> 16), 2246822507) ^ Math.imul(h1 ^ (h1 >>> 13), 3266489909);
  return (4294967296 * (2097151 & h2) + (h1 >>> 0)).toString(36) + ':' + s.length.toString(36);
}

export const pyCellKey = (code: string, returnType: number, inputs: Record<string, PyCellValue[][]>) =>
  fingerprint(JSON.stringify([code, returnType, inputs]));

/** =PY(code, [return_type]) */
export const pyCellFunction: FnImpl = (args, ev) => {
  if (!args.length || args[0].k === 'empty') return err('#VALUE!', 'PY needs Python code, e.g. =PY("xl(\\"A1:A10\\").sum()")');
  const c = scalar(ev(args[0]));
  if (isError(c)) return c;
  const code = String(c ?? '');
  if (!code.trim()) return '';
  let returnType: 0 | 1 = 1;
  if (args[1] && args[1].k !== 'empty') {
    const t = scalar(ev(args[1]));
    if (isError(t)) return t;
    if (t !== 0 && t !== 1 && t !== true && t !== false) return err('#VALUE!', 'return_type is 0 (Python object) or 1 (Excel values)');
    returnType = t === 0 || t === false ? 0 : 1;
  }
  const inputs: Record<string, PyCellValue[][]> = {};
  for (const ref of xlRefs(code)) {
    let node;
    try { node = parse(ref.text); } catch (e) { return new CellError('#PYTHON!', `xl("${ref.text}"): ${e instanceof FormulaSyntaxError ? 'not a range, table or name' : String(e)}`); }
    // reading the range through the engine makes this cell depend on it
    let r: Result;
    try { r = ev(node); } catch (e) {
      if (e instanceof CellError) return new CellError('#PYTHON!', `xl("${ref.text}"): ${e.detail ?? e.code}`);
      throw e;
    }
    if (isLambda(r)) return new CellError('#PYTHON!', `xl("${ref.text}") is a function, not a range`);
    if (isError(r) && (r.code === '#REF!' || r.code === '#NAME?')) return new CellError('#PYTHON!', `xl("${ref.text}"): ${r.detail ?? r.code}`);
    inputs[ref.key] = toPyRows(r);
  }
  const key = pyCellKey(code, returnType, inputs);
  const done = answers.get(key);
  if (done) return pyAnswerResult(done);
  if (!running.has(key) && !wanted.has(key)) {
    wanted.set(key, { key, code, inputs, returnType });
    if (!scheduled) { scheduled = true; queueMicrotask(() => { scheduled = false; onWanted?.(); }); }
  }
  return new CellError('#BUSY!', 'Python is working this out');
};
