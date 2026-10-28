// Data validation (Excel's Data → Data Validation).
//
// Formulas in a rule are written for the first cell of its range, as in Excel: =B2>0 on B2:B50
// checks B7 against B7 when B7 is typed into. A bound can be a formula too (=TODAY(), =C2, =MaxQty).

import type { Sheet, DataValidation, Scalar, Value, CellAddr } from './types';
import { isError } from './types';
import { inRange } from './address';
import { parseInput, valueConfig } from './values';
import type { CalcEngine } from './calc';
import { Matrix, scalar } from './formula/evaluator';
import { shiftFormula, tokenize, isFormula } from './formula/parser';
import { formatValue } from './format';

export function validationAt(sheet: Sheet, r: number, c: number): DataValidation | undefined {
  const vs = sheet.validations;
  if (!vs?.length) return undefined;
  for (let i = vs.length - 1; i >= 0; i--) if (inRange(vs[i].range, r, c)) return vs[i];
  return undefined;
}

/** A rule's formula moved from the first cell of the range to (r, c): relative references follow the cell. */
export function ruleFormulaAt(v: DataValidation, formula: string, r: number, c: number): string {
  const f = formula.trim().startsWith('=') ? formula.trim() : '=' + formula.trim();
  return shiftFormula(f, r - v.range.r1, c - v.range.c1);
}

/** A literal for a value, to put in a formula in place of a cell. */
function literal(v: Scalar): string {
  if (v === null) return '""';
  if (typeof v === 'number') return String(v);
  if (typeof v === 'boolean') return v ? 'TRUE' : 'FALSE';
  return `"${String(v).replace(/"/g, '""')}"`;
}

/**
 * The formula with references to the cell being typed into replaced by the typed value, so a
 * custom rule checks the new entry rather than what the cell held before.
 */
export function withEntry(formula: string, r: number, c: number, value: Scalar): string {
  let toks;
  try { toks = tokenize(formula.slice(1)); } catch { return formula; }
  let out = '=';
  for (const t of toks) {
    const own = t.t === 'ref' && !t.ref.sheet && !t.ref.b && !t.ref.spill && t.ref.a.row === r && t.ref.a.col === c;
    out += own ? literal(value) : t.s;
  }
  return out;
}

/** Allowed values of a list rule (literal "a,b,c" or a range/table reference). */
export function listOptions(v: DataValidation, engine: CalcEngine, sheetId: string, r = v.range.r1, c = v.range.c1): string[] {
  if (v.rule.kind !== 'list') return [];
  const src = v.rule.source.trim();
  if (!src.startsWith('=')) return [...new Set(src.split(',').map(x => x.trim()).filter(Boolean))];
  const res = engine.evaluateFormula(ruleFormulaAt(v, src, r, c), sheetId, r, c);
  const vals: Value[] = res instanceof Matrix ? res.flat() : [scalar(res)];
  const out: string[] = [];
  for (const x of vals) {
    if (x === null || x === '' || isError(x)) continue;
    const t = formatValue(x).text;
    if (!out.includes(t)) out.push(t);
  }
  return out;
}

/** A bound of a rule: typed text ("10", "1/1/2026") or a formula worked out for the cell (=TODAY(), =C2). */
function bound(v: DataValidation, s: string | undefined, date: boolean, engine: CalcEngine, sheetId: string, r: number, c: number): number {
  if (s === undefined) return NaN;
  if (isFormula(s.trim())) {
    const x = scalar(engine.evaluateFormula(ruleFormulaAt(v, s, r, c), sheetId, r, c));
    if (typeof x === 'number') return x;
    if (typeof x === 'string') return bound(v, x, date, engine, sheetId, r, c);
    return NaN;
  }
  const p = parseInput(s, valueConfig.dateOrder).value;
  if (typeof p === 'number') return p;
  return date ? NaN : Number(s);
}

/**
 * Returns null when the value is allowed, otherwise a message. `entry` (default true) means the value
 * is being typed into (r, c), so a custom rule reads it in place of the cell; false checks what is there.
 */
export function checkValidation(v: DataValidation, value: Scalar, engine: CalcEngine, sheetId: string, r: number, c: number, entry = true): string | null {
  const fail = () => v.errorMessage || defaultMessage(v);
  if (value === null || value === '') return v.allowBlank ? null : fail();
  const rule = v.rule;
  if (rule.kind === 'list') {
    const opts = listOptions(v, engine, sheetId, r, c).map(o => o.toLowerCase());
    return opts.includes(formatValue(value).text.toLowerCase()) || opts.includes(String(value).toLowerCase()) ? null : fail();
  }
  if (rule.kind === 'custom') {
    const f = ruleFormulaAt(v, rule.formula, r, c);
    const res = scalar(engine.evaluateFormula(entry ? withEntry(f, r, c, value) : f, sheetId, r, c));
    return res === true || (typeof res === 'number' && res !== 0) ? null : fail();
  }
  let x: number;
  if (rule.kind === 'textLength') x = String(value).length;
  else if (typeof value === 'number') x = value;
  else return fail();
  if (rule.kind === 'whole' && !Number.isInteger(x)) return fail();
  const isDate = rule.kind === 'date' || rule.kind === 'time';
  const a = bound(v, rule.v1, isDate, engine, sheetId, r, c), b = bound(v, rule.v2, isDate, engine, sheetId, r, c);
  if (Number.isNaN(a) || ((rule.op === 'between' || rule.op === 'notBetween') && Number.isNaN(b))) return fail();
  const ok = (() => {
    switch (rule.op) {
      case 'between': return x >= Math.min(a, b) && x <= Math.max(a, b);
      case 'notBetween': return x < Math.min(a, b) || x > Math.max(a, b);
      case 'eq': return x === a;
      case 'neq': return x !== a;
      case 'gt': return x > a;
      case 'lt': return x < a;
      case 'gte': return x >= a;
      case 'lte': return x <= a;
    }
  })();
  return ok ? null : fail();
}

export function defaultMessage(v: DataValidation): string {
  const r = v.rule;
  if (r.kind === 'list') return 'Pick a value from the list.';
  if (r.kind === 'custom') return 'This value does not meet the rule for this cell.';
  const what = { whole: 'a whole number', decimal: 'a number', date: 'a date', time: 'a time', textLength: 'text whose length is' }[r.kind];
  const ops = { between: `between ${r.v1} and ${r.v2}`, notBetween: `not between ${r.v1} and ${r.v2}`, eq: `equal to ${r.v1}`, neq: `not equal to ${r.v1}`, gt: `greater than ${r.v1}`, lt: `less than ${r.v1}`, gte: `at least ${r.v1}`, lte: `at most ${r.v1}` };
  return `Enter ${what} ${ops[r.op]}.`;
}

/** How a broken rule is reported: Stop rejects, Warning asks to continue, Information only tells. */
export function errorStyleOf(v: DataValidation): 'stop' | 'warning' | 'information' {
  return v.errorStyle ?? (v.strict ? 'stop' : 'warning');
}

/**
 * Excel's Circle Invalid Data: the cells whose current value breaks their rule (pasted, filled, typed
 * before the rule existed, or changed by a formula). Stops after `limit` cells.
 */
export function invalidCells(sheet: Sheet, engine: CalcEngine, sheetId: string, limit = 2000): CellAddr[] {
  const out: CellAddr[] = [];
  const vs = sheet.validations ?? [];
  if (!vs.length) return out;
  const lastRow = sheet.rows.length - 1;
  for (let r = 0; r <= lastRow && out.length < limit; r++) {
    const row = sheet.rows[r];
    for (const v of vs) {
      if (r < v.range.r1 || r > v.range.r2) continue;
      for (let c = v.range.c1; c <= v.range.c2 && out.length < limit; c++) {
        if (validationAt(sheet, r, c) !== v) continue;          // a later rule over the cell wins
        const raw = row?.[c];
        if (raw === null || raw === undefined || raw === '') continue;   // like Excel, empty cells are not circled
        const val = isFormula(raw) ? scalar(engine.getValue(sheetId, r, c)) : (raw ?? null);
        if (isError(val)) { out.push({ r, c }); continue; }
        if (checkValidation(v, val as Scalar, engine, sheetId, r, c, false)) out.push({ r, c });
      }
    }
  }
  return out;
}
