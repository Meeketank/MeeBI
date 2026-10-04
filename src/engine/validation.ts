// Data validation (Excel's Data → Data Validation).

import type { Sheet, DataValidation, Scalar, Value } from './types';
import { isError } from './types';
import { inRange } from './address';
import { parseInput, valueConfig } from './values';
import type { CalcEngine } from './calc';
import { Matrix, scalar } from './formula/evaluator';
import { formatValue } from './format';

export function validationAt(sheet: Sheet, r: number, c: number): DataValidation | undefined {
  const vs = sheet.validations;
  if (!vs?.length) return undefined;
  for (let i = vs.length - 1; i >= 0; i--) if (inRange(vs[i].range, r, c)) return vs[i];
  return undefined;
}

/** Allowed values of a list rule (literal "a,b,c" or a range/table reference). */
export function listOptions(v: DataValidation, engine: CalcEngine, sheetId: string, r = 0, c = 0): string[] {
  if (v.rule.kind !== 'list') return [];
  const src = v.rule.source.trim();
  if (!src.startsWith('=')) return [...new Set(src.split(',').map(x => x.trim()).filter(Boolean))];
  const res = engine.evaluateFormula(src, sheetId, r, c);
  const vals: Value[] = res instanceof Matrix ? res.flat() : [scalar(res)];
  const out: string[] = [];
  for (const x of vals) {
    if (x === null || x === '' || isError(x)) continue;
    const t = formatValue(x).text;
    if (!out.includes(t)) out.push(t);
  }
  return out;
}

function num(s: string | undefined, date: boolean): number {
  if (s === undefined) return NaN;
  const p = parseInput(s, valueConfig.dateOrder).value;
  if (typeof p === 'number') return p;
  return date ? NaN : Number(s);
}

/** Returns null when the value is allowed, otherwise a message. */
export function checkValidation(v: DataValidation, value: Scalar, engine: CalcEngine, sheetId: string, r: number, c: number): string | null {
  const fail = () => v.errorMessage || defaultMessage(v);
  if (value === null || value === '') return v.allowBlank ? null : fail();
  const rule = v.rule;
  if (rule.kind === 'list') {
    const opts = listOptions(v, engine, sheetId, r, c).map(o => o.toLowerCase());
    return opts.includes(formatValue(value).text.toLowerCase()) || opts.includes(String(value).toLowerCase()) ? null : fail();
  }
  if (rule.kind === 'custom') {
    const res = scalar(engine.evaluateFormula(rule.formula, sheetId, r, c));
    return res === true || (typeof res === 'number' && res !== 0) ? null : fail();
  }
  let x: number;
  if (rule.kind === 'textLength') x = String(value).length;
  else if (typeof value === 'number') x = value;
  else return fail();
  if (rule.kind === 'whole' && !Number.isInteger(x)) return fail();
  const isDate = rule.kind === 'date' || rule.kind === 'time';
  const a = num(rule.v1, isDate), b = num(rule.v2, isDate);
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
