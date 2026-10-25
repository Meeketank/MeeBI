// Formula explainer: breaks a formula into its parts, describes each in plain
// English and shows its current value (like Excel's Evaluate Formula, but all
// steps at once).

import type { Node, RefInfo, StructInfo } from './formula/parser';
import { parse, refToString, structToString } from './formula/parser';
import type { CalcEngine } from './calc';
import { Matrix, type Result } from './formula/evaluator';
import { isError, type Value } from './types';
import { FUNCTION_HELP } from './formula/help';
import { formatValue } from './format';
import { englishOf } from './explainEnglish';

export { formulaEnglish, daxEnglish, englishOf } from './explainEnglish';

export interface ExplainNode { text: string; what: string; value: string; error?: string; children: ExplainNode[]; /** this part read as plain English */ english?: string }

export function nodeToString(n: Node): string {
  switch (n.k) {
    case 'num': return String(n.v);
    case 'str': return `"${n.v.replace(/"/g, '""')}"`;
    case 'bool': return n.v ? 'TRUE' : 'FALSE';
    case 'err': return n.v;
    case 'empty': return '';
    case 'ref': return refToString(n.ref);
    case 'struct': return structToString(n.st);
    case 'name': return n.v;
    case 'call': return n.name === '#INVOKE' ? `${nodeToString(n.args[0])}(${n.args.slice(1).map(nodeToString).join(', ')})` : `${n.name}(${n.args.map(nodeToString).join(', ')})`;
    case 'un': return n.op + nodeToString(n.e);
    case 'pct': return nodeToString(n.e) + '%';
    case 'arr': return `{${n.rows.map(r => r.map(nodeToString).join(',')).join(';')}}`;
    case 'bin': {
      const wrap = (x: Node) => (x.k === 'bin' ? `(${nodeToString(x)})` : nodeToString(x));
      return `${wrap(n.l)}${n.op}${wrap(n.r)}`;
    }
  }
}

const OPS: Record<string, string> = {
  '+': 'adds', '-': 'subtracts', '*': 'multiplies', '/': 'divides', '^': 'raises to a power', '&': 'joins text',
  '=': 'checks whether the two sides are equal', '<>': 'checks whether the two sides differ', '<': 'checks less than', '>': 'checks greater than',
  '<=': 'checks less than or equal', '>=': 'checks greater than or equal',
};

export const ERROR_HELP: Record<string, string> = {
  '#DIV/0!': 'A number is divided by zero or an empty cell. Wrap the division in IFERROR() or DIVIDE().',
  '#N/A': 'A lookup did not find a match. Check spelling/extra spaces, or supply the "if not found" argument of XLOOKUP.',
  '#NAME?': 'A function, table or name is misspelled, or text is missing its quotes.',
  '#REF!': 'The formula refers to a cell, sheet, table or column that no longer exists.',
  '#VALUE!': 'An argument has the wrong type, often text where a number is expected.',
  '#NUM!': 'The calculation produced an invalid number (e.g. square root of a negative).',
  '#SPILL!': 'The result needs empty cells to spill into; clear the cells in the way.',
  '#CIRC!': 'The formula depends on its own result (circular reference).',
  '#CALC!': 'The calculation returned an empty array or was too deeply nested.',
};

function describeRef(ref: RefInfo): string {
  const a = ref.a, b = ref.b;
  const where = ref.sheet ? ` on sheet ${ref.sheet}` : '';
  if (a.row === undefined) return `whole column${b ? 's' : ''} ${refToString({ ...ref, sheet: undefined })}${where}`;
  if (a.col === undefined) return `whole row${b ? 's' : ''} ${refToString({ ...ref, sheet: undefined })}${where}`;
  if (!b) return `cell ${refToString({ ...ref, sheet: undefined })}${where}`;
  const n = (Math.abs((b.row ?? 0) - a.row) + 1) * (Math.abs((b.col ?? 0) - a.col) + 1);
  return `range ${refToString({ ...ref, sheet: undefined })}${where} (${n.toLocaleString()} cells)`;
}

function describeStruct(st: StructInfo): string {
  const t = st.table ? `table ${st.table}` : 'this table';
  if (st.thisRow) return st.cols ? `this row's ${st.cols[0]}` : 'this row';
  if (!st.cols) return `all data in ${t}`;
  return `column ${st.cols[0]}${st.cols[1] ? `…${st.cols[1]}` : ''} of ${t}`;
}

function summarize(r: Result): { value: string; error?: string } {
  if (r instanceof Matrix) {
    const vals = r.flat();
    const nums = vals.filter((v): v is number => typeof v === 'number');
    const err = vals.find(isError);
    const size = `${r.h}×${r.w} array`;
    if (err) return { value: `${size} containing ${err.code}`, error: err.code };
    if (r.h * r.w === 1) return summarize(vals[0]);
    const preview = vals.slice(0, 4).map(v => formatValue(v).text || '∅').join(', ');
    return { value: `${size}: ${preview}${vals.length > 4 ? ', …' : ''}${nums.length ? ` (sum ${formatValue(nums.reduce((a, b) => a + b, 0), '#,##0.##').text})` : ''}` };
  }
  const v = r as Value;
  if (isError(v)) return { value: v.code, error: v.code };
  if (v === null) return { value: '(empty)' };
  if (typeof v === 'string') return { value: `"${v}"` };
  return { value: formatValue(v, typeof v === 'number' && !Number.isInteger(v) ? '#,##0.######' : undefined).text };
}

export function explainFormula(formula: string, engine: CalcEngine, sid: string, r: number, c: number): ExplainNode | { error: string } {
  let ast: Node;
  try { ast = parse(formula.replace(/^=/, '')); } catch (e) { return { error: (e as Error).message }; }
  const walk = (n: Node): ExplainNode => {
    const text = nodeToString(n);
    const res = n.k === 'empty' ? null : engine.evaluateFormula('=' + text, sid, r, c);
    const { value, error } = summarize(res);
    let what = '';
    let children: ExplainNode[] = [];
    switch (n.k) {
      case 'num': what = 'a number'; break;
      case 'str': what = 'text'; break;
      case 'bool': what = 'a logical value'; break;
      case 'err': what = 'an error value'; break;
      case 'empty': what = 'an omitted argument'; break;
      case 'ref': what = describeRef(n.ref); break;
      case 'struct': what = describeStruct(n.st); break;
      case 'name': what = `the name "${n.v}"`; break;
      case 'arr': what = 'an array constant'; break;
      case 'call': {
        const h = FUNCTION_HELP[n.name];
        what = `${n.name}: ${h ? h.desc : 'Excel function'}`;
        children = n.args.map(walk);
        break;
      }
      case 'bin': what = `${OPS[n.op] ?? n.op} the left and right parts`; children = [walk(n.l), walk(n.r)]; break;
      case 'un': what = n.op === '-' ? 'negates the value' : 'the value'; children = [walk(n.e)]; break;
      case 'pct': what = 'divides by 100 (percent)'; children = [walk(n.e)]; break;
    }
    const english = n.k === 'call' || n.k === 'bin' ? englishOf(n) : undefined;
    return { text, what, value, error, children, ...(english ? { english } : {}) };
  };
  return walk(ast);
}
