// Formula error fixer and plain-English reading of a formula, built on MeeBI's
// own formula engine (no AI service). Each suggested fix is a rewritten
// formula that was actually calculated in the cell's place and came out
// without an error, so nothing is offered that doesn't work.

import type { Node } from './formula/parser';
import { parse, refToString, structToString } from './formula/parser';
import type { CalcEngine } from './calc';
import { Matrix, type Result } from './formula/evaluator';
import { isError, type Value } from './types';
import { FUNCTION_HELP } from './formula/help';
import { nodeToString } from './explain';
import { formatValue } from './format';

export interface FormulaFix {
  formula: string;
  title: string;
  why: string;
  /** the value the cell would show */
  value: string;
  /** a real repair (true) or only hiding the error (false) */
  repair: boolean;
}

export interface FixContext { sheets: string[]; names: string[]; tables: { name: string; columns: string[] }[] }

const errorOf = (r: Result): string | null => {
  if (r instanceof Matrix) { const e = r.flat().find(isError); return e ? e.code : null; }
  return isError(r as Value) ? (r as { code: string }).code : null;
};

const show = (r: Result): string => {
  if (r instanceof Matrix) return r.h * r.w === 1 ? show(r.flat()[0]) : `${r.h}×${r.w} array`;
  const v = r as Value;
  if (v === null) return '(blank)';
  if (typeof v === 'string') return v === '' ? '(blank)' : `"${v}"`;
  return formatValue(v, typeof v === 'number' && !Number.isInteger(v) ? '#,##0.####' : undefined).text;
};

export function editDistance(a: string, b: string): number {
  a = a.toLowerCase(); b = b.toLowerCase();
  const d = Array.from({ length: b.length + 1 }, (_, i) => i);
  for (let i = 1; i <= a.length; i++) {
    let prev = d[0]; d[0] = i;
    for (let j = 1; j <= b.length; j++) {
      const t = d[j];
      d[j] = Math.min(d[j] + 1, d[j - 1] + 1, prev + (a[i - 1] === b[j - 1] ? 0 : 1));
      prev = t;
    }
  }
  return d[b.length];
}

/** The closest known word to a misspelled one, when it is close enough to be a typo. */
export function closest(word: string, known: string[]): string | null {
  let best: string | null = null, bd = Infinity;
  for (const k of known) {
    if (k.toLowerCase() === word.toLowerCase()) return k;
    const dd = editDistance(word, k);
    if (dd < bd) { bd = dd; best = k; }
  }
  const limit = word.length <= 4 ? 1 : word.length <= 8 ? 2 : 3;
  return best && bd <= limit ? best : null;
}

/** Every copy of the tree with one node replaced by each of its alternatives. */
function variants(root: Node, alt: (n: Node, parent: Node | null) => { node: Node; title: string; why: string; repair?: boolean }[]) {
  const out: { tree: Node; title: string; why: string; repair: boolean }[] = [];
  const walk = (n: Node, parent: Node | null, rebuild: (x: Node) => Node) => {
    for (const a of alt(n, parent)) out.push({ tree: rebuild(a.node), title: a.title, why: a.why, repair: a.repair !== false });
    switch (n.k) {
      case 'call': n.args.forEach((x, i) => walk(x, n, y => rebuild({ ...n, args: n.args.map((z, j) => (j === i ? y : z)) }))); break;
      case 'bin': walk(n.l, n, y => rebuild({ ...n, l: y })); walk(n.r, n, y => rebuild({ ...n, r: y })); break;
      case 'un': case 'pct': walk(n.e, n, y => rebuild({ ...n, e: y })); break;
      default: break;
    }
  };
  walk(root, null, x => x);
  return out;
}

const LOOKUPS = new Set(['VLOOKUP', 'HLOOKUP', 'XLOOKUP', 'MATCH', 'XMATCH', 'LOOKUP']);
const call = (name: string, ...args: Node[]): Node => ({ k: 'call', name, args });
const str = (v: string): Node => ({ k: 'str', v });
const num = (v: number): Node => ({ k: 'num', v });

export function suggestFixes(formula: string, engine: CalcEngine, sid: string, r: number, c: number, ctx: FixContext): FormulaFix[] {
  let ast: Node;
  try { ast = parse(formula.replace(/^=/, '')); } catch { return []; }
  let current: string | null;
  try { current = errorOf(engine.evaluateFormula(formula.startsWith('=') ? formula : '=' + formula, sid, r, c)); } catch { current = '#REF!'; }
  if (!current) return [];
  const known = Object.keys(FUNCTION_HELP);
  const tables = ctx.tables.map(t => t.name);

  const cands = variants(ast, (n, parent) => {
    const out: { node: Node; title: string; why: string; repair?: boolean }[] = [];
    if (n.k === 'call' && n.name !== '#INVOKE' && !FUNCTION_HELP[n.name.toUpperCase()]) {
      const fix = closest(n.name, known);
      if (fix) out.push({ node: { ...n, name: fix }, title: `Use ${fix} instead of ${n.name}`, why: `There is no function called ${n.name}; ${fix} is the closest one.` });
    }
    if (n.k === 'name' && !ctx.names.some(x => x.toLowerCase() === n.v.toLowerCase())) {
      const fix = closest(n.v, [...ctx.names, ...tables]);
      if (fix) out.push({ node: { k: 'name', v: fix }, title: `Use the name ${fix}`, why: `${n.v} isn't defined; ${fix} is.` });
      out.push({ node: str(n.v), title: `Treat ${n.v} as text`, why: 'Text in a formula needs quotes around it.' });
    }
    if (n.k === 'ref' && n.ref.sheet && !ctx.sheets.some(s => s.toLowerCase() === n.ref.sheet!.toLowerCase())) {
      const fix = closest(n.ref.sheet, ctx.sheets);
      if (fix) out.push({ node: { k: 'ref', ref: { ...n.ref, sheet: fix } }, title: `Point to sheet ${fix}`, why: `There is no sheet called ${n.ref.sheet}.` });
    }
    if (n.k === 'struct' && n.st.table && !tables.some(t => t.toLowerCase() === n.st.table!.toLowerCase())) {
      const fix = closest(n.st.table, tables);
      if (fix) out.push({ node: { k: 'struct', st: { ...n.st, table: fix } }, title: `Use table ${fix}`, why: `There is no table called ${n.st.table}.` });
    }
    if (n.k === 'struct' && n.st.cols) {
      const t = ctx.tables.find(x => x.name.toLowerCase() === (n.st.table ?? '').toLowerCase());
      const col = n.st.cols[0];
      if (t && !t.columns.some(x => x.toLowerCase() === col.toLowerCase())) {
        const fix = closest(col, t.columns);
        if (fix) out.push({ node: { k: 'struct', st: { ...n.st, cols: [fix, n.st.cols[1]] } }, title: `Use column ${fix}`, why: `${t.name} has no column called ${col}.` });
      }
    }
    // a deleted cell (#REF!) inside a list of arguments or a sum: leave it out
    if (n.k === 'call' && n.args.some(a => a.k === 'err' && a.v === '#REF!') && n.args.length > 1) {
      const kept = n.args.filter(a => !(a.k === 'err' && a.v === '#REF!'));
      if (kept.length) out.push({ node: { ...n, args: kept }, title: 'Leave out the deleted cell', why: 'One of the cells this formula used was deleted, so its reference became #REF!.' });
    }
    if (n.k === 'bin' && ['+', '-'].includes(n.op) && (n.r.k === 'err' && n.r.v === '#REF!')) out.push({ node: n.l, title: 'Leave out the deleted cell', why: 'One of the cells this formula used was deleted.' });
    if (n.k === 'bin' && n.op === '+' && (n.l.k === 'err' && n.l.v === '#REF!')) out.push({ node: n.r, title: 'Leave out the deleted cell', why: 'One of the cells this formula used was deleted.' });
    // dividing by zero or an empty cell
    if (n.k === 'bin' && n.op === '/') {
      const simple = n.r.k === 'ref' || n.r.k === 'num' || n.r.k === 'struct' || n.r.k === 'name';
      out.push({
        node: simple ? call('IF', { k: 'bin', op: '=', l: n.r, r: num(0) }, num(0), n) : call('IFERROR', n, num(0)),
        title: 'Show 0 when dividing by zero', why: `${nodeToString(n.r)} is zero or empty in this row.`, repair: false,
      });
    }
    // text where a number is needed: SUM skips text, VALUE() reads numbers typed as text
    if (n.k === 'bin' && ['+', '-', '*', '/'].includes(n.op)) {
      for (const side of ['l', 'r'] as const) {
        const x = n[side];
        if (x.k === 'ref' || x.k === 'struct') out.push({ node: { ...n, [side]: call('VALUE', x) } as Node, title: `Read ${nodeToString(x)} as a number`, why: `${nodeToString(x)} holds a number stored as text.` });
      }
      if (n.op === '+' && parent?.k !== 'bin') {
        const parts: Node[] = [];
        const flat = (m: Node) => { if (m.k === 'bin' && m.op === '+') { flat(m.l); flat(m.r); } else parts.push(m); };
        flat(n);
        if (parts.length >= 2) out.push({ node: call('SUM', ...parts), title: 'Add up with SUM, which skips text', why: 'One of the cells holds text, and + can only add numbers.' });
      }
    }
    // a lookup that finds nothing
    if (n.k === 'call' && LOOKUPS.has(n.name.toUpperCase()) && n.args.length >= 2) {
      const key = n.args[0];
      out.push({ node: { ...n, args: [call('TRIM', key), ...n.args.slice(1)] }, title: 'Ignore extra spaces in the value looked up', why: `${nodeToString(key)} has spaces before or after it, so it never matches exactly.` });
      out.push({ node: { ...n, args: [call('VALUE', key), ...n.args.slice(1)] }, title: 'Look it up as a number', why: `${nodeToString(key)} is text but the list holds numbers.` });
      out.push({ node: { ...n, args: [{ k: 'bin', op: '&', l: key, r: str('') }, ...n.args.slice(1)] }, title: 'Look it up as text', why: `${nodeToString(key)} is a number but the list holds text.` });
      if (n.name.toUpperCase() === 'VLOOKUP' && n.args.length === 3) out.push({ node: { ...n, args: [...n.args, { k: 'bool', v: false }] }, title: 'Look for an exact match', why: 'Without the last argument VLOOKUP expects a sorted list and finds near matches.' });
      if (n.name.toUpperCase() === 'XLOOKUP' && n.args.length === 3) out.push({ node: { ...n, args: [...n.args, str('Not found')] }, title: 'Say "Not found" when there is no match', why: 'XLOOKUP takes a value to show when nothing matches.', repair: false });
    }
    return out;
  });

  const seen = new Set<string>([nodeToString(ast)]);
  const fixes: FormulaFix[] = [];
  const tryOne = (tree: Node, title: string, why: string, repair: boolean) => {
    const text = '=' + nodeToString(tree);
    if (seen.has(text)) return;
    seen.add(text);
    let res: Result;
    try { res = engine.evaluateFormula(text, sid, r, c); } catch { return; }
    if (errorOf(res)) return;
    fixes.push({ formula: text, title, why, value: show(res), repair });
  };
  // real repairs first, then the ones that only hide the error
  for (const k of cands.filter(x => x.repair)) tryOne(k.tree, k.title, k.why, true);
  if (current === '#N/A') tryOne(call('IFNA', ast, str('Not found')), 'Show "Not found" instead of #N/A', 'The value looked up is not in the list.', false);
  for (const k of cands.filter(x => !x.repair)) tryOne(k.tree, k.title, k.why, false);
  tryOne(call('IFERROR', ast, str('')), 'Hide the error (show a blank)', 'Keeps the formula as it is and shows a blank cell whenever it fails.', false);
  return fixes.slice(0, 6);
}

// ── Reading a formula in plain English ────────────────────────────────────

const CMP: Record<string, string> = { '=': 'is', '<>': 'is not', '>': 'is more than', '<': 'is less than', '>=': 'is at least', '<=': 'is at most' };
const ARITH: Record<string, string> = { '+': 'plus', '-': 'minus', '*': 'times', '/': 'divided by', '^': 'to the power of', '&': 'followed by' };

function criterion(n: Node): string {
  if (n.k === 'str') {
    const m = /^(>=|<=|<>|>|<|=)(.*)$/.exec(n.v);
    if (m) return `${CMP[m[1]]} ${m[2]}`;
    if (/[*?]/.test(n.v)) return `matches "${n.v}"`;
    return `is "${n.v}"`;
  }
  if (n.k === 'bin' && n.op === '&' && n.l.k === 'str' && /^(>=|<=|<>|>|<|=)$/.test(n.l.v)) return `${CMP[n.l.v]} ${say(n.r)}`;
  return `is ${say(n)}`;
}

function list(parts: string[], last = 'and'): string {
  return parts.length <= 1 ? parts.join('') : `${parts.slice(0, -1).join(', ')} ${last} ${parts[parts.length - 1]}`;
}

function say(n: Node): string {
  switch (n.k) {
    case 'num': return String(n.v);
    case 'str': return n.v === '' ? 'a blank' : `"${n.v}"`;
    case 'bool': return n.v ? 'TRUE' : 'FALSE';
    case 'err': return n.v === '#REF!' ? 'a deleted cell (#REF!)' : n.v;
    case 'empty': return 'nothing';
    case 'ref': return refToString(n.ref);
    case 'struct': return n.st.thisRow && n.st.cols ? `this row's ${n.st.cols[0]}` : n.st.cols ? `the ${n.st.cols[0]} column${n.st.table ? ` of ${n.st.table}` : ''}` : structToString(n.st);
    case 'name': return n.v;
    case 'arr': return 'a list of values';
    case 'pct': return `${say(n.e)}%`;
    case 'un': return n.op === '-' ? `minus ${say(n.e)}` : say(n.e);
    case 'bin': {
      if (CMP[n.op]) return `${say(n.l)} ${CMP[n.op]} ${say(n.r)}`;
      const wrap = (x: Node) => (x.k === 'bin' && !CMP[x.op] && x.op !== n.op ? `(${say(x)})` : say(x));
      return `${wrap(n.l)} ${ARITH[n.op] ?? n.op} ${wrap(n.r)}`;
    }
    case 'call': return sayCall(n.name.toUpperCase(), n.args);
  }
}

function pairs(args: Node[]): string[] {
  const out: string[] = [];
  for (let i = 0; i + 1 < args.length; i += 2) out.push(`${say(args[i])} ${criterion(args[i + 1])}`);
  return out;
}

function sayCall(name: string, a: Node[]): string {
  const all = a.map(say);
  const of = list(all);
  switch (name) {
    case 'SUM': return `the total of ${of}`;
    case 'AVERAGE': return `the average of ${of}`;
    case 'MEDIAN': return `the middle value of ${of}`;
    case 'COUNT': return `how many numbers are in ${of}`;
    case 'COUNTA': return `how many cells are filled in ${of}`;
    case 'COUNTBLANK': return `how many cells are empty in ${of}`;
    case 'MIN': return `the smallest value in ${of}`;
    case 'MAX': return `the largest value in ${of}`;
    case 'ABS': return `${all[0]} without its minus sign`;
    case 'ROUND': return `${all[0]} rounded to ${all[1] ?? 0} decimal place${all[1] === '1' ? '' : 's'}`;
    case 'ROUNDUP': return `${all[0]} rounded up to ${all[1] ?? 0} decimal places`;
    case 'ROUNDDOWN': return `${all[0]} rounded down to ${all[1] ?? 0} decimal places`;
    case 'IF': return `if ${all[0]}, ${all[1] ?? 'TRUE'}, otherwise ${all[2] ?? 'FALSE'}`;
    case 'IFS': return pairs(a).map((p, i) => `${i ? 'else if' : 'if'} ${p.replace(/ is "?TRUE"?$/, '')}`).join('; ');
    case 'IFERROR': return `${all[0]}, or ${all[1]} if that gives an error`;
    case 'IFNA': return `${all[0]}, or ${all[1]} if it is not found`;
    case 'AND': return list(all, 'and');
    case 'OR': return list(all, 'or');
    case 'NOT': return `not (${all[0]})`;
    case 'SUMIF': return `the total of ${all[2] ?? all[0]} where ${all[0]} ${criterion(a[1])}`;
    case 'COUNTIF': return `how many times ${all[0]} ${criterion(a[1])}`;
    case 'AVERAGEIF': return `the average of ${all[2] ?? all[0]} where ${all[0]} ${criterion(a[1])}`;
    case 'SUMIFS': return `the total of ${all[0]} where ${list(pairs(a.slice(1)))}`;
    case 'AVERAGEIFS': return `the average of ${all[0]} where ${list(pairs(a.slice(1)))}`;
    case 'MAXIFS': return `the largest ${all[0]} where ${list(pairs(a.slice(1)))}`;
    case 'MINIFS': return `the smallest ${all[0]} where ${list(pairs(a.slice(1)))}`;
    case 'COUNTIFS': return `how many rows have ${list(pairs(a))}`;
    case 'VLOOKUP': return `${all[0]} looked up in the first column of ${all[1]}, giving column ${all[2]} of the matching row${a[3] && (a[3].k === 'bool' ? !a[3].v : a[3].k === 'num' && a[3].v === 0) ? ' (exact match)' : ' (nearest match)'}`;
    case 'HLOOKUP': return `${all[0]} looked up in the top row of ${all[1]}, giving row ${all[2]} of the matching column`;
    case 'XLOOKUP': return `${all[0]} found in ${all[1]}, giving the matching value from ${all[2]}${all[3] ? `, or ${all[3]} when there is no match` : ''}`;
    case 'MATCH': case 'XMATCH': return `the position of ${all[0]} in ${all[1]}`;
    case 'INDEX': {
      const m = a[1];
      if (m && m.k === 'call' && ['MATCH', 'XMATCH'].includes(m.name.toUpperCase())) return `the value in ${all[0]} on the row where ${say(m.args[1])} matches ${say(m.args[0])}`;
      return `the value in ${all[0]} at row ${all[1]}${all[2] ? `, column ${all[2]}` : ''}`;
    }
    case 'CONCAT': case 'CONCATENATE': return `${list(all)} joined together`;
    case 'TEXTJOIN': return `${list(all.slice(2))} joined with ${all[0]} between them`;
    case 'TEXT': return `${all[0]} written in the format ${all[1]}`;
    case 'LEFT': return `the first ${all[1] ?? 1} character${all[1] === '1' || !all[1] ? '' : 's'} of ${all[0]}`;
    case 'RIGHT': return `the last ${all[1] ?? 1} character${all[1] === '1' || !all[1] ? '' : 's'} of ${all[0]}`;
    case 'MID': return `${all[2]} characters of ${all[0]} starting at character ${all[1]}`;
    case 'LEN': return `the number of characters in ${all[0]}`;
    case 'TRIM': return `${all[0]} without extra spaces`;
    case 'UPPER': return `${all[0]} in capitals`;
    case 'LOWER': return `${all[0]} in small letters`;
    case 'PROPER': return `${all[0]} with each word capitalised`;
    case 'VALUE': return `${all[0]} read as a number`;
    case 'TODAY': return "today's date";
    case 'NOW': return 'the date and time now';
    case 'YEAR': return `the year of ${all[0]}`;
    case 'MONTH': return `the month of ${all[0]}`;
    case 'DAY': return `the day of ${all[0]}`;
    case 'DATE': return `the date ${all[2]}-${all[1]}-${all[0]}`;
    case 'EOMONTH': return `the last day of the month ${all[1]} month${all[1] === '1' ? '' : 's'} after ${all[0]}`;
    case 'EDATE': return `${all[0]} moved by ${all[1]} months`;
    case 'DATEDIF': return `the time between ${all[0]} and ${all[1]} in ${all[2]?.replace(/"/g, '') === 'd' ? 'days' : all[2]?.replace(/"/g, '') === 'm' ? 'months' : 'years'}`;
    case 'NETWORKDAYS': return `the working days from ${all[0]} to ${all[1]}`;
    case 'UNIQUE': return `the distinct values of ${all[0]}`;
    case 'SORT': return `${all[0]} sorted`;
    case 'FILTER': return `the rows of ${all[0]} where ${all[1]}`;
    case 'SUMPRODUCT': return `the sum of ${list(all)} multiplied together row by row`;
    case 'PMT': return `the payment per period on a loan of ${all[2]} at ${all[0]} interest over ${all[1]} periods`;
    case 'NPV': return `the net present value of ${list(all.slice(1))} at a rate of ${all[0]}`;
    default: {
      const h = FUNCTION_HELP[name];
      return h ? `${name} (${h.desc.replace(/\.$/, '').toLowerCase()}) of ${of}` : `${name} of ${of}`;
    }
  }
}

/** One plain-English sentence saying what a formula works out. */
export function describeFormula(formula: string): string | null {
  let ast: Node;
  try { ast = parse(formula.replace(/^=/, '')); } catch { return null; }
  const text = say(ast);
  const lead = ast.k === 'call' && ['IF', 'IFS'].includes(ast.name.toUpperCase()) ? 'This formula says: ' : 'This formula works out ';
  return `${lead}${text}.`;
}
