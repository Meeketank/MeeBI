// Formulas and DAX in plain English, read from the parsed formula (not from
// patterns over the text), so any nesting reads naturally:
//
//   DIVIDE(CALCULATE(SUM(Sales[Sales]), Sales[Region] = "East"), CALCULATE(SUM(Sales[Sales]), ALL(Sales[Region])))
//   Sum of Sales where Region is East, divided by sum of Sales across all regions.
//
// Every function in the help data has a reading. The common ones have their
// own wording; the rest are read from their help description with each
// argument named after its place in the signature.

import { parse, refToString, type Node, type RefInfo } from './formula/parser';
import { FUNCTION_HELP } from './formula/help';
import { DAX_HELP } from './formula/help-dax';
import { daxToFormula } from './dax';
import { colToLetters } from './address';

export interface EnglishOptions {
  /** read as DAX: Table[Column] is a column, [Name] a measure, TRUE() a value */
  dax?: boolean;
  /** names of measures, so [Total Sales] reads as the measure rather than a column */
  isMeasure?: (name: string) => boolean;
}

type Ctx = EnglishOptions & { vars: Set<string> };

const CMP: Record<string, string> = { '=': 'is', '<>': 'is not', '>': 'is more than', '<': 'is less than', '>=': 'is at least', '<=': 'is at most' };
const ARITH: Record<string, string> = { '+': 'plus', '-': 'minus', '*': 'times', '/': 'divided by', '^': 'to the power of', '&': 'followed by' };
const PREC: Record<string, number> = { '||': 1, '&&': 2, '=': 3, '<>': 3, '<': 3, '>': 3, '<=': 3, '>=': 3, IN: 3, '&': 4, '+': 5, '-': 5, '*': 6, '/': 6, '^': 7 };

const DAX_DESC: Record<string, string> = Object.fromEntries(DAX_HELP.map(([n, , d]) => [n, d]));

export function list(parts: string[], last = 'and'): string {
  const xs = parts.filter(Boolean);
  return xs.length <= 1 ? xs.join('') : `${xs.slice(0, -1).join(', ')} ${last} ${xs[xs.length - 1]}`;
}

/** "Region" to "regions", "Category" to "categories", for "across all regions". */
export function plural(word: string): string {
  const w = word.trim();
  const lower = /^[A-Z][a-z]+(\s[A-Za-z]+)*$/.test(w) ? w.toLowerCase() : w;
  if (/(s|x|z|ch|sh)$/i.test(lower)) return /ss$|x$|z$|ch$|sh$/i.test(lower) ? lower + 'es' : lower;
  if (/[^aeiou]y$/i.test(lower)) return lower.slice(0, -1) + 'ies';
  return lower + 's';
}

const cap = (s: string) => (s ? s[0].toUpperCase() + s.slice(1) : s);
const plainWord = (s: string) => /^[\p{L}\p{N} .,'&/()-]+$/u.test(s) && s.trim() === s && s !== '';

function describeRef(ref: RefInfo): string {
  const where = ref.sheet ? ` on sheet ${ref.sheet}` : '';
  const plain = refToString({ ...ref, sheet: undefined }).replace(/\$/g, '');
  if (ref.spill) return `the results spilling from ${plain.replace('#', '')}${where}`;
  if (ref.a.row === undefined) {
    const a = colToLetters(ref.a.col ?? 0), b = ref.b?.col !== undefined ? colToLetters(ref.b.col) : a;
    return a === b ? `column ${a}${where}` : `columns ${a} to ${b}${where}`;
  }
  if (ref.a.col === undefined) {
    const a = ref.a.row + 1, b = ref.b?.row !== undefined ? ref.b.row + 1 : a;
    return a === b ? `row ${a}${where}` : `rows ${a} to ${b}${where}`;
  }
  return ref.b ? `cells ${plain}${where}` : `${plain}${where}`;
}

/** A column or a measure, as a person would name it. */
function sayStruct(n: Extract<Node, { k: 'struct' }>, c: Ctx): string {
  const st = n.st;
  if (st.thisRow) return st.cols ? `this row's ${st.cols[0]}` : 'this row';
  if (!st.cols) return st.spec === 'headers' ? `the headings of ${st.table ?? 'this table'}` : st.table ?? 'this table';
  const col = st.cols[1] ? `${st.cols[0]} to ${st.cols[1]}` : st.cols[0];
  if (!st.table && c.dax && (c.isMeasure?.(st.cols[0]) ?? true)) return col;
  if (!st.table && c.dax) return `this row's ${col}`;
  return col;
}

/** The column name of a column node, or null. */
function colName(n: Node): string | null {
  return n.k === 'struct' && n.st.cols ? n.st.cols[0] : null;
}
const tableName = (n: Node): string | null => (n.k === 'name' ? n.v : n.k === 'struct' && !n.st.cols && n.st.table ? n.st.table : null);

/** A value inside a sentence: text loses its quotes when it is a plain word. */
function sayValue(n: Node, c: Ctx): string {
  if (n.k === 'str' && plainWord(n.v)) return n.v;
  return say(n, c);
}

/** An Excel criterion ("East", ">=10", "<>"&B2, "a*") said after the range: "is East", "is at least 10". */
function criterion(n: Node, c: Ctx): string {
  if (n.k === 'str') {
    const m = /^(>=|<=|<>|>|<|=)(.*)$/.exec(n.v);
    if (m) return m[2] === '' ? (m[1] === '<>' ? 'is not blank' : 'is blank') : `${CMP[m[1]]} ${m[2]}`;
    if (/^\*[^*?]+\*$/.test(n.v)) return `contains ${n.v.slice(1, -1)}`;
    if (/^[^*?]+\*$/.test(n.v)) return `starts with ${n.v.slice(0, -1)}`;
    if (/^\*[^*?]+$/.test(n.v)) return `ends with ${n.v.slice(1)}`;
    if (/[*?]/.test(n.v)) return `matches the pattern "${n.v}"`;
    return n.v === '' ? 'is blank' : `is ${sayValue(n, c)}`;
  }
  if (n.k === 'bin' && n.op === '&' && n.l.k === 'str' && /^(>=|<=|<>|>|<|=)$/.test(n.l.v)) return `${CMP[n.l.v]} ${say(n.r, c)}`;
  return `is ${say(n, c)}`;
}

function pairs(args: Node[], c: Ctx): string[] {
  const out: string[] = [];
  for (let i = 0; i + 1 < args.length; i += 2) out.push(`${say(args[i], c)} ${criterion(args[i + 1], c)}`);
  return out;
}

/** Wrap a part in brackets when leaving them out would change the meaning. */
function part(n: Node, parentPrec: number, c: Ctx, right = false): string {
  const s = say(n, c);
  if (n.k === 'bin' && !CMP[n.op] && n.op !== '&&' && n.op !== '||') {
    const p = PREC[n.op] ?? 9;
    if (p < parentPrec || (right && p === parentPrec && (n.op === '-' || n.op === '/'))) return `(${s})`;
  }
  return s;
}

const isTrue = (n: Node | undefined) => !!n && ((n.k === 'bool' && n.v) || (n.k === 'call' && n.name.toUpperCase() === 'TRUE' && !n.args.length));
const isZero = (n: Node | undefined) => !!n && ((n.k === 'num' && n.v === 0) || (n.k === 'bool' && !n.v));
const num = (n: Node | undefined) => (n && n.k === 'num' ? n.v : n && n.k === 'un' && n.op === '-' && n.e.k === 'num' ? -n.e.v : undefined);
const word = (n: Node | undefined) => (n && (n.k === 'name' || n.k === 'str') ? String(n.v).toUpperCase() : '');
const s1 = (n: number | undefined, unit: string) => `${n === undefined ? 'some' : Math.abs(n)} ${unit}${Math.abs(n ?? 2) === 1 ? '' : 's'}`;

// ── DAX filter arguments of CALCULATE ───────────────────────────────────
/** One CALCULATE filter: a condition ("Region is East") or a change to the filters ("across all regions"). */
function filterArg(n: Node, c: Ctx): { cond?: string; mod?: string } {
  if (n.k === 'call') {
    const f = n.name.toUpperCase(), a = n.args;
    const col0 = a[0] ? colName(a[0]) : null;
    switch (f) {
      case 'ALL': case 'REMOVEFILTERS': case 'ALLNOBLANKROW': case 'ALLCROSSFILTERED':
        if (!a.length) return { mod: 'ignoring every filter' };
        if (a.every(x => colName(x))) return { mod: `across all ${list(a.map(x => plural(colName(x)!)))}` };
        return { mod: `ignoring the filters on ${list(a.map(x => say(x, c)))}` };
      case 'ALLSELECTED': return { mod: a.length ? `across all selected ${list(a.map(x => plural(colName(x) ?? say(x, c))))}` : 'within what is selected on the page' };
      case 'ALLEXCEPT': return { mod: `ignoring the filters on ${say(a[0], c)} except ${list(a.slice(1).map(x => say(x, c)))}` };
      case 'KEEPFILTERS': { const r = filterArg(a[0], c); return r.cond ? { cond: `${r.cond} (on top of the filters already there)` } : r; }
      case 'USERELATIONSHIP': return { mod: `using the relationship between ${say(a[0], c)} and ${say(a[1], c)}` };
      case 'CROSSFILTER': return { mod: `with the relationship between ${say(a[0], c)} and ${say(a[1], c)} set to ${word(a[2]).toLowerCase() === 'none' ? 'off' : word(a[2]) === 'BOTH' ? 'filter both ways' : 'one way'}` };
      case 'FILTER': return { cond: say(a[1], c) };
      case 'TREATAS': return { mod: `treating ${say(a[0], c)} as values of ${list(a.slice(1).map(x => say(x, c)))}` };
      case 'VALUES': case 'DISTINCT': return { mod: `for the ${col0 ? plural(col0) : say(a[0], c)} currently shown` };
      default: if (timePhrase(f, a, c)) return { mod: timePhrase(f, a, c)! };
    }
  }
  if (n.k === 'bin' && n.op === 'IN') return { cond: `${say(n.l, c)} is one of ${say(n.r, c)}` };
  return { cond: say(n, c) };
}

/** Time intelligence filters, said as a period. */
function timePhrase(f: string, a: Node[], c: Ctx): string | null {
  switch (f) {
    case 'DATESYTD': return 'for the year to date';
    case 'DATESQTD': return 'for the quarter to date';
    case 'DATESMTD': return 'for the month to date';
    case 'SAMEPERIODLASTYEAR': return 'for the same period last year';
    case 'PREVIOUSYEAR': return 'for the previous year';
    case 'PREVIOUSQUARTER': return 'for the previous quarter';
    case 'PREVIOUSMONTH': return 'for the previous month';
    case 'PREVIOUSDAY': return 'for the previous day';
    case 'NEXTYEAR': return 'for the next year';
    case 'NEXTQUARTER': return 'for the next quarter';
    case 'NEXTMONTH': return 'for the next month';
    case 'NEXTDAY': return 'for the next day';
    case 'DATEADD': case 'PARALLELPERIOD': {
      const k = num(a[1]), unit = word(a[2]).toLowerCase() || 'period';
      const whole = f === 'PARALLELPERIOD' ? ' (whole periods)' : '';
      return k === undefined ? `with the dates moved by ${say(a[1], c)} ${unit}s${whole}` : k < 0 ? `for ${s1(k, unit)} earlier${whole}` : `for ${s1(k, unit)} later${whole}`;
    }
    case 'DATESBETWEEN': return `for dates from ${say(a[1], c)} to ${say(a[2], c)}`;
    case 'DATESINPERIOD': {
      const k = num(a[2]), unit = word(a[3]).toLowerCase() || 'day';
      return k !== undefined && k < 0 ? `for the ${s1(k, unit)} up to ${say(a[1], c)}` : `for ${s1(k, unit)} from ${say(a[1], c)}`;
    }
    case 'FIRSTDATE': return 'on the first date shown';
    case 'LASTDATE': return 'on the last date shown';
    case 'STARTOFMONTH': return 'on the first day of the month';
    case 'ENDOFMONTH': return 'on the last day of the month';
    case 'STARTOFQUARTER': return 'on the first day of the quarter';
    case 'ENDOFQUARTER': return 'on the last day of the quarter';
    case 'STARTOFYEAR': return 'on the first day of the year';
    case 'ENDOFYEAR': return 'on the last day of the year';
  }
  return null;
}

function calculate(expr: string, filters: Node[], c: Ctx): string {
  const parts = filters.map(f => filterArg(f, c));
  const conds = parts.filter(p => p.cond).map(p => p.cond!);
  const mods = parts.filter(p => p.mod).map(p => p.mod!);
  let out = expr;
  if (conds.length) out += ` where ${list(conds)}`;
  if (mods.length) out += `${conds.length ? ',' : ''} ${list(mods)}`;
  return out;
}

/** A table argument, said as rows: "Sales", "the rows of Sales where Region is East". */
function rows(n: Node, c: Ctx): string {
  if (n.k === 'call') {
    const f = n.name.toUpperCase(), a = n.args;
    if (f === 'FILTER') return `${rows(a[0], c)} where ${say(a[1], c)}`;
    if (f === 'ALL' || f === 'REMOVEFILTERS') return a.length === 1 && colName(a[0]) ? `all ${plural(colName(a[0])!)}` : `all of ${list(a.map(x => rows(x, c)))} (ignoring filters)`;
    if (f === 'VALUES' || f === 'DISTINCT') return colName(a[0]) ? `each ${colName(a[0])}` : `the rows of ${say(a[0], c)}`;
    if (f === 'ALLSELECTED') return a.length && colName(a[0]) ? `each selected ${colName(a[0])}` : 'the selected rows';
    if (f === 'RELATEDTABLE') return `the related rows of ${say(a[0], c)}`;
  }
  const t = tableName(n);
  return t ? t : say(n, c);
}

// ── the readings ──────────────────────────────────────────────────────────

type Say = (a: Node[], s: string[], c: Ctx, name: string) => string;
const agg = (what: string): Say => (a, s) => `${what} of ${list(s)}`;
const iter = (what: string): Say => (a, s, c) => `${what} of ${s[1]} for ${rows(a[0], c)}`;
const ifs = (what: string): Say => (a, s, c) => `${what} of ${s[0]} where ${list(pairs(a.slice(1), c))}`;

const READ: Record<string, Say> = {
  // totals and statistics
  SUM: agg('sum'), AVERAGE: agg('average'), AVERAGEA: agg('average (text counting as 0)'), MEDIAN: agg('middle value'), PRODUCT: agg('product'),
  MIN: agg('smallest value'), MAX: agg('largest value'), MINA: agg('smallest value'), MAXA: agg('largest value'),
  COUNT: (_a, s) => `count of numbers in ${list(s)}`, COUNTA: (_a, s) => `count of non-empty values in ${list(s)}`, COUNTBLANK: (_a, s) => `count of empty cells in ${list(s)}`,
  DISTINCTCOUNT: (_a, s) => `number of different ${s[0]} values`, DISTINCTCOUNTNOBLANK: (_a, s) => `number of different ${s[0]} values, not counting blanks`,
  COUNTROWS: (a, _s, c) => (a.length ? `number of rows in ${rows(a[0], c)}` : 'number of rows'),
  'STDEV.S': agg('standard deviation (sample)'), 'STDEV.P': agg('standard deviation (population)'), STDEV: agg('standard deviation (sample)'), STDEVP: agg('standard deviation (population)'),
  'VAR.S': agg('variance (sample)'), 'VAR.P': agg('variance (population)'), VAR: agg('variance (sample)'), VARP: agg('variance (population)'),
  MODE: agg('most common value'), 'MODE.SNGL': agg('most common value'), GEOMEAN: agg('geometric mean'), HARMEAN: agg('harmonic mean'), SUMSQ: agg('sum of the squares'), AVEDEV: agg('average distance from the mean'), DEVSQ: agg('sum of squared distances from the mean'),
  LARGE: (_a, s) => `the ${ordinal(s[1])} largest value of ${s[0]}`, SMALL: (_a, s) => `the ${ordinal(s[1])} smallest value of ${s[0]}`,
  'PERCENTILE.INC': (_a, s) => `the ${s[1]} percentile of ${s[0]}`, PERCENTILE: (_a, s) => `the ${s[1]} percentile of ${s[0]}`, 'PERCENTILE.EXC': (_a, s) => `the ${s[1]} percentile of ${s[0]} (ends excluded)`,
  'QUARTILE.INC': (_a, s) => `quartile ${s[1]} of ${s[0]}`, QUARTILE: (_a, s) => `quartile ${s[1]} of ${s[0]}`,
  RANK: (_a, s) => `rank of ${s[0]} within ${s[1]}${s[2] && s[2] !== '0' ? ' (smallest first)' : ''}`, 'RANK.EQ': (_a, s) => `rank of ${s[0]} within ${s[1]}`, 'RANK.AVG': (_a, s) => `rank of ${s[0]} within ${s[1]} (ties share the average rank)`,
  CORREL: (_a, s) => `correlation between ${s[0]} and ${s[1]}`, SLOPE: (_a, s) => `slope of the trend line of ${s[0]} against ${s[1]}`, INTERCEPT: (_a, s) => `where the trend line of ${s[0]} against ${s[1]} crosses zero`,
  'FORECAST.LINEAR': (_a, s) => `${s[1]} projected along the trend at ${s[0]}`, FORECAST: (_a, s) => `${s[1]} projected along the trend at ${s[0]}`,
  SUMIF: (a, s, c) => `sum of ${s[2] ?? s[0]} where ${s[0]} ${criterion(a[1], c)}`,
  AVERAGEIF: (a, s, c) => `average of ${s[2] ?? s[0]} where ${s[0]} ${criterion(a[1], c)}`,
  COUNTIF: (a, s, c) => `count of ${s[0]} that ${criterion(a[1], c)}`,
  SUMIFS: ifs('sum'), AVERAGEIFS: ifs('average'), MAXIFS: ifs('largest value'), MINIFS: ifs('smallest value'),
  COUNTIFS: (a, _s, c) => `count of rows where ${list(pairs(a, c))}`,
  SUMPRODUCT: (_a, s) => (s.length === 1 ? `sum of ${s[0]}` : `sum of ${list(s)} multiplied together item by item`),
  SUBTOTAL: (a, s) => `${subtotalName(num(a[0]))} of ${list(s.slice(1))}, skipping rows hidden by a filter`,
  AGGREGATE: (a, s) => `${subtotalName(num(a[0]))} of ${list(s.slice(2))}, skipping errors and hidden rows`,
  // maths
  ROUND: (_a, s) => `${s[0]} rounded to ${places(s[1])}`, ROUNDUP: (_a, s) => `${s[0]} rounded up to ${places(s[1])}`, ROUNDDOWN: (_a, s) => `${s[0]} rounded down to ${places(s[1])}`,
  MROUND: (_a, s) => `${s[0]} rounded to the nearest multiple of ${s[1]}`, CEILING: (_a, s) => `${s[0]} rounded up to a multiple of ${s[1] ?? 1}`, FLOOR: (_a, s) => `${s[0]} rounded down to a multiple of ${s[1] ?? 1}`,
  'CEILING.MATH': (_a, s) => `${s[0]} rounded up to a multiple of ${s[1] ?? 1}`, 'FLOOR.MATH': (_a, s) => `${s[0]} rounded down to a multiple of ${s[1] ?? 1}`,
  INT: (_a, s) => `${s[0]} rounded down to a whole number`, TRUNC: (_a, s) => `${s[0]} with the decimals cut off${s[1] ? ` after ${places(s[1])}` : ''}`,
  ABS: (_a, s) => `${s[0]} without its minus sign`, SIGN: (_a, s) => `the sign of ${s[0]} (1, 0 or -1)`, SQRT: (_a, s) => `square root of ${s[0]}`,
  POWER: (_a, s) => `${s[0]} to the power of ${s[1]}`, MOD: (_a, s) => `remainder of ${s[0]} divided by ${s[1]}`, QUOTIENT: (_a, s) => `whole number part of ${s[0]} divided by ${s[1]}`,
  EXP: (_a, s) => `e to the power of ${s[0]}`, LN: (_a, s) => `natural logarithm of ${s[0]}`, LOG10: (_a, s) => `base 10 logarithm of ${s[0]}`, LOG: (_a, s) => `logarithm of ${s[0]} in base ${s[1] ?? 10}`,
  PI: () => 'the number pi', RAND: () => 'a random number between 0 and 1', RANDBETWEEN: (_a, s) => `a random whole number from ${s[0]} to ${s[1]}`,
  SEQUENCE: (_a, s) => `a list of ${s[0]} numbers${s[1] ? ` by ${s[1]} columns` : ''}${s[2] ? ` starting at ${s[2]}` : ''}${s[3] ? ` going up by ${s[3]}` : ''}`,
  DIVIDE: (a, s) => `${s[0]}, divided by ${s[1]}${a[2] ? `, or ${s[2]} when ${s[1]} is zero` : ''}`,
  // logic
  IF: (a, s) => (a.length < 3 || a[2].k === 'empty' ? `if ${s[0]} then ${s[1] ?? 'TRUE'}${a.length < 3 ? ', otherwise blank' : ''}` : `if ${s[0]} then ${s[1]}, otherwise ${s[2]}`),
  IFS: (a, _s, c) => { const out: string[] = []; for (let i = 0; i + 1 < a.length; i += 2) out.push(isTrue(a[i]) ? `otherwise ${say(a[i + 1], c)}` : `${say(a[i + 1], c)} when ${say(a[i], c)}`); return out.join('; '); },
  SWITCH: (a, _s, c) => {
    const out: string[] = [];
    const cond = isTrue(a[0]);
    let i = 1;
    for (; i + 1 < a.length; i += 2) out.push(cond ? `${say(a[i + 1], c)} when ${say(a[i], c)}` : `${say(a[i + 1], c)} when ${say(a[0], c)} is ${sayValue(a[i], c)}`);
    if (i < a.length) out.push(`otherwise ${say(a[i], c)}`);
    return out.join('; ');
  },
  IFERROR: (_a, s) => `${s[0]}, or ${s[1]} if that gives an error`, IFNA: (_a, s) => `${s[0]}, or ${s[1]} if it is not found`,
  AND: (_a, s) => list(s, 'and'), OR: (_a, s) => (s.length > 1 ? `either ${list(s, 'or')}` : s[0]), NOT: (_a, s) => `not (${s[0]})`, XOR: (_a, s) => `exactly one of ${list(s, 'or')}`,
  TRUE: () => 'TRUE', FALSE: () => 'FALSE', NA: () => 'the not found error (#N/A)', BLANK: () => 'blank',
  LET: (a, _s, c) => {
    const inner: Ctx = { ...c, vars: new Set(c.vars) };
    const defs: string[] = [];
    for (let i = 0; i + 1 < a.length; i += 2) { const name = a[i].k === 'name' ? (a[i] as { v: string }).v : say(a[i], c); inner.vars.add(name.toLowerCase()); defs.push(`${name} is ${say(a[i + 1], inner)}`); }
    return `${say(a[a.length - 1], inner)}, where ${list(defs)}`;
  },
  COALESCE: (_a, s) => `the first of ${list(s, 'or')} that is not blank`,
  ISBLANK: (_a, s) => `${s[0]} is blank`, ISNUMBER: (_a, s) => `${s[0]} is a number`, ISTEXT: (_a, s) => `${s[0]} is text`, ISERROR: (_a, s) => `${s[0]} gives an error`, ISNA: (_a, s) => `${s[0]} is not found (#N/A)`,
  ISERR: (_a, s) => `${s[0]} gives an error other than #N/A`, ISEVEN: (_a, s) => `${s[0]} is even`, ISODD: (_a, s) => `${s[0]} is odd`, ISLOGICAL: (_a, s) => `${s[0]} is TRUE or FALSE`, ISFORMULA: (_a, s) => `${s[0]} holds a formula`,
  // lookups
  VLOOKUP: (a, s) => `${s[0]} looked up in the first column of ${s[1]}, giving column ${s[2]} of the matching row${a[3] && isZero(a[3]) ? ' (exact match)' : ' (nearest match)'}`,
  HLOOKUP: (a, s) => `${s[0]} looked up in the top row of ${s[1]}, giving row ${s[2]} of the matching column${a[3] && isZero(a[3]) ? ' (exact match)' : ''}`,
  XLOOKUP: (_a, s) => `the ${s[2]} where ${s[1]} matches ${s[0]}${s[3] ? `, or ${s[3]} when there is no match` : ''}`,
  LOOKUP: (_a, s) => `the value matching ${s[0]} in ${s[1]}${s[2] ? `, taken from ${s[2]}` : ''}`,
  MATCH: (a, s) => `the position of ${s[0]} in ${s[1]}${a[2] && isZero(a[2]) ? ' (exact match)' : ''}`, XMATCH: (_a, s) => `the position of ${s[0]} in ${s[1]}`,
  INDEX: (a, s, c) => {
    const m = a[1];
    if (m && m.k === 'call' && ['MATCH', 'XMATCH'].includes(m.name.toUpperCase())) return `${a[0].k === 'struct' ? 'the' : 'the value in'} ${s[0]} on the row where ${say(m.args[1], c)} matches ${say(m.args[0], c)}`;
    return `the value in ${s[0]} at row ${s[1]}${s[2] ? `, column ${s[2]}` : ''}`;
  },
  CHOOSE: (_a, s) => `item number ${s[0]} of ${list(s.slice(1), 'or')}`,
  FILTER: (a, s, c) => (c.dax ? `${rows(a[0], c)} where ${s[1]}` : `the rows of ${s[0]} where ${s[1]}${s[2] ? `, or ${s[2]} if none match` : ''}`),
  UNIQUE: (_a, s) => `the different values of ${s[0]}`, SORT: (a, s) => `${s[0]} sorted${a[2] && num(a[2]) === -1 ? ' largest first' : ''}`, SORTBY: (_a, s) => `${s[0]} sorted by ${s[1]}`,
  TRANSPOSE: (_a, s) => `${s[0]} turned on its side (rows become columns)`, ROW: (_a, s) => (s[0] ? `the row number of ${s[0]}` : 'the row number of this cell'), COLUMN: (_a, s) => (s[0] ? `the column number of ${s[0]}` : 'the column number of this cell'),
  ROWS: (_a, s) => `number of rows in ${s[0]}`, COLUMNS: (_a, s) => `number of columns in ${s[0]}`,
  OFFSET: (_a, s) => `the range ${s[1]} rows down and ${s[2]} columns across from ${s[0]}${s[3] ? `, ${s[3]} rows tall` : ''}${s[4] ? ` and ${s[4]} columns wide` : ''}`,
  INDIRECT: (_a, s) => `the cell whose address is written in ${s[0]}`, TAKE: (_a, s) => `the first ${s[1]} rows of ${s[0]}`, DROP: (_a, s) => `${s[0]} without its first ${s[1]} rows`,
  VSTACK: (_a, s) => `${list(s)} stacked on top of each other`, HSTACK: (_a, s) => `${list(s)} placed side by side`, HYPERLINK: (_a, s) => `a link to ${s[0]}${s[1] ? ` shown as ${s[1]}` : ''}`,
  // text
  CONCAT: (_a, s) => `${list(s)} joined together`, CONCATENATE: (_a, s) => `${list(s)} joined together`, TEXTJOIN: (_a, s) => `${list(s.slice(2))} joined with ${s[0]} between them`,
  TEXT: (_a, s) => `${s[0]} written in the format ${s[1]}`, FORMAT: (_a, s) => `${s[0]} written in the format ${s[1]}`, FIXED: (_a, s) => `${s[0]} as text with ${places(s[1] ?? '2')}`,
  LEFT: (_a, s) => `the first ${s[1] ?? 1} character${s[1] === '1' || !s[1] ? '' : 's'} of ${s[0]}`, RIGHT: (_a, s) => `the last ${s[1] ?? 1} character${s[1] === '1' || !s[1] ? '' : 's'} of ${s[0]}`,
  MID: (_a, s) => `${s[2]} characters of ${s[0]} starting at character ${s[1]}`, LEN: (_a, s) => `number of characters in ${s[0]}`,
  TRIM: (_a, s) => `${s[0]} without extra spaces`, CLEAN: (_a, s) => `${s[0]} without characters that cannot be printed`, UPPER: (_a, s) => `${s[0]} in capitals`, LOWER: (_a, s) => `${s[0]} in small letters`, PROPER: (_a, s) => `${s[0]} with each word capitalised`,
  VALUE: (_a, s) => `${s[0]} read as a number`, NUMBERVALUE: (_a, s) => `${s[0]} read as a number`, SUBSTITUTE: (_a, s) => `${s[0]} with ${s[1]} replaced by ${s[2]}`, REPLACE: (_a, s) => `${s[0]} with ${s[2]} characters from position ${s[1]} replaced by ${s[3]}`,
  FIND: (_a, s) => `the position of ${s[0]} in ${s[1]}`, SEARCH: (_a, s) => `the position of ${s[0]} in ${s[1]} (ignoring case)`, REPT: (_a, s) => `${s[0]} repeated ${s[1]} times`, EXACT: (_a, s) => `${s[0]} is exactly the same as ${s[1]}`,
  TEXTBEFORE: (_a, s) => `the text of ${s[0]} before ${s[1]}`, TEXTAFTER: (_a, s) => `the text of ${s[0]} after ${s[1]}`, TEXTSPLIT: (_a, s) => `${s[0]} split at each ${s[1]}`,
  CHAR: (_a, s) => `the character with code ${s[0]}`, CODE: (_a, s) => `the character code of the first letter of ${s[0]}`, T: (_a, s) => `${s[0]} if it is text`, N: (_a, s) => `${s[0]} as a number`,
  SPLIT: (_a, s) => `${s[0]} split at each ${s[1]}`, JOIN: (_a, s) => `${list(s.slice(1))} joined with ${s[0]} between them`, REGEXMATCH: (_a, s) => `${s[0]} matches the pattern ${s[1]}`,
  QUERY: (_a, s) => `the result of the query ${s[1]} on ${s[0]}`, ARRAYFORMULA: (_a, s) => `${s[0]}, worked out for every value`, COUNTUNIQUE: (_a, s) => `number of different values in ${list(s)}`,
  REGEXTEST: (_a, s) => `${s[0]} matches the pattern ${s[1]}`, REGEXEXTRACT: (_a, s) => `the part of ${s[0]} matching the pattern ${s[1]}`, REGEXREPLACE: (_a, s) => `${s[0]} with text matching ${s[1]} replaced by ${s[2]}`,
  // dates
  TODAY: () => "today's date", NOW: () => 'the date and time now', DATE: (_a, s) => `the date ${s[2]}-${s[1]}-${s[0]} (day-month-year)`, TIME: (_a, s) => `the time ${s[0]}:${s[1]}:${s[2]}`,
  YEAR: (_a, s) => `the year of ${s[0]}`, MONTH: (_a, s) => `the month number of ${s[0]}`, DAY: (_a, s) => `the day of the month of ${s[0]}`, HOUR: (_a, s) => `the hour of ${s[0]}`, MINUTE: (_a, s) => `the minute of ${s[0]}`, SECOND: (_a, s) => `the second of ${s[0]}`,
  WEEKDAY: (_a, s) => `the day of the week of ${s[0]} as a number`, WEEKNUM: (_a, s) => `the week number of ${s[0]}`, ISOWEEKNUM: (_a, s) => `the ISO week number of ${s[0]}`, QUARTER: (_a, s) => `the quarter of ${s[0]}`,
  EOMONTH: (a, s) => `the last day of the month ${num(a[1]) === 0 ? 'of' : `${s1(num(a[1]), 'month')} ${(num(a[1]) ?? 1) < 0 ? 'before' : 'after'}`} ${s[0]}`,
  EDATE: (a, s) => `${s[0]} moved ${num(a[1]) !== undefined ? `${s1(num(a[1]), 'month')} ${num(a[1])! < 0 ? 'back' : 'forward'}` : `by ${s[1]} months`}`,
  DATEDIF: (_a, s) => `the number of ${datedifUnit(s[2])} from ${s[0]} to ${s[1]}`, DAYS: (_a, s) => `the number of days from ${s[1]} to ${s[0]}`, DAYS360: (_a, s) => `the days from ${s[0]} to ${s[1]} on a 360 day year`,
  NETWORKDAYS: (_a, s) => `the working days from ${s[0]} to ${s[1]}${s[2] ? `, not counting the holidays in ${s[2]}` : ''}`, WORKDAY: (_a, s) => `the date ${s[1]} working days after ${s[0]}`,
  YEARFRAC: (_a, s) => `the fraction of a year between ${s[0]} and ${s[1]}`, DATEVALUE: (_a, s) => `${s[0]} read as a date`, TIMEVALUE: (_a, s) => `${s[0]} read as a time`,
  DATEDIFF: (_a, s) => `the number of ${s[2]?.toLowerCase() ?? 'day'}s from ${s[0]} to ${s[1]}`,
  // finance
  PMT: (_a, s) => `the payment each period on a loan of ${s[2]} at ${s[0]} interest per period over ${s[1]} periods`,
  FV: (_a, s) => `the future value of paying ${s[2]} each period for ${s[1]} periods at ${s[0]} interest`, PV: (_a, s) => `the value today of ${s[2]} each period for ${s[1]} periods at ${s[0]} interest`,
  NPV: (_a, s) => `the net present value of ${list(s.slice(1))} at a rate of ${s[0]}`, IRR: (_a, s) => `the internal rate of return of the cash flows in ${s[0]}`, XNPV: (_a, s) => `the net present value of ${s[1]} on the dates ${s[2]} at a rate of ${s[0]}`, XIRR: (_a, s) => `the internal rate of return of ${s[0]} on the dates ${s[1]}`,
  RATE: (_a, s) => `the interest rate per period for ${s[0]} payments of ${s[1]} on ${s[2]}`, NPER: (_a, s) => `the number of payments of ${s[1]} needed to pay off ${s[2]} at ${s[0]} interest`,
  IPMT: (_a, s) => `the interest part of payment ${s[1]} on a loan of ${s[3]}`, PPMT: (_a, s) => `the capital part of payment ${s[1]} on a loan of ${s[3]}`, SLN: (_a, s) => `straight line depreciation per period of ${s[0]} down to ${s[1]} over ${s[2]} periods`,
  // DAX: iterators
  SUMX: iter('sum'), AVERAGEX: iter('average'), MINX: iter('smallest value'), MAXX: iter('largest value'), COUNTX: iter('count of non-blank values'), COUNTAX: iter('count of non-blank values'),
  PRODUCTX: iter('product'), MEDIANX: iter('middle value'), 'STDEVX.S': iter('standard deviation (sample)'), 'STDEVX.P': iter('standard deviation (population)'), 'VARX.S': iter('variance (sample)'), 'VARX.P': iter('variance (population)'), GEOMEANX: iter('geometric mean'),
  'PERCENTILEX.INC': (a, s, c) => `the ${s[2]} percentile of ${s[1]} for ${rows(a[0], c)}`, 'PERCENTILEX.EXC': (a, s, c) => `the ${s[2]} percentile of ${s[1]} for ${rows(a[0], c)} (ends excluded)`,
  RANKX: (a, s, c) => `rank of ${s[1]} among ${rows(a[0], c)}${word(a[3]) === 'ASC' || num(a[3]) === 1 ? ' (smallest first)' : ''}`,
  CONCATENATEX: (a, s, c) => `${s[1]} for ${rows(a[0], c)}, joined into one text${a[2] ? ` with ${s[2]} between them` : ''}`,
  // DAX: filters
  CALCULATE: (a, s, c) => calculate(s[0], a.slice(1), c),
  CALCULATETABLE: (a, _s, c) => calculate(rows(a[0], c), a.slice(1), c),
  ALL: (a, _s, c) => rows({ k: 'call', name: 'ALL', args: a }, c), REMOVEFILTERS: (a, _s, c) => (a.length ? `ignoring the filters on ${list(a.map(x => say(x, c)))}` : 'ignoring every filter'),
  ALLSELECTED: (a, _s, c) => rows({ k: 'call', name: 'ALLSELECTED', args: a }, c), ALLEXCEPT: (a, _s, c) => `${say(a[0], c)} ignoring every filter except ${list(a.slice(1).map(x => say(x, c)))}`,
  ALLNOBLANKROW: (a, _s, c) => rows({ k: 'call', name: 'ALL', args: a }, c), ALLCROSSFILTERED: (_a, s) => `${s[0]} with every filter cleared`,
  KEEPFILTERS: (_a, s) => `${s[0]} (on top of the filters already there)`,
  VALUES: (a, s) => (colName(a[0]) ? `the ${plural(colName(a[0])!)} currently shown` : `the rows of ${s[0]} currently shown`), DISTINCT: (a, s) => (colName(a[0]) ? `the different ${plural(colName(a[0])!)}` : `the different rows of ${s[0]}`),
  SELECTEDVALUE: (_a, s) => `the selected ${s[0]}${s[1] ? ` (or ${s[1]} when there is not exactly one)` : ''}`,
  HASONEVALUE: (_a, s) => `exactly one ${s[0]} is in view`, HASONEFILTER: (_a, s) => `exactly one ${s[0]} is picked in a filter`, ISFILTERED: (_a, s) => `${s[0]} is filtered`, ISCROSSFILTERED: (_a, s) => `${s[0]} is filtered directly or through a related table`,
  ISINSCOPE: (_a, s) => `the visual is grouped by ${s[0]} at this row`, TREATAS: (_a, s) => `${s[0]} treated as values of ${list(s.slice(1))}`,
  USERELATIONSHIP: (_a, s) => `using the relationship between ${s[0]} and ${s[1]}`, CROSSFILTER: (_a, s) => `the relationship between ${s[0]} and ${s[1]} set to ${s[2]?.toLowerCase()}`,
  RELATED: (_a, s) => `the related ${s[0]}`, RELATEDTABLE: (a, _s, c) => `the related rows of ${rows(a[0], c)}`, EARLIER: (_a, s) => `the ${s[0]} of the outer row`, EARLIEST: (_a, s) => `the ${s[0]} of the outermost row`,
  LOOKUPVALUE: (a, _s, c) => `the ${say(a[0], c)} where ${list(pairs(a.slice(1), c).map(p => p.replace(/^(.*) is (.*)$/, '$1 matches $2')))}`,
  // DAX: tables
  ADDCOLUMNS: (a, _s, c) => `${rows(a[0], c)} with the extra columns ${list(namedCols(a.slice(1), c))}`, SELECTCOLUMNS: (a, _s, c) => `${rows(a[0], c)} with only the columns ${list(namedCols(a.slice(1), c))}`,
  SUMMARIZE: (a, _s, c) => summarize(rows(a[0], c), a.slice(1), c), SUMMARIZECOLUMNS: (a, _s, c) => summarize('', a, c),
  TOPN: (a, s, c) => `the ${s[0]} ${topOf(a[1], c)} with the ${word(a[3]) === 'ASC' ? 'lowest' : 'highest'} ${s[2]}`,
  GENERATESERIES: (_a, s) => `the numbers from ${s[0]} to ${s[1]}${s[2] ? ` in steps of ${s[2]}` : ''}`, CALENDAR: (_a, s) => `one row per day from ${s[0]} to ${s[1]}`, CALENDARAUTO: () => 'one row per day for whole years covering every date in the model',
  // DAX: time intelligence
  TOTALYTD: (_a, s) => `${s[0]} for the year to date`, TOTALQTD: (_a, s) => `${s[0]} for the quarter to date`, TOTALMTD: (_a, s) => `${s[0]} for the month to date`,
  OPENINGBALANCEMONTH: (_a, s) => `${s[0]} at the end of the month before`, OPENINGBALANCEQUARTER: (_a, s) => `${s[0]} at the end of the quarter before`, OPENINGBALANCEYEAR: (_a, s) => `${s[0]} at the end of the year before`,
  CLOSINGBALANCEMONTH: (_a, s) => `${s[0]} on the last day of the month`, CLOSINGBALANCEQUARTER: (_a, s) => `${s[0]} on the last day of the quarter`, CLOSINGBALANCEYEAR: (_a, s) => `${s[0]} on the last day of the year`,
  // DAX: calculation groups
  SELECTEDMEASURE: () => 'the measure this is applied to', SELECTEDMEASURENAME: () => 'the name of the measure this is applied to', SELECTEDMEASUREFORMATSTRING: () => 'the format of the measure this is applied to',
  ISSELECTEDMEASURE: (_a, s) => `the measure this is applied to is ${list(s, 'or')}`, USERPRINCIPALNAME: () => 'the sign-in name of the person viewing', USERNAME: () => 'the user name of the person viewing',
  // currency
  FXCONVERT: (_a, s) => `${s[0]} converted from ${s[1]} to ${s[2]}`, FXRATE: (_a, s) => `the exchange rate from ${s[0]} to ${s[1]}`,
};
// table functions that read the same as a time filter
for (const f of ['DATESYTD', 'DATESQTD', 'DATESMTD', 'SAMEPERIODLASTYEAR', 'PREVIOUSYEAR', 'PREVIOUSQUARTER', 'PREVIOUSMONTH', 'PREVIOUSDAY', 'NEXTYEAR', 'NEXTQUARTER', 'NEXTMONTH', 'NEXTDAY', 'DATEADD', 'PARALLELPERIOD', 'DATESBETWEEN', 'DATESINPERIOD', 'FIRSTDATE', 'LASTDATE', 'STARTOFMONTH', 'ENDOFMONTH', 'STARTOFQUARTER', 'ENDOFQUARTER', 'STARTOFYEAR', 'ENDOFYEAR']) {
  READ[f] = (a, s, c) => `the dates of ${s[0]} ${timePhrase(f, a, c)}`;
}

/** The items TOPN picks: "names" for VALUES(Products[Name]). */
function topOf(n: Node, c: Ctx): string {
  const col = n.k === 'call' && n.args[0] && ['VALUES', 'DISTINCT', 'ALL', 'ALLSELECTED'].includes(n.name.toUpperCase()) ? colName(n.args[0]) : colName(n);
  return col ? plural(col) : `rows of ${rows(n, c)}`;
}

function namedCols(a: Node[], c: Ctx): string[] {
  const out: string[] = [];
  for (let i = 0; i + 1 < a.length; i += 2) out.push(`${a[i].k === 'str' ? (a[i] as { v: string }).v : say(a[i], c)} (${say(a[i + 1], c)})`);
  return out;
}

function summarize(table: string, a: Node[], c: Ctx): string {
  const groups: string[] = [], totals: string[] = [];
  for (let i = 0; i < a.length; i++) {
    if (a[i].k === 'str' && i + 1 < a.length) { totals.push(`${(a[i] as { v: string }).v} (${say(a[i + 1], c)})`); i++; }
    else groups.push(say(a[i], c));
  }
  return `${table ? `${table} ` : ''}grouped by ${list(groups)}${totals.length ? `, with ${list(totals)} for each group` : ''}`;
}

const ordinal = (s: string | undefined) => {
  const n = Number(s);
  if (!Number.isInteger(n)) return `${s}th`;
  return n === 1 ? '' : n === 2 ? '2nd' : n === 3 ? '3rd' : `${n}th`;
};
const places = (s: string | undefined) => (s === undefined || s === '0' ? 'a whole number' : s === '1' ? '1 decimal place' : /^-\d+$/.test(s) ? `the nearest ${10 ** -Number(s)}` : `${s} decimal places`);
const datedifUnit = (s: string | undefined) => ({ d: 'days', m: 'whole months', y: 'whole years', md: 'days ignoring months', ym: 'months ignoring years', yd: 'days ignoring years' }[(s ?? '').replace(/"/g, '').toLowerCase()] ?? 'periods');
function subtotalName(n: number | undefined): string {
  const k = n === undefined ? 9 : n % 100;
  return ['', 'average', 'count of numbers', 'count of non-empty values', 'largest value', 'smallest value', 'product', 'standard deviation (sample)', 'standard deviation (population)', 'sum', 'variance (sample)', 'variance (population)', 'middle value', 'most common value', 'largest value', 'smallest value'][k] || 'total';
}

// ── any other function: read from its help ─────────────────────────────

/** Parameter names from a signature: "ROUND(number, num_digits)" gives number, num digits. */
function params(sig: string | undefined): string[] {
  const m = /\((.*)\)/.exec(sig ?? '');
  if (!m) return [];
  return m[1].split(',').map(p => p.replace(/[[\]…]|\.\.\./g, '').replace(/_/g, ' ').replace(/\d+$/, '').trim()).filter(Boolean);
}

function fromHelp(name: string, args: Node[], s: string[], c: Ctx): string {
  const h = FUNCTION_HELP[name];
  const desc = (c.dax && DAX_DESC[name]) || h?.desc || DAX_DESC[name];
  const lead = desc ? desc.split(/(?<=[a-z0-9)])\. /)[0].replace(/\.$/, '').replace(/, e\.g\..*$/, '').replace(/:\s[^:]*\b[A-Z][A-Z0-9.]*\(.*$/, '') : `the ${name} function`;
  if (!args.length) return lowerFirst(lead);
  const ps = params(h?.sig ?? DAX_HELP.find(d => d[0] === name)?.[1]);
  const given = args.map((a, i) => (a.k === 'empty' ? '' : `${ps[Math.min(i, ps.length - 1)] ?? 'value'} = ${s[i]}`)).filter(Boolean);
  return `${lowerFirst(lead)}, using ${list(given)}`;
}
const lowerFirst = (t: string) => (/^[A-Z][a-z]/.test(t) ? t[0].toLowerCase() + t.slice(1) : t);

// ── the walk ──────────────────────────────────────────────────────────────

function say(n: Node, c: Ctx): string {
  switch (n.k) {
    case 'num': return Number.isInteger(n.v) && Math.abs(n.v) >= 10000 ? n.v.toLocaleString('en-US') : String(n.v);
    case 'str': return n.v === '' ? 'empty text' : `"${n.v}"`;
    case 'bool': return n.v ? 'TRUE' : 'FALSE';
    case 'err': return n.v === '#REF!' ? 'a deleted reference (#REF!)' : `the error ${n.v}`;
    case 'empty': return 'nothing';
    case 'ref': return describeRef(n.ref);
    case 'struct': return sayStruct(n, c);
    case 'name': return n.v;
    case 'arr': return `the list ${n.rows.map(r => r.map(x => sayValue(x, c)).join(', ')).join('; ')}`;
    case 'pct': return n.e.k === 'num' ? `${n.e.v}%` : `${say(n.e, c)} as a percentage`;
    case 'un': return n.op === '-' ? (n.e.k === 'num' ? `-${n.e.v}` : `minus ${part(n.e, 8, c)}`) : say(n.e, c);
    case 'bin': {
      if (n.op === 'IN') return `${say(n.l, c)} is one of ${say(n.r, c).replace(/^the list /, '')}`;
      if (n.op === '&&') return `${say(n.l, c)} and ${say(n.r, c)}`;
      if (n.op === '||') return `${say(n.l, c)} or ${say(n.r, c)}`;
      if (CMP[n.op]) {
        if (n.r.k === 'call' && n.r.name.toUpperCase() === 'BLANK' && !n.r.args.length) return `${say(n.l, c)} ${n.op === '=' ? 'is blank' : n.op === '<>' ? 'is not blank' : `${CMP[n.op]} blank`}`;
        if (n.r.k === 'str' && n.r.v === '') return `${say(n.l, c)} ${n.op === '=' ? 'is empty' : n.op === '<>' ? 'is not empty' : `${CMP[n.op]} empty text`}`;
        return `${say(n.l, c)} ${CMP[n.op]} ${sayValue(n.r, c)}`;
      }
      const p = PREC[n.op] ?? 9;
      const left = part(n.l, p, c);
      // "sum of X where Region is East, divided by ..." keeps the condition with its own side
      return `${left}${/ where | for each | for all /.test(left) && !left.startsWith('(') ? ',' : ''} ${ARITH[n.op] ?? n.op} ${part(n.r, p, c, true)}`;
    }
    case 'call': {
      const name = n.name.toUpperCase();
      if (name === '#INVOKE') return `${say(n.args[0], c)} applied to ${list(n.args.slice(1).map(a => say(a, c)))}`;
      if (c.vars.has(name.toLowerCase())) return `${n.name} applied to ${list(n.args.map(a => say(a, c)))}`;
      const s = n.args.map(a => (a.k === 'empty' ? '' : say(a, c)));
      const r = READ[name];
      if (r) return r(n.args, s, c, name);
      return fromHelp(name, n.args, s, c);
    }
  }
}

function sentence(text: string): string {
  const t = cap(text.trim());
  return /[.?!]$/.test(t) ? t : `${t}.`;
}

/** A parsed formula in plain English, as one phrase (no capital, no full stop). */
export function englishOf(node: Node, opts: EnglishOptions = {}): string {
  return say(node, { ...opts, vars: new Set() });
}

/** An Excel formula in one plain-English sentence. Null when it cannot be read. */
export function formulaEnglish(formula: string): string | null {
  let ast: Node;
  try { ast = parse(formula.replace(/^\s*=/, '')); } catch { return null; }
  return sentence(englishOf(ast));
}

/** A DAX measure, calculated column or calculation item in one plain-English sentence. */
export function daxEnglish(dax: string, opts: Omit<EnglishOptions, 'dax'> = {}): string | null {
  let ast: Node;
  try { ast = parse(daxToFormula(dax)); } catch { return null; }
  return sentence(englishOf(ast, { ...opts, dax: true }));
}

/** Function names that have their own wording (the rest read from help). */
export const WORDED_FUNCTIONS: ReadonlySet<string> = new Set(Object.keys(READ));
