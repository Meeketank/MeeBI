// Google Sheets functions, so formulas typed the Google way (or brought in
// from a Google Sheets file) work in MeeBI:
//
//   QUERY        Google's query language over a range or array (SELECT,
//                WHERE, GROUP BY, PIVOT, ORDER BY, LIMIT, OFFSET, LABEL).
//   SPLIT, JOIN, COUNTUNIQUE, REGEXMATCH, ARRAYFORMULA, SPARKLINE (the
//                picture is drawn by cellImage.ts, like IMAGE).
//
// REGEXEXTRACT and REGEXREPLACE already exist with Excel's argument order,
// which is Google's too. The functions that fetch from the web or Google's
// services (IMPORTXML, GOOGLEFINANCE, …) return #N/A with a note, like
// WEBSERVICE: MeeBI never fetches while calculating.

import { CellError, isError, type Value } from '../types';
import { compareValues, dateToSerial, serialToParts, toText } from '../values';
import { colToLetters } from '../address';
import { slowPatternReason } from '../../security/regexSafety';
import { Matrix, err, scalar, cleanFloat, type FnImpl, type Result, type EvalContext, type FunctionRegistry } from './evaluator';
import { markUnavailable } from './unavailable';

interface Helpers {
  eager: (f: (args: Result[], ctx: EvalContext) => Result) => FnImpl;
  txt: (v: Value) => string;
  bool: (v: Value) => boolean;
  num: (v: Value) => number;
  asMatrix: (r: Result) => Matrix;
  isMissing: (v: Value | undefined) => boolean;
  registry: () => FunctionRegistry;
}

/** Google functions that need the web or Google's services; they answer #N/A. */
export const GOOGLE_ONLINE = ['IMPORTDATA', 'IMPORTHTML', 'IMPORTXML', 'IMPORTFEED', 'IMPORTRANGE', 'GOOGLEFINANCE', 'GOOGLETRANSLATE'];

// ── QUERY: the query language ─────────────────────────────────────────────

type Tok = { t: 'num'; v: number } | { t: 'str'; v: string } | { t: 'id'; v: string; quoted?: boolean } | { t: 'op'; v: string };

type QNode =
  | { k: 'col'; i: number; id: string }
  | { k: 'lit'; v: Value }
  | { k: 'agg'; fn: string; e: QNode }
  | { k: 'fn'; fn: string; args: QNode[] }
  | { k: 'bin'; op: string; l: QNode; r: QNode }
  | { k: 'not'; e: QNode }
  | { k: 'neg'; e: QNode }
  | { k: 'null'; e: QNode; not: boolean };

interface Query {
  select: QNode[] | null;          // null = every column
  where?: QNode;
  groupBy: QNode[];
  pivot: QNode[];
  orderBy: { e: QNode; desc: boolean }[];
  limit?: number;
  offset: number;
  labels: Map<string, string>;
}

const AGGS = new Set(['SUM', 'AVG', 'COUNT', 'MIN', 'MAX']);
const SCALAR_FNS = new Set(['YEAR', 'MONTH', 'DAY', 'QUARTER', 'DAYOFWEEK', 'HOUR', 'MINUTE', 'SECOND', 'UPPER', 'LOWER', 'TODATE', 'DATEDIFF', 'NOW']);
const CLAUSES = ['SELECT', 'WHERE', 'GROUP', 'PIVOT', 'ORDER', 'LIMIT', 'OFFSET', 'LABEL', 'FORMAT', 'OPTIONS'];

const bad = (why: string) => new CellError('#VALUE!', `Unable to parse query string: ${why}`);

function tokenizeQuery(s: string): Tok[] {
  const out: Tok[] = [];
  let i = 0;
  while (i < s.length) {
    const ch = s[i];
    if (/\s/.test(ch)) { i++; continue; }
    if (ch === "'" || ch === '"') {
      const j = s.indexOf(ch, i + 1);
      if (j < 0) throw bad('a quote is not closed');
      out.push({ t: 'str', v: s.slice(i + 1, j) }); i = j + 1; continue;
    }
    if (ch === '`') {
      const j = s.indexOf('`', i + 1);
      if (j < 0) throw bad('a ` is not closed');
      out.push({ t: 'id', v: s.slice(i + 1, j), quoted: true }); i = j + 1; continue;
    }
    const n = /^(\d+\.?\d*|\.\d+)(e[+-]?\d+)?/i.exec(s.slice(i));
    if (n) { out.push({ t: 'num', v: Number(n[0]) }); i += n[0].length; continue; }
    const w = /^[A-Za-z_][A-Za-z0-9_]*/.exec(s.slice(i));
    if (w) { out.push({ t: 'id', v: w[0] }); i += w[0].length; continue; }
    const op = /^(<=|>=|!=|<>|[=<>+\-*/(),])/.exec(s.slice(i));
    if (op) { out.push({ t: 'op', v: op[0] }); i += op[0].length; continue; }
    throw bad(`unexpected "${ch}"`);
  }
  return out;
}

/** Parse a query against the data's column ids (A, B, … and Col1, Col2, …). */
function parseQuery(src: string, cols: Map<string, number>): Query {
  const toks = tokenizeQuery(src);
  let p = 0;
  const peek = () => toks[p];
  const kw = (word: string) => { const t = toks[p]; return !!t && t.t === 'id' && !t.quoted && t.v.toUpperCase() === word; };
  const take = (word: string) => { if (kw(word)) { p++; return true; } return false; };
  const need = (word: string) => { if (!take(word)) throw bad(`expected ${word.toLowerCase()}`); };
  const op = (v: string) => { const t = peek(); if (t && t.t === 'op' && t.v === v) { p++; return true; } return false; };

  const primary = (): QNode => {
    const t = toks[p++];
    if (!t) throw bad('the query ends too soon');
    if (t.t === 'num') return { k: 'lit', v: t.v };
    if (t.t === 'str') return { k: 'lit', v: t.v };
    if (t.t === 'op') {
      if (t.v === '(') { const e = orExpr(); if (!op(')')) throw bad('a bracket is not closed'); return e; }
      if (t.v === '-') return { k: 'neg', e: primary() };
      throw bad(`unexpected "${t.v}"`);
    }
    const up = t.v.toUpperCase();
    if (!t.quoted) {
      if (up === 'TRUE' || up === 'FALSE') return { k: 'lit', v: up === 'TRUE' };
      if (up === 'NULL') return { k: 'lit', v: null };
      if ((up === 'DATE' || up === 'DATETIME' || up === 'TIMEOFDAY') && peek()?.t === 'str') return { k: 'lit', v: dateLiteral(up, (toks[p++] as { v: string }).v) };
      if (peek()?.t === 'op' && (peek() as { v: string }).v === '(') {
        p++;
        const args: QNode[] = [];
        if (!op(')')) { do args.push(orExpr()); while (op(',')); if (!op(')')) throw bad(`${t.v}( is not closed`); }
        if (AGGS.has(up)) {
          if (args.length !== 1) throw bad(`${t.v.toLowerCase()} takes one column`);
          if (hasAgg(args[0])) throw bad('an aggregate cannot hold another aggregate');
          return { k: 'agg', fn: up.toLowerCase(), e: args[0] };
        }
        if (SCALAR_FNS.has(up)) return { k: 'fn', fn: up.toLowerCase(), args };
        throw bad(`unknown function ${t.v}`);
      }
    }
    const i = cols.get(up);
    if (i === undefined) throw new CellError('#VALUE!', `Unable to parse query string: no column ${t.v}`);
    return { k: 'col', i, id: up };
  };
  const unary = (): QNode => (op('-') ? { k: 'neg', e: unary() } : primary());
  const mul = (): QNode => { let l = unary(); for (;;) { const t = peek(); if (t?.t === 'op' && (t.v === '*' || t.v === '/')) { p++; l = { k: 'bin', op: t.v, l, r: unary() }; } else return l; } };
  const add = (): QNode => { let l = mul(); for (;;) { const t = peek(); if (t?.t === 'op' && (t.v === '+' || t.v === '-')) { p++; l = { k: 'bin', op: t.v, l, r: mul() }; } else return l; } };
  const cmp = (): QNode => {
    const l = add();
    const t = peek();
    if (t?.t === 'op' && ['=', '!=', '<>', '<', '>', '<=', '>='].includes(t.v)) { p++; return { k: 'bin', op: t.v === '<>' ? '!=' : t.v, l, r: add() }; }
    if (take('IS')) { const not = take('NOT'); need('NULL'); return { k: 'null', e: l, not }; }
    if (take('CONTAINS')) return { k: 'bin', op: 'contains', l, r: add() };
    if (take('STARTS')) { need('WITH'); return { k: 'bin', op: 'starts', l, r: add() }; }
    if (take('ENDS')) { need('WITH'); return { k: 'bin', op: 'ends', l, r: add() }; }
    if (take('MATCHES')) return { k: 'bin', op: 'matches', l, r: add() };
    if (take('LIKE')) return { k: 'bin', op: 'like', l, r: add() };
    return l;
  };
  const notExpr = (): QNode => (take('NOT') ? { k: 'not', e: notExpr() } : cmp());
  const andExpr = (): QNode => { let l = notExpr(); while (take('AND')) l = { k: 'bin', op: 'and', l, r: notExpr() }; return l; };
  function orExpr(): QNode { let l = andExpr(); while (take('OR')) l = { k: 'bin', op: 'or', l, r: andExpr() }; return l; }
  const list = () => { const xs = [orExpr()]; while (op(',')) xs.push(orExpr()); return xs; };

  const q: Query = { select: null, groupBy: [], pivot: [], orderBy: [], offset: 0, labels: new Map() };
  if (take('SELECT')) { if (op('*')) q.select = null; else q.select = list(); }
  if (take('WHERE')) { q.where = orExpr(); if (hasAgg(q.where)) throw bad('aggregates cannot be used in where'); }
  if (take('GROUP')) { need('BY'); q.groupBy = list(); }
  if (take('PIVOT')) q.pivot = list();
  if (take('ORDER')) {
    need('BY');
    do { const e = orExpr(); const desc = take('DESC'); if (!desc) take('ASC'); q.orderBy.push({ e, desc }); } while (op(','));
  }
  const whole = (word: string) => { const t = toks[p++]; if (!t || t.t !== 'num' || !Number.isInteger(t.v)) throw bad(`${word} needs a whole number`); return t.v; };
  if (take('LIMIT')) q.limit = whole('limit');
  if (take('OFFSET')) q.offset = whole('offset');
  if (take('LABEL')) {
    do {
      const e = orExpr();
      const t = toks[p++];
      if (!t || t.t !== 'str') throw bad('label needs a text in quotes');
      q.labels.set(key(e), t.v);
    } while (op(','));
  }
  // FORMAT and OPTIONS change how values look in Google; the values stay the same
  while (take('FORMAT') || take('OPTIONS')) while (p < toks.length && !CLAUSES.some(c => kw(c))) p++;
  if (p < toks.length) {
    throw bad(`unexpected "${toks[p].v}"`);
  }
  return q;
}

function dateLiteral(kind: string, s: string): number {
  const m = /^\s*(?:(\d{4})-(\d{1,2})-(\d{1,2}))?\s*(?:(\d{1,2}):(\d{2})(?::(\d{2})(?:\.\d+)?)?)?\s*$/.exec(s);
  if (!m || (kind !== 'TIMEOFDAY' && !m[1]) || (kind === 'TIMEOFDAY' && !m[4])) throw bad(`"${s}" is not a ${kind.toLowerCase()}`);
  const day = m[1] ? dateToSerial(+m[1], +m[2], +m[3]) : 0;
  const time = m[4] ? (+m[4] * 3600 + +m[5] * 60 + +(m[6] ?? 0)) / 86400 : 0;
  return kind === 'DATE' ? day : day + time;
}

function hasAgg(n: QNode): boolean {
  switch (n.k) {
    case 'agg': return true;
    case 'fn': return n.args.some(hasAgg);
    case 'bin': return hasAgg(n.l) || hasAgg(n.r);
    case 'not': case 'neg': case 'null': return hasAgg(n.e);
    default: return false;
  }
}

/** The text that names an expression (to match LABEL entries and GROUP BY columns). */
function key(n: QNode): string {
  switch (n.k) {
    case 'col': return n.id;
    case 'lit': return typeof n.v === 'string' ? `'${n.v}'` : String(n.v);
    case 'agg': return `${n.fn}(${key(n.e)})`;
    case 'fn': return `${n.fn}(${n.args.map(key).join(', ')})`;
    case 'bin': return `${key(n.l)} ${n.op} ${key(n.r)}`;
    case 'not': return `not ${key(n.e)}`;
    case 'neg': return `-${key(n.e)}`;
    case 'null': return `${key(n.e)} is ${n.not ? 'not ' : ''}null`;
  }
}

const blank = (v: Value | undefined): v is null | '' | undefined => v === null || v === undefined || v === '';

/** Ordering of query values: blanks first, then numbers, text, true/false. Text compares case-sensitively. */
function qcompare(a: Value, b: Value): number {
  if (blank(a) || blank(b)) return blank(a) ? (blank(b) ? 0 : -1) : 1;
  if (typeof a === 'string' && typeof b === 'string') return a < b ? -1 : a > b ? 1 : 0;
  return compareValues(a as never, b as never);
}

const sameType = (a: Value, b: Value) => typeof a === typeof b;

function evalQ(n: QNode, g: Value[][]): Value {
  switch (n.k) {
    case 'col': { const v = g[0]?.[n.i]; return blank(v) ? null : v; }
    case 'lit': return n.v;
    case 'agg': {
      const vals = g.map(r => evalQ(n.e, [r])).filter(v => !blank(v) && !isError(v));
      if (n.fn === 'count') return vals.length;
      if (n.fn === 'min' || n.fn === 'max') {
        if (!vals.length) return null;
        return vals.reduce((m, v) => ((n.fn === 'min' ? qcompare(v, m) < 0 : qcompare(v, m) > 0) ? v : m));
      }
      const nums = vals.filter((v): v is number => typeof v === 'number');
      if (!nums.length) return null;
      const s = cleanFloat(nums.reduce((a, b) => a + b, 0));
      return n.fn === 'sum' ? s : cleanFloat(s / nums.length);
    }
    case 'fn': {
      const a = n.args.map(x => evalQ(x, g));
      if (n.fn === 'now') return Date.now() / 86400000 + 25569;
      if (n.fn === 'upper' || n.fn === 'lower') return blank(a[0]) ? null : n.fn === 'upper' ? String(toText(a[0])).toUpperCase() : String(toText(a[0])).toLowerCase();
      if (n.fn === 'datediff') return typeof a[0] === 'number' && typeof a[1] === 'number' ? Math.floor(a[0]) - Math.floor(a[1]) : null;
      if (typeof a[0] !== 'number') return null;
      if (n.fn === 'todate') return Math.floor(a[0]);
      const d = serialToParts(a[0]);
      switch (n.fn) {
        case 'year': return d.y;
        case 'month': return d.m - 1;     // Google counts months from 0
        case 'day': return d.d;
        case 'quarter': return Math.ceil(d.m / 3);
        case 'dayofweek': return d.dow + 1;
        case 'hour': return d.H;
        case 'minute': return d.M;
        case 'second': return d.S;
      }
      return null;
    }
    case 'not': { const v = evalQ(n.e, g); return typeof v === 'boolean' ? !v : null; }
    case 'neg': { const v = evalQ(n.e, g); return typeof v === 'number' ? -v : null; }
    case 'null': { const v = blank(evalQ(n.e, g)); return n.not ? !v : v; }
    case 'bin': {
      if (n.op === 'and') return evalQ(n.l, g) === true && evalQ(n.r, g) === true;
      if (n.op === 'or') return evalQ(n.l, g) === true || evalQ(n.r, g) === true;
      const l = evalQ(n.l, g), r = evalQ(n.r, g);
      if (blank(l) || blank(r)) return ['+', '-', '*', '/'].includes(n.op) ? null : n.op === '!=' ? blank(l) !== blank(r) : n.op === '=' ? blank(l) && blank(r) : false;
      switch (n.op) {
        case '+': case '-': case '*': case '/': {
          if (typeof l !== 'number' || typeof r !== 'number') return null;
          if (n.op === '/' && r === 0) return null;
          return cleanFloat(n.op === '+' ? l + r : n.op === '-' ? l - r : n.op === '*' ? l * r : l / r);
        }
        case '=': return sameType(l, r) && qcompare(l, r) === 0;
        case '!=': return !sameType(l, r) || qcompare(l, r) !== 0;
        case '<': return sameType(l, r) && qcompare(l, r) < 0;
        case '>': return sameType(l, r) && qcompare(l, r) > 0;
        case '<=': return sameType(l, r) && qcompare(l, r) <= 0;
        case '>=': return sameType(l, r) && qcompare(l, r) >= 0;
      }
      const s = String(toText(l)), t = String(toText(r));
      switch (n.op) {
        case 'contains': return s.includes(t);
        case 'starts': return s.startsWith(t);
        case 'ends': return s.endsWith(t);
        case 'matches': return regex('^(?:' + t + ')$').test(s);
        case 'like': return regex('^' + t.replace(/[.*+?^${}()|[\]\\]/g, '\\$&').replace(/%/g, '[\\s\\S]*').replace(/_/g, '[\\s\\S]') + '$').test(s);
      }
      return null;
    }
  }
}

function regex(p: string): RegExp {
  const slow = slowPatternReason(p);
  if (slow) throw new CellError('#VALUE!', slow);
  try { return new RegExp(p, 'u'); } catch { throw new CellError('#VALUE!', 'That pattern is not a valid regular expression'); }
}

/** Header rows Google would guess: one when the first row is all text and some column has numbers or dates below it. */
function guessHeaders(m: Matrix): number {
  if (m.h < 2) return 0;
  const first = m.rows[0];
  if (!first.some(v => !blank(v)) || first.some(v => !blank(v) && typeof v !== 'string')) return 0;
  for (let c = 0; c < m.w; c++) {
    if (typeof first[c] !== 'string') continue;
    for (let r = 1; r < m.h; r++) { const v = m.get(r, c); if (!blank(v) && typeof v !== 'string') return 1; }
  }
  return 0;
}

/** Run a query over a block of values. */
export function runQuery(data: Matrix, text: string, headers: number): Result {
  const width = data.w;
  if (!data.h || !width) return err('#VALUE!', 'QUERY needs a range or array to read');
  const cols = new Map<string, number>();
  const c1 = data.origin?.range.c1;
  for (let i = 0; i < width; i++) {
    cols.set(`COL${i + 1}`, i);
    if (c1 !== undefined) cols.set(colToLetters(c1 + i), i);
  }
  const q = parseQuery(text, cols);
  const h = headers < 0 ? guessHeaders(data) : Math.min(headers, data.h);
  const names = Array.from({ length: width }, (_, c) => data.rows.slice(0, h).map(r => r[c]).filter(v => !blank(v)).map(v => String(toText(v))).join(' '));
  const body = data.rows.slice(h).filter(r => r.some(v => !blank(v)));
  const rows = q.where ? body.filter(r => evalQ(q.where!, [r]) === true) : body;
  const select = q.select ?? Array.from({ length: width }, (_, i): QNode => ({ k: 'col', i, id: c1 !== undefined ? colToLetters(c1 + i) : `COL${i + 1}` }));

  // the column heading Google shows for an expression
  const heading = (n: QNode): string => {
    const lab = q.labels.get(key(n));
    if (lab !== undefined) return lab;
    if (n.k === 'col') return names[n.i];
    if (n.k === 'agg') return `${n.fn} ${n.e.k === 'col' ? names[n.e.i] || n.e.id.replace(/^COL/, 'Col') : key(n.e)}`;
    return key(n);
  };

  const grouped = q.groupBy.length > 0 || q.pivot.length > 0 || select.some(hasAgg);
  let groups: Value[][][];
  if (grouped) {
    const groupKeys = new Set(q.groupBy.map(key));
    for (const s of select) if (!hasAgg(s) && !groupKeys.has(key(s)) && s.k !== 'lit') return err('#VALUE!', `${heading(s) || key(s)} must be in GROUP BY, or used inside sum, avg, count, min or max`);
    if (q.groupBy.length) {
      const by = new Map<string, Value[][]>();
      for (const r of rows) {
        const k = JSON.stringify(q.groupBy.map(e => evalQ(e, [r])));
        let g = by.get(k); if (!g) by.set(k, g = []); g.push(r);
      }
      groups = [...by.values()];
      // groups come out sorted by their GROUP BY values, as in Google
      groups.sort((a, b) => { for (const e of q.groupBy) { const c = qcompare(evalQ(e, a), evalQ(e, b)); if (c) return c; } return 0; });
    } else groups = [rows];
  } else groups = rows.map(r => [r]);

  // PIVOT: one column per value of the pivot columns, for each aggregate
  const pivotKey = (r: Value[]) => q.pivot.map(e => String(toText(evalQ(e, [r]) ?? ''))).join(', ');
  let pivots: string[] = [];
  if (q.pivot.length) {
    const seen = new Map<string, Value[]>();
    for (const r of rows) { const k = pivotKey(r); if (!seen.has(k)) seen.set(k, q.pivot.map(e => evalQ(e, [r]))); }
    pivots = [...seen.entries()].sort((a, b) => { for (let i = 0; i < q.pivot.length; i++) { const c = qcompare(a[1][i], b[1][i]); if (c) return c; } return 0; }).map(e => e[0]);
  }

  if (q.orderBy.length) {
    const keyed = groups.map(g => ({ g, k: q.orderBy.map(o => evalQ(o.e, g)) }));
    keyed.sort((a, b) => { for (let i = 0; i < q.orderBy.length; i++) { const c = qcompare(a.k[i], b.k[i]); if (c) return q.orderBy[i].desc ? -c : c; } return 0; });
    groups = keyed.map(x => x.g);
  }
  groups = groups.slice(q.offset, q.limit === undefined ? undefined : q.offset + q.limit);

  const aggCount = select.filter(hasAgg).length;
  const head: Value[] = [];
  const cells: ((g: Value[][]) => Value)[] = [];
  for (const s of select) {
    if (q.pivot.length && hasAgg(s)) {
      for (const pv of pivots) {
        head.push(aggCount > 1 ? `${pv} ${heading(s)}` : pv);
        cells.push(g => { const sub = g.filter(r => pivotKey(r) === pv); return sub.length ? evalQ(s, sub) : null; });
      }
    } else {
      head.push(heading(s));
      cells.push(g => evalQ(s, g));
    }
  }
  const out: Value[][] = groups.map(g => cells.map(f => { const v = f(g); return v === undefined ? null : v; }));
  const showHead = h > 0 || grouped || q.labels.size > 0;
  if (showHead) out.unshift(head);
  if (!out.length || !head.length) return err('#N/A', 'Query completed with an empty output');
  return new Matrix(out);
}

// ── SPARKLINE: the picture ────────────────────────────────────────────────

const COLOR = /^(#[0-9a-f]{3,8}|[a-z]{3,20})$/i;

/** An SVG sparkline for the values and Google's options ({"charttype","column";"color","red"}). */
export function sparklineSvg(data: Matrix, options: Matrix | null): string {
  const opt = new Map<string, Value>();
  if (options) for (const row of options.w >= 2 ? options.rows : [options.flat()]) for (let i = 0; i + 1 < row.length; i += 2) if (typeof row[i] === 'string') opt.set((row[i] as string).toLowerCase(), row[i + 1]);
  const color = (k: string, d: string) => { const v = opt.get(k); return typeof v === 'string' && COLOR.test(v) ? v : d; };
  const numOpt = (k: string) => { const v = opt.get(k); return typeof v === 'number' ? v : typeof v === 'string' && v.trim() !== '' && !isNaN(+v) ? +v : undefined; };
  const type = String(opt.get('charttype') ?? 'line').toLowerCase();
  const W = 100, H = 20;
  const vals = data.flat().filter((v): v is number => typeof v === 'number');
  const main = color('color', color('color1', '#1a73e8'));
  const neg = color('negcolor', type === 'winloss' ? '#d93025' : main);
  const parts: string[] = [];
  if (type === 'bar') {
    // one horizontal bar of one or two values, out of max (default: their sum)
    const [a = 0, b = 0] = vals.map(v => Math.max(0, v));
    const total = numOpt('max') ?? (a + b || 1);
    const wa = Math.min(W, (a / total) * W), wb = Math.min(W - wa, (b / total) * W);
    parts.push(`<rect x="0" y="0" width="${wa.toFixed(2)}" height="${H}" fill="${color('color1', main)}"/>`);
    if (wb > 0) parts.push(`<rect x="${wa.toFixed(2)}" y="0" width="${wb.toFixed(2)}" height="${H}" fill="${color('color2', '#9aa0a6')}"/>`);
  } else if (vals.length) {
    const lo = numOpt('ymin') ?? Math.min(...vals, type === 'line' ? Infinity : 0);
    const hi = numOpt('ymax') ?? Math.max(...vals, type === 'line' ? -Infinity : 0);
    const span = hi - lo || 1;
    const y = (v: number) => H - ((Math.min(hi, Math.max(lo, v)) - lo) / span) * H;
    if (type === 'line') {
      const pts = vals.map((v, i) => `${(vals.length === 1 ? W / 2 : (i / (vals.length - 1)) * W).toFixed(2)},${y(v).toFixed(2)}`).join(' ');
      const lw = Math.max(0.5, Math.min(10, numOpt('linewidth') ?? 1));
      parts.push(`<polyline points="${pts}" fill="none" stroke="${main}" stroke-width="${lw}" stroke-linejoin="round" vector-effect="non-scaling-stroke"/>`);
    } else {
      const slot = W / vals.length, bw = slot * 0.8;
      vals.forEach((v, i) => {
        const x = (i * slot + (slot - bw) / 2).toFixed(2);
        if (type === 'winloss') {
          if (v !== 0) parts.push(`<rect x="${x}" y="${v > 0 ? 0 : H / 2}" width="${bw.toFixed(2)}" height="${H / 2}" fill="${v > 0 ? main : neg}"/>`);
        } else {
          const base = y(Math.max(lo, Math.min(hi, 0))), top = y(v);
          parts.push(`<rect x="${x}" y="${Math.min(base, top).toFixed(2)}" width="${bw.toFixed(2)}" height="${Math.max(0.5, Math.abs(base - top)).toFixed(2)}" fill="${v < 0 ? neg : main}"/>`);
        }
      });
    }
  }
  return `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 ${W} ${H}" preserveAspectRatio="none">${parts.join('')}</svg>`;
}

// ── the functions ─────────────────────────────────────────────────────────

/** A piece of SPLIT's result: numbers become numbers, as in Google. */
const splitValue = (s: string): Value => (/^\s*[-+]?(\d+\.?\d*|\.\d+)(e[+-]?\d+)?\s*$/i.test(s) ? Number(s) : s);

export function registerGoogle(def: (names: string | string[], impl: FnImpl) => void, h: Helpers) {
  const { eager, txt, bool, num, asMatrix, isMissing } = h;
  const optArg = (a: Result | undefined) => (a === undefined ? undefined : scalar(a));

  def('QUERY', eager(args => {
    if (args.length < 2 || args.length > 3) return err('#VALUE!', 'QUERY(data, query, [headers])');
    const data = args[0];
    if (!(data instanceof Matrix)) return isError(data) ? data : err('#VALUE!', 'QUERY needs a range or array to read');
    const q = scalar(args[1]);
    if (isError(q)) return q;
    const hv = optArg(args[2]);
    const headers = hv === undefined || isMissing(hv) ? -1 : Math.trunc(num(hv));
    return runQuery(data, txt(q), headers);
  }));

  def('SPLIT', eager(args => {
    if (args.length < 2 || args.length > 4) return err('#VALUE!', 'SPLIT(text, delimiter, [split_by_each], [remove_empty_text])');
    const d = scalar(args[1]);
    if (isError(d)) return d;
    const delim = txt(d);
    if (delim === '') return err('#VALUE!', 'SPLIT needs a delimiter');
    const each = isMissing(optArg(args[2])) ? true : bool(optArg(args[2])!);
    const dropEmpty = isMissing(optArg(args[3])) ? true : bool(optArg(args[3])!);
    const cut = each ? new RegExp('[' + delim.replace(/[\]\\^-]/g, '\\$&') + ']') : null;
    const one = (v: Value): Value[] => {
      if (isError(v)) return [v];
      const s = txt(v);
      let parts = cut ? s.split(cut) : s.split(delim);
      if (dropEmpty) parts = parts.filter(x => x !== '');
      return parts.length ? parts.map(splitValue) : [null];
    };
    const src = asMatrix(args[0]);
    // one row of pieces per text (a range of texts gives one row each, as with ARRAYFORMULA)
    const rows = src.flat().map(one);
    const w = Math.max(...rows.map(r => r.length));
    if (rows.length === 1 && w === 1) return rows[0][0];
    return new Matrix(rows.map(r => Array.from({ length: w }, (_, i) => (i < r.length ? r[i] : null))));
  }));

  def('JOIN', eager(args => {
    if (args.length < 2) return err('#VALUE!', 'JOIN(delimiter, value_or_array1, [value_or_array2], …)');
    const delim = txt(scalar(args[0]));
    const parts: string[] = [];
    for (const a of args.slice(1)) {
      if (a instanceof Matrix && a.h > 1 && a.w > 1) return err('#VALUE!', 'JOIN takes a single row or column; use TEXTJOIN for a block');
      for (const v of a instanceof Matrix ? a.flat() : [a]) {
        if (isError(v)) return v;
        parts.push(txt(v));
      }
    }
    return parts.join(delim);
  }));

  def('COUNTUNIQUE', eager(args => {
    if (!args.length) return err('#VALUE!', 'COUNTUNIQUE(value1, [value2], …)');
    const seen = new Set<string>();
    for (const a of args) {
      for (const v of a instanceof Matrix ? a.flat() : [a]) {
        if (isError(v)) return v;
        if (blank(v)) continue;
        seen.add(typeof v + ':' + String(v));
      }
    }
    return seen.size;
  }));

  // Google's REGEXMATCH is Excel's REGEXTEST without the case option
  def('REGEXMATCH', (nodes, ev, ctx) => (nodes.length !== 2 ? err('#VALUE!', 'REGEXMATCH(text, regular_expression)') : h.registry().get('REGEXTEST')!(nodes, ev, ctx)));

  // Ranges already work value by value here (=A1:A3*2 spills), so ARRAYFORMULA hands back its argument
  def('ARRAYFORMULA', (nodes, ev) => (nodes.length !== 1 || nodes[0].k === 'empty' ? err('#VALUE!', 'ARRAYFORMULA(array_formula)') : ev(nodes[0])));

  // the cell shows the drawing (cellImage.ts); its value is empty text
  def('SPARKLINE', eager(args => {
    if (args.length < 1 || args.length > 2) return err('#VALUE!', 'SPARKLINE(data, [options])');
    if (isError(args[0])) return args[0];
    if (args[1] !== undefined && args[1] instanceof Matrix && args[1].w > 2 && args[1].h > 1) return err('#VALUE!', 'SPARKLINE options are pairs: {"charttype","column";"color","red"}');
    return '';
  }));

  const offline = (names: string[], why: string) => { markUnavailable(names, why); def(names, () => err('#N/A', why)); };
  offline(['IMPORTDATA', 'IMPORTHTML', 'IMPORTXML', 'IMPORTFEED'], 'This Google Sheets function fetches a web page while calculating. MeeBI never fetches on its own: use Data > Import instead.');
  offline(['IMPORTRANGE'], 'IMPORTRANGE reads another Google spreadsheet. Import that file (Data > Get data) and refer to its sheet instead.');
  offline(['GOOGLEFINANCE'], 'GOOGLEFINANCE needs Google\'s market data service. Import the prices as a file instead.');
  offline(['GOOGLETRANSLATE'], 'GOOGLETRANSLATE needs Google\'s online translation service, which MeeBI does not call. DETECTLANGUAGE works offline.');
}

export const HELP_GOOGLE: [string, string, string, string][] = [
  ['QUERY', 'QUERY(data, query, [headers])', 'Picks, filters, groups and sorts rows with Google\'s query language: "select A, sum(C) where B > 10 group by A order by sum(C) desc".', 'Lookup'],
  ['SPLIT', 'SPLIT(text, delimiter, [split_by_each], [remove_empty_text])', 'Splits text at a delimiter into cells across (Google Sheets). Each character of the delimiter splits unless split_by_each is FALSE.', 'Text'],
  ['JOIN', 'JOIN(delimiter, value_or_array1, [value_or_array2], …)', 'Joins values or a row or column with a delimiter between them (Google Sheets).', 'Text'],
  ['COUNTUNIQUE', 'COUNTUNIQUE(value1, [value2], …)', 'Counts the different values, leaving out blanks (Google Sheets).', 'Statistical'],
  ['REGEXMATCH', 'REGEXMATCH(text, regular_expression)', 'TRUE if the text matches a pattern (Google Sheets name for REGEXTEST).', 'Text'],
  ['ARRAYFORMULA', 'ARRAYFORMULA(array_formula)', 'Works a formula out for every value of its ranges and spills the results (Google Sheets).', 'Lookup'],
  ['SPARKLINE', 'SPARKLINE(data, [options])', 'Draws a small line, column, bar or win/loss chart inside the cell (Google Sheets).', 'Information'],
  ['IMPORTDATA', 'IMPORTDATA(url)', 'In Google Sheets, reads a CSV from the web. MeeBI only fetches when you ask: use Data > Import.', 'Web'],
  ['IMPORTHTML', 'IMPORTHTML(url, query, index)', 'In Google Sheets, reads a table or list from a web page. MeeBI only fetches when you ask: use Data > Import.', 'Web'],
  ['IMPORTXML', 'IMPORTXML(url, xpath_query)', 'In Google Sheets, reads values from a web page with a path. MeeBI only fetches when you ask: use Data > Import.', 'Web'],
  ['IMPORTFEED', 'IMPORTFEED(url, [query], [headers], [num_items])', 'In Google Sheets, reads an RSS or Atom feed. MeeBI only fetches when you ask: use Data > Import.', 'Web'],
  ['IMPORTRANGE', 'IMPORTRANGE(spreadsheet_url, range_string)', 'In Google Sheets, reads a range from another spreadsheet. In MeeBI import that file and refer to its sheet.', 'Web'],
  ['GOOGLEFINANCE', 'GOOGLEFINANCE(ticker, [attribute], [start_date], [end_date], [interval])', 'In Google Sheets, market prices from Google. MeeBI does not call that service: import prices as a file.', 'Financial'],
  ['GOOGLETRANSLATE', 'GOOGLETRANSLATE(text, [source_language], [target_language])', 'In Google Sheets, translates text online. MeeBI does not call that service, so it returns #N/A.', 'Text'],
];
