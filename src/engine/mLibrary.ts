// The Power Query M standard library that MeeBI runs: Table.*, Text.*, List.*,
// Number.*, Date.*, Record.*, Splitter/Combiner/Replacer/Comparer, Csv, Json,
// Web.Contents and the open workbook through Excel.CurrentWorkbook and
// Excel.Workbook. A name not listed here stops the query with an error that
// names it (see mEval.ts).

import {
  MValue, MError, MNeedsData, MDate, MDuration, MRecord, MTable, MFunction, MType, MBinary, MCellError, Lazy,
  type Cell, type MCx, type WebRequest, cellValue, mEquals, sortCompare, keyOf, typeOf, findName,
  toText, toNumber, toDate, toLogical, convertTo, roundEven, numberToText, numberText, formatDate, parseDateText,
  dateParts, monthName, dayName, frameToTable,
} from './mValues';
import { dateToSerial } from './values';
import { parseCsvText } from '../io/csv';
import type { TypeSpec } from './mLang';

export const LIBRARY = new Map<string, MValue>();

type Impl = (args: MValue[], cx: MCx) => MValue;
const def = (name: string, min: number, max: number, impl: Impl) => { LIBRARY.set(name, new MFunction(name, impl, min, max)); };
const constant = (name: string, v: MValue) => LIBRARY.set(name, v);

// ── Argument helpers ──────────────────────────────────────────────────────

const argErr = (fn: string, i: number, want: string, v: MValue) => new MError(`${fn} expects ${want} as argument ${i + 1}, but got a ${typeOf(v)}.`);
function tbl(fn: string, v: MValue, i = 0): MTable { if (v instanceof MTable) return v; throw argErr(fn, i, 'a table', v); }
function lst(fn: string, v: MValue, i = 0): MValue[] { if (Array.isArray(v)) return v; throw argErr(fn, i, 'a list', v); }
function rec(fn: string, v: MValue, i = 0): MRecord { if (v instanceof MRecord) return v; throw argErr(fn, i, 'a record', v); }
function func(fn: string, v: MValue, i = 0): MFunction { if (v instanceof MFunction) return v; throw argErr(fn, i, 'a function', v); }
function txt(fn: string, v: MValue, i = 0): string { if (typeof v === 'string') return v; throw argErr(fn, i, 'a text', v); }
function num(fn: string, v: MValue, i = 0): number { if (typeof v === 'number') return v; throw argErr(fn, i, 'a number', v); }
function date(fn: string, v: MValue, i = 0): MDate { if (v instanceof MDate) return v; throw argErr(fn, i, 'a date', v); }
const opt = (v: MValue | undefined): MValue => (v === undefined ? null : v);
/** A column name or a list of names. */
function names(fn: string, v: MValue, i = 1): string[] {
  if (typeof v === 'string') return [v];
  if (Array.isArray(v)) return v.map(x => txt(fn, x, i));
  throw argErr(fn, i, 'a column name or a list of names', v);
}
/** {a, b} or {{a, b}, {c, d}} */
function pairs(v: MValue): MValue[][] {
  if (!Array.isArray(v)) return [];
  return v.length && !Array.isArray(v[0]) ? [v] : (v as MValue[][]);
}
const call = (f: MValue, cx: MCx, ...args: MValue[]) => func('The step', f).call(args, cx);
/** Run a cell-level function: an M error becomes an error in that cell, as in Power Query. */
function cellOf(f: () => MValue): Cell {
  try { return f(); } catch (e) { if (e instanceof MError) return new MCellError(e); throw e; }
}
const order = (cx: MCx) => cx.host.dateOrder ?? 'dmy';
const typeName = (v: MValue): string | undefined => (v instanceof MType ? v.spec.name : undefined);
const MISSING = { Error: 0, Ignore: 1, UseNull: 2 };
function colOrMissing(t: MTable, name: string, missing: MValue): number {
  const i = t.col(name, missing === MISSING.Ignore || missing === MISSING.UseNull);
  return i;
}
const ignoreCase = (c: MValue) => c instanceof MFunction && c.name === 'Comparer.OrdinalIgnoreCase';
const fold = (s: string, ic: boolean) => (ic ? s.toLowerCase() : s);
/** The cell values of a row as a record, for `each` functions. */
const rowRec = (t: MTable, r: Cell[]) => new MRecord(t.columns, r);

// ── Constants ─────────────────────────────────────────────────────────────

const enums: Record<string, Record<string, number>> = {
  Order: { Ascending: 0, Descending: 1 },
  JoinKind: { Inner: 0, LeftOuter: 1, RightOuter: 2, FullOuter: 3, LeftAnti: 4, RightAnti: 5 },
  JoinAlgorithm: { Dynamic: 0, PairwiseHash: 1, SortMerge: 2, LeftHash: 3, RightHash: 4, LeftIndex: 5, RightIndex: 6 },
  MissingField: MISSING,
  QuoteStyle: { None: 0, Csv: 1 },
  ExtraValues: { List: 0, Error: 1, Ignore: 2 },
  Occurrence: { First: 0, Last: 1, All: 2 },
  GroupKind: { Local: 0, Global: 1 },
  RoundingMode: { Up: 0, Down: 1, AwayFromZero: 2, TowardZero: 3, ToEven: 4 },
  Day: { Sunday: 0, Monday: 1, Tuesday: 2, Wednesday: 3, Thursday: 4, Friday: 5, Saturday: 6 },
  RelativePosition: { FromStart: 0, FromEnd: 1 },
  Precision: { Double: 0, Decimal: 1 },
  CsvStyle: { QuoteAfterDelimiter: 0, QuoteAlways: 1 },
  TextEncoding: { Utf8: 65001, Utf16: 1200, Ascii: 20127, Unicode: 1200, BigEndianUnicode: 1201, Windows: 1252 },
  Compression: { None: -1, GZip: 0, Deflate: 1 },
};
for (const [ns, vals] of Object.entries(enums)) for (const [k, v] of Object.entries(vals)) constant(`${ns}.${k}`, v);
for (const t of ['Int64', 'Int32', 'Int16', 'Int8', 'Byte', 'Number', 'Decimal', 'Double', 'Single', 'Currency', 'Percentage', 'Text', 'Date', 'DateTime', 'DateTimeZone', 'Time', 'Duration', 'Logical', 'Binary', 'Any', 'Null', 'List', 'Record', 'Table', 'Function', 'Type', 'Character', 'Guid', 'Uri', 'Password'])
  constant(`${t}.Type`, new MType({ name: ['Number', 'Text', 'Date', 'Logical', 'Time', 'Duration', 'Binary', 'Any', 'Null', 'List', 'Record', 'Table', 'Function', 'Type'].includes(t) ? t.toLowerCase() : t === 'DateTime' ? 'datetime' : t === 'DateTimeZone' ? 'datetimezone' : ['Character', 'Guid', 'Uri', 'Password'].includes(t) ? 'text' : `${t}.Type` }));
constant('Culture.Current', 'en-US');
constant('Number.PI', Math.PI);
constant('Number.E', Math.E);
constant('Number.NaN', NaN);
constant('Number.PositiveInfinity', Infinity);
constant('Number.NegativeInfinity', -Infinity);
constant('Number.Epsilon', Number.EPSILON);

// ── Comparers, replacers, splitters, combiners ────────────────────────────

const ordinal = new MFunction('Comparer.Ordinal', ([a, b]) => sortCompare(a, b), 2, 2);
const ordinalIc = new MFunction('Comparer.OrdinalIgnoreCase', ([a, b]) => sortCompare(typeof a === 'string' ? a.toLowerCase() : a, typeof b === 'string' ? b.toLowerCase() : b), 2, 2);
constant('Comparer.Ordinal', ordinal);
constant('Comparer.OrdinalIgnoreCase', ordinalIc);
def('Comparer.FromCulture', 0, 2, ([, ic]) => (ic === true ? ordinalIc : ordinal));
def('Comparer.Equals', 3, 3, ([c, a, b], cx) => call(c, cx, a, b) === 0);

def('Replacer.ReplaceText', 3, 3, ([v, o, n]) => {
  if (typeof v !== 'string' || typeof o !== 'string' || o === '') return v;
  return v.split(o).join(typeof n === 'string' ? n : n === null ? '' : String(toText(n)));
});
def('Replacer.ReplaceValue', 3, 3, ([v, o, n]) => (mEquals(v, o) ? n : v));

const splitter = (name: string, f: (s: string) => string[]) => new MFunction(name, ([v]) => (v === null ? null : f(String(toText(v)))), 1, 1);
function splitQuoted(s: string, d: string, csv: boolean): string[] {
  if (!csv || !s.includes('"')) return s.split(d);
  const out: string[] = [];
  let cur = '', q = false;
  for (let i = 0; i < s.length; i++) {
    if (s[i] === '"') { if (q && s[i + 1] === '"') { cur += '"'; i++; } else q = !q; continue; }
    if (!q && s.startsWith(d, i)) { out.push(cur); cur = ''; i += d.length - 1; continue; }
    cur += s[i];
  }
  out.push(cur);
  return out;
}
def('Splitter.SplitTextByDelimiter', 1, 3, ([d, qs]) => splitter('Splitter', s => splitQuoted(s, txt('Splitter.SplitTextByDelimiter', d), qs === 1)));
def('Splitter.SplitTextByAnyDelimiter', 1, 3, ([ds]) => {
  const list = lst('Splitter.SplitTextByAnyDelimiter', ds).map(x => String(x));
  return splitter('Splitter', s => {
    const out: string[] = [];
    let cur = '';
    for (let i = 0; i < s.length;) {
      const d = list.find(x => x && s.startsWith(x, i));
      if (d) { out.push(cur); cur = ''; i += d.length; } else cur += s[i++];
    }
    out.push(cur);
    return out;
  });
});
def('Splitter.SplitTextByEachDelimiter', 1, 3, ([ds, , fromEnd]) => {
  const list = lst('Splitter.SplitTextByEachDelimiter', ds).map(x => String(x));
  return splitter('Splitter', s => {
    const out: string[] = [];
    let rest = s;
    for (const d of list) {
      const i = fromEnd === true ? rest.lastIndexOf(d) : rest.indexOf(d);
      if (i < 0 || d === '') break;
      if (fromEnd === true) { out.unshift(rest.slice(i + d.length)); rest = rest.slice(0, i); } else { out.push(rest.slice(0, i)); rest = rest.slice(i + d.length); }
    }
    return fromEnd === true ? [rest, ...out] : [...out, rest];
  });
});
def('Splitter.SplitTextByLengths', 1, 2, ([ls]) => {
  const lens = lst('Splitter.SplitTextByLengths', ls).map(x => num('Splitter.SplitTextByLengths', x));
  return splitter('Splitter', s => { let p = 0; return lens.map(l => { const part = s.slice(p, p + l); p += l; return part; }); });
});
def('Splitter.SplitTextByRepeatedLengths', 1, 2, ([l]) => {
  const n = Math.max(1, num('Splitter.SplitTextByRepeatedLengths', l));
  return splitter('Splitter', s => { const out: string[] = []; for (let i = 0; i < s.length; i += n) out.push(s.slice(i, i + n)); return out.length ? out : ['']; });
});
def('Splitter.SplitTextByPositions', 1, 2, ([ps]) => {
  const pos = lst('Splitter.SplitTextByPositions', ps).map(x => num('Splitter.SplitTextByPositions', x));
  return splitter('Splitter', s => pos.map((p, i) => s.slice(p, i + 1 < pos.length ? pos[i + 1] : undefined)));
});
def('Splitter.SplitTextByWhitespace', 0, 1, () => splitter('Splitter', s => s.split(/\s+/).filter(Boolean)));
def('Splitter.SplitTextByCharacterTransition', 2, 2, ([before, after]) => {
  const test = (spec: MValue, ch: string) => (Array.isArray(spec) ? spec.includes(ch) : spec instanceof MFunction ? spec.call([ch], { host: {} }) === true : false);
  return splitter('Splitter', s => {
    const out: string[] = [];
    let cur = '';
    for (let i = 0; i < s.length; i++) {
      if (i > 0 && test(before, s[i - 1]) && test(after, s[i])) { out.push(cur); cur = ''; }
      cur += s[i];
    }
    out.push(cur);
    return out;
  });
});
constant('Splitter.SplitByNothing', new MFunction('Splitter.SplitByNothing', () => new MFunction('Splitter', ([v]) => [v], 1, 1), 0, 0));
def('Combiner.CombineTextByDelimiter', 1, 2, ([d]) => new MFunction('Combiner', ([l]) => lst('Combiner', l).map(x => (x === null ? '' : toText(x))).join(txt('Combiner.CombineTextByDelimiter', d)), 1, 1));
def('Combiner.CombineTextByEachDelimiter', 1, 2, ([ds]) => new MFunction('Combiner', ([l]) => {
  const d = lst('Combiner', ds).map(String);
  return lst('Combiner', l).map((x, i) => (i ? d[i - 1] ?? '' : '') + (x === null ? '' : toText(x))).join('');
}, 1, 1));
def('Combiner.CombineTextByLengths', 1, 2, ([ls]) => new MFunction('Combiner', ([l]) => lst('Combiner', l).map((x, i) => (x === null ? '' : String(toText(x))).padEnd(num('Combiner', lst('Combiner', ls)[i] ?? 0)).slice(0, num('Combiner', lst('Combiner', ls)[i] ?? 0))).join(''), 1, 1));

// ── Text ──────────────────────────────────────────────────────────────────

const textFn = (name: string, min: number, max: number, f: (s: string, args: MValue[], cx: MCx) => MValue) =>
  def(name, min, max, (args, cx) => (args[0] === null ? null : f(txt(name, args[0]), args.slice(1), cx)));
textFn('Text.Upper', 1, 2, s => s.toUpperCase());
textFn('Text.Lower', 1, 2, s => s.toLowerCase());
textFn('Text.Proper', 1, 2, s => s.toLowerCase().replace(/(^|[^\p{L}\p{N}'])(\p{L})/gu, (_m, a: string, b: string) => a + b.toUpperCase()));
const trimSet = (chars: MValue) => (chars === null || chars === undefined ? null : new Set(Array.isArray(chars) ? chars.map(String) : String(chars).split('')));
function trimWith(s: string, set: Set<string> | null, start: boolean, end: boolean) {
  if (!set) return start && end ? s.trim() : start ? s.trimStart() : s.trimEnd();
  let a = 0, b = s.length;
  if (start) while (a < b && set.has(s[a])) a++;
  if (end) while (b > a && set.has(s[b - 1])) b--;
  return s.slice(a, b);
}
textFn('Text.Trim', 1, 2, (s, [c]) => trimWith(s, trimSet(c), true, true));
textFn('Text.TrimStart', 1, 2, (s, [c]) => trimWith(s, trimSet(c), true, false));
textFn('Text.TrimEnd', 1, 2, (s, [c]) => trimWith(s, trimSet(c), false, true));
textFn('Text.Clean', 1, 1, s => s.replace(/[\x00-\x1F\x7F]/g, ''));   // eslint-disable-line no-control-regex
textFn('Text.Length', 1, 1, s => s.length);
textFn('Text.Contains', 2, 3, (s, [sub, c]) => (sub === null ? null : fold(s, ignoreCase(opt(c))).includes(fold(txt('Text.Contains', sub, 1), ignoreCase(opt(c))))));
textFn('Text.StartsWith', 2, 3, (s, [sub, c]) => (sub === null ? null : fold(s, ignoreCase(opt(c))).startsWith(fold(txt('Text.StartsWith', sub, 1), ignoreCase(opt(c))))));
textFn('Text.EndsWith', 2, 3, (s, [sub, c]) => (sub === null ? null : fold(s, ignoreCase(opt(c))).endsWith(fold(txt('Text.EndsWith', sub, 1), ignoreCase(opt(c))))));
textFn('Text.Start', 2, 2, (s, [n]) => s.slice(0, Math.max(0, num('Text.Start', n, 1))));
textFn('Text.End', 2, 2, (s, [n]) => { const k = num('Text.End', n, 1); return k <= 0 ? '' : s.slice(-k); });
textFn('Text.Middle', 2, 3, (s, [o, c]) => { const a = num('Text.Middle', o, 1); return s.slice(a, opt(c) === null ? undefined : a + num('Text.Middle', c!, 2)); });
textFn('Text.Range', 2, 3, (s, [o, c]) => {
  const a = num('Text.Range', o, 1);
  const n = opt(c) === null ? s.length - a : num('Text.Range', c!, 2);
  if (a < 0 || a > s.length || a + n > s.length) throw new MError('The offset or count is outside the text (Text.Range).');
  return s.slice(a, a + n);
});
textFn('Text.At', 2, 2, (s, [i]) => { const k = num('Text.At', i, 1); if (k < 0 || k >= s.length) throw new MError('The index is outside the text (Text.At).'); return s[k]; });
textFn('Text.Replace', 3, 3, (s, [o, n]) => { const a = txt('Text.Replace', o, 1); return a === '' ? s : s.split(a).join(txt('Text.Replace', n, 2)); });
textFn('Text.ReplaceRange', 4, 4, (s, [o, c, n]) => s.slice(0, num('', o)) + txt('Text.ReplaceRange', n, 3) + s.slice(num('', o) + num('', c)));
textFn('Text.Insert', 3, 3, (s, [o, n]) => s.slice(0, num('Text.Insert', o, 1)) + txt('Text.Insert', n, 2) + s.slice(num('Text.Insert', o, 1)));
textFn('Text.Remove', 2, 2, (s, [c]) => { const set = trimSet(c)!; return [...s].filter(ch => !set.has(ch)).join(''); });
textFn('Text.Select', 2, 2, (s, [c]) => { const set = trimSet(c)!; return [...s].filter(ch => set.has(ch)).join(''); });
textFn('Text.RemoveRange', 2, 3, (s, [o, c]) => s.slice(0, num('', o)) + s.slice(num('', o) + (opt(c) === null ? 1 : num('', c!))));
textFn('Text.Split', 2, 2, (s, [d]) => s.split(txt('Text.Split', d, 1)));
textFn('Text.SplitAny', 2, 2, (s, [d]) => { const set = new Set(txt('Text.SplitAny', d, 1).split('')); const out: string[] = ['']; for (const ch of s) { if (set.has(ch)) out.push(''); else out[out.length - 1] += ch; } return out; });
textFn('Text.PadStart', 2, 3, (s, [n, c]) => s.padStart(num('Text.PadStart', n, 1), opt(c) === null ? ' ' : txt('Text.PadStart', c!, 2)));
textFn('Text.PadEnd', 2, 3, (s, [n, c]) => s.padEnd(num('Text.PadEnd', n, 1), opt(c) === null ? ' ' : txt('Text.PadEnd', c!, 2)));
textFn('Text.Reverse', 1, 1, s => [...s].reverse().join(''));
textFn('Text.Repeat', 2, 2, (s, [n]) => s.repeat(Math.max(0, num('Text.Repeat', n, 1))));
textFn('Text.ToList', 1, 1, s => [...s]);
textFn('Text.PositionOf', 2, 4, (s, [sub, occ, c]) => {
  const ic = ignoreCase(opt(c));
  const a = fold(s, ic), b = fold(txt('Text.PositionOf', sub, 1), ic);
  if (occ === 1) return a.lastIndexOf(b);
  if (occ === 2) { const out: number[] = []; for (let i = a.indexOf(b); i >= 0 && b; i = a.indexOf(b, i + 1)) out.push(i); return out; }
  return a.indexOf(b);
});
textFn('Text.PositionOfAny', 2, 3, (s, [cs]) => { const set = new Set(lst('Text.PositionOfAny', cs, 1).map(String)); return [...s].findIndex(ch => set.has(ch)); });
function delimIndex(v: MValue | undefined): { index: number; fromEnd: boolean } {
  if (v === undefined || v === null) return { index: 0, fromEnd: false };
  if (Array.isArray(v)) return { index: Number(v[0] ?? 0), fromEnd: v[1] === 1 };
  return { index: Number(v), fromEnd: false };
}
function delimPos(s: string, d: string, at: { index: number; fromEnd: boolean }): number {
  if (!d) return -1;
  let pos = -1;
  if (!at.fromEnd) {
    let from = 0;
    for (let k = 0; k <= at.index; k++) { pos = s.indexOf(d, from); if (pos < 0) return -1; from = pos + d.length; }
    return pos;
  }
  let end = s.length;
  for (let k = 0; k <= at.index; k++) { if (end - d.length < 0) return -1; pos = s.lastIndexOf(d, end - d.length); if (pos < 0) return -1; end = pos; }
  return pos;
}
textFn('Text.BeforeDelimiter', 2, 3, (s, [d, i]) => { const dd = txt('Text.BeforeDelimiter', d, 1); const p = delimPos(s, dd, delimIndex(i)); return p < 0 ? s : s.slice(0, p); });
textFn('Text.AfterDelimiter', 2, 3, (s, [d, i]) => { const dd = txt('Text.AfterDelimiter', d, 1); const p = delimPos(s, dd, delimIndex(i)); return p < 0 ? '' : s.slice(p + dd.length); });
textFn('Text.BetweenDelimiters', 3, 5, (s, [a, b, ia, ib]) => {
  const da = txt('Text.BetweenDelimiters', a, 1), db = txt('Text.BetweenDelimiters', b, 2);
  const p = delimPos(s, da, delimIndex(ia));
  if (p < 0) return '';
  const rest = s.slice(p + da.length);
  const q = delimPos(rest, db, delimIndex(ib));
  return q < 0 ? rest : rest.slice(0, q);
});
def('Text.Combine', 1, 2, ([l, d]) => lst('Text.Combine', l).filter(x => x !== null).map(x => txt('Text.Combine', x)).join(opt(d) === null ? '' : txt('Text.Combine', d!, 1)));
def('Text.From', 1, 2, ([v], cx) => toText(v, order(cx)));
def('Text.Format', 2, 3, ([f, a], cx) => txt('Text.Format', f).replace(/#\{(\d+)\}|#\[([^\]]+)\]/g, (_m, i: string | undefined, n: string | undefined) => {
  const v = i !== undefined ? lst('Text.Format', a, 1)[+i] : rec('Text.Format', a, 1).get(n!);
  return v === null || v === undefined ? '' : String(toText(v, order(cx)));
}));
def('Text.NewGuid', 0, 0, () => (globalThis.crypto?.randomUUID?.() ?? `${Math.random().toString(16).slice(2, 10)}-0000-4000-8000-${Math.random().toString(16).slice(2, 14)}`));
def('Text.FromBinary', 1, 2, ([b]) => (b === null ? null : b instanceof MBinary ? binText(b) : txt('Text.FromBinary', b)));
def('Text.ToBinary', 1, 3, ([s]) => (s === null ? null : new MBinary(txt('Text.ToBinary', s), 'text')));
def('Character.FromNumber', 1, 1, ([n]) => (n === null ? null : String.fromCodePoint(num('Character.FromNumber', n))));
def('Character.ToNumber', 1, 1, ([s]) => (s === null ? null : txt('Character.ToNumber', s).codePointAt(0) ?? null));
def('Lines.FromText', 1, 4, ([s]) => (s === null ? null : splitLines(txt('Lines.FromText', s))));
def('Lines.FromBinary', 1, 4, ([b]) => (b === null ? null : splitLines(binText(b as MBinary))));
def('Lines.ToText', 1, 2, ([l, sep]) => lst('Lines.ToText', l).map(x => String(toText(x) ?? '')).join(opt(sep) === null ? '\r\n' : String(sep)) + (opt(sep) === null ? '\r\n' : String(sep)));
function splitLines(s: string): string[] { const out = s.split(/\r\n|\n|\r/); if (out[out.length - 1] === '') out.pop(); return out; }
function binText(b: MBinary): string {
  if (!(b instanceof MBinary)) throw new MError(`Expected a binary (file contents) but got a ${typeOf(b)}.`);
  if (b.text === null) throw new MError(`MeeBI can't read the file ${b.label} from a path. Use Get data > File to pick it, or put its data in a workbook table and use Excel.CurrentWorkbook().`, 'DataSource.Error');
  return b.text;
}

// ── Numbers and logicals ──────────────────────────────────────────────────

const numFn = (name: string, min: number, max: number, f: (n: number, args: MValue[]) => MValue) =>
  def(name, min, max, args => (args[0] === null ? null : f(num(name, args[0]), args.slice(1))));
def('Number.From', 1, 2, ([v]) => toNumber(v));
def('Number.FromText', 1, 2, ([v]) => (v === null ? null : toNumber(txt('Number.FromText', v))));
for (const n of ['Int64.From', 'Int32.From', 'Int16.From', 'Int8.From', 'Byte.From']) def(n, 1, 3, ([v, , m]) => { const x = toNumber(v); return x === null ? null : roundMode(x, 0, opt(m)); });
for (const n of ['Decimal.From', 'Double.From', 'Single.From', 'Percentage.From']) def(n, 1, 2, ([v]) => toNumber(v));
def('Currency.From', 1, 3, ([v]) => { const x = toNumber(v); return x === null ? null : roundEven(x, 4); });
def('Number.ToText', 1, 3, ([n, f]) => (n === null ? null : numberToText(num('Number.ToText', n), opt(f) === null ? undefined : txt('Number.ToText', f!, 1))));
function roundMode(n: number, digits: number, mode: MValue): number {
  const f = Math.pow(10, digits);
  switch (mode) {
    case 0: return Math.ceil(parseFloat((n * f).toFixed(9))) / f;
    case 1: return Math.floor(parseFloat((n * f).toFixed(9))) / f;
    case 2: return roundEven(n, digits, true);
    case 3: return Math.trunc(parseFloat((n * f).toFixed(9))) / f;
    default: return roundEven(n, digits);
  }
}
numFn('Number.Round', 1, 3, (n, [d, m]) => roundMode(n, opt(d) === null ? 0 : num('Number.Round', d!, 1), opt(m)));
numFn('Number.RoundUp', 1, 2, (n, [d]) => roundMode(n, opt(d) === null ? 0 : num('Number.RoundUp', d!, 1), 0));
numFn('Number.RoundDown', 1, 2, (n, [d]) => roundMode(n, opt(d) === null ? 0 : num('Number.RoundDown', d!, 1), 1));
numFn('Number.RoundAwayFromZero', 1, 2, (n, [d]) => roundMode(n, opt(d) === null ? 0 : num('', d!), 2));
numFn('Number.RoundTowardZero', 1, 2, (n, [d]) => roundMode(n, opt(d) === null ? 0 : num('', d!), 3));
numFn('Number.Abs', 1, 1, n => Math.abs(n));
numFn('Number.Sign', 1, 1, n => Math.sign(n));
numFn('Number.Sqrt', 1, 1, n => Math.sqrt(n));
numFn('Number.Exp', 1, 1, n => Math.exp(n));
numFn('Number.Ln', 1, 1, n => Math.log(n));
numFn('Number.Log10', 1, 1, n => Math.log10(n));
numFn('Number.Log', 1, 2, (n, [b]) => (opt(b) === null ? Math.log(n) : Math.log(n) / Math.log(num('Number.Log', b!, 1))));
numFn('Number.Power', 2, 2, (n, [p]) => (p === null ? null : Math.pow(n, num('Number.Power', p, 1))));
numFn('Number.Mod', 2, 3, (n, [d]) => (d === null ? null : n % num('Number.Mod', d, 1)));
numFn('Number.IntegerDivide', 2, 3, (n, [d]) => (d === null ? null : Math.trunc(n / num('Number.IntegerDivide', d, 1))));
numFn('Number.IsNaN', 1, 1, n => Number.isNaN(n));
numFn('Number.IsEven', 1, 1, n => n % 2 === 0);
numFn('Number.IsOdd', 1, 1, n => Math.abs(n % 2) === 1);
numFn('Number.Factorial', 1, 1, n => { let r = 1; for (let i = 2; i <= n; i++) r *= i; return r; });
numFn('Number.Sin', 1, 1, n => Math.sin(n));
numFn('Number.Cos', 1, 1, n => Math.cos(n));
numFn('Number.Tan', 1, 1, n => Math.tan(n));
def('Number.Random', 0, 0, () => Math.random());
def('Number.RandomBetween', 2, 2, ([a, b]) => num('', a) + Math.random() * (num('', b) - num('', a)));
def('Logical.From', 1, 2, ([v]) => toLogical(v));
def('Logical.FromText', 1, 1, ([v]) => (v === null ? null : toLogical(txt('Logical.FromText', v))));
def('Logical.ToText', 1, 1, ([v]) => (v === null ? null : v ? 'true' : 'false'));

// ── Dates, times and durations ────────────────────────────────────────────

const ymd = (y: number, m: number, d: number) => dateToSerial(y, m, d);
const daysIn = (y: number, m: number) => new Date(Date.UTC(y, m, 0)).getUTCDate();
const withKind = (d: MDate, serial: number) => new MDate(d.kind === 'date' ? Math.floor(serial) : serial, d.kind);
const timeOf = (d: MDate) => d.serial - Math.floor(d.serial);
def('#date', 3, 3, ([y, m, d]) => new MDate(ymd(num('#date', y), num('#date', m, 1), num('#date', d, 2)), 'date'));
def('#datetime', 6, 6, ([y, mo, d, h, mi, s]) => new MDate(ymd(num('#datetime', y), num('', mo), num('', d)) + (num('', h) * 3600 + num('', mi) * 60 + num('', s)) / 86400, 'datetime'));
def('#datetimezone', 8, 8, ([y, mo, d, h, mi, s]) => new MDate(ymd(num('', y), num('', mo), num('', d)) + (num('', h) * 3600 + num('', mi) * 60 + num('', s)) / 86400, 'datetime'));
def('#time', 3, 3, ([h, m, s]) => new MDate((num('#time', h) * 3600 + num('', m) * 60 + num('', s)) / 86400, 'time'));
def('#duration', 4, 4, ([d, h, m, s]) => new MDuration(num('#duration', d) + num('', h) / 24 + num('', m) / 1440 + num('', s) / 86400));
const dateFn = (name: string, min: number, max: number, f: (d: MDate, args: MValue[], cx: MCx) => MValue) =>
  def(name, min, max, (args, cx) => (args[0] === null ? null : f(date(name, args[0]), args.slice(1), cx)));
for (const ns of ['Date', 'DateTime']) {
  dateFn(`${ns}.Year`, 1, 1, d => dateParts(d).y);
  dateFn(`${ns}.Month`, 1, 1, d => dateParts(d).m);
  dateFn(`${ns}.Day`, 1, 1, d => dateParts(d).d);
}
dateFn('Date.AddDays', 2, 2, (d, [n]) => withKind(d, d.serial + num('Date.AddDays', n, 1)));
dateFn('Date.AddWeeks', 2, 2, (d, [n]) => withKind(d, d.serial + 7 * num('Date.AddWeeks', n, 1)));
const addMonths = (d: MDate, n: number) => {
  const p = dateParts(d);
  const total = p.y * 12 + (p.m - 1) + n;
  const y = Math.floor(total / 12), m = (total % 12) + 1;
  return withKind(d, ymd(y, m, Math.min(p.d, daysIn(y, m))) + timeOf(d));
};
dateFn('Date.AddMonths', 2, 2, (d, [n]) => addMonths(d, num('Date.AddMonths', n, 1)));
dateFn('Date.AddQuarters', 2, 2, (d, [n]) => addMonths(d, 3 * num('Date.AddQuarters', n, 1)));
dateFn('Date.AddYears', 2, 2, (d, [n]) => addMonths(d, 12 * num('Date.AddYears', n, 1)));
dateFn('Date.StartOfMonth', 1, 1, d => { const p = dateParts(d); return withKind(d, ymd(p.y, p.m, 1)); });
dateFn('Date.EndOfMonth', 1, 1, d => { const p = dateParts(d); return withKind(d, ymd(p.y, p.m, daysIn(p.y, p.m)) + (d.kind === 'date' ? 0 : 86399.9999 / 86400)); });
dateFn('Date.StartOfYear', 1, 1, d => withKind(d, ymd(dateParts(d).y, 1, 1)));
dateFn('Date.EndOfYear', 1, 1, d => withKind(d, ymd(dateParts(d).y, 12, 31)));
dateFn('Date.StartOfQuarter', 1, 1, d => { const p = dateParts(d); return withKind(d, ymd(p.y, Math.floor((p.m - 1) / 3) * 3 + 1, 1)); });
dateFn('Date.EndOfQuarter', 1, 1, d => { const p = dateParts(d); const m = Math.floor((p.m - 1) / 3) * 3 + 3; return withKind(d, ymd(p.y, m, daysIn(p.y, m))); });
const dow = (d: MDate, first: MValue) => (dateParts(d).dow - (typeof first === 'number' ? first : 0) + 7) % 7;
dateFn('Date.DayOfWeek', 1, 2, (d, [f]) => dow(d, opt(f)));
dateFn('Date.StartOfWeek', 1, 2, (d, [f]) => withKind(d, Math.floor(d.serial) - dow(d, opt(f))));
dateFn('Date.EndOfWeek', 1, 2, (d, [f]) => withKind(d, Math.floor(d.serial) - dow(d, opt(f)) + 6));
dateFn('Date.DayOfWeekName', 1, 2, d => dayName(dateParts(d).dow));
dateFn('Date.MonthName', 1, 2, d => monthName(dateParts(d).m));
dateFn('Date.DayOfYear', 1, 1, d => Math.floor(d.serial) - ymd(dateParts(d).y, 1, 1) + 1);
dateFn('Date.QuarterOfYear', 1, 1, d => Math.floor((dateParts(d).m - 1) / 3) + 1);
dateFn('Date.WeekOfYear', 1, 2, (d, [f]) => {
  const jan1 = new MDate(ymd(dateParts(d).y, 1, 1));
  return Math.floor((Math.floor(d.serial) - jan1.serial + dow(jan1, opt(f))) / 7) + 1;
});
dateFn('Date.WeekOfMonth', 1, 2, (d, [f]) => {
  const first = new MDate(ymd(dateParts(d).y, dateParts(d).m, 1));
  return Math.floor((Math.floor(d.serial) - first.serial + dow(first, opt(f))) / 7) + 1;
});
dateFn('Date.DaysInMonth', 1, 1, d => daysIn(dateParts(d).y, dateParts(d).m));
dateFn('Date.IsLeapYear', 1, 1, d => daysIn(dateParts(d).y, 2) === 29);
dateFn('Date.ToRecord', 1, 1, d => MRecord.of({ Year: dateParts(d).y, Month: dateParts(d).m, Day: dateParts(d).d }));
const dateToText = (d: MDate, args: MValue[], cx: MCx) => {
  const f = opt(args[0]);
  const fmt = f instanceof MRecord ? f.get('Format', true) : f;
  return typeof fmt === 'string' ? formatDate(d, fmt) : String(toText(d, order(cx)));
};
for (const ns of ['Date', 'DateTime', 'Time', 'DateTimeZone']) dateFn(`${ns}.ToText`, 1, 3, dateToText);
const fromText = (kind: 'date' | 'datetime') => (args: MValue[], cx: MCx) => {
  if (args[0] === null) return null;
  const s = txt(`${kind === 'date' ? 'Date' : 'DateTime'}.FromText`, args[0]);
  const o = opt(args[1]);
  const fmt = o instanceof MRecord ? o.get('Format', true) : null;
  const culture = o instanceof MRecord ? o.get('Culture', true) : o;
  const ord = typeof culture === 'string' && /^en-US$/i.test(culture) ? 'mdy' : typeof culture === 'string' && culture ? 'dmy' : order(cx);
  let d: MDate | null = null;
  if (typeof fmt === 'string') d = parseWithFormat(s, fmt);
  d ??= parseDateText(s, ord);
  if (!d) throw new MError(`We couldn't parse the input provided as a ${kind === 'date' ? 'Date' : 'DateTime'} value: "${s}"`, 'DataFormat.Error', s);
  return new MDate(kind === 'date' ? Math.floor(d.serial) : d.serial, kind);
};
function parseWithFormat(s: string, fmt: string): MDate | null {
  const parts: string[] = [];
  const re = fmt.replace(/[.*+?^${}()|[\]\\]/g, '\\$&').replace(/yyyy|yy|MMMM|MMM|MM|M|dd|d|HH|H|mm|ss/g, t => { parts.push(t); return t.startsWith('MMM') ? '([A-Za-z]+)' : '(\\d+)'; });
  const m = new RegExp(`^${re}$`).exec(s.trim());
  if (!m) return null;
  let y = 1900, mo = 1, d = 1, h = 0, mi = 0, se = 0;
  parts.forEach((p, i) => {
    const v = m[i + 1];
    if (p === 'yyyy') y = +v; else if (p === 'yy') y = 2000 + +v;
    else if (p.startsWith('MMM')) mo = ['jan', 'feb', 'mar', 'apr', 'may', 'jun', 'jul', 'aug', 'sep', 'oct', 'nov', 'dec'].indexOf(v.slice(0, 3).toLowerCase()) + 1;
    else if (p[0] === 'M') mo = +v; else if (p[0] === 'd') d = +v; else if (p[0] === 'H') h = +v; else if (p === 'mm') mi = +v; else if (p === 'ss') se = +v;
  });
  return mo > 0 ? new MDate(ymd(y, mo, d) + (h * 3600 + mi * 60 + se) / 86400, h || mi || se ? 'datetime' : 'date') : null;
}
def('Date.FromText', 1, 2, fromText('date'));
def('DateTime.FromText', 1, 2, fromText('datetime'));
def('Date.From', 1, 2, ([v], cx) => toDate(v, order(cx), 'date'));
def('DateTime.From', 1, 2, ([v], cx) => toDate(v, order(cx), 'datetime'));
def('DateTimeZone.From', 1, 2, ([v], cx) => toDate(v, order(cx), 'datetime'));
def('Time.From', 1, 2, ([v], cx) => convertTo(v, 'time', order(cx)));
dateFn('DateTime.Date', 1, 1, d => new MDate(Math.floor(d.serial), 'date'));
dateFn('DateTime.Time', 1, 1, d => new MDate(timeOf(d), 'time'));
dateFn('Time.Hour', 1, 1, d => dateParts(d).H);
dateFn('Time.Minute', 1, 1, d => dateParts(d).M);
dateFn('Time.Second', 1, 1, d => dateParts(d).S);
dateFn('DateTime.AddZone', 2, 3, d => d);
dateFn('DateTimeZone.RemoveZone', 1, 1, d => d);
dateFn('DateTimeZone.SwitchZone', 2, 3, d => d);
dateFn('DateTimeZone.ToLocal', 1, 1, d => d);
const nowLocal = () => { const n = new Date(); return new MDate(ymd(n.getFullYear(), n.getMonth() + 1, n.getDate()) + (n.getHours() * 3600 + n.getMinutes() * 60 + n.getSeconds()) / 86400, 'datetime'); };
const nowUtc = () => { const n = new Date(); return new MDate(ymd(n.getUTCFullYear(), n.getUTCMonth() + 1, n.getUTCDate()) + (n.getUTCHours() * 3600 + n.getUTCMinutes() * 60 + n.getUTCSeconds()) / 86400, 'datetime'); };
for (const n of ['DateTime.LocalNow', 'DateTime.FixedLocalNow', 'DateTimeZone.LocalNow', 'DateTimeZone.FixedLocalNow']) def(n, 0, 0, nowLocal);
for (const n of ['DateTimeZone.UtcNow', 'DateTimeZone.FixedUtcNow']) def(n, 0, 0, nowUtc);
const isIn = (name: string, test: (d: MDate, now: MDate) => boolean) => dateFn(name, 1, 1, d => test(d, nowLocal()));
isIn('Date.IsInCurrentYear', (d, n) => dateParts(d).y === dateParts(n).y);
isIn('Date.IsInCurrentMonth', (d, n) => dateParts(d).y === dateParts(n).y && dateParts(d).m === dateParts(n).m);
isIn('Date.IsInPreviousYear', (d, n) => dateParts(d).y === dateParts(n).y - 1);
isIn('Date.IsInNextYear', (d, n) => dateParts(d).y === dateParts(n).y + 1);
dateFn('Date.IsInPreviousNDays', 2, 2, (d, [k]) => { const t = Math.floor(nowLocal().serial); const x = Math.floor(d.serial); return x < t && x >= t - num('', k); });
dateFn('Date.IsInNextNDays', 2, 2, (d, [k]) => { const t = Math.floor(nowLocal().serial); const x = Math.floor(d.serial); return x > t && x <= t + num('', k); });
const durFn = (name: string, f: (d: number) => number) => def(name, 1, 1, ([v]) => (v === null ? null : v instanceof MDuration ? f(v.days) : (() => { throw argErr(name, 0, 'a duration', v); })()));
durFn('Duration.Days', d => Math.trunc(d));
durFn('Duration.Hours', d => Math.trunc((d * 24) % 24));
durFn('Duration.Minutes', d => Math.trunc((d * 1440) % 60));
durFn('Duration.Seconds', d => Math.round((d * 86400) % 60));
durFn('Duration.TotalDays', d => d);
durFn('Duration.TotalHours', d => d * 24);
durFn('Duration.TotalMinutes', d => d * 1440);
durFn('Duration.TotalSeconds', d => d * 86400);
def('Duration.From', 1, 1, ([v]) => (v === null ? null : v instanceof MDuration ? v : new MDuration(toNumber(v) ?? 0)));
def('Duration.ToText', 1, 2, ([v]) => (v === null ? null : toText(v)));

// ── Lists ─────────────────────────────────────────────────────────────────

const nums = (fn: string, l: MValue[]) => l.filter(x => x !== null).map(x => (x instanceof MDuration ? x.days : num(fn, x)));
def('List.Sum', 1, 2, ([l]) => { const xs = lst('List.Sum', l); if (xs.some(x => x instanceof MDuration)) return new MDuration(nums('List.Sum', xs).reduce((a, b) => a + b, 0)); const n = nums('List.Sum', xs); return n.length ? n.reduce((a, b) => a + b, 0) : null; });
def('List.Product', 1, 2, ([l]) => { const n = nums('List.Product', lst('List.Product', l)); return n.length ? n.reduce((a, b) => a * b, 1) : null; });
def('List.Average', 1, 2, ([l]) => {
  const xs = lst('List.Average', l).filter(x => x !== null);
  if (!xs.length) return null;
  if (xs.every(x => x instanceof MDate)) return new MDate(xs.reduce((a: number, x) => a + (x as MDate).serial, 0) / xs.length, (xs[0] as MDate).kind);
  const n = nums('List.Average', xs);
  return n.reduce((a, b) => a + b, 0) / n.length;
});
def('List.Median', 1, 2, ([l]) => {
  const xs = lst('List.Median', l).filter(x => x !== null).sort(sortCompare);
  if (!xs.length) return null;
  const m = Math.floor(xs.length / 2);
  return xs.length % 2 ? xs[m] : typeof xs[m] === 'number' ? ((xs[m - 1] as number) + (xs[m] as number)) / 2 : xs[m - 1];
});
def('List.Mode', 1, 2, ([l]) => {
  const counts = new Map<string, { v: MValue; n: number }>();
  for (const x of lst('List.Mode', l)) { const k = keyOf(x); const c = counts.get(k) ?? { v: x, n: 0 }; c.n++; counts.set(k, c); }
  let best: { v: MValue; n: number } | null = null;
  for (const c of counts.values()) if (!best || c.n > best.n) best = c;
  if (!best) throw new MError('List.Mode needs a list with at least one item.');
  return best.v;
});
def('List.StandardDeviation', 1, 1, ([l]) => {
  const n = nums('List.StandardDeviation', lst('List.StandardDeviation', l));
  if (n.length < 2) return null;
  const mean = n.reduce((a, b) => a + b, 0) / n.length;
  return Math.sqrt(n.reduce((a, b) => a + (b - mean) ** 2, 0) / (n.length - 1));
});
def('List.Count', 1, 1, ([l]) => lst('List.Count', l).length);
def('List.NonNullCount', 1, 1, ([l]) => lst('List.NonNullCount', l).filter(x => x !== null).length);
const extreme = (name: string, sign: 1 | -1) => def(name, 1, 4, ([l, dflt, crit], cx) => {
  const xs = lst(name, l).filter(x => x !== null);
  if (!xs.length) return opt(dflt);
  const cmp = sorter(opt(crit), cx);
  return xs.reduce((a, b) => (sign * cmp(b, a) > 0 ? b : a));
});
extreme('List.Max', 1);
extreme('List.Min', -1);
const extremeN = (name: string, sign: 1 | -1) => def(name, 2, 4, ([l, n, crit], cx) => {
  const cmp = sorter(opt(crit), cx);
  const xs = lst(name, l).filter(x => x !== null).sort((a, b) => sign * cmp(b, a));
  return typeof n === 'number' ? xs.slice(0, n) : takeWhile(xs, func(name, n, 1), cx);
});
extremeN('List.MaxN', 1);
extremeN('List.MinN', -1);
def('List.Distinct', 1, 2, ([l, c]) => {
  const ic = ignoreCase(opt(c));
  const seen = new Set<string>();
  return lst('List.Distinct', l).filter(x => { const k = keyOf(ic && typeof x === 'string' ? x.toLowerCase() : x); if (seen.has(k)) return false; seen.add(k); return true; });
});
def('List.First', 1, 2, ([l, d]) => { const xs = lst('List.First', l); return xs.length ? xs[0] : opt(d); });
def('List.Last', 1, 2, ([l, d]) => { const xs = lst('List.Last', l); return xs.length ? xs[xs.length - 1] : opt(d); });
function takeWhile<T>(xs: T[], f: MFunction, cx: MCx, toArg: (x: T) => MValue = x => x as MValue): T[] {
  const out: T[] = [];
  for (const x of xs) { if (f.call([toArg(x)], cx) !== true) break; out.push(x); }
  return out;
}
def('List.FirstN', 2, 2, ([l, n], cx) => { const xs = lst('List.FirstN', l); return typeof n === 'number' ? xs.slice(0, Math.max(0, n)) : takeWhile(xs, func('List.FirstN', n, 1), cx); });
def('List.LastN', 1, 2, ([l, n], cx) => { const xs = lst('List.LastN', l); const k = opt(n) === null ? 1 : n; return typeof k === 'number' ? (k <= 0 ? [] : xs.slice(-k)) : takeWhile([...xs].reverse(), func('List.LastN', k, 1), cx).reverse(); });
const skip = (name: string) => def(name, 1, 2, ([l, n], cx) => { const xs = lst(name, l); const k = opt(n) === null ? 1 : n; return typeof k === 'number' ? xs.slice(Math.max(0, k)) : xs.slice(takeWhile(xs, func(name, k, 1), cx).length); });
skip('List.Skip');
skip('List.RemoveFirstN');
def('List.RemoveLastN', 1, 2, ([l, n]) => { const xs = lst('List.RemoveLastN', l); const k = opt(n) === null ? 1 : num('', n!); return k <= 0 ? xs : xs.slice(0, -k); });
def('List.Range', 2, 3, ([l, o, c]) => { const xs = lst('List.Range', l); const a = num('List.Range', o, 1); return xs.slice(a, opt(c) === null ? undefined : a + num('List.Range', c!, 2)); });
def('List.Select', 2, 2, ([l, f], cx) => lst('List.Select', l).filter(x => func('List.Select', f, 1).call([x], cx) === true));
def('List.Transform', 2, 2, ([l, f], cx) => lst('List.Transform', l).map(x => func('List.Transform', f, 1).call([x], cx)));
def('List.TransformMany', 3, 3, ([l, f, g], cx) => lst('List.TransformMany', l).flatMap(x => lst('List.TransformMany', call(f, cx, x)).map(y => call(g, cx, x, y))));
def('List.Contains', 2, 3, ([l, v, c]) => { const ic = ignoreCase(opt(c)); return lst('List.Contains', l).some(x => (ic && typeof x === 'string' && typeof v === 'string' ? x.toLowerCase() === v.toLowerCase() : mEquals(x, v))); });
def('List.ContainsAny', 2, 3, ([l, vs]) => lst('List.ContainsAny', vs, 1).some(v => lst('List.ContainsAny', l).some(x => mEquals(x, v))));
def('List.ContainsAll', 2, 3, ([l, vs]) => lst('List.ContainsAll', vs, 1).every(v => lst('List.ContainsAll', l).some(x => mEquals(x, v))));
def('List.IsEmpty', 1, 1, ([l]) => lst('List.IsEmpty', l).length === 0);
def('List.Sort', 1, 2, ([l, c], cx) => [...lst('List.Sort', l)].sort(sorter(opt(c), cx)));
def('List.Reverse', 1, 1, ([l]) => [...lst('List.Reverse', l)].reverse());
def('List.RemoveNulls', 1, 1, ([l]) => lst('List.RemoveNulls', l).filter(x => x !== null));
def('List.RemoveItems', 2, 2, ([l, r]) => lst('List.RemoveItems', l).filter(x => !lst('List.RemoveItems', r, 1).some(y => mEquals(x, y))));
def('List.RemoveMatchingItems', 2, 3, ([l, r, c]) => { const ic = ignoreCase(opt(c)); return lst('List.RemoveMatchingItems', l).filter(x => !lst('', r).some(y => (ic && typeof x === 'string' && typeof y === 'string' ? x.toLowerCase() === y.toLowerCase() : mEquals(x, y)))); });
def('List.ReplaceValue', 4, 4, ([l, o, n, r], cx) => lst('List.ReplaceValue', l).map(x => call(r, cx, x, o, n)));
def('List.Numbers', 2, 3, ([s, c, i]) => { const n = num('List.Numbers', c, 1); const step = opt(i) === null ? 1 : num('', i!); return Array.from({ length: Math.max(0, n) }, (_, k) => num('List.Numbers', s) + k * step); });
def('List.Dates', 3, 3, ([s, c, st]) => { const d = date('List.Dates', s); const step = st instanceof MDuration ? st.days : 1; return Array.from({ length: Math.max(0, num('List.Dates', c, 1)) }, (_, k) => new MDate(d.serial + k * step, d.kind)); });
def('List.DateTimes', 3, 3, ([s, c, st]) => { const d = date('List.DateTimes', s); const step = st instanceof MDuration ? st.days : 1; return Array.from({ length: Math.max(0, num('List.DateTimes', c, 1)) }, (_, k) => new MDate(d.serial + k * step, 'datetime')); });
def('List.Generate', 3, 4, ([init, cond, next, sel], cx) => {
  const out: MValue[] = [];
  for (let v = call(init, cx); call(cond, cx, v) === true; v = call(next, cx, v)) {
    out.push(opt(sel) === null ? v : call(sel, cx, v));
    if (out.length > 1_000_000) throw new MError('List.Generate made more than a million items; check its condition.');
  }
  return out;
});
def('List.Accumulate', 3, 3, ([l, seed, f], cx) => lst('List.Accumulate', l).reduce((s: MValue, x) => call(f, cx, s, x), seed));
def('List.Zip', 1, 1, ([ls]) => { const xs = lst('List.Zip', ls).map(x => lst('List.Zip', x)); const n = Math.max(0, ...xs.map(x => x.length)); return Array.from({ length: n }, (_, i) => xs.map(x => (i < x.length ? x[i] : null))); });
def('List.Combine', 1, 1, ([ls]) => lst('List.Combine', ls).flatMap(x => lst('List.Combine', x)));
def('List.PositionOf', 2, 4, ([l, v, occ]) => { const xs = lst('List.PositionOf', l); if (occ === 2) return xs.map((x, i) => (mEquals(x, v) ? i : -1)).filter(i => i >= 0); if (occ === 1) { for (let i = xs.length - 1; i >= 0; i--) if (mEquals(xs[i], v)) return i; return -1; } return xs.findIndex(x => mEquals(x, v)); });
def('List.PositionOfAny', 2, 4, ([l, vs]) => lst('List.PositionOfAny', l).findIndex(x => lst('', vs).some(v => mEquals(x, v))));
def('List.Positions', 1, 1, ([l]) => lst('List.Positions', l).map((_, i) => i));
def('List.Union', 1, 2, ([ls]) => { const out: MValue[] = []; const seen = new Set<string>(); for (const l of lst('List.Union', ls)) for (const x of lst('List.Union', l)) { const k = keyOf(x); if (!seen.has(k)) { seen.add(k); out.push(x); } } return out; });
def('List.Intersect', 1, 2, ([ls]) => { const xs = lst('List.Intersect', ls).map(l => lst('List.Intersect', l)); if (!xs.length) return []; return xs[0].filter((x, i, a) => a.findIndex(y => mEquals(x, y)) === i && xs.every(l => l.some(y => mEquals(x, y)))); });
def('List.Difference', 2, 3, ([a, b]) => { const rest = [...lst('List.Difference', b, 1)]; return lst('List.Difference', a).filter(x => { const i = rest.findIndex(y => mEquals(x, y)); if (i >= 0) { rest.splice(i, 1); return false; } return true; }); });
def('List.AnyTrue', 1, 1, ([l]) => lst('List.AnyTrue', l).some(x => x === true));
def('List.AllTrue', 1, 1, ([l]) => lst('List.AllTrue', l).every(x => x === true));
def('List.MatchesAny', 2, 2, ([l, f], cx) => lst('List.MatchesAny', l).some(x => call(f, cx, x) === true));
def('List.MatchesAll', 2, 2, ([l, f], cx) => lst('List.MatchesAll', l).every(x => call(f, cx, x) === true));
def('List.Split', 2, 2, ([l, n]) => { const xs = lst('List.Split', l); const k = Math.max(1, num('List.Split', n, 1)); const out: MValue[] = []; for (let i = 0; i < xs.length; i += k) out.push(xs.slice(i, i + k)); return out; });
def('List.Repeat', 2, 2, ([l, n]) => { const xs = lst('List.Repeat', l); return Array.from({ length: Math.max(0, num('', n)) }, () => xs).flat(); });
def('List.InsertRange', 3, 3, ([l, i, vs]) => { const xs = [...lst('List.InsertRange', l)]; xs.splice(num('', i), 0, ...lst('', vs)); return xs; });
def('List.RemoveRange', 2, 3, ([l, i, c]) => { const xs = [...lst('List.RemoveRange', l)]; xs.splice(num('', i), opt(c) === null ? 1 : num('', c!)); return xs; });
def('List.Single', 1, 1, ([l]) => { const xs = lst('List.Single', l); if (xs.length !== 1) throw new MError('List.Single needs a list with exactly one item.'); return xs[0]; });
def('List.SingleOrDefault', 1, 2, ([l, d]) => { const xs = lst('List.SingleOrDefault', l); if (xs.length > 1) throw new MError('List.SingleOrDefault found more than one item.'); return xs.length ? xs[0] : opt(d); });
def('List.Alternate', 2, 4, ([l, c, r, o]) => { const xs = lst('List.Alternate', l); const skipN = num('', c), keep = opt(r) === null ? 1 : num('', r!), off = opt(o) === null ? 0 : num('', o!); return xs.filter((_, i) => i < off || ((i - off) % (skipN + keep)) >= skipN); });
for (const n of ['List.Buffer', 'Table.Buffer', 'Binary.Buffer', 'Table.StopFolding', 'Table.AddKey', 'Table.ReplaceKeys', 'Value.ReplaceMetadata', 'Value.RemoveMetadata', 'Table.ConformToPageReader']) def(n, 1, 4, ([v]) => v);

/** A sort comparer from M sort criteria: Order.Descending, a key function, a comparer, or {fn, order}. */
function sorter(crit: MValue, cx: MCx): (a: MValue, b: MValue) => number {
  if (crit === null || crit === 0) return sortCompare;
  if (crit === 1) return (a, b) => -sortCompare(a, b);
  if (crit instanceof MFunction) {
    if (crit.min >= 2) return (a, b) => num('comparer', crit.call([a, b], cx));
    return (a, b) => sortCompare(crit.call([a], cx), crit.call([b], cx));
  }
  if (Array.isArray(crit) && crit.length === 2 && (crit[1] === 0 || crit[1] === 1)) {
    const inner = sorter(crit[0], cx);
    return crit[1] === 1 ? (a, b) => -inner(a, b) : inner;
  }
  throw new MError('That sort order is not understood: use Order.Ascending, Order.Descending or each … .');
}

// ── Records and values ────────────────────────────────────────────────────

def('Record.Field', 2, 2, ([r, n]) => rec('Record.Field', r).get(txt('Record.Field', n, 1)));
def('Record.FieldOrDefault', 2, 3, ([r, n, d]) => { const x = r === null ? null : rec('Record.FieldOrDefault', r); return x && x.has(txt('', n)) ? x.get(txt('', n)) : opt(d); });
def('Record.FieldNames', 1, 1, ([r]) => [...rec('Record.FieldNames', r).names]);
def('Record.FieldValues', 1, 1, ([r]) => rec('Record.FieldValues', r).values());
def('Record.ToList', 1, 1, ([r]) => rec('Record.ToList', r).values());
def('Record.FieldCount', 1, 1, ([r]) => rec('Record.FieldCount', r).names.length);
def('Record.HasFields', 2, 2, ([r, n]) => names('Record.HasFields', n).every(x => rec('Record.HasFields', r).has(x)));
def('Record.AddField', 3, 4, ([r, n, v]) => { const x = rec('Record.AddField', r); const nm = txt('Record.AddField', n, 1); if (x.has(nm)) throw new MError(`The field '${nm}' already exists in the record.`); return new MRecord([...x.names, nm], [...x.cells, v]); });
def('Record.RemoveFields', 2, 3, ([r, n, m]) => { const x = rec('Record.RemoveFields', r); const drop = names('Record.RemoveFields', n); if (m !== MISSING.Ignore) for (const d of drop) if (!x.has(d)) throw new MError(`The field '${d}' of the record wasn't found.`); const keep = x.names.map((nm, i) => i).filter(i => !drop.includes(x.names[i])); return new MRecord(keep.map(i => x.names[i]), keep.map(i => x.cells[i])); });
def('Record.SelectFields', 2, 3, ([r, n, m]) => { const x = rec('Record.SelectFields', r); const want = names('Record.SelectFields', n); return new MRecord(want.filter(w => x.has(w) || m === MISSING.UseNull), want.filter(w => x.has(w) || m === MISSING.UseNull).map(w => (x.has(w) ? x.cells[x.idx(w)] : null))); });
def('Record.RenameFields', 2, 3, ([r, rn]) => { const x = rec('Record.RenameFields', r); const nn = [...x.names]; for (const [o, n] of pairs(rn)) { const i = x.idx(String(o)); if (i >= 0) nn[i] = String(n); } return new MRecord(nn, x.cells); });
def('Record.ReorderFields', 2, 3, ([r, n]) => { const x = rec('Record.ReorderFields', r); const want = names('Record.ReorderFields', n); const rest = x.names.filter(nm => !want.includes(nm)); const all = [...want.filter(w => x.has(w)), ...rest]; return new MRecord(all, all.map(nm => x.cells[x.idx(nm)])); });
def('Record.TransformFields', 2, 3, ([r, ops], cx) => { const x = rec('Record.TransformFields', r); const cells = [...x.cells]; for (const [n, f] of pairs(ops)) { const i = x.idx(String(n)); if (i >= 0) cells[i] = call(f, cx, cellValue(x.cells[i])); } return new MRecord(x.names, cells); });
def('Record.Combine', 1, 1, ([ls]) => lst('Record.Combine', ls).reduce((a: MRecord, b) => { const r = rec('Record.Combine', b); const nn = [...a.names], cc = [...a.cells]; r.names.forEach((n, i) => { const j = nn.indexOf(n); if (j >= 0) cc[j] = r.cells[i]; else { nn.push(n); cc.push(r.cells[i]); } }); return new MRecord(nn, cc); }, new MRecord([], [])));
def('Record.FromList', 2, 2, ([vs, ns]) => { const v = lst('Record.FromList', vs); const n = Array.isArray(ns) ? ns.map(String) : ns instanceof MType ? (ns.spec.columns ?? []).map(c => c.name) : []; return new MRecord(n, n.map((_, i) => v[i] ?? null)); });
def('Record.ToTable', 1, 1, ([r]) => { const x = rec('Record.ToTable', r); return new MTable(['Name', 'Value'], x.names.map((n, i) => [n, x.cells[i]])); });
def('Record.FromTable', 1, 1, ([t]) => { const x = tbl('Record.FromTable', t); const ni = x.col('Name'), vi = x.col('Value'); return new MRecord(x.rows.map(r => String(cellValue(r[ni]))), x.rows.map(r => r[vi])); });
def('Value.Is', 2, 2, ([v, t]) => (t instanceof MType ? isTypeOf(v, t.spec) : false));
def('Value.As', 2, 2, ([v, t]) => { if (t instanceof MType && !isTypeOf(v, t.spec)) throw new MError(`We cannot convert a value of type ${typeOf(v)} to type ${t.spec.name}.`); return v; });
def('Value.Type', 1, 1, ([v]) => new MType({ name: typeOf(v).toLowerCase(), ...(v instanceof MTable ? { columns: v.columns.map((c, i) => ({ name: c, type: { name: v.types[i] ?? 'any' } })) } : {}) }));
def('Value.Equals', 2, 3, ([a, b]) => mEquals(a, b));
def('Value.NullableEquals', 2, 3, ([a, b]) => (a === null || b === null ? null : mEquals(a, b)));
def('Value.Compare', 2, 3, ([a, b]) => sortCompare(a, b));
def('Value.FromText', 1, 2, ([s], cx) => {
  if (s === null) return null;
  const t = txt('Value.FromText', s);
  if (/^(true|false)$/i.test(t.trim())) return /^true$/i.test(t.trim());
  const n = /^[+-]?(\d+\.?\d*|\.\d+)([eE][+-]?\d+)?$/.test(t.trim()) ? Number(t) : null;
  if (n !== null) return n;
  return parseDateText(t, order(cx)) ?? t;
});
def('Value.ReplaceType', 2, 2, ([v, t]) => {
  if (v instanceof MTable && t instanceof MType && t.spec.columns) {
    const cols = t.spec.columns;
    return new MTable(v.columns.map((c, i) => cols[i]?.name ?? c), v.rows, v.columns.map((_, i) => cols[i]?.type.name ?? v.types[i]));
  }
  return v;
});
def('Value.Metadata', 1, 1, () => new MRecord([], []));
def('Function.Invoke', 2, 2, ([f, a], cx) => func('Function.Invoke', f).call(lst('Function.Invoke', a, 1), cx));
def('Error.Record', 1, 3, ([r, m, d]) => MRecord.of({ Reason: r, Message: opt(m), Detail: opt(d) }));
def('Type.TableColumn', 2, 2, ([t, c]) => { const sp = t instanceof MType ? t.spec.columns?.find(x => x.name === c) : undefined; return new MType(sp?.type ?? { name: 'any' }); });
def('Type.Is', 2, 2, ([a, b]) => a instanceof MType && b instanceof MType && (b.spec.name === 'any' || a.spec.name === b.spec.name));

function isTypeOf(v: MValue, spec: TypeSpec): boolean {
  if (v === null) return !!spec.nullable || spec.name === 'any' || spec.name === 'null';
  const t = typeOf(v).toLowerCase();
  if (spec.name === 'any' || spec.name === 'anynonnull') return true;
  if (/Int|Number|Decimal|Currency|Percentage|Double|Single|Byte/.test(spec.name)) return t === 'number';
  return t === spec.name.toLowerCase();
}

// ── Tables ────────────────────────────────────────────────────────────────

const colNames = (n: number) => Array.from({ length: n }, (_, i) => `Column${i + 1}`);
/** Column names from a list of names, a type table […], or a count. */
function columnSpec(v: MValue | undefined, width: number): { names: string[]; types: (string | undefined)[] } {
  if (v instanceof MType && v.spec.columns) return { names: v.spec.columns.map(c => c.name), types: v.spec.columns.map(c => c.type.name) };
  if (Array.isArray(v)) return { names: v.map(String), types: [] };
  if (typeof v === 'number') return { names: colNames(v), types: [] };
  return { names: colNames(width), types: [] };
}

def('#table', 2, 2, ([c, r]) => {
  const rows = lst('#table', r, 1).map(x => lst('#table', x, 1));
  const spec = columnSpec(c ?? undefined, Math.max(0, ...rows.map(x => x.length)));
  return new MTable(spec.names, rows.map(x => spec.names.map((_, i) => x[i] ?? null)), spec.types);
});
def('Table.FromRecords', 1, 3, ([l, c, m]) => {
  const recs = lst('Table.FromRecords', l).map(x => rec('Table.FromRecords', x));
  const spec = c instanceof MType || Array.isArray(c) ? columnSpec(c, 0).names : (() => { const ns: string[] = []; for (const r of recs) for (const n of r.names) if (!ns.includes(n)) ns.push(n); return ns; })();
  return new MTable(spec, recs.map(r => spec.map(n => { const i = r.idx(n); if (i < 0 && m !== MISSING.UseNull && m !== MISSING.Ignore && (c instanceof MType || Array.isArray(c))) return new MCellError(new MError(`The field '${n}' of the record wasn't found.`)); return i < 0 ? null : r.cells[i]; })), c instanceof MType ? columnSpec(c, 0).types : []);
});
def('Table.FromRows', 1, 2, ([l, c]) => {
  const rows = lst('Table.FromRows', l).map(x => lst('Table.FromRows', x));
  const spec = columnSpec(opt(c) ?? undefined, Math.max(0, ...rows.map(x => x.length)));
  return new MTable(spec.names, rows.map(x => spec.names.map((_, i) => x[i] ?? null)), spec.types);
});
def('Table.FromColumns', 1, 2, ([l, c]) => {
  const cols = lst('Table.FromColumns', l).map(x => lst('Table.FromColumns', x));
  const spec = columnSpec(opt(c) ?? undefined, cols.length);
  const n = Math.max(0, ...cols.map(x => x.length));
  return new MTable(spec.names, Array.from({ length: n }, (_, r) => spec.names.map((_, i) => cols[i]?.[r] ?? null)), spec.types);
});
def('Table.FromList', 1, 5, ([l, sp, c, d], cx) => {
  const items = lst('Table.FromList', l);
  const split = opt(sp);
  const parts = items.map(x => (split instanceof MFunction ? lst('Table.FromList', split.call([x], cx)) : typeof x === 'string' ? x.split(',') : Array.isArray(x) ? x : [x]));
  const spec = columnSpec(opt(c) ?? undefined, Math.max(1, ...parts.map(p => p.length)));
  return new MTable(spec.names, parts.map(p => spec.names.map((_, i) => (i < p.length ? p[i] : opt(d)))), spec.types);
});
def('Table.FromValue', 1, 2, ([v]) => (Array.isArray(v) ? new MTable(['Value'], v.map(x => [x])) : v instanceof MRecord ? new MTable(['Name', 'Value'], v.names.map((n, i) => [n, v.cells[i]])) : new MTable(['Value'], [[v]])));
def('Table.ToRecords', 1, 1, ([t]) => { const x = tbl('Table.ToRecords', t); return x.rows.map(r => rowRec(x, r)); });
def('Table.ToRows', 1, 1, ([t]) => tbl('Table.ToRows', t).rows.map(r => r.map(cellValue)));
def('Table.ToColumns', 1, 1, ([t]) => { const x = tbl('Table.ToColumns', t); return x.columns.map((_, i) => x.column(i)); });
def('Table.ToList', 1, 2, ([t, c], cx) => { const x = tbl('Table.ToList', t); return x.rows.map(r => (opt(c) instanceof MFunction ? call(c, cx, r.map(cellValue)) : r.map(v => String(toText(cellValue(v)) ?? '')).join(','))); });
def('Table.Column', 2, 2, ([t, c]) => { const x = tbl('Table.Column', t); return x.column(x.col(txt('Table.Column', c, 1))); });
def('Table.ColumnNames', 1, 1, ([t]) => [...tbl('Table.ColumnNames', t).columns]);
def('Table.ColumnCount', 1, 1, ([t]) => tbl('Table.ColumnCount', t).columns.length);
def('Table.RowCount', 1, 1, ([t]) => tbl('Table.RowCount', t).rowCount);
def('Table.ApproximateRowCount', 1, 1, ([t]) => tbl('Table.ApproximateRowCount', t).rowCount);
def('Table.IsEmpty', 1, 1, ([t]) => tbl('Table.IsEmpty', t).rowCount === 0);
def('Table.HasColumns', 2, 2, ([t, c]) => names('Table.HasColumns', c).every(n => tbl('Table.HasColumns', t).col(n, true) >= 0));
def('Table.First', 1, 2, ([t, d]) => { const x = tbl('Table.First', t); return x.rowCount ? x.record(0) : opt(d); });
def('Table.Last', 1, 2, ([t, d]) => { const x = tbl('Table.Last', t); return x.rowCount ? x.record(x.rowCount - 1) : opt(d); });
def('Table.FirstValue', 1, 2, ([t, d]) => { const x = tbl('Table.FirstValue', t); return x.rowCount && x.columns.length ? cellValue(x.rows[0][0]) : opt(d); });
def('Table.Schema', 1, 1, ([t]) => { const x = tbl('Table.Schema', t); return new MTable(['Name', 'Position', 'TypeName', 'Kind'], x.columns.map((c, i) => [c, i, `${x.types[i] ?? 'any'}`, x.types[i] ?? 'any'])); });

function selectRows(fn: string, t: MTable, cond: MValue, cx: MCx): MTable {
  const f = func(fn, cond, 1);
  return t.with(t.rows.filter(r => {
    const v = f.call([rowRec(t, r)], cx);
    if (v !== null && typeof v !== 'boolean') throw new MError(`The condition of ${fn} gave a ${typeOf(v)}; it must give true or false.`);
    return v === true;
  }));
}
def('Table.SelectRows', 2, 2, ([t, c], cx) => selectRows('Table.SelectRows', tbl('Table.SelectRows', t), c, cx));
def('Table.MatchesAllRows', 2, 2, ([t, c], cx) => { const x = tbl('Table.MatchesAllRows', t); return x.rows.every(r => call(c, cx, rowRec(x, r)) === true); });
def('Table.MatchesAnyRows', 2, 2, ([t, c], cx) => { const x = tbl('Table.MatchesAnyRows', t); return x.rows.some(r => call(c, cx, rowRec(x, r)) === true); });
def('Table.RemoveMatchingRows', 2, 3, ([t, rs]) => { const x = tbl('Table.RemoveMatchingRows', t); const recs = lst('', rs).map(r => rec('', r)); return x.with(x.rows.filter(r => !recs.some(m => m.names.every(n => mEquals(cellValue(r[x.col(n)]), m.get(n)))))); });
def('Table.Contains', 2, 3, ([t, r]) => { const x = tbl('Table.Contains', t); const m = rec('Table.Contains', r, 1); return x.rows.some(row => m.names.every(n => mEquals(cellValue(row[x.col(n)]), m.get(n)))); });

function pick(t: MTable, idx: number[], newNames?: string[]): MTable {
  return new MTable(newNames ?? idx.map(i => t.columns[i]), t.rows.map(r => idx.map(i => (i < 0 ? null : r[i]))), idx.map(i => (i < 0 ? undefined : t.types[i])));
}
def('Table.SelectColumns', 2, 3, ([t, c, m]) => {
  const x = tbl('Table.SelectColumns', t);
  const want = names('Table.SelectColumns', c);
  const idx = want.map(n => colOrMissing(x, n, opt(m)));
  const keep = want.map((n, j) => ({ n, i: idx[j] })).filter(k => k.i >= 0 || m === MISSING.UseNull);
  return pick(x, keep.map(k => k.i), keep.map(k => (k.i >= 0 ? x.columns[k.i] : k.n)));
});
def('Table.RemoveColumns', 2, 3, ([t, c, m]) => {
  const x = tbl('Table.RemoveColumns', t);
  const drop = new Set(names('Table.RemoveColumns', c).map(n => colOrMissing(x, n, opt(m))));
  return pick(x, x.columns.map((_, i) => i).filter(i => !drop.has(i)));
});
def('Table.ReorderColumns', 2, 3, ([t, c, m]) => {
  const x = tbl('Table.ReorderColumns', t);
  const want = names('Table.ReorderColumns', c).map(n => colOrMissing(x, n, opt(m))).filter(i => i >= 0);
  const slots = [...want].sort((a, b) => a - b);
  const idx = x.columns.map((_, i) => i);
  slots.forEach((s, k) => { idx[s] = want[k]; });
  return pick(x, idx);
});
def('Table.RenameColumns', 2, 3, ([t, rn, m]) => {
  const x = tbl('Table.RenameColumns', t);
  const cols = [...x.columns];
  for (const p of pairs(rn)) {
    const i = colOrMissing(x, txt('Table.RenameColumns', p[0], 1), opt(m));
    if (i >= 0) cols[i] = txt('Table.RenameColumns', p[1], 1);
  }
  const dup = cols.find((c, i) => cols.indexOf(c) !== i);
  if (dup) throw new MError(`The column '${dup}' of the table already exists.`);
  return new MTable(cols, x.rows, x.types);
});
def('Table.PrefixColumns', 2, 2, ([t, p]) => { const x = tbl('Table.PrefixColumns', t); return new MTable(x.columns.map(c => `${txt('', p)}.${c}`), x.rows, x.types); });
def('Table.DuplicateColumn', 3, 4, ([t, c, n, ty]) => { const x = tbl('Table.DuplicateColumn', t); const i = x.col(txt('', c)); return new MTable([...x.columns, txt('', n)], x.rows.map(r => [...r, r[i]]), [...x.types, typeName(opt(ty)) ?? x.types[i]]); });
def('Table.TransformColumnTypes', 2, 3, ([t, ops, culture], cx) => {
  const x = tbl('Table.TransformColumnTypes', t);
  const c = opt(culture);
  const cult = c instanceof MRecord ? c.get('Culture', true) : c;
  const ord = typeof cult === 'string' && cult ? (/^en-US$/i.test(cult) ? 'mdy' : 'dmy') : order(cx);
  const plan = pairs(ops).map(p => ({ i: x.col(txt('Table.TransformColumnTypes', p[0], 1)), type: typeName(p[1]) ?? 'any' }));
  const types = [...x.types];
  for (const p of plan) types[p.i] = p.type;
  return new MTable(x.columns, x.rows.map(r => {
    const out = [...r];
    for (const p of plan) { const cell = r[p.i]; out[p.i] = cellOf(() => convertTo(cellValue(cell), p.type, ord)); }
    return out;
  }), types);
});
def('Table.TransformColumns', 2, 4, ([t, ops, dflt, m], cx) => {
  const x = tbl('Table.TransformColumns', t);
  const plan = pairs(ops).map(p => ({ i: colOrMissing(x, txt('Table.TransformColumns', p[0], 1), opt(m)), f: func('Table.TransformColumns', p[1], 1), type: typeName(p[2] ?? null) })).filter(p => p.i >= 0);
  const other = opt(dflt) instanceof MFunction ? (dflt as MFunction) : null;
  const types = [...x.types];
  for (const p of plan) types[p.i] = p.type;
  return new MTable(x.columns, x.rows.map(r => r.map((cell, i) => {
    const p = plan.find(q => q.i === i);
    const f = p?.f ?? other;
    return f ? cellOf(() => f.call([cellValue(cell)], cx)) : cell;
  })), types);
});
def('Table.AddColumn', 3, 4, ([t, n, f, ty], cx) => {
  const x = tbl('Table.AddColumn', t);
  const name = txt('Table.AddColumn', n, 1);
  if (x.col(name, true) >= 0 && x.columns.includes(name)) throw new MError(`The column '${name}' of the table already exists.`);
  const fn = func('Table.AddColumn', f, 2);
  return new MTable([...x.columns, name], x.rows.map(r => [...r, cellOf(() => fn.call([rowRec(x, r)], cx))]), [...x.types, typeName(opt(ty))]);
});
def('Table.AddIndexColumn', 2, 5, ([t, n, s, i]) => {
  const x = tbl('Table.AddIndexColumn', t);
  const start = opt(s) === null ? 0 : num('Table.AddIndexColumn', s!, 2), step = opt(i) === null ? 1 : num('Table.AddIndexColumn', i!, 3);
  return new MTable([...x.columns, txt('Table.AddIndexColumn', n, 1)], x.rows.map((r, k) => [...r, start + k * step]), [...x.types, 'number']);
});
def('Table.TransformRows', 2, 2, ([t, f], cx) => { const x = tbl('Table.TransformRows', t); return x.rows.map(r => call(f, cx, rowRec(x, r))); });

/** Group rows by key columns, keeping the order each group first appears in. */
function groupRows(t: MTable, keyIdx: number[], local: boolean, ic: boolean): Cell[][][] {
  const groups: Cell[][][] = [];
  const index = new Map<string, Cell[][]>();
  let lastKey: string | null = null;
  for (const r of t.rows) {
    const k = keyIdx.map(i => { const v = cellValue(r[i]); return keyOf(ic && typeof v === 'string' ? v.toLowerCase() : v); }).join('\u0002');
    if (local) {
      if (k !== lastKey) { groups.push([]); lastKey = k; }
      groups[groups.length - 1].push(r);
      continue;
    }
    let g = index.get(k);
    if (!g) { g = []; index.set(k, g); groups.push(g); }
    g.push(r);
  }
  return groups;
}
def('Table.Group', 3, 5, ([t, k, aggs, kind, cmp], cx) => {
  const x = tbl('Table.Group', t);
  const keys = names('Table.Group', k);
  const keyIdx = keys.map(n => x.col(n));
  const specs = (Array.isArray(aggs) && aggs.length && typeof aggs[0] === 'string' ? [aggs] : lst('Table.Group', aggs, 2)).map(a => {
    const s = lst('Table.Group', a, 2);
    return { name: txt('Table.Group', s[0], 2), f: func('Table.Group', s[1], 2), type: typeName(s[2] ?? null) };
  });
  const groups = groupRows(x, keyIdx, kind === 0, ignoreCase(opt(cmp)));
  return new MTable([...keyIdx.map(i => x.columns[i]), ...specs.map(s => s.name)], groups.map(g => {
    const sub = x.with(g);
    return [...keyIdx.map(i => g[0][i]), ...specs.map(s => cellOf(() => s.f.call([sub], cx)))];
  }), [...keyIdx.map(i => x.types[i]), ...specs.map(s => s.type)]);
});

/** Sort criteria for a table: "col", {"col", Order.Descending}, a list of those, or each … */
function tableSorter(t: MTable, crit: MValue, cx: MCx): (a: Cell[], b: Cell[]) => number {
  const one = (c: MValue): ((a: Cell[], b: Cell[]) => number) => {
    if (typeof c === 'string') { const i = t.col(c); return (a, b) => sortCompare(cellValue(a[i]), cellValue(b[i])); }
    if (c instanceof MFunction) {
      if (c.min >= 2) return (a, b) => num('comparer', c.call([rowRec(t, a), rowRec(t, b)], cx));
      return (a, b) => sortCompare(c.call([rowRec(t, a)], cx), c.call([rowRec(t, b)], cx));
    }
    if (Array.isArray(c) && c.length === 2 && (c[1] === 0 || c[1] === 1) && !Array.isArray(c[0])) {
      const inner = one(c[0]);
      return c[1] === 1 ? (a, b) => -inner(a, b) : inner;
    }
    throw new MError('Table.Sort needs a column name, {"Column", Order.Ascending} or a list of those.');
  };
  const list = Array.isArray(crit) && !(crit.length === 2 && (crit[1] === 0 || crit[1] === 1) && !Array.isArray(crit[0])) ? crit : [crit];
  const cmps = list.map(one);
  return (a, b) => { for (const c of cmps) { const r = c(a, b); if (r) return r; } return 0; };
}
def('Table.Sort', 2, 2, ([t, c], cx) => { const x = tbl('Table.Sort', t); return x.with([...x.rows].sort(tableSorter(x, c, cx))); });
def('Table.Distinct', 1, 2, ([t, c]) => {
  const x = tbl('Table.Distinct', t);
  let idx = x.columns.map((_, i) => i), ic = false;
  const sp = opt(c);
  if (typeof sp === 'string') idx = [x.col(sp)];
  else if (Array.isArray(sp) && sp.length === 2 && typeof sp[0] === 'string' && sp[1] instanceof MFunction) { idx = [x.col(sp[0])]; ic = ignoreCase(sp[1]); }
  else if (Array.isArray(sp)) idx = sp.map(n => x.col(String(n)));
  const seen = new Set<string>();
  return x.with(x.rows.filter(r => { const k = idx.map(i => { const v = cellValue(r[i]); return keyOf(ic && typeof v === 'string' ? v.toLowerCase() : v); }).join('\u0002'); if (seen.has(k)) return false; seen.add(k); return true; }));
});
const countOrCond = (fn: string, t: MTable, n: MValue, cx: MCx) => (typeof n === 'number' ? Math.max(0, n) : takeWhile(t.rows, func(fn, n, 1), cx, r => rowRec(t, r)).length);
def('Table.FirstN', 2, 2, ([t, n], cx) => { const x = tbl('Table.FirstN', t); return x.with(x.rows.slice(0, countOrCond('Table.FirstN', x, n, cx))); });
def('Table.LastN', 2, 2, ([t, n], cx) => { const x = tbl('Table.LastN', t); const k = typeof n === 'number' ? Math.max(0, n) : countOrCond('Table.LastN', x.with([...x.rows].reverse()), n, cx); return x.with(k ? x.rows.slice(-k) : []); });
for (const name of ['Table.Skip', 'Table.RemoveFirstN']) def(name, 1, 2, ([t, n], cx) => { const x = tbl(name, t); return x.with(x.rows.slice(countOrCond(name, x, opt(n) === null ? 1 : n, cx))); });
def('Table.RemoveLastN', 1, 2, ([t, n], cx) => { const x = tbl('Table.RemoveLastN', t); const k = typeof n === 'number' || opt(n) === null ? (opt(n) === null ? 1 : n as number) : countOrCond('Table.RemoveLastN', x.with([...x.rows].reverse()), n, cx); return x.with(k > 0 ? x.rows.slice(0, -k) : x.rows); });
def('Table.Range', 2, 3, ([t, o, c]) => { const x = tbl('Table.Range', t); const a = num('Table.Range', o, 1); return x.with(x.rows.slice(a, opt(c) === null ? undefined : a + num('Table.Range', c!, 2))); });
def('Table.RemoveRows', 2, 3, ([t, o, c]) => { const x = tbl('Table.RemoveRows', t); const a = num('Table.RemoveRows', o, 1); const k = opt(c) === null ? 1 : num('', c!); return x.with([...x.rows.slice(0, a), ...x.rows.slice(a + k)]); });
def('Table.ReverseRows', 1, 1, ([t]) => { const x = tbl('Table.ReverseRows', t); return x.with([...x.rows].reverse()); });
def('Table.AlternateRows', 4, 4, ([t, o, s, k]) => { const x = tbl('Table.AlternateRows', t); const off = num('', o), skipN = num('', s), keep = num('', k); return x.with(x.rows.filter((_, i) => i < off || ((i - off) % (skipN + keep)) >= skipN)); });
def('Table.Repeat', 2, 2, ([t, n]) => { const x = tbl('Table.Repeat', t); return x.with(Array.from({ length: Math.max(0, num('', n)) }, () => x.rows).flat()); });
def('Table.InsertRows', 3, 3, ([t, o, rs]) => { const x = tbl('Table.InsertRows', t); const add = lst('Table.InsertRows', rs, 2).map(r => { const m = rec('Table.InsertRows', r, 2); return x.columns.map(c => m.get(c)); }); const rows = [...x.rows]; rows.splice(num('', o), 0, ...add); return x.with(rows); });
const extremeRow = (name: string, sign: 1 | -1) => def(name, 2, 3, ([t, c, d], cx) => {
  const x = tbl(name, t);
  if (!x.rowCount) return opt(d);
  const cmp = tableSorter(x, c, cx);
  return rowRec(x, x.rows.reduce((a, b) => (sign * cmp(b, a) > 0 ? b : a)));
});
extremeRow('Table.Max', 1);
extremeRow('Table.Min', -1);

const KIND = { Inner: 0, LeftOuter: 1, RightOuter: 2, FullOuter: 3, LeftAnti: 4, RightAnti: 5 };
interface Joined { left: Cell[] | null; right: Cell[][] }
function joinRows(fn: string, a: MTable, ka: MValue, b: MTable, kb: MValue, kind: number): Joined[] {
  const ia = names(fn, ka).map(n => a.col(n)), ib = names(fn, kb, 3).map(n => b.col(n));
  if (ia.length !== ib.length) throw new MError(`${fn} needs the same number of key columns on both sides.`);
  const key = (r: Cell[], idx: number[]) => idx.map(i => keyOf(cellValue(r[i]))).join('\u0002');
  const index = new Map<string, Cell[][]>();
  const order: string[] = [];
  for (const r of b.rows) { const k = key(r, ib); let g = index.get(k); if (!g) { g = []; index.set(k, g); order.push(k); } g.push(r); }
  const out: Joined[] = [];
  const used = new Set<string>();
  if (kind !== KIND.RightAnti) {
    for (const r of a.rows) {
      const k = key(r, ia);
      const hits = index.get(k) ?? [];
      if (hits.length) used.add(k);
      if (kind === KIND.LeftAnti) { if (!hits.length) out.push({ left: r, right: [] }); continue; }
      if (!hits.length && (kind === KIND.Inner || kind === KIND.RightOuter)) continue;
      out.push({ left: r, right: hits });
    }
  } else for (const r of a.rows) used.add(key(r, ia));
  if (kind === KIND.RightOuter || kind === KIND.FullOuter || kind === KIND.RightAnti) for (const k of order) if (!used.has(k)) out.push({ left: null, right: index.get(k)! });
  return out;
}
def('Table.NestedJoin', 5, 7, ([a, ka, b, kb, n, k]) => {
  const x = tbl('Table.NestedJoin', a), y = tbl('Table.NestedJoin', b, 2);
  const name = txt('Table.NestedJoin', n, 4);
  const kind = opt(k) === null ? KIND.LeftOuter : num('Table.NestedJoin', k!, 5);
  return new MTable([...x.columns, name], joinRows('Table.NestedJoin', x, ka, y, kb, kind).map(j => [...(j.left ?? x.columns.map(() => null)), y.with(j.right)]), [...x.types, 'table']);
});
def('Table.Join', 4, 7, ([a, ka, b, kb, k]) => {
  const x = tbl('Table.Join', a), y = tbl('Table.Join', b, 2);
  const clash = y.columns.find(c => x.columns.includes(c));
  if (clash) throw new MError(`A join operation cannot result in a table with duplicate column names ("${clash}"). Rename it first, or use Table.NestedJoin.`);
  const kind = opt(k) === null ? KIND.Inner : num('Table.Join', k!, 4);
  const rows: Cell[][] = [];
  for (const j of joinRows('Table.Join', x, ka, y, kb, kind)) {
    const left = j.left ?? x.columns.map(() => null);
    if (!j.right.length) rows.push([...left, ...y.columns.map(() => null)]);
    else for (const r of j.right) rows.push([...left, ...r]);
  }
  return new MTable([...x.columns, ...y.columns], rows, [...x.types, ...y.types]);
});
def('Table.ExpandTableColumn', 3, 4, ([t, c, ns, nn]) => {
  const x = tbl('Table.ExpandTableColumn', t);
  const i = x.col(txt('Table.ExpandTableColumn', c, 1));
  const want = names('Table.ExpandTableColumn', ns, 2);
  const newNames = opt(nn) === null ? want : names('Table.ExpandTableColumn', nn!, 3);
  for (const n of newNames) if (x.columns.some((col, j) => j !== i && col === n)) throw new MError(`The column '${n}' of the table already exists. Give the expanded columns new names (the fourth argument).`);
  const rows: Cell[][] = [];
  let types: (string | undefined)[] = want.map(() => undefined);
  for (const r of x.rows) {
    const inner = cellValue(r[i]);
    const before = r.slice(0, i), after = r.slice(i + 1);
    if (inner === null || (inner instanceof MTable && !inner.rowCount)) { rows.push([...before, ...want.map(() => null), ...after]); continue; }
    if (!(inner instanceof MTable)) throw new MError(`Table.ExpandTableColumn: the column ${x.columns[i]} holds a ${typeOf(inner)}, not tables.`);
    const idx = want.map(n => inner.col(n, true));
    types = idx.map((j, k) => types[k] ?? (j >= 0 ? inner.types[j] : undefined));
    for (const ir of inner.rows) rows.push([...before, ...idx.map(j => (j < 0 ? null : ir[j])), ...after]);
  }
  return new MTable([...x.columns.slice(0, i), ...newNames, ...x.columns.slice(i + 1)], rows, [...x.types.slice(0, i), ...types, ...x.types.slice(i + 1)]);
});
def('Table.ExpandRecordColumn', 3, 4, ([t, c, ns, nn]) => {
  const x = tbl('Table.ExpandRecordColumn', t);
  const i = x.col(txt('Table.ExpandRecordColumn', c, 1));
  const want = names('Table.ExpandRecordColumn', ns, 2);
  const newNames = opt(nn) === null ? want : names('Table.ExpandRecordColumn', nn!, 3);
  return new MTable([...x.columns.slice(0, i), ...newNames, ...x.columns.slice(i + 1)], x.rows.map(r => {
    const v = cellValue(r[i]);
    const vals: Cell[] = want.map(n => (v instanceof MRecord ? (v.has(n) ? v.cells[v.idx(n)] : null) : null));
    return [...r.slice(0, i), ...vals, ...r.slice(i + 1)];
  }), [...x.types.slice(0, i), ...want.map(() => undefined), ...x.types.slice(i + 1)]);
});
def('Table.ExpandListColumn', 2, 2, ([t, c]) => {
  const x = tbl('Table.ExpandListColumn', t);
  const i = x.col(txt('Table.ExpandListColumn', c, 1));
  const rows: Cell[][] = [];
  for (const r of x.rows) {
    const v = cellValue(r[i]);
    const items = Array.isArray(v) ? v : [v];
    if (!items.length) rows.push([...r.slice(0, i), null, ...r.slice(i + 1)]);
    for (const it of items) rows.push([...r.slice(0, i), it, ...r.slice(i + 1)]);
  }
  return x.with(rows, x.columns, [...x.types.slice(0, i), undefined, ...x.types.slice(i + 1)]);
});
def('Table.AggregateTableColumn', 3, 3, ([t, c, aggs], cx) => {
  const x = tbl('Table.AggregateTableColumn', t);
  const i = x.col(txt('', c));
  const specs = pairs(aggs).map(a => ({ col: String(a[0]), f: func('Table.AggregateTableColumn', a[1], 2), name: String(a[2] ?? a[0]) }));
  return new MTable([...x.columns.slice(0, i), ...specs.map(s => s.name), ...x.columns.slice(i + 1)], x.rows.map(r => {
    const inner = cellValue(r[i]);
    const vals = specs.map(s => cellOf(() => s.f.call([inner instanceof MTable ? inner.column(inner.col(s.col)) : []], cx)));
    return [...r.slice(0, i), ...vals, ...r.slice(i + 1)];
  }));
});

/** Stack tables: every column of every table, matched by name. */
export function combineTables(ts: MTable[], cols?: string[]): MTable {
  const all: string[] = cols ? [...cols] : [];
  if (!cols) for (const t of ts) for (const c of t.columns) if (!all.includes(c)) all.push(c);
  const types = all.map(c => { const ty = ts.map(t => t.types[t.columns.indexOf(c)]).filter((x, i) => ts[i].columns.includes(c)); return ty.every(x => x === ty[0]) ? ty[0] : undefined; });
  return new MTable(all, ts.flatMap(t => { const idx = all.map(c => t.columns.indexOf(c)); return t.rows.map(r => idx.map(i => (i < 0 ? null : r[i]))); }), types);
}
def('Table.Combine', 1, 2, ([ls, c]) => combineTables(lst('Table.Combine', ls).map(t => tbl('Table.Combine', t)), opt(c) === null ? undefined : names('Table.Combine', c!)));

function unpivot(t: MTable, cols: number[], attr: string, val: string): MTable {
  const keep = t.columns.map((_, i) => i).filter(i => !cols.includes(i));
  const rows: Cell[][] = [];
  for (const r of t.rows) for (const i of cols) { const v = r[i]; if (!(v === null || (v instanceof Lazy && v.force() === null))) rows.push([...keep.map(k => r[k]), t.columns[i], v]); }
  return new MTable([...keep.map(k => t.columns[k]), attr, val], rows, [...keep.map(k => t.types[k]), 'text', undefined]);
}
def('Table.Unpivot', 4, 4, ([t, c, a, v]) => { const x = tbl('Table.Unpivot', t); return unpivot(x, names('Table.Unpivot', c).map(n => x.col(n)), txt('Table.Unpivot', a, 2), txt('Table.Unpivot', v, 3)); });
def('Table.UnpivotOtherColumns', 4, 4, ([t, c, a, v]) => {
  const x = tbl('Table.UnpivotOtherColumns', t);
  const keep = new Set(names('Table.UnpivotOtherColumns', c).map(n => x.col(n)));
  return unpivot(x, x.columns.map((_, i) => i).filter(i => !keep.has(i)), txt('Table.UnpivotOtherColumns', a, 2), txt('Table.UnpivotOtherColumns', v, 3));
});
def('Table.Pivot', 4, 5, ([t, pv, ac, vc, agg], cx) => {
  const x = tbl('Table.Pivot', t);
  const values = lst('Table.Pivot', pv, 1);
  const ai = x.col(txt('Table.Pivot', ac, 2)), vi = x.col(txt('Table.Pivot', vc, 3));
  const others = x.columns.map((_, i) => i).filter(i => i !== ai && i !== vi);
  const groups = groupRows(x, others, false, false);
  const f = opt(agg);
  return new MTable([...others.map(i => x.columns[i]), ...values.map(v => String(toText(v)))], groups.map(g => [
    ...others.map(i => g[0][i]),
    ...values.map(p => {
      const hits = g.filter(r => mEquals(cellValue(r[ai]), p)).map(r => r[vi]);
      if (f instanceof MFunction) return cellOf(() => f.call([hits.map(cellValue)], cx));
      if (!hits.length) return null;
      if (hits.length > 1) return new MCellError(new MError('There were too many elements in the enumeration to complete the operation. (Pick an aggregation such as List.Sum for Table.Pivot.)', 'Expression.Error'));
      return hits[0];
    }),
  ]), [...others.map(i => x.types[i]), ...values.map(() => undefined)]);
});
def('Table.Transpose', 1, 2, ([t, c]) => {
  const x = tbl('Table.Transpose', t);
  const spec = columnSpec(opt(c) ?? undefined, x.rowCount);
  return new MTable(spec.names, x.columns.map((_, i) => x.rows.map(r => r[i])));
});
function headerNames(vals: MValue[], all: boolean): string[] {
  const out: string[] = [];
  vals.forEach((v, i) => {
    let n = typeof v === 'string' && v !== '' ? v : all && v !== null && !(v instanceof MTable || v instanceof MRecord || Array.isArray(v)) ? String(toText(v)) : `Column${i + 1}`;
    if (out.includes(n)) { let k = 1; while (out.includes(`${n}_${k}`)) k++; n = `${n}_${k}`; }
    out.push(n);
  });
  return out;
}
def('Table.PromoteHeaders', 1, 2, ([t, o]) => {
  const x = tbl('Table.PromoteHeaders', t);
  if (!x.rowCount) return x;
  const all = opt(o) instanceof MRecord ? (o as MRecord).get('PromoteAllScalars', true) === true : false;
  return new MTable(headerNames(x.rows[0].map(cellValue), all), x.rows.slice(1));
});
def('Table.DemoteHeaders', 1, 1, ([t]) => { const x = tbl('Table.DemoteHeaders', t); return new MTable(colNames(x.columns.length), [x.columns, ...x.rows]); });
def('Table.ReplaceValue', 5, 5, ([t, o, n, r, c], cx) => {
  const x = tbl('Table.ReplaceValue', t);
  const idx = new Set(names('Table.ReplaceValue', c, 4).map(nm => x.col(nm)));
  const rep = func('Table.ReplaceValue', r, 3);
  return x.with(x.rows.map(row => {
    const record = rowRec(x, row);
    const old = o instanceof MFunction ? o.call([record], cx) : o;
    const nw = n instanceof MFunction ? n.call([record], cx) : n;
    return row.map((cell, i) => (idx.has(i) ? cellOf(() => rep.call([cellValue(cell), old, nw], cx)) : cell));
  }));
});
def('Table.ReplaceErrorValues', 2, 2, ([t, ops]) => {
  const x = tbl('Table.ReplaceErrorValues', t);
  const plan = new Map(pairs(ops).map(p => [x.col(String(p[0])), p[1]] as const));
  return x.with(x.rows.map(r => r.map((cell, i) => { if (!plan.has(i)) return cell; try { cellValue(cell); return cell; } catch (e) { if (e instanceof MError) return plan.get(i)!; throw e; } })));
});
const hasError = (r: Cell[], idx: number[]) => idx.some(i => { try { cellValue(r[i]); return false; } catch (e) { if (e instanceof MError) return true; throw e; } });
def('Table.RemoveRowsWithErrors', 1, 2, ([t, c]) => { const x = tbl('Table.RemoveRowsWithErrors', t); const idx = opt(c) === null ? x.columns.map((_, i) => i) : names('', c!).map(n => x.col(n)); return x.with(x.rows.filter(r => !hasError(r, idx))); });
def('Table.SelectRowsWithErrors', 1, 2, ([t, c]) => { const x = tbl('Table.SelectRowsWithErrors', t); const idx = opt(c) === null ? x.columns.map((_, i) => i) : names('', c!).map(n => x.col(n)); return x.with(x.rows.filter(r => hasError(r, idx))); });
const fill = (name: string, up: boolean) => def(name, 2, 2, ([t, c]) => {
  const x = tbl(name, t);
  const idx = names(name, c).map(n => x.col(n));
  const rows = x.rows.map(r => [...r]);
  for (const i of idx) {
    let last: Cell = null;
    const seq = up ? [...rows].reverse() : rows;
    for (const r of seq) { const v = r[i] instanceof Lazy ? (r[i] as Lazy).force() : r[i]; if (v === null) r[i] = last; else last = r[i]; }
  }
  return x.with(rows);
});
fill('Table.FillDown', false);
fill('Table.FillUp', true);
def('Table.SplitColumn', 3, 6, ([t, c, sp, cs, d], cx) => {
  const x = tbl('Table.SplitColumn', t);
  const name = txt('Table.SplitColumn', c, 1);
  const i = x.col(name);
  const f = func('Table.SplitColumn', sp, 2);
  const parts = x.rows.map(r => { const v = cellValue(r[i]); return v === null ? [] : lst('Table.SplitColumn', f.call([v], cx)); });
  const spec = opt(cs);
  const newNames = Array.isArray(spec) ? spec.map(String) : Array.from({ length: typeof spec === 'number' ? spec : Math.max(1, ...parts.map(p => p.length)) }, (_, k) => `${name}.${k + 1}`);
  return new MTable([...x.columns.slice(0, i), ...newNames, ...x.columns.slice(i + 1)], x.rows.map((r, k) => [...r.slice(0, i), ...newNames.map((_, j) => (j < parts[k].length ? parts[k][j] : opt(d))), ...r.slice(i + 1)]), [...x.types.slice(0, i), ...newNames.map(() => undefined), ...x.types.slice(i + 1)]);
});
def('Table.CombineColumns', 4, 4, ([t, cs, comb, n], cx) => {
  const x = tbl('Table.CombineColumns', t);
  const idx = names('Table.CombineColumns', cs).map(nm => x.col(nm));
  const f = func('Table.CombineColumns', comb, 2);
  const at = Math.min(...idx);
  const keep = x.columns.map((_, i) => i).filter(i => !idx.includes(i));
  const pos = keep.filter(i => i < at).length;
  const cols = keep.map(i => x.columns[i]);
  cols.splice(pos, 0, txt('Table.CombineColumns', n, 3));
  return new MTable(cols, x.rows.map(r => { const out: Cell[] = keep.map(i => r[i]); out.splice(pos, 0, cellOf(() => f.call([idx.map(i => cellValue(r[i]))], cx))); return out; }));
});
def('Table.CombineColumnsToRecord', 3, 4, ([t, n, cs]) => {
  const x = tbl('Table.CombineColumnsToRecord', t);
  const idx = names('', cs, 2).map(nm => x.col(nm));
  const keep = x.columns.map((_, i) => i).filter(i => !idx.includes(i));
  return new MTable([...keep.map(i => x.columns[i]), txt('', n)], x.rows.map(r => [...keep.map(i => r[i]), new MRecord(idx.map(i => x.columns[i]), idx.map(i => r[i]))]));
});

// ── Sources: the open workbook, CSV, JSON and the web ─────────────────────

function workbookTables(cx: MCx): { name: string; data: Lazy }[] {
  const ns = cx.host.tableNames?.() ?? [];
  return ns.map(n => ({ name: n, data: new Lazy(() => { const f = cx.host.table?.(n); if (!f) throw new MError(`The table ${n} could not be read.`); return frameToTable(f); }, n) }));
}
def('Excel.CurrentWorkbook', 0, 0, (_a, cx) => new MTable(['Content', 'Name'], workbookTables(cx).map(t => [t.data, t.name]), ['table', 'text']));
def('Excel.Workbook', 1, 3, ([, useHeaders], cx) => new MTable(['Name', 'Data', 'Item', 'Kind', 'Hidden'], workbookTables(cx).map(t => [t.name, useHeaders === false ? new Lazy(() => { const v = t.data.force() as MTable; return new MTable(colNames(v.columns.length), [v.columns, ...v.rows]); }) : t.data, t.name, 'Table', false]), ['text', 'table', 'text', 'text', 'logical']));
def('File.Contents', 1, 2, ([p]) => new MBinary(null, txt('File.Contents', p)));
def('Csv.Document', 1, 5, ([src, o, d], cx) => {
  if (src === null) return null;
  const text = src instanceof MBinary ? binText(src) : txt('Csv.Document', src);
  let delim = typeof d === 'string' ? d : ',';
  let spec: MValue = opt(o);
  if (o instanceof MRecord) {
    const dd = o.get('Delimiter', true);
    if (typeof dd === 'string') delim = dd;
    spec = o.get('Columns', true);
  }
  const grid = parseCsvText(text.replace(/^\uFEFF/, ''), delim).filter((r, i, all) => !(i === all.length - 1 && r.length === 1 && r[0] === ''));
  const width = Math.max(0, ...grid.map(r => r.length));
  const cols = columnSpec(spec ?? undefined, width);
  void cx;
  return new MTable(cols.names, grid.map(r => cols.names.map((_, i) => (i < r.length ? r[i] : null))));
});
function jsonToM(j: unknown): MValue {
  if (j === null || j === undefined) return null;
  if (Array.isArray(j)) return j.map(jsonToM);
  if (typeof j === 'object') return new MRecord(Object.keys(j as object), Object.values(j as object).map(jsonToM));
  return j as MValue;
}
function mToJson(v: MValue): unknown {
  if (v === null || typeof v !== 'object') return v;
  if (Array.isArray(v)) return v.map(mToJson);
  if (v instanceof MRecord) return Object.fromEntries(v.names.map((n, i) => [n, mToJson(cellValue(v.cells[i]))]));
  if (v instanceof MTable) return v.rows.map(r => Object.fromEntries(v.columns.map((c, i) => [c, mToJson(cellValue(r[i]))])));
  if (v instanceof MDate) return formatDate(v, v.kind === 'date' ? 'yyyy-MM-dd' : "yyyy-MM-dd'T'HH:mm:ss");
  if (v instanceof MDuration) return v.days;
  return null;
}
def('Json.Document', 1, 2, ([src]) => {
  if (src === null) return null;
  const text = src instanceof MBinary ? binText(src) : txt('Json.Document', src);
  try { return jsonToM(JSON.parse(text.replace(/^\uFEFF/, ''))); } catch (e) { throw new MError(`We found extra characters at the end of JSON input, or the JSON is not valid: ${(e as Error).message}`, 'DataFormat.Error'); }
});
def('Json.FromValue', 1, 2, ([v]) => new MBinary(JSON.stringify(mToJson(v)), 'json'));
def('Web.Contents', 1, 2, ([u, o], cx) => {
  let url = txt('Web.Contents', u);
  const req: WebRequest = { url };
  if (o instanceof MRecord) {
    const rel = o.get('RelativePath', true);
    if (typeof rel === 'string' && rel) url = `${url.replace(/\/+$/, '')}/${rel.replace(/^\/+/, '')}`;
    const q = o.get('Query', true);
    if (q instanceof MRecord) {
      const qs = q.names.map((n, i) => { const v = cellValue(q.cells[i]); return (Array.isArray(v) ? v : [v]).map(x => `${encodeURIComponent(n)}=${encodeURIComponent(String(toText(x) ?? ''))}`).join('&'); }).join('&');
      if (qs) url += (url.includes('?') ? '&' : '?') + qs;
    }
    const h = o.get('Headers', true);
    if (h instanceof MRecord) req.headers = Object.fromEntries(h.names.map((n, i) => [n, String(toText(cellValue(h.cells[i])) ?? '')]));
    const body = o.get('Content', true);
    if (body !== null) req.content = body instanceof MBinary ? binText(body) : String(toText(body));
  }
  req.url = url;
  const key = JSON.stringify(req);
  const got = cx.host.web?.get(key);
  if (got === undefined) throw new MNeedsData(key, req);
  return new MBinary(got, url);
});
def('Binary.FromText', 1, 2, ([s]) => (s === null ? null : new MBinary(txt('Binary.FromText', s), 'text')));
def('Binary.ToText', 1, 2, ([b]) => (b === null ? null : binText(b as MBinary)));
def('Binary.Length', 1, 1, ([b]) => (b === null ? null : binText(b as MBinary).length));

export const SUPPORTED_FUNCTIONS = (): string[] => [...LIBRARY.keys()].filter(k => LIBRARY.get(k) instanceof MFunction).sort();
export { numberText, findName };
