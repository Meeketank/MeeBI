// Runs Power Query M: the evaluator for let, records, lists, each and _,
// functions, if, try … otherwise, operators and #"quoted names". Library
// functions (Table.*, Text.*, List.* …) live in mLibrary.ts.

import { parseM, tokenize, type Node, type TypeSpec, type Binding } from './mLang';
import {
  MValue, MError, MUnsupported, MNeedsData, MDate, MDuration, MRecord, MTable, MFunction, MType, MBinary, Lazy,
  type MHost, type MCx, type WebRequest, cellValue, mEquals, mCompare, typeOf, frameToTable, valueToFrame,
} from './mValues';
import { LIBRARY, combineTables } from './mLibrary';
import type { Frame } from './pipeline';

export class Env {
  constructor(private vars: Map<string, MValue | Lazy>, private parent: Env | null = null) {}
  find(name: string): { v: MValue } | null {
    for (let e: Env | null = this; e; e = e.parent) {
      if (e.vars.has(name)) { const x = e.vars.get(name)!; return { v: x instanceof Lazy ? x.force() : x }; }
    }
    return null;
  }
}

const NAMESPACES = /^(Table|Text|List|Number|Date|DateTime|DateTimeZone|Time|Duration|Record|Value|Excel|Csv|Web|Json|Xml|Sql|Odbc|OData|Folder|File|Binary|Lines|Splitter|Combiner|Replacer|Comparer|Order|JoinKind|MissingField|Character|Logical|Int64|Int32|Currency|Decimal|Percentage|Function|Expression|Error|Type|Cube|SharePoint|Access|AzureStorage|PowerPlatform|Parquet|Pdf|Uri|Html|Culture|Occurrence|QuoteStyle|ExtraValues|GroupKind|JoinAlgorithm|Precision|RoundingMode|Day|Byte|Single|Double|Diagnostics|Variable|Graph)\./;

/** The error for a name MeeBI does not know: an unsupported M function, or a misspelt name. */
function unknownName(name: string): Error {
  if (name.startsWith('#') || NAMESPACES.test(name) || /^[A-Z][A-Za-z0-9]*\.[A-Z]/.test(name)) {
    return new MUnsupported(`The M function ${name} isn't supported in MeeBI yet. Rewrite that step with supported functions, or build it with the query editor's menus.`);
  }
  return new MError(`The name '${name}' wasn't recognized. Make sure it's spelled correctly (names are case sensitive), or that a table or query with that name is in this workbook.`);
}

function lookup(name: string, env: Env, cx: MCx & { cache?: Map<string, MTable> }): MValue {
  const local = env.find(name);
  if (local) return local.v;
  if (LIBRARY.has(name)) return LIBRARY.get(name)!;
  // another query or workbook table, referred to by name: #"Sales"
  const cache = (cx.cache ??= new Map());
  if (cache.has(name)) return cache.get(name)!;
  const f = cx.host.table?.(name);
  if (f) { const t = frameToTable(f); cache.set(name, t); return t; }
  throw unknownName(name);
}

export function isType(v: MValue, spec: TypeSpec): boolean {
  if (v === null) return spec.nullable || ['any', 'null'].includes(spec.name);
  switch (spec.name) {
    case 'any': return true;
    case 'anynonnull': return true;
    case 'null': case 'none': return false;
    case 'number': case 'Number.Type': case 'Int64.Type': case 'Int32.Type': case 'Decimal.Type': case 'Currency.Type': case 'Percentage.Type': case 'Double.Type': return typeof v === 'number';
    case 'text': case 'Text.Type': return typeof v === 'string';
    case 'logical': case 'Logical.Type': return typeof v === 'boolean';
    case 'date': case 'Date.Type': return v instanceof MDate && v.kind === 'date';
    case 'datetime': case 'datetimezone': case 'DateTime.Type': return v instanceof MDate && v.kind === 'datetime';
    case 'time': case 'Time.Type': return v instanceof MDate && v.kind === 'time';
    case 'duration': case 'Duration.Type': return v instanceof MDuration;
    case 'list': return Array.isArray(v);
    case 'record': return v instanceof MRecord;
    case 'table': return v instanceof MTable;
    case 'function': return v instanceof MFunction;
    case 'type': return v instanceof MType;
    case 'binary': return v instanceof MBinary;
    default: return true;
  }
}

const logical = (v: MValue, what: string): boolean | null => {
  if (v === null || typeof v === 'boolean') return v;
  throw new MError(`We cannot convert the value ${typeOf(v)} to type Logical (${what}).`);
};

function arith(op: string, a: MValue, b: MValue): MValue {
  if (a === null || b === null) return null;
  if (typeof a === 'number' && typeof b === 'number') {
    switch (op) { case '+': return a + b; case '-': return a - b; case '*': return a * b; case '/': return a / b; }
  }
  if (op === '+' && a instanceof MDate && b instanceof MDuration) return new MDate(a.serial + (a.kind === 'date' ? Math.trunc(b.days) : b.days), a.kind);
  if (op === '+' && a instanceof MDuration && b instanceof MDate) return new MDate(b.serial + (b.kind === 'date' ? Math.trunc(a.days) : a.days), b.kind);
  if (op === '-' && a instanceof MDate && b instanceof MDuration) return new MDate(a.serial - (a.kind === 'date' ? Math.trunc(b.days) : b.days), a.kind);
  if (op === '-' && a instanceof MDate && b instanceof MDate) return new MDuration(a.serial - b.serial);
  if ((op === '+' || op === '-') && a instanceof MDuration && b instanceof MDuration) return new MDuration(op === '+' ? a.days + b.days : a.days - b.days);
  if (op === '*' && a instanceof MDuration && typeof b === 'number') return new MDuration(a.days * b);
  if (op === '*' && typeof a === 'number' && b instanceof MDuration) return new MDuration(a * b.days);
  if (op === '/' && a instanceof MDuration && typeof b === 'number') return new MDuration(a.days / b);
  const hint = op === '+' && (typeof a === 'string' || typeof b === 'string') ? ' To join text, use & (and Text.From for numbers).' : '';
  throw new MError(`We cannot apply operator ${op} to types ${typeOf(a)} and ${typeOf(b)}.${hint}`);
}

function concat(a: MValue, b: MValue): MValue {
  if (a === null || b === null) return null;
  if (typeof a === 'string' && typeof b === 'string') return a + b;
  if (Array.isArray(a) && Array.isArray(b)) return [...a, ...b];
  if (a instanceof MRecord && b instanceof MRecord) {
    const names = [...a.names], cells = [...a.cells];
    b.names.forEach((n, i) => { const j = names.indexOf(n); if (j >= 0) cells[j] = b.cells[i]; else { names.push(n); cells.push(b.cells[i]); } });
    return new MRecord(names, cells);
  }
  if (a instanceof MTable && b instanceof MTable) return combineTables([a, b]);
  if (a instanceof MDate && b instanceof MDate && a.kind === 'date' && b.kind === 'time') return new MDate(a.serial + b.serial, 'datetime');
  const hint = typeof a === 'string' || typeof b === 'string' ? ' Wrap numbers and dates in Text.From( ) before joining them to text.' : '';
  throw new MError(`We cannot apply operator & to types ${typeOf(a)} and ${typeOf(b)}.${hint}`);
}

function errorRecord(e: MError): MRecord {
  return MRecord.of({ Reason: e.reason, Message: e.message, Detail: e.detail });
}

/** Evaluate an expression. */
export function ev(node: Node, env: Env, cx: MCx): MValue {
  switch (node.t) {
    case 'lit': return node.v;
    case 'id': return lookup(node.name, env, cx);
    case 'let': {
      const vars = new Map<string, MValue | Lazy>();
      const inner = new Env(vars, env);
      for (const b of node.binds) vars.set(b.name, new Lazy(() => withStep(b, () => ev(b.e, inner, cx)), b.name));
      return ev(node.body, inner, cx);
    }
    case 'if': {
      const c = logical(ev(node.c, env, cx), 'the condition of if');
      if (c === null) throw new MError('We cannot convert the value null to type Logical (the condition of if is null).');
      return c ? ev(node.a, env, cx) : ev(node.b, env, cx);
    }
    case 'fn': {
      const params = node.params;
      const required = params.filter(p => !p.optional).length;
      return new MFunction(node.each ? 'each' : 'function', args => {
        const vars = new Map<string, MValue | Lazy>();
        params.forEach((p, i) => vars.set(p.name, i < args.length ? args[i] : null));
        return ev(node.body, new Env(vars, env), cx);
      }, required);
    }
    case 'try': {
      try {
        const v = ev(node.e, env, cx);
        return node.otherwise || node.catchFn ? v : MRecord.of({ HasError: false, Value: v });
      } catch (e) {
        if (!(e instanceof MError)) throw e;
        if (node.otherwise) return ev(node.otherwise, env, cx);
        if (node.catchFn) {
          const f = ev(node.catchFn, env, cx);
          if (!(f instanceof MFunction)) throw new MError('catch needs a function, such as (e) => …');
          return f.call(f.min === 0 && node.catchFn.t === 'fn' && node.catchFn.params.length === 0 ? [] : [errorRecord(e)], cx);
        }
        return MRecord.of({ HasError: true, Error: errorRecord(e) });
      }
    }
    case 'error': {
      const v = ev(node.e, env, cx);
      if (v instanceof MRecord) throw new MError(String(v.get('Message', true) ?? v.get('Reason', true) ?? 'Error'), String(v.get('Reason', true) ?? 'Expression.Error'), v.get('Detail', true));
      throw new MError(typeof v === 'string' ? v : String(v), 'Expression.Error');
    }
    case 'bin': {
      const op = node.op;
      if (op === 'and' || op === 'or') {
        const a = logical(ev(node.a, env, cx), `the left side of ${op}`);
        if (op === 'and' && a === false) return false;
        if (op === 'or' && a === true) return true;
        const b = logical(ev(node.b, env, cx), `the right side of ${op}`);
        if (op === 'and') return a === null ? (b === false ? false : null) : b;
        return a === null ? (b === true ? true : null) : b;
      }
      if (op === '??') { const a = ev(node.a, env, cx); return a !== null ? a : ev(node.b, env, cx); }
      const a = ev(node.a, env, cx), b = ev(node.b, env, cx);
      switch (op) {
        case '=': return mEquals(a, b);
        case '<>': return !mEquals(a, b);
        case '<': case '>': case '<=': case '>=': {
          if (a === null || b === null) return null;
          const c = mCompare(a, b, op);
          return op === '<' ? c < 0 : op === '>' ? c > 0 : op === '<=' ? c <= 0 : c >= 0;
        }
        case '&': return concat(a, b);
        default: return arith(op, a, b);
      }
    }
    case 'un': {
      const v = ev(node.e, env, cx);
      if (node.op === 'not') { const b = logical(v, 'not'); return b === null ? null : !b; }
      if (v === null) return null;
      if (typeof v === 'number') return node.op === '-' ? -v : v;
      if (v instanceof MDuration) return node.op === '-' ? new MDuration(-v.days) : v;
      throw new MError(`We cannot apply operator ${node.op} to type ${typeOf(v)}.`);
    }
    case 'list': {
      const out: MValue[] = [];
      for (const it of node.items) {
        if ('range' in it) {
          const a = ev(it.range[0], env, cx), b = ev(it.range[1], env, cx);
          if (typeof a !== 'number' || typeof b !== 'number') throw new MError('A list range such as {1..10} needs whole numbers.');
          if (b - a > 10_000_000) throw new MError('That list range is too long.');
          for (let i = a; i <= b; i++) out.push(i);
        } else out.push(ev(it, env, cx));
      }
      return out;
    }
    case 'rec': {
      // fields can refer to each other by name, like steps of a let
      const vars = new Map<string, MValue | Lazy>();
      const inner = new Env(vars, env);
      const cells = node.fields.map(f => { const l = new Lazy(() => ev(f.e, inner, cx), f.name); vars.set(f.name, l); return l; });
      const names = node.fields.map(f => f.name);
      const dup = names.find((n, i) => names.indexOf(n) !== i);
      if (dup) throw new MError(`The field '${dup}' is in the record more than once.`);
      return new MRecord(names, cells);
    }
    case 'field': {
      const target = node.e ? ev(node.e, env, cx) : lookup('_', env, cx);
      return fieldOf(target, node.name, node.opt);
    }
    case 'proj': {
      const target = node.e ? ev(node.e, env, cx) : lookup('_', env, cx);
      if (target instanceof MRecord) {
        const names: string[] = [], cells: MRecord['cells'] = [];
        for (const n of node.names) {
          const i = target.idx(n);
          if (i < 0 && !node.opt) throw new MError(`The field '${n}' of the record wasn't found.`);
          names.push(n); cells.push(i < 0 ? null : target.cells[i]);
        }
        return new MRecord(names, cells);
      }
      if (target instanceof MTable) {
        const idx = node.names.map(n => target.col(n, node.opt));
        return target.with(target.rows.map(r => idx.map(i => (i < 0 ? null : r[i]))), [...node.names], idx.map(i => target.types[i]));
      }
      throw new MError(`We cannot apply field access to the type ${typeOf(target)}.`);
    }
    case 'item': {
      const target = ev(node.e, env, cx);
      const key = ev(node.key, env, cx);
      return itemOf(target, key, node.opt);
    }
    case 'call': {
      const f = ev(node.f, env, cx);
      if (!(f instanceof MFunction)) throw new MError(`${node.f.t === 'id' ? node.f.name : 'This value'} is a ${typeOf(f)}, not a function, so it can't be called with ( ).`);
      const args = node.args.map(a => ev(a, env, cx));
      return f.call(args, cx);
    }
    case 'type': return new MType(node.ty);
    case 'is': return isType(ev(node.e, env, cx), node.ty);
    case 'as': {
      const v = ev(node.e, env, cx);
      if (!isType(v, node.ty)) throw new MError(`We cannot convert a value of type ${typeOf(v)} to type ${node.ty.name}.`);
      return v;
    }
    case 'notimpl': throw new MError('Not implemented (…).', 'Expression.Error');
  }
}

/** Name the step that failed in errors that come out of it, once. */
function withStep(b: Binding, f: () => MValue): MValue {
  try { return f(); } catch (e) {
    if ((e instanceof MError || e instanceof MUnsupported) && !(e as { step?: string }).step) (e as { step?: string }).step = b.name;
    throw e;
  }
}

export function fieldOf(target: MValue, name: string, opt = false): MValue {
  if (target instanceof MRecord) return target.get(name, opt);
  if (target instanceof MTable) {
    const i = target.col(name, opt);
    return i < 0 ? null : target.column(i);
  }
  if (target === null && opt) return null;
  throw new MError(`We cannot apply field access [${name}] to the type ${typeOf(target)}.`);
}

export function itemOf(target: MValue, key: MValue, opt = false): MValue {
  if (Array.isArray(target)) {
    if (typeof key !== 'number') throw new MError('A list item is picked by its position, a number counted from 0.');
    if (key < 0 || key >= target.length) { if (opt) return null; throw new MError("There weren't enough elements in the enumeration to complete the operation.", 'Expression.Error'); }
    return target[key];
  }
  if (target instanceof MTable) {
    if (typeof key === 'number') {
      if (key < 0 || key >= target.rowCount) { if (opt) return null; throw new MError("There weren't enough elements in the enumeration to complete the operation.", 'Expression.Error'); }
      return target.record(key);
    }
    if (key instanceof MRecord) {
      const cols = key.names.map(n => target.col(n));
      const want = key.values();
      const hits: number[] = [];
      for (let r = 0; r < target.rowCount && hits.length < 2; r++) if (cols.every((c, j) => mEquals(cellValue(target.rows[r][c]), want[j]))) hits.push(r);
      if (hits.length === 1) return target.record(hits[0]);
      if (opt && hits.length === 0) return null;
      throw new MError(hits.length ? 'The key matched more than one row in the table.' : `The key didn't match any rows in the table (${key.names.map((n, j) => `${n} = ${JSON.stringify(want[j])}`).join(', ')}).`, 'Expression.Error');
    }
  }
  throw new MError(`We cannot apply { } to the type ${typeOf(target)}.`);
}

// ── Running a whole query ─────────────────────────────────────────────────

export interface MRunOptions {
  /** stop at this step of the let (for clicking a step in Applied Steps) */
  step?: string;
}

/** Run M code synchronously. Throws MNeedsData when a web call has to be fetched first. */
export function runMSync(code: string, host: MHost, opts: MRunOptions = {}): MValue {
  const root = parseM(code);
  const cx: MCx = { host };
  if (opts.step !== undefined && root.t === 'let') {
    const env = new Env(new Map());
    const vars = new Map<string, MValue | Lazy>();
    const inner = new Env(vars, env);
    for (const b of root.binds) vars.set(b.name, new Lazy(() => withStep(b, () => ev(b.e, inner, cx)), b.name));
    const hit = inner.find(opts.step);
    if (!hit) throw new MError(`The step ${opts.step} is not in the query.`);
    return hit.v;
  }
  return ev(root, new Env(new Map()), cx);
}

export type WebFetcher = (req: WebRequest) => Promise<string>;

/** Run M code, fetching any web calls it makes (Web.Contents) and running again with their answers. */
export async function runM(code: string, host: MHost, fetcher?: WebFetcher, opts: MRunOptions = {}): Promise<MValue> {
  const web = (host.web ??= new Map());
  for (let round = 0; round < 50; round++) {
    try {
      return runMSync(code, host, opts);
    } catch (e) {
      if (!(e instanceof MNeedsData)) throw e;
      if (!fetcher) throw new MUnsupported(`Web.Contents can't reach ${e.request.url} here.`);
      web.set(e.key, await fetcher(e.request));
    }
  }
  throw new MError('The query makes too many web calls (more than 50).');
}

/** Run M code and turn the answer into a Frame for a sheet. */
export async function runMToFrame(code: string, host: MHost, fetcher?: WebFetcher, opts: MRunOptions = {}): Promise<Frame & { errors: number }> {
  const v = await runM(code, host, fetcher, opts);
  return valueToFrame(v, host.dateOrder);
}

/** A readable message for an error out of M, naming the step it came from. */
export function mErrorMessage(e: unknown): string {
  const step = (e as { step?: string }).step;
  const msg = e instanceof MError ? `${e.reason}: ${e.message}` : (e as Error).message;
  return step ? `${msg} (in step ${step})` : msg;
}

/** M functions in the code that MeeBI does not run, to warn about before running. */
export function unknownFunctions(code: string): string[] {
  const out = new Set<string>();
  let toks;
  try { toks = tokenize(code); } catch { return []; }
  for (const t of toks) if (t.k === 'id' && (t.v.includes('.') || t.v.startsWith('#')) && !LIBRARY.has(t.v) && unknownName(t.v) instanceof MUnsupported) out.add(t.v);
  return [...out];
}
