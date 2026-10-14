// Values of the Power Query M language (null, numbers, text, logicals, dates,
// durations, lists, records, tables, functions, types and binaries), how they
// compare and convert, and how a table moves to and from a MeeBI Frame.

import type { Frame } from './pipeline';
import type { Raw } from './types';
import type { TypeSpec } from './mLang';
import { dateToSerial, serialToParts, parseDateString } from './values';
import { formatValue } from './format';

export type MValue = null | number | string | boolean | MDate | MDuration | MValue[] | MRecord | MTable | MFunction | MType | MBinary;

/** An M error value: caught by `try`, and shown with its reason when nothing catches it. */
export class MError extends Error {
  constructor(message: string, public reason = 'Expression.Error', public detail: MValue = null) { super(message); this.name = 'MError'; }
}
/** A function or feature MeeBI does not run. Not caught by `try`, so the person sees which one. */
export class MUnsupported extends Error {
  constructor(message: string) { super(message); this.name = 'MUnsupported'; }
}
export interface WebRequest { url: string; headers?: Record<string, string>; content?: string }
/** Thrown when a web call has not been fetched yet; the async runner fetches it and runs again. */
export class MNeedsData extends Error {
  constructor(public key: string, public request: WebRequest) { super(`Waiting for ${request.url}`); this.name = 'MNeedsData'; }
}

export class MDate {
  constructor(public serial: number, public kind: 'date' | 'datetime' | 'time' = 'date') {}
}
export class MDuration {
  constructor(public days: number) {}
}
/** A value worked out the first time it is read (let steps, record fields, workbook tables). */
export class Lazy {
  private v: MValue = null;
  private state: 0 | 1 | 2 | 3 = 0;
  private err: unknown;
  constructor(private f: () => MValue, public label = '') {}
  force(): MValue {
    if (this.state === 2) return this.v;
    if (this.state === 3) throw this.err;
    if (this.state === 1) throw new MError(`${this.label ? `${this.label} refers to itself` : 'A value refers to itself'} (a cyclic reference).`);
    this.state = 1;
    try { this.v = this.f(); this.state = 2; return this.v; } catch (e) { this.state = 3; this.err = e; throw e; }
  }
}
/** A cell whose value could not be worked out; reading it raises the error (Power Query's row-level errors). */
export class MCellError {
  constructor(public err: MError) {}
}
export type Cell = MValue | Lazy | MCellError;

export function cellValue(c: Cell): MValue {
  if (c instanceof Lazy) return c.force();
  if (c instanceof MCellError) throw c.err;
  return c;
}

const lc = (s: string) => s.toLowerCase();

/** Find a name: exactly first, then ignoring case when only one matches. */
export function findName(names: string[], name: string): number {
  const i = names.indexOf(name);
  if (i >= 0) return i;
  const l = lc(name);
  const hits = names.map((n, j) => (lc(n) === l ? j : -1)).filter(j => j >= 0);
  return hits.length === 1 ? hits[0] : -1;
}

export class MRecord {
  constructor(public names: string[], public cells: Cell[]) {}
  static of(o: Record<string, MValue>): MRecord { return new MRecord(Object.keys(o), Object.values(o)); }
  idx(name: string): number { return findName(this.names, name); }
  has(name: string): boolean { return this.idx(name) >= 0; }
  get(name: string, optional = false): MValue {
    const i = this.idx(name);
    if (i < 0) { if (optional) return null; throw new MError(`The field '${name}' of the record wasn't found.`); }
    return cellValue(this.cells[i]);
  }
  values(): MValue[] { return this.cells.map(cellValue); }
}

export class MTable {
  constructor(public columns: string[], public rows: Cell[][], public types: (string | undefined)[] = []) {}
  col(name: string, optional = false): number {
    const i = findName(this.columns, name);
    if (i < 0 && !optional) throw new MError(`The column '${name}' of the table wasn't found.`, 'Expression.Error');
    return i;
  }
  record(r: number): MRecord { return new MRecord(this.columns, this.rows[r]); }
  column(i: number): MValue[] { return this.rows.map(row => cellValue(row[i])); }
  get rowCount() { return this.rows.length; }
  with(rows: Cell[][], columns = this.columns, types: (string | undefined)[] = columns === this.columns ? this.types : []): MTable { return new MTable(columns, rows, types); }
}

export class MFunction {
  constructor(public name: string, public impl: (args: MValue[], cx: MCx) => MValue, public min = 0, public max = Infinity) {}
  call(args: MValue[], cx: MCx): MValue {
    if (args.length < this.min) throw new MError(`${this.name || 'The function'} needs ${this.min === this.max ? '' : 'at least '}${this.min} argument${this.min === 1 ? '' : 's'} but got ${args.length}.`);
    if (args.length > this.max) throw new MError(`${this.name || 'The function'} takes at most ${this.max} argument${this.max === 1 ? '' : 's'} but got ${args.length}.`);
    return this.impl(args, cx);
  }
}
export class MType {
  constructor(public spec: TypeSpec) {}
}
export class MBinary {
  /** text is null for File.Contents, which a browser can't read from a path */
  constructor(public text: string | null, public label: string) {}
}

export interface MHost {
  dateOrder?: 'dmy' | 'mdy';
  /** a workbook table (or loaded query) by name */
  table?(name: string): Frame | null;
  tableNames?(): string[];
  /** answers of web calls fetched so far, by request key */
  web?: Map<string, string>;
}
export interface MCx { host: MHost }

// ── Type names, equality and order ────────────────────────────────────────

export function typeOf(v: MValue): string {
  if (v === null) return 'Null';
  if (typeof v === 'number') return 'Number';
  if (typeof v === 'string') return 'Text';
  if (typeof v === 'boolean') return 'Logical';
  if (Array.isArray(v)) return 'List';
  if (v instanceof MDate) return v.kind === 'date' ? 'Date' : v.kind === 'time' ? 'Time' : 'DateTime';
  if (v instanceof MDuration) return 'Duration';
  if (v instanceof MRecord) return 'Record';
  if (v instanceof MTable) return 'Table';
  if (v instanceof MFunction) return 'Function';
  if (v instanceof MType) return 'Type';
  return 'Binary';
}

export function mEquals(a: MValue, b: MValue): boolean {
  if (a === b) return true;
  if (a === null || b === null) return false;
  if (typeof a === 'number' && typeof b === 'number') return a === b || (Number.isNaN(a) && Number.isNaN(b));
  if (a instanceof MDate && b instanceof MDate) return a.serial === b.serial && a.kind === b.kind;
  if (a instanceof MDuration && b instanceof MDuration) return a.days === b.days;
  if (Array.isArray(a) && Array.isArray(b)) return a.length === b.length && a.every((x, i) => mEquals(x, b[i]));
  if (a instanceof MRecord && b instanceof MRecord) return a.names.length === b.names.length && a.names.every(n => b.names.includes(n) && mEquals(a.get(n), b.get(n)));
  if (a instanceof MTable && b instanceof MTable) return a.columns.length === b.columns.length && a.columns.every((c, i) => c === b.columns[i]) && a.rowCount === b.rowCount && a.rows.every((r, i) => r.every((c, j) => mEquals(cellValue(c), cellValue(b.rows[i][j]))));
  if (a instanceof MBinary && b instanceof MBinary) return a.text === b.text;
  return false;
}

/** Compare two non-null values of the same kind (for < > and sorting). */
export function mCompare(a: MValue, b: MValue, op = '<'): number {
  if (typeof a === 'number' && typeof b === 'number') return a < b ? -1 : a > b ? 1 : 0;
  if (typeof a === 'string' && typeof b === 'string') return a < b ? -1 : a > b ? 1 : 0;
  if (typeof a === 'boolean' && typeof b === 'boolean') return a === b ? 0 : a ? 1 : -1;
  if (a instanceof MDate && b instanceof MDate) return a.serial - b.serial;
  if (a instanceof MDuration && b instanceof MDuration) return a.days - b.days;
  throw new MError(`We cannot apply operator ${op} to types ${typeOf(a)} and ${typeOf(b)}.`);
}

const RANK: Record<string, number> = { Null: 0, Logical: 1, Number: 2, Date: 3, DateTime: 3, Time: 3, Duration: 4, Text: 5 };
/** Sort order: nulls first, then by value; mixed kinds are kept apart by kind. */
export function sortCompare(a: MValue, b: MValue): number {
  if (a === null || b === null) return a === b ? 0 : a === null ? -1 : 1;
  const ta = typeOf(a), tb = typeOf(b);
  if (ta !== tb && RANK[ta] !== RANK[tb]) return (RANK[ta] ?? 9) - (RANK[tb] ?? 9);
  return mCompare(a, b);
}

/** A key that equal values share (for Distinct, Group and joins). */
export function keyOf(v: MValue): string {
  if (v === null) return 'n';
  if (typeof v === 'number') return `#${v}`;
  if (typeof v === 'string') return `"${v}`;
  if (typeof v === 'boolean') return v ? 'T' : 'F';
  if (v instanceof MDate) return `d${v.kind}${v.serial}`;
  if (v instanceof MDuration) return `u${v.days}`;
  if (Array.isArray(v)) return `[${v.map(keyOf).join('\u0001')}]`;
  if (v instanceof MRecord) return `{${v.names.map((n, i) => `${n}=${keyOf(cellValue(v.cells[i]))}`).join('\u0001')}}`;
  if (v instanceof MBinary) return `b${v.text}`;
  return `o${typeOf(v)}`;
}

// ── Dates ─────────────────────────────────────────────────────────────────

export const mDate = (y: number, m: number, d: number) => new MDate(dateToSerial(y, m, d), 'date');
export function dateParts(d: MDate) { return serialToParts(d.serial); }

const MONTHS = ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December'];
const DAYS = ['Sunday', 'Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday'];
export const monthName = (m: number) => MONTHS[m - 1];
export const dayName = (dow: number) => DAYS[dow];

/** .NET style date format: yyyy MM MMM MMMM dd ddd dddd HH hh mm ss tt and 'quoted' text. */
export function formatDate(d: MDate, fmt: string): string {
  const p = dateParts(d);
  const out: string[] = [];
  const re = /'[^']*'|"[^"]*"|\\.|yyyy|yy|y|MMMM|MMM|MM|M|dddd|ddd|dd|d|HH|H|hh|h|mm|m|ss|s|tt|fff|ff|f|./g;
  const two = (n: number) => String(n).padStart(2, '0');
  for (const t of fmt.match(re) ?? []) {
    const h12 = p.H % 12 || 12;
    switch (t) {
      case 'yyyy': out.push(String(p.y).padStart(4, '0')); break;
      case 'yy': out.push(two(p.y % 100)); break;
      case 'y': out.push(String(p.y % 100)); break;
      case 'MMMM': out.push(MONTHS[p.m - 1]); break;
      case 'MMM': out.push(MONTHS[p.m - 1].slice(0, 3)); break;
      case 'MM': out.push(two(p.m)); break;
      case 'M': out.push(String(p.m)); break;
      case 'dddd': out.push(DAYS[p.dow]); break;
      case 'ddd': out.push(DAYS[p.dow].slice(0, 3)); break;
      case 'dd': out.push(two(p.d)); break;
      case 'd': out.push(String(p.d)); break;
      case 'HH': out.push(two(p.H)); break;
      case 'H': out.push(String(p.H)); break;
      case 'hh': out.push(two(h12)); break;
      case 'h': out.push(String(h12)); break;
      case 'mm': out.push(two(p.M)); break;
      case 'm': out.push(String(p.M)); break;
      case 'ss': out.push(two(p.S)); break;
      case 's': out.push(String(p.S)); break;
      case 'tt': out.push(p.H < 12 ? 'AM' : 'PM'); break;
      case 'fff': case 'ff': case 'f': out.push('0'.repeat(t.length)); break;
      default: out.push(/^['"]/.test(t) ? t.slice(1, -1) : t.startsWith('\\') ? t.slice(1) : t);
    }
  }
  return out.join('');
}

export function dateText(d: MDate, order: 'dmy' | 'mdy' = 'dmy'): string {
  const day = order === 'mdy' ? 'M/d/yyyy' : 'dd/MM/yyyy';
  if (d.kind === 'time') return formatDate(d, 'HH:mm:ss');
  return formatDate(d, d.kind === 'datetime' ? `${day} HH:mm:ss` : day);
}

/** Text as a date: ISO (2024-01-31, 2024-01-31T10:00:00) or in the workbook's day order. */
export function parseDateText(s: string, order: 'dmy' | 'mdy' = 'dmy'): MDate | null {
  const t = s.trim();
  const iso = /^(\d{4})-(\d{1,2})-(\d{1,2})(?:[T ](\d{1,2}):(\d{2})(?::(\d{2})(?:\.\d+)?)?)?(Z|[+-]\d{2}:?\d{2})?$/.exec(t);
  if (iso) {
    const serial = dateToSerial(+iso[1], +iso[2], +iso[3]) + (iso[4] ? (+iso[4] * 3600 + +iso[5] * 60 + +(iso[6] ?? 0)) / 86400 : 0);
    return new MDate(serial, iso[4] ? 'datetime' : 'date');
  }
  const d = parseDateString(t, order);
  return d ? new MDate(d.serial, d.hasTime ? 'datetime' : 'date') : null;
}

// ── Conversions ───────────────────────────────────────────────────────────

export function numberText(n: number): string {
  if (Number.isNaN(n)) return 'NaN';
  if (!Number.isFinite(n)) return n > 0 ? 'Infinity' : '-Infinity';
  if (Number.isInteger(n)) return String(n);
  return String(parseFloat(n.toPrecision(15)));
}

export function durationText(d: MDuration): string {
  const neg = d.days < 0;
  let s = Math.round(Math.abs(d.days) * 86400);
  const days = Math.floor(s / 86400); s -= days * 86400;
  const h = Math.floor(s / 3600); s -= h * 3600;
  const m = Math.floor(s / 60); s -= m * 60;
  const two = (n: number) => String(n).padStart(2, '0');
  return `${neg ? '-' : ''}${days}.${two(h)}:${two(m)}:${two(s)}`;
}

export function toText(v: MValue, order: 'dmy' | 'mdy' = 'dmy'): string | null {
  if (v === null) return null;
  if (typeof v === 'string') return v;
  if (typeof v === 'number') return numberText(v);
  if (typeof v === 'boolean') return v ? 'true' : 'false';
  if (v instanceof MDate) return dateText(v, order);
  if (v instanceof MDuration) return durationText(v);
  if (v instanceof MBinary && v.text !== null) return v.text;
  throw new MError(`We cannot convert a value of type ${typeOf(v)} to type Text.`, 'Expression.Error');
}

export function textToNumber(s: string): number | null {
  let t = s.trim().replace(/\s/g, '');
  if (!t) return null;
  let scale = 1;
  if (t.endsWith('%')) { scale = 0.01; t = t.slice(0, -1); }
  if (/^\(.*\)$/.test(t)) t = `-${t.slice(1, -1)}`;
  t = t.replace(/^([+-]?)[$€£¥₹]/, '$1');
  if (/^[+-]?(\d{1,3}(,\d{3})+|\d*)(\.\d*)?([eE][+-]?\d+)?$/.test(t) && /\d/.test(t)) return parseFloat(t.replace(/,/g, '')) * scale;
  if (/^[+-]?0x[0-9a-f]+$/i.test(t)) return parseInt(t, 16);
  if (/^(-?infinity|nan)$/i.test(t)) return /nan/i.test(t) ? NaN : t.startsWith('-') ? -Infinity : Infinity;
  return null;
}

export function toNumber(v: MValue): number | null {
  if (v === null) return null;
  if (typeof v === 'number') return v;
  if (typeof v === 'boolean') return v ? 1 : 0;
  if (typeof v === 'string') {
    const n = textToNumber(v);
    if (n === null) throw new MError(`We couldn't convert to Number: "${v}"`, 'DataFormat.Error', v);
    return n;
  }
  if (v instanceof MDate) return v.serial;
  if (v instanceof MDuration) return v.days;
  throw new MError(`We cannot convert a value of type ${typeOf(v)} to type Number.`);
}

export function toDate(v: MValue, order: 'dmy' | 'mdy' = 'dmy', kind: 'date' | 'datetime' = 'date'): MDate | null {
  if (v === null) return null;
  if (v instanceof MDate) return new MDate(kind === 'date' ? Math.floor(v.serial) : v.serial, kind);
  if (typeof v === 'number') return new MDate(kind === 'date' ? Math.floor(v) : v, kind);
  if (typeof v === 'string') {
    const d = parseDateText(v, order);
    if (!d) throw new MError(`We couldn't parse the input provided as a ${kind === 'date' ? 'Date' : 'DateTime'} value: "${v}"`, 'DataFormat.Error', v);
    return new MDate(kind === 'date' ? Math.floor(d.serial) : d.serial, kind);
  }
  throw new MError(`We cannot convert a value of type ${typeOf(v)} to type ${kind === 'date' ? 'Date' : 'DateTime'}.`);
}

export function toLogical(v: MValue): boolean | null {
  if (v === null) return null;
  if (typeof v === 'boolean') return v;
  if (typeof v === 'number') return v !== 0;
  if (typeof v === 'string') {
    if (/^true$/i.test(v.trim())) return true;
    if (/^false$/i.test(v.trim())) return false;
  }
  throw new MError(`We cannot convert the value ${typeof v === 'string' ? `"${v}"` : typeOf(v)} to type Logical.`, 'DataFormat.Error');
}

/** Convert a value to a type named in M (type number, Int64.Type, type date …). */
export function convertTo(v: MValue, type: string, order: 'dmy' | 'mdy' = 'dmy'): MValue {
  switch (type) {
    case 'number': case 'Number.Type': case 'Decimal.Type': case 'Double.Type': case 'Single.Type': case 'Percentage.Type': return toNumber(v);
    case 'Int64.Type': case 'Int32.Type': case 'Int16.Type': case 'Int8.Type': case 'Byte.Type': { const n = toNumber(v); return n === null ? null : roundEven(n, 0); }
    case 'Currency.Type': { const n = toNumber(v); return n === null ? null : roundEven(n, 4); }
    case 'text': case 'Text.Type': return toText(v, order);
    case 'date': case 'Date.Type': return toDate(v, order, 'date');
    case 'datetime': case 'datetimezone': case 'DateTime.Type': case 'DateTimeZone.Type': return toDate(v, order, 'datetime');
    case 'logical': case 'Logical.Type': return toLogical(v);
    case 'time': case 'Time.Type': {
      if (v === null) return null;
      const d = v instanceof MDate ? v : typeof v === 'number' ? new MDate(v) : parseDateText(String(v), order);
      if (!d) throw new MError(`We couldn't parse the input provided as a Time value: "${String(v)}"`, 'DataFormat.Error');
      return new MDate(d.serial - Math.floor(d.serial), 'time');
    }
    case 'duration': case 'Duration.Type': return v === null ? null : v instanceof MDuration ? v : new MDuration(toNumber(v) ?? 0);
    default: return v;
  }
}

/** Round half to even (Power Query's default) or away from zero. */
export function roundEven(n: number, digits: number, awayFromZero = false): number {
  const f = Math.pow(10, digits);
  const x = n * f;
  const r = Math.round(x);
  const fixed = parseFloat(x.toFixed(9));
  if (!awayFromZero && Math.abs(fixed % 1) === 0.5) return (2 * Math.round(fixed / 2)) / f;
  if (awayFromZero && Math.abs(fixed % 1) === 0.5) return (Math.sign(fixed) * Math.ceil(Math.abs(fixed))) / f;
  return r / f;
}

export function numberToText(n: number, fmt?: string): string {
  if (!fmt) return numberText(n);
  const m = /^([CcDdEeFfGgNnPpXx])(\d*)$/.exec(fmt);
  if (m) {
    const k = m[1].toUpperCase(), p = m[2] === '' ? undefined : +m[2];
    switch (k) {
      case 'F': return n.toFixed(p ?? 2);
      case 'N': return n.toLocaleString('en-US', { minimumFractionDigits: p ?? 2, maximumFractionDigits: p ?? 2 });
      case 'P': return `${(n * 100).toLocaleString('en-US', { minimumFractionDigits: p ?? 2, maximumFractionDigits: p ?? 2 })} %`;
      case 'D': return (n < 0 ? '-' : '') + String(Math.abs(Math.trunc(n))).padStart(p ?? 0, '0');
      case 'E': return n.toExponential(p ?? 6).toUpperCase();
      case 'X': return Math.trunc(n).toString(16).toUpperCase().padStart(p ?? 0, '0');
      case 'C': return `$${n.toLocaleString('en-US', { minimumFractionDigits: p ?? 2, maximumFractionDigits: p ?? 2 })}`;
      default: return numberText(n);
    }
  }
  return formatValue(n, fmt).text;
}

// ── Tables and Frames ─────────────────────────────────────────────────────

const isDateFormat = (f?: string) => !!f && /(yy|dd|mmm)/i.test(f.replace(/"[^"]*"/g, ''));

/** A MeeBI table (header + rows) as an M table: dated columns become dates. */
export function frameToTable(f: Frame): MTable {
  const dated = f.headers.map((_, i) => isDateFormat(f.formats?.[i]));
  const timed = f.headers.map((_, i) => dated[i] && /h/i.test(f.formats?.[i] ?? ''));
  const rows: Cell[][] = f.rows.map(r => f.headers.map((_, i) => {
    const v = r[i] ?? null;
    return dated[i] && typeof v === 'number' ? new MDate(v, timed[i] || v % 1 !== 0 ? 'datetime' : 'date') : v;
  }));
  const types = f.headers.map((_, i) => {
    if (dated[i]) return timed[i] ? 'datetime' : 'date';
    let num = 0, txt = 0, log = 0;
    for (const r of f.rows) { const v = r[i]; if (typeof v === 'number') num++; else if (typeof v === 'string' && v !== '') txt++; else if (typeof v === 'boolean') log++; }
    return num && !txt && !log ? 'number' : txt && !num && !log ? 'text' : log && !num && !txt ? 'logical' : undefined;
  });
  return new MTable([...f.headers], rows, types);
}

/** Cell text for values a sheet can't hold (Power Query shows the same words). */
function placeholder(v: MValue): string {
  return `[${typeOf(v)}]`;
}

/** An M value as a Frame to load into a sheet. Cells with errors are left empty and counted. */
export function valueToFrame(v: MValue, order: 'dmy' | 'mdy' = 'dmy'): Frame & { errors: number } {
  let errors = 0;
  if (v instanceof MTable) {
    const formats: (string | undefined)[] = v.columns.map(() => undefined);
    const rows: Raw[][] = v.rows.map(r => r.map((c, i) => {
      let x: MValue;
      try { x = cellValue(c); } catch (e) { if (e instanceof MError) { errors++; return null; } throw e; }
      return toRaw(x, i);
    }));
    function toRaw(x: MValue, i: number): Raw {
      if (x === null || typeof x === 'number' || typeof x === 'string' || typeof x === 'boolean') return typeof x === 'number' && !Number.isFinite(x) ? numberText(x) : x;
      if (x instanceof MDate) {
        const want = x.kind === 'date' ? 'dd-mm-yyyy' : x.kind === 'time' ? 'hh:mm:ss' : 'dd-mm-yyyy hh:mm';
        if (!formats[i] || (formats[i] === 'dd-mm-yyyy' && want !== 'dd-mm-yyyy')) formats[i] = want;
        return x.serial;
      }
      if (x instanceof MDuration) return x.days;
      if (x instanceof MBinary && x.text !== null) return x.text;
      return placeholder(x);
    }
    return { headers: [...v.columns], rows, formats, errors };
  }
  if (Array.isArray(v)) return { ...valueToFrame(new MTable(['Value'], v.map(x => [x])), order) };
  if (v instanceof MRecord) return { ...valueToFrame(new MTable(['Name', 'Value'], v.names.map((n, i) => [n, v.cells[i]])), order) };
  return valueToFrame(new MTable(['Value'], [[v]]), order);
}
