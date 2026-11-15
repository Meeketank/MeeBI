// Value coercion and date helpers with Excel semantics.

import { CellError, isError, type Scalar, type Value } from './types';

// ── Dates (1900 date system, serial 1 = 1900-01-01, includes Lotus leap bug) ──

const MS_DAY = 86_400_000;
const EPOCH = Date.UTC(1899, 11, 30);

export function dateToSerial(y: number, m: number, d: number): number {
  // m is 1-based and may overflow (Excel DATE semantics)
  // Excel finds the first of the month, then adds the days on its own calendar, which has a
  // 29 February 1900 (the Lotus leap-year bug): DATE(1900,1,61) is 1 March, DATE(1900,3,0) is 29 Feb.
  const ms = Date.UTC(y, m - 1, 1);
  let serial = (ms - EPOCH) / MS_DAY;
  if (serial < 61) serial -= 1;
  return serial + Math.trunc(d) - 1;
}

export function jsDateToSerial(dt: Date, useLocal = false): number {
  const ms = useLocal
    ? Date.UTC(dt.getFullYear(), dt.getMonth(), dt.getDate(), dt.getHours(), dt.getMinutes(), dt.getSeconds(), dt.getMilliseconds())
    : dt.getTime();
  let serial = (ms - EPOCH) / MS_DAY;
  if (serial < 61) serial -= 1;
  return serial;
}

export interface DateParts { y: number; m: number; d: number; H: number; M: number; S: number; dow: number }

export function serialToParts(serial: number): DateParts {
  if (Math.floor(serial) === 60) return { y: 1900, m: 2, d: 29, H: 0, M: 0, S: 0, dow: 3 };
  // Excel's serial 0 is "0 January 1900" (a Saturday), which is how a time with no date is stored
  if (serial >= 0 && serial < 1) { const t = serialToParts(serial + 1); return { ...t, d: 0, dow: 6 }; }
  let s = serial;
  if (s < 60) s += 1;
  const dayPart = Math.floor(s);
  let frac = Math.round((s - dayPart) * 86400);
  if (frac >= 86400) frac = 86399;
  const dt = new Date(EPOCH + dayPart * MS_DAY);
  return {
    y: dt.getUTCFullYear(), m: dt.getUTCMonth() + 1, d: dt.getUTCDate(),
    H: Math.floor(frac / 3600), M: Math.floor((frac % 3600) / 60), S: frac % 60,
    dow: dt.getUTCDay(),
  };
}

export function serialToJsDate(serial: number): Date {
  const p = serialToParts(serial);
  return new Date(Date.UTC(p.y, p.m - 1, p.d, p.H, p.M, p.S));
}

export const todaySerial = () => {
  const n = new Date();
  return dateToSerial(n.getFullYear(), n.getMonth() + 1, n.getDate());
};
export const nowSerial = () => jsDateToSerial(new Date(), true);

/** Locale-ish settings that coercion depends on (set from the workbook). */
export const valueConfig: { dateOrder: 'dmy' | 'mdy' | 'ymd' } = { dateOrder: 'dmy' };

// ── Coercion ────────────────────────────────────────────────────────────────

export function numberToText(n: number): string {
  if (!isFinite(n)) return n > 0 ? '#NUM!' : '#NUM!';
  if (Number.isInteger(n) && Math.abs(n) < 1e21) return String(n);
  const p = parseFloat(n.toPrecision(15));
  const s = String(p);
  if (s.includes('e')) {
    const [mant, exp] = p.toExponential().split('e');
    const e = parseInt(exp, 10);
    return `${parseFloat(parseFloat(mant).toPrecision(6))}E${e < 0 ? '-' : '+'}${String(Math.abs(e)).padStart(2, '0')}`;
  }
  return s;
}

export function toText(v: Value): string | CellError {
  if (isError(v)) return v;
  if (v === null) return '';
  if (typeof v === 'boolean') return v ? 'TRUE' : 'FALSE';
  if (typeof v === 'number') return numberToText(v);
  if (typeof v === 'object') return lambdaAsValue(v);
  return v;
}

/**
 * A function value used where a number or text is needed: =Rate*10 with no name Rate reads RATE as a
 * function (Excel says #NAME?); a LAMBDA left uncalled is #CALC!.
 */
function lambdaAsValue(v: object): CellError {
  return 'eta' in v && (v as { eta?: string }).eta ? new CellError('#NAME?', `Unknown name ${(v as { eta: string }).eta}`) : new CellError('#CALC!', 'A LAMBDA needs to be called with its values');
}

export function toNumber(v: Value): number | CellError {
  if (isError(v)) return v;
  if (v === null) return 0;
  if (typeof v === 'number') return v;
  if (typeof v === 'boolean') return v ? 1 : 0;
  if (typeof v === 'object') return lambdaAsValue(v);
  const t = v.trim();
  if (t === '') return new CellError('#VALUE!');
  const parsed = parseInput(t, valueConfig.dateOrder);
  if (typeof parsed.value === 'number') return parsed.value;
  return new CellError('#VALUE!');
}

export function toBool(v: Value): boolean | CellError {
  if (isError(v)) return v;
  if (v === null) return false;
  if (typeof v === 'boolean') return v;
  if (typeof v === 'number') return v !== 0;
  if (typeof v === 'object') return lambdaAsValue(v);
  const u = v.trim().toUpperCase();
  if (u === 'TRUE') return true;
  if (u === 'FALSE') return false;
  return new CellError('#VALUE!');
}

const typeRank = (v: Scalar) => (typeof v === 'number' ? 0 : typeof v === 'string' ? 1 : typeof v === 'boolean' ? 2 : 0);

/** Excel comparison: numbers < text < booleans, text is case-insensitive. */
export function compareValues(a: Scalar, b: Scalar): number {
  if (a === null && b === null) return 0;
  if (a === null) a = typeof b === 'string' ? '' : typeof b === 'boolean' ? false : 0;
  if (b === null) b = typeof a === 'string' ? '' : typeof a === 'boolean' ? false : 0;
  const ra = typeRank(a), rb = typeRank(b);
  if (ra !== rb) return ra - rb;
  if (typeof a === 'number' && typeof b === 'number') return a === b ? 0 : a < b ? -1 : 1;
  if (typeof a === 'boolean' && typeof b === 'boolean') return a === b ? 0 : a ? 1 : -1;
  const sa = String(a).toLowerCase(), sb = String(b).toLowerCase();
  if (sa === sb) return 0;
  // accented letters sort with their base letter, as in Excel (São Paulo before Shanghai); still not equal
  // eslint-disable-next-line no-control-regex
  if (/[^\u0000-\u007f]/.test(sa) || /[^\u0000-\u007f]/.test(sb)) { const k = COLLATE.compare(sa, sb); if (k) return k; }
  return sa < sb ? -1 : 1;
}
const COLLATE = new Intl.Collator('en', { sensitivity: 'accent' });

// ── Parsing typed input ─────────────────────────────────────────────────────

export interface ParsedInput { value: Scalar; format?: string }

const MONTHS = ['jan', 'feb', 'mar', 'apr', 'may', 'jun', 'jul', 'aug', 'sep', 'oct', 'nov', 'dec'];

function monthIndex(s: string): number {
  const i = MONTHS.indexOf(s.slice(0, 3).toLowerCase());
  return i < 0 ? -1 : i + 1;
}

function validDate(y: number, m: number, d: number) {
  if (m < 1 || m > 12 || d < 1 || d > 31 || y < 1900 || y > 9999) return false;
  const dt = new Date(Date.UTC(y, m - 1, d));
  return dt.getUTCMonth() === m - 1;
}

const fixYear = (y: number) => (y < 100 ? (y < 30 ? 2000 + y : 1900 + y) : y);

function parseTime(s: string): number | null {
  const m = /^(\d{1,2}):(\d{2})(?::(\d{2}(?:\.\d+)?))?\s*(am|pm)?$/i.exec(s.trim());
  if (!m) return null;
  let h = +m[1];
  const mi = +m[2], se = m[3] ? +m[3] : 0;
  if (m[4]) { const pm = m[4].toLowerCase() === 'pm'; if (h === 12) h = pm ? 12 : 0; else if (pm) h += 12; }
  if (h > 23 || mi > 59 || se >= 60) return null;
  return (h * 3600 + mi * 60 + se) / 86400;
}

/** Parse a date string. Returns serial or null. */
export function parseDateString(s: string, order: 'dmy' | 'mdy' | 'ymd' = 'dmy'): { serial: number; hasTime: boolean } | null {
  let t = s.trim();
  let timePart = 0, hasTime = false;
  const tm = /[ T](\d{1,2}:\d{2}(?::\d{2}(?:\.\d+)?)?\s*(?:am|pm)?)(Z|[+-]\d{2}:?\d{2})?$/i.exec(t);
  if (tm) {
    const tp = parseTime(tm[1]);
    if (tp !== null) {
      timePart = tp; hasTime = true; t = t.slice(0, tm.index).trim();
      // a time zone (Z or +05:30) is turned into UTC, so two readings of the same moment agree
      const z = tm[2];
      if (z && z.toUpperCase() !== 'Z') {
        const zm = /^([+-])(\d{2}):?(\d{2})$/.exec(z)!;
        timePart -= (zm[1] === '-' ? -1 : 1) * (+zm[2] * 60 + +zm[3]) / 1440;
      }
    }
  }
  let y = 0, m = 0, d = 0;
  let mm: RegExpExecArray | null;
  if ((mm = /^(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})$/.exec(t))) { y = +mm[1]; m = +mm[2]; d = +mm[3]; }
  else if ((mm = /^(\d{1,2})[-/.](\d{1,2})[-/.](\d{2}|\d{4})$/.exec(t))) {
    const a = +mm[1], b = +mm[2]; y = fixYear(+mm[3]);
    if (order === 'mdy') { m = a; d = b; } else { d = a; m = b; }
    if (!validDate(y, m, d)) { const tmp = m; m = d; d = tmp; } // fall back to the other order
  }
  else if ((mm = /^(\d{1,2})[-\s/]([A-Za-z]{3,9})[-\s/,]*(\d{2}|\d{4})$/.exec(t))) { d = +mm[1]; m = monthIndex(mm[2]); y = fixYear(+mm[3]); }
  else if ((mm = /^([A-Za-z]{3,9})[-\s/.]+(\d{1,2})(?:st|nd|rd|th)?,?[-\s/]+(\d{2}|\d{4})$/.exec(t))) { m = monthIndex(mm[1]); d = +mm[2]; y = fixYear(+mm[3]); }
  else if ((mm = /^([A-Za-z]{3,9})[-\s/]+(\d{4})$/.exec(t))) { m = monthIndex(mm[1]); d = 1; y = +mm[2]; }
  else if (!hasTime) {
    const tOnly = parseTime(t);
    if (tOnly !== null) return { serial: tOnly, hasTime: true };
    return null;
  } else return null;
  if (!validDate(y, m, d)) return null;
  // a time zone can move the moment across midnight: the serial carries the whole day and time
  return { serial: dateToSerial(y, m, d) + timePart, hasTime };
}

// digits grouped the Western way (1,234,567) or the Indian way (12,34,567); "1,23" is neither
const NUM_CLEAN_RE = /^[+-]?(\d{1,3}(,\d{3})+|\d{1,2}(,\d{2})+,\d{3}|\d+)?(\.\d+)?([eE][+-]?\d+)?$/;
// thousands written with spaces (1 234 567), including the no-break and thin spaces many locales use
const SPACE_GROUPS_RE = /^[+-]?\d{1,3}([ \u00a0\u202f\u2009]\d{3})+(\.\d+)?$/;
/** The ISO currency codes the browser knows (USD, CHF, JPY …), so "CHF 50" reads as money but "SKU 50" does not. */
let isoCodes: Set<string> | null = null;
function isCurrencyCode(code: string): boolean {
  if (!isoCodes) {
    try { isoCodes = new Set((Intl as unknown as { supportedValuesOf?(k: string): string[] }).supportedValuesOf?.('currency') ?? []); } catch { isoCodes = new Set(); }
    if (!isoCodes.size) isoCodes = new Set(['USD', 'EUR', 'GBP', 'INR', 'JPY', 'CNY', 'CHF', 'AUD', 'CAD', 'SGD', 'AED', 'HKD', 'ZAR', 'BRL', 'SEK', 'NOK', 'DKK']);
  }
  return isoCodes.has(code);
}
/** More digits than a number keeps exactly (15): an ID, card or tracking number, kept as text. */
export const LONG_DIGITS = 15;

/**
 * Interpret text typed into a cell (or read from CSV) the way Excel does:
 * numbers, percentages, currency, dates, booleans. Anything else stays text.
 */
/** `codes`: reading a file, where "12E4" is far more often a code than 120,000. */
export function parseInput(raw: string, order: 'dmy' | 'mdy' | 'ymd' = 'dmy', currency = '', opts: { codes?: boolean } = {}): ParsedInput {
  const s = raw.trim();
  if (s === '') return { value: null };
  const up = s.toUpperCase();
  if (up === 'TRUE' || up === 'FALSE') return { value: up === 'TRUE' };

  let t = s;
  let neg = false;
  if (/^\(.*\)$/.test(t)) { neg = true; t = t.slice(1, -1).trim(); }
  // a trailing minus, as SAP and some ledgers write a negative ("100-")
  if (/^\d[\d,. ]*-$/.test(t)) { neg = !neg; t = t.slice(0, -1).trim(); }
  let fmt: string | undefined;
  let cur = '';
  // any currency sign (₹ $ € R$ HK$ …), Rs, or a three-letter currency code (USD, CHF), before or after the figure
  const code = /^([+-]?)\s*([A-Z]{3})(?=[\s\d])\s*/.exec(t);
  const curMatch = /^([+-]?)\s*([A-Z]{0,2}\p{Sc}|Rs\.?)\s*/u.exec(t) ?? (code && isCurrencyCode(code[2]) ? code : null) ?? /^([+-]?)\s*(Rs\.?|INR|USD)\s*/i.exec(t);
  if (curMatch) { cur = curMatch[2]; t = curMatch[1] + t.slice(curMatch[0].length); }
  else {
    const after = /\s*(\p{Sc}|[A-Z]{3})$/u.exec(t);
    if (after && /\d/.test(t.slice(0, after.index)) && (/\p{Sc}/u.test(after[1]) || isCurrencyCode(after[1]))) { cur = after[1]; t = t.slice(0, after.index).trim(); }
  }
  let pct = false;
  if (t.endsWith('%')) { pct = true; t = t.slice(0, -1).trim(); }
  if (SPACE_GROUPS_RE.test(t)) t = t.replace(/[ \u00a0\u202f\u2009]/g, ',');
  // an ID longer than a number can hold (card, order or tracking numbers) stays text, every digit kept
  if (/^[+-]?\d[\d,]*$/.test(t) && t.replace(/\D/g, '').length > LONG_DIGITS) return { value: s };
  // "12E4" with no decimal point and no sign on the power is a code, not 120,000 (software writes 1.2E+05)
  if (opts.codes && /^\d+[eE]\d+$/.test(t)) return { value: s };
  // a number needs digits before any power: "E1000" (an employee code) or "e5" is text, not NaN
  if (t !== '' && NUM_CLEAN_RE.test(t) && /^[+-]?(?:\d|\.\d)/.test(t) && Number.isFinite(parseFloat(t.replace(/,/g, '')))) {
    let n = parseFloat(t.replace(/,/g, ''));
    if (neg) n = -n;
    if (pct) { n = n / 100; fmt = /\.\d/.test(t) ? '0.00%' : '0%'; }
    else if (cur) {
      const sym = /^rs|^inr$/i.test(cur) ? '₹' : /^usd$/i.test(cur) ? '$' : cur;
      fmt = `"${sym}"#,##0${/\.\d/.test(t) ? '.00' : ''}`;
    } else if (/,/.test(t)) fmt = /\.\d/.test(t) ? '#,##0.00' : '#,##0';
    else if (/[eE]/.test(t)) fmt = '0.00E+00';
    // guard against precision noise like 0.1+0.2
    return { value: n, format: fmt };
  }
  void currency;
  const d = parseDateString(s, order);
  if (d) {
    const intPart = Math.floor(d.serial) !== 0;
    // dates always show two-digit days and months, day first, whatever order they were typed in
    const day = /^\d{1,2}[-/.]\d{1,2}[-/.]\d{2}(?!\d)/.test(s) ? 'dd-mm-yy' : 'dd-mm-yyyy';
    return { value: d.serial, format: d.hasTime ? (intPart ? `${day} hh:mm` : 'h:mm AM/PM') : day };
  }
  return { value: s };
}

export const isBlank = (v: Value) => v === null || v === '';
