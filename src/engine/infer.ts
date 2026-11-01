// Column types read from the values themselves, never from the heading.
//
// A sheet often keeps its figures as text: "₹44.20", "16,085.51", "1.234,56 €",
// "(1,200)", "12.5%", "3.2M", "40 kg", and its periods in shapes a cell parser
// does not take as dates: "2006-01", "01/2006", "2006 Q1", "Q1-06", "Jan'06",
// "200601", or a plain run of years. Analysis reads those columns as numbers
// and dates when nearly all of their values agree, so charts, totals and
// trends work on any sheet, whatever its headings are called or in what
// language they are written.

import type { Value } from './types';
import { dateToSerial, parseDateString, valueConfig } from './values';

export type PeriodGrain = 'day' | 'week' | 'month' | 'quarter' | 'year';
export interface LooseNumber { n: number; unit: string; percent: boolean }
export interface LoosePeriod { serial: number; grain: PeriodGrain }
export interface InferredColumn { type: 'number' | 'date'; values: Value[]; format: string; grain?: PeriodGrain; unit?: string; note: string; /** the values as the sheet holds them */ raw?: Value[] }

/** Share of non-blank values that must read the same way before a column is taken as numbers or dates. */
const AGREE = 0.9;

const SPACES = /[\s   ]/g;
// any currency sign Unicode knows ($ € £ ¥ ₹ ₩ ₽ ₺ ₫ ฿ ₦ ₱ …)
const CUR_SIGN = /\p{Sc}/u;
const MAG: Record<string, number> = { k: 1e3, m: 1e6, mn: 1e6, mm: 1e6, b: 1e9, bn: 1e9, t: 1e12, tn: 1e12 };

/** The digits part of a number with any thousands separator and either decimal mark. */
function plainNumber(t: string): number | null {
  if (!/^\d[\d.,'’_]*$|^[.,]\d+$/.test(t)) return null;
  const s = t.replace(/['’_]/g, '');
  const dots = (s.match(/\./g) ?? []).length, commas = (s.match(/,/g) ?? []).length;
  let norm: string;
  if (dots && commas) {
    // the last mark is the decimal one: 1,234.56 or 1.234,56
    norm = s.lastIndexOf(',') > s.lastIndexOf('.') ? s.replace(/\./g, '').replace(',', '.') : s.replace(/,/g, '');
    if (!/^\d+(\.\d+)?$/.test(norm)) return null;
  } else if (commas) {
    // 1,234 / 12,34,567 (Indian groups) are thousands; 3,5 or 12,75 is a decimal comma
    if (/^\d{1,3}(,\d{2,3})*,\d{3}$/.test(s)) norm = s.replace(/,/g, '');
    else if (commas === 1 && /^\d+,\d+$/.test(s)) norm = s.replace(',', '.');
    else return null;
  } else if (dots > 1) {
    // 1.234.567 groups with dots
    if (!/^\d{1,3}(\.\d{3})+$/.test(s)) return null;
    norm = s.replace(/\./g, '');
  } else norm = s;
  if (!/^(\d+(\.\d*)?|\.\d+)$/.test(norm)) return null;
  // a leading zero on a whole number (00123, 0412) is a code, not an amount
  if (/^0\d/.test(norm)) return null;
  const n = parseFloat(norm);
  return isFinite(n) ? n : null;
}

/**
 * Reads a number written any common way: currency signs or codes before or after, thousands
 * separators of any kind, a decimal comma, a sign, brackets or a trailing minus for negatives,
 * percent, and units or scale words after it (kg, pts, K, M, bn). `unit` is what was around it.
 */
export function looseNumber(raw: string): LooseNumber | null {
  let t = raw.replace(SPACES, ' ').trim();
  if (!t || t.length > 40 || !/\d/.test(t)) return null;
  let neg = false, percent = false;
  if (/^\(.*\)$/.test(t)) { neg = true; t = t.slice(1, -1).trim(); }
  if (/^[-−–]/.test(t)) { neg = !neg; t = t.slice(1).trim(); } else if (t.startsWith('+')) t = t.slice(1).trim();
  if (/[-−]$/.test(t)) { neg = !neg; t = t.slice(0, -1).trim(); }
  let pre = '', post = '';
  // before the digits: a currency sign, or a short code followed by a space or a dot ("Rs. 40", "USD 12")
  let m = /^(\p{Sc}+|[A-Za-z]{1,4}\.?\s+|[A-Za-z]{1,3}\.)\s*/u.exec(t);
  if (m && (CUR_SIGN.test(m[1]) || /[\s.]$/.test(m[1]))) { pre = m[1].trim(); t = t.slice(m[0].length); }
  if (/^[-−–]/.test(t)) { neg = !neg; t = t.slice(1).trim(); }
  // after the digits: a percent, a currency sign or code, a unit or a scale word
  m = /\s*(%|\p{Sc}+|[A-Za-z]{1,4}\.?|[A-Za-z]{1,4}\s*\p{Sc})$/u.exec(t);
  if (m) { post = m[1].trim(); t = t.slice(0, m.index).trim(); }
  if (post === '%') percent = true;
  // a percent sign and a unit together, or digits left inside letters, are not a plain number
  if (/[^\d.,'’_]/.test(t)) return null;
  let n = plainNumber(t);
  if (n === null) return null;
  const unit = (pre || (percent ? '' : post)).replace(/\.$/, '');
  const mag = !pre && !percent ? MAG[post.toLowerCase()] : undefined;
  if (mag) n *= mag;
  if (percent) n /= 100;
  return { n: neg ? -n : n, unit: mag ? `×${post}` : unit, percent };
}

const MONTH_NAMES = ['january', 'february', 'march', 'april', 'may', 'june', 'july', 'august', 'september', 'october', 'november', 'december'];
// a month's name or its start (Jan, Sept, Febr), never another word that begins the same way (Marketing)
const monthOf = (s: string) => { const w = s.toLowerCase(); const i = w.length >= 3 ? MONTH_NAMES.findIndex(n => n.startsWith(w)) : -1; return i < 0 ? 0 : i + 1; };
const year4 = (y: string) => (y.length === 2 ? (+y < 50 ? 2000 + +y : 1900 + +y) : +y);
const okYear = (y: number) => y >= 1800 && y <= 2200;

/** ISO week 1's Monday, as a date serial. */
function isoWeek(y: number, w: number): number {
  const jan4 = dateToSerial(y, 1, 4);
  const dow = (new Date(Date.UTC(y, 0, 4)).getUTCDay() + 6) % 7;
  return jan4 - dow + (w - 1) * 7;
}

/** Reads a period written as text: a full date, or a month, quarter, week or year in any common shape. */
export function loosePeriod(raw: string, order: 'dmy' | 'mdy' | 'ymd' = valueConfig.dateOrder): LoosePeriod | null {
  const s = raw.replace(SPACES, ' ').trim();
  if (!s || s.length > 40) return null;
  let m: RegExpExecArray | null;
  // year and month: 2006-01, 2006/1, 2006.01, 2006 01, 200601
  if ((m = /^(\d{4})[-/. ]?(\d{1,2})$/.exec(s)) && (s.length !== 6 || /^\d{6}$/.test(s)) && okYear(+m[1]) && +m[2] >= 1 && +m[2] <= 12 && (m[2].length === 2 || /[-/. ]/.test(s))) return { serial: dateToSerial(+m[1], +m[2], 1), grain: 'month' };
  // month and year: 01/2006, 1-2006
  if ((m = /^(\d{1,2})[-/. ](\d{4})$/.exec(s)) && okYear(+m[2]) && +m[1] >= 1 && +m[1] <= 12) return { serial: dateToSerial(+m[2], +m[1], 1), grain: 'month' };
  // quarters: 2006 Q1, 2006-Q1, 2006Q1, Q1 2006, Q1-06, Q1'06, 1Q06
  if ((m = /^(\d{4})\s*[-/ ]?\s*Q([1-4])$/i.exec(s)) && okYear(+m[1])) return { serial: dateToSerial(+m[1], (+m[2] - 1) * 3 + 1, 1), grain: 'quarter' };
  if ((m = /^Q([1-4])\s*[-/ '’]?\s*(?:FY)?\s*(\d{2}|\d{4})$/i.exec(s)) || (m = /^([1-4])Q\s*[-/ '’]?\s*(\d{2}|\d{4})$/i.exec(s))) { const y = year4(m[2]); if (okYear(y)) return { serial: dateToSerial(y, (+m[1] - 1) * 3 + 1, 1), grain: 'quarter' }; }
  // ISO weeks: 2006-W05
  if ((m = /^(\d{4})-?W(\d{1,2})$/i.exec(s)) && okYear(+m[1]) && +m[2] >= 1 && +m[2] <= 53) return { serial: isoWeek(+m[1], +m[2]), grain: 'week' };
  // month names: Jan 2006, January-06, Jan'06, 2006 Jan, 2006-January
  if ((m = /^([A-Za-z]{3,9})\.?\s*[-/ '’,.]?\s*(\d{2}|\d{4})$/.exec(s)) && monthOf(m[1]) && okYear(year4(m[2]))) return { serial: dateToSerial(year4(m[2]), monthOf(m[1]), 1), grain: 'month' };
  if ((m = /^(\d{4})\s*[-/ ,.]?\s*([A-Za-z]{3,9})$/.exec(s)) && monthOf(m[2]) && okYear(+m[1])) return { serial: dateToSerial(+m[1], monthOf(m[2]), 1), grain: 'month' };
  // financial or calendar years written with a prefix: FY2006, FY06, CY2006
  if ((m = /^[A-Za-z]{2}\s*[-' ]?\s*(\d{2}|\d{4})$/.exec(s)) && /^(fy|cy)/i.test(s) && okYear(year4(m[1]))) return { serial: dateToSerial(year4(m[1]), 1, 1), grain: 'year' };
  // a full date or date-time in any order the cell parser knows, or an ISO stamp
  const d = parseDateString(s.replace(/(\d)(st|nd|rd|th)\b/i, '$1'), order);
  if (d && d.serial >= 1) return { serial: d.serial, grain: 'day' };
  if ((m = /^(\d{4})-(\d{2})-(\d{2})T/.exec(s)) && okYear(+m[1])) return { serial: dateToSerial(+m[1], +m[2], +m[3]), grain: 'day' };
  return null;
}

const GRAIN_FORMAT: Record<PeriodGrain, string> = { day: 'dd-mm-yyyy', week: 'dd-mm-yyyy', month: 'mmm-yyyy', quarter: 'mmm-yyyy', year: 'yyyy' };

const filledOf = (col: Value[]) => col.filter(v => v !== null && v !== '' && !(typeof v === 'string' && !v.trim()));

/** Whole numbers that run in order with a steady step, mostly one per row: a sequence of periods. */
function steadyRun(ns: number[]): boolean {
  if (ns.length < 4) return false;
  let up = 0, down = 0;
  for (let i = 1; i < ns.length; i++) { if (ns[i] > ns[i - 1]) up++; else if (ns[i] < ns[i - 1]) down++; }
  return Math.max(up, down) >= (ns.length - 1) * 0.9 && new Set(ns).size >= ns.length * 0.9;
}

/**
 * The type a column's values agree on, when the sheet stored them in another one: text that is
 * nearly all numbers or periods, or whole numbers that are periods (200601…, or 1990, 1991…
 * running in order, one per row). Returns null when the column is fine as it is or the values disagree.
 */
export function inferColumn(col: Value[], type: 'number' | 'text' | 'date' | 'bool', order: 'dmy' | 'mdy' | 'ymd' = valueConfig.dateOrder): InferredColumn | null {
  const filled = filledOf(col);
  if (filled.length < 3) return null;
  if (type === 'number') {
    const ns = filled.filter((v): v is number => typeof v === 'number');
    if (ns.length < filled.length * AGREE || !ns.every(Number.isInteger)) return null;
    // 200601, 200602…: year and month in one number, running in order
    if (ns.every(n => n >= 180001 && n <= 220012 && n % 100 >= 1 && n % 100 <= 12) && steadyRun(ns)) {
      return { type: 'date', grain: 'month', format: GRAIN_FORMAT.month, values: col.map(v => (typeof v === 'number' ? dateToSerial(Math.floor(v / 100), v % 100, 1) : v)), note: 'year and month written as one number (e.g. 200601), read as months' };
    }
    // 1990, 1991, 1992…: one row per year, in order
    if (ns.every(okYear) && steadyRun(ns)) {
      const steps = new Set(ns.slice(1).map((n, i) => Math.abs(n - ns[i])));
      if (steps.size <= 2 && Math.min(...steps) >= 1 && Math.max(...steps) <= 5) return { type: 'date', grain: 'year', format: GRAIN_FORMAT.year, values: col.map(v => (typeof v === 'number' ? dateToSerial(v, 1, 1) : v)), note: 'a run of years, one per row, read as the time axis' };
    }
    return null;
  }
  if (type !== 'text') return null;
  const texts = filled.map(v => (typeof v === 'string' ? v : typeof v === 'number' ? String(v) : null));
  if (texts.some(t => t === null)) return null;
  const strs = texts as string[];

  // periods first: "2006-01" is a month, not the sum 2006 - 1
  const periods = strs.map(s => loosePeriod(s, order));
  const okP = periods.filter((p): p is LoosePeriod => !!p);
  if (okP.length >= strs.length * AGREE) {
    const grains = new Map<PeriodGrain, number>();
    okP.forEach(p => grains.set(p.grain, (grains.get(p.grain) ?? 0) + 1));
    const grain = [...grains.entries()].sort((a, b) => b[1] - a[1])[0][0];
    const values = col.map(v => { if (typeof v !== 'string' && typeof v !== 'number') return v; const p = loosePeriod(String(v), order); return p ? p.serial : v; });
    return { type: 'date', grain, format: GRAIN_FORMAT[grain], values, note: `written as text, read as ${grain === 'day' ? 'dates' : `${grain}s`}` };
  }

  // then numbers: currency, separators, percent, units
  const nums = strs.map(looseNumber);
  const okN = nums.filter((p): p is LooseNumber => !!p);
  if (okN.length < strs.length * AGREE) return null;
  const units = new Map<string, number>();
  okN.forEach(p => units.set(p.unit, (units.get(p.unit) ?? 0) + 1));
  // one column, one kind of thing: mixed currencies or units are not added together
  const realUnits = [...units.keys()].filter(u => u && !u.startsWith('×'));
  if (realUnits.length > 1) return null;
  // codes like "A12", "B07" have a prefix glued on and are all different: those are names, not numbers
  // a word before or after whole numbers only ("Item 5", "Room 12", "Level 3") is a label, not a unit
  // of money or measure: words count as units only beside figures with decimals or thousands marks
  const wordUnit = realUnits.length === 1 && !CUR_SIGN.test(realUnits[0]);
  if (wordUnit && !strs.some(x => /\d[.,]\d/.test(x))) return null;
  const percent = okN.filter(p => p.percent).length >= okN.length * 0.5;
  const unit = realUnits[0] ?? '';
  const decimals = okN.some(p => !Number.isInteger(p.percent ? p.n * 100 : p.n));
  const sym = unit && CUR_SIGN.test(unit) ? unit : '';
  const format = percent ? (decimals ? '0.00%' : '0%') : `${sym ? `"${sym}"` : ''}#,##0${decimals ? '.00' : ''}${unit && !sym ? `" ${unit}"` : ''}`;
  const values = col.map(v => { if (typeof v !== 'string') return v; const p = looseNumber(v); return p ? p.n : v.trim() === '' ? null : v; });
  return { type: 'number', format, unit: unit || undefined, values, note: `written as text${unit ? ` with "${unit}"` : ''}, read as ${percent ? 'percentages' : 'numbers'}` };
}
