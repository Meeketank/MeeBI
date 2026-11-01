// Auto Fill: what the fill handle writes when it is dragged, and the choices in its
// right-click menu (Copy Cells, Fill Series, Fill Formatting Only, Fill Weekdays…).

import type { Raw } from './types';
import { dateToSerial, serialToParts } from './values';

export type FillMode =
  | 'auto'        // what a plain drag does: series where Excel sees one, otherwise copies
  | 'copy'        // Copy Cells
  | 'series'      // Fill Series: a single number or date counts up by one
  | 'formats'     // Fill Formatting Only
  | 'values'      // Fill Without Formatting
  | 'days' | 'weekdays' | 'months' | 'years'
  | 'linear'      // Linear Trend (best-fit straight line)
  | 'growth';     // Growth Trend (best-fit exponential)

export const FILL_MODE_LABELS: Record<FillMode, string> = {
  auto: 'Auto Fill',
  copy: 'Copy Cells',
  series: 'Fill Series',
  formats: 'Fill Formatting Only',
  values: 'Fill Without Formatting',
  days: 'Fill Days',
  weekdays: 'Fill Weekdays',
  months: 'Fill Months',
  years: 'Fill Years',
  linear: 'Linear Trend',
  growth: 'Growth Trend',
};

/** The choices that make sense for a source: date units only for dates, trends only for numbers. */
export function fillModesFor(values: Raw[], isDate: boolean): FillMode[] {
  const nums = values.length > 0 && values.every(v => typeof v === 'number');
  const out: FillMode[] = ['copy', 'series', 'formats', 'values'];
  if (nums && isDate) out.push('days', 'weekdays', 'months', 'years');
  if (nums && !isDate && values.length > 1) out.push('linear', 'growth');
  return out;
}

/**
 * A generator for the i-th value after the source (i = 0 is the first new cell), or null when
 * the source should simply be repeated. `values` is in fill order (reversed when filling up or left).
 */
let customLists: string[][] = [];
/** The workbook's custom lists, read by the fill handle (Excel: File > Options > Advanced > Edit Custom Lists). */
export function setCustomLists(lists: string[][] | undefined) { customLists = (lists ?? []).filter(l => l.length > 1); }

const ORD = (k: number) => { const t = k % 100; return `${k}${t >= 11 && t <= 13 ? 'th' : k % 10 === 1 ? 'st' : k % 10 === 2 ? 'nd' : k % 10 === 3 ? 'rd' : 'th'}`; };

export function detectSeries(values: Raw[]): ((i: number) => Raw) | null {
  const n = values.length;
  if (!n) return null;
  // the workbook's own lists first, as Excel: one item continues the list round and round
  for (const list of customLists) {
    const low = list.map(x => x.toLowerCase());
    const idx = (v: Raw) => (typeof v === 'string' ? low.indexOf(v.trim().toLowerCase()) : -1);
    if (values.every(v => idx(v) >= 0)) {
      const step = n > 1 ? idx(values[n - 1]) - idx(values[n - 2]) || 1 : 1;
      const last = idx(values[n - 1]);
      return i => list[(((last + step * (i + 1)) % list.length) + list.length) % list.length];
    }
  }
  // quarters go round: Q1, Q2, Q3, Q4, Q1 ("Qtr 3", "Quarter 2", "Q3 2024" moves to Q4 2024, then Q1 2025)
  if (values.every(v => typeof v === 'string' && /^\s*(q|qtr\.?\s*|quarter\s*)([1-4])(\s+(?:fy\s*)?(\d{2,4}))?\s*$/i.test(v))) {
    const ps = (values as string[]).map(v => { const m = /^\s*(q|qtr\.?\s*|quarter\s*)([1-4])(\s+(?:fy\s*)?(\d{2,4}))?\s*$/i.exec(v)!; return { pre: m[1], q: +m[2], yTxt: m[3], y: m[4] ? +m[4] : undefined }; });
    const l = ps[n - 1];
    const step = n > 1 ? (((l.q - ps[n - 2].q) + ((l.y ?? 0) - (ps[n - 2].y ?? 0)) * 4) || 1) : 1;
    return i => {
      const k = (l.q - 1) + step * (i + 1);
      const q = ((k % 4) + 4) % 4 + 1;
      if (l.y === undefined) return `${l.pre}${q}`;
      const y = l.y + Math.floor(k / 4);
      return `${l.pre}${q}${l.yTxt!.replace(/\d{2,4}\s*$/, String(y).padStart(l.yTxt!.trim().replace(/\D/g, '').length, '0').slice(-l.yTxt!.trim().replace(/\D/g, '').length))}`;
    };
  }
  // ordinals: 1st, 2nd, 3rd, 4th
  if (values.every(v => typeof v === 'string' && /^\s*\d+(st|nd|rd|th)\s*$/i.test(v))) {
    const ks = (values as string[]).map(v => parseInt(v, 10));
    const step = n > 1 ? ks[n - 1] - ks[n - 2] : 1;
    return i => ORD(ks[n - 1] + step * (i + 1));
  }
  if (values.every(v => typeof v === 'number')) {
    const nums = values as number[];
    if (n === 1) return null; // single number copies (Excel default)
    const step = (nums[n - 1] - nums[0]) / (n - 1);
    const linear = nums.every((v, i) => Math.abs(v - (nums[0] + step * i)) < 1e-9);
    if (!linear) return null;
    return i => parseFloat((nums[n - 1] + step * (i + 1)).toPrecision(15));
  }
  if (values.every(v => typeof v === 'string' && /\d+$/.test(v))) {
    const parts = (values as string[]).map(v => { const m = /^(.*?)(\d+)$/.exec(v)!; return { p: m[1], n: +m[2], w: m[2].length }; });
    if (parts.every(p => p.p === parts[0].p)) {
      const step = n > 1 ? parts[n - 1].n - parts[n - 2].n : 1;
      return i => `${parts[0].p}${String(parts[n - 1].n + step * (i + 1)).padStart(parts[0].w, '0')}`;
    }
  }
  const MONTHS = ['january', 'february', 'march', 'april', 'may', 'june', 'july', 'august', 'september', 'october', 'november', 'december'];
  const DAYS = ['sunday', 'monday', 'tuesday', 'wednesday', 'thursday', 'friday', 'saturday'];
  for (const list of [MONTHS, DAYS]) {
    const short = list.map(x => x.slice(0, 3));
    const idx = (v: Raw) => { if (typeof v !== 'string') return -1; const l = v.toLowerCase(); let i = list.indexOf(l); if (i < 0) i = short.indexOf(l); return i; };
    if (values.every(v => idx(v) >= 0)) {
      const last = values[n - 1] as string;
      const useShort = last.length <= 3;
      const cap = (s: string) => (last === last.toUpperCase() ? s.toUpperCase() : last[0] === last[0].toUpperCase() ? s[0].toUpperCase() + s.slice(1) : s);
      const step = n > 1 ? idx(values[n - 1]) - idx(values[n - 2]) : 1;
      return i => { const k = (((idx(last) + step * (i + 1)) % list.length) + list.length) % list.length; return cap(useShort ? short[k] : list[k]); };
    }
  }
  return null;
}

/** Add whole months to a date serial, keeping the day (clamped to the month's last day) and time. */
function addMonths(serial: number, months: number): number {
  const p = serialToParts(serial);
  const total = p.y * 12 + (p.m - 1) + months;
  const y = Math.floor(total / 12), m = (total % 12) + 1;
  const last = new Date(Date.UTC(y, m, 0)).getUTCDate();
  return dateToSerial(y, m, Math.min(p.d, last)) + (serial - Math.floor(serial));
}

function addWeekdays(serial: number, k: number): number {
  let s = serial;
  const dir = k < 0 ? -1 : 1;
  let left = Math.abs(k);
  while (left > 0) {
    s += dir;
    const dow = serialToParts(s).dow;
    if (dow !== 0 && dow !== 6) left--;
  }
  return s;
}

/** Whole months between two date serials (for "Fill Months" from two example dates). */
function monthsBetween(a: number, b: number): number {
  const pa = serialToParts(a), pb = serialToParts(b);
  return (pb.y - pa.y) * 12 + (pb.m - pa.m);
}

function bestFit(nums: number[]): { a: number; b: number } {
  // y = a + b x with x = 0..n-1
  const n = nums.length;
  const mx = (n - 1) / 2, my = nums.reduce((s, v) => s + v, 0) / n;
  let sxy = 0, sxx = 0;
  nums.forEach((v, x) => { sxy += (x - mx) * (v - my); sxx += (x - mx) ** 2; });
  const b = sxx ? sxy / sxx : 0;
  return { a: my - b * mx, b };
}

const tidy = (n: number) => parseFloat(n.toPrecision(15));

/**
 * Values for `count` new cells from the source values (in fill order) under a fill mode.
 * Returns null for modes that repeat the source as-is (Copy Cells, formulas): the caller copies
 * and shifts formulas itself. `dir` is -1 when filling up or left: a single value then counts down.
 */
export function seriesFor(values: Raw[], mode: FillMode, isDate: boolean, dir: 1 | -1 = 1): ((i: number) => Raw) | null {
  const n = values.length;
  const nums = n > 0 && values.every(v => typeof v === 'number') ? (values as number[]) : null;
  switch (mode) {
    case 'copy': case 'formats': return null;
    case 'auto': case 'values': {
      const s = detectSeries(values);
      if (s) return s;
      // a single date counts on by a day, like Excel
      if (nums && n === 1 && isDate) return i => nums[0] + dir * (i + 1);
      return null;
    }
    case 'series': {
      if (nums && n === 1) return i => tidy(nums[0] + dir * (i + 1));
      return detectSeries(values);
    }
    case 'days': {
      if (!nums) return null;
      const step = n > 1 ? nums[n - 1] - nums[n - 2] : dir;
      return i => nums[n - 1] + step * (i + 1);
    }
    case 'weekdays': {
      if (!nums) return null;
      let cur = nums[n - 1];
      const memo: number[] = [];
      return i => { while (memo.length <= i) { cur = addWeekdays(cur, dir); memo.push(cur); } return memo[i]; };
    }
    case 'months': case 'years': {
      if (!nums) return null;
      const unit = mode === 'years' ? 12 : 1;
      let step = unit * dir;
      if (n > 1) { const d = monthsBetween(nums[n - 2], nums[n - 1]); step = mode === 'years' ? Math.round(d / 12) * 12 || 12 : d || 1; }
      return i => addMonths(nums[n - 1], step * (i + 1));
    }
    case 'linear': {
      if (!nums) return null;
      if (n === 1) return i => tidy(nums[0] + dir * (i + 1));
      const { a, b } = bestFit(nums);
      return i => tidy(a + b * (n + i));
    }
    case 'growth': {
      if (!nums) return null;
      if (n === 1 || nums.some(v => v <= 0)) return seriesFor(values, 'linear', isDate, dir);
      const { a, b } = bestFit(nums.map(Math.log));
      return i => tidy(Math.exp(a + b * (n + i)));
    }
  }
}
