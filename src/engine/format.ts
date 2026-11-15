// Excel number-format rendering. Delegates to SheetJS SSF and adds the
// pieces it lacks (section colours, Indian digit grouping).

import { SSF } from 'xlsx';
import { isError, type Value } from './types';
import { numberToText } from './values';
import { scaleTag } from './finance/formats';
import { formatNumberCode } from './numberFormat';

export interface Formatted { text: string; color?: string }

const COLORS: Record<string, string> = {
  red: '#dc2626', blue: '#2563eb', green: '#16a34a', black: '#111827', white: '#ffffff',
  magenta: '#c026d3', cyan: '#0891b2', yellow: '#ca8a04',
};

function splitSections(fmt: string): string[] {
  const out: string[] = [];
  let cur = '', inQ = false, inB = false;
  for (let i = 0; i < fmt.length; i++) {
    const ch = fmt[i];
    if (ch === '"') inQ = !inQ;
    else if (!inQ && ch === '[') inB = true;
    else if (!inQ && ch === ']') inB = false;
    if (ch === '\\' && i + 1 < fmt.length) { cur += ch + fmt[++i]; continue; }
    if (ch === ';' && !inQ && !inB) { out.push(cur); cur = ''; continue; }
    cur += ch;
  }
  out.push(cur);
  return out;
}

function sectionColor(fmt: string, v: number): string | undefined {
  const secs = splitSections(fmt);
  let sec = secs[0];
  if (v < 0 && secs.length > 1) sec = secs[1];
  else if (v === 0 && secs.length > 2) sec = secs[2];
  const m = /\[(red|blue|green|black|white|magenta|cyan|yellow)\]/i.exec(sec);
  return m ? COLORS[m[1].toLowerCase()] : undefined;
}

const INDIAN_RE = /#,##,##0(\.0+)?/;
// "?" places a digit like 0 but shows a space for a zero that does not count ("?.??" turns 3.1 into "3.1 ")
const QMARK_RE = /^[#0?,]*(\.[#0?]*)?%?$/;
function questionMarks(fmt: string, v: number): string {
  const pct = fmt.endsWith('%');
  const body = pct ? fmt.slice(0, -1) : fmt;
  const [ip, dp = ''] = body.split('.');
  const x = Math.abs(pct ? v * 100 : v);
  const fixed = x.toFixed(dp.length);
  let [iTxt, dTxt = ''] = fixed.split('.');
  const intDigits = ip.replace(/,/g, '');
  if (iTxt === '0' && !intDigits.includes('0')) iTxt = '';
  if (ip.includes(',')) iTxt = iTxt.replace(/\B(?=(\d{3})+(?!\d))/g, ',');
  const need = (intDigits.match(/[0?]/g) ?? []).length;
  if (iTxt.replace(/,/g, '').length < need) {
    const pad = intDigits.slice(0, need - iTxt.replace(/,/g, '').length);
    iTxt = pad.replace(/\?/g, ' ').replace(/#/g, '') + iTxt;
  }
  // decimals: from the right, a zero under ? is a space and a zero under # is dropped
  const d = dTxt.split('');
  for (let i = dp.length - 1; i >= 0 && d[i] === '0'; i--) { if (dp[i] === '0') break; d[i] = dp[i] === '?' ? ' ' : ''; }
  const dec = d.join('');
  return (v < 0 && x !== 0 ? '-' : '') + iTxt + (dp.length || body.includes('.') ? '.' + dec : '') + (pct ? '%' : '');
}
const OPTIONAL_DEC_RE = /^((?:"[^"]*")?)(#,##)?0\.(#+)((?:"[^"]*")?)$/;

function formatIndian(fmt: string, v: number): string {
  const m = INDIAN_RE.exec(fmt)!;
  const decimals = m[1] ? m[1].length - 1 : 0;
  const body = new Intl.NumberFormat('en-IN', { minimumFractionDigits: decimals, maximumFractionDigits: decimals }).format(Math.abs(v));
  const prefix = fmt.slice(0, m.index).replace(/"/g, '');
  const suffix = fmt.slice(m.index + m[0].length).replace(/"/g, '');
  return (v < 0 ? '-' : '') + prefix + body + suffix;
}

const cache = new Map<string, boolean>();
export function isDateFormat(fmt?: string): boolean {
  if (!fmt || fmt === 'General' || fmt === '@') return false;
  let r = cache.get(fmt);
  if (r === undefined) {
    try { r = !!SSF.is_date(fmt); } catch { r = false; }
    cache.set(fmt, r);
  }
  return r;
}

const padCache = new Map<string, string>();
/**
 * Dates always show two-digit days and months: "d-m-yyyy" reads as "dd-mm-yyyy",
 * "d-mmm-yy" as "dd-mmm-yy" (so 1-Feb-2025 shows as 01-Feb-2025). Quoted text,
 * [colours] and AM/PM are left alone.
 */
export function padDateFormat(fmt: string): string {
  let out = padCache.get(fmt);
  if (out !== undefined) return out;
  out = '';
  for (let i = 0; i < fmt.length;) {
    const ch = fmt[i];
    if (ch === '"') { const j = fmt.indexOf('"', i + 1); const end = j < 0 ? fmt.length : j + 1; out += fmt.slice(i, end); i = end; continue; }
    if (ch === '[') { const j = fmt.indexOf(']', i + 1); const end = j < 0 ? fmt.length : j + 1; out += fmt.slice(i, end); i = end; continue; }
    if (ch === '\\') { out += fmt.slice(i, i + 2); i += 2; continue; }
    if (/^(am\/pm|a\/p)/i.test(fmt.slice(i))) { const m = /^(am\/pm|a\/p)/i.exec(fmt.slice(i))![0]; out += m; i += m.length; continue; }
    if (/[dm]/i.test(ch)) {
      let j = i; while (j < fmt.length && fmt[j].toLowerCase() === ch.toLowerCase()) j++;
      out += j - i === 1 ? ch + ch : fmt.slice(i, j);
      i = j; continue;
    }
    out += ch; i++;
  }
  if (padCache.size > 500) padCache.clear();
  padCache.set(fmt, out);
  return out;
}

/**
 * `exact` keeps the format as written (the TEXT function); otherwise one-letter days and months
 * show with two digits, as the grid shows dates.
 */
export function formatValue(v: Value, fmt?: string, exact = false): Formatted {
  if (v === null) return { text: '' };
  if (isError(v)) return { text: v.code, color: '#dc2626' };
  if (typeof v === 'boolean') return { text: v ? 'TRUE' : 'FALSE' };
  if (typeof v === 'string') {
    if (fmt && fmt.includes('@') && fmt !== '@') {
      try { return { text: SSF.format(fmt, v) }; } catch { /* fallthrough */ }
    }
    return { text: v };
  }
  if (!isFinite(v)) return { text: '#NUM!', color: '#dc2626' };
  if (!fmt || fmt === 'General') return { text: generalNumber(v) };
  if (fmt === '@') return { text: numberToText(v) };
  // shown in lakhs or crores: the number is divided for display only
  const tag = fmt.charCodeAt(0) === 91 ? scaleTag(fmt) : null;
  if (tag) return formatValue(v / tag.divide, tag.rest, exact);
  try {
    if (INDIAN_RE.test(fmt) && !isDateFormat(fmt)) return { text: formatIndian(splitSections(fmt)[0], v) };
    if (isDateFormat(fmt) && (v < 0 || v > 2958465)) return { text: '#'.repeat(8) };
    if (!isDateFormat(fmt)) {
      const mine = formatNumberCode(fmt, v);
      if (mine !== undefined) return { text: mine, color: sectionColor(fmt, v) };
    }
    const opt = OPTIONAL_DEC_RE.exec(fmt);
    if (opt) {
      // optional decimals like #,##0.## (SSF doesn't support them)
      const body = new Intl.NumberFormat('en-US', { maximumFractionDigits: opt[3].length, useGrouping: !!opt[2] }).format(Math.abs(v));
      const pre = opt[1].replace(/"/g, ''), post = opt[4].replace(/"/g, '');
      return { text: (v < 0 ? '-' : '') + pre + body + post };
    }
    if (isDateFormat(fmt)) return { text: SSF.format(exact ? fmt : padDateFormat(fmt), v), color: sectionColor(fmt, v) };
    if (fmt.includes('?') && QMARK_RE.test(fmt)) return { text: questionMarks(fmt, v) };
    return { text: SSF.format(fmt, v), color: sectionColor(fmt, v) };
  } catch {
    return { text: generalNumber(v) };
  }
}

export function generalNumber(v: number): string {
  if (Number.isInteger(v) && Math.abs(v) < 1e11) return String(v);
  try { return SSF.format('General', v); } catch { return numberToText(v); }
}

/** Display string for a value with an optional format (convenience). */
export const fmt = (v: Value, f?: string) => formatValue(v, f).text;

/** Fixed number formats. Currency and Accounting are built per currency (see engine/currency). */
export const FORMAT_PRESETS: { label: string; code: string; example?: string }[] = [
  { label: 'General', code: 'General' },
  { label: 'Number', code: '#,##0.00' },
  { label: 'Integer', code: '#,##0' },
  { label: 'Short date', code: 'dd-mm-yyyy' },
  { label: 'ISO date', code: 'yyyy-mm-dd' },
  { label: 'Long date', code: 'dddd, mmmm d, yyyy' },
  { label: 'Month-Year', code: 'mmm yyyy' },
  { label: 'Time', code: 'h:mm:ss AM/PM' },
  { label: 'Date & time', code: 'dd-mm-yyyy hh:mm' },
  { label: 'Percentage', code: '0.00%' },
  { label: 'Percentage (0)', code: '0%' },
  { label: 'Fraction', code: '# ?/?' },
  { label: 'Scientific', code: '0.00E+00' },
  { label: 'Negative in red', code: '#,##0.00;[Red]-#,##0.00' },
  { label: 'Text', code: '@' },
];

/** Increase/decrease decimals of a format code. */
export function adjustDecimals(fmt: string | undefined, delta: number): string {
  let f = !fmt || fmt === 'General' ? '0' : fmt;
  if (isDateFormat(f)) return f;
  return splitSections(f).map(sec => {
    // find the last run of 0[.000]
    const re = /(0)(\.0+)?/g;
    let last: RegExpExecArray | null = null, x: RegExpExecArray | null;
    while ((x = re.exec(sec))) last = x;
    if (!last) return sec;
    const cur = last[2] ? last[2].length - 1 : 0;
    const next = Math.max(0, Math.min(10, cur + delta));
    const rep = '0' + (next > 0 ? '.' + '0'.repeat(next) : '');
    return sec.slice(0, last.index) + rep + sec.slice(last.index + last[0].length);
  }).join(';');
}

/** A plain-English name for any Excel number format code (e.g. Excel's accounting codes). */
export function describeFormat(code?: string): string {
  if (!code || code === 'General') return 'Automatic';
  const tagged = scaleTag(code.trim());
  if (tagged) return `${describeFormat(tagged.rest).replace(/ \(/, ' in ' + (tagged.divide === 1e5 ? 'lakhs' : 'crores') + ' (')}`;
  const c = code.trim();
  if (c === '@') return 'Text';
  const first = c.split(';')[0];
  const plain = first.replace(/"[^"]*"|\[[^\]]*\]|\\.|_.|\*./g, m => (m.startsWith('"') ? m.slice(1, -1) : m.startsWith('\\') ? m.slice(1) : ''));
  if (isDateFormat(c)) {
    const noTime = plain.replace(/AM\/PM/gi, '').replace(/h+:m+|m+:s+/gi, '');   // "mm" after h or before s means minutes
    const hasDate = /[dmy]/i.test(noTime), hasTime = /[hs]/i.test(plain);
    const pretty = plain.replace(/\s+/g, ' ').trim();
    return `${hasDate && hasTime ? 'Date & time' : hasTime ? 'Time' : 'Date'} (${pretty})`;
  }
  const dp = (/\.([0#?]+)/.exec(plain)?.[1].length) ?? 0;
  const dps = `${dp} decimal${dp === 1 ? '' : 's'}`;
  if (/%/.test(plain)) return `Percent (${dps})`;
  if (/E[+-]/i.test(plain)) return 'Scientific';
  if (/\?\/\?|#\s\?\//.test(plain)) return 'Fraction';
  const sym = /[₹$€£¥]|Rs\.?|INR|USD|EUR/.exec(first)?.[0] ?? /\[\$([^\]-]+)/.exec(first)?.[1];
  const accounting = /\*\s|_\(|_-/.test(first) && /;/.test(c);
  const lakh = /#,##,##0/.test(plain);
  const neg = /\[Red\]/i.test(c) ? ', negatives in red' : /\(/.test(c.split(';')[1] ?? '') ? ', negatives in ( )' : '';
  if (accounting) return `Accounting${sym ? ` ${sym}` : ''} (${dps})`;
  if (sym) return `Currency ${sym} (${dps}${lakh ? ', lakh grouping' : ''}${neg})`;
  if (/[#0]/.test(plain)) return `Number (${dps}${/,/.test(plain) ? `, ${lakh ? 'lakh' : 'thousands'} separator` : ''}${neg})`;
  return 'Custom';
}

export type DisplayUnit = 'auto' | 'none' | 'thousands' | 'millions' | 'billions' | 'trillions';

/**
 * Format numbers with human-friendly compact units like 3.4 Mln, 6.88 Bln, 100.5 K,
 * or full expanded format when displayUnits is 'none'. Preserves currency prefixes ($) and % suffixes.
 */
export function formatCompactNumber(
  val: number,
  displayUnits: DisplayUnit = 'auto',
  numberFormat?: string,
): string {
  if (!Number.isFinite(val)) return String(val);

  if (displayUnits === 'none') {
    return formatValue(val, numberFormat).text;
  }

  const abs = Math.abs(val);
  let scale = 1;
  let suffix = '';

  if (displayUnits === 'thousands') {
    scale = 1e3;
    suffix = ' K';
  } else if (displayUnits === 'millions') {
    scale = 1e6;
    suffix = ' Mln';
  } else if (displayUnits === 'billions') {
    scale = 1e9;
    suffix = ' Bln';
  } else if (displayUnits === 'trillions') {
    scale = 1e12;
    suffix = ' Trn';
  } else {
    // 'auto' scaling based on magnitude
    if (abs >= 1e12) {
      scale = 1e12;
      suffix = ' Trn';
    } else if (abs >= 1e9) {
      scale = 1e9;
      suffix = ' Bln';
    } else if (abs >= 1e6) {
      scale = 1e6;
      suffix = ' Mln';
    } else if (abs >= 1e3) {
      scale = 1e3;
      suffix = ' K';
    } else {
      scale = 1;
      suffix = '';
    }
  }

  if (scale === 1 && suffix === '') {
    // a card with no number format of its own shows a short number (39.11, not 39.1054421768),
    // so it fits on a phone-sized card; the full value stays in the tooltip
    if (displayUnits === 'auto' && (!numberFormat || /^general$/i.test(numberFormat)) && !Number.isInteger(val)) {
      return formatValue(abs >= 1 ? Math.round(val * 100) / 100 : Number(val.toPrecision(4)), numberFormat).text;
    }
    return formatValue(val, numberFormat).text;
  }

  const scaledVal = val / scale;
  const sample = formatValue(1, numberFormat).text;
  let prefix = '';
  let endSuffix = suffix;

  // Extract currency or non-numeric prefix
  const prefixMatch = sample.match(/^([^0-9\s.,-]+)/);
  if (prefixMatch) {
    prefix = prefixMatch[1];
  }

  // Extract suffix like %
  const sampleSuffixMatch = sample.match(/([^0-9\s.,]+)$/);
  if (sampleSuffixMatch) {
    const rawEnd = sampleSuffixMatch[1];
    if (rawEnd === '%') {
      endSuffix = suffix + '%';
    }
  }

  const scaledAbs = Math.abs(scaledVal);
  let decimals = 2;
  if (scaledAbs >= 100) {
    decimals = scaledAbs % 1 === 0 ? 0 : 2;
  } else if (scaledAbs >= 10) {
    decimals = 2;
  } else {
    decimals = 2;
  }

  const sign = scaledVal < 0 ? '-' : '';
  const numStr = Math.abs(scaledVal).toLocaleString('en-US', {
    minimumFractionDigits: 0,
    maximumFractionDigits: decimals,
  });

  return `${sign}${prefix}${numStr}${endSuffix}`;
}


/** A long label cut in the middle ("Northern Region – E…ast Zone"), so names that start the same still differ. */
export function shortLabel(s: string, max = 22): string {
  if (s.length <= max) return s;
  const tail = Math.max(4, Math.floor((max - 1) / 3));
  return s.slice(0, max - 1 - tail).trimEnd() + '…' + s.slice(s.length - tail).trimStart();
}
