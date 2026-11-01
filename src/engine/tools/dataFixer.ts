// AI Excel & Data Fixer: cleans a messy table the way a careful person would, and says exactly what it
// changed. Works on any DataSet; nothing leaves the device.

import { cellText, numberOf, type Cell, type DataSet } from './tableData';

export interface FixOptions {
  trim: boolean;               // stray spaces, tabs, non-breaking spaces, invisible characters
  blankRows: boolean;          // rows and columns with nothing in them
  placeholders: boolean;       // N/A, null, -, none, #N/A, #REF! … become empty
  numbers: boolean;            // "1,200", "₹ 45", "(30)" stored as text become numbers
  dates: boolean;              // dates written many ways become one (yyyy-mm-dd)
  dateOrder: 'dmy' | 'mdy';    // how to read 03/04/2026
  casing: boolean;             // NAMES, names and Names become Names in name-like columns; e-mails lower case
  spelling: boolean;           // "Mumbay" and "Mumbai" in one column become the commonest spelling
  duplicates: boolean;         // identical rows removed (the first stays)
  duplicateKey?: string[];     // columns that decide "identical" (all columns when empty)
  headers: boolean;            // headings trimmed, made unique and Capitalised
}

export const DEFAULT_FIX: FixOptions = { trim: true, blankRows: true, placeholders: true, numbers: true, dates: true, dateOrder: 'dmy', casing: true, spelling: true, duplicates: true, headers: true };

export interface FixChange { row: number; column: string; before: string; after: string; why: string }
export interface FixResult {
  data: DataSet;
  changes: FixChange[];
  /** how many of each kind of fix, for the summary */
  counts: Record<string, number>;
  removedRows: { row: number; why: string; cells: string[] }[];
  removedColumns: string[];
}

const PLACEHOLDER = /^(?:n\/?a|na|null|nil|none|nan|undefined|unknown|not available|missing|\?+|-+|\u2013+|\u2014+|#n\/a|#ref!|#value!|#div\/0!|#name\?|#null!|#num!)$/i;
const MONTHS = ['jan', 'feb', 'mar', 'apr', 'may', 'jun', 'jul', 'aug', 'sep', 'oct', 'nov', 'dec'];
const pad = (n: number) => String(n).padStart(2, '0');

/** A date written many ways as yyyy-mm-dd; null when `t` is not a date. */
export function isoDate(t: string, order: 'dmy' | 'mdy' = 'dmy'): string | null {
  const s = t.trim();
  let m = /^(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})$/.exec(s);
  const ok = (y: number, mo: number, d: number) => (mo >= 1 && mo <= 12 && d >= 1 && d <= 31 ? `${y}-${pad(mo)}-${pad(d)}` : null);
  if (m) return ok(+m[1], +m[2], +m[3]);
  m = /^(\d{1,2})[-/.](\d{1,2})[-/.](\d{2}|\d{4})$/.exec(s);
  if (m) {
    let a = +m[1], b = +m[2];
    const y = m[3].length === 2 ? 2000 + +m[3] : +m[3];
    if (a > 12) return ok(y, b, a);        // 25/12/2026 can only be day first
    if (b > 12) return ok(y, a, b);        // 12/25/2026 can only be month first
    return order === 'dmy' ? ok(y, b, a) : ok(y, a, b);
  }
  m = /^(\d{1,2})(?:st|nd|rd|th)?[\s-]+([a-z]{3,9})\.?,?[\s-]+(\d{2}|\d{4})$/i.exec(s);
  if (m) { const mo = MONTHS.indexOf(m[2].slice(0, 3).toLowerCase()) + 1; return mo ? ok(m[3].length === 2 ? 2000 + +m[3] : +m[3], mo, +m[1]) : null; }
  m = /^([a-z]{3,9})\.?\s+(\d{1,2})(?:st|nd|rd|th)?,?\s+(\d{4})$/i.exec(s);
  if (m) { const mo = MONTHS.indexOf(m[1].slice(0, 3).toLowerCase()) + 1; return mo ? ok(+m[3], mo, +m[2]) : null; }
  return null;
}

const titleCase = (s: string) => s.toLowerCase().replace(/(^|[\s\-'(/.])([a-zÀ-ɏ])/g, (_, p, c) => p + c.toUpperCase()).replace(/\b(Mc|Mac)([a-z])/g, (_, a, b) => a + b.toUpperCase());

function editDistance(a: string, b: string, cap: number): number {
  if (Math.abs(a.length - b.length) > cap) return cap + 1;
  const dp = Array.from({ length: a.length + 1 }, (_, i) => [i, ...new Array(b.length).fill(0)]);
  for (let j = 1; j <= b.length; j++) dp[0][j] = j;
  for (let i = 1; i <= a.length; i++) for (let j = 1; j <= b.length; j++) dp[i][j] = Math.min(dp[i - 1][j] + 1, dp[i][j - 1] + 1, dp[i - 1][j - 1] + (a[i - 1] === b[j - 1] ? 0 : 1));
  return dp[a.length][b.length];
}

type Kind = 'name' | 'email' | 'phone' | 'category' | 'other';
function columnKind(header: string, values: string[]): Kind {
  const h = header.toLowerCase();
  if (/e-?mail/.test(h) || (values.length && values.filter(v => /^\S+@\S+\.\S+$/.test(v)).length / values.length > 0.8)) return 'email';
  if (/phone|mobile|contact\s*no|tel/.test(h)) return 'phone';
  if (/\bname\b|student|candidate|employee|customer|client|city|state|country|branch|department|dept|region|programme|program|stream|venue|status|category|designation|role/.test(h)) return /\bname\b|student|candidate|employee|customer|client/.test(h) ? 'name' : 'category';
  const uniq = new Set(values.map(v => v.toLowerCase()));
  if (values.length >= 8 && uniq.size <= Math.max(3, values.length * 0.3) && values.every(v => v.length < 40 && numberOf(v) === null)) return 'category';
  return 'other';
}

export function fixData(input: DataSet, o: FixOptions = DEFAULT_FIX): FixResult {
  const counts: Record<string, number> = {};
  const bump = (k: string) => { counts[k] = (counts[k] ?? 0) + 1; };
  const changes: FixChange[] = [];
  const removedRows: FixResult['removedRows'] = [];
  const removedColumns: string[] = [];
  let headers = input.headers.slice();
  let rows: Cell[][] = input.rows.map(r => r.slice());
  // source row numbers (sheet rows: header = 1)
  let src = rows.map((_, i) => i + 2);
  const note = (ri: number, ci: number, before: unknown, after: Cell, why: string, key: string) => {
    bump(key);
    if (changes.length < 5000) changes.push({ row: src[ri], column: headers[ci], before: cellText(before), after: cellText(after), why });
  };

  if (o.headers) {
    const seen = new Map<string, number>();
    headers = headers.map((h, i) => {
      let t = h.replace(/[ ​-‍﻿]/g, ' ').replace(/\s+/g, ' ').trim() || `Column ${i + 1}`;
      if (t === t.toUpperCase() && /[A-Z]{3,}/.test(t) && t.length > 3) t = titleCase(t);
      const k = t.toLowerCase();
      const n = seen.get(k) ?? 0; seen.set(k, n + 1);
      if (n) t = `${t}_${n + 1}`;
      if (t !== h) { bump('headings'); }
      return t;
    });
  }

  // 1. trim and strip invisible characters
  if (o.trim) {
    rows.forEach((r, ri) => r.forEach((v, ci) => {
      if (typeof v !== 'string') return;
      const t = v.replace(/[   ]/g, ' ').replace(/[​-‍﻿­]/g, '').replace(/[\t\r\n]+/g, ' ').replace(/ {2,}/g, ' ').trim();
      if (t !== v) { r[ci] = t; note(ri, ci, v, t, 'extra spaces or hidden characters', 'spaces'); }
    }));
  }
  // 2. placeholders and error values
  if (o.placeholders) {
    rows.forEach((r, ri) => r.forEach((v, ci) => {
      if (typeof v === 'string' && PLACEHOLDER.test(v.trim())) { r[ci] = null; note(ri, ci, v, null, /^#/.test(v) ? 'spreadsheet error value' : 'placeholder text for "nothing"', /^#/.test(v) ? 'errors' : 'placeholders'); }
    }));
  }
  // 3. numbers and dates stored as text
  const colTexts = (ci: number) => rows.map(r => r[ci]).filter((v): v is string => typeof v === 'string' && v.trim() !== '');
  headers.forEach((h, ci) => {
    const texts = colTexts(ci);
    if (!texts.length) return;
    const kind = columnKind(h, texts);
    if (o.numbers && kind !== 'phone') {
      const nums = texts.filter(t => numberOf(t) !== null || /^\(\s*[\d,.]+\s*\)$/.test(t));
      if (nums.length >= texts.length * 0.8 && !/\b(id|code|zip|pin|roll|phone|mobile)\b/i.test(h)) {
        rows.forEach((r, ri) => {
          const v = r[ci];
          if (typeof v !== 'string') return;
          let n = numberOf(v);
          if (n === null) { const p = /^\(\s*([\d,.]+)\s*\)$/.exec(v.trim()); if (p) n = -(numberOf(p[1]) ?? NaN); }
          if (n !== null && Number.isFinite(n) && !/^0\d/.test(v.trim())) { r[ci] = n; note(ri, ci, v, n, 'number stored as text', 'numbers'); }
        });
      }
    }
    if (o.dates) {
      const ds = texts.map(t => isoDate(t, o.dateOrder));
      if (ds.filter(Boolean).length >= texts.length * 0.8 && texts.length >= 1 && /date|dob|birth|day|on$|time|deadline|due|from|to|start|end|joined|issued/i.test(h) || ds.filter(Boolean).length === texts.length && texts.length >= 3) {
        rows.forEach((r, ri) => {
          const v = r[ci];
          if (typeof v !== 'string') return;
          const d = isoDate(v, o.dateOrder);
          if (d && d !== v) { r[ci] = d; note(ri, ci, v, d, 'date written differently from the rest', 'dates'); }
        });
      }
    }
  });
  // 4. casing and clean formats
  if (o.casing) {
    headers.forEach((h, ci) => {
      const texts = colTexts(ci);
      const kind = columnKind(h, texts);
      if (kind === 'email') rows.forEach((r, ri) => { const v = r[ci]; if (typeof v === 'string' && v !== v.toLowerCase()) { r[ci] = v.toLowerCase(); note(ri, ci, v, r[ci], 'e-mail addresses are lower case', 'casing'); } });
      else if (kind === 'phone') rows.forEach((r, ri) => {
        const v = r[ci];
        const digits = typeof v === 'string' ? v.replace(/[^\d+]/g, '') : typeof v === 'number' ? String(v) : '';
        if (digits && typeof v === 'string' && digits.length >= 10 && digits !== v) { r[ci] = digits; note(ri, ci, v, digits, 'phone number without spaces or dashes', 'phones'); }
      });
      else if (kind === 'name' || kind === 'category') {
        // only fix a column that mixes styles; a column already in Title Case is left alone
        const styled = texts.filter(t => /[a-z]/i.test(t));
        const upper = styled.filter(t => t === t.toUpperCase() && t.length > 1).length, lower = styled.filter(t => t === t.toLowerCase()).length;
        if (upper + lower === 0) return;
        rows.forEach((r, ri) => {
          const v = r[ci];
          if (typeof v !== 'string' || !/[a-z]/i.test(v)) return;
          if (v === v.toUpperCase() && v.length <= 4 && kind === 'category') return;   // an acronym such as IT, AI, HR
          if (v === v.toUpperCase() || v === v.toLowerCase()) { const t = titleCase(v); if (t !== v) { r[ci] = t; note(ri, ci, v, t, 'consistent capital letters', 'casing'); } }
        });
      }
    });
  }
  // 5. one spelling for the same thing
  if (o.spelling) {
    headers.forEach((h, ci) => {
      const texts = colTexts(ci);
      if (columnKind(h, texts) !== 'category' && columnKind(h, texts) !== 'name') return;
      if (columnKind(h, texts) === 'name') return;   // people's names are never "corrected"
      const freq = new Map<string, number>();
      texts.forEach(t => freq.set(t, (freq.get(t) ?? 0) + 1));
      const vals = [...freq.keys()].sort((a, b) => freq.get(b)! - freq.get(a)!);
      if (vals.length > 200) return;
      const canon = new Map<string, string>();
      for (const v of vals) {
        if (v.length < 4) continue;
        for (const big of vals) {
          if (big === v || (freq.get(big)! < freq.get(v)!) || canon.has(big) || big.length < 4) continue;
          if (freq.get(big)! === freq.get(v)! && big > v) continue;
          const cap = v.length > 8 ? 2 : 1;
          if (editDistance(v.toLowerCase(), big.toLowerCase(), cap) <= cap && v.toLowerCase() !== big.toLowerCase() && !/\d/.test(v + big)) { canon.set(v, big); break; }
        }
      }
      if (!canon.size) return;
      rows.forEach((r, ri) => { const v = r[ci]; if (typeof v === 'string' && canon.has(v)) { r[ci] = canon.get(v)!; note(ri, ci, v, r[ci], 'spelled differently from the common spelling', 'spelling'); } });
    });
  }
  // 6. blank rows and columns
  if (o.blankRows) {
    const keep: Cell[][] = [], keepSrc: number[] = [];
    rows.forEach((r, i) => { if (r.every(c => cellText(c) === '')) { removedRows.push({ row: src[i], why: 'empty row', cells: [] }); bump('blank rows'); } else { keep.push(r); keepSrc.push(src[i]); } });
    rows = keep; src = keepSrc;
    const emptyCols = headers.map((_, ci) => rows.length > 0 && rows.every(r => cellText(r[ci]) === ''));
    if (emptyCols.some(Boolean)) {
      headers.forEach((h, i) => { if (emptyCols[i]) { removedColumns.push(h); bump('blank columns'); } });
      headers = headers.filter((_, i) => !emptyCols[i]);
      rows = rows.map(r => r.filter((_, i) => !emptyCols[i]));
    }
  }
  // 7. duplicates
  if (o.duplicates) {
    const idx = o.duplicateKey?.length ? o.duplicateKey.map(k => headers.findIndex(h => h.toLowerCase() === k.toLowerCase())).filter(i => i >= 0) : headers.map((_, i) => i);
    const seen = new Set<string>();
    const keep: Cell[][] = [], keepSrc: number[] = [];
    rows.forEach((r, i) => {
      const k = idx.map(c => cellText(r[c]).toLowerCase()).join('\u0001');
      if (seen.has(k)) { removedRows.push({ row: src[i], why: 'duplicate of an earlier row', cells: r.map(cellText) }); bump('duplicates'); } else { seen.add(k); keep.push(r); keepSrc.push(src[i]); }
    });
    rows = keep; src = keepSrc;
  }
  return { data: { name: input.name, headers, rows }, changes, counts, removedRows, removedColumns };
}

const LABELS: Record<string, string> = { spaces: 'cells with stray spaces or hidden characters tidied', placeholders: 'placeholders like N/A or "-" emptied', errors: 'error values (#N/A, #REF!…) emptied', numbers: 'numbers stored as text converted', dates: 'dates written one way', casing: 'names and labels given consistent capitals', phones: 'phone numbers cleaned', spelling: 'misspelt labels matched to the common spelling', 'blank rows': 'empty rows removed', 'blank columns': 'empty columns removed', duplicates: 'duplicate rows removed', headings: 'headings tidied' };
export function describeFix(r: FixResult): string[] {
  return Object.entries(r.counts).map(([k, n]) => `${n} ${LABELS[k] ?? k}`);
}
