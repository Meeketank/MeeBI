// AI Excel & Data Fixer: cleans a messy table the way a careful person would, and says exactly what it
// changed. Works on any DataSet; nothing leaves the device.

import { cellText, numberOf, type Cell, type DataSet } from './tableData';
import { parseInput } from '../values';

export interface FixOptions {
  trim: boolean;               // stray spaces, tabs, non-breaking spaces, invisible characters
  blankRows: boolean;          // rows and columns with nothing in them
  placeholders: boolean;       // N/A, null, -, none, #N/A, #REF! … become empty
  numbers: boolean;            // "1,200", "₹ 45", "(30)" stored as text become numbers
  dates: boolean;              // dates written many ways become one (yyyy-mm-dd)
  dateOrder: 'dmy' | 'mdy';    // how to read 03/04/2026
  casing: boolean;             // NAMES, names and Names become Names in name-like columns; e-mails lower case
  spelling: boolean;           // "Mumbay" and "Mumbai" in one column become the commonest spelling
  duplicates: boolean;         // identical rows removed (the first stays); off by default, since two equal rows can both be real
  duplicateKey?: string[];     // columns that decide "identical" (all columns when empty)
  headers: boolean;            // headings trimmed, made unique and Capitalised
}

export const DEFAULT_FIX: FixOptions = { trim: true, blankRows: true, placeholders: true, numbers: true, dates: true, dateOrder: 'dmy', casing: true, spelling: true, duplicates: false, headers: true };

export interface FixChange { row: number; column: string; before: string; after: string; why: string }
export interface FixResult {
  data: DataSet;
  changes: FixChange[];
  /** how many of each kind of fix, for the summary */
  counts: Record<string, number>;
  removedRows: { row: number; why: string; cells: string[] }[];
  removedColumns: string[];
  /** things that may need fixing but were left for a person to decide (similar labels, values that are not numbers, duplicate rows) */
  suggestions: FixChange[];
  /** changes made beyond those listed in `changes` (the list is capped to keep the page fast) */
  unlisted: number;
}

const PLACEHOLDER = /^(?:n\/?a|na|null|nil|none|nan|undefined|unknown|not available|missing|\?+|-+|\u2013+|\u2014+|#n\/a|#ref!|#value!|#div\/0!|#name\?|#null!|#num!)$/i;
const MONTHS = ['jan', 'feb', 'mar', 'apr', 'may', 'jun', 'jul', 'aug', 'sep', 'oct', 'nov', 'dec'];
const pad = (n: number) => String(n).padStart(2, '0');

/** A date written many ways as yyyy-mm-dd; null when `t` is not a date. */
export function isoDate(t: string, order: 'dmy' | 'mdy' = 'dmy', pastOnly = false): string | null {
  const s = t.trim();
  let m = /^(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})$/.exec(s);
  // a real day of that month: 31/02 and 29/02 in a common year are not dates
  const ok = (y: number, mo: number, d: number) => (mo >= 1 && mo <= 12 && d >= 1 && d <= new Date(Date.UTC(y, mo, 0)).getUTCDate() ? `${y}-${pad(mo)}-${pad(d)}` : null);
  // two-digit years as Excel reads them (00–29 → 2000s, 30–99 → 1900s); a birth date is never in the future
  const yy = (n: number) => { const now = new Date().getFullYear(); let y = n < 30 ? 2000 + n : 1900 + n; if (pastOnly && y > now) y -= 100; return y; };
  if (m) return ok(+m[1], +m[2], +m[3]);
  m = /^(\d{1,2})[-/.](\d{1,2})[-/.](\d{2}|\d{4})$/.exec(s);
  if (m) {
    let a = +m[1], b = +m[2];
    const y = m[3].length === 2 ? yy(+m[3]) : +m[3];
    if (a > 12) return ok(y, b, a);        // 25/12/2026 can only be day first
    if (b > 12) return ok(y, a, b);        // 12/25/2026 can only be month first
    return order === 'dmy' ? ok(y, b, a) : ok(y, a, b);
  }
  m = /^(\d{1,2})(?:st|nd|rd|th)?[\s-]+([a-z]{3,9})\.?,?[\s-]+(\d{2}|\d{4})$/i.exec(s);
  if (m) { const mo = MONTHS.indexOf(m[2].slice(0, 3).toLowerCase()) + 1; return mo ? ok(m[3].length === 2 ? yy(+m[3]) : +m[3], mo, +m[1]) : null; }
  m = /^([a-z]{3,9})\.?\s+(\d{1,2})(?:st|nd|rd|th)?,?\s+(\d{4})$/i.exec(s);
  if (m) { const mo = MONTHS.indexOf(m[1].slice(0, 3).toLowerCase()) + 1; return mo ? ok(+m[3], mo, +m[2]) : null; }
  return null;
}

const titleCase = (s: string) => s.toLowerCase().replace(/(^|[\s\-'(/.])([a-zÀ-ɏ])/g, (_, p, c) => p + c.toUpperCase()).replace(/\b(Mc|Mac)([a-z])/g, (_, a, b) => a + b.toUpperCase());

/** b is a with two neighbouring letters swapped ("Pnue" / "Pune"). */
function swapped(a: string, b: string): boolean {
  if (a.length !== b.length) return false;
  const d: number[] = [];
  for (let i = 0; i < a.length; i++) if (a[i] !== b[i]) d.push(i);
  return d.length === 2 && d[1] === d[0] + 1 && a[d[0]] === b[d[1]] && a[d[1]] === b[d[0]];
}

const KEYS = ['qwertyuiop', 'asdfghjkl', 'zxcvbnm'];
const keyAt = (c: string) => { for (let r = 0; r < 3; r++) { const i = KEYS[r].indexOf(c); if (i >= 0) return [r, i]; } return null; };
/** Two letters a typist mixes up: both vowels (y counts), or keys next to each other. */
function nearLetters(x: string, y: string): boolean {
  if (/[aeiouy]/.test(x) && /[aeiouy]/.test(y)) return true;
  const p = keyAt(x), q = keyAt(y);
  return !!p && !!q && Math.abs(p[0] - q[0]) <= 1 && Math.abs(p[1] - q[1] + (p[0] - q[0]) * 0.5) <= 1;
}

/** b is a with one typing slip: two neighbours swapped, one near letter for another, or (in longer words) one letter more or less. */
function typingSlip(a: string, b: string): boolean {
  if (swapped(a, b)) return true;
  if (a.length === b.length) {
    const d: number[] = [];
    for (let i = 0; i < a.length; i++) if (a[i] !== b[i]) d.push(i);
    return d.length === 1 && nearLetters(a[d[0]], b[d[0]]);
  }
  if (Math.abs(a.length - b.length) === 1 && Math.min(a.length, b.length) >= 6) {
    const [s, l] = a.length < b.length ? [a, b] : [b, a];
    for (let i = 0; i < l.length; i++) if (l.slice(0, i) + l.slice(i + 1) === s) return true;
  }
  return false;
}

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

/** A heading that says it holds dates, by its own words (Created On, Start Date), not letters inside them (Region, Total). */
const dateHeadingOf = (h: string) => /\b(?:date|dates|dob|birth|birthday|day|on|time|deadline|due|from|to|start|end|joined|issued|dated)\b/i.test(h.replace(/([a-z])([A-Z])/g, '$1 $2').replace(/[_-]/g, ' '));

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
  const suggestions: FixChange[] = [];
  let unlisted = 0;
  const note = (ri: number, ci: number, before: unknown, after: Cell, why: string, key: string) => {
    bump(key);
    if (changes.length < 100_000) changes.push({ row: src[ri], column: headers[ci], before: cellText(before), after: cellText(after), why });
    else unlisted++;
  };
  const suggest = (ri: number, ci: number, before: unknown, after: string, why: string) => { if (suggestions.length < 5000) suggestions.push({ row: src[ri], column: headers[ci], before: cellText(before), after, why }); };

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
      // a column of numbers is judged on all its filled cells, real numbers included, so one odd text
      // value does not keep the rest of the column as text
      const textNum = (t: string) => { if (/^0\d/.test(t.trim())) return null; const v = parseInput(t, o.dateOrder, '', { codes: true }); return typeof v.value === 'number' && !(v.format && /[dmy]/i.test(v.format)) ? v.value : null; };
      const filled = rows.filter(r => r[ci] !== null && r[ci] !== undefined && cellText(r[ci]).trim() !== '').length;
      const numeric = rows.filter(r => typeof r[ci] === 'number').length;
      const nums = texts.filter(t => textNum(t) !== null);
      if (numeric + nums.length >= filled * 0.8 && nums.length && !/\b(id|code|zip|pin|roll|phone|mobile)\b/i.test(h)) {
        rows.forEach((r, ri) => {
          const v = r[ci];
          if (typeof v !== 'string') return;
          const n = textNum(v);
          if (n !== null && Number.isFinite(n)) { r[ci] = n; note(ri, ci, v, n, 'number stored as text', 'numbers'); }
          else if (v.trim()) suggest(ri, ci, v, '', 'not a number in a column of numbers: it is left out of sums until it is corrected');
        });
      }
    }
    if (o.dates) {
      const ds = texts.map(t => isoDate(t, o.dateOrder) ?? (/^\d{1,4}[-/.]\d{1,2}[-/.]\d{2,4}$/.test(t.trim()) && dateHeadingOf(h) ? 'bad' : null));
      // the heading's own words (Created On, Start Date), not letters inside them (Region, Total, Customer)
      const dateHeading = dateHeadingOf(h);
      if (ds.filter(Boolean).length >= texts.length * 0.8 && texts.length >= 1 && dateHeading || ds.filter(Boolean).length === texts.length && texts.length >= 3) {
        const birth = /\b(?:dob|birth|born)\b/i.test(h.replace(/[_-]/g, ' '));
        rows.forEach((r, ri) => {
          const v = r[ci];
          if (typeof v !== 'string') return;
          const d = isoDate(v, o.dateOrder, birth);
          if (d && d !== v) { r[ci] = d; note(ri, ci, v, d, 'date written differently from the rest', 'dates'); }
          else if (!d && /^\d{1,4}[-/.]\d{1,2}[-/.]\d{2,4}$/.test(v.trim())) suggest(ri, ci, v, '', 'not a real date (no such day in that month)');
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
          // capitals kept when nothing else in the column writes the same word another way (NASDAQ, UNICEF):
          // they are changed only to match a spelling the column already uses (MUMBAI beside Mumbai)
          if (v === v.toUpperCase() && kind === 'category' && !styled.some(t => t !== v && t.toLowerCase() === v.toLowerCase())) return;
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
          if ((editDistance(v.toLowerCase(), big.toLowerCase(), cap) <= cap || swapped(v.toLowerCase(), big.toLowerCase())) && v.toLowerCase() !== big.toLowerCase() && !/\d/.test(v + big)) { canon.set(v, big); break; }
        }
      }
      if (!canon.size) return;
      // changed only when the two differ the way typing slips do (doubled letters, swapped neighbours,
      // spaces, accents, a vowel for a vowel, a key next to the right one); any other different letter
      // (Iran / Iraq, Mali / Bali) can be two real names, so it is offered for a person to decide
      const safe = (a: string, b: string) => { const sk = (x: string) => x.toLowerCase().normalize('NFD').replace(/[\u0300-\u036f]/g, '').replace(/[^a-z]/g, '').replace(/(.)\1+/g, '$1'); return sk(a) === sk(b) || typingSlip(sk(a), sk(b)); };
      rows.forEach((r, ri) => {
        const v = r[ci];
        if (typeof v !== 'string' || !canon.has(v)) return;
        const to = canon.get(v)!;
        if (safe(v, to)) { r[ci] = to; note(ri, ci, v, to, 'spelled differently from the common spelling', 'spelling'); }
        else suggest(ri, ci, v, to, `may be a misspelling of ${to}, or a different ${h}: left as it is`);
      });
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
  {
    // exact copies, letter case included (codes such as AbC1 and ABC1 are different)
    const idx = o.duplicateKey?.length ? o.duplicateKey.map(k => headers.findIndex(h => h.toLowerCase() === k.toLowerCase())).filter(i => i >= 0) : headers.map((_, i) => i);
    const seen = new Map<string, number>();
    const keep: Cell[][] = [], keepSrc: number[] = [];
    rows.forEach((r, i) => {
      const k = idx.map(c => cellText(r[c])).join('\u0001');
      const first = seen.get(k);
      if (first !== undefined && o.duplicates) { removedRows.push({ row: src[i], why: 'duplicate of an earlier row', cells: r.map(cellText) }); bump('duplicates'); return; }
      if (first !== undefined) { bump('duplicates found'); if (suggestions.length < 5000) suggestions.push({ row: src[i], column: '', before: r.map(cellText).join(' | '), after: '', why: `the same as row ${first}: turn on "Remove duplicate rows" if it is a mistake` }); }
      else seen.set(k, src[i]);
      keep.push(r); keepSrc.push(src[i]);
    });
    rows = keep; src = keepSrc;
  }
  if (unlisted) counts['changes not listed'] = unlisted;
  return { data: { name: input.name, headers, rows }, changes, counts, removedRows, removedColumns, suggestions, unlisted };
}

const LABELS: Record<string, string> = { spaces: 'cells with stray spaces or hidden characters tidied', placeholders: 'placeholders like N/A or "-" emptied', errors: 'error values (#N/A, #REF!…) emptied', numbers: 'numbers stored as text converted', dates: 'dates written one way', casing: 'names and labels given consistent capitals', phones: 'phone numbers cleaned', spelling: 'misspelt labels matched to the common spelling', 'blank rows': 'empty rows removed', 'blank columns': 'empty columns removed', duplicates: 'duplicate rows removed', 'duplicates found': 'rows that are exact copies of another (kept: turn on duplicate removal if they are mistakes)', 'changes not listed': 'more changes made than the list shows', headings: 'headings tidied' };
export function describeFix(r: FixResult): string[] {
  return Object.entries(r.counts).map(([k, n]) => `${n} ${LABELS[k] ?? k}`);
}
