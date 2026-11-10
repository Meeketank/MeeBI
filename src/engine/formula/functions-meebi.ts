// MeeBI's own functions: everyday jobs that Excel and Google Sheets make people build out of long
// nested formulas, or cannot do at all. Each one works on single values and on ranges (spilling
// where it returns one result per input), and each is listed in the function help.
//
//   Matching:    FUZZYLOOKUP, FUZZYMATCH, SIMILARITY, LEVENSHTEIN
//   Statistics:  MEDIANIFS, STDEVIFS, PERCENTILEIFS, COUNTUNIQUEIFS, ZSCORE, ISOUTLIER, OUTLIERS,
//                RUNNINGTOTAL, MOVINGAVG, PERCENTOFTOTAL, GROWTHSERIES, CORRELIFS
//   Text:        SPELLNUMBER, WORDCOUNT, INITIALS, EXTRACTNUMBER, EXTRACTNUMBERS, EXTRACTEMAIL, ISEMAIL, SLUG, NORMALIZETEXT
//   Dates:       QUARTER, MONTHSTART, WEEKSTART, AGE, DATEDIFF
//   Business:    BREAKEVEN, PAYBACK, VARIANCEPCT

import { CellError, isError, type Value } from '../types';
import { Matrix, scalar, err, type FnImpl, type Result, type EvalContext } from './evaluator';
import { toYMD, fromYMD } from './functions-extra';

interface Helpers {
  eager: (f: (args: Result[], ctx: EvalContext) => Result) => FnImpl;
  num: (v: Value) => number;
  txt: (v: Value) => string;
  asMatrix: (r: Result) => Matrix;
  isMissing: (v: Value | undefined) => boolean;
  makeCriterion: (crit: Value) => (v: Value) => boolean;
}

// ── text distance ─────────────────────────────────────────────────────────
export function levenshtein(a: string, b: string): number {
  if (a === b) return 0;
  if (!a.length) return b.length;
  if (!b.length) return a.length;
  let prev = Array.from({ length: b.length + 1 }, (_, i) => i);
  for (let i = 1; i <= a.length; i++) {
    const cur = [i];
    for (let j = 1; j <= b.length; j++) cur[j] = Math.min(prev[j] + 1, cur[j - 1] + 1, prev[j - 1] + (a[i - 1] === b[j - 1] ? 0 : 1));
    prev = cur;
  }
  return prev[b.length];
}

const norm = (s: string) => s.toLowerCase().normalize('NFKD').replace(/[̀-ͯ]/g, '').replace(/[^\p{L}\p{N}]+/gu, ' ').trim();

/** How alike two texts are, 0 to 1: edit distance, with word order and extra words forgiven. */
export function similarity(a: string, b: string): number {
  const x = norm(a), y = norm(b);
  if (!x && !y) return 1;
  if (!x || !y) return 0;
  if (x === y) return 1;
  const edit = 1 - levenshtein(x, y) / Math.max(x.length, y.length);
  const sorted = (s: string) => s.split(' ').sort().join(' ');
  const order = 1 - levenshtein(sorted(x), sorted(y)) / Math.max(x.length, y.length);
  // "IBM" in "IBM Corporation": one contains the other as whole words
  const wx = new Set(x.split(' ')), wy = new Set(y.split(' '));
  const common = [...wx].filter(w => wy.has(w)).length;
  const contain = common ? (common / Math.min(wx.size, wy.size)) * 0.9 : 0;
  return Math.round(Math.max(edit, order, contain) * 10000) / 10000;
}

// ── number to words ───────────────────────────────────────────────────────
const ONES = ['zero', 'one', 'two', 'three', 'four', 'five', 'six', 'seven', 'eight', 'nine', 'ten', 'eleven', 'twelve', 'thirteen', 'fourteen', 'fifteen', 'sixteen', 'seventeen', 'eighteen', 'nineteen'];
const TENS = ['', '', 'twenty', 'thirty', 'forty', 'fifty', 'sixty', 'seventy', 'eighty', 'ninety'];
function under1000(n: number): string {
  const h = Math.floor(n / 100), r = n % 100;
  const rest = r < 20 ? (r ? ONES[r] : '') : TENS[Math.floor(r / 10)] + (r % 10 ? '-' + ONES[r % 10] : '');
  return [h ? `${ONES[h]} hundred` : '', rest].filter(Boolean).join(' ');
}
/** Whole number in words. `indian` groups by lakh and crore. */
export function wordsOf(n: number, indian = false): string {
  if (n === 0) return 'zero';
  const parts: string[] = [];
  if (indian) {
    const crore = Math.floor(n / 1e7); n %= 1e7;
    const lakh = Math.floor(n / 1e5); n %= 1e5;
    const thousand = Math.floor(n / 1000); n %= 1000;
    if (crore) parts.push(`${wordsOf(crore, true)} crore`);
    if (lakh) parts.push(`${under1000(lakh)} lakh`);
    if (thousand) parts.push(`${under1000(thousand)} thousand`);
    if (n) parts.push(under1000(n));
    return parts.join(' ');
  }
  const scales = ['', ' thousand', ' million', ' billion', ' trillion', ' quadrillion'];
  let i = 0;
  while (n > 0 && i < scales.length) {
    const chunk = n % 1000;
    if (chunk) parts.unshift(under1000(chunk) + scales[i]);
    n = Math.floor(n / 1000); i++;
  }
  return parts.join(' ');
}
const CURRENCY_WORDS: Record<string, [string, string, string, string]> = {
  INR: ['rupee', 'rupees', 'paisa', 'paise'], USD: ['dollar', 'dollars', 'cent', 'cents'], EUR: ['euro', 'euros', 'cent', 'cents'],
  GBP: ['pound', 'pounds', 'penny', 'pence'], AED: ['dirham', 'dirhams', 'fils', 'fils'], JPY: ['yen', 'yen', '', ''],
};
export function spellNumber(v: number, currency?: string, indian?: boolean): string {
  const neg = v < 0; v = Math.abs(v);
  const cur = currency ? CURRENCY_WORDS[currency.toUpperCase()] : undefined;
  const useIndian = indian ?? currency?.toUpperCase() === 'INR';
  let whole = Math.floor(v), frac = Math.round((v - whole) * 100);
  if (frac === 100) { whole++; frac = 0; }
  let out: string;
  if (cur) {
    out = `${wordsOf(whole, useIndian)} ${whole === 1 ? cur[0] : cur[1]}`;
    if (frac && cur[2]) out += ` and ${wordsOf(frac)} ${frac === 1 ? cur[2] : cur[3]}`;
    out += ' only';
  } else {
    out = wordsOf(whole, useIndian);
    // rounded first, so 0.1+0.2 reads "point three" and not the float noise after it
    const decimals = String(Math.round(v * 1e10) / 1e10).split('.')[1];
    if (decimals) out += ' point ' + [...decimals].map(d => ONES[+d]).join(' ');
  }
  out = (neg ? 'minus ' : '') + out;
  return out.charAt(0).toUpperCase() + out.slice(1);
}

// ── helpers ───────────────────────────────────────────────────────────────
const numsOf = (m: Matrix): (number | null)[] => m.flat().map(v => (typeof v === 'number' ? v : null));
const shapeLike = (m: Matrix, vals: Value[]): Matrix => {
  // one result per input, in the input's shape
  if (m.h === 1) return new Matrix([vals]);
  if (m.w === 1) return Matrix.col(vals);
  const rows: Value[][] = [];
  for (let r = 0; r < m.h; r++) rows.push(vals.slice(r * m.w, (r + 1) * m.w));
  return new Matrix(rows);
};
const meanSd = (xs: number[]) => {
  const n = xs.length; const mean = xs.reduce((a, b) => a + b, 0) / n;
  const sd = n > 1 ? Math.sqrt(xs.reduce((a, b) => a + (b - mean) ** 2, 0) / (n - 1)) : 0;
  return { mean, sd };
};
const quantile = (sorted: number[], p: number) => {
  if (!sorted.length) return NaN;
  const i = (sorted.length - 1) * p, lo = Math.floor(i), hi = Math.ceil(i);
  return sorted[lo] + (sorted[hi] - sorted[lo]) * (i - lo);
};
const clean = (x: number) => (Number.isFinite(x) ? Math.round(x * 1e12) / 1e12 : x);

export function registerMeebi(def: (names: string | string[], impl: FnImpl) => void, h: Helpers) {
  const { eager, num, txt, asMatrix, isMissing, makeCriterion } = h;
  /** run, turning a thrown cell error into the result */
  const safe = (f: (args: Result[], ctx: EvalContext) => Result): FnImpl => eager((args, ctx) => {
    try { return f(args, ctx); } catch (e) { if (e instanceof CellError) return e; throw e; }
  });
  const opt = (a: Result | undefined): Value | undefined => (a === undefined ? undefined : scalar(a));
  const has = (a: Result | undefined) => a !== undefined && !isMissing(opt(a));
  /** each value of a (possibly array) argument mapped, keeping its shape */
  const each = (a: Result, f: (v: Value) => Value): Result => {
    if (!(a instanceof Matrix)) return isError(a) ? a : f(a);
    return new Matrix(a.rows.map(r => r.map(v => (isError(v) ? v : (() => { try { return f(v); } catch (e) { if (e instanceof CellError) return e; throw e; } })()))));
  };

  // ── matching ──
  def('LEVENSHTEIN', safe(args => {
    if (args.length !== 2) return err('#VALUE!', 'LEVENSHTEIN(text1, text2)');
    const b = txt(scalar(args[1]));
    return each(args[0], v => levenshtein(txt(v), b));
  }));
  def('SIMILARITY', safe(args => {
    if (args.length !== 2) return err('#VALUE!', 'SIMILARITY(text1, text2)');
    const b = txt(scalar(args[1]));
    return each(args[0], v => similarity(txt(v), b));
  }));
  /** best match in a list: its position, or -1 */
  const bestMatch = (needle: string, list: Value[], min: number) => {
    let best = -1, score = -1;
    const n = norm(needle);
    for (let i = 0; i < list.length; i++) {
      const v = list[i];
      if (v === null || v === '' || isError(v)) continue;
      const s = norm(String(v)) === n ? 1 : similarity(needle, String(v));
      if (s > score) { score = s; best = i; if (s === 1) break; }
    }
    return score >= min ? { i: best, score } : { i: -1, score };
  };
  def('FUZZYLOOKUP', safe(args => {
    if (args.length < 2 || args.length > 4) return err('#VALUE!', 'FUZZYLOOKUP(lookup_value, lookup_array, [return_array], [min_score])');
    const list = asMatrix(args[1]).flat();
    const ret = has(args[2]) ? asMatrix(args[2]) : asMatrix(args[1]);
    const min = has(args[3]) ? num(opt(args[3])!) : 0.6;
    const retFlat = ret.h === 1 || ret.w === 1 ? ret.flat() : null;
    return each(args[0], v => {
      const m = bestMatch(txt(v), list, min);
      if (m.i < 0) return err('#N/A', 'No close enough match');
      if (retFlat) return retFlat[m.i] ?? null;
      return ret.get(asMatrix(args[1]).w === 1 ? m.i : 0, asMatrix(args[1]).w === 1 ? 0 : m.i);
    });
  }));
  def('FUZZYMATCH', safe(args => {
    if (args.length < 2 || args.length > 3) return err('#VALUE!', 'FUZZYMATCH(lookup_value, lookup_array, [min_score])');
    const list = asMatrix(args[1]).flat();
    const min = has(args[2]) ? num(opt(args[2])!) : 0.6;
    return each(args[0], v => { const m = bestMatch(txt(v), list, min); return m.i < 0 ? err('#N/A', 'No close enough match') : m.i + 1; });
  }));

  // ── conditional statistics Excel lacks ──
  /** the values of the first range whose rows pass every (range, criterion) pair */
  const picked = (args: Result[], name: string): number[] => {
    if (args.length < 3 || (args.length - 1) % 2) throw err('#VALUE!', `${name}(range, criteria_range1, criteria1, …)`);
    const vals = asMatrix(args[0]).flat();
    const tests: { r: Value[]; f: (v: Value) => boolean }[] = [];
    for (let i = 1; i < args.length; i += 2) {
      const r = asMatrix(args[i]).flat();
      if (r.length !== vals.length) throw err('#VALUE!', 'Every criteria range must be the same size as the first range');
      tests.push({ r, f: makeCriterion(scalar(args[i + 1])) });
    }
    const out: number[] = [];
    for (let k = 0; k < vals.length; k++) {
      const v = vals[k];
      if (typeof v !== 'number') continue;
      if (tests.every(t => t.f(t.r[k]))) out.push(v);
    }
    return out;
  };
  def('MEDIANIFS', safe(args => {
    const xs = picked(args, 'MEDIANIFS').sort((a, b) => a - b);
    return xs.length ? clean(quantile(xs, 0.5)) : err('#DIV/0!', 'No values matched');
  }));
  def('STDEVIFS', safe(args => {
    const xs = picked(args, 'STDEVIFS');
    return xs.length > 1 ? clean(meanSd(xs).sd) : err('#DIV/0!', 'Fewer than two values matched');
  }));
  def('PERCENTILEIFS', safe(args => {
    if (args.length < 4) return err('#VALUE!', 'PERCENTILEIFS(range, k, criteria_range1, criteria1, …)');
    const k = num(scalar(args[1]));
    if (k < 0 || k > 1) return err('#NUM!', 'k must be between 0 and 1');
    const xs = picked([args[0], ...args.slice(2)], 'PERCENTILEIFS').sort((a, b) => a - b);
    return xs.length ? clean(quantile(xs, k)) : err('#DIV/0!', 'No values matched');
  }));
  def('COUNTUNIQUEIFS', safe(args => {
    if (args.length < 3 || (args.length - 1) % 2) return err('#VALUE!', 'COUNTUNIQUEIFS(range, criteria_range1, criteria1, …)');
    const vals = asMatrix(args[0]).flat();
    const tests: { r: Value[]; f: (v: Value) => boolean }[] = [];
    for (let i = 1; i < args.length; i += 2) tests.push({ r: asMatrix(args[i]).flat(), f: makeCriterion(scalar(args[i + 1])) });
    const seen = new Set<string>();
    vals.forEach((v, k) => { if (v !== null && v !== '' && !isError(v) && tests.every(t => t.f(t.r[k] ?? null))) seen.add(typeof v === 'string' ? 's' + v.toLowerCase() : 'n' + String(v)); });
    return seen.size;
  }));
  def('CORRELIFS', safe(args => {
    if (args.length < 4 || args.length % 2) return err('#VALUE!', 'CORRELIFS(range1, range2, criteria_range1, criteria1, …)');
    const a = asMatrix(args[0]).flat(), b = asMatrix(args[1]).flat();
    if (a.length !== b.length) return err('#N/A', 'The two ranges must be the same size');
    const tests: { r: Value[]; f: (v: Value) => boolean }[] = [];
    for (let i = 2; i < args.length; i += 2) tests.push({ r: asMatrix(args[i]).flat(), f: makeCriterion(scalar(args[i + 1])) });
    const xs: number[] = [], ys: number[] = [];
    a.forEach((x, k) => { const y = b[k]; if (typeof x === 'number' && typeof y === 'number' && tests.every(t => t.f(t.r[k] ?? null))) { xs.push(x); ys.push(y); } });
    if (xs.length < 2) return err('#DIV/0!', 'Fewer than two pairs matched');
    const mx = meanSd(xs).mean, my = meanSd(ys).mean;
    let sxy = 0, sxx = 0, syy = 0;
    for (let k = 0; k < xs.length; k++) { sxy += (xs[k] - mx) * (ys[k] - my); sxx += (xs[k] - mx) ** 2; syy += (ys[k] - my) ** 2; }
    return sxx && syy ? clean(sxy / Math.sqrt(sxx * syy)) : err('#DIV/0!');
  }));

  // ── outliers and standard scores ──
  def('ZSCORE', safe(args => {
    if (args.length !== 2) return err('#VALUE!', 'ZSCORE(value, range)');
    const xs = numsOf(asMatrix(args[1])).filter((x): x is number => x !== null);
    const { mean, sd } = meanSd(xs);
    if (!sd) return err('#DIV/0!', 'The range has no spread');
    return each(args[0], v => clean((num(v) - mean) / sd));
  }));
  /** fences: IQR (k = 1.5 by default) or z-score (k = 3) */
  const fences = (xs: number[], method: string, k?: number) => {
    if (method === 'z' || method === 'zscore') { const { mean, sd } = meanSd(xs); const kk = k ?? 3; return { lo: mean - kk * sd, hi: mean + kk * sd }; }
    const s = [...xs].sort((a, b) => a - b); const q1 = quantile(s, 0.25), q3 = quantile(s, 0.75), kk = k ?? 1.5;
    return { lo: q1 - kk * (q3 - q1), hi: q3 + kk * (q3 - q1) };
  };
  def('ISOUTLIER', safe(args => {
    if (args.length < 2 || args.length > 4) return err('#VALUE!', 'ISOUTLIER(value, range, ["iqr" or "z"], [k])');
    const xs = numsOf(asMatrix(args[1])).filter((x): x is number => x !== null);
    const f = fences(xs, has(args[2]) ? txt(opt(args[2])!).toLowerCase() : 'iqr', has(args[3]) ? num(opt(args[3])!) : undefined);
    return each(args[0], v => { const x = num(v); return x < f.lo || x > f.hi; });
  }));
  def('OUTLIERS', safe(args => {
    if (args.length < 1 || args.length > 3) return err('#VALUE!', 'OUTLIERS(range, ["iqr" or "z"], [k])');
    const m = asMatrix(args[0]);
    const xs = numsOf(m).filter((x): x is number => x !== null);
    const f = fences(xs, has(args[1]) ? txt(opt(args[1])!).toLowerCase() : 'iqr', has(args[2]) ? num(opt(args[2])!) : undefined);
    const out = m.flat().filter((v): v is number => typeof v === 'number' && (v < f.lo || v > f.hi));
    return out.length ? Matrix.col(out) : err('#CALC!', 'No outliers');
  }));

  // ── running calculations that spill ──
  def('RUNNINGTOTAL', safe(args => {
    if (args.length !== 1) return err('#VALUE!', 'RUNNINGTOTAL(range)');
    const m = asMatrix(args[0]); let t = 0;
    return shapeLike(m, m.flat().map(v => { if (isError(v)) return v; if (typeof v === 'number') t += v; return clean(t); }));
  }));
  def('MOVINGAVG', safe(args => {
    if (args.length < 2 || args.length > 3) return err('#VALUE!', 'MOVINGAVG(range, periods, [allow_partial])');
    const m = asMatrix(args[0]); const n = Math.trunc(num(scalar(args[1])));
    if (n < 1) return err('#NUM!', 'periods must be 1 or more');
    const partial = has(args[2]) && !!opt(args[2]);
    const xs = numsOf(m);
    return shapeLike(m, xs.map((_, i) => {
      const w = xs.slice(Math.max(0, i - n + 1), i + 1).filter((x): x is number => x !== null);
      if (i + 1 < n && !partial) return '';
      return w.length ? clean(w.reduce((a, b) => a + b, 0) / w.length) : '';
    }));
  }));
  def('PERCENTOFTOTAL', safe(args => {
    if (args.length !== 1) return err('#VALUE!', 'PERCENTOFTOTAL(range)');
    const m = asMatrix(args[0]); const xs = numsOf(m);
    const total = xs.reduce<number>((a, b) => a + (b ?? 0), 0);
    if (!total) return err('#DIV/0!', 'The total is zero');
    return shapeLike(m, xs.map(x => (x === null ? '' : clean(x / total))));
  }));
  def('GROWTHSERIES', safe(args => {
    if (args.length !== 1) return err('#VALUE!', 'GROWTHSERIES(range)');
    const m = asMatrix(args[0]); const xs = numsOf(m);
    return shapeLike(m, xs.map((x, i) => { const p = xs[i - 1]; return i === 0 || x === null || p === null || p === undefined ? '' : p === 0 ? err('#DIV/0!') : clean((x - p) / Math.abs(p)); }));
  }));

  // ── text ──
  def('SPELLNUMBER', safe(args => {
    if (args.length < 1 || args.length > 3) return err('#VALUE!', 'SPELLNUMBER(number, [currency], [indian_grouping])');
    const cur = has(args[1]) ? txt(opt(args[1])!) : undefined;
    const ind = has(args[2]) ? !!opt(args[2]) : undefined;
    return each(args[0], v => { const x = num(v); if (Math.abs(x) >= 1e18) return err('#NUM!', 'Too large to spell'); return spellNumber(x, cur || undefined, ind); });
  }));
  def('WORDCOUNT', safe(args => args.length !== 1 ? err('#VALUE!', 'WORDCOUNT(text)') : each(args[0], v => { const t = txt(v).trim(); return t ? t.split(/\s+/).length : 0; })));
  def('INITIALS', safe(args => args.length !== 1 ? err('#VALUE!', 'INITIALS(text)') : each(args[0], v => txt(v).split(/[\s.\-_]+/).filter(Boolean).map(w => w[0].toUpperCase()).join(''))));
  const NUM_RE = /-?\d[\d,]*(?:\.\d+)?|-?\.\d+/g;
  const toNum = (s: string) => Number(s.replace(/,/g, ''));
  def('EXTRACTNUMBER', safe(args => {
    if (args.length < 1 || args.length > 2) return err('#VALUE!', 'EXTRACTNUMBER(text, [which])');
    const which = has(args[1]) ? Math.trunc(num(opt(args[1])!)) : 1;
    return each(args[0], v => {
      if (typeof v === 'number') return v;
      const all = txt(v).match(NUM_RE) ?? [];
      const pick = which < 0 ? all[all.length + which] : all[which - 1];
      return pick === undefined ? err('#N/A', 'No number found') : toNum(pick);
    });
  }));
  def('EXTRACTNUMBERS', safe(args => {
    if (args.length !== 1) return err('#VALUE!', 'EXTRACTNUMBERS(text)');
    const all = (txt(scalar(args[0])).match(NUM_RE) ?? []).map(toNum);
    return all.length ? Matrix.row(all) : err('#N/A', 'No numbers found');
  }));
  const EMAIL_RE = /[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}/;
  def('EXTRACTEMAIL', safe(args => args.length !== 1 ? err('#VALUE!', 'EXTRACTEMAIL(text)') : each(args[0], v => txt(v).match(EMAIL_RE)?.[0] ?? err('#N/A', 'No email address found'))));
  def('ISEMAIL', safe(args => args.length !== 1 ? err('#VALUE!', 'ISEMAIL(text)') : each(args[0], v => new RegExp(`^${EMAIL_RE.source}$`).test(txt(v).trim()))));
  def('SLUG', safe(args => args.length !== 1 ? err('#VALUE!', 'SLUG(text)') : each(args[0], v => norm(txt(v)).replace(/\s+/g, '-'))));
  def('NORMALIZETEXT', safe(args => args.length !== 1 ? err('#VALUE!', 'NORMALIZETEXT(text)') : each(args[0], v => norm(txt(v)))));

  // ── dates ──
  def('QUARTER', safe(args => {
    if (args.length < 1 || args.length > 2) return err('#VALUE!', 'QUARTER(date, [fiscal_year_start_month])');
    const start = has(args[1]) ? Math.trunc(num(opt(args[1])!)) : 1;
    if (start < 1 || start > 12) return err('#NUM!', 'The fiscal year starts in month 1 to 12');
    return each(args[0], v => { const { m } = toYMD(num(v)); return Math.floor(((m - start + 12) % 12) / 3) + 1; });
  }));
  def('MONTHSTART', safe(args => {
    if (args.length < 1 || args.length > 2) return err('#VALUE!', 'MONTHSTART(date, [months])');
    const add = has(args[1]) ? Math.trunc(num(opt(args[1])!)) : 0;
    return each(args[0], v => { const { y, m } = toYMD(num(v)); const t = y * 12 + m - 1 + add; return fromYMD(Math.floor(t / 12), (t % 12 + 12) % 12 + 1, 1); });
  }));
  def('WEEKSTART', safe(args => {
    if (args.length < 1 || args.length > 2) return err('#VALUE!', 'WEEKSTART(date, [first_day: 1 Sunday … 7 Saturday, default 2 Monday])');
    const first = has(args[1]) ? Math.trunc(num(opt(args[1])!)) : 2;
    if (first < 1 || first > 7) return err('#NUM!', 'first_day is 1 (Sunday) to 7 (Saturday)');
    return each(args[0], v => { const s = Math.floor(num(v)); const dow = ((s - 1) % 7 + 7) % 7; /* 0 = Sunday */ return s - ((dow - (first - 1) + 7) % 7); });
  }));
  const fullYears = (from: number, to: number) => {
    const a = toYMD(from), b = toYMD(to);
    return b.y - a.y - (b.m < a.m || (b.m === a.m && b.d < a.d) ? 1 : 0);
  };
  def('AGE', safe((args, ctx) => {
    void ctx;
    if (args.length < 1 || args.length > 2) return err('#VALUE!', 'AGE(birth_date, [as_of_date])');
    const now = new Date();
    const asOf = has(args[1]) ? num(opt(args[1])!) : fromYMD(now.getFullYear(), now.getMonth() + 1, now.getDate());
    return each(args[0], v => { const b = num(v); return b > asOf ? err('#NUM!', 'The birth date is after the as-of date') : fullYears(b, asOf); });
  }));
  def('DATEDIFF', safe(args => {
    if (args.length !== 3) return err('#VALUE!', 'DATEDIFF(start_date, end_date, "days" | "weeks" | "months" | "quarters" | "years")');
    const unit = txt(scalar(args[2])).toLowerCase().replace(/s$/, '');
    const a = Math.floor(num(scalar(args[0]))), b = Math.floor(num(scalar(args[1])));
    const sign = b < a ? -1 : 1; const lo = Math.min(a, b), hi = Math.max(a, b);
    const months = () => { const x = toYMD(lo), y = toYMD(hi); return (y.y - x.y) * 12 + (y.m - x.m) - (y.d < x.d ? 1 : 0); };
    switch (unit) {
      case 'day': case 'd': return sign * (hi - lo);
      case 'week': case 'w': return sign * Math.floor((hi - lo) / 7);
      case 'month': case 'm': return sign * months();
      case 'quarter': case 'q': return sign * Math.floor(months() / 3);
      case 'year': case 'y': return sign * fullYears(lo, hi);
      default: return err('#VALUE!', 'The unit is days, weeks, months, quarters or years');
    }
  }));

  // ── business ──
  def('BREAKEVEN', safe(args => {
    if (args.length !== 3) return err('#VALUE!', 'BREAKEVEN(fixed_costs, price_per_unit, variable_cost_per_unit)');
    return lift3(args, (f, p, c) => { const margin = p - c; return margin <= 0 ? err('#NUM!', 'The price must be above the variable cost') : clean(f / margin); });
  }));
  def('PAYBACK', safe(args => {
    if (args.length !== 1) return err('#VALUE!', 'PAYBACK(cash_flows): first value is the investment (negative)');
    const xs = numsOf(asMatrix(args[0])).filter((x): x is number => x !== null);
    let cum = 0;
    for (let i = 0; i < xs.length; i++) {
      const before = cum; cum += xs[i];
      if (i > 0 && before < 0 && cum >= 0) return clean(i - 1 + -before / xs[i]);
    }
    return err('#NUM!', 'The cash flows never pay back');
  }));
  def('VARIANCEPCT', safe(args => {
    if (args.length !== 2) return err('#VALUE!', 'VARIANCEPCT(actual, budget)');
    return lift3([args[0], args[1], 0], (a, b) => (b === 0 ? err('#DIV/0!') : clean((a - b) / Math.abs(b))));
  }));

  function lift3(args: Result[], f: (...x: number[]) => Value): Result {
    const ms = args.map(a => (a instanceof Matrix ? a : null));
    const big = ms.find(m => m && (m.h > 1 || m.w > 1));
    if (!big) return f(...args.map(a => num(scalar(a))));
    const rows: Value[][] = [];
    for (let r = 0; r < big.h; r++) {
      const row: Value[] = [];
      for (let c = 0; c < big.w; c++) {
        try { row.push(f(...args.map(a => num(a instanceof Matrix ? (a.h === 1 && a.w === 1 ? a.get(0, 0) : a.get(r, c)) : a)))); }
        catch (e) { if (e instanceof CellError) row.push(e); else throw e; }
      }
      rows.push(row);
    }
    return new Matrix(rows);
  }
}

export const HELP_MEEBI: [string, string, string, string][] = [
  ['FUZZYLOOKUP', 'FUZZYLOOKUP(lookup_value, lookup_array, [return_array], [min_score])', 'MeeBI: looks up the closest match, forgiving typos, spacing, case and word order ("Acme Ltd" finds "ACME Limited"). min_score 0 to 1, default 0.6.', 'Lookup'],
  ['FUZZYMATCH', 'FUZZYMATCH(lookup_value, lookup_array, [min_score])', 'MeeBI: the position of the closest match in a list, forgiving typos.', 'Lookup'],
  ['SIMILARITY', 'SIMILARITY(text1, text2)', 'MeeBI: how alike two texts are, from 0 (nothing alike) to 1 (the same).', 'Text'],
  ['LEVENSHTEIN', 'LEVENSHTEIN(text1, text2)', 'MeeBI: the number of single-letter edits that turn one text into the other.', 'Text'],
  ['MEDIANIFS', 'MEDIANIFS(median_range, criteria_range1, criteria1, …)', 'MeeBI: the median of the values whose rows meet every condition.', 'Statistical'],
  ['STDEVIFS', 'STDEVIFS(range, criteria_range1, criteria1, …)', 'MeeBI: the sample standard deviation of the values whose rows meet every condition.', 'Statistical'],
  ['PERCENTILEIFS', 'PERCENTILEIFS(range, k, criteria_range1, criteria1, …)', 'MeeBI: the k-th percentile (0 to 1) of the values whose rows meet every condition.', 'Statistical'],
  ['COUNTUNIQUEIFS', 'COUNTUNIQUEIFS(range, criteria_range1, criteria1, …)', 'MeeBI: the number of different values whose rows meet every condition.', 'Statistical'],
  ['CORRELIFS', 'CORRELIFS(range1, range2, criteria_range1, criteria1, …)', 'MeeBI: the correlation of two columns over the rows that meet every condition.', 'Statistical'],
  ['ZSCORE', 'ZSCORE(value, range)', 'MeeBI: how many standard deviations a value is from the mean of the range.', 'Statistical'],
  ['ISOUTLIER', 'ISOUTLIER(value, range, ["iqr" or "z"], [k])', 'MeeBI: TRUE when a value lies outside the range\'s normal spread (1.5 × IQR by default, or 3 standard deviations with "z").', 'Statistical'],
  ['OUTLIERS', 'OUTLIERS(range, ["iqr" or "z"], [k])', 'MeeBI: lists the outliers of a range (spills).', 'Statistical'],
  ['RUNNINGTOTAL', 'RUNNINGTOTAL(range)', 'MeeBI: the cumulative total down a column (spills one result per row).', 'Math'],
  ['MOVINGAVG', 'MOVINGAVG(range, periods, [allow_partial])', 'MeeBI: the moving average over the last N values (spills).', 'Statistical'],
  ['PERCENTOFTOTAL', 'PERCENTOFTOTAL(range)', 'MeeBI: each value\'s share of the range total (spills).', 'Math'],
  ['GROWTHSERIES', 'GROWTHSERIES(range)', 'MeeBI: the change from each value to the next as a percentage, period over period (spills).', 'Financial'],
  ['SPELLNUMBER', 'SPELLNUMBER(number, [currency], [indian_grouping])', 'MeeBI: a number in words, for cheques and invoices. SPELLNUMBER(1250.5, "INR") gives "One thousand two hundred fifty rupees and fifty paise only"; INR groups by lakh and crore.', 'Text'],
  ['WORDCOUNT', 'WORDCOUNT(text)', 'MeeBI: the number of words in a text.', 'Text'],
  ['INITIALS', 'INITIALS(text)', 'MeeBI: the first letter of each word, in capitals ("Meeket Tank" gives "MT").', 'Text'],
  ['EXTRACTNUMBER', 'EXTRACTNUMBER(text, [which])', 'MeeBI: pulls a number out of text ("Qty: 1,250 units" gives 1250). which = 2 for the second, -1 for the last.', 'Text'],
  ['EXTRACTNUMBERS', 'EXTRACTNUMBERS(text)', 'MeeBI: every number in a text, spilled across.', 'Text'],
  ['EXTRACTEMAIL', 'EXTRACTEMAIL(text)', 'MeeBI: the first email address found in a text.', 'Text'],
  ['ISEMAIL', 'ISEMAIL(text)', 'MeeBI: TRUE when the text is a valid-looking email address.', 'Information'],
  ['SLUG', 'SLUG(text)', 'MeeBI: lower-case words joined by hyphens, accents removed ("Café Menu 2025" gives "cafe-menu-2025").', 'Text'],
  ['NORMALIZETEXT', 'NORMALIZETEXT(text)', 'MeeBI: lower case, accents and punctuation removed, single spaces: good for matching names.', 'Text'],
  ['QUARTER', 'QUARTER(date, [fiscal_year_start_month])', 'MeeBI: the quarter of a date, 1 to 4. With 4 as the start month, April to June is Q1 (Indian fiscal year).', 'Date & Time'],
  ['MONTHSTART', 'MONTHSTART(date, [months])', 'MeeBI: the first day of the month, optionally months ahead or back (the opposite of EOMONTH).', 'Date & Time'],
  ['WEEKSTART', 'WEEKSTART(date, [first_day])', 'MeeBI: the first day of the week a date is in (Monday by default; 1 for Sunday).', 'Date & Time'],
  ['AGE', 'AGE(birth_date, [as_of_date])', 'MeeBI: age in whole years, today or on a given date.', 'Date & Time'],
  ['DATEDIFF', 'DATEDIFF(start_date, end_date, unit)', 'MeeBI: whole days, weeks, months, quarters or years between two dates, negative when the end is earlier.', 'Date & Time'],
  ['BREAKEVEN', 'BREAKEVEN(fixed_costs, price_per_unit, variable_cost_per_unit)', 'MeeBI: the units to sell to cover the fixed costs.', 'Financial'],
  ['PAYBACK', 'PAYBACK(cash_flows)', 'MeeBI: the periods it takes for the cash flows to pay back the first (negative) investment, with part periods.', 'Financial'],
  ['VARIANCEPCT', 'VARIANCEPCT(actual, budget)', 'MeeBI: actual against budget as a percentage ((actual − budget) / |budget|).', 'Financial'],
];
