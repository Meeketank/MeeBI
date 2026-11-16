// The rest of Excel's function list, and own versions of functions whose
// formula.js fallback gave results that differ from Excel:
//
//   new:   GROUPBY, PIVOTBY, PERCENTOF, REGEXTEST/EXTRACT/REPLACE, TRIMRANGE,
//          FORECAST.ETS (+ CONFINT, SEASONALITY, STAT), ODDF/ODDL bond prices
//          and yields, BAHTTEXT, ASC/DBCS/JIS, the byte (…B) text functions,
//          EUROCONVERT, FILTERXML, GETPIVOTDATA, PHONETIC, and clear messages
//          for the functions that need Excel's own services (CUBE*, RTD, …).
//   fixed: the D-functions (DSUM…), WORKDAY/NETWORKDAYS (+ .INTL), T.DIST,
//          LOOKUP, ACCRINT, DISC, the TBILL functions, CONVERT (temperatures,
//          squared and cubed units), ROMAN's concise forms, SERIESSUM,
//          MODE.MULT, ISO.CEILING, upper-case hex results and complex numbers
//          rounded to 15 digits like Excel.

import { CellError, isError, type Value } from '../types';
import { Matrix, Lambda, isLambda, invokeLambda, scalar, err, cleanFloat, lift, refToRange, type FnImpl, type Result, type EvalContext, type FunctionRegistry } from './evaluator';
import { compareValues, serialToParts } from '../values';
import { slowPatternReason } from '../../security/regexSafety';
import { addMonths, lastOfMonth, dayCount, yearFrac, couponDates } from './functions-extra';
import { markUnavailable } from './unavailable';

interface Helpers {
  eager: (f: (args: Result[], ctx: EvalContext) => Result) => FnImpl;
  num: (v: Value) => number;
  txt: (v: Value) => string;
  bool: (v: Value) => boolean;
  asMatrix: (r: Result) => Matrix;
  isMissing: (v: Value | undefined) => boolean;
  registry: () => FunctionRegistry;
  /** the formula.js version of a function, used where we only fix its output */
  fallback: (name: string) => FnImpl | undefined;
  makeCriterion: (crit: Value) => (v: Value) => boolean;
}

// ── maths helpers ─────────────────────────────────────────────────────────

/** log Γ(x) (Lanczos). */
export function lgamma(x: number): number {
  const g = [676.5203681218851, -1259.1392167224028, 771.32342877765313, -176.61502916214059, 12.507343278686905, -0.13857109526572012, 9.9843695780195716e-6, 1.5056327351493116e-7];
  if (x < 0.5) return Math.log(Math.PI / Math.abs(Math.sin(Math.PI * x))) - lgamma(1 - x);
  x -= 1;
  let a = 0.99999999999980993;
  const t = x + 7.5;
  for (let i = 0; i < 8; i++) a += g[i] / (x + i + 1);
  return 0.5 * Math.log(2 * Math.PI) + (x + 0.5) * Math.log(t) - t + Math.log(a);
}

function betacf(x: number, a: number, b: number): number {
  const EPS = 1e-15, FPMIN = 1e-300;
  const qab = a + b, qap = a + 1, qam = a - 1;
  let c = 1, d = 1 - (qab * x) / qap;
  if (Math.abs(d) < FPMIN) d = FPMIN;
  d = 1 / d;
  let h = d;
  for (let m = 1; m <= 1000; m++) {
    const m2 = 2 * m;
    let aa = (m * (b - m) * x) / ((qam + m2) * (a + m2));
    d = 1 + aa * d; if (Math.abs(d) < FPMIN) d = FPMIN;
    c = 1 + aa / c; if (Math.abs(c) < FPMIN) c = FPMIN;
    d = 1 / d; h *= d * c;
    aa = (-(a + m) * (qab + m) * x) / ((a + m2) * (qap + m2));
    d = 1 + aa * d; if (Math.abs(d) < FPMIN) d = FPMIN;
    c = 1 + aa / c; if (Math.abs(c) < FPMIN) c = FPMIN;
    d = 1 / d;
    const del = d * c;
    h *= del;
    if (Math.abs(del - 1) < EPS) break;
  }
  return h;
}

/** Regularised incomplete beta I_x(a, b). */
export function ibeta(x: number, a: number, b: number): number {
  if (x <= 0) return 0;
  if (x >= 1) return 1;
  const bt = Math.exp(lgamma(a + b) - lgamma(a) - lgamma(b) + a * Math.log(x) + b * Math.log(1 - x));
  return x < (a + 1) / (a + b + 2) ? (bt * betacf(x, a, b)) / a : 1 - (bt * betacf(1 - x, b, a)) / b;
}

function tCdf(x: number, df: number): number {
  const p = 0.5 * ibeta(df / (df + x * x), df / 2, 0.5);
  return x > 0 ? 1 - p : p;
}
function tPdf(x: number, df: number): number {
  return Math.exp(lgamma((df + 1) / 2) - lgamma(df / 2) - 0.5 * Math.log(df * Math.PI) - ((df + 1) / 2) * Math.log(1 + (x * x) / df));
}

/** Inverse of the standard normal CDF (Acklam, refined by one Halley step). */
function normInv(p: number): number {
  const a = [-3.969683028665376e1, 2.209460984245205e2, -2.759285104469687e2, 1.38357751867269e2, -3.066479806614716e1, 2.506628277459239];
  const b = [-5.447609879822406e1, 1.615858368580409e2, -1.556989798598866e2, 6.680131188771972e1, -1.328068155288572e1];
  const c = [-7.784894002430293e-3, -3.223964580411365e-1, -2.400758277161838, -2.549732539343734, 4.374664141464968, 2.938163982698783];
  const d = [7.784695709041462e-3, 3.224671290700398e-1, 2.445134137142996, 3.754408661907416];
  const lo = 0.02425, hi = 1 - lo;
  let x: number;
  if (p < lo) { const q = Math.sqrt(-2 * Math.log(p)); x = (((((c[0] * q + c[1]) * q + c[2]) * q + c[3]) * q + c[4]) * q + c[5]) / ((((d[0] * q + d[1]) * q + d[2]) * q + d[3]) * q + 1); }
  else if (p <= hi) { const q = p - 0.5, r = q * q; x = ((((((a[0] * r + a[1]) * r + a[2]) * r + a[3]) * r + a[4]) * r + a[5]) * q) / (((((b[0] * r + b[1]) * r + b[2]) * r + b[3]) * r + b[4]) * r + 1); }
  else { const q = Math.sqrt(-2 * Math.log(1 - p)); x = -(((((c[0] * q + c[1]) * q + c[2]) * q + c[3]) * q + c[4]) * q + c[5]) / ((((d[0] * q + d[1]) * q + d[2]) * q + d[3]) * q + 1); }
  return x;
}

// ── dates ─────────────────────────────────────────────────────────────────

/** Weekend days (0 = Sunday … 6 = Saturday) for WORKDAY.INTL / NETWORKDAYS.INTL. */
function weekendSet(w: Value | undefined, isMissing: (v: Value | undefined) => boolean): Set<number> {
  if (isMissing(w)) return new Set([0, 6]);
  if (typeof w === 'string') {
    if (!/^[01]{7}$/.test(w) || w === '1111111') throw new CellError('#VALUE!', 'Weekend text must be 7 digits of 0 and 1, Monday first');
    const s = new Set<number>();
    for (let i = 0; i < 7; i++) if (w[i] === '1') s.add((i + 1) % 7);
    return s;
  }
  const n = typeof w === 'number' ? w : NaN;
  const pairs: Record<number, number[]> = { 1: [6, 0], 2: [0, 1], 3: [1, 2], 4: [2, 3], 5: [3, 4], 6: [4, 5], 7: [5, 6] };
  if (pairs[n]) return new Set(pairs[n]);
  if (n >= 11 && n <= 17) return new Set([n - 11]);
  throw new CellError('#NUM!', 'Weekend must be 1 to 7, 11 to 17, or 7 digits like "0000011"');
}
const weekday = (s: number) => ((Math.floor(s) % 7) + 6) % 7; // serial 1 (01-01-1900) was a Sunday

// ── complex numbers: Excel shows 15 significant digits ────────────────────
function tidyComplex(s: string): string {
  const m = /^([+-]?[\d.]+(?:e[+-]?\d+)?)?(?:([+-])([\d.]+(?:e[+-]?\d+)?)?([ij]))?$/i.exec(s);
  if (!m || (!m[1] && !m[4])) return s;
  const fmt = (x: number) => String(parseFloat(x.toPrecision(15)));
  const re = m[1] ? parseFloat(m[1]) : 0;
  const im = m[4] ? (m[2] === '-' ? -1 : 1) * (m[3] ? parseFloat(m[3]) : 1) : 0;
  const suffix = m[4] ?? 'i';
  const r = parseFloat(re.toPrecision(15)), i = parseFloat(im.toPrecision(15));
  if (i === 0) return fmt(r);
  const imTxt = Math.abs(i) === 1 ? '' : fmt(Math.abs(i));
  if (r === 0) return `${i < 0 ? '-' : ''}${imTxt}${suffix}`;
  return `${fmt(r)}${i < 0 ? '-' : '+'}${imTxt}${suffix}`;
}

// ── tiny XML reader for FILTERXML ─────────────────────────────────────────
interface XNode { name: string; attrs: Record<string, string>; children: XNode[]; text: string; parent?: XNode }
function parseXml(src: string): XNode {
  const root: XNode = { name: '#document', attrs: {}, children: [], text: '' };
  let cur = root, i = 0;
  const unescape = (t: string) => t.replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&apos;/g, "'").replace(/&#(\d+);/g, (_, d) => String.fromCodePoint(+d)).replace(/&#x([0-9a-f]+);/gi, (_, h) => String.fromCodePoint(parseInt(h, 16))).replace(/&amp;/g, '&');
  while (i < src.length) {
    if (src.startsWith('<!--', i)) { const e = src.indexOf('-->', i); if (e < 0) throw new Error('xml'); i = e + 3; continue; }
    if (src.startsWith('<![CDATA[', i)) { const e = src.indexOf(']]>', i); if (e < 0) throw new Error('xml'); cur.text += src.slice(i + 9, e); i = e + 3; continue; }
    if (src.startsWith('<?', i) || src.startsWith('<!', i)) { const e = src.indexOf('>', i); if (e < 0) throw new Error('xml'); i = e + 1; continue; }
    if (src[i] === '<') {
      const e = src.indexOf('>', i); if (e < 0) throw new Error('xml');
      const tag = src.slice(i + 1, e);
      i = e + 1;
      if (tag.startsWith('/')) { if (!cur.parent || cur.name !== tag.slice(1).trim()) throw new Error('xml'); cur = cur.parent; continue; }
      const self = tag.endsWith('/');
      const body = self ? tag.slice(0, -1) : tag;
      const nm = /^\s*([^\s/>]+)/.exec(body); if (!nm) throw new Error('xml');
      const node: XNode = { name: nm[1], attrs: {}, children: [], text: '', parent: cur };
      for (const a of body.slice(nm[0].length).matchAll(/([^\s=]+)\s*=\s*("([^"]*)"|'([^']*)')/g)) node.attrs[a[1]] = unescape(a[3] ?? a[4] ?? '');
      cur.children.push(node);
      if (!self) cur = node;
      continue;
    }
    const e = src.indexOf('<', i);
    const t = src.slice(i, e < 0 ? src.length : e);
    cur.text += unescape(t);
    i = e < 0 ? src.length : e;
  }
  if (cur !== root) throw new Error('xml');
  return root;
}
const textOf = (n: XNode): string => n.text + n.children.map(textOf).join('');
function xpath(root: XNode, path: string): string[] {
  type Item = XNode | string;
  let set: Item[] = [root];
  const steps = path.trim().replace(/\/\//g, '/\u0000/').split('/').filter((s, k) => s !== '' || k > 0);
  let deep = false;
  for (const raw of steps) {
    if (raw === '') continue;
    if (raw === '\u0000') { deep = true; continue; }
    const m = /^([^[]+)((?:\[[^\]]+\])*)$/.exec(raw.trim());
    if (!m) throw new Error('xpath');
    const test = m[1].trim(), preds = [...m[2].matchAll(/\[([^\]]+)\]/g)].map(p => p[1].trim());
    const next: Item[] = [];
    const descend = (n: XNode, out: XNode[]) => { for (const c of n.children) { out.push(c); descend(c, out); } };
    for (const it of set) {
      if (typeof it === 'string') continue;
      const pool: XNode[] = deep ? (() => { const o: XNode[] = []; descend(it, o); return o; })() : it.children;
      if (test.startsWith('@')) { const a = test.slice(1); for (const n of deep ? [it, ...pool] : [it]) if (a === '*') next.push(...Object.values(n.attrs)); else if (a in n.attrs) next.push(n.attrs[a]); continue; }
      if (test === 'text()') { for (const n of deep ? [it, ...pool] : [it]) if (n.text.trim()) next.push(n.text); continue; }
      if (test === '.') { next.push(it); continue; }
      if (test === '..') { if (it.parent) next.push(it.parent); continue; }
      let found = pool.filter(n => test === '*' || n.name === test);
      for (const p of preds) {
        if (/^\d+$/.test(p)) { found = found.filter((n, k) => (deep ? k : n.parent!.children.filter(c => test === '*' || c.name === test).indexOf(n)) === +p - 1); continue; }
        if (p === 'last()') { found = found.slice(-1); continue; }
        const am = /^@([\w:-]+)(?:\s*=\s*(?:"([^"]*)"|'([^']*)'))?$/.exec(p);
        if (am) { found = found.filter(n => (am[2] ?? am[3]) === undefined ? am[1] in n.attrs : n.attrs[am[1]] === (am[2] ?? am[3])); continue; }
        const cm = /^([\w:-]+)\s*=\s*(?:"([^"]*)"|'([^']*)')$/.exec(p);
        if (cm) { found = found.filter(n => n.children.some(c => c.name === cm[1] && textOf(c) === (cm[2] ?? cm[3]))); continue; }
        throw new Error('xpath');
      }
      next.push(...found);
    }
    set = next;
    deep = false;
  }
  return set.map(it => (typeof it === 'string' ? it : textOf(it)));
}

// ── Thai baht text ────────────────────────────────────────────────────────
function bahtText(n: number): string {
  const D = ['', 'หนึ่ง', 'สอง', 'สาม', 'สี่', 'ห้า', 'หก', 'เจ็ด', 'แปด', 'เก้า'];
  const P = ['', 'สิบ', 'ร้อย', 'พัน', 'หมื่น', 'แสน'];
  const group = (v: number, more: boolean): string => {
    // v < 1 000 000; `more` = a higher group was written (so a lone 1 reads เอ็ด)
    let out = '';
    const s = String(v);
    for (let k = 0; k < s.length; k++) {
      const d = +s[k], pos = s.length - 1 - k;
      if (d === 0) continue;
      if (pos === 1 && d === 1) out += 'สิบ';
      else if (pos === 1 && d === 2) out += 'ยี่สิบ';
      else if (pos === 0 && d === 1 && (s.length > 1 || more)) out += 'เอ็ด';
      else out += D[d] + P[pos];
    }
    return out;
  };
  const words = (v: number): string => {
    if (v >= 1e6) { const hi = Math.floor(v / 1e6), lo = v % 1e6; return words(hi) + 'ล้าน' + (lo ? group(lo, true) : ''); }
    return group(v, false);
  };
  const neg = n < 0;
  const cents = Math.round(Math.abs(n) * 100);
  const baht = Math.floor(cents / 100), satang = cents % 100;
  let out = '';
  if (baht) out += words(baht) + 'บาท';
  if (satang) out += words(satang) + 'สตางค์';
  else out += (baht ? '' : 'ศูนย์บาท') + 'ถ้วน';
  return (neg ? 'ลบ' : '') + out;
}

// ── full width / half width (ASC, DBCS, JIS) ──────────────────────────────
const HALF_KANA = 'ｦｧｨｩｪｫｬｭｮｯｰｱｲｳｴｵｶｷｸｹｺｻｼｽｾｿﾀﾁﾂﾃﾄﾅﾆﾇﾈﾉﾊﾋﾌﾍﾎﾏﾐﾑﾒﾓﾔﾕﾖﾗﾘﾙﾚﾛﾜﾝ｡｢｣､･';
const FULL_KANA = 'ヲァィゥェォャュョッーアイウエオカキクケコサシスセソタチツテトナニヌネノハヒフヘホマミムメモヤユヨラリルレロワン。「」、・';
function toHalfWidth(s: string): string {
  let out = '';
  for (const ch of s.normalize('NFD')) {
    const c = ch.codePointAt(0)!;
    if (c >= 0xff01 && c <= 0xff5e) out += String.fromCharCode(c - 0xfee0);
    else if (c === 0x3000) out += ' ';
    else if (c === 0x3099) out += 'ﾞ';
    else if (c === 0x309a) out += 'ﾟ';
    else { const k = FULL_KANA.indexOf(ch); out += k >= 0 ? HALF_KANA[k] : ch; }
  }
  return out;
}
function toFullWidth(s: string): string {
  let out = '';
  for (const ch of s) {
    const c = ch.codePointAt(0)!;
    if (c >= 0x21 && c <= 0x7e) out += String.fromCharCode(c + 0xfee0);
    else if (c === 0x20) out += '　';
    else if (ch === 'ﾞ') out += '゙';
    else if (ch === 'ﾟ') out += '゚';
    else { const k = HALF_KANA.indexOf(ch); out += k >= 0 ? FULL_KANA[k] : ch; }
  }
  return out.normalize('NFC');
}

// ── Roman numerals with Excel's concise forms (0 classic … 4 simplified) ──
function roman(n: number, form: number): string {
  const ch = ['M', 'D', 'C', 'L', 'X', 'V', 'I'], val = [1000, 500, 100, 50, 10, 5, 1];
  let out = '', v = n;
  for (let i = 0; i <= 3; i++) {
    let idx = 2 * i;
    const digit = Math.floor(v / val[idx]);
    if (digit % 5 === 4) {
      const idx2 = digit === 4 ? idx - 1 : idx - 2;
      let steps = 0;
      while (steps < form && idx < 6) {
        steps++;
        if (val[idx2] - val[idx + 1] <= v) idx++;
        else steps = form;
      }
      out += ch[idx] + ch[idx2];
      v = v + val[idx] - val[idx2];
    } else {
      if (digit > 4) out += ch[idx - 1];
      out += ch[idx].repeat(digit % 5);
      v %= val[idx];
    }
  }
  return out;
}

// ── fixed euro conversion rates (EUROCONVERT) ─────────────────────────────
const EURO: Record<string, [number, number]> = {
  EUR: [1, 2], BEF: [40.3399, 0], LUF: [40.3399, 0], DEM: [1.95583, 2], ESP: [166.386, 0], FRF: [6.55957, 2], IEP: [0.787564, 2],
  ITL: [1936.27, 0], NLG: [2.20371, 2], ATS: [13.7603, 2], PTE: [200.482, 2], FIM: [5.94573, 2], GRD: [340.75, 0], SIT: [239.64, 2],
  CYP: [0.585274, 2], MTL: [0.4293, 2], SKK: [30.126, 2], EEK: [15.6466, 2], LVL: [0.702804, 2], LTL: [3.4528, 2], HRK: [7.5345, 2],
};

// ── Holt-Winters additive smoothing (FORECAST.ETS family) ────────────────
/**
 * Dates a whole number of months apart (same day of the month, or all month ends): the
 * position of any date in those steps from the first one. Null when the timeline is not like that.
 */
function monthPosition(times: number[]): ((t: number) => number) | null {
  if (times.length < 2 || times[0] < 1) return null;
  const dim = (y: number, m: number) => new Date(Date.UTC(y, m, 0)).getUTCDate();
  const parts = times.map(t => serialToParts(Math.floor(t)));
  const ends = parts.every(p => p.d === dim(p.y, p.m));
  if (!ends && !parts.every(p => p.d === parts[0].d)) return null;
  const month = (t: number) => {
    const p = serialToParts(Math.floor(t));
    return p.y * 12 + p.m - 1 + (p.d - (ends ? dim(p.y, p.m) : parts[0].d)) / 31;
  };
  let step = Infinity;
  for (let i = 1; i < times.length; i++) step = Math.min(step, month(times[i]) - month(times[i - 1]));
  if (!(step >= 1) || Math.abs(step - Math.round(step)) > 1e-9) return null;
  const m0 = month(times[0]);
  for (const t of times) { const k = (month(t) - m0) / step; if (Math.abs(k - Math.round(k)) > 1e-9) return null; }
  return t => (month(t) - m0) / step;
}

interface EtsFit { alpha: number; beta: number; gamma: number; m: number; level: number; trend: number; season: number[]; resid: number[]; sse: number; fitted: number[] }
function etsRun(y: number[], m: number, alpha: number, beta: number, gamma: number): EtsFit {
  const n = y.length;
  let level: number, trend: number;
  const season: number[] = new Array(Math.max(m, 1)).fill(0);
  if (m > 1 && n >= 2 * m) {
    const avg1 = y.slice(0, m).reduce((a, b) => a + b, 0) / m;
    const avg2 = y.slice(m, 2 * m).reduce((a, b) => a + b, 0) / m;
    trend = (avg2 - avg1) / m;
    for (let i = 0; i < m; i++) season[i] = y[i] - (avg1 + (i - (m - 1) / 2) * trend);
    level = avg1 - ((m - 1) / 2) * trend - trend; // level just before the first point
  } else {
    level = y[0]; trend = n > 1 ? y[1] - y[0] : 0;
    level -= trend;
  }
  const resid: number[] = [], fitted: number[] = [];
  let sse = 0;
  for (let t = 0; t < n; t++) {
    const s = m > 1 ? season[t % m] : 0;
    const f = level + trend + s;
    fitted.push(f);
    const e = y[t] - f;
    resid.push(e); sse += e * e;
    const prevLevel = level;
    level = alpha * (y[t] - s) + (1 - alpha) * (level + trend);
    trend = beta * (level - prevLevel) + (1 - beta) * trend;
    if (m > 1) season[t % m] = gamma * (y[t] - level) + (1 - gamma) * s;
  }
  return { alpha, beta, gamma, m, level, trend, season, resid, sse, fitted };
}
function etsFit(y: number[], m: number): EtsFit {
  let best: EtsFit | null = null;
  const grid = [0.01, 0.05, 0.1, 0.2, 0.3, 0.5, 0.7, 0.9, 0.99];
  const gGrid = m > 1 ? grid : [0];
  for (const a of grid) for (const b of [0.001, 0.01, 0.05, 0.1, 0.2, 0.4]) for (const g of gGrid) {
    const f = etsRun(y, m, a, b, g);
    if (!best || f.sse < best.sse) best = f;
  }
  // refine around the best point
  let step = 0.05;
  for (let round = 0; round < 4; round++, step /= 2) {
    for (const [da, db, dg] of [[1, 0, 0], [-1, 0, 0], [0, 1, 0], [0, -1, 0], [0, 0, 1], [0, 0, -1]]) {
      const a = Math.min(0.999, Math.max(0.001, best!.alpha + da * step));
      const b = Math.min(0.999, Math.max(0.0001, best!.beta + db * step));
      const g = m > 1 ? Math.min(0.999, Math.max(0.001, best!.gamma + dg * step)) : 0;
      const f = etsRun(y, m, a, b, g);
      if (f.sse < best!.sse) best = f;
    }
  }
  return best!;
}
/** Season length by autocorrelation of the detrended series (0 = none). */
function detectSeason(y: number[]): number {
  const n = y.length;
  if (n < 6) return 0;
  const d: number[] = [];
  for (let i = 1; i < n; i++) d.push(y[i] - y[i - 1]);
  const mean = d.reduce((a, b) => a + b, 0) / d.length;
  const den = d.reduce((a, b) => a + (b - mean) ** 2, 0);
  if (den === 0) return 0;
  let best = 0, bestR = 0.3;
  for (let lag = 2; lag <= Math.min(Math.floor((n - 1) / 2), 8760); lag++) {
    let num = 0;
    for (let i = lag; i < d.length; i++) num += (d[i] - mean) * (d[i - lag] - mean);
    const r = num / den;
    if (r > bestR + 0.02) { bestR = r; best = lag; }
  }
  return best;
}

export function registerMore(def: (names: string | string[], impl: FnImpl) => void, h: Helpers) {
  const { eager, num, txt, bool, asMatrix, isMissing, makeCriterion } = h;
  const opt = (v: Result | undefined, d: number) => (v === undefined || isMissing(scalar(v)) ? d : num(scalar(v)));
  const optBool = (v: Result | undefined, d: boolean) => (v === undefined || isMissing(scalar(v)) ? d : bool(scalar(v)));
  const call = (fn: Lambda, ...args: Result[]) => invokeLambda(fn, args, h.registry());
  const needLambda = (x: Result): Lambda => { if (!isLambda(x)) throw new CellError('#VALUE!', 'Expected a function, like SUM or LAMBDA(x, …)'); return x; };
  const sfn = (min: number, max: number, f: (...v: Value[]) => Value): FnImpl => eager(args => {
    if (args.length < min || args.length > max) return err('#VALUE!', 'Wrong number of arguments');
    return lift(args, (...vals) => { try { return f(...vals); } catch (e) { if (e instanceof CellError) return e; throw e; } });
  });
  /** wrap a formula.js function and fix its result */
  const patch = (name: string, fix: (r: Result) => Result) => {
    const base = h.fallback(name);
    if (base) def(name, (nodes, ev, ctx) => { const r = base(nodes, ev, ctx); return r instanceof Matrix ? new Matrix(r.rows.map(row => row.map(v => scalar(fix(v))))) : fix(r); });
  };
  const allNums = (r: Result): number[] => { const out: number[] = []; for (const v of asMatrix(r).values()) { if (isError(v)) throw v; if (typeof v === 'number') out.push(v); } return out; };

  // ── results that only needed tidying ──
  for (const f of ['BIN2HEX', 'OCT2HEX', 'DEC2HEX']) patch(f, r => (typeof r === 'string' ? r.toUpperCase() : r));
  for (const f of ['COMPLEX', 'IMABS', 'IMARGUMENT', 'IMCONJUGATE', 'IMCOS', 'IMCOSH', 'IMCOT', 'IMCSC', 'IMCSCH', 'IMDIV', 'IMEXP', 'IMLN', 'IMLOG10', 'IMLOG2', 'IMPOWER', 'IMPRODUCT', 'IMSEC', 'IMSECH', 'IMSIN', 'IMSINH', 'IMSQRT', 'IMSUB', 'IMSUM', 'IMTAN']) patch(f, r => (typeof r === 'string' ? tidyComplex(r) : r));
  def('ISO.CEILING', sfn(1, 2, (x, s) => { const n = num(x), sig = Math.abs(isMissing(s) ? 1 : num(s)); return sig === 0 ? 0 : cleanFloat(Math.ceil(n / sig) * sig) || 0; }));
  def('MODE.MULT', eager(args => {
    const counts = new Map<number, number>(); const order: number[] = [];
    for (const a of args) for (const n of allNums(a)) { if (!counts.has(n)) order.push(n); counts.set(n, (counts.get(n) ?? 0) + 1); }
    const top = Math.max(0, ...counts.values());
    if (top < 2) return err('#N/A');
    return Matrix.col(order.filter(n => counts.get(n) === top));
  }));
  def('ROMAN', sfn(1, 2, (n, f) => {
    const v = Math.trunc(num(n));
    let form = isMissing(f) ? 0 : typeof f === 'boolean' ? (f ? 0 : 4) : Math.trunc(num(f));
    if (v < 0 || v > 3999 || form < 0 || form > 4) throw new CellError('#VALUE!');
    if (v === 0) return '';
    return roman(v, form);
  }));
  def('SERIESSUM', eager(args => {
    const x = num(scalar(args[0])), n = num(scalar(args[1])), m = num(scalar(args[2]));
    const coef = asMatrix(args[3]).flat();
    let s = 0;
    coef.forEach((c, i) => { if (isError(c)) throw c; s += num(c) * Math.pow(x, n + i * m); });
    return cleanFloat(s);
  }));

  // ── statistics ──
  def('T.DIST', sfn(3, 3, (x, d, c) => {
    const t = num(x), df = Math.trunc(num(d));
    if (df < 1) throw new CellError('#NUM!');
    return bool(c) ? tCdf(t, df) : tPdf(t, df);
  }));

  // The old compatibility names are right-tailed in Excel (TINV is two-tailed); formula.js gets
  // several of them wrong, so they call the modern function Excel says they equal.
  const same = (name: string, target: string, extra: Result[] = []) => def(name, eager((args, ctx) => {
    const f = h.registry().get(target);
    if (!f) return err('#NAME?');
    const vals = [...args, ...extra];
    return f(vals.map(v => ({ k: 'lit', v }) as never), n => (n as unknown as { v: Result }).v, ctx);
  }));
  same('TINV', 'T.INV.2T');
  same('CHIINV', 'CHISQ.INV.RT');
  same('CHIDIST', 'CHISQ.DIST.RT');
  same('FDIST', 'F.DIST.RT');
  same('FINV', 'F.INV.RT');
  same('LOGNORMDIST', 'LOGNORM.DIST', [true]);
  def('ARABIC', sfn(1, 1, x => {
    const t = txt(x).trim().toUpperCase();
    if (t.length > 255) return err('#VALUE!');
    const neg = t.startsWith('-'), r = neg ? t.slice(1) : t;
    if (!/^[MDCLXVI]*$/.test(r)) return err('#VALUE!');
    const val: Record<string, number> = { M: 1000, D: 500, C: 100, L: 50, X: 10, V: 5, I: 1 };
    let n = 0;
    for (let i = 0; i < r.length; i++) { const v = val[r[i]], next = val[r[i + 1]] ?? 0; n += v < next ? -v : v; }
    return neg ? -n : n;
  }));
  // INTERCEPT: where the least-squares line of known_ys on known_xs crosses x = 0
  def('INTERCEPT', eager(args => {
    const ys = asMatrix(args[0]).flat(), xs = asMatrix(args[1]).flat();
    if (ys.length !== xs.length) return err('#N/A');
    const px: number[] = [], py: number[] = [];
    ys.forEach((y, i) => { const x = xs[i]; if (isError(y)) throw y; if (isError(x)) throw x; if (typeof y === 'number' && typeof x === 'number') { px.push(x); py.push(y); } });
    const n = px.length;
    if (n < 2) return err('#DIV/0!');
    const mx = px.reduce((s, v) => s + v, 0) / n, my = py.reduce((s, v) => s + v, 0) / n;
    let sxy = 0, sxx = 0;
    for (let i = 0; i < n; i++) { sxy += (px[i] - mx) * (py[i] - my); sxx += (px[i] - mx) ** 2; }
    if (sxx === 0) return err('#DIV/0!');
    return cleanFloat(my - (sxy / sxx) * mx);
  }));
  // T.TEST: tails 1 or 2; type 1 paired, 2 equal variances, 3 unequal variances (Welch)
  def(['T.TEST', 'TTEST'], eager(args => {
    const a = asMatrix(args[0]).flat(), b = asMatrix(args[1]).flat();
    const tails = Math.trunc(num(scalar(args[2]))), type = Math.trunc(num(scalar(args[3])));
    if ((tails !== 1 && tails !== 2) || type < 1 || type > 3) return err('#NUM!');
    const isN = (v: Value): v is number => typeof v === 'number';
    for (const v of [...a, ...b]) if (isError(v)) return v;
    let t: number, df: number;
    if (type === 1) {
      if (a.length !== b.length) return err('#N/A');
      const d: number[] = [];
      a.forEach((x, i) => { const y = b[i]; if (isN(x) && isN(y)) d.push(x - y); });
      const n = d.length;
      if (n < 2) return err('#DIV/0!');
      const m = d.reduce((s, x) => s + x, 0) / n, sd = Math.sqrt(d.reduce((s, x) => s + (x - m) ** 2, 0) / (n - 1));
      if (sd === 0) return err('#DIV/0!');
      t = m / (sd / Math.sqrt(n)); df = n - 1;
    } else {
      const x = a.filter(isN), y = b.filter(isN), n1 = x.length, n2 = y.length;
      if (n1 < 2 || n2 < 2) return err('#DIV/0!');
      const m1 = x.reduce((s, v) => s + v, 0) / n1, m2 = y.reduce((s, v) => s + v, 0) / n2;
      const v1 = x.reduce((s, v) => s + (v - m1) ** 2, 0) / (n1 - 1), v2 = y.reduce((s, v) => s + (v - m2) ** 2, 0) / (n2 - 1);
      if (type === 2) {
        const sp = ((n1 - 1) * v1 + (n2 - 1) * v2) / (n1 + n2 - 2);
        if (sp === 0) return err('#DIV/0!');
        t = (m1 - m2) / Math.sqrt(sp * (1 / n1 + 1 / n2)); df = n1 + n2 - 2;
      } else {
        const se2 = v1 / n1 + v2 / n2;
        if (se2 === 0) return err('#DIV/0!');
        t = (m1 - m2) / Math.sqrt(se2); df = se2 ** 2 / ((v1 / n1) ** 2 / (n1 - 1) + (v2 / n2) ** 2 / (n2 - 1));
      }
    }
    const one = 1 - tCdf(Math.abs(t), df);
    return cleanFloat(tails === 1 ? one : 2 * one);
  }));
  // F.TEST: two-tailed p that the two variances are equal
  def(['F.TEST', 'FTEST'], eager(args => {
    const pick = (r: Result) => { const out: number[] = []; for (const v of asMatrix(r).values()) { if (isError(v)) throw v; if (typeof v === 'number') out.push(v); } return out; };
    const x = pick(args[0]), y = pick(args[1]);
    if (x.length < 2 || y.length < 2) return err('#DIV/0!');
    const vr = (z: number[]) => { const m = z.reduce((s, v) => s + v, 0) / z.length; return z.reduce((s, v) => s + (v - m) ** 2, 0) / (z.length - 1); };
    const v1 = vr(x), v2 = vr(y);
    if (v1 === 0 || v2 === 0) return err('#DIV/0!');
    const d1 = x.length - 1, d2 = y.length - 1, f = v1 / v2;
    const cdf = ibeta(d1 * f / (d1 * f + d2), d1 / 2, d2 / 2);
    return cleanFloat(Math.min(1, 2 * Math.min(cdf, 1 - cdf)));
  }));

  // ── LOOKUP: vector and array forms, approximate match on sorted data ──
  def('LOOKUP', eager(args => {
    const key = scalar(args[0]);
    let look = asMatrix(args[1]);
    let result: Matrix | null = args[2] !== undefined ? asMatrix(args[2]) : null;
    if (!result) {
      // array form: search the first row or column, return from the last one
      if (look.w > look.h) { result = new Matrix([look.rows[look.h - 1]]); look = new Matrix([look.rows[0]]); }
      else { result = Matrix.col(look.rows.map(r => r[r.length - 1])); look = Matrix.col(look.rows.map(r => r[0])); }
    }
    const vec = look.flat(), out = result.flat();
    let hit = -1;
    for (let i = 0; i < vec.length; i++) {
      const v = vec[i];
      if (v === null || isError(v) || typeof v !== typeof key) continue;
      const c = compareValues(v, key as never);
      if (c <= 0) hit = i;
      if (c > 0) break;
    }
    if (hit < 0) return err('#N/A');
    return hit < out.length ? out[hit] : err('#N/A');
  }));

  // ── working days ──
  const holidaySet = (r: Result | undefined) => {
    const s = new Set<number>();
    if (r === undefined) return s;
    for (const v of asMatrix(r).values()) { if (isError(v)) throw v; if (typeof v === 'number') s.add(Math.floor(v)); else if (v !== null && v !== '') s.add(Math.floor(num(v))); }
    return s;
  };
  const workday = (start: number, days: number, weekend: Set<number>, hol: Set<number>) => {
    if (weekend.size >= 7) throw new CellError('#NUM!');
    let d = Math.floor(start), left = Math.trunc(days);
    const step = left < 0 ? -1 : 1;
    while (left !== 0) { d += step; if (!weekend.has(weekday(d)) && !hol.has(d)) left -= step; }
    return d;
  };
  const networkdays = (a: number, b: number, weekend: Set<number>, hol: Set<number>) => {
    let s = Math.floor(a), e = Math.floor(b), sign = 1;
    if (s > e) { [s, e] = [e, s]; sign = -1; }
    let n = 0;
    for (let d = s; d <= e; d++) if (!weekend.has(weekday(d)) && !hol.has(d)) n++;
    return sign * n;
  };
  def('WORKDAY', eager(args => workday(num(scalar(args[0])), num(scalar(args[1])), new Set([0, 6]), holidaySet(args[2]))));
  def('WORKDAY.INTL', eager(args => workday(num(scalar(args[0])), num(scalar(args[1])), weekendSet(args[2] === undefined ? undefined : scalar(args[2]), isMissing), holidaySet(args[3]))));
  def('NETWORKDAYS', eager(args => networkdays(num(scalar(args[0])), num(scalar(args[1])), new Set([0, 6]), holidaySet(args[2]))));
  def('NETWORKDAYS.INTL', eager(args => networkdays(num(scalar(args[0])), num(scalar(args[1])), weekendSet(args[2] === undefined ? undefined : scalar(args[2]), isMissing), holidaySet(args[3]))));

  // ── database functions: DSUM(database, field, criteria) ──
  const dbRows = (args: Result[]): { vals: Value[] } => {
    const db = asMatrix(args[0]), crit = asMatrix(args[2]);
    if (db.h < 1) throw new CellError('#VALUE!');
    const heads = db.rows[0].map(v => String(v ?? '').trim().toLowerCase());
    const f = scalar(args[1]);
    let col: number;
    if (f === null) col = -1;
    else if (typeof f === 'number') col = Math.trunc(f) - 1;
    else col = heads.indexOf(String(f).trim().toLowerCase());
    if (f !== null && (col < 0 || col >= db.w)) throw new CellError('#VALUE!', `No column "${f}" in the database`);
    // criteria: header row, then one row per OR-alternative; cells in a row are ANDed
    const cHeads = crit.rows[0]?.map(v => heads.indexOf(String(v ?? '').trim().toLowerCase())) ?? [];
    const alts: { col: number; test: (v: Value) => boolean }[][] = [];
    for (let r = 1; r < crit.h; r++) {
      const conds: { col: number; test: (v: Value) => boolean }[] = [];
      for (let c = 0; c < crit.w; c++) {
        const cv = crit.get(r, c);
        if (cv === null || cv === '' || cHeads[c] < 0) continue;
        // in criteria ranges plain text means "begins with"
        const text = typeof cv === 'string' && !/^(<=|>=|<>|<|>|=)/.test(cv) && isNaN(Number(cv)) ? cv + '*' : cv;
        conds.push({ col: cHeads[c], test: makeCriterion(text) });
      }
      alts.push(conds);
    }
    const vals: Value[] = [];
    for (let r = 1; r < db.h; r++) {
      const row = db.rows[r];
      const ok = alts.length === 0 || alts.some(conds => conds.every(k => k.test(row[k.col] ?? null)));
      if (ok) vals.push(col < 0 ? true : row[col] ?? null);
    }
    return { vals };
  };
  const dnums = (vals: Value[]) => { const o: number[] = []; for (const v of vals) { if (isError(v)) throw v; if (typeof v === 'number') o.push(v); } return o; };
  const mean = (xs: number[]) => xs.reduce((a, b) => a + b, 0) / xs.length;
  const varOf = (xs: number[], sample: boolean) => { if (xs.length < (sample ? 2 : 1)) throw new CellError('#DIV/0!'); const m = mean(xs); return xs.reduce((a, b) => a + (b - m) ** 2, 0) / (xs.length - (sample ? 1 : 0)); };
  const dfn = (f: (vals: Value[]) => Value) => eager(args => f(dbRows(args).vals));
  def('DSUM', dfn(v => cleanFloat(dnums(v).reduce((a, b) => a + b, 0))));
  def('DAVERAGE', dfn(v => { const xs = dnums(v); return xs.length ? cleanFloat(mean(xs)) : err('#DIV/0!'); }));
  def('DCOUNT', dfn(v => dnums(v).length));
  def('DCOUNTA', dfn(v => v.filter(x => x !== null && x !== '').length));
  def('DMAX', dfn(v => { const xs = dnums(v); return xs.length ? Math.max(...xs) : 0; }));
  def('DMIN', dfn(v => { const xs = dnums(v); return xs.length ? Math.min(...xs) : 0; }));
  def('DPRODUCT', dfn(v => { const xs = dnums(v); return xs.length ? cleanFloat(xs.reduce((a, b) => a * b, 1)) : 0; }));
  def('DGET', dfn(v => (v.length === 0 ? err('#VALUE!', 'No record matches') : v.length > 1 ? err('#NUM!', 'More than one record matches') : v[0])));
  def('DSTDEV', dfn(v => cleanFloat(Math.sqrt(varOf(dnums(v), true)))));
  def('DSTDEVP', dfn(v => cleanFloat(Math.sqrt(varOf(dnums(v), false)))));
  def('DVAR', dfn(v => cleanFloat(varOf(dnums(v), true))));
  def('DVARP', dfn(v => cleanFloat(varOf(dnums(v), false))));

  // ── securities and treasury bills ──
  const d0 = (r: Result) => Math.floor(num(scalar(r)));
  def('ACCRINT', eager(args => {
    const issue = d0(args[0]), first = d0(args[1]), settle = d0(args[2]);
    const rate = num(scalar(args[3])), par = opt(args[4], 1000), freq = num(scalar(args[5])), basis = opt(args[6], 0);
    const fromIssue = optBool(args[7], true);
    if (rate <= 0 || par <= 0 || ![1, 2, 4].includes(freq) || basis < 0 || basis > 4 || issue >= settle) return err('#NUM!');
    let start = issue;
    if (!fromIssue && settle > first) {
      // accrue only from the last coupon on or before settlement
      let k = 0, c = first;
      while (addMonths(first, (12 / freq) * (k + 1), lastOfMonth(first)) <= settle) k++;
      c = addMonths(first, (12 / freq) * k, lastOfMonth(first));
      start = c;
    }
    return par * rate * yearFrac(start, settle, basis);
  }));
  def('DISC', eager(args => {
    const s = d0(args[0]), m = d0(args[1]), pr = num(scalar(args[2])), red = num(scalar(args[3])), basis = opt(args[4], 0);
    if (s >= m || pr <= 0 || red <= 0 || basis < 0 || basis > 4) return err('#NUM!');
    return (red - pr) / red / yearFrac(s, m, basis);
  }));
  const tbill = (f: (dsm: number, x: number) => number) => eager(args => {
    const s = d0(args[0]), m = d0(args[1]), x = num(scalar(args[2]));
    const dsm = m - s;
    if (dsm <= 0 || dsm > 366 || x <= 0) return err('#NUM!');
    const r = f(dsm, x);
    return isFinite(r) && r > 0 ? r : err('#NUM!');
  });
  def('TBILLPRICE', tbill((dsm, disc) => 100 * (1 - (disc * dsm) / 360)));
  def('TBILLYIELD', tbill((dsm, pr) => ((100 - pr) / pr) * (360 / dsm)));
  def('TBILLEQ', tbill((dsm, disc) => {
    if (dsm <= 182) return (365 * disc) / (360 - disc * dsm);
    const price = 100 * (1 - (disc * dsm) / 360), t = dsm / 365;
    return (-t + Math.sqrt(t * t - (2 * t - 1) * (1 - 100 / price))) / (t - 0.5);
  }));

  // odd first / last coupon periods
  const normalLen = (a: number, b: number, freq: number, basis: number) => (basis === 1 ? b - a : basis === 3 ? 365 / freq : 360 / freq);
  const oddfPrice = (settle: number, mat: number, issue: number, first: number, rate: number, yld: number, red: number, freq: number, basis: number) => {
    const step = 12 / freq, eom = lastOfMonth(first);
    // quasi-coupon dates covering the odd first period, oldest first
    const q: number[] = [first];
    while (q[0] > issue) q.unshift(addMonths(first, -step * q.length, eom));
    const cpn = (100 * rate) / freq;
    let dcSum = 0, aSum = 0;
    for (let i = 1; i < q.length; i++) {
      const a = q[i - 1], b = q[i], NL = normalLen(a, b, freq, basis);
      const dcFrom = Math.max(a, issue), aTo = Math.min(b, settle);
      dcSum += dayCount(dcFrom, b, basis) / NL;
      if (aTo > dcFrom) aSum += dayCount(dcFrom, aTo, basis) / NL;
    }
    // the quasi-coupon period holding settlement
    let k = q.findIndex(d => d > settle);
    if (k < 0) k = q.length - 1;
    const nextQ = q[k], prevQ = q[k - 1] ?? addMonths(first, -step * (q.length - k), eom);
    const DSC = dayCount(settle, nextQ, basis) / normalLen(prevQ, nextQ, freq, basis);
    const Nq = q.length - 1 - k;
    const N = first < mat ? couponDates(first, mat, freq).num : 0;
    const v = 1 + yld / freq;
    let p = red / Math.pow(v, N + Nq + DSC);
    p += (cpn * dcSum) / Math.pow(v, Nq + DSC);
    for (let j = 1; j <= N; j++) p += cpn / Math.pow(v, j + Nq + DSC);
    return p - cpn * aSum;
  };
  const oddArgs = (args: Result[], n: number) => {
    const dts = args.slice(0, 4).map(d0);
    const nums = args.slice(4, n).map(a => num(scalar(a)));
    const freq = num(scalar(args[n])), basis = opt(args[n + 1], 0);
    if (![1, 2, 4].includes(freq) || basis < 0 || basis > 4) throw new CellError('#NUM!');
    return { dts, nums, freq, basis };
  };
  def('ODDFPRICE', eager(args => {
    const { dts: [s, m, issue, first], nums: [rate, yld, red], freq, basis } = oddArgs(args, 7);
    if (!(issue < s && s < first && first <= m) || rate < 0 || yld < 0 || red <= 0) return err('#NUM!');
    return oddfPrice(s, m, issue, first, rate, yld, red, freq, basis);
  }));
  def('ODDFYIELD', eager(args => {
    const { dts: [s, m, issue, first], nums: [rate, pr, red], freq, basis } = oddArgs(args, 7);
    if (!(issue < s && s < first && first <= m) || rate < 0 || pr <= 0 || red <= 0) return err('#NUM!');
    let lo = -0.99 * freq, hi = 10;
    for (let i = 0; i < 300 && hi - lo > 1e-13; i++) { const mid = (lo + hi) / 2; if (oddfPrice(s, m, issue, first, rate, mid, red, freq, basis) > pr) lo = mid; else hi = mid; }
    return (lo + hi) / 2;
  }));
  def('ODDLPRICE', eager(args => {
    const { dts: [s, m, last], nums: [rate, yld, red], freq, basis } = oddArgs([args[0], args[1], args[2], args[2], ...args.slice(3)], 7);
    if (!(last < s && s < m) || rate < 0 || yld < 0 || red <= 0) return err('#NUM!');
    const DC = yearFrac(last, m, basis) * freq, DSC = yearFrac(s, m, basis) * freq, A = yearFrac(last, s, basis) * freq;
    return (red + (DC * 100 * rate) / freq) / ((DSC * yld) / freq + 1) - (A * 100 * rate) / freq;
  }));
  def('ODDLYIELD', eager(args => {
    const { dts: [s, m, last], nums: [rate, pr, red], freq, basis } = oddArgs([args[0], args[1], args[2], args[2], ...args.slice(3)], 7);
    if (!(last < s && s < m) || rate < 0 || pr <= 0 || red <= 0) return err('#NUM!');
    const DC = yearFrac(last, m, basis) * freq, DSC = yearFrac(s, m, basis) * freq, A = yearFrac(last, s, basis) * freq;
    return ((red + (DC * 100 * rate) / freq) / (pr + (A * 100 * rate) / freq) - 1) * (freq / DSC);
  }));

  // ── CONVERT: temperatures and powered units, the rest via formula.js ──
  const convertBase = h.fallback('CONVERT');
  const TEMP: Record<string, (x: number) => number> = { C: x => x, cel: x => x, F: x => ((x - 32) * 5) / 9, fah: x => ((x - 32) * 5) / 9, K: x => x - 273.15, kel: x => x - 273.15, Rank: x => ((x - 491.67) * 5) / 9, Reau: x => x * 1.25 };
  const FROM_C: Record<string, (c: number) => number> = { C: c => c, cel: c => c, F: c => (c * 9) / 5 + 32, fah: c => (c * 9) / 5 + 32, K: c => c + 273.15, kel: c => c + 273.15, Rank: c => ((c + 273.15) * 9) / 5, Reau: c => c * 0.8 };
  def('CONVERT', (nodes, ev, ctx) => {
    const a = nodes.map(n => scalar(ev(n)));
    if (a.length !== 3) return err('#VALUE!', 'CONVERT(number, from_unit, to_unit)');
    const x = num(a[0]), from = txt(a[1]), to = txt(a[2]);
    if (TEMP[from] || TEMP[to]) return TEMP[from] && FROM_C[to] ? cleanFloat(FROM_C[to](TEMP[from](x))) : err('#N/A');
    const pw = /^(.+?)\^?([23])$/;
    const fm = pw.exec(from), tm = pw.exec(to);
    if (fm && tm && fm[2] === tm[2] && convertBase) {
      const one = convertBase([{ k: 'num', v: 1 }, { k: 'str', v: fm[1] }, { k: 'str', v: tm[1] }], ev, ctx);
      if (typeof one === 'number') return cleanFloat(x * Math.pow(one, +fm[2]));
    }
    return convertBase ? convertBase(nodes, ev, ctx) : err('#N/A');
  });

  // ── text ──
  def(['ASC'], sfn(1, 1, t => toHalfWidth(txt(t))));
  def(['DBCS', 'JIS'], sfn(1, 1, t => toFullWidth(txt(t))));
  def('PHONETIC', sfn(1, 1, t => txt(t)));
  def('BAHTTEXT', sfn(1, 1, n => bahtText(num(n))));
  // byte versions behave like the character versions outside double-byte locales, as in Excel
  const reg = () => h.registry();
  for (const [b, c] of [['LEFTB', 'LEFT'], ['RIGHTB', 'RIGHT'], ['MIDB', 'MID'], ['LENB', 'LEN'], ['FINDB', 'FIND'], ['SEARCHB', 'SEARCH'], ['REPLACEB', 'REPLACE']] as const) {
    def(b, (nodes, ev, ctx) => reg().get(c)!(nodes, ev, ctx));
  }
  const rx = (pattern: string, caseFlag: Value | undefined, global = false) => {
    const ci = !isMissing(caseFlag) && num(caseFlag as Value) === 1;
    const slow = slowPatternReason(pattern);
    if (slow) throw new CellError('#VALUE!', slow);
    try { return new RegExp(pattern, (global ? 'g' : '') + (ci ? 'i' : '') + 'u'); } catch { throw new CellError('#VALUE!', 'That pattern is not a valid regular expression'); }
  };
  def('REGEXTEST', sfn(2, 3, (t, p, c) => rx(txt(p), c).test(txt(t))));
  def('REGEXEXTRACT', eager(args => {
    const mode = opt(args[2], 0);
    const one = (t: Value, p: Value): Result => {
      const s = txt(t);
      if (mode === 1) { const all = [...s.matchAll(rx(txt(p), args[3] === undefined ? undefined : scalar(args[3]), true))].map(m => m[0]); return all.length ? Matrix.col(all) : err('#N/A'); }
      const m = rx(txt(p), args[3] === undefined ? undefined : scalar(args[3])).exec(s);
      if (!m) return err('#N/A');
      if (mode === 2) return m.length > 1 ? Matrix.row(m.slice(1).map(g => g ?? '')) : err('#N/A');
      return m[0];
    };
    const tm = asMatrix(args[0]);
    if (tm.h === 1 && tm.w === 1) return one(tm.get(0, 0), scalar(args[1]));
    return lift([args[0], args[1]], (t, p) => scalar(one(t, p)));
  }));
  def('REGEXREPLACE', eager(args => lift(args.slice(0, 3), (t, p, r) => {
    const s = txt(t), rep = txt(r).replace(/\$(\d+)/g, '$$$1');
    const occ = opt(args[3], 0);
    const caseFlag = args[4] === undefined ? undefined : scalar(args[4]);
    if (occ === 0) return s.replace(rx(txt(p), caseFlag, true), rep);
    const matches = [...s.matchAll(rx(txt(p), caseFlag, true))];
    const k = occ > 0 ? occ - 1 : matches.length + occ;
    const m = matches[k];
    if (!m) return s;
    return s.slice(0, m.index!) + m[0].replace(rx(txt(p), caseFlag), rep) + s.slice(m.index! + m[0].length);
  })));

  // ── EUROCONVERT ──
  def('EUROCONVERT', eager(args => {
    const x = num(scalar(args[0])), from = txt(scalar(args[1])).toUpperCase(), to = txt(scalar(args[2])).toUpperCase();
    const full = optBool(args[3], false);
    const tri = args[4] === undefined || isMissing(scalar(args[4])) ? null : num(scalar(args[4]));
    if (!EURO[from] || !EURO[to]) return err('#VALUE!', 'EUROCONVERT knows the euro and the currencies it replaced (DEM, FRF, ITL, …)');
    if (tri !== null && tri < 3) return err('#VALUE!');
    let eur = x / EURO[from][0];
    if (tri !== null && from !== 'EUR' && to !== 'EUR') eur = Math.round(eur * 10 ** tri) / 10 ** tri;
    const out = eur * EURO[to][0];
    if (full) return cleanFloat(out);
    const p = EURO[to][1];
    return Math.round(out * 10 ** p) / 10 ** p;
  }));

  // ── FILTERXML ──
  def('FILTERXML', eager(args => {
    let doc: XNode;
    try { doc = parseXml(txt(scalar(args[0]))); } catch { return err('#VALUE!', 'The text is not valid XML'); }
    let found: string[];
    try { found = xpath(doc, txt(scalar(args[1]))); } catch { return err('#VALUE!', 'MeeBI understands paths like //item, /root/item[2], //item/@id and //item[@type="a"]'); }
    if (!found.length) return err('#VALUE!', 'Nothing matches that path');
    const vals = found.map(s => (s.trim() !== '' && !isNaN(Number(s)) ? Number(s) : s));
    return vals.length === 1 ? vals[0] : Matrix.col(vals);
  }));

  // ── TRIMRANGE ──
  def('TRIMRANGE', eager(args => {
    const m = asMatrix(args[0]), tr = opt(args[1], 3), tc = opt(args[2], 3);
    const blank = (v: Value) => v === null || v === '';
    let r1 = 0, r2 = m.h - 1, c1 = 0, c2 = m.w - 1;
    if (tr === 1 || tr === 3) while (r1 <= r2 && m.rows[r1].every(blank)) r1++;
    if (tr === 2 || tr === 3) while (r2 >= r1 && m.rows[r2].every(blank)) r2--;
    const colBlank = (c: number) => m.rows.slice(r1, r2 + 1).every(r => blank(r[c] ?? null));
    if (tc === 1 || tc === 3) while (c1 <= c2 && colBlank(c1)) c1++;
    if (tc === 2 || tc === 3) while (c2 >= c1 && colBlank(c2)) c2--;
    if (r1 > r2 || c1 > c2) return err('#REF!', 'The range is empty');
    return new Matrix(m.rows.slice(r1, r2 + 1).map(r => r.slice(c1, c2 + 1)));
  }));

  // ── PERCENTOF, GROUPBY, PIVOTBY ──
  const sumOf = (r: Result) => allNums(r).reduce((a, b) => a + b, 0);
  def('PERCENTOF', eager(args => { const all = sumOf(args[1]); return all === 0 ? err('#DIV/0!') : cleanFloat(sumOf(args[0]) / all); }));

  /** call the aggregation on one group (two-argument functions such as PERCENTOF also get every value) */
  const aggregate = (fn: Lambda, group: Value[], all: Value[]): Value => {
    const two = fn.eta ? fn.eta === 'PERCENTOF' : fn.params.length === 2;
    return scalar(two ? call(fn, Matrix.col(group), Matrix.col(all)) : call(fn, Matrix.col(group)));
  };
  type Key = { key: string; vals: Value[] };
  const keyOf = (vals: Value[]) => vals.map(v => (typeof v === 'string' ? 's' + v.toLowerCase() : typeof v + String(v))).join('\u0001');
  const fieldsOf = (r: Result, filter: boolean[] | null, hasHeader: boolean) => {
    const m = asMatrix(r);
    const head = hasHeader ? m.rows[0] : null;
    const rows = (hasHeader ? m.rows.slice(1) : m.rows);
    return { head, rows: rows.filter((_, i) => !filter || filter[i]) };
  };
  const headerMode = (values: Matrix, v: Result | undefined) => {
    if (v !== undefined && !isMissing(scalar(v))) return num(scalar(v));
    // auto: a text first row over numbers is a header row
    const first = values.rows[0] ?? [], second = values.rows[1] ?? [];
    return first.length && first.every(x => typeof x === 'string') && second.some(x => typeof x === 'number') ? 3 : 0;
  };
  const distinct = (rows: Value[][]): Key[] => {
    const seen = new Map<string, Key>();
    for (const r of rows) { const k = keyOf(r); if (!seen.has(k)) seen.set(k, { key: k, vals: r }); }
    return [...seen.values()];
  };
  const cmpTuple = (a: Value[], b: Value[]) => { for (let i = 0; i < a.length; i++) { const c = compareValues((a[i] ?? '') as never, (b[i] ?? '') as never); if (c) return c; } return 0; };

  def('GROUPBY', eager(args => {
    const rowM = asMatrix(args[0]), valM = asMatrix(args[1]);
    const fn = needLambda(args[2]);
    const hmode = headerMode(valM, args[3]);
    const hasHeader = hmode === 1 || hmode === 3, showHeader = hmode === 2 || hmode === 3;
    const depth = opt(args[4], 1), sortBy = opt(args[5], 0);
    const filterM = args[6] !== undefined && !isMissing(scalar(args[6])) ? asMatrix(args[6]).flat().map(v => v === true || (typeof v === 'number' && v !== 0)) : null;
    if (rowM.h !== valM.h) return err('#VALUE!', 'Row fields and values must have the same number of rows');
    const rf = fieldsOf(rowM, filterM && hasHeader ? [true, ...filterM].slice(1) : filterM, hasHeader);
    const vf = fieldsOf(valM, filterM && hasHeader ? [true, ...filterM].slice(1) : filterM, hasHeader);
    const nKeys = rowM.w, nVals = valM.w;
    const allByCol = Array.from({ length: nVals }, (_, c) => vf.rows.map(r => r[c] ?? null));
    const groups = new Map<string, { vals: Value[]; idx: number[] }>();
    rf.rows.forEach((r, i) => { const k = keyOf(r); const g = groups.get(k); if (g) g.idx.push(i); else groups.set(k, { vals: r, idx: [i] }); });
    let out: Value[][] = [];
    const body = (keys: Value[], idx: number[]) => [...keys, ...allByCol.map(col => aggregate(fn, idx.map(i => col[i]), col))];
    const list = [...groups.values()];
    const sortRows = (rows: { vals: Value[]; idx: number[]; line: Value[] }[]) => {
      if (sortBy === 0) return rows.sort((a, b) => cmpTuple(a.vals, b.vals));
      const c = Math.abs(sortBy) - 1, dir = sortBy < 0 ? -1 : 1;
      return rows.sort((a, b) => dir * compareValues((a.line[c] ?? '') as never, (b.line[c] ?? '') as never));
    };
    if (Math.abs(depth) >= 2 && nKeys >= 2) {
      // subtotals for the first field, then the grand total
      const outer = new Map<string, { vals: Value[]; idx: number[] }>();
      list.forEach(g => { const k = keyOf([g.vals[0]]); const o = outer.get(k); if (o) o.idx.push(...g.idx); else outer.set(k, { vals: [g.vals[0]], idx: [...g.idx] }); });
      const outers = sortRows([...outer.values()].map(o => ({ ...o, line: body(o.vals, o.idx) })));
      for (const o of outers) {
        const inner = sortRows(list.filter(g => keyOf([g.vals[0]]) === keyOf(o.vals)).map(g => ({ ...g, line: body(g.vals, g.idx) })));
        const sub = [o.vals[0], ...Array(nKeys - 1).fill(''), ...o.line.slice(1)];
        if (depth < 0) out.push(sub);
        out.push(...inner.map(g => g.line));
        if (depth > 0) out.push(sub);
      }
    } else out = sortRows(list.map(g => ({ ...g, line: body(g.vals, g.idx) }))).map(g => g.line);
    if (depth !== 0) {
      const total = ['Total', ...Array(nKeys - 1).fill(''), ...allByCol.map(col => aggregate(fn, col, col))];
      if (depth > 0) out.push(total); else out.unshift(total);
    }
    if (showHeader) {
      const kh = rf.head ?? Array.from({ length: nKeys }, (_, i) => `Row Field ${i + 1}`);
      const vh = vf.head ?? Array.from({ length: nVals }, (_, i) => `Value ${i + 1}`);
      out.unshift([...kh, ...vh]);
    }
    return out.length ? new Matrix(out) : err('#CALC!', 'No rows to group');
  }));

  def('PIVOTBY', eager(args => {
    const rowM = asMatrix(args[0]), colM = asMatrix(args[1]), valM = asMatrix(args[2]);
    const fn = needLambda(args[3]);
    const hmode = headerMode(valM, args[4]);
    const hasHeader = hmode === 1 || hmode === 3, showHeader = hmode === 2 || hmode === 3;
    const rowTotal = opt(args[5], 1), rowSort = opt(args[6], 0), colTotal = opt(args[7], 1), colSort = opt(args[8], 0);
    const filterM = args[9] !== undefined && !isMissing(scalar(args[9])) ? asMatrix(args[9]).flat().map(v => v === true || (typeof v === 'number' && v !== 0)) : null;
    if (rowM.h !== valM.h || colM.h !== valM.h) return err('#VALUE!', 'Row fields, column fields and values must have the same number of rows');
    const rf = fieldsOf(rowM, filterM, hasHeader), cf = fieldsOf(colM, filterM, hasHeader), vf = fieldsOf(valM, filterM, hasHeader);
    const values = vf.rows.map(r => r[0] ?? null);
    const rKeys = distinct(rf.rows).sort((a, b) => (rowSort < 0 ? -1 : 1) * cmpTuple(a.vals, b.vals));
    const cKeys = distinct(cf.rows).sort((a, b) => (colSort < 0 ? -1 : 1) * cmpTuple(a.vals, b.vals));
    const rk = rf.rows.map(keyOf), ck = cf.rows.map(keyOf);
    const cell = (r: string | null, c: string | null) => {
      const g: Value[] = [];
      values.forEach((v, i) => { if ((r === null || rk[i] === r) && (c === null || ck[i] === c)) g.push(v); });
      return g.length ? aggregate(fn, g, values) : '';
    };
    const nr = rowM.w, nc = colM.w;
    const out: Value[][] = [];
    // column header rows (one per column field)
    for (let j = 0; j < nc; j++) {
      const line: Value[] = [...Array(nr).fill('')];
      if (j === nc - 1 && showHeader) rf.head?.forEach((hd, i) => (line[i] = hd));
      for (const c of cKeys) line.push(c.vals[j]);
      if (colTotal !== 0) line.push(j === 0 ? 'Total' : '');
      out.push(line);
    }
    for (const r of rKeys) {
      const line: Value[] = [...r.vals];
      for (const c of cKeys) line.push(cell(r.key, c.key));
      if (colTotal !== 0) line.push(cell(r.key, null));
      out.push(line);
    }
    if (rowTotal !== 0) {
      const line: Value[] = ['Total', ...Array(nr - 1).fill('')];
      for (const c of cKeys) line.push(cell(null, c.key));
      if (colTotal !== 0) line.push(cell(null, null));
      if (rowTotal > 0) out.push(line); else out.splice(nc, 0, line);
    }
    if (showHeader && vf.head) out.unshift([...Array(nr).fill(''), cf.head?.[0] ?? '', ...Array(Math.max(0, cKeys.length - 1 + (colTotal !== 0 ? 1 : 0))).fill('')]);
    return new Matrix(out);
  }));

  // ── FORECAST.ETS family ──
  const etsPrep = (valuesR: Result, timelineR: Result, completion: number, aggregation: number) => {
    const vals = asMatrix(valuesR).flat(), tl = asMatrix(timelineR).flat();
    if (vals.length !== tl.length) throw new CellError('#N/A', 'Values and timeline must be the same size');
    const pts: [number, number][] = [];
    tl.forEach((t, i) => { if (typeof t !== 'number') { if (t === null) return; throw new CellError('#VALUE!', 'The timeline must be numbers or dates'); } const v = vals[i]; if (isError(v)) throw v; pts.push([t, typeof v === 'number' ? v : NaN]); });
    pts.sort((a, b) => a[0] - b[0]);
    // aggregate duplicate times
    const agg = new Map<number, number[]>();
    for (const [t, v] of pts) { const a = agg.get(t); if (a) a.push(v); else agg.set(t, [v]); }
    const reduce = (xs: number[]) => {
      const ok = xs.filter(x => !isNaN(x));
      if (!ok.length) return NaN;
      switch (aggregation) {
        case 2: return xs.length; case 3: return ok.length; case 4: return Math.max(...ok); case 5: { const s = [...ok].sort((a, b) => a - b), m = s.length >> 1; return s.length % 2 ? s[m] : (s[m - 1] + s[m]) / 2; }
        case 6: return Math.min(...ok); case 7: return ok.reduce((a, b) => a + b, 0);
        default: return ok.reduce((a, b) => a + b, 0) / ok.length;
      }
    };
    const times = [...agg.keys()];
    if (times.length < 3) throw new CellError('#VALUE!', 'At least three points are needed');
    let step = Infinity;
    for (let i = 1; i < times.length; i++) step = Math.min(step, times[i] - times[i - 1]);
    const whole = (k: number) => Math.abs(k - Math.round(k)) <= 1e-9;
    // position of a time on the timeline, in steps from the first point: a constant step,
    // or (like Excel) whole months for dates a month, quarter or year apart
    let pos = (t: number) => (t - times[0]) / step;
    if (!times.every(t => whole(pos(t)))) {
      const months = monthPosition(times);
      if (!months) throw new CellError('#NUM!', 'The timeline needs a constant step');
      pos = months;
    }
    const n = Math.round(pos(times[times.length - 1])) + 1;
    const y: number[] = new Array(n).fill(NaN);
    for (const t of times) y[Math.round(pos(t))] = reduce(agg.get(t)!);
    // fill gaps: average of neighbours, or zero
    for (let i = 0; i < n; i++) if (isNaN(y[i])) {
      if (completion === 0) { y[i] = 0; continue; }
      let a = i - 1; while (a >= 0 && isNaN(y[a])) a--;
      let b = i + 1; while (b < n && isNaN(y[b])) b++;
      y[i] = a < 0 ? y[b] : b >= n ? y[a] : y[a] + ((y[b] - y[a]) * (i - a)) / (b - a);
    }
    if (n > 2 * 10000) throw new CellError('#NUM!');
    const last = times[times.length - 1];
    /** steps from the last point to t (fractions between points) */
    const ahead = (t: number) => pos(t) - pos(last);
    return { y, start: times[0], step, last, ahead };
  };
  const seasonArg = (y: number[], s: Result | undefined) => {
    const v = s === undefined || isMissing(scalar(s)) ? 1 : Math.trunc(num(scalar(s)));
    if (v < 0 || v > 8760) throw new CellError('#NUM!');
    if (v === 1) return detectSeason(y);
    return v;
  };
  const etsModel = (args: Result[], off: number) => {
    const p = etsPrep(args[off], args[off + 1], opt(args[off + 3], 1), opt(args[off + 4], 1));
    const m = seasonArg(p.y, args[off + 2]);
    return { ...p, fit: etsFit(p.y, m > 1 && p.y.length >= 2 * m ? m : 0) };
  };
  const etsForecast = (fit: EtsFit, n: number, h: number) => {
    const s = fit.m > 1 ? fit.season[(n - 1 + Math.ceil(h)) % fit.m] : 0;
    return fit.level + h * fit.trend + s;
  };
  def('FORECAST.ETS', eager(args => {
    const { fit, y, ahead } = etsModel(args, 1);
    return lift([args[0]], t => {
      const h = ahead(num(t));
      if (h <= -y.length) return err('#NUM!');
      if (h <= 0) { const i = y.length - 1 + Math.round(h); return cleanFloat(fit.fitted[i]); }
      return cleanFloat(etsForecast(fit, y.length, h));
    });
  }));
  def('FORECAST.ETS.CONFINT', eager(args => {
    const conf = opt(args[3], 0.95);
    if (conf <= 0 || conf >= 1) return err('#NUM!');
    const off = 1;
    const shifted = [args[0], args[1], args[2], args[4], args[5], args[6]];
    const { fit, ahead, y } = etsModel(shifted, off);
    const sigma = Math.sqrt(fit.sse / Math.max(1, y.length - 1));
    const z = normInv(0.5 + conf / 2);
    return lift([args[0]], t => {
      const h = Math.max(1, Math.ceil(ahead(num(t)) - 1e-9));
      let v = 1;
      for (let j = 1; j < h; j++) v += (fit.alpha * (1 + j * fit.beta) + (fit.m > 1 && j % fit.m === 0 ? fit.gamma : 0)) ** 2;
      return cleanFloat(z * sigma * Math.sqrt(v));
    });
  }));
  def('FORECAST.ETS.SEASONALITY', eager(args => {
    const p = etsPrep(args[0], args[1], opt(args[2], 1), opt(args[3], 1));
    return detectSeason(p.y);
  }));
  def('FORECAST.ETS.STAT', eager(args => {
    const type = num(scalar(args[2]));
    const { fit, y, step } = etsModel([args[0], args[1], args[3], args[4], args[5]], 0);
    const n = y.length, res = fit.resid;
    const mae = res.reduce((a, b) => a + Math.abs(b), 0) / n;
    switch (type) {
      case 1: return cleanFloat(fit.alpha);
      case 2: return cleanFloat(fit.beta);
      case 3: return cleanFloat(fit.gamma);
      case 4: { let naive = 0; for (let i = 1; i < n; i++) naive += Math.abs(y[i] - y[i - 1]); return naive ? cleanFloat(mae / (naive / (n - 1))) : err('#DIV/0!'); }
      case 5: return cleanFloat(res.reduce((a, e, i) => { const d = Math.abs(y[i]) + Math.abs(fit.fitted[i]); return a + (d ? (2 * Math.abs(e)) / d : 0); }, 0) / n);
      case 6: return cleanFloat(mae);
      case 7: return cleanFloat(Math.sqrt(fit.sse / n));
      case 8: return step;
      default: return err('#NUM!', 'Statistic type is 1 to 8');
    }
  }));

  // ── GETPIVOTDATA over a pivot laid out on a sheet ──
  // Excel points GETPIVOTDATA at one cell of the pivot (=GETPIVOTDATA("Sales",$A$3)): the pivot is the block
  // of filled cells around it, as far as it goes
  def('GETPIVOTDATA', (nodes, ev, ctx) => {
    const args = nodes.map(n => ev(n));
    const at = nodes[1];
    if (at && at.k === 'ref') {
      const one = asMatrix(args[1]);
      if (one.h < 2 && one.w < 2) {
        const rg = refToRange(at.ref, ctx);
        const r0 = Math.max(0, rg.r1 - 30), c0 = Math.max(0, rg.c1 - 30);
        const win = asMatrix(ctx.range(at.ref.sheet, { r1: r0, c1: c0, r2: rg.r1 + 20000, c2: rg.c1 + 200 }));
        const filled = (r: number, c: number) => r >= 0 && c >= 0 && r < win.h && c < win.w && (() => { const v = win.get(r, c); return v !== null && v !== '' && v !== undefined; })();
        let b = { r1: rg.r1 - r0, c1: rg.c1 - c0, r2: rg.r1 - r0, c2: rg.c1 - c0 };
        const rowHas = (r: number, c1: number, c2: number) => { for (let c = Math.max(0, c1); c <= c2; c++) if (filled(r, c)) return true; return false; };
        const colHas = (c: number, r1: number, r2: number) => { for (let r = Math.max(0, r1); r <= r2; r++) if (filled(r, c)) return true; return false; };
        for (let grew = true, guard = 0; grew && guard < 1000; guard++) {
          grew = false;
          while (b.r1 > 0 && rowHas(b.r1 - 1, b.c1 - 1, b.c2 + 1)) { b.r1--; grew = true; }
          while (b.r2 + 1 < win.h && rowHas(b.r2 + 1, b.c1 - 1, b.c2 + 1)) { b.r2++; grew = true; }
          while (b.c1 > 0 && colHas(b.c1 - 1, b.r1 - 1, b.r2 + 1)) { b.c1--; grew = true; }
          while (b.c2 + 1 < win.w && colHas(b.c2 + 1, b.r1 - 1, b.r2 + 1)) { b.c2++; grew = true; }
        }
        args[1] = new Matrix(win.rows.slice(b.r1, b.r2 + 1).map(row => row.slice(b.c1, b.c2 + 1)));
      }
    }
    return getPivotData(args);
  });
  const getPivotData = (args: Result[]): Result => {
    const field = txt(scalar(args[0])).trim().toLowerCase();
    const m = asMatrix(args[1]);
    if (m.h < 2) return err('#REF!', 'Point GETPIVOTDATA at the whole pivot range, for example A3:E20');
    const lc = (v: Value) => String(v ?? '').trim().toLowerCase();
    // the header row is the first row that names the data field
    let hr = -1, col = -1;
    for (let r = 0; r < m.h && hr < 0; r++) for (let c = 0; c < m.w; c++) if (lc(m.get(r, c)) === field || lc(m.get(r, c)).endsWith(' of ' + field) || lc(m.get(r, c)).startsWith(field + ' ')) { hr = r; col = c; break; }
    if (hr < 0) return err('#REF!', `No "${args[0]}" column in that pivot`);
    const items: string[] = [];
    for (let i = 3; i < args.length; i += 2) items.push(lc(scalar(args[i])));
    // a column item (PIVOTBY / column fields) moves the column
    for (const it of [...items]) {
      for (let r = 0; r <= hr; r++) for (let c = 0; c < m.w; c++) if (lc(m.get(r, c)) === it) { col = c; items.splice(items.indexOf(it), 1); r = hr + 1; break; }
    }
    for (let r = hr + 1; r < m.h; r++) {
      const labels = m.rows[r].slice(0, col).map(lc);
      const isTotal = labels.some(l => l === 'grand total' || l === 'total');
      if (items.length === 0 ? isTotal : items.every(it => labels.includes(it)) && !(isTotal && items.length)) {
        return m.get(r, col);
      }
    }
    return err('#REF!', 'That item is not in the pivot');
  };

  // ── functions that need Excel's own services ──
  const offline = (names: string[], why: string) => { markUnavailable(names, why); def(names, () => err('#N/A', why)); };
  offline(['CUBEKPIMEMBER', 'CUBEMEMBER', 'CUBEMEMBERPROPERTY', 'CUBERANKEDMEMBER', 'CUBESET', 'CUBESETCOUNT', 'CUBEVALUE'], 'CUBE functions read an Analysis Services cube. In MeeBI use measures in Data > Model, or SUMIFS on the data.');
  offline(['CALL', 'REGISTER.ID'], 'CALL and REGISTER.ID run Windows DLL code, which a web app cannot do. Use LAMBDA to build your own function.');
  offline(['RTD'], 'RTD streams from a COM server on Windows. MeeBI only refreshes data when you ask.');
  offline(['STOCKHISTORY'], 'STOCKHISTORY needs Microsoft\'s stock service. Import the prices as a file instead.');
  offline(['WEBSERVICE'], 'WEBSERVICE fetches a web page while calculating. MeeBI never refreshes on its own: use Data > Import instead.');
  offline(['DETECTLANGUAGE', 'TRANSLATE'], 'Translation needs Microsoft\'s online service, which MeeBI does not call.');
  def('IMAGE', eager(args => (args[1] !== undefined && !isMissing(scalar(args[1])) ? txt(scalar(args[1])) : txt(scalar(args[0])))));
}

export { tidyComplex, roman, bahtText, toHalfWidth, toFullWidth, etsFit, detectSeason };
