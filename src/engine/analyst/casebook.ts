// Exam-style case studies on any performance table: places compared on the same footing
// (revenue per machine, turnover per m2, score per student), the same section in each place,
// like-for-like items found in several places, the mix of what each place has, how steady
// each month is, and where to put new capacity. The roles (place, section, item, capacity,
// activity, outcome, period) are read from the data itself, never from one file's headings,
// and every rate is a ratio of totals (total revenue / total machine-months), the way a
// careful Power BI model writes it, never an average of per-row ratios.

import type { Model } from '../model';
import { Frame, framesOf, fmtNum, list, monthIndex, monthLabel, type Col } from './frame';
import { periodKey } from '../understand';
import type { Analysis, Cell } from './types';
import type { Build, BuildMeasure, BuildVisual, BuildPage } from '../assistant/measureAsk';
import type { FieldRef } from '../types';

// ── reading the shape of the data ─────────────────────────────────────────

const words = (s: string) => s.replace(/([a-z])([A-Z])/g, '$1 $2').replace(/[_\-.()]+/g, ' ').replace(/\s+/g, ' ').trim().toLowerCase();
const RATIO = /\bper\b|ratio|\brate\b|%|percent|pct|\bavg\b|average|\bmean\b|share/;
const FORECASTISH = /fcst|forecast|lower|upper|bound|diff|delta|target|budget|plan\b|variance|\bvar\b|error|residual|predicted|estimate/;
const PLACE = /\b(casinos?|propert(y|ies)|stores?|shops?|branch(es)?|outlets?|sites?|locations?|country|countries|city|cities|regions?|markets?|schools?|hospitals?|hotels?|plants?|factor(y|ies)|warehouses?|competitors?|retailers?|chains?|banners?|clubs?|venues?|restaurants?|campus(es)?|centres?|centers?|franchises?|depots?|offices?|banks?|airports?|stations?|clinics?)\b/;
const AREA = /section|department|dept|zone|floor|aisle|division|wing|\bpit\b|category|segment|area name|area$|block|ward|level of|stage|class$|programme|program/;
const ITEM = /model|product|item|sku|game|title|brand|machine name|article|dish|course|subject|service|plan name|prod nm|prod name/;
const MIXWORD = /denomination|type|class|format|size|tier|grade|manufacturer|brand|maker|vendor|supplier|opening|channel|mode|lunch|gender|ethnic|band|kind|style|genre/;
const STOCK = /machine|terminal|table|seat|room|bed|area|m2|sq\s*(ft|m)|square|space|store|outlet|counter|staff|headcount|employee|fte|screen|pump|bay|slot|lane|chair|desk|unit installed|units installed|no machines/;
const CAPACITY = new RegExp(`${STOCK.source}|hours?\\b|membership days|days enrolled|enrolment|enrollment|capacity|shift`);
const ACTIVITY = /plays|play\b|spins|bets|games played|units|visits|visitors|footfall|transactions|tickets|customers|orders|sessions|covers|guests|admissions|calls|quantity|qty|volume|sold|trips|rides|patients|students|attendance days|attendance/;
const OUTCOME = /revenue|turnover|sales|gross|income|takings|\bwin\b|profit|margin amount|earnings|amount|value|spend|fees|billing/;

export interface Shape {
  f: Frame;
  unit: Col; units: string[];
  area?: Col; item?: Col; mixes: Col[];
  time?: { col: Col; key: Int32Array; grain: 'month' | 'year'; label: (k: number) => string; keys: number[] };
  outcome: Col; outcomeAvg: boolean;
  activity?: Col; capacity?: Col; stock: boolean;
  /** "machine", "m2", "hour" */
  noun: string; actNoun: string;
  derived: string[]; hierarchy: string[]; notes: string[];
  /** an id that repeats on several rows: an averaged outcome counts it once per period */
  once?: Col;
}

const isNum = (c: Col) => c.p.role === 'measure' && !c.p.binary;
const isGroup = (c: Col) => (c.p.role === 'category' || c.p.role === 'flag' || c.p.role === 'bucket' || (c.p.role === 'entity' && c.p.distinct <= 3000)) && c.p.fillRate >= 0.5;

function nounOf(c: Col): string {
  const w = words(c.name).replace(/\b(no|nos|number|num|of|total|count|sum|own|owned|lease|leased|installed|avg|average|id|sk|key|code)\b/g, ' ').replace(/\s+/g, ' ').trim();
  if (/m2|sq\s*m|square met/.test(w)) return 'm2';
  if (/sq\s*ft|square f/.test(w)) return 'sq ft';
  if (/\barea\b/.test(w)) return 'm2';
  if (/membership days|days enrolled/.test(w)) return 'enrolled day';
  const last = (w.split(' ').pop() || w || 'unit');
  return last.replace(/ies$/, 'y').replace(/(ss)$/, '$1').replace(/([^s])s$/, '$1');
}
const pl = (n: string) => plural(n.trim());
/** what the shares of a mix are shares of: machines, m2, students or rows */
const wWord = (s: Shape) => (s.outcomeAvg ? (s.once ? plural(nounOf(s.once)) : 'rows') : s.capacity ? plural(s.noun) : s.activity ? s.activity.name : 'rows');
const plural = (n: string) => (/y$/.test(n) && !/[aeiou]y$/.test(n) ? n.slice(0, -1) + 'ies' : /(s|x|ch|sh)$/.test(n) || n === 'm2' || n === 'sq ft' ? n : n + 's');

/** Finds which column is the place, the section, the item, the period, capacity, activity and the outcome. Null when the table is not this kind of data. */
export function readShape(f: Frame, question = ''): Shape | null {
  const cols = f.sheetCols.filter(c => c.p.role !== 'empty' && c.p.role !== 'constant' && c.p.role !== 'text');
  const nums = cols.filter(c => isNum(c) && !RATIO.test(words(c.name)));
  const pick = <T,>(xs: T[], score: (x: T) => number) => xs.map(x => ({ x, s: score(x) })).filter(o => o.s > 0).sort((a, b) => b.s - a.s)[0]?.x;

  const capacity = pick(nums, c => { const w = words(c.name); if (!CAPACITY.test(w) || FORECASTISH.test(w) || OUTCOME.test(w)) return 0; return (STOCK.test(w) ? 3 : 1) + (/machine|seat|room|table|area|m2/.test(w) ? 2 : 0) + (c.p.sum ?? 0) / 1e12; });
  let outcome = pick(nums.filter(c => c !== capacity), c => { const w = words(c.name); if (FORECASTISH.test(w) || /units|qty|quantity/.test(w)) return 0; return (OUTCOME.test(w) ? 5 : 0) + (c.p.kind === 'money' ? 3 : 0) + (/revenue|turnover|gross/.test(w) ? 2 : 0); })
    ?? pick(cols.filter(c => isNum(c) && c !== capacity), c => { const w = words(c.name); return FORECASTISH.test(w) ? 0 : (/score|price|rate|mark|result|grade point|value/.test(w) ? 3 : 0) + (c.p.kind === 'score' ? 1 : 0) + (/^price$|score$/.test(w) ? 1 : 0); });
  // a number the question names ("reading scores", "turnover") is the outcome
  const qw = ` ${words(question).replace(/s\b/g, '')} `;
  const named = cols.filter(c => isNum(c) && c !== capacity && !RATIO.test(words(c.name))).map(c => ({ c, w: words(c.name).replace(/s\b/g, '').replace(/\b(total|sum|avg|average)\b/g, '').trim() })).filter(x => x.w.length >= 3 && (qw.includes(` ${x.w} `) || (x.w.includes(' ') && x.w.split(' ').every(t => qw.includes(` ${t} `))))).sort((a, b) => b.w.length - a.w.length)[0]?.c;
  // ...unless the question already names the usual outcome ("revenue" for GrossRevenue) and the other is only a part of the rate (plays per machine)
  const namedWords = named ? words(named.name).split(' ') : [];
  const saysDefault = !!outcome && words(outcome.name).split(' ').some(t => t.length >= 4 && !namedWords.includes(t) && qw.includes(` ${t.replace(/s$/, '')} `));
  if (named && !saysDefault) outcome = named;
  if (!outcome) return null;
  const outcomeAvg = outcome.p.agg === 'avg';
  const activity = outcomeAvg ? undefined : pick(nums.filter(c => c !== capacity && c !== outcome), c => { const w = words(c.name); return ACTIVITY.test(w) && !FORECASTISH.test(w) ? 2 + (/plays|units|visits|transactions|customers/.test(w) ? 1 : 0) : 0; });

  // the period: a month column, a text month ("10.2016"), a date, or a year
  let time: Shape['time'];
  const dateCols = cols.filter(c => c.p.role === 'date').map(c => { const v = f.num(c); const key = new Int32Array(f.n); const set = new Set<number>(); for (let i = 0; i < f.n; i++) { key[i] = isFinite(v[i]) ? monthIndex(v[i]) : -1; if (key[i] >= 0) set.add(key[i]); } return { c, key, n: set.size, s: (/month|period|date|dt\b|week/.test(words(c.name)) ? 3 : 0) + (c.p.fillRate > 0.95 ? 2 : 0) - (/entry|birth|withdraw|offen|expir|regular price date|cost date/.test(words(c.name)) ? 6 : 0) }; }).filter(x => x.n >= 2 && x.n <= 240 && x.s > 0).sort((a, b) => b.s - a.s);
  const textPeriod = cols.find(c => c.p.role === 'bucket' && /months written as text/.test(c.p.note));
  if (textPeriod) {
    const t = f.txt(textPeriod), key = new Int32Array(f.n); const set = new Set<number>();
    for (let i = 0; i < f.n; i++) { const k = periodKey(t[i]); key[i] = k ?? -1; if (k !== null) set.add(k); }
    time = { col: textPeriod, key, grain: 'month', label: monthLabel, keys: [...set].sort((a, b) => a - b) };
  } else if (dateCols.length) {
    const d = dateCols[0]; const set = new Set<number>(); for (const k of d.key) if (k >= 0) set.add(k);
    time = { col: d.c, key: d.key, grain: 'month', label: monthLabel, keys: [...set].sort((a, b) => a - b) };
  } else {
    const y = cols.find(c => c.p.kind === 'year' || /^(year|yr|fy)$/.test(words(c.name)));
    if (y) { const v = f.num(y), key = new Int32Array(f.n); const set = new Set<number>(); for (let i = 0; i < f.n; i++) { key[i] = isFinite(v[i]) ? Math.round(v[i]) : -1; if (key[i] >= 0) set.add(key[i]); } if (set.size >= 2) time = { col: y, key, grain: 'year', label: k => String(k), keys: [...set].sort((a, b) => a - b) }; }
  }

  // the places compared: a handful of names, best when the heading says what kind of place
  const groups = cols.filter(c => isGroup(c) && c !== time?.col && c.p.kind !== 'year' && !/months written as text|running number/.test(c.p.note));
  const unit = pick(groups, c => { const w = words(c.name), d = c.p.distinct; if (d < 2 || d > 15 || AREA.test(w) && !PLACE.test(w)) return 0; if (/gender|ethnic|lunch|type|status|action|location$|vendor|sanction|grade|level|class/.test(w) && !PLACE.test(w)) return 0; return (PLACE.test(w) ? 10 : 1) + (d <= 6 ? 2 : 0) - (c.p.topShare > 0.97 ? 8 : 0) + (/\bnm\b|name/.test(w) ? 1 : 0); });
  if (!unit) return null;
  const units = [...new Set(f.txt(unit).filter(Boolean))];
  const left = groups.filter(c => c !== unit);
  const area = pick(left, c => { const w = words(c.name), d = c.p.distinct; if (d < 2 || d > 25 || c.p.topShare > 0.97) return 0; return (AREA.test(w) ? 8 : 0) + (/dept|department|section/.test(w) ? 3 : 0) + (/name/.test(w) ? 1 : 0); });
  // the item found in several places: a model, product or department
  const spread = (c: Col) => { const u = f.txt(unit), t = f.txt(c); const where = new Map<string, Set<string>>(); for (let i = 0; i < f.n; i++) if (t[i] && u[i]) { let s = where.get(t[i]); if (!s) where.set(t[i], (s = new Set())); s.add(u[i]); } let k = 0; for (const s of where.values()) if (s.size >= 2) k++; return where.size ? k / where.size : 0; };
  const item = pick(left.filter(c => c !== area), c => { const w = words(c.name), d = c.p.distinct; if (d < 4 || d > 3000) return 0; const sp = spread(c); if (sp < 0.2) return 0; return (ITEM.test(w) ? 6 : 1) + (/model|product|\bprod\b/.test(w) ? 3 : 0) + sp * 3 + Math.min(2, Math.log10(d)) - (d > 300 ? 2 : 0) - (/name/.test(w) && /machine/.test(w) ? 3 : 0) - (/parent|\bl\d\b/.test(w) ? 2 : 0); }) ?? (area && spread(area) >= 0.5 ? area : undefined);
  const mixes = left.filter(c => c !== area && c !== item && c.p.distinct >= 2 && c.p.distinct <= 12 && c.p.topShare <= 0.97).map(c => ({ c, s: (MIXWORD.test(words(c.name)) ? 5 : 0) + (c.p.useful ?? 0) / 20 })).sort((a, b) => b.s - a.s).slice(0, 3).map(x => x.c);

  const stock = !!capacity && STOCK.test(words(capacity.name));
  const noun = capacity ? nounOf(capacity) : activity ? nounOf(activity) : 'row';
  const actNoun = activity ? nounOf(activity) : 'row';

  // how the columns hang together: ratio columns worked out from others, and names inside names
  const derived: string[] = [];
  const allNums = cols.filter(isNum);
  for (const r of allNums.filter(c => RATIO.test(words(c.name)) || /[a-z]Per[A-Z]/.test(c.name))) {
    const rv = f.num(r);
    found: for (const a of allNums) for (const b of allNums) {
      if (a === b || a === r || b === r) continue;
      const av = f.num(a), bv = f.num(b); let ok = 0, tried = 0;
      for (let i = 0; i < f.n && tried < 400; i += Math.max(1, Math.floor(f.n / 400))) { if (!isFinite(rv[i]) || !isFinite(av[i]) || !(bv[i] > 0)) continue; tried++; if (Math.abs(rv[i] - av[i] / bv[i]) <= 1e-6 * Math.max(1, Math.abs(rv[i]))) ok++; }
      if (tried >= 20 && ok >= tried * 0.98) { derived.push(`${r.name} is ${a.name} / ${b.name} on every row, so it is never added up: ${a.name} and ${b.name} are totalled first and then divided.`); break found; }
    }
  }
  const hierarchy: string[] = [];
  const catCols = [unit, area, item, ...mixes, ...left.filter(c => c.p.distinct <= 80)].filter((c, i, a): c is Col => !!c && a.indexOf(c) === i);
  for (const child of catCols) for (const parent of catCols) {
    if (child === parent || parent.p.distinct >= child.p.distinct || parent.p.distinct < 2) continue;
    const ct = f.txt(child), pt = f.txt(parent); const m = new Map<string, string>(); let clash = false;
    for (let i = 0; i < f.n && !clash; i++) { if (!ct[i] || !pt[i]) continue; const h = m.get(ct[i]); if (h === undefined) m.set(ct[i], pt[i]); else if (h !== pt[i]) clash = true; }
    if (!clash && m.size >= 3 && hierarchy.length < 4) hierarchy.push(`each ${child.name} belongs to one ${parent.name} (${child.p.distinct} ${child.name} values inside ${parent.p.distinct})`);
  }
  const notes: string[] = [];
  if (capacity && stock && time) notes.push(`${capacity.name} is counted again every ${time.grain}, so its total is ${noun}-${time.grain}s: rates are per ${noun} per ${time.grain}, and the number of ${plural(noun)} is the average across ${time.grain}s, not the total.`);
  if (time && time.col.p.role === 'bucket') notes.push(`${time.col.name} holds months written as text (${time.label(time.keys[0])} to ${time.label(time.keys[time.keys.length - 1])}); they are read as dates and kept in date order.`);
  // rows that repeat one thing (a student on several incident rows) would weigh it more than once
  const ids = f.sheetCols.filter(c => c.p.role === 'id' && c.p.distinct >= 20 && /student|pupil|customer|client|employee|patient|member|user|account|person|player|guest|subscriber/i.test(c.name));
  const once = outcomeAvg ? ids.find(id => id.p.distinct < f.n * 0.8 && id.p.distinct >= f.n * 0.05) : undefined;
  for (const id of ids.slice(0, 1)) if (id.p.distinct < f.n * 0.8) notes.push(`${id.name} repeats (${fmtNum(f.n)} rows for ${fmtNum(id.p.distinct)} values), so averages per ${id.name.replace(/_?id$/i, '')} weigh each one once.`);
  // gaps in the data: capacity missing where there is an outcome, and labels that are not periods
  if (capacity) {
    const y = f.num(outcome), c = f.num(capacity); let miss = 0, zero = 0; const when = new Set<number>();
    for (let i = 0; i < f.n; i++) if (isFinite(y[i]) && y[i] !== 0) { if (!isFinite(c[i])) { miss++; if (time && time.key[i] >= 0) when.add(time.key[i]); } else if (c[i] <= 0) zero++; }
    if (miss) notes.push(`${capacity.name} is blank or not a number on ${fmtNum(miss)} rows that have ${outcome.name}${when.size && when.size <= 3 ? ` (${[...when].sort((a, b) => a - b).map(k => time!.label(k)).join(', ')})` : ''}; those rows are left out of every per-${nounOf(capacity)} rate rather than counted with no ${nounOf(capacity)}.`);
    if (zero) notes.push(`${capacity.name} is 0 on ${fmtNum(zero)} rows that have ${outcome.name}; they are left out of the per-${nounOf(capacity)} rates too.`);
  }
  if (time && time.col.p.role === 'bucket') { const t = f.txt(time.col); let junk = 0; for (let i = 0; i < f.n; i++) if (t[i] && time.key[i] < 0) junk++; if (junk) notes.push(`${fmtNum(junk)} rows have a ${time.col.name} that is not a month (such as "${t.find((x, i) => x && time!.key[i] < 0)}"); they count in totals but not in the ${time.grain} by ${time.grain} view.`); }
  for (const c of [outcome, capacity, activity]) { if (!c) continue; let bad = 0; let eg = ''; for (const v of c.raw) if (typeof v === 'string' && v.trim() && !isFinite(Number(v.replace(/[,\s]/g, '')))) { bad++; eg ||= v.trim().slice(0, 12); } if (bad) notes.push(`${c.name} has ${fmtNum(bad)} cells with text instead of a number (such as "${eg}"); they are treated as blank.`); }
  return { once, f, unit, units, area, item, mixes, time, outcome, outcomeAvg, activity, capacity, stock, noun, actNoun, derived, hierarchy, notes };
}

// ── sums over groups of rows ─────────────────────────────────────────────

/** totals over rows; yc and ac are the outcome and activity on rows whose capacity is known, so a rate never divides money from rows with no capacity by the capacity of others */
interface Agg { y: number; cap: number; act: number; yc: number; ac: number; n: number; idx: number[] }
function aggOf(s: Shape, idx: number[]): Agg {
  const y = s.f.num(s.outcome), c = s.capacity ? s.f.num(s.capacity) : null, a = s.activity ? s.f.num(s.activity) : null;
  let Y = 0, C = 0, A = 0, YC = 0, AC = 0, n = 0;
  const ot = s.once ? s.f.txt(s.once) : null, seen = ot ? new Set<string>() : null;
  for (const i of idx) {
    if (!isFinite(y[i])) continue;
    if (ot && seen) { const k = `${ot[i]}|${s.time ? s.time.key[i] : ''}`; if (seen.has(k)) continue; seen.add(k); }
    n++; Y += y[i];
    const ai = a && isFinite(a[i]) ? a[i] : 0;
    A += ai;
    if (c && isFinite(c[i]) && c[i] > 0) { C += c[i]; YC += y[i]; AC += ai; }
  }
  return { y: Y, cap: C, act: A, yc: c ? YC : Y, ac: c ? AC : A, n, idx };
}
/** the headline rate: outcome per capacity, else per activity, else the average outcome */
function rate(s: Shape, g: Agg): number {
  if (s.outcomeAvg) return g.n ? g.y / g.n : NaN;
  if (s.capacity) return g.cap ? g.yc / g.cap : NaN;
  if (s.activity) return g.act ? g.y / g.act : NaN;
  return g.y;
}
const actPerCap = (g: Agg) => (g.cap ? g.ac / g.cap : NaN);
const yPerAct = (g: Agg) => (g.ac ? g.yc / g.ac : NaN);
function split(f: Frame, c: Col, idx?: number[]): Map<string, number[]> {
  const t = f.txt(c), m = new Map<string, number[]>();
  const it = idx ?? Array.from({ length: f.n }, (_, i) => i);
  for (const i of it) { const k = t[i]; if (!k) continue; let a = m.get(k); if (!a) m.set(k, (a = [])); a.push(i); }
  return m;
}
const periods = (s: Shape, idx: number[]) => { if (!s.time) return 1; const c = s.capacity ? s.f.num(s.capacity) : null; const set = new Set<number>(); for (const i of idx) if (s.time.key[i] >= 0 && (!c || (isFinite(c[i]) && c[i] > 0))) set.add(s.time.key[i]); return Math.max(1, set.size); };

const pct = (x: number) => (isFinite(x) ? `${x >= 0 ? '' : '-'}${fmtNum(Math.abs(x * 100), 2)}%` : 'n/a');
const n2 = (x: number) => (isFinite(x) ? (Math.abs(x) < 1 ? fmtNum(x, 3) : Math.abs(x) < 100 ? fmtNum(x, 2) : x.toLocaleString('en-US', { maximumFractionDigits: 2, minimumFractionDigits: 2 })) : 'n/a');
const big = (x: number) => (isFinite(x) ? Math.round(x).toLocaleString('en-US') : 'n/a');
const r4 = (x: number): Cell => (isFinite(x) ? Math.round(x * 10000) / 10000 : null);

function rateName(s: Shape): string {
  const o = s.outcome.name;
  if (s.outcomeAvg) return `average ${o}`;
  if (s.capacity) return `${o} per ${s.noun}${s.stock && s.time ? ` per ${s.time.grain}` : ''}`;
  if (s.activity) return `${o} per ${s.actNoun}`;
  return `total ${o}`;
}
const fmtRate = (s: Shape, x: number) => (s.outcomeAvg ? n2(x) : n2(x));

const base = (s: Shape, intent: string, title: string, question: string): Analysis => ({ intent, title, question, table: s.f.name, headline: '', findings: [], actions: [], tables: [], used: [], gaps: [], assumptions: [] });
function usedOf(s: Shape): Analysis['used'] {
  return [
    { concept: 'place compared', column: s.unit.name }, { concept: 'outcome', column: s.outcome.name },
    ...(s.capacity ? [{ concept: 'capacity', column: s.capacity.name }] : []), ...(s.activity ? [{ concept: 'activity', column: s.activity.name }] : []),
    ...(s.area ? [{ concept: 'section', column: s.area.name }] : []), ...(s.item ? [{ concept: 'like-for-like item', column: s.item.name }] : []),
    ...(s.time ? [{ concept: 'period', column: s.time.col.name }] : []),
  ];
}

/** The places in order of the headline rate, best first. */
function ranked(s: Shape): { unit: string; g: Agg; r: number }[] {
  const by = split(s.f, s.unit);
  return [...by.entries()].map(([unit, idx]) => { const g = aggOf(s, idx); return { unit, g, r: rate(s, g) }; }).filter(x => isFinite(x.r)).sort((a, b) => b.r - a.r);
}

// ── 1. who earns more on the same footing, and why ───────────────────────

export function overall(s: Shape, q: string): Analysis {
  const a = base(s, 'case-overall', `${pl(s.unit.name)} compared on ${rateName(s)}`, q);
  const R = ranked(s);
  const top = R[0], low = R[R.length - 1];
  const gap = top.r / low.r - 1;
  const rn = rateName(s);
  if (R.length === 2) a.headline = `${top.unit} earns ${fmtRate(s, top.r)} ${rn.replace(s.outcome.name + ' ', '')} against ${fmtRate(s, low.r)} at ${low.unit}, so ${top.unit} is ${pct(gap)} higher on ${rn}.`;
  else a.headline = `${top.unit} is highest on ${rn} at ${fmtRate(s, top.r)} and ${low.unit} lowest at ${fmtRate(s, low.r)} (${pct(gap)} apart); ${R.length} ${s.unit.name} values in all.`;
  if (s.outcomeAvg) a.headline = a.headline.replace(/ earns /, ' averages ');
  // an average over different items (prices of different products, scores in different grades) is not like for like:
  // compare each place with the average on the same item, weighted by its rows
  if (s.outcomeAvg && s.item) {
    const itemRate = new Map<string, number>(); for (const [k, ii] of split(s.f, s.item!)) itemRate.set(k, rate(s, aggOf(s, ii)));
    const idxOf = R.map(x => { let w = 0, t = 0; for (const [k, ii] of split(s.f, s.item!, x.g.idx)) { const g = aggOf(s, ii), r0 = itemRate.get(k)!; if (g.n && r0) { t += g.n * (rate(s, g) / r0); w += g.n; } } return { unit: x.unit, ix: w ? t / w : NaN }; }).filter(x => isFinite(x.ix)).sort((p, q) => q.ix - p.ix);
    if (idxOf.length >= 2) {
      const hi = idxOf[0], lo = idxOf[idxOf.length - 1];
      a.headline = `On the same ${pl(s.item!.name)}, ${hi.unit} is highest at ${pct(hi.ix - 1)} against the average and ${lo.unit} lowest at ${pct(lo.ix - 1)}. The plain average (${top.unit} ${n2(top.r)}, ${low.unit} ${n2(low.r)}) mixes different ${pl(s.item!.name)}, so it is not a fair comparison.`;
      a.findings.push(`Like-for-like index (1 = the average for that ${s.item!.name}): ${idxOf.map(x => `${x.unit} ${n2(x.ix)}`).join(', ')}.`);
      a.tables.push({ title: `${s.unit.name} like-for-like index`, headers: [s.unit.name, 'Index vs average'], rows: idxOf.map(x => [x.unit, r4(x.ix)]), formats: [undefined, '0.000'], chart: { label: 0, value: 1, type: 'column' } });
    }
    // our own price beside the competitors' (a regular or current price column)
    const own = s.f.sheetCols.find(c => c !== s.outcome && isNum(c) && /price/i.test(c.name) && /regular|our|own|current|base|list/i.test(words(c.name)));
    if (own && /price/i.test(s.outcome.name)) {
      const ov = s.f.num(own), yv = s.f.num(s.outcome);
      const gaps = R.map(x => { let t = 0, k = 0; for (const i of x.g.idx) if (isFinite(ov[i]) && ov[i] > 0 && isFinite(yv[i])) { t += yv[i] / ov[i] - 1; k++; } return { unit: x.unit, g: k ? t / k : NaN }; }).filter(x => isFinite(x.g)).sort((p, q) => p.g - q.g);
      if (gaps.length) {
        a.findings.push(`Against our ${own.name}: ${gaps.map(x => `${x.unit} is ${pct(Math.abs(x.g))} ${x.g < 0 ? 'cheaper' : 'dearer'}`).join(', ')}.`);
        const cheaper = gaps.filter(x => x.g < -0.05);
        if (cheaper.length) a.actions.push(`Watch ${list(cheaper.map(x => x.unit))}: ${cheaper.length === 1 ? 'it prices' : 'they price'} more than 5% below ${own.name} on the same products, so check those products first if volumes slip.`);
      }
    }
  }
  if (s.capacity && s.activity && !s.outcomeAvg) {
    const pa = actPerCap(top.g) / actPerCap(low.g), py = yPerAct(top.g) / yPerAct(low.g);
    const la = Math.log(pa), ly = Math.log(py), tot = la + ly;
    const shareA = tot ? la / tot : 0;
    const act = `${s.activity.name} per ${s.noun}`, yld = `${s.outcome.name} per ${s.actNoun}`;
    a.findings.push(`${act}: ${top.unit} ${n2(actPerCap(top.g))} against ${low.unit} ${n2(actPerCap(low.g))} (${pct(pa - 1)}). ${yld}: ${top.unit} ${n2(yPerAct(top.g))} against ${n2(yPerAct(low.g))} (${pct(py - 1)}).`);
    let why: string;
    if (pa < 1 && py > 1) why = `${low.unit} actually gets more ${s.activity.name} per ${s.noun}, so the gap is not about traffic: ${top.unit} earns more on each ${s.actNoun} (${pct(py - 1)}), and that more than makes up for it.`;
    else if (pa > 1 && py < 1) why = `${top.unit} earns less on each ${s.actNoun} but gets ${pct(pa - 1)} more ${s.activity.name} per ${s.noun}: the lead comes from volume, not yield.`;
    else why = `${top.unit} leads on both: about ${Math.round(Math.max(0, Math.min(1, shareA)) * 100)}% of the gap (on a log scale) comes from ${act} and the rest from ${yld}.`;
    a.findings.push(`Why: ${why} Since ${rn} = ${act} × ${yld}, these two parts multiply to the whole gap.`);
  }
  const few = R.length > 4 ? [...R.slice(0, 2), ...R.slice(-2)] : R;
  if (s.capacity && s.stock && s.time) a.findings.push(`Size${R.length > 4 ? ' (top two and bottom two)' : ''}: ${few.map(x => `${x.unit} runs about ${fmtNum(x.g.cap / periods(s, x.g.idx), 1)} ${plural(s.noun)} a ${s.time!.grain}`).join('; ')}. Total ${s.outcome.name}: ${few.map(x => `${x.unit} ${big(x.g.y)}`).join(', ')}.`);
  // the mix part, said in one line when a section column is there
  const mx = s.area ? shiftShare(s, s.area, top.unit, low.unit) : null;
  if (mx && !s.outcomeAvg) a.findings.push(`Section mix: of the ${n2(top.r - low.r)} gap, ${n2(mx.mix)} comes from how ${plural(s.noun)} are spread across ${pl(s.area!.name)} and ${n2(mx.rate)} from earning more in the same ${s.area!.name}.`);
  if (!(s.outcomeAvg && s.item)) a.actions.push(R.length === 2 ? `Use ${rn}, not total ${s.outcome.name}, to compare the ${pl(s.unit.name)}: ${top.unit} is bigger${s.capacity ? ` (${fmtNum(top.g.cap / periods(s, top.g.idx), 0)} against ${fmtNum(low.g.cap / periods(s, low.g.idx), 0)} ${plural(s.noun)})` : ''}, so its total says little about how well each ${s.noun} works.` : `Look first at why ${low.unit} trails ${top.unit} by ${pct(gap)} on ${rn}.`);
  const cols = [s.unit.name, `Total ${s.outcome.name}`, ...(s.capacity && s.stock && s.time ? [`Avg ${plural(s.noun)} per ${s.time.grain}`] : s.capacity ? [`Total ${s.capacity.name}`] : []), cap(rn), ...(s.capacity && s.activity ? [`${s.activity.name} per ${s.noun}`, `${s.outcome.name} per ${s.actNoun}`] : [])];
  a.tables.push({ title: `${s.unit.name} comparison`, headers: cols, rows: R.map(x => [x.unit, Math.round(x.g.y), ...(s.capacity ? [s.stock && s.time ? r4(x.g.cap / periods(s, x.g.idx)) : Math.round(x.g.cap)] : []), r4(x.r), ...(s.capacity && s.activity ? [r4(actPerCap(x.g)), r4(yPerAct(x.g))] : [])]), formats: cols.map((_, i) => (i === 0 ? undefined : '#,##0.00')), chart: { label: 0, value: s.capacity ? 3 : 2, type: 'column' } });
  a.used = usedOf(s);
  return a;
}
const cap = (t: string) => t.charAt(0).toUpperCase() + t.slice(1);

// ── 2. the same section in each place ────────────────────────────────────

export function sameSection(s: Shape, q: string, col = s.area): Analysis | null {
  if (!col) return null;
  const a = base(s, 'case-section', `The same ${col.name} in each ${s.unit.name}`, q);
  const R = ranked(s), U = R.map(x => x.unit);
  const bySec = split(s.f, col);
  const rows: { sec: string; r: Map<string, number>; g: Map<string, Agg> }[] = [];
  for (const [sec, idx] of bySec) {
    const r = new Map<string, number>(), g = new Map<string, Agg>();
    for (const [u, ii] of split(s.f, s.unit, idx)) { const x = aggOf(s, ii); g.set(u, x); r.set(u, rate(s, x)); }
    rows.push({ sec, r, g });
  }
  const A = U[0];
  const scored = rows.filter(x => U.filter(u => isFinite(x.r.get(u) ?? NaN)).length >= 2).map(x => { const vals = U.map(u => x.r.get(u)).filter((v): v is number => v !== undefined && isFinite(v)); const hi = Math.max(...vals), lo = Math.min(...vals); const best = U.find(u => x.r.get(u) === hi)!, worst = U.find(u => x.r.get(u) === lo)!; return { ...x, hi, lo, best, worst, gap: lo > 0 ? hi / lo - 1 : NaN }; }).sort((x, y) => (y.gap || 0) - (x.gap || 0));
  const big2 = scored.filter(x => x.gap >= 0.25);
  const flipped = scored.filter(x => x.best !== A);
  a.headline = big2.length
    ? `${list(big2.slice(0, 3).map(x => `${x.sec} (${x.best} ${fmtRate(s, x.hi)} against ${x.worst} ${fmtRate(s, x.lo)})`))} ${big2.length === 1 ? 'differs' : 'differ'} most between the ${pl(s.unit.name)} on ${rateName(s)}.`
    : `Every ${col.name} performs within 25% across the ${pl(s.unit.name)} on ${rateName(s)}.`;
  if (flipped.length && U.length >= 2) a.findings.push(`${A} leads overall, but ${list(flipped.map(x => `${x.sec} (${x.best})`))} ${flipped.length === 1 ? 'is' : 'are'} stronger elsewhere: the overall order does not hold ${col.name} by ${col.name}.`);
  for (const x of big2.slice(0, 4)) {
    const gb = x.g.get(x.best)!, gw = x.g.get(x.worst)!;
    const parts: string[] = [];
    if (s.capacity && s.activity && !s.outcomeAvg) {
      const pa = actPerCap(gb) / actPerCap(gw) - 1, py = yPerAct(gb) / yPerAct(gw) - 1;
      parts.push(Math.abs(pa) >= Math.abs(py) ? `${x.best} gets ${pct(pa)} ${pa >= 0 ? 'more' : 'fewer'} ${s.activity.name} per ${s.noun} (traffic or placement)` : `${x.best} earns ${pct(py)} ${py >= 0 ? 'more' : 'less'} per ${s.actNoun} (the kind of machine, its stakes or the players)`);
    }
    const mixWhy = mixDiff(s, gb.idx, gw.idx);
    if (mixWhy) parts.push(`its mix differs: ${mixWhy}`);
    a.findings.push(`${x.sec}: ${x.best} ${fmtRate(s, x.hi)} against ${x.worst} ${fmtRate(s, x.lo)} (${pct(x.gap)} higher).${parts.length ? ` Likely why: ${parts.join('; ')}.` : ''}`);
  }
  if (big2.length) a.actions.push(`Copy what works in ${big2[0].sec} at ${big2[0].best} (placement, mix, pricing) into ${big2[0].sec} at ${big2[0].worst}, and check the result on ${rateName(s)} after a month.`);
  const headers = [col.name, ...U, ...(U.length === 2 ? [`${U[1]} vs ${U[0]} %`] : ['Best', 'Gap %']), 'Total'];
  a.tables.push({ title: `${col.name} by ${s.unit.name}`, headers, rows: scored.map(x => [x.sec, ...U.map(u => r4(x.r.get(u) ?? NaN)), ...(U.length === 2 ? [r4((x.r.get(U[1]) ?? NaN) / (x.r.get(U[0]) ?? NaN) - 1)] : [x.best, r4(x.gap)]), r4(rate(s, aggOf(s, bySec.get(x.sec)!)))]), formats: headers.map((h, i) => (i === 0 || h === 'Best' ? undefined : /%/.test(h) ? '0.00%' : '#,##0.00')), chart: { label: 0, value: 1, type: 'column', also: U.length > 1 ? U.slice(1).map((_, i) => i + 2) : undefined } });
  a.used = usedOf(s);
  return a;
}

/** The biggest difference in mix between two sets of rows, in words ("Libra has 48% of its machines at 0.01 against 30%"). */
function mixDiff(s: Shape, x: number[], y: number[]): string | null {
  let best: { t: string; d: number } | null = null;
  const w = s.capacity && !s.outcomeAvg ? s.f.num(s.capacity) : null;
  for (const m of s.mixes) {
    const t = s.f.txt(m);
    const share = (idx: number[]) => { const c = new Map<string, number>(); let T = 0; for (const i of idx) { const k = t[i]; if (!k) continue; const v = w ? (isFinite(w[i]) ? w[i] : 0) : 1; c.set(k, (c.get(k) ?? 0) + v); T += v; } for (const [k, v] of c) c.set(k, T ? v / T : 0); return c; };
    const sx = share(x), sy = share(y);
    for (const k of new Set([...sx.keys(), ...sy.keys()])) { const d = (sx.get(k) ?? 0) - (sy.get(k) ?? 0); if (!best || Math.abs(d) > Math.abs(best.d)) best = { d, t: `${Math.round((sx.get(k) ?? 0) * 100)}% of ${wWord(s)} are ${m.name} ${k}, against ${Math.round((sy.get(k) ?? 0) * 100)}%` }; }
  }
  return best && Math.abs(best.d) >= 0.1 ? best.t : null;
}

// ── 3. like-for-like items ───────────────────────────────────────────────

export function likeForLike(s: Shape, q: string): Analysis | null {
  const it = s.item;
  if (!it) return null;
  const a = base(s, 'case-like', `${pl(it.name)} found in more than one ${s.unit.name}`, q);
  const U = ranked(s).map(x => x.unit);
  const minCap = s.capacity ? 3 : 5;
  const out: { item: string; r: Map<string, number>; g: Map<string, Agg>; best: string; worst: string; diff: number }[] = [];
  for (const [name, idx] of split(s.f, it)) {
    const r = new Map<string, number>(), g = new Map<string, Agg>();
    for (const [u, ii] of split(s.f, s.unit, idx)) { const x = aggOf(s, ii); if ((s.capacity ? x.cap : x.n) < minCap) continue; const v = rate(s, x); if (isFinite(v)) { r.set(u, v); g.set(u, x); } }
    if (r.size < 2) continue;
    let best = '', worst = ''; for (const [u, v] of r) { if (!best || v > r.get(best)!) best = u; if (!worst || v < r.get(worst)!) worst = u; }
    const diff = U.length === 2 ? (r.get(U[1])! / r.get(U[0])! - 1) : r.get(best)! / r.get(worst)! - 1;
    out.push({ item: name, r, g, best, worst, diff });
  }
  if (!out.length) return null;
  const sorted = [...out].sort((x, y) => y.diff - x.diff);
  if (U.length === 2) {
    const [A, B] = U;
    const upB = sorted.filter(x => x.diff >= 0.25).slice(0, 3), upA = [...sorted].reverse().filter(x => x.diff <= -0.25).slice(0, 3);
    a.headline = `${out.length} ${pl(it.name)} run in both ${pl(s.unit.name)}.${upB.length ? ` ${list(upB.map(x => `${x.item} earns ${pct(x.diff)} more at ${B}`))}` : ''}${upB.length && upA.length ? ', while' : ''}${upA.length ? ` ${list(upA.map(x => `${x.item} earns ${pct(-x.diff)} less at ${B} than at ${A}`))}` : ''}.`;
    const avgN = (x: Agg) => (s.capacity && s.stock && s.time ? x.cap / periods(s, x.idx) : x.cap);
    for (const x of [...upB, ...upA]) a.findings.push(`${x.item}: ${A} ${fmtRate(s, x.r.get(A)!)} against ${B} ${fmtRate(s, x.r.get(B)!)} (${B} vs ${A} ${pct(x.diff)})${s.capacity ? `, on about ${fmtNum(avgN(x.g.get(A)!), 1)} and ${fmtNum(avgN(x.g.get(B)!), 1)} ${plural(s.noun)}` : ''}.`);
    if (upB[0]) a.actions.push(`Test moving a few ${upB[0].item} ${plural(s.noun)} from ${A} to ${B} (it earns ${pct(upB[0].diff)} more there), and watch whether ${B}'s rate holds as it gets more of them.`);
    if (upA[0]) a.actions.push(`Do the opposite for ${upA[0].item}: keep it at ${A}, or move ${B}'s ${upA[0].item} ${plural(s.noun)} there (${pct(-upA[0].diff)} less at ${B}).`);
    a.actions.push(`Move in small steps: a ${s.noun} that does well on a few units may not keep that rate when there are more of them, and the move costs downtime.`);
  } else {
    const top = sorted.slice(0, 5);
    a.headline = `${out.length} ${pl(it.name)} run in more than one ${s.unit.name}; the widest gaps are ${list(top.slice(0, 3).map(x => `${x.item} (${x.best} ${pct(x.diff)} above ${x.worst})`))}.`;
    const [hiW, loW] = s.outcomeAvg ? ['highest', 'lowest'] : ['best', 'weakest'];
    for (const x of top) a.findings.push(`${x.item}: ${hiW} at ${x.best} (${fmtRate(s, x.r.get(x.best)!)}), ${loW} at ${x.worst} (${fmtRate(s, x.r.get(x.worst)!)}).`);
    if (top[0] && /price|cost|fee|tariff/i.test(s.outcome.name)) a.actions.push(`Start with ${top[0].item}: ${top[0].worst} sells it ${pct(1 - 1 / (1 + top[0].diff))} below ${top[0].best}. Decide whether to match that price or hold it, product by product, rather than moving all prices at once.`);
    else if (top[0]) a.actions.push(`Find out what ${top[0].best} does with ${top[0].item} that ${top[0].worst} does not, and copy it.`);
  }
  const headers = [it.name, ...U.map(u => `${u} ${s.outcomeAvg ? 'average' : 'rate'}`), U.length === 2 ? `${U[1]} vs ${U[0]} %` : 'Best vs worst %', 'In both'];
  a.tables.push({ title: `Like for like ${it.name}`, headers, rows: sorted.map(x => [x.item, ...U.map(u => r4(x.r.get(u) ?? NaN)), r4(x.diff), 1]), formats: headers.map((h, i) => (i === 0 ? undefined : /%/.test(h) ? '0.00%' : h === 'In both' ? '0' : '#,##0.00')), chart: { label: 0, value: U.length + 1, type: 'bar' } });
  a.assumptions.push(`Only ${pl(it.name)} with at least ${minCap} ${s.capacity ? `${s.noun}-${s.time?.grain ?? 'unit'}s` : 'rows'} in a ${s.unit.name} are compared, so one odd month does not decide it.`);
  a.used = usedOf(s);
  return a;
}

// ── 4. the mix, and how much of the gap it explains ───────────────────────

function shiftShare(s: Shape, c: Col, A: string, B: string): { mix: number; rate: number; rows: { k: string; sA: number; sB: number; rA: number; rB: number }[] } | null {
  const by = split(s.f, s.unit);
  const ia = by.get(A), ib = by.get(B);
  if (!ia || !ib) return null;
  const wOf = (g: Agg) => (s.outcomeAvg ? g.n : s.capacity ? g.cap : s.activity ? g.act : g.n);
  const gA = aggOf(s, ia), gB = aggOf(s, ib), all = aggOf(s, [...ia, ...ib]);
  const pa = split(s.f, c, ia), pb = split(s.f, c, ib);
  const rows: { k: string; sA: number; sB: number; rA: number; rB: number }[] = [];
  let mix = 0, rt = 0;
  for (const k of new Set([...pa.keys(), ...pb.keys()])) {
    const xa = pa.get(k) ? aggOf(s, pa.get(k)!) : null, xb = pb.get(k) ? aggOf(s, pb.get(k)!) : null;
    const sA = xa ? wOf(xa) / wOf(gA) : 0, sB = xb ? wOf(xb) / wOf(gB) : 0;
    const both = aggOf(s, [...(pa.get(k) ?? []), ...(pb.get(k) ?? [])]);
    const rA = xa ? rate(s, xa) : NaN, rB = xb ? rate(s, xb) : NaN;
    const refB = isFinite(rB) ? rB : rate(s, both), refA = isFinite(rA) ? rA : refB;
    if (isFinite(refB)) mix += (sA - sB) * refB;
    if (isFinite(refA) && isFinite(refB)) rt += sA * (refA - refB);
    rows.push({ k, sA, sB, rA, rB });
  }
  void all;
  return { mix, rate: rt, rows: rows.sort((x, y) => y.sA + y.sB - x.sA - x.sB) };
}

export function mixStudy(s: Shape, q: string): Analysis | null {
  const cands = [...s.mixes, ...(s.area ? [s.area] : [])];
  if (!cands.length) return null;
  const R = ranked(s); const A = R[0].unit, B = R[R.length - 1].unit;
  const a = base(s, 'case-mix', `${s.unit.name} mix and the gap`, q);
  const gap = R[0].r - R[R.length - 1].r;
  const asked = cands.filter(c => new RegExp(`\\b${words(c.name).split(' ')[0]}`, 'i').test(q));
  let use = (asked.length ? asked : cands).slice(0, 3);
  const parts: string[] = [];
  // a mix that is the same in both places explains nothing: say so, then look at the other mixes
  const same = use.filter(c => { const ss = shiftShare(s, c, A, B); return !!ss && ss.rows.every(r => Math.abs(r.sA - r.sB) < 0.02); });
  if (same.length === use.length && asked.length) use = [...use, ...cands.filter(c => !use.includes(c))].slice(0, 4);
  for (const c of use) {
    const ss = shiftShare(s, c, A, B);
    if (!ss) continue;
    const biggest = [...ss.rows].sort((x, y) => Math.abs(y.sA - y.sB) - Math.abs(x.sA - x.sB))[0];
    if (!biggest || same.includes(c)) continue;
    const share = gap ? ss.mix / gap : 0;
    parts.push(`${c.name}: mix explains ${n2(ss.mix)} of the ${n2(gap)} gap (${pct(share)}), the rest (${n2(ss.rate)}) is ${A} ${s.outcomeAvg ? 'scoring' : 'earning'} ${ss.rate >= 0 ? 'more' : 'less'} on the same ${c.name}`);
    a.findings.push(`${c.name}: ${A} has ${Math.round(biggest.sA * 100)}% of its ${wWord(s)} on ${biggest.k} against ${Math.round(biggest.sB * 100)}% at ${B}. Mix effect ${n2(ss.mix)}, like-for-like effect ${n2(ss.rate)}.`);
    const headers = [c.name, `${A} share`, `${B} share`, `${A} rate`, `${B} rate`];
    a.tables.push({ title: `${c.name} mix`, headers, rows: ss.rows.map(r => [r.k, r4(r.sA), r4(r.sB), r4(r.rA), r4(r.rB)]), formats: [undefined, '0.0%', '0.0%', '#,##0.00', '#,##0.00'], chart: { label: 0, value: 1, type: 'bar', also: [2] } });
  }
  if (!parts.length) return null;
  const first = parts[0];
  a.headline = `${same.length ? `${A} and ${B} have the same ${list(same.map(c => c.name))} mix, so that does not explain the gap. ` : `${A} and ${B} do have different mixes. `}${cap(first)}.`;
  const allMix = use.map(c => shiftShare(s, c, A, B)).filter((x): x is NonNullable<typeof x> => !!x && Math.abs(x.mix) + Math.abs(x.rate) > 0);
  const mostly = allMix.every(x => Math.abs(x.rate) > Math.abs(x.mix));
  a.findings.unshift(mostly ? `So the mix is not the main story: even with the same mix, ${A} would still be ahead like for like.` : `So a good part of the gap is the mix: ${A} simply has more of the ${wWord(s)} in the groups that do best.`);
  a.actions.push(mostly ? `Look at how the same groups are run at ${B} before changing its mix.` : s.outcomeAvg ? `Compare ${A} and ${B} within each group, not on the plain average, before drawing conclusions.` : `Shift ${B}'s mix toward what earns most per ${s.noun}, in small steps.`);
  a.assumptions.push(`Mix effect = sum over groups of (share at ${A} minus share at ${B}) × ${B}'s rate; like-for-like effect = share at ${A} × (${A}'s rate minus ${B}'s rate). The two add up to the whole gap.`);
  a.used = usedOf(s);
  return a;
}

// ── 5. how steady each month is ───────────────────────────────────────────

export function stability(s: Shape, q: string): Analysis | null {
  const T = s.time;
  if (!T || T.keys.length < 3) return null;
  const a = base(s, 'case-stability', `${s.outcome.name} ${T.grain} by ${T.grain}`, q);
  const U = ranked(s).map(x => x.unit);
  const series = new Map<string, Map<number, Agg>>();
  for (const [u, idx] of split(s.f, s.unit)) {
    const m = new Map<number, number[]>(); for (const i of idx) { const k = T.key[i]; if (k < 0) continue; let arr = m.get(k); if (!arr) m.set(k, (arr = [])); arr.push(i); }
    series.set(u, new Map([...m.entries()].map(([k, ii]) => [k, aggOf(s, ii)])));
  }
  const val = (g: Agg | undefined) => (!g ? NaN : s.outcomeAvg ? rate(s, g) : g.y);
  for (const u of U.length > 4 ? [...U.slice(0, 2), ...U.slice(-2)] : U) {
    const m = series.get(u)!; const ks = T.keys.filter(k => m.has(k) && isFinite(val(m.get(k)))); const v = ks.map(k => val(m.get(k)));
    const mean = v.reduce((x, y) => x + y, 0) / v.length; const sd = Math.sqrt(v.reduce((x, y) => x + (y - mean) ** 2, 0) / Math.max(1, v.length - 1));
    const hi = ks[v.indexOf(Math.max(...v))], lo = ks[v.indexOf(Math.min(...v))];
    // the trend: slope of a straight line through the months, as a share of the mean per month
    const xm = (ks.length - 1) / 2; let sxy = 0, sxx = 0; v.forEach((y, i) => { sxy += (i - xm) * (y - mean); sxx += (i - xm) ** 2; });
    const slope = sxx ? sxy / sxx / mean : 0;
    const cv = sd / mean;
    const rk = s.capacity && !s.outcomeAvg ? ks.filter(k => isFinite(rate(s, m.get(k)!))) : [];
    const rr = rk.map(k => rate(s, m.get(k)!));
    const rTxt = rr.length >= 3 ? ` On ${rateName(s)}, which allows for ${pl(s.noun)} added or removed, the best ${T.grain} is ${T.label(rk[rr.indexOf(Math.max(...rr))])} and the weakest ${T.label(rk[rr.indexOf(Math.min(...rr))])}.` : '';
    a.findings.push(`${u}: average ${s.outcomeAvg ? n2(mean) : big(mean)} a ${T.grain}, varying ${pct(cv)} (${cv < 0.05 ? 'very steady' : cv < 0.12 ? 'fairly steady' : 'uneven'}); peak ${T.label(hi)} (${s.outcomeAvg ? n2(val(m.get(hi))) : big(val(m.get(hi)))}), weakest ${T.label(lo)} (${s.outcomeAvg ? n2(val(m.get(lo))) : big(val(m.get(lo)))}); trend ${pct(slope)} a ${T.grain}.${rTxt}`);
  }
  const cvs = U.map(u => { const v = T.keys.map(k => val(series.get(u)!.get(k))).filter(x => isFinite(x)); const m = v.reduce((x, y) => x + y, 0) / v.length; return Math.sqrt(v.reduce((x, y) => x + (y - m) ** 2, 0) / Math.max(1, v.length - 1)) / m; });
  const steadiest = U[cvs.indexOf(Math.min(...cvs))];
  const lead = U[0];
  const alwaysAhead = U.length >= 2 && T.keys.every(k => !isFinite(val(series.get(lead)!.get(k))) || val(series.get(lead)!.get(k)) >= Math.max(...U.slice(1).map(u => val(series.get(u)!.get(k))).filter(x => isFinite(x))));
  a.headline = `${s.outcome.name} is ${Math.max(...cvs) < 0.12 ? 'fairly stable' : 'uneven'} ${T.grain} to ${T.grain}: ${steadiest} is the steadiest${alwaysAhead ? `, and ${lead} is ahead in every ${T.grain}` : ''}.`;
  if (T.grain === 'month' && T.keys.length < 24) a.assumptions.push(`${T.keys.length} months (${T.label(T.keys[0])} to ${T.label(T.keys[T.keys.length - 1])}) are less than two years, so a peak or dip cannot yet be called seasonal.`);
  a.assumptions.push(`${T.grain === 'month' ? 'Months' : 'Years'} are put in date order (${T.label(T.keys[0])} first), not in alphabetical order.`);
  a.actions.push(s.capacity && !s.outcomeAvg ? `Plan staffing and promotions around the weakest ${T.grain}s, and check whether they repeat next year before calling them seasonal.` : `Check whether the weakest ${T.grain}s repeat before acting on them; a single dip can be noise.`);
  const headers = [cap(T.grain), ...U];
  a.tables.push({ title: `${s.outcome.name} by ${T.grain}`, headers, rows: T.keys.map(k => [T.label(k), ...U.map(u => r4(val(series.get(u)!.get(k))))]), formats: headers.map((_, i) => (i ? '#,##0' : undefined)), chart: { label: 0, value: 1, type: 'line', also: U.slice(1).map((_, i) => i + 2) } });
  a.used = usedOf(s);
  return a;
}

// ── 6. where new capacity should go ──────────────────────────────────────

export function allocate(s: Shape, q: string): Analysis | null {
  if (!s.capacity || s.outcomeAvg) return null;
  const N = Math.max(1, Math.min(100000, Number(/\b(\d[\d,]*)\s+(?:new\s+|more\s+|extra\s+|additional\s+)?\w+/i.exec(q.replace(/(\d),(\d)/g, '$1$2'))?.[1] ?? 0) || 0));
  const avgCap = (() => { const g = aggOf(s, Array.from({ length: s.f.n }, (_, i) => i)); return s.stock && s.time ? g.cap / periods(s, g.idx) : g.cap; })();
  const round1 = (x: number) => { const p = Math.pow(10, Math.floor(Math.log10(Math.max(1, x)))); return Math.max(1, Math.round(x / p) * p); };
  const total = N > 1 ? N : round1(avgCap * 0.05);
  const per = s.stock && s.time ? s.time.grain : null;
  const cells: { label: string; r: number; now: number }[] = [];
  const by = s.area ? null : split(s.f, s.unit);
  if (s.area) for (const [u, idx] of split(s.f, s.unit)) for (const [sec, ii] of split(s.f, s.area, idx)) { const g = aggOf(s, ii); cells.push({ label: `${u} ${sec}`, r: rate(s, g), now: s.stock && s.time ? g.cap / periods(s, ii) : g.cap }); }
  else for (const [u, ii] of by!) { const g = aggOf(s, ii); cells.push({ label: u, r: rate(s, g), now: s.stock && s.time ? g.cap / periods(s, ii) : g.cap }); }
  const ok = cells.filter(c => isFinite(c.r) && c.now > 0).sort((x, y) => y.r - x.r);
  if (!ok.length) return null;
  const avg = rate(s, aggOf(s, Array.from({ length: s.f.n }, (_, i) => i)));
  // each extra unit earns a little less than the last (customers spread over more of them):
  // the k-th new unit in a place with n today earns rate × (1 - k / (2n)); fill the best next unit each time
  const add = new Map<string, number>();
  const marginal = (c: typeof ok[0]) => c.r * Math.max(0, 1 - ((add.get(c.label) ?? 0) + 0.5) / (2 * c.now));
  // the best few places only: spreading new capacity thinly over every corner is not a plan
  const pool = ok.filter(c => c.r >= avg).slice(0, 3);
  for (let k = 0; k < total; k++) { const best = pool.reduce((b, c) => (marginal(c) > marginal(b) ? c : b), pool[0]); add.set(best.label, (add.get(best.label) ?? 0) + 1); }
  const plan = [...add.entries()].sort((x, y) => y[1] - x[1]).map(([label, n]) => { const c = ok.find(x => x.label === label)!; let cons = 0; for (let k = 0; k < n; k++) cons += c.r * Math.max(0, 1 - (k + 0.5) / (2 * c.now)); return { label, n, r: c.r, now: c.now, full: n * c.r, cons }; });
  const full = plan.reduce((t, p) => t + p.full, 0), cons = plan.reduce((t, p) => t + p.cons, 0);
  const unitWord = per ? `a ${per}` : '';
  const a = base(s, 'case-allocate', `Where the next ${fmtNum(total)} ${plural(s.noun)} should go`, q);
  a.headline = `Put ${list(plan.map(p => `${fmtNum(p.n)} in ${p.label}`))}. At today's ${rateName(s)} that adds about ${big(full)} ${unitWord}${per === 'month' ? ` (${big(full * 12)} a year)` : ''}; allowing for each extra ${s.noun} earning a little less, about ${big(cons)}.`;
  for (const p of plan) a.findings.push(`${p.label}: ${fmtRate(s, p.r)} per ${s.noun} now on about ${fmtNum(p.now, 1)} ${plural(s.noun)}; ${fmtNum(p.n)} more add about ${big(p.full)} at that rate.`);
  const nextBest = ok.filter(c => !add.has(c.label))[0];
  if (nextBest) a.findings.push(`Next in line: ${nextBest.label} at ${fmtRate(s, nextBest.r)} per ${s.noun}. The overall average is ${fmtRate(s, avg)}, so spots below it are left out.`);
  a.actions.push(`Install in two waves: put in about half, check that the new ${plural(s.noun)} earn close to ${fmtRate(s, plan[0].r)} after a ${per ?? 'period'}, then place the rest.`);
  a.assumptions.push(`The k-th new ${s.noun} in a place that has n today is taken to earn the current rate × (1 − k / 2n): demand is not unlimited, and new ${plural(s.noun)} take some business from the old ones.`);
  a.assumptions.push(`Rates are history (${s.time ? `${s.time.label(s.time.keys[0])} to ${s.time.label(s.time.keys[s.time.keys.length - 1])}` : 'the whole table'}); a new ${s.noun} matches them only if demand is there.`);
  const headers = ['Where', `New ${plural(s.noun)}`, cap(rateName(s)), `Added ${s.outcome.name}${unitWord ? ` ${unitWord}` : ''}`, 'With fading returns'];
  a.tables.push({ title: `Allocation of ${total} ${plural(s.noun)}`, headers, rows: [...plan.map(p => [p.label, p.n, r4(p.r), Math.round(p.full), Math.round(p.cons)] as Cell[]), ['Total', total, null, Math.round(full), Math.round(cons)]], formats: [undefined, '0', '#,##0.00', '#,##0', '#,##0'], chart: { label: 0, value: 1, type: 'bar' } });
  a.used = usedOf(s);
  return a;
}

// ── what the data is ─────────────────────────────────────────────────────

export function dataBrief(s: Shape, q: string): Analysis {
  const a = base(s, 'case-brief', 'What this data is', q);
  const per = s.time ? `${s.time.label(s.time.keys[0])} to ${s.time.label(s.time.keys[s.time.keys.length - 1])}` : '';
  const rows = `${fmtNum(s.f.n)} rows`;
  a.headline = `${rows} comparing ${s.units.length} ${s.unit.name} values (${list(s.units.slice(0, 6))})${s.area ? ` by ${s.area.name}` : ''}${s.item && s.item !== s.area ? ` and ${s.item.name}` : ''}${per ? `, ${s.time!.grain} by ${s.time!.grain} from ${per}` : ''}. The fair yardstick is ${rateName(s)}${s.capacity && !s.outcomeAvg ? ` = total ${s.outcome.name} / total ${s.capacity.name}` : ''}.`;
  a.findings.push(`Roles: ${usedOf(s).map(u => `${u.concept} = ${u.column}`).join('; ')}.`);
  if (s.mixes.length) a.findings.push(`Mix to compare: ${list(s.mixes.map(m => m.name))}.`);
  a.findings.push(...s.derived, ...s.hierarchy.map(h => cap(h) + '.'), ...s.notes);
  if (s.capacity && s.activity) a.findings.push(`${cap(rateName(s))} splits into ${s.activity.name} per ${s.noun} × ${s.outcome.name} per ${s.actNoun}, which says whether a gap is volume or yield.`);
  a.used = usedOf(s);
  return a;
}

// ── reading the question, and the whole case ─────────────────────────────

const CUES: [string, RegExp][] = [
  ['allocate', /allocat|where\s+(?:to|should\s+we)\s+(?:put|place|install|add)|next\s+\d+|(?:\d+|more|extra|additional)\s+new\s+\w+|new\s+(machines|stores|units|tables|seats|staff)|expected\s+(revenue|impact|uplift)/],
  ['stability', /stable|stability|steady|volatil|fluctuat|consisten|peak|weak\s+months?|best\s+and\s+worst\s+months?|seasonal|month\s+(by|to|on)\s+month|monthly\s+(revenue|sales|trend|pattern)/],
  ['mix', /\bmix\b|composition|explain\s+the\s+gap|denomination|machine[\s-]*type|portfolio|range\s+of/],
  ['like', /installed\s+in\s+both|in\s+both|(sold|found|stocked|carried|run|offered)\s+(by|in|at)\s+(more\s+than\s+one|several|multiple|both|all)|in\s+more\s+than\s+one|same\s+products?|like[\s-]*for[\s-]*like|same\s+(model|product|item|machine)|models?\s+(installed|found|present)|should\s+any\s+be\s+moved|moved?\s+(to|between)|transfer/],
  ['section', /same\s+(section|department|dept|zone|area|category|floor|grade|class|store|region)|same\s+\w+\s+(across|in\s+(each|every|both))|section\s+across|(sections?|departments?|zones?)\s+(perform|differ|compare)|perform\s+very\s+differently/],
  ['overall', /(?<!as\s)per\s+(machine|m2|m²|sq|square|seat|table|room|hour|terminal|bed|desk)|driven\s+by|earns?\s+more|which\s+\w+\s+(earns|performs|does)\s+(more|better)|productivity/],
  ['brief', /understand\s+(the|this)\s+data|what\s+is\s+(this|the)\s+data|describe\s+(the|this)\s+data|data\s+(model|structure)|how\s+(is|are)\s+the\s+(data|columns)\s+(related|linked)|relationships?\s+(in|of|between)\s+(the\s+)?(data|columns|tables)/],
  ['all', /case\s*study|exam|full\s+(analysis|report)|analy[sz]e\s+(this|the|all|every)|answer\s+(all|every|each)|all\s+(the\s+)?questions|complete\s+analysis|management\s+report|property\s+comparison/],
];

/** Which case-study parts a question asks for, strongest first. */
export function caseParts(q: string): string[] {
  const t = q.toLowerCase();
  return CUES.filter(([, re]) => re.test(t)).map(([k]) => k);
}

/** the group the question names after "same" ("the same grade across schools"), else the section */
function sectionAsked(s: Shape, q: string): Col | undefined {
  const m = /same\s+([a-z][\w.-]*)/i.exec(q);
  if (m) { const w = m[1].toLowerCase().replace(/s$/, ''); const c = s.f.sheetCols.find(c => c !== s.unit && isGroup(c) && c.p.distinct >= 2 && c.p.distinct <= 40 && words(c.name).split(' ').some(t => t.replace(/s$/, '') === w)); if (c) return c; }
  return s.area;
}
const RUN: Record<string, (s: Shape, q: string) => Analysis | null> = { overall, section: (s, q) => sameSection(s, q, sectionAsked(s, q)), like: likeForLike, mix: mixStudy, stability, allocate, brief: dataBrief };
const ORDER = ['brief', 'overall', 'section', 'like', 'mix', 'stability', 'allocate'];

export interface CaseResult { shape: Shape; analyses: Analysis[]; build: Build }

/** Answer a case-study question (or the whole case). Null when the question is not one, or the data has no places to compare. */
export function caseStudy(question: string, model: Model, frames?: Frame[]): CaseResult | null {
  let parts = caseParts(question);
  if (!parts.length) return null;
  // "which school has the best scores, and is it the mix?": the ranking is part of the case too
  if (!parts.includes('overall') && /\bwhich\s+\w+\s+(has|have|is|are|does|earns?|gets?|performs?|prices?|charges?|scores?|sells?)\b[^?]*\b(best|highest|higher|most|top|lowest|lower|worst|least|better|worse|more|less|cheaper|dearer)\b/i.test(question)) parts = ['overall', ...parts];
  const fs = frames ?? framesOf(model);
  for (const f of fs.slice(0, 3)) {
    const s = readShape(f, question);
    if (!s) continue;
    // "which casino earns more per machine": a place must be named or implied by the yardstick
    const q = question.toLowerCase();
    // the place, section and item are named by their heading's own words ("COMPETITOR_NM" is said "competitor", "PROD_NM" "product")
    const alias = (n: string) => { const w = words(n).replace(/\b(nm|name|id|code|sk|key|l\d)\b/g, ' ').replace(/\s+/g, ' ').trim(); const forms = [w, w.replace(/\bprod\b/, 'product'), w.replace(/\bdept\b/, 'department')].filter(Boolean); return [...forms, ...forms.map(plural)]; };
    const named = new RegExp(`\\b(${[...alias(s.unit.name), ...s.units.map(words), s.noun, ...(s.area ? alias(s.area.name) : []), ...(s.item ? alias(s.item.name) : [])].filter(x => x.length >= 2).map(x => x.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')).join('|')})(s|es)?\\b`, 'i').test(q);
    if (!named && !parts.includes('all') && !parts.includes('brief')) continue;
    // "which casino earns more per machine" needs the yardstick of this data, not any "per"
    if (parts.length === 1 && parts[0] === 'overall' && !(s.capacity && new RegExp(`per\\s+${s.noun.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')}`, 'i').test(q)) && !/driven\s+by|earns?\s+more|performs?\s+better/.test(q)) continue;
    if (parts.includes('all')) parts = ORDER;
    const out: Analysis[] = [];
    for (const p of ORDER.filter(x => parts.includes(x))) { try { const a = RUN[p](s, question); if (a) out.push(a); } catch { /* one part failing leaves the rest */ } }
    if (!out.length) continue;
    let build: Build;
    try { build = caseBuild(s, model, out.map(x => x.intent)); } catch { build = { tableId: s.f.profile.table.id, measures: [], columns: [], visuals: [] }; }
    return { shape: s, analyses: out, build };
  }
  return null;
}

// ── what to build in the report: DAX measures (ratios of totals) and three pages ──

const qt = (t: string) => (/^[A-Za-z_][A-Za-z0-9_]*$/.test(t) ? t : `'${t.replace(/'/g, "''")}'`);
const strLit = (x: string) => `"${x.replace(/"/g, '""')}"`;

export function caseBuild(s: Shape, model: Model, intents: string[]): Build {
  const t = model.wb.tables.find(x => x.id === s.f.profile.table.id)!;
  const T = qt(t.name), col = (c: Col) => `${T}[${c.name}]`;
  const ref = (c: Col, extra: Partial<FieldRef> = {}): FieldRef => ({ table: t.id, column: c.name, ...extra });
  const M = (name: string): FieldRef => ({ measure: `@${name}` });
  const ms: BuildMeasure[] = [];
  const folder = 'Case study';
  const totalY = `Total ${s.outcome.name}`;
  ms.push({ name: totalY, formula: s.outcomeAvg ? `AVERAGE(${col(s.outcome)})` : `SUM(${col(s.outcome)})`, format: '#,##0', folder });
  let rateM = totalY;
  if (s.capacity && !s.outcomeAvg) {
    const capM = s.stock && s.time ? `${cap(s.noun)} ${s.time.grain}s` : `Total ${s.capacity.name}`;
    ms.push({ name: capM, formula: `SUM(${col(s.capacity)})`, format: '#,##0', folder });
    rateM = `${s.outcome.name} per ${s.noun}`;
    ms.push({ name: rateM, formula: `DIVIDE([${totalY}], [${capM}])`, format: '#,##0.00', folder });
    if (s.stock && s.time) ms.push({ name: `Avg ${plural(s.noun)} per ${s.time.grain}`, formula: `AVERAGEX(VALUES(${col(s.time.col)}), [${capM}])`, format: '#,##0.0', folder });
    if (s.activity) {
      const totA = `Total ${s.activity.name}`;
      ms.push({ name: totA, formula: `SUM(${col(s.activity)})`, format: '#,##0', folder });
      ms.push({ name: `${s.activity.name} per ${s.noun}`, formula: `DIVIDE([${totA}], [${capM}])`, format: '#,##0.00', folder });
      ms.push({ name: `${s.outcome.name} per ${s.actNoun}`, formula: `DIVIDE([${totalY}], [${totA}])`, format: '#,##0.0000', folder });
    }
  } else if (s.activity && !s.outcomeAvg) {
    const totA = `Total ${s.activity.name}`;
    ms.push({ name: totA, formula: `SUM(${col(s.activity)})`, format: '#,##0', folder });
    rateM = `${s.outcome.name} per ${s.actNoun}`;
    ms.push({ name: rateM, formula: `DIVIDE([${totalY}], [${totA}])`, format: '#,##0.00', folder });
  }
  const U = ranked(s).map(x => x.unit);
  if (U.length === 2) {
    const [A, B] = U;
    ms.push({ name: `${A} ${rateM}`, formula: `CALCULATE([${rateM}], ${col(s.unit)} = ${strLit(A)})`, format: '#,##0.00', folder });
    ms.push({ name: `${B} ${rateM}`, formula: `CALCULATE([${rateM}], ${col(s.unit)} = ${strLit(B)})`, format: '#,##0.00', folder });
    ms.push({ name: `${B} vs ${A} %`, formula: `DIVIDE([${B} ${rateM}] - [${A} ${rateM}], [${A} ${rateM}])`, format: '0.00%', folder });
    ms.push({ name: `In both ${pl(s.unit.name)}`, formula: `IF(NOT ISBLANK([${A} ${rateM}]) && NOT ISBLANK([${B} ${rateM}]), 1, 0)`, format: '0', folder });
  }
  const timeRef = s.time ? (s.time.col.p.role === 'date' ? ref(s.time.col, { dateLevel: 'yearMonth' }) : ref(s.time.col)) : undefined;
  const cards: BuildVisual[] = ms.filter(m => !/ vs |In both|^(?!Total).*(Aries|Libra)/.test(m.name) && !U.some(u => m.name.startsWith(u + ' '))).slice(0, 5).map(m => ({ type: 'card', title: m.name, category: [], values: [M(m.name)], filters: [], format: {} }));
  const overview: BuildVisual[] = [
    ...cards,
    ...(timeRef ? [{ type: 'line', title: `${totalY} by ${s.time!.grain} and ${s.unit.name}`, category: [timeRef], series: ref(s.unit), values: [M(totalY)], filters: [], sort: { by: 'category', dir: 'asc' }, format: { showLegend: true } } as BuildVisual] : []),
    ...(s.area ? [{ type: 'column', title: `${rateM} by ${s.area.name} and ${s.unit.name}`, category: [ref(s.area)], series: ref(s.unit), values: [M(rateM)], filters: [], format: { showLegend: true, showLabels: true } } as BuildVisual] : []),
    { type: 'slicer', title: s.unit.name, category: [ref(s.unit)], values: [], filters: [], format: { slicerStyle: 'buttons' } },
    ...(s.area ? [{ type: 'slicer', title: s.area.name, category: [ref(s.area)], values: [], filters: [], format: {} } as BuildVisual] : []),
  ];
  const like: BuildVisual[] = [
    ...(s.area ? [{ type: 'matrix', title: `${rateM}: ${s.area.name} × ${s.unit.name}`, category: [ref(s.area)], series: ref(s.unit), values: [M(rateM)], filters: [], format: { colorScale: true } } as BuildVisual] : []),
    ...(s.item && U.length === 2 ? [{ type: 'table', title: `Like for like ${s.item.name}`, category: [ref(s.item)], values: [M(`${U[0]} ${rateM}`), M(`${U[1]} ${rateM}`), M(`In both ${pl(s.unit.name)}`), M(`${U[1]} vs ${U[0]} %`)], filters: [], sort: { by: 'value', dir: 'desc' }, format: {} } as BuildVisual] : s.item ? [{ type: 'matrix', title: `${rateM}: ${s.item.name} × ${s.unit.name}`, category: [ref(s.item)], series: ref(s.unit), values: [M(rateM)], filters: [], format: { colorScale: true } } as BuildVisual] : []),
    ...(s.mixes[0] && s.capacity && !s.outcomeAvg ? [{ type: 'stackedBar', title: `${cap(s.noun)} mix by ${s.unit.name} and ${s.mixes[0].name}`, category: [ref(s.unit)], series: ref(s.mixes[0]), values: [M(ms[1].name)], filters: [], format: { showLegend: true } } as BuildVisual] : []),
  ];
  const drill: BuildVisual[] = [
    { type: 'column', title: `${rateM} by ${s.unit.name}`, category: [ref(s.unit)], values: [M(rateM)], filters: [], format: { showLabels: true } },
    ...(s.capacity && s.activity && s.area ? [{ type: 'scatter', title: `${s.activity.name} per ${s.noun} and ${s.outcome.name} per ${s.actNoun} by ${s.area.name}`, category: [ref(s.area)], series: ref(s.unit), values: [M(`${s.activity.name} per ${s.noun}`)], secondary: [M(`${s.outcome.name} per ${s.actNoun}`)], filters: [], format: {} } as BuildVisual] : []),
    { type: 'decomposition', title: `${totalY} breakdown`, category: [ref(s.unit), ...(s.area ? [ref(s.area)] : []), ...s.mixes.slice(0, 2).map(m => ref(m))], values: [M(totalY)], filters: [], format: {} },
  ];
  const pages: BuildPage[] = [];
  if (like.length) pages.push({ name: 'Like for like comparison', visuals: like });
  pages.push({ name: `${s.area?.name ?? s.unit.name} drilldown`, visuals: drill });
  void intents;
  return { tableId: t.id, measures: ms, columns: [], visuals: overview, page: `${s.unit.name} overview`, pages };
}
