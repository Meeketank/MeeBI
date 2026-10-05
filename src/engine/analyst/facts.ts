// Direct answers to plain questions about the data, in words, with the numbers
// behind them: "which company has the least sales in each industry", "who earns
// the most", "how many companies are in Retail", "what is the total revenue",
// "how much revenue does Infosys make". The question is read for what is being
// picked (a company), what it is measured by (sales), how far down to look (in
// each industry, only in Retail) and which way (least or most). Every column is
// found from what its name and values mean, so this works on any table.

import type { Model } from '../model';
import { Frame, framesOf, binaryOf, fmtNum, fmtPct, groupBy, list, SYNONYMS, conceptsOfName, type Col } from './frame';
import { HIGH_WORDS, LOW_WORDS, VOCAB, wordsOf } from '../english';
import { initialsOf } from '../vocabulary';
import { pluralize as plural0 } from '../understand';

/** "industry" → industries; a word already plural ("skills") stays as it is. */
export const pluralize = (w: string) => (/[^s]s$/i.test(w) ? w : plural0(w));
import { serialToParts } from '../values';
import type { Analysis, Cell, ResultTable } from './types';

// ── reading the question ──────────────────────────────────────────────────

const STOP = new Set(['the', 'a', 'an', 'in', 'on', 'of', 'to', 'for', 'by', 'it', 'is', 'be', 'at', 'as', 'or', 'and', 'with', 'from', 'this', 'that', 'all', 'any', 'each', 'per', 'no', 'not', 'are', 'has', 'have', 'which', 'what', 'who', 'how', 'many', 'much', 'me', 'my', 'we', 'our', 'i']);
/** Words of a heading that say nothing alone ("Company Name" is found by "company", not by "name"). */
const GENERIC = new Set(['name', 'names', 'value', 'values', 'amount', 'amt', 'number', 'no', 'num', 'nos', 'of', 'the', 'and', 'in', 'per', 'by', 'to', 'for', 'a', 'an', 'total', 'count', 'id', 'code', 'data', 'info', 'details', 'flag', 'is', 'has', 'type', 'level', 'status', 'current', 'new', 'old', 'all', 'key', 'main', 'primary', 'annual', 'monthly', 'yearly', 'daily', 'net', 'gross']);
/** Unit words at the end of a heading ("annual_revenue_cr"), read as the unit of the number. */
const UNITS: Record<string, { suffix?: string; prefix?: string }> = {
  cr: { suffix: ' crore' }, crore: { suffix: ' crore' }, crores: { suffix: ' crore' }, lakh: { suffix: ' lakh' }, lakhs: { suffix: ' lakh' }, lac: { suffix: ' lakh' }, lacs: { suffix: ' lakh' },
  mn: { suffix: ' million' }, mil: { suffix: ' million' }, million: { suffix: ' million' }, millions: { suffix: ' million' }, bn: { suffix: ' billion' }, billion: { suffix: ' billion' }, k: { suffix: ' thousand' }, thousand: { suffix: ' thousand' }, thousands: { suffix: ' thousand' },
  inr: { prefix: '₹' }, rs: { prefix: '₹' }, rupees: { prefix: '₹' }, usd: { prefix: '$' }, dollars: { prefix: '$' }, eur: { prefix: '€' }, euro: { prefix: '€' }, euros: { prefix: '€' }, gbp: { prefix: '£' },
  pct: { suffix: '%' }, percent: { suffix: '%' }, percentage: { suffix: '%' },
  km: { suffix: ' km' }, kg: { suffix: ' kg' }, hrs: { suffix: ' hours' }, hours: { suffix: ' hours' }, days: { suffix: ' days' }, yrs: { suffix: ' years' }, years: { suffix: ' years' }, mins: { suffix: ' minutes' },
};
/** Everyday words for "the main amount" when no column is named: "made the most money", "the biggest". */
const MONEY_TALK = /\b(money|earn\w*|made|make|makes|income|sales|sell\w*|sold|revenue|turnover|business|biggest|largest|richest|wealthiest|valuable|size|big|large|rich|small|smallest|poorest|grossing|cash|value)\b/;
const GROUP_PREP = /^(in|per|by|within|across|among|amongst|inside|for|of|under|on|at)$/;
const FILTER_PREP = /^(in|for|from|at|within|among|amongst|inside|only|under|of)$/;
/** Words after "which" or "what" that are not a thing in the data. */
const NOT_A_THING = /^(is|are|was|were|do|does|did|has|have|had|can|should|would|will|the|a|an|kind|kinds|type|types|sort|percent|percentage|share|number|amount|total|average|mean|much|many|time|times|of|in|on|for|to|it|its|this|that|these|those|there|they|you|we|i|my|our|your|about|happened|happens|if|else|other|others|more|less|all|each|every|value|values|rate|ratio|part|portion|proportion|level|count)$/;
const CMP = '(under|below|less than|lower than|smaller than|fewer than|over|above|more than|greater than|higher than|bigger than|exceeding|at least|at most|not more than|no more than|upto|up to|between)';
/** Everyday words for common values. */
const VALUE_WORDS: Record<string, string[]> = {
  male: ['men', 'man', 'males', 'gents', 'boys', 'guys', 'he', 'him'], m: ['men', 'man', 'male', 'males'], female: ['women', 'woman', 'females', 'ladies', 'girls', 'she', 'her'], f: ['women', 'woman', 'female', 'females'],
  yes: ['yes'], no: ['no'], married: ['married'], single: ['single', 'unmarried'],
};
const QUESTION = /\b(which|what|who|whom|whose|name|list|show|find|tell|give|rank|identify|where)\b/;

export const sing = (w: string) => (w.length > 3 && w.endsWith('ies') ? w.slice(0, -3) + 'y' : w.length > 3 && /(ches|shes|sses|xes)$/.test(w) ? w.slice(0, -2) : w.length > 3 && w.endsWith('s') && !w.endsWith('ss') ? w.slice(0, -1) : w);
export const tokensOf = (s: string) => s.toLowerCase().replace(/([a-z])-(?=[a-z])/g, '$1 ').replace(/(\d),(?=\d{3}\b)/g, '$1').replace(/[^a-z0-9%&/.\s-]+/g, ' ').split(/[\s/]+/).map(w => w.replace(/^[^a-z0-9]+|[^a-z0-9%]+$/g, '')).filter(Boolean);

export interface Mention { col: Col; start: number; end: number; score: number; value?: string }

/** The heading without its unit words, as words ("annual_revenue_cr" → annual revenue). */
export function headingWords(c: Col): string[] {
  const w = wordsOf(c.name);
  while (w.length > 1 && UNITS[w[w.length - 1]]) w.pop();
  return w;
}

/** A column's name as people say it: "annual_revenue_cr" → "annual revenue". */
export function spoken(c: Col): string {
  // a worked-out figure is called by its short name: "Lead time (Order Date to Delivery Date)" is the lead time
  if (c.virtual) return c.name.replace(/\s*\(.*\)\s*$/, '').replace(/^\w/, x => x.toLowerCase());
  const w = headingWords(c);
  return w.join(' ') || c.name;
}

const isYear = (c: Col) => c.p.kind === 'year' || (/year|founded|established|incorporat|since|inception|batch/i.test(c.name) && (c.p.min ?? 0) >= 1800 && (c.p.max ?? 0) <= 2100);
/** Words asking for the oldest or newest, and the column that dates each row. */
const OLD_WORDS = /\b(oldest|earliest|most established|longest running|longest standing|senior most|eldest)\b/, NEW_WORDS = /\b(newest|youngest|latest|most recent|recently (founded|started|established|set up)|newly)\b/;
function timeCol(f: Frame): { c: Col; older: 'low' | 'high' } | undefined {
  const y = f.sheetCols.find(c => isYear(c) && c.p.role !== 'empty');
  if (y) return { c: y, older: 'low' };
  const d = f.sheetCols.find(c => c.p.type === 'date' && /found|establish|incorporat|start|launch|inception|join|hire|birth|dob|open|creat/i.test(c.name));
  if (d) return { c: d, older: 'low' };
  const age = f.sheetCols.find(c => c.p.role === 'measure' && /\bage\b|^age|years?\s*old|vintage/i.test(c.name.replace(/[_-]+/g, ' ')));
  return age ? { c: age, older: 'high' } : undefined;
}

/** Number with the unit its heading carries: 1,234 crore, ₹5,000, 12%. */
export function withUnit(c: Col | null, v: number, percent = false): string {
  if (percent) return fmtPct(v);
  if (!c) return fmtNum(v);
  if (c.p.kind === 'percent' && Math.abs(v) <= 1.5) return fmtPct(v);
  if (c.p.type === 'date') { const d = serialToParts(Math.floor(v)); return `${String(d.d).padStart(2, '0')}-${String(d.m).padStart(2, '0')}-${d.y}`; }
  if (isYear(c) && Number.isInteger(v)) return String(v);
  if (c.virtual && c.p.kind === 'duration') return `${fmtNum(v, Math.abs(v) >= 10 ? 0 : 1)} days`;
  const units = wordsOf(c.name).filter(w => UNITS[w]).map(w => UNITS[w]);
  const pre = units.find(u => u.prefix)?.prefix ?? '', suf = units.find(u => u.suffix)?.suffix ?? '';
  return `${pre}${fmtNum(v)}${suf}`;
}

/** Where each column, and each value of a text column, is named in the question. */
export function mentionsIn(f: Frame, tokens: string[]): { cols: Mention[]; values: Mention[] } {
  const st = tokens.map(sing);
  const cols: Mention[] = [];
  const at = (words: string[], from = 0): number => {
    const w = words.map(sing);
    for (let i = from; i + w.length <= st.length; i++) if (w.every((x, k) => st[i + k] === x)) return i;
    return -1;
  };
  for (const c of f.sheetCols) {
    if (c.p.role === 'empty' || c.p.role === 'constant') continue;
    const hw = headingWords(c);
    const tries: [string[], number][] = [[hw, 10 + hw.length]];
    const all = wordsOf(c.name);
    if (all.length !== hw.length) tries.push([all, 10 + all.length]);
    // "company" finds Company Name; "revenue" finds annual_revenue_cr
    // "skill family" finds Primary Skills Family
    for (let len = hw.length - 1; len >= 2; len--) for (let k = 0; k + len <= hw.length; k++) { const sub = hw.slice(k, k + len); if (sub.some(x => !GENERIC.has(x) && !STOP.has(x))) tries.push([sub, 8 + len]); }
    // a single word that is another column's everyday name ("salary" in Percent Salary Hike) counts for less
    const carries = conceptsOfName(c.name);
    for (const w of hw) if (!GENERIC.has(w) && !STOP.has(w) && w.length >= 3) tries.push([[w], Object.entries(SYNONYMS).some(([k, syns]) => !carries.includes(k) && syns.includes(w)) ? 2 : 5]);
    for (const k of conceptsOfName(c.name)) for (const syn of SYNONYMS[k] ?? []) tries.push([syn.split(' '), 3 + syn.split(' ').length]);
    // "salary" means Monthly Income more than Salary Slab: a banded copy of a number loses to the number
    const banded = c.p.role === 'bucket' || /slab|band|bucket|group|range|tier|bracket|class/i.test(c.name);
    for (const [w, sc] of tries) {
      if (!w.length) continue;
      // every place it is said: "category" inside "sub category" and again on its own
      for (let i = at(w); i >= 0; i = at(w, i + 1)) cols.push({ col: c, start: i, end: i + w.length, score: sc - (banded && w.length < hw.length ? 3 : 0) });
    }
  }
  // figures MeeBI works out (profit margin, average order value, lead time), by the words people use for them
  for (const c of f.cols) {
    if (!c.virtual || !c.says) continue;
    for (const say of c.says) {
      const w = tokensOf(say);
      for (let i = at(w); i >= 0; i = at(w, i + 1)) cols.push({ col: c, start: i, end: i + w.length, score: 12 + w.length * 2 });
    }
  }
  // values of text columns ("Retail", "Infosys", "IT/ITES")
  const values: Mention[] = [];
  for (const c of f.sheetCols) {
    if (!['category', 'entity', 'flag', 'bucket', 'id'].includes(c.p.role) || c.p.type !== 'text' || c.p.distinct > 5000) continue;
    const seen = new Set<string>();
    for (const label of f.txt(c)) {
      if (!label || seen.has(label)) continue;
      seen.add(label);
      const w = tokensOf(label);
      if (!w.length || w.every(x => STOP.has(x)) || (w.length === 1 && w[0].length < 2)) continue;
      const i = at(w);
      if (i >= 0) { values.push({ col: c, start: i, end: i + w.length, score: 8 + w.length * 2, value: label }); continue; }
      // "HR" for Human Resources, "R&D" for Research & Development
      const ini = c.p.role === 'category' ? initialsOf(label) : null;
      if (ini) { const k = tokens.findIndex(t => t.replace(/[&.]/g, '') === ini); if (k >= 0 && !VOCAB.has(tokens[k])) values.push({ col: c, start: k, end: k + 1, score: 7, value: label }); }
      // "men" for Male, "women" for Female
      const alias = VALUE_WORDS[label.toLowerCase()];
      if (alias) { const k = tokens.findIndex(t => alias.includes(t)); if (k >= 0) values.push({ col: c, start: k, end: k + 1, score: 7, value: label }); }
    }
  }
  return { cols: pick(cols), values: pick(values) };
}

/** The best mention for each column, and only the best column for each word. */
function pick(ms: Mention[]): Mention[] {
  const sorted = ms.slice().sort((a, b) => (b.end - b.start) - (a.end - a.start) || b.score - a.score);
  const out: Mention[] = [];
  for (const m of sorted) {
    if (out.some(o => o.col === m.col && o.value === m.value)) continue;
    if (out.some(o => m.start < o.end && m.end > o.start)) continue;
    out.push(m);
  }
  return out.sort((a, b) => a.start - b.start);
}

/** What one value of a column is called: "Company Name" → company, "Industry" → industry. */
export function nounOf(f: Frame, c: Col): string {
  if (f.profile.subject.one !== 'row' && onePerRow(f, c) && (c.p.role === 'id' || c.p.role === 'entity')) return f.profile.subject.one;
  const w = headingWords(c).filter(x => !/^(name|names|title|id|code|no|number|label)$/.test(x));
  return w.join(' ') || (f.profile.subject.one !== 'row' ? f.profile.subject.one : spoken(c));
}

/** What the rows are, in words: companies, employees, orders. */
export function rowWord(f: Frame): string {
  if (f.profile.subject.one !== 'row') return f.profile.subject.one;
  const n = namingCol(f);
  if (n && onePerRow(f, n)) return nounOf(f, n);
  // several rows per order: each row is an order line
  const ord = f.find('order', { kinds: ['key'] });
  if (ord && !ord.virtual && !onePerRow(f, ord) && ord.p.distinct >= 2) return `${nounOf(f, ord).replace(/\s+(ref|reference|code|no|number|num|#)$/, '')} line`;
  return 'row';
}
export const rowsWord = (f: Frame) => (f.profile.subject.one !== 'row' ? f.profile.subject.many : pluralize(rowWord(f)));

export const isNumber = (c: Col) => c.p.role === 'measure' && !c.p.binary;
const isFlag = (c: Col) => c.p.role === 'flag' || !!c.p.binary;
export const isDim = (c: Col) => ['category', 'entity', 'id', 'bucket'].includes(c.p.role) || (c.p.role === 'measure' && c.p.kind === 'year');
/** The column that names each row (Company Name, Customer, Employee). */
export function namingCol(f: Frame): Col | undefined {
  const ent = f.profile.entities[0], id = f.profile.idCol;
  const byName = f.sheetCols.find(c => (c.p.role === 'entity' || c.p.role === 'id') && /\bname\b|^name$|title/i.test(c.name.replace(/[_-]+/g, ' ')) && c.p.type === 'text');
  const textId = f.sheetCols.find(c => c.p.role === 'id' && c.p.type === 'text' && onePerRow(f, c) && c.p.fillRate > 0.9);
  return byName ?? (ent ? f.col(ent.name) : undefined) ?? (id && id.type === 'text' ? f.col(id.name) : undefined) ?? textId ?? (id ? f.col(id.name) : undefined);
}
/** The readable name that goes with an ID column: Product ID → Product Name; nothing when no heading shares its words. */
export function nameFor(f: Frame, id: Col): Col | undefined {
  const own = headingWords(id).filter(w => !GENERIC.has(w) && !STOP.has(w));
  if (!own.length) { const nm = namingCol(f); return nm && nm !== id && nm.p.type === 'text' && nm.p.role !== 'id' ? nm : undefined; }
  return f.sheetCols.find(c => c !== id && c.p.type === 'text' && (c.p.role === 'entity' || c.p.role === 'category' || c.p.role === 'id') && /\bname\b|title|description|label/i.test(c.name.replace(/[_-]+/g, ' ')) && headingWords(c).some(w => own.includes(w)));
}
/** The ID that goes with a name column (Customer Name → Customer ID), since two people can share a name. */
export function keyFor(f: Frame, c: Col): Col {
  if (c.p.role === 'id') return c;
  const own = headingWords(c).filter(w => !GENERIC.has(w) && !STOP.has(w));
  return f.sheetCols.find(x => x !== c && x.p.role === 'id' && /\b(id|code|no|number|key)\b/i.test(x.name.replace(/[_-]+/g, ' ')) && headingWords(x).some(w => own.includes(w))) ?? c;
}
/** The group a row most naturally belongs to (its industry, department, region), for context. */
function contextCol(f: Frame, not: Col): Col[] {
  for (const id of ['industry', 'department', 'category', 'segment', 'region', 'market', 'country', 'state', 'role', 'city']) {
    const c = f.find(id);
    if (c && c !== not && !c.virtual && (c.p.role === 'category' || c.p.role === 'bucket') && c.p.distinct <= 40) return [c];
  }
  const c = f.profile.categories.map(p => f.col(p.name)).find((x): x is Col => !!x && x !== not && x.p.distinct <= 40);
  return c ? [c] : [];
}
/** Is each row a different one of these (one row per company)? */
export const onePerRow = (f: Frame, c: Col) => c.p.distinct >= c.p.filled * 0.95;

// ── working out the numbers ───────────────────────────────────────────────

export type How = 'sum' | 'avg' | 'median' | 'count' | 'rate' | 'value' | 'distinct';
export interface Measure { col: Col | null; how: How; label: string }

/** A worked-out figure whose group value is its own formula (a margin is total profit over total sales). */
const combined = (m: Measure | null | undefined) => !!m?.col?.combine && m.how !== 'median' && m.how !== 'count' && m.how !== 'distinct';

export function aggregate(f: Frame, m: Measure, idx: number[]): number {
  if (m.how === 'count') return idx.length;
  if (m.how === 'distinct') { const t = f.txt(m.col!); const s = new Set<string>(); for (const i of idx) if (t[i]) s.add(t[i]); return s.size; }
  if (combined(m)) return m.col!.combine!(idx);
  if (m.how === 'rate') {
    const b = binaryOf(f, m.col!, false).v;
    let k = 0, n = 0; for (const i of idx) if (isFinite(b[i])) { n++; k += b[i]; }
    return n ? k / n : NaN;
  }
  const v = f.num(m.col!);
  const xs: number[] = [];
  for (const i of idx) if (isFinite(v[i])) xs.push(v[i]);
  if (!xs.length) return NaN;
  if (m.how === 'avg') return xs.reduce((a, b) => a + b, 0) / xs.length;
  if (m.how === 'median') { xs.sort((a, b) => a - b); const h = xs.length / 2; return xs.length % 2 ? xs[Math.floor(h)] : (xs[h - 1] + xs[h]) / 2; }
  return xs.reduce((a, b) => a + b, 0);
}
export const show = (m: Measure, v: number) => (m.how === 'count' || m.how === 'distinct' ? fmtNum(v, 0) : withUnit(m.col, v, m.how === 'rate'));

export const base = (f: Frame, title: string, question: string): Analysis => ({
  intent: 'fact', title, question, table: f.name, headline: '', findings: [], actions: [], tables: [], used: [], gaps: [], assumptions: [],
});
export const cap = (s: string) => s.replace(/^\w/, c => c.toUpperCase());

// ── the answer ────────────────────────────────────────────────────────────

/** A direct answer in words to a plain question about the data, or null when the question is not one. */
export function answerFact(question: string, model: Model): Analysis | null {
  const frames = framesOf(model);
  if (!frames.length) return null;
  const tokens = tokensOf(question);
  if (tokens.length < 2) return null;
  const best = pickFrame(frames, tokens);
  if (!best) return null;
  try { return solve(best.f, question, tokens, best.ms); } catch { return null; }
}

/** The table the question talks about most, with where each column and value is named. */
export function pickFrame(frames: Frame[], tokens: string[]): { f: Frame; ms: ReturnType<typeof mentionsIn> } | null {
  let best: { f: Frame; ms: ReturnType<typeof mentionsIn>; s: number } | null = null;
  for (const f of frames.slice(0, 6)) {
    const ms = mentionsIn(f, tokens);
    const subj = [f.profile.subject.one, rowsWord(f)].some(w => tokens.map(sing).includes(sing(w))) ? 3 : 0;
    // the table that covers most of the words wins; how well they match settles a tie
    const covered = new Set<number>();
    for (const m of [...ms.cols, ...ms.values]) for (let k = m.start; k < m.end; k++) covered.add(k);
    const s = covered.size * 100 + ms.cols.reduce((a, m) => Math.max(a, m.score), 0) + ms.values.reduce((a, m) => Math.max(a, m.score), 0) + subj * 30;
    if (!best || s > best.s) best = { f, ms, s };
  }
  return best;
}

function solve(f: Frame, question: string, tokens: string[], ms: { cols: Mention[]; values: Mention[] }): Analysis | null {
  const q = ' ' + tokens.join(' ') + ' ';
  const st = tokens.map(sing);
  const subjectWords = new Set([sing(f.profile.subject.one), sing(rowsWord(f)), ...wordsOf(f.profile.subject.one).map(sing)]);
  const low = LOW_WORDS.exec(q), high = HIGH_WORDS.exec(q);
  let dir: 'low' | 'high' | null = low && (!high || low.index <= high.index) ? 'low' : high ? 'high' : null;
  // "rank industries by revenue" lists them all, highest first
  // ("order" inside a heading such as Order ID or Average order value is not a request to sort)
  const inHeading = (k: number) => ms.cols.some(m => k >= m.start && k < m.end);
  const rankAt = tokens.findIndex((t, k) => /^(rank|ranked|ranking|order|arrange|sort|sorted)$/.test(t) && !inHeading(k));
  const rankQ = rankAt >= 0 && tokens.indexOf('by', rankAt) > rankAt && !dir;
  if (rankQ) dir = 'high';
  if (/^\s*(sort|filter|highlight|colou?r|format|delete|remove|hide|unhide|insert|add|create|make|build|draw|plot|chart|freeze|fill|copy|move|rename)\b/.test(q) && !rankQ) return null;
  const countQ = /\bhow many\b|\bnumber of\b|\bcount (of|the)\b|\bhow much .* there\b/.test(q) && !/\bhow many days\b/.test(q);
  const nM = /\b(?:top|bottom|first|last|best|worst|highest|lowest|biggest|smallest|largest|leading|least|most)\s+(\d{1,3})\b/.exec(q) ?? /\b(\d{1,3})\s+(?:most|least|highest|lowest|biggest|smallest|largest|top|best|worst)\b/.exec(q) ?? /\b(?:which|what|the|name|list)\s+(\d{1,3})\s+[a-z]/.exec(q);
  const topN = nM ? Math.max(1, Math.min(50, +nM[1])) : rankQ ? 50 : 1;
  const avgWord = /\b(average|mean|typical|avg)\b/.test(q), medWord = /\bmedian\b/.test(q), sumWord = /\b(total|sum|overall|combined|altogether|aggregate)\b/.test(q);

  // values typed in the question: "in Retail" filters; a value can also be a column word, then the column wins
  // unless the word comes right after "in", "for", "from"…
  const filters: Mention[] = [];
  for (const v of ms.values) {
    const clash = ms.cols.find(c => v.start < c.end && v.end > c.start);
    const prev = tokens[v.start - 1] ?? '', prev2 = tokens[v.start - 2] ?? '';
    if (clash && !FILTER_PREP.test(prev) && !(prev === 'the' && FILTER_PREP.test(prev2))) continue;
    if (filters.some(x => x.col === v.col && x.value === v.value)) continue;
    filters.push(v);
  }
  const cols = ms.cols.filter(c => !filters.some(v => c.start < v.end && c.end > v.start));
  const numbers = cols.filter(m => isNumber(m.col));
  const flags = cols.filter(m => isFlag(m.col));
  const dims = cols.filter(m => isDim(m.col) && !filters.some(v => v.col === m.col));

  // what is being picked: the first thing named after "which / who / top", unless it reads "in the X"
  const prepBefore = (m: Mention) => { const p = tokens[m.start - 1] ?? '', p2 = tokens[m.start - 2] ?? ''; return GROUP_PREP.test(p) || ((p === 'the' || p === 'each' || p === 'every' || p === 'all') && GROUP_PREP.test(p2)) || p === 'each' || p === 'every'; };
  const afterSuperlative = (m: Mention) => /^(most|least|fewest|more|less|many|of)$/.test(tokens[m.start - 1] ?? '');
  let target: Col | undefined, group: Col | undefined;
  let countEntity = false;
  for (const m of dims) {
    if (!target && !prepBefore(m) && !(afterSuperlative(m) && dims.some(o => o !== m && o.start < m.start))) target = m.col;
    else if (!group && m.col !== target && prepBefore(m)) group = m.col;
    else if (target && m.col !== target && afterSuperlative(m) && onePerRow(f, m.col)) countEntity = true;
  }
  // "company" names both Company ID and Company Name: the name is the answer people want
  if (target && target.p.role === 'id') { const nm = nameFor(f, target); if (nm) target = nm; }
  // "which company…" where the rows are companies, or "who…": the column that names each row
  const askWho = /\bwho\b|\bwhom\b|\bwhose\b/.test(q);
  // the thing asked about: "which product…", "how many orders…", "top 5 customers…"
  const askedNoun = /\b(?:which|what|how many|(?:top|bottom|first|last) \d+|name the|list the|list all)\s+(?:of the\s+|is the\s+|are the\s+|the\s+)?(?:(?:most|least|\w+est)\s+)?([a-z]+)/.exec(q)?.[1];
  const subjectNamed = st.some(w => subjectWords.has(w)) || (!!askedNoun && (/^(one|ones|person|people|persons|someone|somebody|earners?|performers?|sellers?|workers?|members?|individuals?|staff)$/.test(askedNoun) || (f.profile.subject.one === 'row' && /^(compan|firm|business|organi|enterprise|entit|record|row|entr|item)/.test(askedNoun))));
  if (!target && (askWho || subjectNamed) && (dir || countQ || QUESTION.test(q))) target = namingCol(f);
  if (!target && dims.length === 0 && dir && (QUESTION.test(q) || tokens.length <= 5) && (!askedNoun || NOT_A_THING.test(askedNoun) || subjectNamed)) target = namingCol(f);
  // "which product sold the most" on a table with no product column: say so, rather than answer about something else
  if (!target && askedNoun && (dir || countQ) && !subjectNamed && !askWho && !NOT_A_THING.test(askedNoun) && !LOW_WORDS.test(askedNoun) && !HIGH_WORDS.test(askedNoun) && !cols.some(m => tokens[m.start] === askedNoun) && !ms.values.some(m => tokens[m.start] === askedNoun)) {
    const a = base(f, `No ${askedNoun} column`, question);
    const can = [...f.profile.entities, ...f.profile.categories].slice(0, 5).map(c => c.name);
    a.headline = `${f.name} has no column for ${pluralize(sing(askedNoun))}, so the ${sing(askedNoun)} can't be named from it. ${can.length ? `You can ask the same about ${list(can, 'or')}.` : ''}`.trim();
    a.gaps.push(`Each row of ${f.name} is ${/^[aeiou]/.test(rowWord(f)) ? 'an' : 'a'} ${rowWord(f)}, and no heading or value names ${pluralize(sing(askedNoun))}.`);
    return a;
  }
  // a group word with no "in" before it: "lowest revenue company industry wise"
  if (!group) group = dims.find(m => m.col !== target && !afterSuperlative(m) && /^(wise|wide|level)$/.test(tokens[m.end] ?? ''))?.col;

  // number conditions: "revenue under 10", "more than 1000 employees", "between 50 and 100"
  const conds: { col: Col; test: (x: number) => boolean; text: string }[] = [];
  for (const m of numbers) {
    const after = tokens.slice(m.end, m.end + 7).join(' '), before = tokens.slice(Math.max(0, m.start - 5), m.start).join(' ');
    const ma = new RegExp(`^(?:of |is |are |was |were |that is |which is )?${CMP}\\s+(-?\\d+(?:\\.\\d+)?)(?:\\s+and\\s+(-?\\d+(?:\\.\\d+)?))?`).exec(after);
    const mb = new RegExp(`${CMP}\\s+(-?\\d+(?:\\.\\d+)?)(?:\\s+and\\s+(-?\\d+(?:\\.\\d+)?))?\\s*$`).exec(before);
    const hit = ma ?? mb;
    if (!hit) continue;
    const op = hit[1], a0 = +hit[2], b0 = hit[3] !== undefined ? +hit[3] : NaN;
    let test: (x: number) => boolean, text: string;
    if (op === 'between' && isFinite(b0)) { const lo = Math.min(a0, b0), hi = Math.max(a0, b0); test = x => x >= lo && x <= hi; text = `between ${withUnit(m.col, lo)} and ${withUnit(m.col, hi)}`; }
    else if (/^(under|below|less than|lower than|smaller than|fewer than|upto|up to|at most|not more than|no more than)$/.test(op)) { const inc = /at most|up\s*to|not more|no more/.test(op); test = inc ? x => x <= a0 : x => x < a0; text = `${inc ? 'at most' : 'under'} ${withUnit(m.col, a0)}`; }
    else if (op !== 'between') { const inc = /at least/.test(op); test = inc ? x => x >= a0 : x => x > a0; text = `${inc ? 'at least' : 'over'} ${withUnit(m.col, a0)}`; }
    else continue;
    conds.push({ col: m.col, test, text: `${spoken(m.col)} ${text}` });
  }

  // what it is measured by
  let measure: Measure | null = null;
  const oldQ = OLD_WORDS.exec(q), newQ = NEW_WORDS.exec(q);
  const tc = (oldQ || newQ) ? timeCol(f) : undefined;
  if (tc && !numbers.some(m => m.col !== tc.c)) {
    const older = !!oldQ && (!newQ || oldQ.index < newQ.index);
    dir = older ? tc.older : tc.older === 'low' ? 'high' : 'low';
    if (!target) target = namingCol(f);
    measure = { col: tc.c, how: 'value', label: spoken(tc.c) };
  }
  let numCol = (numbers.find(m => m.col !== target && m.col !== group && !conds.some(c => c.col === m.col)) ?? numbers.find(m => m.col !== target && m.col !== group))?.col;
  // "which ship mode is fastest": speed is the days it takes
  const speed = /\b(fastest|quickest|speediest|soonest|slowest|quicker|faster|slower)\b|\btakes?\s+(the\s+)?(longest|least\s+time|most\s+time)\b/.exec(q);
  if (speed && !numCol && !measure && !/\bgr[eo]w|growth|growing|increas|declin|shrink/.test(q)) {
    const days = f.cols.filter(c => c.virtual && c.p.kind === 'duration');
    const pickDays = /\bship|dispatch/.test(q) && !/deliver|arriv/.test(q) ? days.find(c => /ship/i.test(c.name)) : /deliver|arriv|transit/.test(q) ? days.find(c => /deliver/i.test(c.name) && !/lead/i.test(c.name)) : undefined;
    const c = pickDays ?? days.find(c => /lead/i.test(c.name)) ?? days[0];
    if (c) { numCol = c; dir = /slow|longest|most\s+time/.test(speed[0]) ? 'high' : 'low'; }
  }
  // "how long does it take to deliver", "how many days to ship": the days between the dates
  const longQ = /\bhow\s+(long|many\s+days|quickly|fast|soon)\b/.test(q);
  if (longQ && !numCol && !measure) {
    const days = f.cols.filter(c => c.virtual && c.p.kind === 'duration');
    const c = (/\bship|dispatch/.test(q) && !/deliver|arriv|reach/.test(q) ? days.find(x => /ship/i.test(x.name)) : /deliver|arriv|reach|transit/.test(q) && /\bship/.test(q) ? days.find(x => /deliver/i.test(x.name) && !/lead/i.test(x.name)) : undefined) ?? days.find(x => /lead/i.test(x.name)) ?? days[0];
    if (c) numCol = c;
  }
  // "which sub-category loses the most money": the lowest profit
  const lossQ = /\blos(e|es|ing|t)\b[^.?]*\b(most|more|biggest|largest|highest|much)\b|\b(biggest|largest|most|highest|worst)\s+(loss|losses|loss[\s-]?making)\b|\bloss[\s-]?makers?\b/.test(q);
  if (lossQ && !measure && (!numCol || /^profit|margin/i.test(numCol.name)) && f.find('profit')) { numCol = f.find('profit')!; if (dir || QUESTION.test(q)) dir = 'low'; }
  // "which ship mode has the most customers": count the different customers, not their rows
  const countedDim = dims.find(m => m.col !== target && m.col !== group && afterSuperlative(m) && (m.col.p.role === 'id' || m.col.p.role === 'entity') && !onePerRow(f, m.col));
  const how: How = avgWord ? 'avg' : medWord ? 'median' : sumWord ? 'sum' : 'value';
  if (measure) { /* already set: oldest or newest */ }
  else if (countedDim && !numCol) { const k = keyFor(f, countedDim.col); measure = { col: k, how: 'distinct', label: `number of different ${pluralize(nounOf(f, k))}` }; }
  else if (numCol) measure = { col: numCol, how, label: spoken(numCol) };
  else if (flags.length) measure = { col: flags[0].col, how: 'rate', label: `${spoken(flags[0].col)} rate` };
  else if (countEntity || (target && !onePerRow(f, target) && /\b(most|least|fewest|more|less|many)\s+(\w+\s+)?(company|companies|firm|firms|one|ones|people|employee|employees|customer|customers|row|rows|record|records|entries|members|staff|products|items|orders)\b/.test(q))) measure = { col: null, how: 'count', label: `number of ${rowsWord(f)}` };
  else if (dir && /\b(employer|employ\w*|headcount|workforce|staff|people)\b/.test(q) && f.sheetCols.some(c => isNumber(c) && /employ|headcount|staff|workforce|people|team\s*size/i.test(c.name))) {
    const c = f.sheetCols.find(c => isNumber(c) && /employ|headcount|staff|workforce|people|team\s*size/i.test(c.name))!;
    measure = { col: c, how, label: spoken(c) };
    if (!target) target = namingCol(f);
  } else if (dir && (MONEY_TALK.test(q) || (target && onePerRow(f, target)))) {
    const money = f.profile.money ? f.col(f.profile.money.name) : undefined;
    const m = money ?? (f.profile.measures[0] ? f.col(f.profile.measures[0].name) : undefined);
    if (m) measure = { col: m, how, label: spoken(m) };
  } else if (dir && target) measure = { col: null, how: 'count', label: `number of ${rowsWord(f)}` };

  // the rows the question is about
  const mask = new Uint8Array(f.n).fill(1);
  for (const cd of conds) { const v = f.num(cd.col); for (let i = 0; i < f.n; i++) if (!(isFinite(v[i]) && cd.test(v[i]))) mask[i] = 0; }
  const byCol = new Map<Col, Set<string>>();
  for (const v of filters) { let s = byCol.get(v.col); if (!s) byCol.set(v.col, s = new Set()); s.add(v.value!.toLowerCase()); }
  for (const [c, vals] of byCol) { const t = f.txt(c); for (let i = 0; i < f.n; i++) if (!vals.has(t[i].toLowerCase())) mask[i] = 0; }
  // "in Retail" for places and groups, "where gender is Female" for everything else
  const label0 = (c: Col, vals: Set<string>) => [...vals].map(v => f.txt(c).find(t => t.toLowerCase() === v) ?? v).join(' or ');
  const placeLike = (c: Col) => /industr|sector|department|dept|region|zone|state|city|country|location|branch|categor|segment|team|division|unit|market|channel|store|area|territor|practice|site|office|plant|province|district/i.test(c.name);
  const inParts = [...byCol].filter(([c]) => placeLike(c) || c.p.role === 'entity'), whereParts = [...byCol].filter(([c]) => !placeLike(c) && c.p.role !== 'entity');
  const whereText = inParts.map(([c, vals]) => label0(c, vals)).join(', ');
  const isText = whereParts.map(([c, vals]) => `${spoken(c)} is ${label0(c, vals)}`);
  const scope = (whereText ? ` in ${whereText}` : '') + (isText.length ? ` where ${list(isText)}` : '') + (conds.length ? ` with ${list(conds.map(c => c.text))}` : '');
  const kept = mask.reduce((a, b) => a + b, 0);
  const used = (a: Analysis) => {
    for (const c of [target, group, measure?.col]) if (c) f.note(c === measure?.col ? 'measured by' : c === group ? 'split by' : 'answer from', c.name);
    for (const [c] of byCol) f.note('filtered by', c.name);
    a.used = f.usedColumns();
    const mc = measure?.col;
    if (mc?.virtual) a.assumptions.push(mc.p.note && mc.p.note !== 'worked out from other columns' ? `${cap(spoken(mc))} is ${mc.p.note}.` : `${mc.name} is worked out from the other columns.`);
  };

  // ── two or more things side by side: "are men paid more than women", "compare Sales and HR" ──
  const cmp = [...byCol].find(([, vals]) => vals.size >= 2);
  if (cmp && (/\b(compare|comparison|compared|versus|vs|than|difference|differ|between|against|or)\b/.test(q) || cmp[1].size >= 2)) {
    const [cc, vals] = cmp;
    const rest = new Uint8Array(f.n).fill(1);
    for (const [c, vs] of byCol) if (c !== cc) { const t = f.txt(c); for (let i = 0; i < f.n; i++) if (!vs.has(t[i].toLowerCase())) rest[i] = 0; }
    for (const cd of conds) { const v = f.num(cd.col); for (let i = 0; i < f.n; i++) if (!(isFinite(v[i]) && cd.test(v[i]))) rest[i] = 0; }
    const t = f.txt(cc);
    const parts = [...vals].map(v => ({ label: f.txt(cc).find(x => x.toLowerCase() === v) ?? v, idx: [...rest.keys()].filter(i => rest[i] && t[i].toLowerCase() === v) })).filter(p => p.idx.length);
    if (parts.length >= 2) {
      // what to compare them on: the number named, else what the words point to, else how many there are
      let m: Measure | null = measure && measure.col ? { ...measure } : null;
      if (!m && /\b(paid|pay|salar\w*|earn\w*|income|wage\w*)\b/.test(q)) { const c = f.find('salary'); if (c) m = { col: c, how: 'avg', label: spoken(c) }; }
      if (!m && flags[0]) m = { col: flags[0].col, how: 'rate', label: `${spoken(flags[0].col)} rate` };
      // nothing named: single rows (two companies) are compared on the main amount, groups on how many they hold
      if (!m && parts.every(p => p.idx.length === 1)) { const c = f.profile.money ? f.col(f.profile.money.name) : undefined; if (c) m = { col: c, how: 'sum', label: spoken(c) }; }
      if (m && m.how === 'value') m.how = parts.every(p => p.idx.length === 1) ? 'sum' : (m.col?.p.agg === 'avg' || /\b(paid|pay|salar|earn|income|wage|average|typical)\w*/.test(q) || m.col?.p.kind === 'rate' || m.col?.p.kind === 'percent' ? 'avg' : 'sum');
      const rows = parts.map(p => ({ label: p.label, n: p.idx.length, v: m ? aggregate(f, m, p.idx) : p.idx.length })).sort((x, y) => y.v - x.v);
      const mm: Measure = m ?? { col: null, how: 'count', label: `number of ${rowsWord(f)}` };
      const word = combined(mm) ? '' : mm.how === 'avg' ? 'average ' : mm.how === 'sum' ? 'total ' : mm.how === 'median' ? 'median ' : '';
      const a = base(f, `${list(rows.map(r => r.label))} compared`, question);
      const hi = rows[0], lo = rows[rows.length - 1];
      const gap = lo.v ? (hi.v - lo.v) / Math.abs(lo.v) : NaN;
      const pctLike = mm.how === 'rate' || mm.col?.p.kind === 'percent';
      const fine = pctLike && show(mm, hi.v) === show(mm, lo.v);
      const showC = (m0: Measure, v: number) => (fine ? fmtPct(v, 2) : show(m0, v));
      const by = pctLike ? `${((hi.v - lo.v) * 100).toFixed(fine ? 2 : 1)} points higher` : gap >= 1 ? `${(hi.v / lo.v).toFixed(1)} times as ${mm.how === 'count' ? 'many' : 'much'}` : `${(gap * 100).toFixed(1)}% more`;
      a.headline = rows.length === 2
        ? `${hi.label} has ${mm.how === 'count' ? `more ${rowsWord(f)}` : `the higher ${word}${mm.label}`}: ${showC(mm, hi.v)} against ${showC(mm, lo.v)} for ${lo.label}${isFinite(gap) && hi.v !== lo.v ? `, ${by}` : ''}.`
        : `By ${word}${mm.label}: ${list(rows.map(r => `${r.label} ${show(mm, r.v)}`))}.`;
      // "are men paid more than women": say yes or no first
      const claim = /\b(more|higher|bigger|larger|greater|better|less|lower|smaller|fewer|worse)\s+than\b/.exec(q);
      if (claim && rows.length === 2 && hi.v !== lo.v) {
        const order = filters.filter(v => v.col === cc).sort((x, y) => x.start - y.start).map(v => v.value!.toLowerCase());
        const first = order[0];
        const saysFirstHigher = /more|higher|bigger|larger|greater|better/.test(claim[1]);
        const firstIsHigher = hi.label.toLowerCase() === first;
        if (first) a.headline = `${saysFirstHigher === firstIsHigher ? 'Yes' : 'No'}. ${a.headline}`;
      }
      if (hi.v === lo.v) a.headline = `${list(rows.map(r => r.label))} have the same ${word}${mm.label}: ${show(mm, hi.v)}.`;
      if (mm.how !== 'count') a.findings.push(`Rows compared: ${list(rows.map(r => `${r.label} ${fmtNum(r.n, 0)}`))}.`);
      const extra = f.profile.measures.map(p => f.col(p.name)).filter((c): c is Col => !!c && isNumber(c) && c !== mm.col).slice(0, 3);
      for (const c of extra) {
        const how: Measure = { col: c, how: c.p.agg === 'avg' || mm.how === 'avg' || mm.how === 'count' ? 'avg' : 'sum', label: spoken(c) };
        a.findings.push(`${cap(how.how === 'avg' ? 'average ' : 'total ')}${how.label}: ${list(rows.map(r => `${r.label} ${show(how, aggregate(f, how, parts.find(p => p.label === r.label)!.idx))}`))}.`);
      }
      a.tables.push({ title: `${spoken(cc)} compared`, headers: [cc.name, cap(`${word}${mm.label}`), `Number of ${rowsWord(f)}`], rows: rows.map(r => [r.label, r.v, r.n]), formats: [undefined, mm.how === 'rate' ? '0.0%' : '#,##0.##', '#,##0'], chart: { label: 0, value: 1, type: 'bar' } });
      f.note('compared', cc.name); if (mm.col) f.note('measured by', mm.col.name);
      a.used = f.usedColumns();
      return a;
    }
  }

  // ── a single thing looked up: "how much revenue does Infosys make", "tell me about Infosys" ──
  const entityHit = filters.find(v => v.col.p.role === 'entity' || v.col.p.role === 'id' || onePerRow(f, v.col));
  if (entityHit && !dir && !countQ && kept >= 1 && kept <= 3) {
    const rows = [...mask.keys()].filter(i => mask[i]);
    const i = rows[0];
    const name = entityHit.value!;
    const a = base(f, cap(name), question);
    const nums = (numCol ? [numCol] : f.sheetCols.filter(isNumber).slice(0, 6));
    const facts = nums.map(c => {
      const v = f.num(c)[i];
      if (!isFinite(v)) return null;
      // where it stands among all rows
      const all = f.num(c); let above = 0, n = 0; for (let k = 0; k < f.n; k++) if (isFinite(all[k])) { n++; if (all[k] > v) above++; }
      return { c, v, rank: above + 1, n };
    }).filter((x): x is { c: Col; v: number; rank: number; n: number } => !!x);
    const lead = facts[0];
    const cats = f.sheetCols.filter(c => c !== entityHit.col && (c.p.role === 'category' || c.p.role === 'bucket' || c.p.role === 'flag') && f.txt(c)[i]).slice(0, 4);
    a.headline = lead
      ? `${name} has ${spoken(lead.c)} of ${withUnit(lead.c, lead.v)}, ranked ${fmtNum(lead.rank, 0)} of ${fmtNum(lead.n, 0)} ${rowsWord(f)}.`
      : `${name}: ${cats.map(c => `${spoken(c)} ${f.txt(c)[i]}`).join(', ')}.`;
    if (lead && cats.length) a.headline += ` It is in ${list(cats.slice(0, 2).map(c => `${f.txt(c)[i]} (${spoken(c)})`))}.`;
    for (const x of facts.slice(1)) a.findings.push(`${cap(spoken(x.c))}: ${withUnit(x.c, x.v)}, ranked ${fmtNum(x.rank, 0)} of ${fmtNum(x.n, 0)}.`);
    if (rows.length > 1) a.findings.push(`${name} appears on ${rows.length} rows; the first is shown.`);
    a.tables.push({ title: name, headers: ['Field', 'Value'], rows: f.sheetCols.filter(c => c.p.role !== 'empty').map(c => [c.name, c.raw[i] as Cell ?? null]) });
    if (numCol) f.note('measured by', numCol.name);
    f.note('found in', entityHit.col.name);
    a.used = f.usedColumns();
    return a;
  }

  // ── "is there any company in Gujarat with revenue under 10", "list companies with more than 1000 employees" ──
  if (conds.length && !dir && !countQ) {
    const name = target && onePerRow(f, target) ? target : namingCol(f);
    if (!name) return null;
    const idx = [...mask.keys()].filter(i => mask[i]);
    const m0 = conds[0].col;
    const v = f.num(m0);
    idx.sort((x, y) => v[x] - v[y]);
    const noun = nounOf(f, name), many = pluralize(noun);
    const a = base(f, `${cap(many)}${scope}`.slice(0, 60), question);
    const ctx = contextCol(f, name)[0];
    const say = (i: number) => `${f.txt(name)[i]} (${[ctx ? f.txt(ctx)[i] : '', withUnit(m0, v[i])].filter(Boolean).join(', ')})`;
    if (!idx.length) {
      // the nearest one, so a "no" still helps
      const base0 = new Uint8Array(f.n).fill(1);
      for (const [c, vals] of byCol) { const t = f.txt(c); for (let i = 0; i < f.n; i++) if (!vals.has(t[i].toLowerCase())) base0[i] = 0; }
      const pool = [...base0.keys()].filter(i => base0[i] && isFinite(v[i])).sort((x, y) => v[x] - v[y]);
      a.headline = `No, there is no ${noun}${scope}.${pool.length ? ` The lowest ${spoken(m0)}${whereText ? ` in ${whereText}` : ''} is ${say(pool[0])} and the highest is ${say(pool[pool.length - 1])}.` : ''}`;
    } else {
      const inScope = whereText ? ` in ${whereText}` : '', has = list(conds.map(c => c.text));
      a.headline = `${/\b(is|are) there\b|\bany\b/.test(q) ? 'Yes, ' : ''}${fmtNum(idx.length, 0)} ${idx.length === 1 ? noun : many}${inScope} ${idx.length === 1 ? 'has' : 'have'} ${has}${idx.length <= 6 ? `: ${list(idx.map(say))}` : `, from ${say(idx[0])} to ${say(idx[idx.length - 1])}`}.`;
      a.headline = cap(a.headline);
      const headers = [name.name, ...(ctx ? [ctx.name] : []), m0.name];
      a.tables.push({ title: cap(many), headers, rows: idx.slice(0, 500).map(i => [f.txt(name)[i], ...(ctx ? [f.txt(ctx)[i]] : []), v[i]]), formats: headers.map((_, k) => (k === headers.length - 1 ? '#,##0.##' : undefined)), chart: idx.length > 1 && idx.length <= 40 ? { label: 0, value: headers.length - 1, type: 'bar' } : undefined });
    }
    for (const cd of conds) f.note('condition', cd.col.name);
    f.note('answer from', name.name); used(a);
    return a;
  }

  // ── counting: "how many companies are in Retail", "how many industries", "how many in each state" ──
  if (countQ && !dir) {
    const counted = dims.find(m => m.col !== group && !prepBefore(m));
    const a = base(f, 'Count', question);
    // "how many industries": the number of different values
    if (counted && !onePerRow(f, counted.col) && counted.col !== target || (counted && !subjectNamed && !onePerRow(f, counted.col))) {
      const gs = groupBy(f, counted.col, mask);
      const what = pluralize(spoken(counted.col));
      a.title = `Number of ${what}`;
      a.headline = `There ${gs.length === 1 ? 'is' : 'are'} ${fmtNum(gs.length, 0)} different ${gs.length === 1 ? spoken(counted.col) : what}${scope}${gs.length <= 12 ? `: ${list(gs.map(g => g.label))}` : ''}.`;
      if (gs.length > 12) a.findings.push(`The most common are ${list(gs.slice(0, 5).map(g => `${g.label} (${fmtNum(g.idx.length, 0)})`))}.`);
      a.tables.push({ title: cap(what), headers: [counted.col.name, `Number of ${rowsWord(f)}`], rows: gs.map(g => [g.label, g.idx.length]), formats: [undefined, '#,##0'], chart: { label: 0, value: 1, type: 'bar' } });
      f.note('counted', counted.col.name); used(a);
      return a;
    }
    const many = rowsWord(f);
    // "how many employees left", "how many deployable": the rows where a yes/no column is on
    const flagC = flags[0]?.col;
    if (flagC) {
      const b = binaryOf(f, flagC, false).v;
      const on = (idx: number[]) => idx.reduce((k, i) => k + (b[i] === 1 ? 1 : 0), 0);
      const idx = [...mask.keys()].filter(i => mask[i]);
      const k = on(idx);
      const yes = binaryOf(f, flagC, false).yes;
      a.title = `${cap(spoken(flagC))}: ${yes}`;
      a.headline = `${fmtNum(k, 0)} of ${fmtNum(idx.length, 0)} ${many}${scope} (${fmtPct(idx.length ? k / idx.length : NaN)}) ${!/^(yes|no|y|n|true|false|1|0)$/i.test(yes) ? `are ${yes}` : /^[a-z]+(ed|able|ible|ive)$/i.test(flagC.name.trim()) ? `are ${flagC.name.trim().toLowerCase()}` : `have ${flagC.name} ${yes}`}.`;
      if (group) {
        const gs = groupBy(f, group, mask).map(g => ({ label: g.label, k: on(g.idx), n: g.idx.length })).sort((x, y) => y.k / y.n - x.k / x.n);
        if (gs.length) a.headline += ` By ${spoken(group)}, ${gs[0].label} has the highest share (${fmtPct(gs[0].k / gs[0].n)}) and ${gs[gs.length - 1].label} the lowest (${fmtPct(gs[gs.length - 1].k / gs[gs.length - 1].n)}).`;
        a.tables.push({ title: `${spoken(flagC)} by ${spoken(group)}`, headers: [group.name, `${flagC.name} ${yes}`, `Number of ${many}`, 'Share'], rows: gs.map(g => [g.label, g.k, g.n, g.n ? g.k / g.n : null]), formats: [undefined, '#,##0', '#,##0', '0.0%'], chart: { label: 0, value: 3, type: 'bar' } });
      }
      f.note('counted', flagC.name); used(a);
      return a;
    }
    if (group) {
      const gs = groupBy(f, group, mask);
      a.title = `${cap(many)} by ${spoken(group)}`;
      a.headline = `${cap(many)}${scope} by ${spoken(group)}: ${list(gs.slice(0, 4).map(g => `${g.label} has ${fmtNum(g.idx.length, 0)}`))}${gs.length > 4 ? `, and ${gs.length - 4} more` : ''}. ${fmtNum(kept, 0)} in total.`;
      a.tables.push({ title: a.title, headers: [group.name, `Number of ${many}`, 'Share'], rows: gs.map(g => [g.label, g.idx.length, kept ? g.idx.length / kept : null]), formats: [undefined, '#,##0', '0.0%'], chart: { label: 0, value: 1, type: 'bar' } });
      used(a);
      return a;
    }
    if (!filters.length && !conds.length && !subjectNamed) return null;
    a.title = `Number of ${many}`;
    a.headline = `There ${kept === 1 ? 'is' : 'are'} ${fmtNum(kept, 0)} ${kept === 1 ? rowWord(f) : many}${scope}${filters.length && f.n ? `, ${fmtPct(kept / f.n)} of all ${fmtNum(f.n, 0)}` : ''}.`;
    used(a);
    return a;
  }

  // ── a total or average: "what is the total revenue in Retail", "average revenue per industry" ──
  if (!dir && measure?.col && (sumWord || avgWord || medWord || longQ || /\bhow much\b/.test(q) || (/\bwhat\b/.test(q) && !target))) {
    // "total sales by month" is a trend: the chart answers it, with its own words
    if (/\b(by|per|each|every|over)\s+(the\s+)?(day|week|month|quarter|year|date|time|period)s?\b|\b(monthly|weekly|quarterly|yearly|daily|trend|over time)\b/.test(q)) return null;
    if (measure.how === 'value') measure.how = measure.col.p.agg === 'avg' ? 'avg' : 'sum';
    const idx = [...mask.keys()].filter(i => mask[i]);
    const word = combined(measure) ? '' : { sum: 'Total', avg: 'Average', median: 'Median', rate: '', count: 'Number of', value: 'Total', distinct: 'Number of different' }[measure.how];
    const a = base(f, `${word} ${measure.label}`.trim(), question);
    const overall = aggregate(f, measure, idx);
    const split = group ?? (target && !onePerRow(f, target) ? target : undefined);
    a.headline = `${word ? `${word} ${measure.label}` : cap(measure.label)}${scope} is ${show(measure, overall)}${measure.col.combine ? '' : `, across ${fmtNum(idx.length, 0)} ${rowsWord(f)}`}.`;
    if (split) {
      const rows = groupBy(f, split, mask).map(g => ({ label: g.label, v: aggregate(f, measure!, g.idx), n: g.idx.length })).filter(r => isFinite(r.v)).sort((x, y) => y.v - x.v);
      if (rows.length) {
        a.headline += ` By ${spoken(split)}, ${rows[0].label} is highest at ${show(measure, rows[0].v)} and ${rows[rows.length - 1].label} lowest at ${show(measure, rows[rows.length - 1].v)}.`;
        // a ratio over distinct things (orders per customer) can sit outside every group when the same thing appears in several groups
        if (measure.col.combine && (overall > rows[0].v || overall < rows[rows.length - 1].v)) a.findings.push(`The overall figure sits outside the range of the groups because some of what it counts appears under more than one ${spoken(split)}: each is counted once overall, but once in every ${spoken(split)} it appears in.`);
        a.tables.push({ title: `${word} ${measure.label} by ${spoken(split)}`.trim(), headers: [split.name, `${word} ${measure.label}`.trim(), `Number of ${rowsWord(f)}`], rows: rows.map(r => [r.label, r.v, r.n]), formats: [undefined, measure.how === 'rate' ? '0.0%' : '#,##0.##', '#,##0'], chart: { label: 0, value: 1, type: 'bar' } });
        group = split;
      }
    }
    used(a);
    return a;
  }

  // ── picking the most or least: "which company has the least sales in each industry" ──
  if (!dir || !target || !measure) return null;
  // a yes/no rate per single row (100% or 0%) says nothing: answer by the group it is in instead
  if (measure.how === 'rate' && onePerRow(f, target)) { const g = contextCol(f, target)[0]; if (!g) return null; target = g; }
  if (measure.how === 'value') measure.how = onePerRow(f, target) ? 'value' : measure.col?.p.agg === 'avg' ? 'avg' : 'sum';
  const word = combined(measure) ? '' : measure.how === 'avg' ? 'average ' : measure.how === 'median' ? 'median ' : measure.how === 'sum' ? 'total ' : '';
  const label = measure.how === 'count' ? rowsWord(f) : measure.how === 'distinct' ? `number of different ${pluralize(nounOf(f, measure.col!))}` : `${word}${measure.label}`;
  const lowest = dir === 'low';
  const timeQ = !!tc && measure.col === tc.c;
  // "the fewest employees", not "the lowest employees"
  const countable = !!measure.col && (measure.how === 'value' || measure.how === 'sum') && (measure.col.p.kind === 'quantity' || /^[a-z ]*[^s]s$/.test(spoken(measure.col)) && !/sales|revenues|earnings|profits|wages|returns|hours|days|years|minutes/.test(spoken(measure.col)));
  const ageLike = timeQ && tc!.older === 'high';
  const superl = timeQ ? ((dir === tc!.older) ? 'oldest' : ageLike ? 'youngest' : 'newest') : countable || measure.how === 'count' ? (lowest ? 'fewest' : 'most') : lowest ? 'lowest' : 'highest';
  const otherEnd = timeQ ? (superl === 'oldest' ? (ageLike ? 'youngest' : 'newest') : 'oldest') : countable || measure.how === 'count' ? (lowest ? 'most' : 'fewest') : lowest ? 'highest' : 'lowest';
  const whatOne = nounOf(f, target);
  const each = (sel: ArrayLike<number>) => {
    const how: Measure = measure!.how === 'value' ? { ...measure!, how: measure!.col ? 'sum' : 'count' } : measure!;
    const rows = groupBy(f, target!, sel).map(g => ({ label: g.label, v: aggregate(f, how, g.idx), n: g.idx.length })).filter(r => r.n > 0 && isFinite(r.v));
    rows.sort((x, y) => (lowest ? x.v - y.v : y.v - x.v));
    return rows;
  };
  const allIdx = [...mask.keys()].filter(i => mask[i]);
  const ranked = each(mask);
  if (!ranked.length) return null;
  const tiedWith = (rows: { label: string; v: number }[]) => rows.filter(r => r.v === rows[0].v);
  const a = base(f, timeQ ? `${cap(superl)} ${whatOne}` : `${cap(superl)} ${label}`, question);
  const numFmt = measure.how === 'rate' ? '0.0%' : measure.how === 'count' ? '#,##0' : '#,##0.##';
  const where = (label0: string) => {
    // the context of a single row: its group or category ("Agri/Food")
    if (!onePerRow(f, target!)) return '';
    const i = allIdx.find(k => f.txt(target!)[k] === label0);
    if (i === undefined) return '';
    const ctx = (group ? [group] : contextCol(f, target!)).map(c => f.txt(c)[i]).filter(Boolean);
    return ctx.join(', ');
  };
  const named = (label0: string, v?: number) => { const w = where(label0); const parts = [w, v === undefined ? '' : show(measure!, v)].filter(Boolean); return `${label0}${parts.length ? ` (${parts.join(', ')})` : ''}`; };

  if (group) {
    const gs = groupBy(f, group, mask);
    const per = gs.map(g => { const sel = new Uint8Array(f.n); for (const i of g.idx) sel[i] = 1; return { g: g.label, rows: each(sel) }; }).filter(x => x.rows.length);
    const overall = ranked[0];
    a.title = `${cap(superl)} ${label} in each ${spoken(group)}`;
    a.headline = `${named(overall.label)} has the ${superl} ${label} overall${scope}, at ${show(measure, overall.v)}. In each ${spoken(group)}, the ${whatOne} with the ${superl} ${label} is: ${list(per.slice(0, 4).map(x => `${tiedWith(x.rows).map(r => r.label).join(' and ')} in ${x.g} (${show(measure!, x.rows[0].v)})`))}${per.length > 4 ? `, and ${per.length - 4} more below` : ''}.`;
    for (const x of per.slice(4, 30)) a.findings.push(`${x.g}: ${tiedWith(x.rows).map(r => r.label).join(' and ')}, ${show(measure, x.rows[0].v)}.`);
    const rows: Cell[][] = [];
    for (const x of per) for (const r of x.rows.slice(0, topN)) rows.push([x.g, r.label, r.v]);
    a.tables.push({ title: `${cap(superl)} ${whatOne} in each ${spoken(group)}`, headers: [group.name, target.name, cap(label)], rows, formats: [undefined, undefined, numFmt], chart: { label: 1, value: 2, type: 'bar' } });
  } else {
    const top = ranked.slice(0, Math.max(topN, 1));
    const ties = tiedWith(ranked);
    const other = ranked[ranked.length - 1];
    const many = pluralize(whatOne);
    if (topN > 1) {
      a.title = rankQ ? `${cap(pluralize(whatOne))} ranked by ${label}` : `${lowest ? 'Bottom' : 'Top'} ${top.length} by ${label}`;
      a.headline = rankQ ? `${cap(pluralize(whatOne))}${scope} ranked by ${label}, highest first: ${list(top.map(r => named(r.label, r.v)))}.` : `The ${top.length} ${pluralize(whatOne)} with the ${superl} ${label}${scope} are ${list(top.map(r => named(r.label, r.v)))}.`;
    } else {
      const names = ties.length > 1 && ties.length <= 5 ? `${list(ties.map(r => r.label))} are tied with` : `${named(top[0].label)} has`;
      if (timeQ && !onePerRow(f, target)) {
        a.headline = `${named(top[0].label)} has the ${superl} ${rowsWord(f)} on average${scope} (${label} ${show(measure, top[0].v)}), out of ${fmtNum(ranked.length, 0)} ${many}.`;
        if (ranked.length > 1) a.headline += ` ${other.label} has the ${otherEnd} (${show(measure, other.v)}).`;
      } else if (timeQ) {
        a.headline = `${ties.length > 1 && ties.length <= 5 ? `${list(ties.map(r => named(r.label)))} are` : `${named(top[0].label)} is`} the ${superl} ${ties.length > 1 && ties.length <= 5 ? pluralize(whatOne) : whatOne}${scope} (${label} ${show(measure, top[0].v)}), out of ${fmtNum(ranked.length, 0)} ${many}.`;
        if (ranked.length > 1) a.headline += ` The ${otherEnd} is ${other.label} (${show(measure, other.v)}).`;
      } else {
        a.headline = `${names} the ${superl} ${label}${scope}: ${show(measure, top[0].v)}, out of ${fmtNum(ranked.length, 0)} ${many}.`;
        if (ranked.length > 1) a.headline += ` ${other.label} has the ${otherEnd}, at ${show(measure, other.v)}.`;
      }
    }
    // a share of the whole means something when the numbers add up
    if (!onePerRow(f, target) && (measure.how === 'sum' || measure.how === 'count')) {
      const total = ranked.reduce((s, r) => s + r.v, 0);
      if (total > 0 && ranked[0].v >= 0) a.findings.push(`${ranked[0].label} is ${fmtPct(ranked[0].v / total)} of the ${label} across all ${fmtNum(ranked.length, 0)} ${many}.`);
    }
    if (ranked.length > 2) {
      const mid = ranked[Math.floor(ranked.length / 2)];
      a.findings.push(`The middle ${sing(whatOne)} is ${mid.label} at ${show(measure, mid.v)}.`);
    }
    const list10 = ranked.slice(0, Math.max(10, topN));
    const t: ResultTable = { title: `${cap(superl)} ${label}`, headers: [target.name, cap(label)], rows: list10.map(r => [r.label, r.v]), formats: [undefined, numFmt], chart: { label: 0, value: 1, type: 'bar' } };
    if (onePerRow(f, target)) {
      // the group each one belongs to, when there is an obvious one
      const ctx = contextCol(f, target)[0];
      if (ctx) { t.headers.splice(1, 0, ctx.name); t.formats!.splice(1, 0, undefined); t.chart = { label: 0, value: 2, type: 'bar' }; t.rows = t.rows.map(r => { const i = allIdx.find(k => f.txt(target!)[k] === r[0]); return [r[0], i === undefined ? null : f.txt(ctx)[i] || null, r[1]]; }); }
    }
    a.tables.push(t);
  }
  if (measure.col && measure.how === 'value' && !onePerRow(f, target)) a.assumptions.push(`${measure.col.name} was added up for each ${whatOne}.`);
  if (measure.how === 'count') a.assumptions.push(`Counted the ${rowsWord(f)} for each ${whatOne}.`);
  used(a);
  return a;
}
