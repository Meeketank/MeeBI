// Reading a question into a plan: which number it is about (a measure or a column), how it is
// split (by a column, or by month or year of the main date), which rows it keeps (values named
// in the sentence, years, quarters, months, "last year"), and what is asked of it (the value,
// the highest or lowest, a share, a trend, a comparison, growth, or whether two numbers move
// together). Everything is matched against the open file's own headings and values, so it
// works on any data without knowing any file in advance.

import type { FieldRef, VisualFilter, DateLevel } from '../types';
import type { Model } from '../model';
import { buildPhrases, matchPhrases, type Phrase } from '../nlq';
import { profileWorkbook, sensibleAgg, type TableProfile, type ColumnProfile } from '../understand';
import { serialToParts } from '../values';

export type Op = 'value' | 'rank' | 'share' | 'trend' | 'compare' | 'growth' | 'correlate' | 'breakdown';

export interface Plan {
  op: Op;
  /** the number asked about (first) and any second number (correlate, or shown alongside) */
  values: FieldRef[];
  /** how it is split, if at all */
  dim?: FieldRef;
  filters: VisualFilter[];
  /** for rank: how many and which end */
  n?: number;
  dir?: 'desc' | 'asc';
  /** for compare: the items (keys of `compareOn`) */
  compare?: { field: FieldRef; keys: string[]; labels: string[] };
  /** for growth: two periods */
  periods?: { field: FieldRef; from: TimeSel; to: TimeSel };
  /** in words, what rows are kept ("in 2024", "for Furniture") */
  scope: string[];
  /** the table everything is about */
  table: string;
  /** what was recognised, for judging how sure the reading is */
  found: number;
  /** the question named no number, so the main one of the table was assumed */
  assumedValue?: boolean;
  /** the words asked, for judging tone ("why did it drop") */
  question?: string;
  /** only the items below zero ("which countries lose money") */
  negativeOnly?: boolean;
}

export interface TimeSel { label: string; range: [number, number]; level: DateLevel; key: string }

const MONTHS = ['january', 'february', 'march', 'april', 'may', 'june', 'july', 'august', 'september', 'october', 'november', 'december'];
const MON3 = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
const monthOf = (w: string) => MONTHS.findIndex(m => w.length >= 3 && m.startsWith(w.slice(0, 3)));
const serial = (y: number, m: number, d: number) => Math.round((Date.UTC(y, m - 1, d) - Date.UTC(1899, 11, 30)) / 86400000);
const endOfMonth = (y: number, m: number) => serial(m === 12 ? y + 1 : y, m === 12 ? 1 : m + 1, 1) - 1;

// phrases are built from every heading and value of the file, so they are kept per data version
const cache = new WeakMap<Model, { gen: number; tables: unknown; measures: unknown; phrases: Phrase[] }>();
export function phrasesFor(model: Model): Phrase[] {
  const hit = cache.get(model);
  if (hit && hit.gen === model.engine.generation && hit.tables === model.wb.tables && hit.measures === model.wb.measures) return hit.phrases;
  const phrases = buildPhrases(model);
  cache.set(model, { gen: model.engine.generation, tables: model.wb.tables, measures: model.wb.measures, phrases });
  return phrases;
}

export const norm = (s: string) => s.toLowerCase().replace(/[^a-z0-9À-ɏ%&]+/g, ' ').trim();

/** The table a question is about: the one its words point at, else the main (largest) one. */
export function mainProfile(model: Model, tableId?: string): TableProfile | undefined {
  const ps = profileWorkbook(model);
  return (tableId && ps.find(p => p.table.id === tableId)) || [...ps].sort((a, b) => b.rows * (b.measures.length + 1) - a.rows * (a.measures.length + 1))[0];
}

/** The date most questions about time mean: the table's trend date. */
export function mainDate(model: Model, tableId: string): FieldRef | undefined {
  const p = mainProfile(model, tableId);
  const d = p?.trendDate ?? p?.dates[0];
  return d ? { table: tableId, column: d.name } : undefined;
}

/** Date range of a date column (min, max serial). */
export function dateSpan(model: Model, f: FieldRef): [number, number] | null {
  const c = f.table && f.column ? model.column(f.table, f.column) : null;
  if (!c) return null;
  let lo = Infinity, hi = -Infinity;
  for (const v of c.ds.cols[c.idx]) if (typeof v === 'number') { if (v < lo) lo = v; if (v > hi) hi = v; }
  return isFinite(lo) ? [lo, hi] : null;
}

/** Years, quarters and months named in a sentence ("in 2024", "Q3 2023", "March 2025", "last year"). */
export function timesIn(q: string, model: Model, date: FieldRef | undefined): TimeSel[] {
  const out: TimeSel[] = [];
  if (!date) return out;
  const span = dateSpan(model, date);
  const lastYear = span ? serialToParts(span[1]).y : new Date().getFullYear();
  const s = ' ' + q.toLowerCase().replace(/[,]/g, ' ') + ' ';
  const used: [number, number][] = [];
  const take = (m: RegExpExecArray) => { used.push([m.index, m.index + m[0].length]); };
  const free = (m: RegExpExecArray) => !used.some(([a, b]) => m.index < b && m.index + m[0].length > a);
  let m: RegExpExecArray | null;
  // "q3 2024", "2024 q3", "quarter 3 of 2024"
  const qre = /\b(?:q([1-4])\s*(?:of\s*|fy\s*)?((?:19|20)\d{2})|((?:19|20)\d{2})\s*q([1-4])|quarter\s*([1-4])\s*(?:of\s*)?((?:19|20)\d{2}))\b/g;
  while ((m = qre.exec(s))) {
    const qn = +(m[1] ?? m[4] ?? m[5]), y = +(m[2] ?? m[3] ?? m[6]);
    out.push({ label: `Q${qn} ${y}`, range: [serial(y, qn * 3 - 2, 1), endOfMonth(y, qn * 3)], level: 'quarter', key: `q${y}-${qn}` });
    take(m);
  }
  // "march 2024", "mar 24", "2024 march"
  const mre = /\b(jan(?:uary)?|feb(?:ruary)?|mar(?:ch)?|apr(?:il)?|may|june?|july?|aug(?:ust)?|sep(?:t(?:ember)?)?|oct(?:ober)?|nov(?:ember)?|dec(?:ember)?)\s*[-/ ]?\s*((?:19|20)\d{2}|'?\d{2})\b/g;
  while ((m = mre.exec(s))) {
    if (!free(m)) continue;
    const mi = monthOf(m[1]); let y = +m[2].replace("'", '');
    if (y < 100) y += 2000;
    if (mi < 0) continue;
    out.push({ label: `${MON3[mi]} ${y}`, range: [serial(y, mi + 1, 1), endOfMonth(y, mi + 1)], level: 'yearMonth', key: `ym${y}-${mi + 1}` });
    take(m);
  }
  // relative years
  const rel: [RegExp, number][] = [[/\b(this|current|latest|the latest)\s+year\b/g, 0], [/\b(last|previous|prior)\s+year\b/g, -1], [/\byear\s+before\s+last\b/g, -2]];
  for (const [re, d] of rel) while ((m = re.exec(s))) { if (!free(m)) continue; const y = lastYear + d; out.push({ label: String(y), range: [serial(y, 1, 1), serial(y, 12, 31)], level: 'year', key: 'y' + y }); take(m); }
  // plain years, "fy2024" too
  const yre = /\b(?:fy\s*)?((?:19|20)\d{2})\b/g;
  while ((m = yre.exec(s))) {
    if (!free(m)) continue;
    const y = +m[1];
    if (span && (y < serialToParts(span[0]).y - 1 || y > serialToParts(span[1]).y + 1)) continue;   // a number, not a year of this data
    out.push({ label: String(y), range: [serial(y, 1, 1), serial(y, 12, 31)], level: 'year', key: 'y' + y });
    take(m);
  }
  return out.sort((a, b) => s.indexOf(a.label.toLowerCase().slice(0, 3)) - s.indexOf(b.label.toLowerCase().slice(0, 3)));
}

export const timeFilter = (date: FieldRef, t: TimeSel): VisualFilter => ({ field: { table: date.table, column: date.column }, op: 'between', value: String(t.range[0]), value2: String(t.range[1] + 0.99999) });

/** How a question splits by time: "by month", "which year", "monthly", "over time", "trend". */
export function timeLevelIn(q: string): DateLevel | undefined {
  const s = q.toLowerCase();
  if (/\b(by|per|each|every|which|what|best|worst)\s+(day\s+of\s+(the\s+)?week|weekday)\b|\bweekdays?\b/.test(s)) return 'weekday';
  if (/\b(by|per|each|every|which|what|in\s+which)\s+(quarter)s?\b|\bquarterly\b/.test(s)) return 'quarter';
  if (/\b(by|per|each|every|which|what|in\s+which|busiest|best|worst|peak)\s+(months?)\b|\bmonthly\b|\bmonth\s+(by|on|over)\s+month\b|\bmom\b/.test(s)) return 'yearMonth';
  if (/\b(by|per|each|every|which|what|in\s+which|best|worst)\s+(years?)\b|\b(yearly|annual(ly)?|year\s+(by|on|over)\s+year|yoy)\b/.test(s)) return 'year';
  if (/\b(by|per|each|which|what)\s+(day|date)s?\b|\bdaily\b/.test(s)) return 'day';
  if (/\b(trend|over\s+time|time\s+series|through\s+the\s+years|across\s+(the\s+)?(months|years)|history|timeline)\b/.test(s)) return 'yearMonth';
  return undefined;
}

const RANK_HI = /\b(highest|most|top|best|largest|biggest|greatest|max(imum)?|peak|leading|leader|strongest|maximum)\b/;
const RANK_LO = /\b(lowest|least|bottom|worst|smallest|fewest|min(imum)?|weakest|poorest)\b/;

/** Read a question into a plan, or null when it names nothing in the data. */
export function readPlan(question: string, model: Model): Plan | null {
  const q = ' ' + question.toLowerCase() + ' ';
  const tokens = norm(question).split(' ').filter(Boolean);
  if (!tokens.length) return null;
  const hits = matchPhrases(tokens, phrasesFor(model));
  const profiles = profileWorkbook(model);
  const colProfile = (f: FieldRef): ColumnProfile | undefined => profiles.find(p => p.table.id === f.table)?.columns.find(c => c.name === f.column);

  // words that say how to summarise
  const agg = /\b(average|avg|mean|typical)\b/.test(q) ? 'avg' as const : /\bmedian\b/.test(q) ? 'median' as const : /\b(total|sum|overall)\b/.test(q) ? 'sum' as const : undefined;
  const byIdx = tokens.findIndex((t, i) => i > 0 && (t === 'by' || t === 'per' || t === 'across' || (t === 'for' && tokens[i + 1] === 'each') || t === 'each'));

  const values: FieldRef[] = [];
  const dims: { f: FieldRef; at: number }[] = [];
  const valueHits: { f: FieldRef; key: string; label: string; at: number }[] = [];
  let tableHint: string | undefined;
  for (const h of hits) {
    const p = h.p;
    if (p.kind === 'value') { valueHits.push({ f: p.ref, key: p.value!, label: tokens.slice(h.start, h.end).join(' '), at: h.start }); continue; }
    if (p.kind === 'table') { tableHint ??= p.tableId; continue; }
    if (p.kind === 'measure') { values.push(p.ref); continue; }
    const prof = colProfile(p.ref);
    const isNum = p.type === 'number' && prof?.role === 'measure';
    const afterBy = byIdx >= 0 && h.start > byIdx;
    const which = h.start > 0 && /^(which|what|each|every|per|top|bottom|best|worst)$/.test(tokens[h.start - 1] ?? '') || /^\d+$/.test(tokens[h.start - 1] ?? '');
    if (isNum && !afterBy) {
      values.push({ ...p.ref, agg: agg && agg !== 'sum' ? agg : prof?.agg === 'avg' && !agg ? 'avg' : agg ?? sensibleAgg(prof) });
    } else if (p.type === 'date') {
      dims.push({ f: p.ref, at: h.start });
    } else if (!isNum) {
      // "how many customers" counts them; otherwise a text column splits the answer
      if (/\bhow\s+many\b|\bnumber\s+of\b|\bcount\b/.test(q) && !afterBy && !which && (prof?.role === 'entity' || prof?.role === 'id')) values.push({ ...p.ref, agg: 'countDistinct', label: `number of different ${p.ref.column}` });
      else dims.push({ f: p.ref, at: h.start });
    } else dims.push({ f: p.ref, at: h.start });
  }
  // "top 5 countries by profit": a number after "by" is what is ranked, not how it is split
  if (!values.length) {
    const numDim = dims.find(d => { const pr = colProfile(d.f); return pr?.role === 'measure' && pr.type === 'number'; });
    if (numDim && dims.some(d => d !== numDim && colProfile(d.f)?.role !== 'measure')) {
      const pr = colProfile(numDim.f);
      values.push({ ...numDim.f, agg: agg && agg !== 'sum' ? agg : pr?.agg ?? 'sum' });
      dims.splice(dims.indexOf(numDim), 1);
    }
  }
  const table = values.find(v => v.table)?.table ?? (values[0]?.measure ? model.measure(values[0].measure)?.tableId : undefined) ?? dims[0]?.f.table ?? valueHits[0]?.f.table ?? tableHint ?? mainProfile(model)?.table.id;
  if (!table) return null;
  const prof = mainProfile(model, table);
  const date = mainDate(model, table);
  const times = timesIn(question, model, date);
  const level = timeLevelIn(question);

  // nothing named to measure: "how many" counts the rows, otherwise the table's key number
  let assumedValue = false;
  if (!values.length) {
    if (/\bhow\s+many\b|\bnumber\s+of\b|\bcount\b/.test(q) || !prof?.money && !prof?.sums.length) {
      if (!prof) return null;
      const many = prof.subject.many === 'rows' ? `${model.table(table)?.name} rows` : prof.subject.many;
      values.push({ table, column: prof.countCol.name, agg: 'count', label: `number of ${many}` });
    } else {
      // money words point at profit or at sales without naming the column
      const profitWord = /\b(los(e|es|ing|t)\s+money|loss(es)?|unprofitab\w*|profitab\w*|margins?|in\s+the\s+red|earn(s|ed|ing)?|make\s+money|making\s+money)\b/.test(q);
      const profitCol = profitWord ? profitColumn(prof.sums) : undefined;
      if (profitCol) { values.push({ table, column: profitCol.name, agg: 'sum' }); }
      const main = profitCol ? undefined : model.wb.measures.find(m => m.tableId === table && !/\b(DATESYTD|SAMEPERIODLASTYEAR|DATEADD|TOTALYTD|PREVIOUS\w+)\s*\(|\[[^\]]*(last year|ytd|yoy)[^\]]*\]/i.test(m.formula));
      const col = prof.money ?? prof.sums[0] ?? prof.measures[0];
      if (profitCol) { /* already chosen */ }
      else if (main) values.push({ measure: main.id });
      else if (col) values.push({ table, column: col.name, agg: col.agg ?? 'sum' });
      else return null;
      assumedValue = !profitCol;
    }
  }

  // filters: values named in the sentence (several of one column mean "either")
  const filters: VisualFilter[] = [];
  const scope: string[] = [];
  const byCol = new Map<string, typeof valueHits>();
  for (const v of valueHits) { const k = `${v.f.table}|${v.f.column}`; const l = byCol.get(k) ?? []; if (!l.some(x => x.key === v.key)) l.push(v); byCol.set(k, l); }
  const compareWords = /\b(compare|comparison|versus|vs|difference|differ|against|better|worse|more\s+than|less\s+than|higher|lower|bigger|smaller)\b|\bor\b/.test(q);
  let compare: Plan['compare'];
  for (const vs of byCol.values()) {
    const f = { table: vs[0].f.table, column: vs[0].f.column };
    if (vs.length >= 2 && compareWords && !compare) { compare = { field: f, keys: vs.map(v => v.key), labels: vs.map(v => labelOfKey(model, f, v.key)) }; continue; }
    filters.push({ field: f, values: vs.map(v => v.key) });
    scope.push(`${list2(vs.map(v => labelOfKey(model, f, v.key)))}`);
  }

  // time: two periods with growth words compare them; otherwise the periods narrow the rows
  const growthWords = /\b(grow|grew|growth|change[ds]?|increase[ds]?|decrease[ds]?|decline[ds]?|rise|rose|fell|fall|drop(ped)?|from\b.*\bto\b|between\b.*\band\b|vs|versus|compared?)\b/.test(q);
  let periods: Plan['periods'];
  if (date && times.length >= 2 && growthWords) { const [a, b] = [times[0], times[1]].sort((x, y) => x.range[0] - y.range[0]); periods = { field: date, from: a, to: b }; }
  else if (date && times.length === 1) { filters.push(timeFilter(date, times[0])); scope.push(`in ${times[0].label}`); }
  else if (date && times.length >= 2) {
    // "in 2023 and 2024": both, as one range
    const lo = Math.min(...times.map(t => t.range[0])), hi = Math.max(...times.map(t => t.range[1]));
    filters.push(timeFilter(date, { label: '', range: [lo, hi], level: 'year', key: '' }));
    scope.push(`in ${list2(times.map(t => t.label))}`);
  }

  // the split: a time level, a named column after "by"/"which", or any named category
  let dim: FieldRef | undefined;
  const dateDim = dims.find(d => colProfile(d.f)?.type === 'date' || model.columnType(d.f) === 'date');
  if (level && (dateDim || date)) dim = { ...(dateDim?.f ?? date!), dateLevel: level };
  else {
    const named = dims.filter(d => d.f !== dateDim?.f);
    const pick = named.find(d => byIdx >= 0 && d.at > byIdx) ?? named.find(d => d.at > 0 && /^(which|what|each|every|per|top|bottom|best|worst|\d+)$/.test(tokens[d.at - 1])) ?? named[0];
    if (pick) dim = pick.f;
    else if (dateDim && /\b(when|which\s+date|what\s+date)\b/.test(q)) dim = { ...dateDim.f, dateLevel: 'day' };
  }
  const second = values[1];

  // what is asked
  let op: Op = 'value';
  let n: number | undefined, dir: 'desc' | 'asc' | undefined;
  const topN = /\b(?:top|best|highest|largest|biggest|leading)\s+(\d{1,3})\b|\b(\d{1,3})\s+(?:top|best|highest|largest|biggest)\b/.exec(q);
  const botN = /\b(?:bottom|worst|lowest|smallest|weakest)\s+(\d{1,3})\b|\b(\d{1,3})\s+(?:bottom|worst|lowest|smallest)\b/.exec(q);
  if (/\b(correlat\w*|relat(ed|ion|ionship)|associat\w*|link(ed)?\s+(to|with)|move\s+together|go\s+together|depend(s|ent)?\s+on|affect(s|ed)?|impact(s|ed)?|influence[sd]?|driv(e|es|en)\s+by)\b/.test(q) && second) op = 'correlate';
  else if (periods) op = 'growth';
  else if (compare) op = 'compare';
  else if (/\b(share|proportion|percent(age)?\s+of|what\s+%|what\s+percent|portion|fraction|contribut\w+)\b/.test(q)) op = 'share';
  else if (dim && (topN || botN || RANK_HI.test(q) || RANK_LO.test(q))) {
    op = 'rank';
    dir = botN || (RANK_LO.test(q) && !(topN)) ? 'asc' : 'desc';
    if (RANK_LO.test(q) && RANK_HI.test(q)) dir = q.search(RANK_LO) < q.search(RANK_HI) ? 'asc' : 'desc';
    n = topN ? +(topN[1] ?? topN[2]) : botN ? +(botN[1] ?? botN[2]) : 1;
  } else if (dim?.dateLevel && /\b(trend|over\s+time|grow|grew|growth|rising|falling|declin|increas|decreas|change|history|timeline|monthly|yearly|quarterly|by\s+(month|year|quarter))\b/.test(q)) op = 'trend';
  else if (/\b(grow|grew|growth|trend|rising|falling|declin\w*|increas\w*|decreas\w*)\b/.test(q) && date) { op = 'trend'; dim = { ...date, dateLevel: times.length ? 'yearMonth' : 'year' }; }
  else if (dim) op = 'breakdown';

  // "which products lose money": the items below zero, worst first
  let negativeOnly = false;
  if (dim && !dim.dateLevel && /\b(los(e|es|ing|t)\s+money|loss[\s-]*making|unprofitab\w*|in\s+the\s+red|below\s+zero|negative)\b/.test(q)) { op = 'rank'; dir = 'asc'; n = n && n > 1 ? n : 10; negativeOnly = true; }
  // a share needs something to be a share of: the named value inside the whole, or a split
  if (op === 'share' && !filters.some(f => f.values) && !dim) op = 'value';

  const found = hits.length + times.length + (level ? 1 : 0);
  return { op, values: values.slice(0, 2), dim, filters, n, dir, compare, periods, scope, table, found, assumedValue, question, negativeOnly };
}

const list2 = (xs: string[]) => (xs.length <= 1 ? xs[0] ?? '' : `${xs.slice(0, -1).join(', ')} or ${xs[xs.length - 1]}`);

/** The label of a category key as it appears in the data ("sfurniture" → "Furniture"). */
export function labelOfKey(model: Model, f: FieldRef, key: string): string {
  const hit = model.fieldCodes(f)?.keys.find(k => k.key === key);
  return hit?.label ?? key.replace(/^[snb]/, '');
}

/** The column that holds profit: named like it, or else the one money column that goes below zero. */
export function profitColumn<C extends { name: string; min?: number }>(sums: C[]): C | undefined {
  const named = sums.find(c => /profit|gain|earning|net\s*income|margin\s*(amount|amt|value)|p\s*&\s*l|pnl|surplus/i.test(c.name.replace(/[_-]+/g, ' ')));
  if (named) return named;
  const negative = sums.filter(c => (c.min ?? 0) < 0);
  return negative.length === 1 && sums.length > 1 ? negative[0] : undefined;
}
