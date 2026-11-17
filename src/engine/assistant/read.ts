// Reading a question into a plan: which number it is about (a measure or a column), how it is
// split (by a column, or by month or year of the main date), which rows it keeps (values named
// in the sentence, years, quarters, months, "last year"), and what is asked of it (the value,
// the highest or lowest, a share, a trend, a comparison, growth, or whether two numbers move
// together). Everything is matched against the open file's own headings and values, so it
// works on any data without knowing any file in advance.

import type { FieldRef, VisualFilter, DateLevel, CondOp } from '../types';
import type { Model } from '../model';
import { buildPhrases, matchPhrases, type Phrase, ENTITY_WORDS } from '../nlq';
import { profileWorkbook, sensibleAgg, type TableProfile, type ColumnProfile } from '../understand';

export const COUNTING_WORDS = /\b(how\s+many|number\s+of|count\s+(?:of)?|tally\s+(?:of)?|volume\s+(?:of)?|headcount\s*(?:of)?|quantify|total\s+(?:count|number|who|of)\b|how\s+much\s+(?:people|staff|employees|workers))\b/i;
import { serialToParts } from '../values';
import { distinctValues } from '../query';
import { stems } from '../english';
import { readRowConditions, listItems, fixPercents, stemWord, type ColumnInfo, type RowCond } from '../conditions';
import { asksForRecords, isRowCount, labelColumn } from './records';
import { hopsFrom } from '../bridge';
import { bigColumnTotals, bigTotalsVersion } from '../bigStats';
import { conceptsOfName, SYNONYMS } from '../analyst/frame';
import { lookupLemma, areSynonyms } from '../dictionary';
import { wordsOf, sameWord } from '../resolveNames';
import { snapshotOf } from '../schemaInspect';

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
  /** the question as the person typed it, before the wording was tidied (for the shape of the answer) */
  said?: string;
  /** only the items below zero ("which countries lose money") */
  negativeOnly?: boolean;
  /** about the rows themselves: the one(s) with the highest value, or the ones that match */
  records?: 'rank' | 'list';
  /** a condition on each group, not on the rows: "departments with more than 500 employees", "regions whose average sales is above 1000" */
  having?: { value: FieldRef; op: 'gt' | 'gte' | 'lt' | 'lte'; n: number; said: string };
  /** a rate of the rows that have one value: "attrition rate" is the share of people whose Attrition is Yes */
  rate?: { field: FieldRef; key: string; label: string; verb?: string };
  /** the number was read from "selling" or "sold", not named: the table that reaches the groups may have a better one */
  soldGuess?: boolean;
  /** the groups share rows (an order with lines in two categories is in both), so they do not add up to the total */
  overlaps?: boolean;
  /** a word that fits several headings ("experience"): which one is for the person to say */
  choose?: { said: string; options: FieldRef[]; asks: string[] };
}

export interface TimeSel { label: string; range: [number, number]; level: DateLevel; key: string }

const MONTHS = ['january', 'february', 'march', 'april', 'may', 'june', 'july', 'august', 'september', 'october', 'november', 'december'];
const MON3 = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
const monthOf = (w: string) => MONTHS.findIndex(m => w.length >= 3 && m.startsWith(w.slice(0, 3)));
const serial = (y: number, m: number, d: number) => Math.round((Date.UTC(y, m - 1, d) - Date.UTC(1899, 11, 30)) / 86400000);
const endOfMonth = (y: number, m: number) => serial(m === 12 ? y + 1 : y, m === 12 ? 1 : m + 1, 1) - 1;

// phrases are built from every heading and value of the file, so they are kept per data version
// (a big table's values come from the totals of all its rows, which arrive after the preview)
const cache = new WeakMap<Model, { gen: number; tables: unknown; measures: unknown; big: number; phrases: Phrase[] }>();
export function phrasesFor(model: Model): Phrase[] {
  const hit = cache.get(model);
  if (hit && hit.gen === model.engine.generation && hit.tables === model.wb.tables && hit.measures === model.wb.measures && hit.big === bigTotalsVersion()) return hit.phrases;
  const phrases = buildPhrases(model);
  cache.set(model, { gen: model.engine.generation, tables: model.wb.tables, measures: model.wb.measures, big: bigTotalsVersion(), phrases });
  return phrases;
}

export const norm = (s: string) => s.toLowerCase().replace(/[^a-z0-9À-ɏ%&]+/g, ' ').trim();

/** The table a question is about: the one its words point at, else the main (largest) one. */
export function mainProfile(model: Model, tableId?: string): TableProfile | undefined {
  const ps = profileWorkbook(model);
  return (tableId && ps.find(p => p.table.id === tableId)) || [...ps].sort((a, b) => b.rows * (b.measures.length + 1) - a.rows * (a.measures.length + 1))[0];
}

const STOP_DATE_WORDS = new Set([
  'date', 'time', 'dt', 'at', 'on', 'day', 'timestamp', 'the', 'of', 'in', 'for', 'by', 'many', 'how', 'what', 'which', 'who', 'were', 'was', 'did', 'does', 'is', 'are', 'count', 'total', 'number',
  'january', 'february', 'march', 'april', 'may', 'june', 'july', 'august', 'september', 'october', 'november', 'december',
  'jan', 'feb', 'mar', 'apr', 'jun', 'jul', 'aug', 'sep', 'oct', 'nov', 'dec',
  'quarter', 'month', 'year', 'q1', 'q2', 'q3', 'q4', 'ytd', 'first', 'second', 'third', 'fourth', 'last', 'this', 'next'
]);

/**
 * The date most questions about time mean.
 * Semantically matches question words to candidate date columns using the offline dictionary.
 * Dynamically resolves any action verb (e.g. shipped, paid, left, joined, closed, approved)
 * to its corresponding date column without hardcoded enums.
 */
export function mainDate(model: Model, tableId: string, tokensOrQuestion?: string[] | string): FieldRef | undefined {
  const p = mainProfile(model, tableId);
  const ds = model.dataset(tableId);
  const allDateCols = (p?.columns ?? []).filter(c => c.type === 'date' || (ds && ds.types[c.index] === 'date'));

  if (tokensOrQuestion && allDateCols.length > 1) {
    const qTokens = (Array.isArray(tokensOrQuestion) ? tokensOrQuestion : norm(tokensOrQuestion).split(' '))
      .filter(w => w.length >= 3 && !STOP_DATE_WORDS.has(w));

    const tableName = norm(model.table(tableId)?.name ?? '');
    const tableWords = new Set(tableName.split(' ').map(w => lookupLemma(w) ?? w));
    if (p?.subject?.one) tableWords.add(lookupLemma(p.subject.one) ?? p.subject.one);
    if (p?.subject?.many) tableWords.add(lookupLemma(p.subject.many) ?? p.subject.many);

    let bestScore = 0;
    let bestCol: ColumnProfile | undefined;

    for (const col of allDateCols) {
      const colWords = norm(col.name.replace(/([a-z])([A-Z])/g, '$1 $2')).split(' ')
        .filter(w => w.length >= 3 && !STOP_DATE_WORDS.has(w));

      let score = 0;
      for (const cw of colWords) {
        const cwLemma = lookupLemma(cw) ?? cw;
        const isEntityWord = tableWords.has(cw) || tableWords.has(cwLemma);
        for (const qt of qTokens) {
          const qtLemma = lookupLemma(qt) ?? qt;
          if (qt === cw || qtLemma === cwLemma || sameWord(qt, cw)) {
            score += isEntityWord ? 5 : 30;
          } else if (areSynonyms(qt, cw)) {
            score += isEntityWord ? 5 : 25;
          }
        }
      }
      if (score > bestScore) {
        bestScore = score;
        bestCol = col;
      }
    }

    if (bestCol && bestScore > 0) {
      return { table: tableId, column: bestCol.name };
    }
  }

  const d = p?.trendDate ?? p?.dates[0] ?? allDateCols[0];
  return d ? { table: tableId, column: d.name } : undefined;
}

/** Date range of a date column (min, max serial). */
export function dateSpan(model: Model, f: FieldRef): [number, number] | null {
  const c = f.table && f.column ? model.column(f.table, f.column) : null;
  if (!c) return null;
  // a big table: the first and last date of every row
  const big = c.ds.table.big ? bigColumnTotals(c.ds.table, f.column!) : undefined;
  if (big?.min !== undefined && big.max !== undefined) return [big.min, big.max];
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
  // a day: "2024-12-21", "21 dec 2024", "dec 21 2024", "21/12/2024"
  const dre = /\b(?:((?:19|20)\d{2})-(\d{1,2})-(\d{1,2})|(\d{1,2})(?:st|nd|rd|th)?\s+(jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec)[a-z]*\.?\s+((?:19|20)\d{2})|(jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec)[a-z]*\.?\s+(\d{1,2})(?:st|nd|rd|th)?\s+((?:19|20)\d{2})|(\d{1,2})\/(\d{1,2})\/((?:19|20)\d{2}))\b/g;
  while ((m = dre.exec(s))) {
    let y: number, mo: number, d: number;
    if (m[1]) { y = +m[1]; mo = +m[2]; d = +m[3]; }
    else if (m[4]) { y = +m[6]; mo = monthOf(m[5]) + 1; d = +m[4]; }
    else if (m[7]) { y = +m[9]; mo = monthOf(m[7]) + 1; d = +m[8]; }
    else { y = +m[12]; d = +m[10]; mo = +m[11]; if (mo > 12) [d, mo] = [mo, d]; }
    if (mo < 1 || mo > 12 || d < 1 || d > 31) continue;
    const at = serial(y, mo, d);
    out.push({ label: `${d} ${MON3[mo - 1]} ${y}`, range: [at, at], level: 'day', key: `d${y}-${mo}-${d}` });
    take(m);
  }
  // "q3 2024", "2024 q3", "quarter 3 of 2024"
  const qre = /\b(?:q([1-4])\s*(?:of\s*|fy\s*)?((?:19|20)\d{2})|((?:19|20)\d{2})\s*q([1-4])|quarter\s*([1-4])\s*(?:of\s*)?((?:19|20)\d{2}))\b/g;
  while ((m = qre.exec(s))) {
    const qn = +(m[1] ?? m[4] ?? m[5]), y = +(m[2] ?? m[3] ?? m[6]);
    out.push({ label: `Q${qn} ${y}`, range: [serial(y, qn * 3 - 2, 1), endOfMonth(y, qn * 3)], level: 'quarter', key: `q${y}-${qn}` });
    take(m);
  }
  // "first half of 2024", "H2 2024", "second half 2023"
  const hre = /\b(?:h([12])\s*(?:of\s*)?((?:19|20)\d{2})|((?:19|20)\d{2})\s*h([12])|(first|second|1st|2nd)\s+half\s*(?:of\s*)?((?:19|20)\d{2}))\b/g;
  while ((m = hre.exec(s))) {
    const hn = m[1] ? +m[1] : m[4] ? +m[4] : /^(first|1st)$/.test(m[5]) ? 1 : 2, y = +(m[2] ?? m[3] ?? m[6]);
    out.push({ label: `H${hn} ${y}`, range: [serial(y, hn === 1 ? 1 : 7, 1), endOfMonth(y, hn === 1 ? 6 : 12)], level: 'quarter', key: `h${y}-${hn}` });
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
  // "q2", "in march", "ytd", "this month": the latest one the data reaches
  const endP = span ? serialToParts(span[1]) : { y: lastYear, m: 12 };
  const bq = /\b(?:q([1-4])|quarter\s*([1-4])|(first|second|third|fourth|1st|2nd|3rd|4th)\s+quarter)\b/g;
  while ((m = bq.exec(s))) {
    if (!free(m)) continue;
    const qn = m[1] ? +m[1] : m[2] ? +m[2] : ['first', 'second', 'third', 'fourth'].indexOf(m[3]) + 1 || ['1st', '2nd', '3rd', '4th'].indexOf(m[3]) + 1;
    const y = qn * 3 - 2 > endP.m ? endP.y - 1 : endP.y;
    out.push({ label: `Q${qn} ${y}`, range: [serial(y, qn * 3 - 2, 1), endOfMonth(y, qn * 3)], level: 'quarter', key: `q${y}-${qn}` });
    take(m);
  }
  const bm = /\b(?:in|during|for|of|on|throughout\s+)?(?:the\s+)?(?:month\s+of\s+)?(january|february|march|april|may|june|july|august|september|october|november|december|jan|feb|mar|apr|jun|jul|aug|sep|sept|oct|nov|dec)\b/g;
  while ((m = bm.exec(s))) {
    if (!free(m)) continue;
    const mi = monthOf(m[1]); if (mi < 0) continue;
    const y = mi + 1 > endP.m ? endP.y - 1 : endP.y;
    out.push({ label: `${MON3[mi]} ${y}`, range: [serial(y, mi + 1, 1), endOfMonth(y, mi + 1)], level: 'yearMonth', key: `ym${y}-${mi + 1}` });
    take(m);
  }
  const ytd = /\b(?:ytd|year\s+to\s+date|this\s+year\s+so\s+far|so\s+far\s+this\s+year)\b/g;
  while ((m = ytd.exec(s))) { if (!free(m)) continue; out.push({ label: `${endP.y} so far`, range: [serial(endP.y, 1, 1), span ? span[1] : serial(endP.y, 12, 31)], level: 'year', key: 'ytd' + endP.y }); take(m); }
  const relM: [RegExp, number][] = [[/\b(this|current|latest|the\s+latest)\s+month\b/g, 0], [/\b(last|previous|prior)\s+month\b/g, -1]];
  for (const [re, d] of relM) while ((m = re.exec(s))) {
    if (!free(m)) continue;
    let y = endP.y, mo = endP.m + d; if (mo < 1) { mo += 12; y--; }
    out.push({ label: `${MON3[mo - 1]} ${y}`, range: [serial(y, mo, 1), endOfMonth(y, mo)], level: 'yearMonth', key: `ym${y}-${mo}` }); take(m);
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
  if (/\b(trend|over\s+time|time\s+series|through\s+the\s+(years|months)|(across|over|throughout)\s+(the\s+)?(months|years|period)|month\s+after\s+month|history|timeline)\b/.test(s)) return 'yearMonth';
  return undefined;
}

const RANK_HI = /\b(highest|most|top|best|largest|biggest|greatest|max(imum)?|maxi?|peak|leading|leader|strongest|maximum|longest|costliest|priciest|heaviest|tallest|richest|higest|hightest|higher\s*most|top\s*most|number\s+one|no\.?\s*1)\b/;
const RANK_LO = /\b(lowest|least|bottom|worst|smallest|fewest|min(imum)?|mini|weakest|poorest|shortest|cheapest|lightest|lowest\s*most|bottom\s*most|minimal)\b/;
// for dates: the first or the last one
const DATE_FIRST = /\b(earliest|first|oldest|soonest)\b/;
const DATE_LAST = /\b(latest|last|newest|most\s+recent(ly)?|recent)\b/;

/**
 * Everyday ways of asking for the top or bottom of something said in the file's own headings:
 * "senior most" is the most experienced, "highest paid" the highest salary, "who joined first"
 * the earliest joining date. Only headings the file has are used.
 */
const squashName = (x: string) => x.toLowerCase().replace(/[^a-z0-9]+/g, '');
const stemName = (x: string) => squashName(x).replace(/(ies)$/, 'y').replace(/s$/, '');

/**
 * The table where a counted key is at home: the one table where it is on every row once, and whose
 * name is the thing the key names (Order_ID in Orders). Null when the key's table is that table.
 */
export function homeOf(model: Model, tableId: string, column: string): { table: string; column: string } | null {
  const stem = stemName(column.replace(/[\s_-]*(id|ids|key|code|no|number|num)$/i, ''));
  if (!stem) return null;
  const here = model.table(tableId);
  if (here && stemName(here.name) === stem) return null;
  for (const t of model.wb.tables) {
    if (t.id === tableId || stemName(t.name) !== stem) continue;
    const ds = model.dataset(t.id);
    const i = ds?.headers.findIndex(h => squashName(h) === squashName(column)) ?? -1;
    if (!ds || i < 0) continue;
    const fc = model.fieldCodes({ table: t.id, column: ds.headers[i] });
    if (fc && fc.keys.length >= ds.rowCount * 0.98) return { table: t.id, column: ds.headers[i] };
  }
  return null;
}

/**
 * A value said in the question ("Maharashtra") found in a column the numbers' table cannot reach:
 * the column holding that value in the numbers' own table, or in one it reaches, if there is one.
 */
function reachedColumnWith<T extends FieldRef>(model: Model, table: string, f: T, key: string): T {
  if (!f.table || f.table === table) return f;
  // the numbers' own table first (the order's State, not the customer's home state); then, only when
  // the column found cannot be reached at all, the nearest table that can be
  const hops = hopsFrom(model, table);
  const now = model.rowMapper(table, f.table) ? hops.get(f.table) ?? Infinity : Infinity;
  // a table nearer the numbers than the one the value was found in (Orders before the customer's Customers)
  const reach = [...hops.keys()].filter(t => hops.get(t)! < now).sort((a, b) => hops.get(a)! - hops.get(b)!);
  for (const t of reach) {
    const ds = model.dataset(t);
    if (!ds) continue;
    // a column of the same kind first (State for Destination_State), then any text column
    const cols = ds.headers.map((h, i) => ({ h, i })).filter(c => ds.types[c.i] === 'text');
    const words = new Set(norm(f.column ?? '').split(' '));
    cols.sort((a, b) => Number(norm(b.h).split(' ').some(w => words.has(w))) - Number(norm(a.h).split(' ').some(w => words.has(w))));
    for (const c of cols) {
      const fc = model.fieldCodes({ table: t, column: c.h });
      if (fc && fc.keys.length <= 5000 && fc.keys.some(k => k.key === key)) return { ...f, table: t, column: c.h };
    }
  }
  return f;
}

/**
 * A code column (CR1, U3, E104) said as the thing it stands for: the name column of the table it is
 * the key of, or of the table it links to. The same field when there is no name to show.
 */
function namedDim(model: Model, dim: FieldRef, profiles: TableProfile[]): FieldRef {
  if (!dim.table || !dim.column) return dim;
  const prof = profiles.find(p => p.table.id === dim.table);
  const col = prof?.columns.find(c => c.name === dim.column);
  if (!prof || !col || col.type !== 'text' && col.role !== 'id') return dim;
  const codeLike = col.role === 'id' || (col.top ?? []).slice(0, 5).every(t => /^[A-Za-z]{0,4}[-_ ]?\d+[A-Za-z]?$/.test(t.label.trim()));
  if (!codeLike) return dim;
  const nameOf = (tid: string, key: string) => {
    const tp = profiles.find(p => p.table.id === tid);
    const lc = tp && labelColumn(tp);
    return lc && lc.name !== key && lc.type === 'text' && !/^[A-Za-z]{0,4}[-_ ]?\d+$/.test(lc.top?.[0]?.label ?? '') ? { table: tid, column: lc.name } : null;
  };
  // the table's own key: its name column
  if (prof.idCol?.name === dim.column || col.distinct >= col.filled * 0.98) { const n = nameOf(dim.table, dim.column); if (n) return n; }
  // a code that links to a list: that list's name column
  const rel = model.wb.relationships.find(r => r.active && r.fromTable === dim.table && r.fromColumn.toLowerCase() === dim.column!.toLowerCase());
  if (rel) { const n = nameOf(rel.toTable, rel.toColumn); if (n) return n; }
  return dim;
}

/**
 * The heading that most likely means "what was sold" when none says sales or revenue: a net value
 * or amount of the items, lines or orders, and never money that only passed through (captured,
 * refunded, attempted, planned, a discount, a fee, shipping, tax or a cost).
 */
export function salesLike(headers: string[]): string | undefined {
  let best: string | undefined, top = 0;
  for (const h of headers) {
    const w = h.replace(/([a-z])([A-Z])/g, '$1 $2').toLowerCase().replace(/[^a-z0-9]+/g, ' ');
    if (!/\b(amount|amt|value|total|gmv|billing|billed|invoiced?)\b/.test(w)) continue;
    if (/\b(captured?|refunds?|refunded|attempted|planned|budget|discounts?|fees?|shipping|freight|tax|gst|vat|costs?|charges?|balance|limit|credit|deposit|weight|spend|commission|penalty|due|outstanding|paid)\b/.test(w)) continue;
    const score = 1 + (/\bnet\b/.test(w) ? 2 : 0) + (/\b(item|items|line|lines|order|orders|invoice|bill|sale)\b/.test(w) ? 1 : 0) + (/\b(value|amount)\b/.test(w) ? 1 : 0) - (/\bgross\b/.test(w) ? 0.5 : 0);
    if (score > top) { top = score; best = h; }
  }
  return best;
}

export function plainSuperlatives(q: string, headers: string[]): string {
  const find = (re: RegExp) => headers.find(h => re.test(h));
  let s = q;
  if (headers.some(h => /\bexp(erience|\.)?\b|tenure|seniority|vintage/i.test(h)))
    s = s.replace(/\b(senior[\s-]*most|most[\s-]+senior|seniormost|most\s+seasoned|most\s+tenured|longest\s+tenure|most\s+exp)\b/gi, 'most experienced')
      .replace(/\b(junior[\s-]*most|most[\s-]+junior|juniormost|least\s+senior|least\s+seasoned|least\s+exp)\b/gi, 'least experienced');
  const pay = find(/salary|\bpay\b|ctc|compensation|wage|income|earning/i) ?? find(/bill(ing)?\s*rate/i);
  if (pay) s = s.replace(/\b(highest|best|top|most|well|better)[\s-]+paid\b|\btop\s+earners?\b|\bhighest\s+earners?\b|\bearn(s|ing)?\s+the\s+most\b|\bmakes?\s+the\s+most\b/gi, `highest ${pay}`)
    .replace(/\b(lowest|least|worst|poorly|under)[\s-]*paid\b|\blowest\s+earners?\b|\bearn(s|ing)?\s+the\s+least\b|\bmakes?\s+the\s+least\b/gi, `lowest ${pay}`);
  const age = find(/^\s*age\b|\bage\s*(\(|$)/i), dob = find(/birth|\bdob\b/i);
  if (age) s = s.replace(/\b(oldest|eldest)\b/gi, `highest ${age}`).replace(/\byoungest\b/gi, `lowest ${age}`);
  else if (dob) s = s.replace(/\b(oldest|eldest)\b/gi, `earliest ${dob}`).replace(/\byoungest\b/gi, `latest ${dob}`);
  // "best selling product", "sells the most", "most ordered", "worst performing"
  const sales = find(/sales|revenue|turnover/i) ?? salesLike(headers);
  if (sales) s = s.replace(/\b(best|top|highest|most|biggest)[\s-]+sell(ing|er|ers)\b|\bsells?\s+(the\s+)?most\b|\bsold\s+(the\s+)?most\b|\bbrings?\s+(in\s+)?(the\s+)?most\s+(money|revenue)\b/gi, `highest ${sales}`)
    .replace(/\b(worst|least|lowest|poorest)[\s-]+sell(ing|er|ers)\b|\bsells?\s+(the\s+)?least\b|\bsold\s+(the\s+)?least\b/gi, `lowest ${sales}`);
  const qty = find(/\bqty\b|quantity|units|volume/i);
  if (qty) s = s.replace(/\b(most|least)\s+(ordered|purchased|bought|popular)\b|\b(ordered|purchased|bought)\s+(the\s+)?(most|least)\b/gi, (m) => `${/least/i.test(m) ? 'lowest' : 'highest'} ${qty}`);
  const profit = find(/profit|margin|earning|gain|p\s*&\s*l|pnl/i) ?? sales;
  if (profit) s = s.replace(/\b(best|top|strongest)[\s-]+perform(ing|er|ers)\b|\bperforms?\s+(the\s+)?best\b/gi, `highest ${profit}`)
    .replace(/\b(worst|weakest|poorest|under)[\s-]*perform(ing|er|ers)\b|\bperforms?\s+(the\s+)?worst\b/gi, `lowest ${profit}`);
  // "how much money did we make", "what did we earn": what was kept; "how much did we sell", "takings": what came in
  const kept = find(/profit|earning|gain|net\s*income|p\s*&\s*l|pnl|surplus/i);
  if (kept) s = s.replace(/\b(?:money|cash)\s+(?:did|do|have|has)\s+(?:we|i|they|you|it)\s+(?:make|made|earn|earned)\b|\b(?:did|do|have)\s+(?:we|i|they)\s+(?:earn|earned|make\s+money|made\s+money)\b|\b(?:our|the)\s+(?:income|earnings|bottom\s+line|net)\b|\bnet\s+(?:income|earnings?)\b|\bbottom\s+line\b/gi, ` ${kept} `);
  if (sales) s = s.replace(/\b(?:did|do|have)\s+(?:we|i|they)\s+(?:sell|sold|bring\s+in|brought\s+in|take\s+in|took\s+in|bill|billed)\b|\b(?:takings|turnover|top\s+line|gross\s+income|money\s+(?:coming|came)\s+in)\b/gi, ` ${sales} `);
  const join = find(/join|hire|hiring|\bdoj\b|start\s*date|onboard/i);
  // "newest employee", "oldest member" with no age in the file: when they joined
  const who = '(employees?|members?|associates?|staff|persons?|people|resources?|colleagues?|joiners?|joinees?|hires?|recruits?)';
  if (join) s = s.replace(new RegExp(`\\b(newest|latest|most\\s+recent|recent)\\s+${who}\\b`, 'gi'), `latest ${join} $2`);
  if (join && !age && !dob) s = s.replace(new RegExp(`\\b(oldest|longest[\\s-]+serving)\\s+${who}\\b`, 'gi'), `earliest ${join} $2`);
  if (join) s = s.replace(/\bjoined\s+(the\s+)?(first|earliest)\b|\bfirst\s+to\s+join\b|\b(first|earliest)\s+(to\s+)?join(er|ee|ed)?s?\b|\blongest[\s-]+serving\b|\bserved\s+(the\s+)?longest\b|\bbeen\s+here\s+(the\s+)?longest\b/gi, `earliest ${join}`)
    .replace(/\bjoined\s+(the\s+)?(last|latest|most\s+recently)\b|\blast\s+to\s+join\b|\b(newest|latest|last|most\s+recent)\s+(join(er|ee)|hire)s?\b|\b(most\s+)?recently\s+joined\b|\bnew\s+joiners?\b/gi, `latest ${join}`);

  const pop = find(/popularity|views|likes|rating|score|review/i);
  if (pop) s = s.replace(/\b(most|highest|top)[\s-]+(popular|viewed|liked|rated|reviewed)\b/gi, `highest ${pop}`)
    .replace(/\b(least|lowest|worst)[\s-]+(popular|viewed|liked|rated|reviewed)\b/gi, `lowest ${pop}`);

  const runtime = find(/runtime|duration|length/i);
  if (runtime) s = s.replace(/\b(longest|maximum\s+duration)\b/gi, `highest ${runtime}`)
    .replace(/\b(shortest|minimum\s+duration)\b/gi, `lowest ${runtime}`);

  const rating = find(/rating|score|points|grade|gpa/i);
  if (rating) s = s.replace(/\b(highest|best|top)[\s-]+(rated|scoring|ranking)\b/gi, `highest ${rating}`)
    .replace(/\b(lowest|worst|poorest)[\s-]+(rated|scoring|ranking)\b/gi, `lowest ${rating}`);

  const release = find(/release|premiere|published|created|year/i);
  if (release) s = s.replace(/\b(?:released|premiered|published|made)\s+(?:in\s+)?(?:the\s+year\s+)?(\d{4})\b/gi, `in $1`);

  // conversational openers: "state the", "name the", "tell me the"
  s = s.replace(/^(?:please\s+)?(?:state|name|find|tell\s+me|show\s+me|give\s+me|what\s+is|what\s+are)\s+(?:the\s+)?/gi, '');

  // everyday natural English phrasing & typos: "with regaring to", "with regard to", "regarding" -> "by"
  s = s.replace(/\b(?:with\s+)?regar(?:ing|ds?)\s+to\b|\bin\s+regar(?:ing|ds?)\s+to\b|\bwith\s+respect\s+to\b|\bin\s+respect\s+to\b|\bin\s+relation\s+to\b|\brelating\s+to\b|\bvis[\s-]+a[\s-]+vis\b|\blooking\s+at\b/gi, ' by ');
  // "give me a visual analysis of", "visual analysis of", "give me a visual of" -> "visualize"
  s = s.replace(/\b(?:give\s+me\s+)?(?:a\s+)?visual\s+analysis\s+of\b/gi, 'visualize ');
  // "compare X and Y with Z" -> "compare X and Y on Z"
  s = s.replace(/\bcompare\s+(.*?)\s+with\s+([a-z0-9_]+)\b/gi, 'compare $1 on $2');

  return s.replace(/\s+/g, ' ').trim();
}

const headersOf = (model: Model) => [
  ...model.wb.tables.flatMap(t => (t.big ? t.big.columns.map(c => c.name) : (model.dataset(t.id)?.headers ?? []))),
  ...model.wb.measures.map(m => m.name),
];

/** Read a question into a plan, or null when it names nothing in the data. */
export function readPlan(asked: string, model: Model): Plan | null {
  const question = plainSuperlatives(asked, headersOf(model));
  const q = ' ' + question.toLowerCase() + ' ';
  const tokens = norm(question).split(' ').filter(Boolean);
  if (!tokens.length) return null;
  const hits = matchPhrases(tokens, phrasesFor(model));
  const profiles = profileWorkbook(model);
  const colProfile = (f: FieldRef): ColumnProfile | undefined => profiles.find(p => p.table.id === f.table)?.columns.find(c => c.name === f.column);

  // words that say how to summarise
  // (not the ones inside a heading: "Total Experience" asks for no total)
  const said = ' ' + tokens.filter((_, i) => !hits.some(h => h.p.kind !== 'value' && i >= h.start && i < h.end && h.p.words.length > 1)).join(' ') + ' ';
  const agg = /\b(average|avg|mean|typical)\b/.test(said) ? 'avg' as const : /\bmedian\b/.test(said) ? 'median' as const : /\b(total|sum|overall)\b/.test(said) ? 'sum' as const : undefined;
  const byIdx = tokens.findIndex((t, i) => i > 0 && (t === 'by' || t === 'per' || t === 'across' || (t === 'for' && tokens[i + 1] === 'each') || t === 'each'));

  const values: FieldRef[] = [];
  const dims: { f: FieldRef; at: number }[] = [];
  const valueHits: { f: FieldRef; key: string; label: string; at: number }[] = [];
  let tableHint: string | undefined;
  let recordHit = false;
  for (const h of hits) {
    const p = h.p;
    if (p.kind === 'value') { valueHits.push({ f: p.ref, key: p.value!, label: tokens.slice(h.start, h.end).join(' '), at: h.start }); continue; }
    if (p.kind === 'table') {
      // "rating by courier" where Couriers is a table: split by what names each courier
      if (byIdx >= 0 && h.start > byIdx && p.tableId) {
        const tp = profiles.find(x => x.table.id === p.tableId);
        const lc = tp && labelColumn(tp);
        if (lc && lc.distinct <= 5000) { dims.push({ f: { table: p.tableId, column: lc.name }, at: h.start }); continue; }
      }
      tableHint ??= p.tableId; recordHit = true; continue;
    }
    if (p.kind === 'measure') {
      if (isRowCount(model, p.ref.measure!)) recordHit = true;
      // "average revenue" where Total Revenue = SUM(Sales[Revenue]): the average of the column, not the measure's total
      const m = agg && agg !== 'sum' ? model.measure(p.ref.measure!) : undefined;
      const sumOf = m && /^\s*SUM\s*\(\s*'?([^'[]+?)'?\s*\[([^\]]+)\]\s*\)\s*$/i.exec(m.formula);
      const t = sumOf && model.wb.tables.find(x => x.name === sumOf[1].trim());
      if (t) { values.push({ table: t.id, column: sumOf![2], agg }); continue; }
      values.push(p.ref); continue;
    }
    // "total amount", "total budget": a column called Total said just before another number is the adding up, not that column
    const next = hits[hits.indexOf(h) + 1];
    if (/^(total|totals|sum|average|avg|mean)$/i.test((p.ref.column ?? '').trim()) && h.end - h.start === 1 && ((next && next.start === h.end && (next.p.kind === 'measure' || next.p.kind === 'column' || next.p.kind === 'table')) || (!!tokens[h.end] && !/^(by|for|in|of|per|is|was|are|across|each|and|or|vs|versus|on|from|to|with|column|row|rows|value|values)$/.test(tokens[h.end])))) continue;
    const prof = colProfile(p.ref);
    // "quantity sold", "amount paid": a word standing in for another number, right after a number that was named, only describes it
    const prev = hits[hits.indexOf(h) - 1];
    if (prof?.role === 'measure' && prev && prev.end === h.start && (prev.p.kind === 'measure' || (prev.p.kind === 'column' && colProfile(prev.p.ref)?.role === 'measure'))
      && !norm(p.ref.column ?? '').split(' ').some(w => p.words.some(x => x === w || stemWord(x) === stemWord(w)))) continue;
    const isNum = p.type === 'number' && prof?.role === 'measure';
    const afterBy = byIdx >= 0 && h.start > byIdx;
    const which = h.start > 0 && /^(which|what|each|every|per|top|bottom|best|worst)$/.test(tokens[h.start - 1] ?? '') || /^\d+$/.test(tokens[h.start - 1] ?? '');
    if (isNum && !afterBy) {
      values.push({ ...p.ref, agg: agg && agg !== 'sum' ? agg : prof?.agg === 'avg' && !agg ? 'avg' : agg ?? sensibleAgg(prof) });
    } else if (p.type === 'date') {
      dims.push({ f: p.ref, at: h.start });
    } else if (!isNum) {
      // "count gift messages", "number of notes": a text column with blanks, named right after the
      // counting word, counts the rows where it is filled in (not the different values, not the rows)
      const before = tokens[h.start - 1] ?? '';
      const lastWord = tokens[h.end - 1] ?? '';
      // (also "count of gift message", and a column filled on only some rows with a different value on
      // each, which reads like an ID but is not the table's key: it counts its filled rows, not every row)
      const homeProf = profiles.find(x => x.table.id === p.ref.table);
      const notKey = !!prof && homeProf?.idCol?.name !== p.ref.column && homeProf?.countCol?.name !== p.ref.column;
      if (/\bhow\s+many\b|\bnumber\s+of\b|\bcount\b/.test(q) && !afterBy && !which && /^(count|many|of)$/.test(before) && (/s$/.test(lastWord) || (before === 'of' && /\b(count|number)\s+of\b/.test(q)))
        && prof && prof.type === 'text' && notKey && (prof.role === 'text' || prof.role === 'category' || prof.role === 'constant' || prof.role === 'flag' || ((prof.role === 'id' || prof.role === 'entity') && prof.filled < (homeProf?.rows ?? 0) * 0.9)) && prof.filled < (homeProf?.rows ?? 0)) {
        values.push({ ...p.ref, agg: 'count', label: `number of ${tokens.slice(h.start, h.end).join(' ')}` });
        continue;
      }
      // "how many customers" counts them; otherwise a text column splits the answer
      if (/\bhow\s+many\b|\bnumber\s+of\b|\bcount\b/.test(q) && !afterBy && !which && (prof?.role === 'entity' || prof?.role === 'id' || (/^(of|many|distinct|different|unique)$/.test(tokens[h.start - 1] ?? '') && /s$/.test(tokens[h.end - 1] ?? '')))) {
        // a column with a different value on every row (the employee ID) counts the rows themselves
        const tp = profiles.find(x => x.table.id === p.ref.table);
        // ... and so does the word for the rows ("employees") that found the Employee Name column
        const subj = (profiles.find(x => x.table.id === p.ref.table)?.subject.one ?? 'row').toLowerCase();
        const saidRows = subj !== 'row' && (p.ref.column ?? '').toLowerCase().includes(subj) && !tokens.slice(h.start, h.end).some(t => /^(name|names|id|ids|code|codes)$/.test(t)) && /(^|[\s_])(full\s*)?name$/i.test(p.ref.column ?? '');
        // "employees" that found Employee ID or Employee Name: the count is of employees
        const hw = tokens.slice(h.start, h.end);
        const saidWord = hw.length === 1 && /s$/.test(hw[0]) && !/^(names|ids|codes)$/.test(hw[0]) && (p.ref.column ?? '').toLowerCase().includes(hw[0].replace(/ies$/, 'y').replace(/s$/, '')) ? hw[0] : null;
        // "how many customers" when Customer names repeat but every CustomerID is different: the people are
        // counted by their ID (40 customers, 34 different names), not by name
        const stem = (p.ref.column ?? '').toLowerCase().replace(/[\s_]*(full\s*)?name$/, '').trim();
        const byId = !!tp?.idCol && !!stem && tp.idCol.name.toLowerCase().replace(/[\s_]/g, '').startsWith(stem.replace(/[\s_]/g, '')) && tp.idCol.name !== p.ref.column && !!prof && prof.distinct < prof.filled * 0.98;
        if (byId && !/\b(names?|different|distinct|unique)\b/.test(q)) {
          values.push({ table: p.ref.table, column: tp!.idCol!.name, agg: 'countDistinct', label: `number of ${tp!.subject.many !== 'rows' ? tp!.subject.many : `${stem}s`}` });
          continue;
        }
        const perRow = !!prof && prof.filled > 0 && (prof.distinct >= prof.filled * 0.98 || saidRows);
        values.push(perRow && tp && tp.subject.many !== 'rows' ? { table: p.ref.table, column: tp.countCol.name, agg: 'count', label: `number of ${tp.subject.many}` } : { ...p.ref, agg: 'countDistinct', label: tp && tp.subject.many !== 'rows' && (p.ref.column ?? '').toLowerCase().includes(subj) ? `number of ${tp.subject.many}` : saidWord ? `number of ${saidWord}` : `number of different ${p.ref.column}` });
      }
      else dims.push({ f: p.ref, at: h.start });
    } else dims.push({ f: p.ref, at: h.start });
  }
  // "top 3 employees by bill rate": the row count the word "employees" found is the rows, not what is ranked
  if (values.length && values.every(v => v.measure && isRowCount(model, v.measure)) && !/\bhow\s+many\b|\bnumber\s+of\b|\bcount\b/.test(q)
    && (RANK_HI.test(q) || RANK_LO.test(q)) && dims.some(d => colProfile(d.f)?.role === 'measure' && colProfile(d.f)?.type === 'number')) {
    const numDim = dims.find(d => colProfile(d.f)?.role === 'measure' && colProfile(d.f)?.type === 'number')!;
    const pr = colProfile(numDim.f);
    values.splice(0, values.length, { ...numDim.f, agg: agg && agg !== 'sum' ? agg : pr?.agg ?? 'sum' });
    dims.splice(dims.indexOf(numDim), 1);
    recordHit = true;
  }
  // "largest order", "biggest deal": the word for the rows with a ranking word means the rows by their money
  if (values.length && values.every(v => v.measure && isRowCount(model, v.measure)) && !/\bhow\s+many\b|\bnumber\s+of\b|\bcount\b/.test(q) && (RANK_HI.test(q) || RANK_LO.test(q)) && !dims.length) {
    const rp = profiles.find(x => x.table.id === model.measure(values[0].measure!)?.tableId);
    const money = rp?.money ?? rp?.sums[0];
    if (rp && money) { values.splice(0, values.length, { table: rp.table.id, column: money.name, agg: 'sum' }); recordHit = true; }
  }
  // "top 5 countries by profit": a number after "by" is what is ranked, not how it is split
  if (!values.length) {
    const numDim = dims.find(d => { const pr = colProfile(d.f); return pr?.role === 'measure' && pr.type === 'number'; });
    if (numDim && (dims.some(d => d !== numDim && colProfile(d.f)?.role !== 'measure') || (dims.length === 1 && (RANK_HI.test(q) || RANK_LO.test(q))))) {
      const pr = colProfile(numDim.f);
      values.push({ ...numDim.f, agg: agg && agg !== 'sum' ? agg : pr?.agg ?? 'sum' });
      dims.splice(dims.indexOf(numDim), 1);
    }
  }
  // "how many orders": counted where each order is one row (the Orders table), not on the shipments
  // or lines that repeat an order's ID
  if (values.length === 1 && values[0].column && values[0].table && (values[0].agg === 'countDistinct' || values[0].agg === 'count')) {
    const home = homeOf(model, values[0].table, values[0].column);
    if (home) values[0] = { ...values[0], table: home.table, column: home.column, agg: 'countDistinct' };
  }
  // "how many reviews by courier": the reviews are counted, split by the courier, not the couriers counted
  const countsTable = !values.length && tableHint && /\bhow\s+many\b|\bnumber\s+of\b|\bcount\b/.test(q) && (dims.some(d => d.f.table !== tableHint) || valueHits.some(v => v.f.table !== tableHint)) ? tableHint : undefined;
  const table = values.find(v => v.table)?.table ?? (values[0]?.measure ? model.measure(values[0].measure)?.tableId : undefined) ?? countsTable ?? dims[0]?.f.table ?? tableHint ?? valueHits[0]?.f.table ?? mainProfile(model)?.table.id;
  if (!table) return null;
  // "amount by dept" with a Dept in the table that holds Amount: that Dept, not one of the same name in another table
  {
    const own = model.dataset(table)?.headers;
    const ownCol = <T extends FieldRef>(f: T): T => {
      if (!own || !f.table || f.table === table || !f.column) return f;
      const h = own.find(x => x.trim().toLowerCase() === f.column!.trim().toLowerCase());
      return h && !model.rowMapper(table, f.table) ? { ...f, table, column: h } : f;
    };
    for (const d of dims) d.f = ownCol(d.f);
    for (const v of valueHits) v.f = ownCol(v.f);
    // "Maharashtra" is a State in Orders and a Destination_State in Shipments: the one the numbers' table reaches
    for (const v of valueHits) v.f = reachedColumnWith(model, table, v.f, v.key);
  }
  const prof = mainProfile(model, table);
  let date = mainDate(model, table, tokens);
  const attTerms = new Set([...(SYNONYMS.attrition ?? []).flatMap(w => stems(w)), 'walked out', 'walk out', 'former', 'no longer here', 'no longer with us']);
  const hasAttrStem = tokens.some(t => stems(t).some(s => attTerms.has(s)))
    || /\b(?:walk(?:ed|ing)?\s+out|no\s+longer\s+(?:with\s+us|here|employed)|left(\s+the\s+company|\s+the\s+firm|\s+the\s+org|\s+the\s+business)?)\b/i.test(q);
  const leftWords = hasAttrStem
    && !/\b(?:days?\s+off|annual\s+leave|sick\s+leave|maternity|paternity|vacation|leave\s+balance|leave\s+days|leaves?\s+remaining)\b/i.test(q);
  const counting = COUNTING_WORDS.test(q);
  // "employee with most experience": the word for what a row is names the rows, not a count of them
  if (!counting && values.some(v => v.measure && isRowCount(model, v.measure)) && values.some(v => v.column || (v.measure && !isRowCount(model, v.measure)))) {
    for (let i = values.length - 1; i >= 0; i--) if (values[i].measure && isRowCount(model, values[i].measure!)) values.splice(i, 1);
  }
  // "how many employees": the count of rows, said as a number of them, not as a measure's name
  if (counting && prof && values.length === 1 && values[0].measure && isRowCount(model, values[0].measure) && model.measure(values[0].measure)?.tableId === table) {
    values.splice(0, 1, { table, column: prof.countCol.name, agg: 'count', label: `number of ${prof.subject.many === 'rows' ? `${model.table(table)?.name} rows` : prof.subject.many}` });
  }
  const times = timesIn(question, model, date);
  // "monthly income", "daily rate": a time word inside a heading asks for no split by time
  let level = timeLevelIn(tokens.filter((_, i) => !hits.some(h => (h.p.kind === 'column' || h.p.kind === 'measure') && i >= h.start && i < h.end && (h.end - h.start > 1 || /ly$/.test(tokens[i])) && !(h.p.type === 'date'))).join(' '));
  // dates that are whole years (a statement's FY2024, FY2025…) follow a trend year by year, not month by month
  if (level === 'yearMonth' && date && !/\bmonth/.test(q) && prof?.columns.find(c => c.name === date.column)?.yearly) level = 'year';

  // nothing named to measure: "how many" counts the rows, otherwise the table's key number
  let assumedValue = false;
  if (!values.length) {
    if (!prof) return null;
    const profitWord = /\b(los(e|es|ing|t)\s+money|loss(es)?|unprofitab\w*|profitab\w*|margins?|in\s+the\s+red|earn(s|ed|ing)?|make\s+money|making\s+money)\b/.test(q);
    const countWord = COUNTING_WORDS.test(q) || /\b(?:visual\s+analysis\s+of|visualize|distribution\s+of)\s+(?:the\s+)?people\b/i.test(q);
    if ((countWord && !profitWord) || (!profitWord && !prof.money && !prof.sums.length)) {
      const many = prof.subject.many === 'rows' ? `${model.table(table)?.name} rows` : prof.subject.many;
      values.push({ table, column: prof.countCol.name, agg: 'count', label: `number of ${many}` });
    } else {
      // money words point at profit or at sales without naming the column
      const profitCol = profitWord ? profitColumn(prof.sums) : undefined;
      if (profitCol) { values.push({ table, column: profitCol.name, agg: 'sum' }); }
      const main = profitCol ? undefined : model.wb.measures.find(m => m.tableId === table && !isRowCount(model, m.id) && !/\b(DATESYTD|SAMEPERIODLASTYEAR|DATEADD|TOTALYTD|PREVIOUS\w+)\s*\(|\[[^\]]*(last year|ytd|yoy)[^\]]*\]/i.test(m.formula));
      const col = prof.money ?? prof.sums[0] ?? prof.measures[0];
      if (profitCol) { /* already chosen */ }
      else if (main) values.push({ measure: main.id });
      else if (col) values.push({ table, column: col.name, agg: col.agg ?? 'sum' });
      else { const rc = model.wb.measures.find(m => m.tableId === table); if (rc) values.push({ measure: rc.id }); else return null; }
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
    const said = list2(vs.map(v => labelOfKey(model, f, v.key)));
    // "job level is 5": a bare number reads as which heading it is of
    // and so does Yes or No ("for Yes" says nothing; "where Overtime is Yes" does)
    scope.push(/^[\d.,\s]+$/.test(said) || /^(?:yes|no|y|n|true|false)$/i.test(said.trim()) ? `where ${f.column} is ${said}` : said);
  }

  // "compare male and female on age": when comparing values on a measure, that measure is the value to compare
  if (compare && (!values.length || assumedValue || (values.length === 1 && values[0].measure && isRowCount(model, values[0].measure)))) {
    const numDim = dims.find(d => { const pr = colProfile(d.f); return pr?.role === 'measure' && pr.type === 'number'; });
    if (numDim) {
      const pr = colProfile(numDim.f);
      values.splice(0, values.length, { ...numDim.f, agg: agg && agg !== 'sum' ? agg : pr?.agg ?? sensibleAgg(pr) });
      dims.splice(dims.indexOf(numDim), 1);
      assumedValue = false;
    }
  }

  // "how many orders lost money", "loss making orders": the rows whose profit is below zero
  const lossWords = /\b(los(?:e|es|ing|t)\s+money|loss[\s-]*making|money[\s-]*losing|made\s+a\s+loss|unprofitab\w*|in\s+the\s+red)\b/.test(q);
  const gainWords = /\b(made\s+money|profitable|money[\s-]*making|in\s+the\s+black)\b/.test(q) && !/\bun\s*profitable\b/.test(q);
  if ((lossWords || gainWords) && (counting || !values.some(v => v.column && colProfile(v)?.role === 'measure'))) {
    const pc = prof ? profitColumn(prof.sums) : undefined;
    if (pc) { filters.push({ field: { table, column: pc.name }, op: lossWords ? 'lt' : 'gt', value: '0' }); scope.push(`where ${pc.name} is ${lossWords ? 'below' : 'above'} 0`); }
  }

  // "how many people left the company", "who left", "leavers", "leave count", "people who left", "departures", "exited", "who quit", "resigned":
  let attCol = prof?.columns.find(c => conceptsOfName(c.name).includes('attrition') || /attrition|employment\s*status|\bstatus\b/i.test(c.name));
  const exitCol = prof?.columns.find(c => (c.type === 'date' || model.dataset(table)?.types[c.index] === 'date') && (c.dateMeaning === 'end' || /(exit|leav|terminat|resign|depart|separat|churn)/i.test(c.name)));
  if (leftWords) {
    const leaverMeasure = model.wb.measures.find(m => (!m.tableId || m.tableId === table) && /^(leavers?|attrition\s*count|resigned|attrition)$/i.test(m.name.trim()));
    if (leaverMeasure && (counting || !values.length || assumedValue || values.every(v => v.measure && isRowCount(model, v.measure)))) {
      values.splice(0, values.length, { measure: leaverMeasure.id, label: leaverMeasure.name });
      assumedValue = false;
    } else if (attCol) {
      for (let i = dims.length - 1; i >= 0; i--) {
        if (dims[i].f.table === table && dims[i].f.column === attCol.name) dims.splice(i, 1);
      }
      const LEFT_ATTRITION = /^(yes|y|true|1|left|leaver|exit(ed)?|resigned?|terminated|churn(ed)?|quit|inactive|separated|attrited|gone)/i;
      const dvals = distinctValues(model, { table, column: attCol.name }, [], 50);
      const leftVal = dvals.find(v => LEFT_ATTRITION.test(v.label.trim()));
      if (leftVal && !filters.some(fl => fl.field.table === table && fl.field.column === attCol.name)) {
        filters.push({ field: { table, column: attCol.name }, values: [leftVal.key] });
        scope.push(`who left (${attCol.name}: ${leftVal.label})`);
      }
      if (counting || !values.length || assumedValue || values.every(v => v.measure && isRowCount(model, v.measure))) {
        values.splice(0, values.length, { table, column: prof?.countCol.name ?? attCol.name, agg: 'count', label: 'leavers' });
        assumedValue = false;
      }
    } else if (exitCol) {
      for (let i = dims.length - 1; i >= 0; i--) {
        if (dims[i].f.table === table && dims[i].f.column === exitCol.name) dims.splice(i, 1);
      }
      if (!times.length && !filters.some(fl => fl.field.table === table && fl.field.column === exitCol.name)) {
        filters.push({ field: { table, column: exitCol.name }, op: 'neq', value: '' });
        scope.push(`who left`);
      }
      if (counting || !values.length || assumedValue || values.every(v => v.measure && isRowCount(model, v.measure))) {
        values.splice(0, values.length, { table, column: prof?.countCol.name ?? exitCol.name, agg: 'count', label: 'leavers' });
        assumedValue = false;
      }
    }
  }
  // conditions read from the sentence's structure: "not", "except", "more than 10", "both A and B are X"
  // words that named a column of another table ("product category") are not a value of this one ("Product quality")
  const elsewhere = hits.filter(h => h.p.kind !== 'value' && h.p.ref.table && h.p.ref.table !== table);
  const own = elsewhere.length && !/["“'‘]/.test(question) ? tokens.filter((_, i) => !elsewhere.some(h => i >= h.start && i < h.end)).join(' ') : question;
  const rows = rowConditions(own, model, table);
  if (rows.length) applyConditions(rows, filters, scope, model, table, compare?.field);
  // "how many employees have more than 20 years exp": a heading used in a condition is not also what is counted or totalled
  const condCols = new Set(rows.filter(c => c.op !== 'eq' && c.op !== 'oneOf').map(c => c.column));
  if (condCols.size && values.some(v => v.column && condCols.has(v.column))) {
    const rest = values.filter(v => !(v.column && condCols.has(v.column)));
    if (counting || rest.length) {
      values.splice(0, values.length, ...rest);
      if (!values.length && prof) { const many = prof.subject.many === 'rows' ? `${model.table(table)?.name} rows` : prof.subject.many; values.push({ table, column: prof.countCol.name, agg: 'count', label: `number of ${many}` }); }
    }
  }

  // time: two periods with growth words compare them; otherwise the periods narrow the rows
  // "from Jan to Mar" and "between Jan and Mar" are a span of rows to total ("sales from Jan to Mar"), unless
  // the sentence asks how it moved ("how did sales change from Jan to Mar", "growth from 2023 to 2024")
  const spanWords = /\b(from\b.*\b(to|till|until|through|thru)\b|between\b.*\band\b)/.test(q);
  const growthWords = /\b(grow|grew|growth|change[ds]?|increase[ds]?|decrease[ds]?|decline[ds]?|rise|rose|fell|fall|drop(ped)?|vs|versus|compared?|went|go(ne)?\s+(up|down)|move[ds]?|differ\w*)\b/.test(q);
  let periods: Plan['periods'];
  if (date && times.length >= 2 && growthWords) { const [a, b] = [times[0], times[1]].sort((x, y) => x.range[0] - y.range[0]); periods = { field: date, from: a, to: b }; }
  else if (date && times.length === 1) { filters.push(timeFilter(date, times[0])); scope.push(`in ${times[0].label}`); }
  else if (date && times.length >= 2) {
    // "in 2023 and 2024": both, as one range
    const lo = Math.min(...times.map(t => t.range[0])), hi = Math.max(...times.map(t => t.range[1]));
    filters.push(timeFilter(date, { label: '', range: [lo, hi], level: 'year', key: '' }));
    const byStart = [...times].sort((a, b) => a.range[0] - b.range[0]);
    scope.push(spanWords && times.length === 2 ? `in ${byStart[0].label} to ${byStart[1].label}` : `in ${list2(times.map(t => t.label))}`);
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
  // "by carrier" that found a carrier code: split by the carrier's name, as a person would read it,
  // unless the question asks for the code itself
  if (dim && !dim.dateLevel && !/\b(id|ids|code|codes|key|number|no)\b/.test(q)) dim = namedDim(model, dim, profiles);
  // a heading the conditions are about is not how the answer is split ("whose primary skill is Java")
  const condAll = new Set(rows.map(c => c.column));
  if (dim && !dim.dateLevel && condAll.has(dim.column ?? '') && !(byIdx >= 0 && dims.some(d => d.f.column === dim!.column && d.at > byIdx))) {
    const other = dims.find(d => d.f.column !== dim!.column && !condAll.has(d.f.column ?? '') && colProfile(d.f)?.type !== 'date');
    dim = other?.f;
  }
  if (dim && !dim.dateLevel && attCol && dim.column === attCol.name && !/\b(?:by|per|across|for\s+each)\s+(?:attrition|status|employment\s*status)\b/i.test(q)) {
    dim = undefined;
  }
  // "average order value", "avg deal size": the main amount averaged over the rows
  const aov = /\b(?:average|avg|mean|typical)\s+([a-z]+)\s+(?:value|size|amount|worth|spend|ticket)\b/.exec(q);
  if (aov && prof && (prof.money ?? prof.sums[0]) && (assumedValue || !values.some(v => v.column && colProfile(v)?.role === 'measure'))) {
    const one = aov[1].replace(/s$/, '');
    const rowWord = prof.subject.one.toLowerCase() === one || (prof.idCol?.name.toLowerCase().includes(one) ?? false);
    if (rowWord) { const mc = (prof.money ?? prof.sums[0])!; values.splice(0, values.length, { table, column: mc.name, agg: 'avg' }); assumedValue = false; if (dim && !dim.dateLevel && (dim.column === prof.idCol?.name || colProfile(dim)?.distinct === prof.rows)) dim = undefined; }
  }
  // "average profit per order" with one row per order: "per order" says what is averaged over, not how to split
  if (dim && !dim.dateLevel && values.length && values.every(v => v.agg === 'avg') && byIdx >= 0 && /^(per|each)$/.test(tokens[byIdx]) && !RANK_HI.test(q) && !RANK_LO.test(q)) {
    const c = colProfile(dim);
    if (c && c.type !== 'number' && c.filled > 0 && c.distinct >= c.filled * 0.98) dim = undefined;
  }
  // "average age of employees in hr": the word for the rows found the ID heading, but nothing asks to split by it
  if (dim && !dim.dateLevel && agg && byIdx < 0 && !RANK_HI.test(q) && !RANK_LO.test(q) && !/\b(which|each|every|list|who)\b/.test(q)) {
    const c = colProfile(dim);
    if (c && (c.type !== 'number' || c.role === 'id') && c.filled > 0 && c.distinct >= c.filled * 0.98 && values.some(v => v.column && colProfile(v)?.role === 'measure')) dim = dims.find(d => d.f !== dim && colProfile(d.f)?.type !== 'date' && !((x => !!x && x.distinct >= x.filled * 0.98)(colProfile(d.f))) && !filters.some(f => f.field.column === d.f.column))?.f;
  }
  // "how many employees work overtime": a yes/no heading named in a count keeps the yes rows
  if (dim && !dim.dateLevel && counting && !(byIdx >= 0 && dims.some(d => d.f.column === dim!.column && d.at > byIdx)) && !/\b(each|every|per|which|wise)\b/.test(q)) {
    const dv = distinctValues(model, dim, [], 5);
    const yes = dv.find(v => /^(yes|y|true)$/i.test(v.label.trim()));
    if (dv.length === 2 && yes && dv.some(v => /^(no|n|false)$/i.test(v.label.trim()))) {
      filters.push({ field: { table: dim.table, column: dim.column }, values: [yes.key] });
      scope.push(`where ${dim.column} is ${yes.label}`);
      dim = undefined;
    }
  }
  // "income in hr department": the column a named value belongs to is not also how the answer is split
  if (dim && !dim.dateLevel && filters.some(f => f.values?.length === 1 && f.field.table === dim!.table && f.field.column === dim!.column)
    && !dims.some(d => d.f.column === dim!.column && ((byIdx >= 0 && d.at > byIdx) || /^(which|what|each|every|per|all)$/.test(tokens[d.at - 1] ?? '')))) {
    const other = dims.find(d => d.f.column !== dim!.column && !condAll.has(d.f.column ?? '') && colProfile(d.f)?.type !== 'date' && !filters.some(f => f.field.column === d.f.column));
    dim = other?.f;
  }

  // a condition on each group rather than on each row: "departments with more than 500 employees",
  // "job roles having fewer than 100 people", "regions whose average sales is above 1000"
  let having: Plan['having'];
  if (dim && !dim.dateLevel && prof) {
    const OPW = String.raw`(more\s+than|greater\s+than|over|above|exceeding|at\s+least|no\s+less\s+than|not\s+less\s+than|fewer\s+than|less\s+than|under|below|at\s+most|no\s+more\s+than|not\s+more\s+than|>=|<=|>|<)`;
    const NUM = String.raw`(-?\d[\d,]*(?:\.\d+)?)`;
    const opOf = (w: string): 'gt' | 'gte' | 'lt' | 'lte' => /^(at\s+least|no\s+less|not\s+less|>=)/.test(w) ? 'gte' : /^(at\s+most|no\s+more|not\s+more|<=)/.test(w) ? 'lte' : /^(fewer|less|under|below|<)/.test(w) ? 'lt' : 'gt';
    const rowWords = [prof.subject.many, prof.subject.one, ...(tableHint ? [model.table(tableHint)?.name ?? ''] : []), 'people', 'persons', 'staff', 'employees', 'employee', 'members', 'rows', 'records', 'entries', 'headcount', 'count', 'workers']
      .map(w => norm(w)).filter(w => w && w !== 'row' || w === 'rows');
    // "orders", "customers": the word for what an ID heading counts ("Order ID", "Customer Name")
    const entityNouns = new Map<string, ColumnProfile>();
    for (const c of prof.columns) {
      if (c.role !== 'id' && c.role !== 'entity') continue;
      const base = norm(c.name.replace(/([a-z])([A-Z])/g, '$1 $2')).split(' ').filter(w => !/^(id|ids|name|names|code|no|number|num|key)$/.test(w)).join(' ');
      if (!base || base.length < 3) continue;
      const many = /(s|x|ch|sh)$/.test(base) ? base + 'es' : /[^aeiou]y$/.test(base) ? base.slice(0, -1) + 'ies' : base + 's';
      for (const w of [many, base]) if (!entityNouns.has(w)) entityNouns.set(w, c);
    }
    rowWords.push(...entityNouns.keys());
    const leaverWords = leftWords ? ['leavers', 'people left', 'employees left', 'exits', 'attrition', 'resignations'] : [];
    const NOUN = `(${[...new Set([...leaverWords, ...rowWords])].sort((a, b) => b.length - a.length).map(w => w.replace(/[.*+?^${}()|[\]\\]/g, '\\$&').replace(/ /g, '\\s+')).join('|')})`;
    const s2 = q.replace(/,(?=\d{3}\b)/g, '');
    const a = new RegExp(String.raw`\b${OPW}\s+${NUM}\s+(?:of\s+)?(?:the\s+)?${NOUN}\b`).exec(s2)
      ?? new RegExp(String.raw`\b${NUM}\s+or\s+(more|fewer|less)\s+${NOUN}\b`).exec(s2)
      ?? new RegExp(String.raw`\b(?:number\s+of\s+|count\s+of\s+)?${NOUN}(?:\s+count)?\s+(?:is\s+|are\s+|of\s+|count\s+)?${OPW}\s+${NUM}\b`).exec(s2);
    const agg2 = new RegExp(String.raw`\b(average|avg|mean|median|total|sum(?:\s+of)?)\s+(?:of\s+)?(?:the\s+)?([a-z][a-z0-9&\s]{1,40}?)\s+(?:is\s+|are\s+|was\s+|of\s+)?${OPW}\s+${NUM}\b`).exec(s2);
    let countSaid: { op: 'gt' | 'gte' | 'lt' | 'lte'; n: number; noun: string; after?: boolean } | undefined;
    if (a) {
      if (/^\d|^-/.test(a[1]) && /^(more|fewer|less)$/.test(a[2])) countSaid = { op: a[2] === 'more' ? 'gte' : 'lte', n: +a[1].replace(/,/g, ''), noun: a[3] };
      else if (/^-?\d/.test(a[2] ?? '') && !/^-?\d/.test(a[1])) countSaid = { op: opOf(a[1]), n: +a[2].replace(/,/g, ''), noun: a[3] };
      else countSaid = { op: opOf(a[2]), n: +a[3].replace(/,/g, ''), noun: a[1], after: true };
    }
    // the noun is what is counted only when it is not itself a heading being compared ("employee number more than 500")
    if (countSaid?.after && rows.some(c => /^(gt|gte|lt|lte)$/.test(c.op) && Number(c.value) === countSaid!.n && !rowWords.some(w => norm(c.column ?? '').split(' ').join('') === w.replace(/ /g, '')) && colProfile({ table, column: c.column! })?.role === 'measure' && !/(^|[\s_])(id|no|number|code|count)$/i.test(c.column ?? '') && !/^(employee|emp)\s*(number|no|id|count)$/i.test(c.column ?? ''))) countSaid = undefined;
    if (countSaid && isFinite(countSaid.n)) {
      const leaverCount = leaverWords.some(w => countSaid!.noun.replace(/\s+/g, ' ') === w) || (leftWords && values[0]?.label === 'leavers');
      const ent = entityNouns.get(countSaid.noun.replace(/\s+/g, ' '));
      const rowsLabel = `number of ${prof.subject.many === 'rows' ? `${model.table(table)?.name} rows` : prof.subject.many}`;
      const v: FieldRef = leaverCount ? (values[0]?.label === 'leavers' ? values[0] : { table, column: prof.countCol.name, agg: 'count', label: 'leavers' })
        : ent && ent.distinct < ent.filled * 0.98 ? { table, column: ent.name, agg: 'countDistinct', label: `number of ${countSaid.noun.replace(/\s+/g, ' ').replace(/([^s])$/, '$1s')}` }
        : { table, column: prof.countCol.name, agg: 'count', label: rowsLabel };
      having = { value: v, op: countSaid.op, n: countSaid.n, said: countSaid.noun };
    } else if (agg2) {
      const words = norm(agg2[2]).split(' ').filter(Boolean);
      const hit = matchPhrases(words, phrasesFor(model)).find(h => (h.p.kind === 'column' && colProfile(h.p.ref)?.type === 'number') || (h.p.kind === 'measure' && !isRowCount(model, h.p.ref.measure!)));
      if (hit) {
        const ag = /^(average|avg|mean)$/.test(agg2[1]) ? 'avg' as const : agg2[1] === 'median' ? 'median' as const : 'sum' as const;
        const v: FieldRef = hit.p.kind === 'measure' ? hit.p.ref : { table: hit.p.ref.table, column: hit.p.ref.column, agg: ag };
        having = { value: v, op: opOf(agg2[3]), n: +agg2[4].replace(/,/g, ''), said: `${agg2[1]} ${agg2[2]}`.trim() };
      }
    }
    // "regions with sales more than 2,000,000": no single row comes near, so the number is each region's total
    if (!having && !countSaid) {
      const c = rows.find(r => (r.op === 'gt' || r.op === 'gte') && colProfile({ table, column: r.column! })?.role === 'measure' && colProfile({ table, column: r.column! })?.type === 'number');
      const cp = c ? colProfile({ table, column: c.column! }) : undefined;
      if (c && cp && cp.max !== undefined && Number(c.value) > cp.max && dim.column !== c.column) {
        having = { value: { table, column: c.column!, agg: cp.agg === 'avg' ? 'avg' : 'sum' }, op: c.op as 'gt' | 'gte', n: Number(c.value), said: c.column! };
      }
    }
    if (having) {
      const h = having;
      // "departments with more than 100 employees": the word for the rows found the ID column, but the groups are the departments
      const perRowCol = (f: FieldRef) => { const c = colProfile(f); return !!c && (c.type !== 'number' || c.role === 'id') && c.filled > 0 && c.distinct >= c.filled * 0.9; };
      const counted = h.value.column;
      if (perRowCol(dim) || dim.column === counted) { const other = dims.find(d => d.f.column !== counted && !perRowCol(d.f) && colProfile(d.f)?.type !== 'date' && colProfile(d.f)?.role !== 'measure'); if (other) dim = other.f; }
      // the number belongs to the groups, so it is no condition on the rows
      for (let i = filters.length - 1; i >= 0; i--) {
        const fl = filters[i];
        if (fl.op && /^(gt|gte|lt|lte)$/.test(fl.op) && Number(fl.value) === h.n) {
          filters.splice(i, 1);
          const si = scope.findIndex(x => x.startsWith('where ') && x.endsWith(` ${h.n}`)); if (si >= 0) scope.splice(si, 1);
        }
      }
      // with no other number named, what each group has of it is the number shown
      if (h.value.label === 'leavers' || assumedValue || !values.length || values.every(v => v.column && colProfile(v)?.type === 'date') || values.every(v => (v.agg === 'count' || (v.measure && isRowCount(model, v.measure))) || (h.value.column && v.column === h.value.column))) {
        values.splice(0, values.length, h.value); assumedValue = false;
      }
    }
  }
  // "department where employee number is more than 500": with no number named, each group's count of the rows that match
  if (!having && assumedValue && dim && !dim.dateLevel && prof && !((c => !!c && c.type !== 'number' && c.distinct >= c.filled * 0.9)(colProfile(dim))) && rows.some(c => /^(gt|gte|lt|lte|between|contains|begins|ends|neq|noneOf|has)$/.test(c.op))) {
    values.splice(0, values.length, { table, column: prof.countCol.name, agg: 'count', label: `number of ${prof.subject.many === 'rows' ? `${model.table(table)?.name} rows` : prof.subject.many}` });
    assumedValue = false;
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

  // about the rows themselves: "who has the highest bill rate", "list the testers in Pune"
  let records: Plan['records'];
  if (leftWords && /\b(who|which\s+(?:people|staff|employees?)|list|names?\s+of)\b/i.test(q)) {
    records = 'list';
    dim = undefined;
  }
  const label = prof ? labelColumn(prof) : undefined;
  const numberNamed = (values[0]?.column && values[0].table === table && colProfile(values[0])?.type === 'number' && colProfile(values[0])?.role === 'measure') || (values[0]?.measure && !isRowCount(model, values[0].measure));
  const ranks = !!(topN || botN || RANK_HI.test(q) || RANK_LO.test(q));
  if (prof && label && !counting && !compare && !periods && !level && !having) {
    // a column with a different value on every row names the rows themselves (a name, an employee ID)
    const perRow = (f?: FieldRef) => { const c = f && f.table === table && !f.dateLevel ? colProfile(f) : undefined; return !!c && c.type !== 'number' && c.distinct >= c.filled * 0.9 && c.filled > 0; };
    // "employee" found Employee Name: the rows themselves, even when two people share a name
    const nameish = (f?: FieldRef) => !!f && f.table === table && !f.dateLevel && !!f.column && (f.column === prof.idCol?.name || f.column === label.name || (/(^|[\s_])(full\s*)?name$/i.test(f.column) && prof.subject.one !== 'row' && f.column.toLowerCase().includes(prof.subject.one.toLowerCase()) && !dims.some(d => d.f === f && byIdx >= 0 && d.at > byIdx)));
    if (perRow(dim) || (nameish(dim) && ranks && numberNamed)) dim = { table, column: label.name };
    const forRecords = asksForRecords(q, prof, model.table(table)?.name ?? '', recordHit) || (filters.length > 0 && !counting && /\b(list|lists|listing|names?\s+of|show\s+(me\s+)?(all\s+)?(the\s+)?|give\s+(me\s+)?(the\s+)?(list|names?))\b/.test(q)) || (dim?.column === label.name && dim.table === table) || (!dim && ranks && !agg);
    if (forRecords && numberNamed && ranks && (!dim || dim.column === label.name)) {
      records = 'rank'; op = 'rank'; dim = { table, column: label.name };
      dir = botN || (RANK_LO.test(q) && !topN) ? 'asc' : 'desc';
      if (RANK_LO.test(q) && RANK_HI.test(q)) dir = q.search(RANK_LO) < q.search(RANK_HI) ? 'asc' : 'desc';
      n = topN ? +(topN[1] ?? topN[2]) : botN ? +(botN[1] ?? botN[2]) : 1;
    } else if (forRecords && !numberNamed && (DATE_FIRST.test(q) || DATE_LAST.test(q)) && (!dim || dim.column === label.name || dims.some(d => d.f === dateDim?.f))) {
      // "who joined first": the earliest (or latest) date named, else the main date
      const d = dateDim?.f ?? (date && /\b(join|joined|hired|started|ordered|created|opened|raised)\b/.test(q) ? date : undefined);
      if (d) {
        records = 'rank'; op = 'rank'; dim = { table, column: label.name };
        values.splice(0, values.length, { table: d.table, column: d.column, agg: 'min' });
        dir = DATE_FIRST.test(q) && !(DATE_LAST.test(q) && q.search(DATE_LAST) < q.search(DATE_FIRST)) ? 'asc' : 'desc';
        n = topN ? +(topN[1] ?? topN[2]) : 1;
      }
    } else if (forRecords && !ranks && filters.length && (!dim || dim.column === label.name) && !/\b(total|sum|average|avg|mean|median|share|trend|percent|percentage|proportion|ratio|growth)\b/.test(said) && (!values.length || assumedValue || values.every(v => v.measure && isRowCount(model, v.measure)) || values.every(v => v.column && rows.some(c => c.column === v.column && c.op !== 'eq' && c.op !== 'oneOf')) || /\b(list|show|who|whom|which|give|find|display|names?|get)\b/.test(q))) {
      records = 'list'; dim = undefined;
    }
  }

  // "which products lose money": the items below zero, worst first
  let negativeOnly = false;
  if (dim && !dim.dateLevel && /\b(los(e|es|ing|t)\s+money|loss[\s-]*making|unprofitab\w*|in\s+the\s+red|below\s+zero|negative)\b/.test(q)) { op = 'rank'; dir = 'asc'; n = n && n > 1 ? n : 10; negativeOnly = true; }
  // "sub categories where profit is below 0": the groups whose own total is below zero, not the rows
  else if (dim && !dim.dateLevel && !records) {
    const zi = filters.findIndex(f => (f.op === 'lt' || f.op === 'lte') && Number(f.value) === 0 && values.some(v => v.column === f.field.column && v.agg !== 'avg'));
    if (zi >= 0) {
      const fl = filters[zi]; filters.splice(zi, 1);
      const si = scope.findIndex(x => x.startsWith(`where ${fl.field.column}`)); if (si >= 0) scope.splice(si, 1);
      op = 'rank'; dir = 'asc'; n = n && n > 1 ? n : 10; negativeOnly = true;
    }
  }
  // a share needs something to be a share of: the named value inside the whole, or a split
  if (op === 'share' && !filters.some(f => f.values) && !dim) op = 'value';

  // a word that fits several headings ("experience" for Xoriant and Total Experience): ask which, unless something settles it
  let choose: Plan['choose'];
  const amb = hits.find(h => h.p.alts && h.p.alts.length > 1);
  if (amb) {
    const ambWord = amb.p.words.join(' ').toLowerCase();
    const isEntityWord = ENTITY_WORDS.has(ambWord)
      || (prof && (prof.subject.one.toLowerCase() === ambWord || prof.subject.many.toLowerCase() === ambWord));
    const isCountAgg = counting || values.some(v => v.agg === 'count' || (v.measure && isRowCount(model, v.measure)));
    if (!isEntityWord && !isCountAgg) {
      const cols = new Set(amb.p.alts!.map(a => a.column));
      const used = [...values, ...(dim ? [dim] : [])].some(v => v.column && cols.has(v.column) && v.table === amb.p.ref.table);
      const settled = filters.some(f => cols.has(f.field.column ?? ''));
      // the word as typed is a whole word of one heading only ("units" in units_shipped, while unit_cost has "unit"): that one
      const typed = tokens.slice(amb.start, amb.end).map(w => w.toLowerCase());
      const whole = amb.p.alts!.filter(a => typed.every(w => wordsOf(a.column ?? '').includes(w)));
      if (used && !settled && whole.length === 1 && amb.p.alts!.length > 1) {
        const pickCol = whole[0].column;
        const swap = (f: FieldRef): FieldRef => (f.column && cols.has(f.column) && f.table === amb.p.ref.table ? { ...f, column: pickCol } : f);
        values.splice(0, values.length, ...values.map(swap));
        if (dim) dim = swap(dim);
      } else if (used && !settled) {
        const said = tokens.slice(amb.start, amb.end);
        const re = new RegExp(`\\b${said.map(w => w.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')).join('\\W+')}\\w*`, 'i');
        const asks = amb.p.alts!.map(a => (re.test(question) ? question.replace(re, a.column!) : `${question} (${a.column})`).replace(/\s+/g, ' ').trim());
        choose = { said: amb.p.words.join(' '), options: amb.p.alts!, asks };
      }
    }
  }

  const found = hits.length + times.length + (level ? 1 : 0) + rows.length;
  // "attrition rate by department": the share of each group who left, not a count or another column
  let rate: Plan['rate'];
  if (attCol && /\b(attrition|turnover|churn|leaver|exit|resignation|leaving)s?\s+(rate|%|percent(age)?|ratio)\b|\b(rate|percent(age)?|%|share|proportion)\s+of\s+(attrition|leavers|people\s+(who\s+)?left|employees\s+(who\s+)?left|turnover)\b/i.test(q)) {
    const LEFT = /^(yes|y|true|1|left|leaver|exit(ed)?|resigned?|terminated|churn(ed)?|quit|inactive|separated|attrited|gone)/i;
    const lv = distinctValues(model, { table, column: attCol.name }, [], 50).find(v => LEFT.test(v.label.trim()));
    if (lv) {
      rate = { field: { table, column: attCol.name }, key: lv.key, label: 'attrition rate' };
      for (let i = filters.length - 1; i >= 0; i--) if (filters[i].field.column === attCol.name) filters.splice(i, 1);
      for (let i = scope.length - 1; i >= 0; i--) if (/^who left/.test(scope[i])) scope.splice(i, 1);
      values.splice(0, values.length, { table, column: prof!.countCol.name, agg: 'count', label: 'attrition rate' });
      assumedValue = false; records = undefined; having = undefined;
      if (dim && op !== 'rank') op = 'breakdown';
      if (!dim) op = 'value';
      if (dim && /^(PerformanceRating|.*rating)$/i.test(dim.column ?? '') && !/\brating\b/i.test(q)) dim = undefined;
    }
  }
  // "readmission rate by department", "share of churned": the share of rows whose yes/no column is yes,
  // for any such column whose name the word is a form of (Readmitted, Churned, Is Fraud)
  if (!rate && prof) {
    const rm = /\b([a-z][a-z-]{3,})\s+(?:rate|rates|%|percent(?:age)?|ratio|share)\b|\b(?:rate|percent(?:age)?|share|proportion|%)\s+(?:of\s+)?(?:the\s+)?([a-z][a-z-]{3,})\b/i.exec(q);
    const word = rm ? (rm[1] ?? rm[2]).toLowerCase() : '';
    const flag = word && !/^(the|this|that|what|which|growth|interest|tax|conversion|click|error|exchange|bill|hourly|daily|unit)$/.test(word)
      ? prof.columns.find(c => c.role === 'flag' && c.flagValue !== undefined && wordsOf(c.name).some(w => sameWord(w, word))) : undefined;
    if (flag) {
      const fv = distinctValues(model, { table, column: flag.name }, [], 10).find(v => v.label.trim().toLowerCase() === String(flag.flagValue).trim().toLowerCase());
      if (fv) {
        const said = /^(yes|true|y|1)$/i.test(fv.label) ? `are ${flag.name}` : `are ${fv.label}`;
        rate = { field: { table, column: flag.name }, key: fv.key, label: `${word} rate`, verb: said };
        for (let i = filters.length - 1; i >= 0; i--) if (filters[i].field.column === flag.name) filters.splice(i, 1);
        values.splice(0, values.length, { table, column: prof.countCol.name, agg: 'count', label: `${word} rate` });
        assumedValue = false; records = undefined; having = undefined;
        if (dim && (dim.column === flag.name)) dim = undefined;
        if (dim && op !== 'rank') op = 'breakdown';
        if (!dim) op = 'value';
      }
    }
  }
  // "admissions per month", "orders by year", "signups each month": no number named, and the noun is the
  // thing a date or an identifier records, so the answer counts them (distinct ids, else rows), never the main amount
  if (assumedValue && prof && !rate) {
    const nouns = q.split(/[^a-z0-9]+/).filter(w => w.length >= 5 && /s$/.test(w) && !/^(sales|totals?|values?|amounts?|trends?|months?|years?|weeks?|days?|quarters?|numbers?|items?|things?|details?|results?|figures?|charts?|graphs?|basis|analysis|status|is|this|across)$/.test(w));
    const idHit = prof.columns.find(c => (c.role === 'id' || /\b(?:id|no|number|code|ref)\b/i.test(c.name)) && nouns.some(nn => wordsOf(c.name).filter(w => !/^(id|no|number|code|ref|key)$/.test(w)).some(w => sameWord(w, nn))));
    const dateHit = !idHit ? prof.columns.find(c => c.type === 'date' && nouns.some(nn => wordsOf(c.name).filter(w => !/^(date|on|at|time|day)$/.test(w)).some(w => sameWord(w, nn)))) : undefined;
    const noun = nouns.find(nn => (idHit && wordsOf(idHit.name).some(w => sameWord(w, nn))) || (dateHit && wordsOf(dateHit.name).some(w => sameWord(w, nn))));
    if (noun && (idHit || dateHit) && (dim?.dateLevel || op === 'trend' || dim || /\b(per|each|every|by)\b/.test(q))) {
      const repeats = idHit ? (colProfile({ table, column: idHit.name })?.distinct ?? 0) < prof.rows : false;
      values.splice(0, values.length, idHit && repeats ? { table, column: idHit.name, agg: 'countDistinct', label: `number of ${noun}` } : { table, column: (idHit ?? prof.countCol).name, agg: 'count', label: `number of ${noun}` });
      assumedValue = false;
      // "admissions per month": the months of the date that names them
      if (dateHit && dim?.dateLevel && dim.column !== dateHit.name) dim = { ...dim, column: dateHit.name };
    }
  }
  // a balance on a snapshot table (an account's closing balance each month): added up across dates it
  // counts the same money several times, so without a split by that date the total is the latest date's
  if (prof) {
    const snap = snapshotOf(model, table);
    const semi = snap ? values.filter(v => v.column && v.agg !== 'avg' && v.agg !== 'count' && v.agg !== 'countDistinct' && snap.semi.includes(v.column)) : [];
    const byDate = dim?.column === snap?.date || compare?.field.column === snap?.date || periods?.field.column === snap?.date;
    if (snap && semi.length && !byDate && !filters.some(f => f.field.column === snap.date)) {
      const span = dateSpan(model, { table, column: snap.date });
      if (span) {
        filters.push({ field: { table, column: snap.date }, op: 'between', value: String(span[1]), value2: String(span[1]) });
        const p1 = serialToParts(span[1]);
        scope.push(`the latest ${snap.date}, ${p1.d} ${MON3[p1.m - 1]} ${p1.y} (a balance is not added up across dates)`);
      }
    }
  }
  // "hired in 2020" can give both a year range and a plain "Hire Date is 2020" on the same date
  // column; the plain one matches no date at all, so keep the range
  for (let i = filters.length - 1; i >= 0; i--) {
    const fl = filters[i];
    if (fl.op === 'eq' && /^(?:19|20)\d{2}$/.test(String(fl.value ?? '')) && filters.some(o => o !== fl && o.op === 'between' && o.field.column === fl.field.column)) {
      filters.splice(i, 1);
      const k = scope.findIndex(x => x === `where ${fl.field.column} is ${fl.value}`);
      if (k >= 0) scope.splice(k, 1);
    }
  }
  // "employees hired in 2020", "orders shipped in March": the rows themselves are counted, not the main amount
  if (assumedValue && prof && prof.subject.many !== 'rows' && !dim && filters.length && op === 'breakdown'
    && new RegExp(`^\\s*(?:the\\s+|all\\s+)?${prof.subject.many}\\s+(?:who\\s+|that\\s+|which\\s+)?(?:were\\s+|was\\s+|got\\s+)?[a-z]+ed\\b`, 'i').test(question)) {
    values.splice(0, values.length, { table, column: prof.countCol.name, agg: 'count', label: `number of ${prof.subject.many}` });
    op = 'value'; assumedValue = false;
  }
  if (having && dim && op !== 'rank') { op = 'breakdown'; records = undefined; }
  if (having && !dim) having = undefined;
  // "best selling" read as a sales heading the person never said: another table's own sales figure may fit better
  const soldGuess = question !== asked && values.length === 1 && !!values[0].column && norm(question).includes(norm(values[0].column)) && !norm(asked).includes(norm(values[0].column)) ? true : undefined;
  return { op, values, dim, filters, n, dir, compare, periods, scope, table, found, assumedValue, question, negativeOnly, records, choose, having, rate, ...(soldGuess ? { soldGuess } : {}) };
}

// ── conditions from the sentence ───────────────────────────────────────

const infoCache = new WeakMap<Model, { gen: number; tables: unknown; big: number; byTable: Map<string, ColumnInfo[]> }>();
/** Each column of a table with the values it holds, for reading conditions. */
export function columnInfo(model: Model, table: string): ColumnInfo[] {
  let hit = infoCache.get(model);
  if (!hit || hit.gen !== model.engine.generation || hit.tables !== model.wb.tables || hit.big !== bigTotalsVersion()) { hit = { gen: model.engine.generation, tables: model.wb.tables, big: bigTotalsVersion(), byTable: new Map() }; infoCache.set(model, hit); }
  const got = hit.byTable.get(table);
  if (got) return got;
  const ds = model.dataset(table);
  const info: ColumnInfo[] = !ds ? [] : ds.headers.map((h, i) => ({
    name: h, numeric: ds.types[i] === 'number',
    values: ds.types[i] === 'text' ? distinctValues(model, { table, column: h }, [], 400).map(v => v.label) : [],
    // cells holding lists ("Testing, Selenium, Java"): their items, from every row
    items: ds.types[i] === 'text' ? listItems(ds.cols[i]) : undefined,
  }));
  hit.byTable.set(table, info);
  return info;
}

/** The conditions a question puts on the rows, when it says more than plain values ("not", numbers, "both"). */
export function rowConditions(question: string, model: Model, table: string): RowCond[] {
  const quoted: string[] = [];
  const text = question.replace(/"([^"]*)"|“([^”]*)”|'([^']{1,60})'(?=\s|[,.?!]|$)|‘([^’]*)’/g, (_m, a, b, c, d) => { quoted.push(a ?? b ?? c ?? d ?? ''); return ` \u0001${quoted.length - 1}\u0001 `; });
  const prof = mainProfile(model, table);
  const r = readRowConditions(text, columnInfo(model, table), { quoted, nouns: [model.table(table)?.name ?? '', prof?.subject.one ?? '', prof?.subject.many ?? ''] });
  const ds = model.dataset(table);
  const sample = (col: string) => { const i = ds?.headers.indexOf(col) ?? -1; return i < 0 ? [] : (ds!.cols[i].slice(0, 500).filter(v => typeof v === 'number') as number[]); };
  return fixPercents(r.conds, sample).filter(c => c.column && !c.guessed && c.op !== 'any'
    // a year or a count said in passing ("in 2024", "top 5") is not a condition on a number column
    && !(/^(?:gt|gte|lt|lte|between|eq)$/.test(c.op) && columnInfo(model, table).find(x => x.name === c.column)?.numeric && /^(?:19|20)\d{2}$/.test(c.value) && !/\b(?:above|over|below|under|more|less|greater|at\s+least|at\s+most|between)\b/.test(question.toLowerCase()))
    // "sales by region in 2023": the year is a period, not a value of Region, unless Region really holds it
    && !(c.op === 'eq' && /^(?:19|20)\d{2}$/.test(c.value) && (() => { const x = columnInfo(model, table).find(i => i.name === c.column); return !!x && !x.numeric && !x.values.includes(c.value); })()));
}

/** Fold read conditions into the plan's filters: they settle which column a value belongs to, and add "not" and number conditions. */
function applyConditions(conds: RowCond[], filters: VisualFilter[], scope: string[], model: Model, table: string, skip?: FieldRef) {
  // the plain reading's values on a column the conditions speak about give way to them ("excluding QE++" is not "QE")
  const touched = new Set(conds.map(c => c.column));
  for (let i = filters.length - 1; i >= 0; i--) {
    const fl = filters[i];
    if (!fl.values || fl.field.table !== table || !touched.has(fl.field.column ?? '')) continue;
    if (skip && skip.column === fl.field.column) continue;
    for (const k of fl.values) { const si = scope.indexOf(labelOfKey(model, fl.field, k)); if (si >= 0) scope.splice(si, 1); }
    const label = list2(fl.values.map(k => labelOfKey(model, fl.field, k)));
    const si = scope.indexOf(label); if (si >= 0) scope.splice(si, 1);
    filters.splice(i, 1);
  }
  const keyOf = (f: FieldRef, v: string) => model.fieldCodes(f)?.keys.find(k => k.label.trim().toLowerCase() === v.trim().toLowerCase())?.key;
  const dropValue = (key: string) => {
    for (let i = filters.length - 1; i >= 0; i--) {
      const fl = filters[i];
      if (!fl.values?.includes(key)) continue;
      fl.values = fl.values.filter(k => k !== key);
      if (!fl.values.length) { const label = labelOfKey(model, fl.field, key); filters.splice(i, 1); const si = scope.indexOf(label); if (si >= 0) scope.splice(si, 1); }
    }
  };
  for (const c of conds) {
    const field: FieldRef = { table, column: c.column! };
    if (skip && skip.column === field.column) continue;
    const vs = c.value.split('|');
    if (c.op === 'eq' || c.op === 'oneOf') {
      const keys = vs.map(v => keyOf(field, v));
      if (keys.some(k => !k)) {
        if (vs.length === 1 && !isNaN(Number(vs[0]))) {
          filters.push({ field, op: 'eq', value: vs[0] });
          scope.push(`where ${c.column} is ${vs[0]}`);
        } else if (vs.length === 1) {
          filters.push({ field, op: (c.op === 'oneOf' ? 'eq' : c.op) as CondOp, value: vs[0] });
          scope.push(`where ${c.column} is ${vs[0]}`);
        } else {
          filters.push({ field, op: (c.op === 'oneOf' ? 'eq' : c.op) as CondOp, value: c.value });
          scope.push(`where ${c.column} is ${list2(vs)}`);
        }
        continue;
      }
      // a value the plain reading put on another column belongs here
      for (const k of keys) {
        for (const fl of filters) if (fl.values && fl.field.column !== field.column && fl.values.some(x => model.fieldCodes(fl.field)?.keys.find(y => y.key === x)?.label.toLowerCase() === labelOfKey(model, field, k!).toLowerCase())) {
          const other = fl.values.find(x => model.fieldCodes(fl.field)?.keys.find(y => y.key === x)?.label.toLowerCase() === labelOfKey(model, field, k!).toLowerCase())!;
          const stillThere = conds.some(o => o !== c && o.column === fl.field.column && o.value.toLowerCase().split('|').includes(labelOfKey(model, field, k!).toLowerCase()));
          if (!stillThere) dropValue(other);
        }
      }
      const have = filters.find(fl => fl.values && fl.field.column === field.column);
      if (have) { for (const k of keys) if (!have.values!.includes(k!)) have.values!.push(k!); }
      else { filters.push({ field, values: keys as string[] }); scope.push(conds.length > 1 || keys.every(k => /^(?:yes|no|y|n|true|false)$/i.test(labelOfKey(model, field, k!).trim())) ? `where ${c.column} is ${list2(keys.map(k => labelOfKey(model, field, k!)))}` : list2(keys.map(k => labelOfKey(model, field, k!)))); }
      continue;
    }
    if (c.op === 'neq' || c.op === 'noneOf') {
      for (const v of vs) {
        const k = keyOf(field, v);
        if (k) dropValue(k);
        filters.push({ field, op: 'neq', value: v });
      }
      scope.push(`not ${list2(vs)}`);
      continue;
    }
    if (c.op === 'any') continue;
    if (c.op === 'has' || c.op === 'hasNot') {
      // a value the plain reading took as a whole cell of some column belongs to this list instead
      if (c.op === 'has') for (const v of vs) for (const fl of [...filters]) if (fl.values && fl.field.column !== field.column) {
        const other = fl.values.find(x => model.fieldCodes(fl.field)?.keys.find(y => y.key === x)?.label.trim().toLowerCase() === v.trim().toLowerCase());
        if (other && !conds.some(o => o !== c && o.column === fl.field.column)) dropValue(other);
      }
      filters.push({ field, op: c.op, value: c.value });
      scope.push(`where ${sayOp(c)}`);
      continue;
    }
    filters.push({ field, op: c.op, value: c.value, value2: c.value2 });
    scope.push(`where ${sayOp(c)}`);
  }
}

const sayOp = (c: RowCond) => {
  const col = c.column!.replace(/\s*\([^)]*\)\s*$/, '');
  switch (c.op) {
    case 'gt': return `${col} is above ${c.value}`;
    case 'gte': return `${col} is at least ${c.value}`;
    case 'lt': return `${col} is below ${c.value}`;
    case 'lte': return `${col} is at most ${c.value}`;
    case 'between': return `${col} is between ${c.value} and ${c.value2}`;
    case 'has': return `${col} includes ${list2(c.value.split('|'))}`;
    case 'hasNot': return `${col} does not include ${list2(c.value.split('|'))}`;
    case 'contains': return `${col} contains ${c.value}`;
    case 'notContains': return `${col} does not contain ${c.value}`;
    case 'begins': return `${col} starts with ${c.value}`;
    case 'ends': return `${col} ends with ${c.value}`;
    case 'blank': return `${col} is empty`;
    case 'notBlank': return `${col} is filled in`;
    default: return `${col} is ${c.value}`;
  }
};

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
