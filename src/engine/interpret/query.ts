// Questions and charts: a sentence → what to calculate (metrics, groups, filters, ranking, chart).
//
// The sentence is tagged left to right: the longest run of words that names a column, a measure or
// a value becomes one tag; the words around tags say what each one is for ("by" before a group,
// "top 3" for ranking, "over 30" for a filter, "how many" for counting). The schema linker decides
// what each run of words means, so the same reading works on any workbook.

import type { Agg, DateLevel } from '../types';
import type { Schema, Field, Candidate, ValueEntry, TableEntry } from './schema';
import {
  tokenize, stem, STOP, STRUCTURE, AGG_WORDS, HIGH, LOW, SUPERLATIVE_MEANS, GROUP_BEFORE, GRAIN_WORDS, OVER_TIME,
  CHART_TYPES, CHART_WORD, COMPARE, COMPARE_MEANS, CONCEPT_WORDS, ROW_WORDS, VERB_HINTS,
} from './lexicon';
import { extractPeriods, placePeriod } from './time';
import { applyTerms } from '../definitions';
import { readBusinessMetric, type DefinedMetric } from './metrics';
import { cannotReadSafely } from './refuse';
import type { ColumnDefinition, TermDefinition } from '../definitions/types';

export interface QueryMetric { field?: string; measure?: string; agg?: Agg; rows?: true }
export interface QueryFilter { column: string; op: 'eq' | 'neq' | 'gt' | 'gte' | 'lt' | 'lte' | 'between' | 'in' | 'blank' | 'notBlank'; value?: string; value2?: string; values?: string[] }
export interface QuerySpec {
  table: string;
  metrics: QueryMetric[];
  groupBy: { column: string; level?: DateLevel }[];
  filters: QueryFilter[];
  topN?: number;
  sort?: 'asc' | 'desc';
  chart?: string;
  /** what was assumed, said back with the answer */
  assumptions: string[];
  /** metrics worked out by a formula of their own (weighted averages, margins): named by the metrics above */
  define?: DefinedMetric[];
}
/** A correction worth remembering, saved only when the person says so (never on the click alone). */
export interface Learn {
  /** a word of the workbook's vocabulary ("bookings" means Billed) */
  term?: TermDefinition;
  /** a column's definition (which way is good, how it is summarised) */
  column?: { table: string; column: string; patch: Partial<ColumnDefinition> };
  /** what will be remembered, in plain words */
  note: string;
}
export interface Choice { label: string; /** the sentence again, with the choice named outright */ ask: string; learn?: Learn }
export interface Clarification { question: string; choices: Choice[]; /** the sentence of the request it is about */ said?: string }
export type QueryReading = { spec: QuerySpec } | { clarify: Clarification };

interface Tok { w: string; s: string; used: boolean; i: number; /** "no" in "with no X": X is blank */ blankCue?: boolean }
interface Tag { kind: 'field'; start: number; end: number; said: string; cands: Candidate[] }
interface VTag { kind: 'value'; start: number; end: number; said: string; field: Field; value: ValueEntry; others: { field: Field; value: ValueEntry }[] }

const SERIAL = (y: number, m: number, d: number) => Math.round((Date.UTC(y, m - 1, d) - Date.UTC(1899, 11, 30)) / 86400000);
const GROUP_PHRASE = /^(?:for\s+(?:each|every)|in\s+each|(?:broken|split|grouped|segmented|sliced)\s+(?:down\s+)?by|break\s*down\s+by|according\s+to|based\s+on|split\s+by)$/;
const LEAD_INS = new Set(['which', 'what', 'whose', 'who']);
const JOINERS = new Set(['and', 'the', '&', 'or', 'then', 'their', 'its', 'each', 'every', 'of']);
/** Words that exclude what follows them. Longer cues first. */
const NEG_CUES: string[][] = [
  ['not', 'including'], ['not', 'counting'], ['leave', 'out'], ['leaving', 'out'], ['leave', 'aside'], ['other', 'than'], ['apart', 'from'], ['aside', 'from'],
  ['except', 'for'], ['except'], ['excluding'], ['exclude'], ['excludes'], ['excluded'], ['excl'], ['without'], ['outside'], ['ignoring'], ['ignore'], ['unless'],
  ['but', 'not'], ['but'], ['not'], ["isn't"], ["aren't"], ["wasn't"], ["weren't"], ["didn't"], ["don't"], ["doesn't"], ['non'], ['never'],
];
/** Words after which an exclusion no longer applies. */
const SCOPE_END = new Set(['by', 'per', 'only', 'where', 'then', 'versus', 'vs', 'wise']);
/** Leftover words that never stand for a number. */
const SLOT_SAFE = /^(?:only|just|all|our|my|the|this|that|these|those|so|far|ever|anything|everything|please|thanks|now|today|then|again|instead|also|across|any|each|every|whole|entire|company|business|us|team)$/;
const BLANK_WORDS = new Set(['blank', 'blanks', 'empty', 'missing', 'null', 'nulls', 'unfilled']);

/** Is this sentence asking for a chart, and which kind? */
export function chartOf(lower: string): { chart?: string; asked: boolean } {
  for (const [re, type] of CHART_TYPES) if (re.test(lower)) return { chart: type, asked: true };
  return { asked: CHART_WORD.test(lower) };
}

export function readQuery(asked: string, schema: Schema): QueryReading {
  let text = asked;
  const assumptions: string[] = [];
  // "(share)": a choice from the rate question below, asking for the share of rows outright
  const shareMode = /\s*\(share\)\s*$/i.test(text);
  if (shareMode) text = text.replace(/\s*\(share\)\s*$/i, '');
  // the workbook's own words first ("bookings" means Billed), as saved in its business definitions
  const termed = applyTerms(text, schema.defs.terms);
  for (const t of termed.used) assumptions.push(`"${t.phrase}" means ${t.means}, as defined for this workbook.`);
  // "where higher is better", "(lower is better)": which way is good, for this request only
  let inlineDirection: 'higher' | 'lower' | undefined;
  const plain = termed.text.replace(/[,(]?\s*(?:where|when|and)?\s*(higher|lower|more|less|bigger|smaller)\s+(?:[\w%-]+\s+){0,3}?is\s+(better|worse)\s*\)?/i, (_, which: string, good: string) => {
    const up = /^(?:higher|more|bigger)$/i.test(which);
    inlineDirection = up === /better/i.test(good) ? 'higher' : 'lower';
    return ' ';
  }).trim();
  // words that cannot be acted on safely (business days, time zones, inflation, outliers…): said, never forced
  const unsafe = cannotReadSafely(plain, schema);
  if (unsafe) return { clarify: unsafe };
  // business metrics one word does not settle (churn rate, margin) or that have one standard formula
  const bm = readBusinessMetric(plain, schema);
  if (bm && 'clarify' in bm) return bm;
  const defined = bm?.metric;
  if (bm) assumptions.push(bm.note);
  // periods in words ("last quarter", "Q1 2025", "FY24") are taken out first, so their words are not columns
  const { rest: said, periods } = extractPeriods(bm ? bm.rest : plain, schema.fiscalStart);
  const lower = said.toLowerCase();
  const toks: Tok[] = tokenize(said).map((w, i) => ({ w, s: stem(w), used: false, i }));
  const use = (a: number, b: number) => { for (let k = a; k < b; k++) toks[k].used = true; };
  const word = (k: number) => toks[k]?.w ?? '';

  // ── the shape of the answer ──
  const chart = chartOf(lower);
  if (chart.asked) toks.forEach(t => { if (/^(?:chart|charts|graph|graphs|plot|plotted|visual|visualise|visualize|visualisation|visualization|draw|diagram|picture|pie|donut|doughnut|bar|bars|line|card|kpi|scorecard|tile|scatter|bubble|histogram|treemap|area|matrix)$/.test(t.w)) t.used = true; if (t.w === 'column' && /^(?:chart|graph|plot)$/.test(word(t.i + 1))) t.used = true; if (t.w === 'table' && chart.chart === 'table') t.used = true; });

  let topN: number | undefined, sort: 'asc' | 'desc' | undefined, countAsked = false, superlative: string | undefined;
  for (let k = 0; k < toks.length; k++) {
    const t = toks[k];
    if (/^\d+$/.test(t.w) && k > 0 && (HIGH.test(word(k - 1)) || LOW.test(word(k - 1))) && word(k + 1) !== 'than') {
      topN = +t.w; sort = HIGH.test(word(k - 1)) ? 'desc' : 'asc'; superlative ??= word(k - 1); t.used = true; toks[k - 1].used = true;
    } else if (/^\d+$/.test(t.w) && (HIGH.test(word(k + 1)) || LOW.test(word(k + 1))) && +t.w < 1000 && !/^(?:19|20)\d\d$/.test(t.w)) {
      topN = +t.w; sort = HIGH.test(word(k + 1)) ? 'desc' : 'asc'; superlative ??= word(k + 1); t.used = true; toks[k + 1].used = true;
    }
  }
  for (const t of toks) {
    if (t.used || ['more', 'less', 'higher', 'lower', 'bigger', 'larger', 'smaller'].includes(t.w)) continue;
    if ((HIGH.test(t.w) || LOW.test(t.w) || SUPERLATIVE_MEANS[t.w]) && word(t.i + 1) !== 'than' && !(word(t.i - 1) === 'at' && /^(?:least|most)$/.test(t.w))) {
      sort ??= LOW.test(t.w) ? 'asc' : 'desc'; superlative ??= t.w; t.used = true;
    }
  }
  // "how many", "number of", "count"
  const countLead = /\b(?:how\s+many|number\s+of|no\.?\s+of|num\s+of|count\s+of|count|tally\s+of|headcount|head\s+count)\b/.exec(lower);
  if (countLead) {
    countAsked = true;
    for (const t of toks) if (/^(?:how|many|count|tally|headcount)$/.test(t.w) || (/^(?:number|no|num)$/.test(t.w) && word(t.i + 1) === 'of')) { t.used = true; if (word(t.i + 1) === 'of') toks[t.i + 1].used = true; }
  }
  // explicit aggregation
  let agg: Agg | undefined;
  for (const t of toks) {
    if (t.used) continue;
    const hit = AGG_WORDS.find(([re]) => re.test(t.w));
    if (hit) { agg ??= hit[1]; t.used = true; }
  }
  if (agg === 'countDistinct') { countAsked = true; agg = undefined; }

  // comparisons on numbers: "over 30", "at least 5", "older than 50"
  const comparisons: { op: QueryFilter['op']; num: string; cue: number; after: number; meaning?: string }[] = [];
  for (let k = 0; k < toks.length; k++) {
    const t = toks[k];
    if (t.used || !/^-?\d+(?:\.\d+)?$/.test(t.w) || /^(?:19|20)\d\d$/.test(t.w) && /^(?:in|for|during|since|from|of|before|after)$/.test(word(k - 1))) continue;
    // a decimal written "0.2" is three tokens: 0 . 2 → tokenize keeps it whole only without spaces
    const before = toks.slice(Math.max(0, k - 4), k).map(x => x.w).join(' ') + ' ';
    const hit = COMPARE.find(([re]) => re.test(before));
    if (!hit) continue;
    const cueWords = before.trim().split(' ');
    let start = k;
    for (let j = cueWords.length - 1; j >= 0 && start > 0; j--) { if (hit[0].test(cueWords.slice(j).join(' ') + ' ')) { start = k - (cueWords.length - j); break; } }
    const meaning = toks.slice(start, k).map(x => x.w).find(w => COMPARE_MEANS[w]);
    comparisons.push({ op: hit[1], num: t.w, cue: start, after: k + 1, meaning: meaning ? COMPARE_MEANS[meaning] : undefined });
    use(start, k + 1);
  }
  // years: "in 2023", "for 2024", "since 2022"
  const years: { y: number; op: 'between' | 'gte' | 'lt' | 'gt' }[] = [];
  for (const t of toks) {
    if (t.used || !/^(?:19|20)\d\d$/.test(t.w)) continue;
    const prev = word(t.i - 1);
    years.push({ y: +t.w, op: prev === 'since' || prev === 'from' ? 'gte' : prev === 'before' ? 'lt' : prev === 'after' ? 'gt' : 'between' });
    t.used = true;
  }

  // ── exclusions: "except West", "other than Basic", "did not leave", "leave out R&D" ──
  // A cue negates the values, flags and blank-words that follow it, up to a word that starts a new
  // part of the request ("by", "per", "only") or six words on. The cue words themselves are used up,
  // so "leave" in "leave out" is never read as the Attrition column.
  const negations: { start: number; end: number }[] = [];
  for (let k = 0; k < toks.length; k++) {
    if (toks[k].used) continue;
    const cue = NEG_CUES.find(c => c.every((w, j) => word(k + j) === w) && !(c.length === 1 && c[0] === 'but' && !/^(?:everything|all|anything|everyone)$/.test(word(k - 1))));
    if (!cue) continue;
    // "not more than 5", "not over 30": a comparison, read by the comparison rules
    if (cue[0] === 'not' && cue.length === 1 && /^(?:more|less|over|under|above|below|greater|fewer|higher|lower)$/.test(word(k + 1))) continue;
    const prevAll = /^(?:everything|all|anything|everyone)$/.test(word(k - 1)) && cue[0] === 'but';
    negations.push({ start: prevAll ? k - 1 : k, end: k + cue.length });
    use(prevAll ? k - 1 : k, k + cue.length);
    k += cue.length - 1;
  }
  const negated = (start: number): boolean => negations.some(n => n.end <= start && start - n.end <= 6 && !toks.slice(n.end, start).some(t => SCOPE_END.has(t.w)));
  // a table named outright: "online orders amount", "total amount in Store Orders", "from the billing table"
  let namedTable: TableEntry | undefined;
  if (schema.tables.length > 1) {
    for (let k = 0; k < toks.length && !namedTable; k++) {
      for (let len = Math.min(4, toks.length - k); len >= 1; len--) {
        const span = toks.slice(k, k + len);
        if (span.some(t => t.used)) continue;
        const said = span.map(t => t.s).join(' ');
        const t = schema.tables.find(x => tokenize(x.name).map(stem).join(' ') === said);
        if (!t) continue;
        // a one-word table name is also the thing counted ("how many orders"): only taken with "in", "from" or "table"
        const marked = /^(?:in|from|of)$/.test(word(k - 1)) || /^(?:table|sheet|data)$/.test(word(k + len)) || len > 1;
        if (!marked) continue;
        namedTable = t;
        use(k, k + len);
        if (/^(?:table|sheet|data)$/.test(word(k + len))) toks[k + len].used = true;
        break;
      }
    }
  }
  // "blank", "missing", "empty": a condition on the column said next to it
  // "with no CSAT", "has no close date": the column is blank
  for (const t of toks) if (!t.used && t.w === 'no' && /^(?:with|has|have|having|had|where|that|got)$/.test(word(t.i - 1)) && word(t.i + 1) !== 'of') t.blankCue = true;
  const blankWords = toks.filter(t => !t.used && (BLANK_WORDS.has(t.w) || t.blankCue));
  blankWords.forEach(t => { t.used = true; });

  // "rows", "records", "entries": the rows themselves
  const rowWords = toks.filter(t => !t.used && ROW_WORDS.has(t.w) && !(t.w === 'line' && chart.asked));
  rowWords.forEach(t => { t.used = true; });

  // ── tagging: the longest run of words naming a column, a measure or a value ──
  const tags: (Tag | VTag)[] = [];
  const skippable = (w: string) => STOP.has(w) || STRUCTURE.has(w) || /^\d+$/.test(w);
  for (let k = 0; k < toks.length; k++) {
    if (toks[k].used) continue;
    for (let len = Math.min(5, toks.length - k); len >= 1; len--) {
      const span = toks.slice(k, k + len);
      if (span.some(t => t.used)) continue;
      if (len > 1 && (skippable(span[0].w) && !isValueStart(span[0].w)) ) continue;
      if (len > 1 && STOP.has(span[len - 1].w) && !/^(?:id|no|name)$/.test(span[len - 1].w)) continue;
      const ws = span.map(t => t.w);
      const said = ws.join(' ');
      const values = schema.linkValue(ws);
      const content = ws.filter(w => !skippable(w) || /^(?:id|no|name|code|count|number)$/.test(w));
      // a column called exactly what was said ("Amount", "Value") is that column, even when the word is a common one
      const exact = schema.fields.filter(f => f.name.toLowerCase().replace(/[_\s]+/g, ' ') === said);
      if (!content.length && !values.length && !exact.length) continue;
      // several words must all belong to one name ("sales by month" is not a column); one word must say something
      const fields: Candidate[] = exact.length ? exact.map(f => ({ field: f, score: 1, form: said })) : content.length ? schema.link((len > 1 ? ws.filter(w => !STOP.has(w)) : content).map(stem), { min: len > 1 ? 0.78 : 0.7 }) : [];
      // a run of several words must be named in full: each word has to count
      const fieldOk = fields.length && (len === 1 || fields[0].score >= 0.85);
      const valueOk = values.length && values[0].score >= (len > 1 ? 0.97 : 0.8);
      if (!fieldOk && !valueOk) continue;
      const grain = len === 1 && GRAIN_WORDS.some(([re]) => re.test(ws[0]));
      // a word that is both a value and a time word ("Monthly" billing, "monthly sales") is the time word
      // unless the value's own column is named next to it
      if (valueOk && grain && !nextToColumn(toks, k, len, values[0].field)) continue;
      if (valueOk && (!fieldOk || values[0].score > fields[0].score || (values[0].score >= 0.97 && fields[0].score < 0.97))) {
        const v = values[0];
        tags.push({ kind: 'value', start: k, end: k + len, said, field: v.field, value: v.value, others: values.slice(1).filter(x => x.score >= v.score - 0.01 && x.field !== v.field).map(x => ({ field: x.field, value: x.value })) });
      } else if (fieldOk) {
        if (grain && fields[0].score < 0.95) continue;
        tags.push({ kind: 'field', start: k, end: k + len, said, cands: fields });
      }
      use(k, k + len);
      break;
    }
  }

  // time grain words left over ("monthly", "by year", "over time")
  let grain: DateLevel | undefined;
  for (const t of toks) {
    if (t.used) continue;
    const g = GRAIN_WORDS.find(([re]) => re.test(t.w));
    if (g) { grain ??= g[1]; t.used = true; }
  }
  if (!grain && OVER_TIME.test(lower)) grain = 'month';

  // ── what each tag is for ──
  const isGroupMarker = (k: number): boolean => {
    const w = word(k);
    if (GROUP_BEFORE.test(w)) return true;
    for (let n = 1; n <= 4; n++) if (GROUP_PHRASE.test(toks.slice(Math.max(0, k - n + 1), k + 1).map(t => t.w).join(' '))) return true;
    return false;
  };
  /** Is the tag at [start, end) said as a group: after "by"/"per"/"for each", before "wise", or after "which"? */
  const groupSaid = (start: number, end: number): 'marker' | 'wise' | 'which' | null => {
    if (word(end) === 'wise') { toks[end].used = true; return 'wise'; }
    let k = start - 1;
    // "which region", "what the plan": the thing asked about
    let w = k;
    while (w >= 0 && word(w) === 'the') w--;
    if (w >= 0 && LEAD_INS.has(word(w))) return 'which';
    // "by region and category": back across other groups joined by "and" or a comma
    while (k >= 0 && (JOINERS.has(word(k)) || tags.some(t => t.start <= k && t.end > k && t.kind === 'field' && !t.cands[0].field.isNumber))) {
      if (isGroupMarker(k)) return 'marker';
      k--;
    }
    if (k >= 0 && isGroupMarker(k)) return 'marker';
    return null;
  };

  // "Enterprise customers": a noun right after a value names the things filtered, so when it could be
  // several columns it is not read as any of them
  for (let k = tags.length - 1; k >= 0; k--) {
    const t = tags[k];
    if (t.kind !== 'field' || !tags.some(v => v.kind === 'value' && v.end === t.start)) continue;
    const c = t.cands;
    if (c.some(x => x !== c[0] && x.score >= c[0].score - 0.04 && x.field.table === c[0].field.table)) tags.splice(k, 1);
  }
  // a verb that only hints at a measure ("sold", "earns") gives way to a measure named outright
  const named = (t: Tag | VTag) => t.kind === 'value' || !VERB_HINTS.has(t.said);
  const otherNumbers = tags.filter(t => t.kind === 'field' && named(t) && t.cands[0].field.isNumber).length;
  const counted = tags.some(t => t.kind === 'field' && named(t) && !t.cands[0].field.isNumber && (t.cands[0].field.isId || (t.cands[0].field.entity && isPlural(t.said))));
  for (let k = tags.length - 1; k >= 0; k--) {
    const t = tags[k];
    if (t.kind === 'field' && !named(t) && (otherNumbers || (counted && countAsked))) { for (let j = t.start; j < t.end; j++) toks[j].used = true; tags.splice(k, 1); }
  }
  // the same column in several tables ("Amount" in Online Orders and Store Orders): the table named,
  // else the one every other word points to, else asked
  const soleTables = new Set(tags.flatMap(t => {
    if (t.kind === 'value') return t.others.length ? [] : [t.field.table];
    const top = t.cands.filter(x => x.score >= t.cands[0].score - 0.04);
    return new Set(top.map(x => x.field.table)).size === 1 ? [top[0].field.table] : [];
  }));
  for (const t of tags) {
    if (t.kind !== 'field') continue;
    const top = t.cands.filter(x => x.score >= t.cands[0].score - 0.04);
    const homes = [...new Set(top.map(x => x.field.table))];
    if (homes.length < 2) continue;
    const pick = namedTable && homes.includes(namedTable.name) ? namedTable.name : homes.filter(h => soleTables.has(h)).length === 1 ? homes.find(h => soleTables.has(h)) : undefined;
    if (pick) { t.cands = [...t.cands.filter(x => x.field.table === pick), ...t.cands.filter(x => x.field.table !== pick)]; continue; }
    if (top.every(x => x.field.name.toLowerCase() === top[0].field.name.toLowerCase()) || top.every(x => x.field.isId)) {
      return { clarify: { question: `${top[0].field.name} is in ${list(homes, 'and')}. Which table should I use?`, choices: homes.slice(0, 4).map(h => ({ label: h, ask: `${text} in ${h}` })) } };
    }
  }
  // a tie between two columns is asked, never guessed
  for (const t of tags) {
    if (t.kind !== 'field') continue;
    const c = t.cands;
    // ties across tables were settled (or asked) above
    const near = c.filter(x => x.score >= c[0].score - 0.04 && x.field !== c[0].field && x.field.table === c[0].field.table);
    if (!near.length) continue;
    const tied = [c[0], ...near];
    // the column whose value is also said ("annual billing": Billing Cycle = Annual)
    const withValue = tied.filter(x => tags.some(v => v.kind === 'value' && v.field === x.field));
    if (withValue.length === 1) { t.cands = [withValue[0], ...c.filter(x => x !== withValue[0])]; continue; }
    // the same thing named twice (an ID and a name of employees): the identifier, as rows are counted by it
    if (tied.every(x => !x.field.isNumber && !x.field.isDate && x.field.table === c[0].field.table) && tied.filter(x => x.field.isId).length === 1) { const id = tied.find(x => x.field.isId)!; t.cands = [id, ...c.filter(x => x !== id)]; continue; }
    // under counting, an identifier beats a name of the same thing
    const preferId = countAsked && [c[0], ...near].filter(x => x.field.isId);
    if (preferId && preferId.length === 1) { t.cands = [preferId[0], ...c.filter(x => x !== preferId[0])]; continue; }
    // a measure that is the column's own total is the same thing
    if (c[0].field.kind === 'measure' && near.every(x => x.field.kind === 'column')) continue;
    const opts = [c[0], ...near].slice(0, 4);
    return { clarify: { question: `Which ${t.said} do you mean: ${list(opts.map(o => o.field.name))}?`, choices: opts.map(o => ({ label: o.field.name, ask: replaceSaid(text, t.said, o.field.name), learn: { term: { phrase: t.said, means: o.field.name, source: 'correction' as const }, note: `"${t.said}" means ${o.field.name}` } })) } };
  }
  for (let k = tags.length - 1; k >= 0; k--) { const t = tags[k]; if (t.kind === 'field' && !t.cands.length) tags.splice(k, 1); }
  for (const t of tags) {
    if (t.kind !== 'value' || !t.others.length) continue;
    const opts = [{ field: t.field, value: t.value }, ...t.others].slice(0, 4);
    return { clarify: { question: `"${t.value.label}" is in more than one column: ${list(opts.map(o => o.field.name))}. Which one do you mean?`, choices: opts.map(o => ({ label: `${o.field.name} = ${o.value.label}`, ask: replaceSaid(text, t.said, `${o.field.name} ${o.value.label}`) })) } };
  }

  // ── table: the one the tags agree on ──
  const fieldTags = tags.filter((t): t is Tag => t.kind === 'field' && t.cands.length > 0);
  const valueTags = tags.filter((t): t is VTag => t.kind === 'value');
  const tableVotes = new Map<string, number>();
  for (const t of fieldTags) tableVotes.set(t.cands[0].field.table, (tableVotes.get(t.cands[0].field.table) ?? 0) + (t.cands[0].field.isNumber ? 2 : 1));
  for (const t of valueTags) tableVotes.set(t.field.table, (tableVotes.get(t.field.table) ?? 0) + 1);
  // the thing being counted can also be the table itself ("how many orders", "visits per city")
  const subjectHits: { table: TableEntry; at: number }[] = [];
  for (const t of toks) {
    if (t.used) continue;
    const all = schema.tables.filter(x => x.subject.includes(t.s));
    // "how many orders" with Online Orders and Store Orders open: which orders is asked
    if (all.length > 1 && !(namedTable && all.includes(namedTable)) && !all.some(x => soleTables.has(x.name))) return { clarify: { question: `"${t.w}" could be ${list(all.map(x => x.name), 'or')}. Which table should I use?`, choices: all.slice(0, 4).map(x => ({ label: x.name, ask: `${text} in ${x.name}` })) } };
    const tb = all.length > 1 ? (namedTable && all.includes(namedTable) ? namedTable : all.find(x => soleTables.has(x.name))) : all[0];
    if (tb) { subjectHits.push({ table: tb, at: t.i }); tableVotes.set(tb.name, (tableVotes.get(tb.name) ?? 0) + 1); t.used = true; }
  }
  if (namedTable) tableVotes.set(namedTable.name, (tableVotes.get(namedTable.name) ?? 0) + 100);
  if (bm) tableVotes.set(bm.table, (tableVotes.get(bm.table) ?? 0) + 50);
  const ranked = [...tableVotes.entries()].sort((a, b) => b[1] - a[1]);
  // two tables with the same claim on the request: asked, never the first or the largest picked
  if (ranked.length > 1 && ranked[0][1] === ranked[1][1]) {
    const tied = ranked.filter(r => r[1] === ranked[0][1]).map(r => r[0]);
    return { clarify: { question: `This could be answered from ${list(tied, 'or')}. Which table should I use?`, choices: tied.slice(0, 4).map(n => ({ label: n, ask: `${text} in ${n}` })) } };
  }
  const table = schema.tables.find(x => x.name === ranked[0]?.[0]) ?? (namedTable ?? (schema.tables.length === 1 ? schema.tables[0] : undefined));

  const unknown = toks.filter(t => !t.used && !STOP.has(t.w) && !STRUCTURE.has(t.w) && !/^\d+(?:\.\d+)?$/.test(t.w) && !/^(?:than|wise|least|less|more|did|we|sold|sell|work|works|went|via|with|without|go|goes|have|got|bring|brings|earn|earns|are|is)$/.test(t.w));
  if (!table) {
    return { clarify: { question: schema.tables.length ? `I could not match "${unknown.map(t => t.w).join(' ') || text}" to a table or column. Which of these do you mean?` : 'There is no table to answer from yet. Load or make a table first.', choices: suggestions(schema, text) } };
  }
  if (!fieldTags.length && !valueTags.length && !countAsked && !subjectHits.length && !rowWords.length && !superlative && !defined) {
    return { clarify: { question: `I could not match "${unknown.map(t => t.w).join(' ') || text}" to anything in ${table.name}. Which column do you mean?`, choices: suggestions(schema, text, table.name) } };
  }

  const spec: QuerySpec = { table: table.name, metrics: [], groupBy: [], filters: [], assumptions, chart: chart.chart };
  const groups: Field[] = [];
  const metricFields: Field[] = [];
  const countFields: Field[] = [];
  let dateField: Field | undefined;

  for (const t of fieldTags) {
    const f = t.cands[0].field;
    if (f.table !== table.name) { assumptions.push(`${f.name} is in ${f.table}, not ${table.name}, so it was left out.`); continue; }
    const how = groupSaid(t.start, t.end);
    // a value said with its column ("enterprise plan") is a filter; the column word belongs to it
    if (valueTags.some(v => v.field === f && (v.end === t.start || v.start === t.end))) continue;
    // "all segments other than Mid-Market": the column is named for its excluded value, not to split by
    if (how !== 'marker' && how !== 'wise' && valueTags.some(v => v.field === f && negated(v.start))) continue;
    // "exclude blank CSAT", "accounts with missing CSAT": a condition on the column, not a number to add up
    const blankWord = blankWords.find(b => (b.i < t.start && t.start - b.i <= 2) || (!b.blankCue && b.i >= t.end && b.i - t.end <= 1));
    if (blankWord) {
      // "no Discount" on a number with zeros and blanks could be either: asked
      if (blankWord.blankCue && f.isNumber && f.hasZero && f.hasBlanks) return { clarify: { question: `Does "no ${t.said}" mean ${f.name} is blank, or ${f.name} is 0?`, choices: [{ label: `${f.name} is blank`, ask: replaceSaid(text, `no ${t.said}`, `blank ${t.said}`) }, { label: `${f.name} is 0`, ask: replaceSaid(text, `no ${t.said}`, `${t.said} = 0`) }] } };
      if (blankWord.blankCue && f.isNumber && f.hasZero && !f.hasBlanks) { spec.filters.push({ column: f.name, op: 'eq', value: '0' }); assumptions.push(`"No ${f.name}" is read as ${f.name} = 0 (the column has no blanks).`); continue; }
      const off = negated(Math.min(blankWord.i, t.start)) || /^(?:non|not)$/.test(word(blankWord.i - 1));
      spec.filters.push({ column: f.name, op: off ? 'notBlank' : 'blank' });
      assumptions.push(off ? `Rows with no ${f.name} are left out.` : `Only rows with no ${f.name} are kept.`);
      continue;
    }
    if (f.isFlag && !how) { spec.filters.push({ column: f.name, op: negated(t.start) ? 'neq' : 'eq', value: f.flagYes }); continue; }
    if (f.isDate) {
      // two different dates to read time from ("by signup quarter vs invoice quarter"): asked, not the last one said
      if (dateField && dateField !== f) return { clarify: { question: `This names two dates, ${dateField.name} and ${f.name}. Which one should time be read from? To compare them, ask for each in turn.`, choices: [dateField, f].map(d => ({ label: d.name, ask: replaceSaid(replaceSaid(text, t.said, d.name), fieldTags.find(x => x.cands[0].field === dateField)?.said ?? dateField!.name, d.name) })) } };
      dateField = f; continue;
    }
    if (f.isNumber && how !== 'wise') { metricFields.push(f); continue; }
    if (how) { groups.push(f); continue; }
    if (f.isId || (f.entity && f.entity.length && !f.isNumber && (countAsked || isPlural(t.said)))) { countFields.push(f); continue; }
    if (!f.isNumber) { (sort && !groups.length ? groups : countAsked ? countFields : groups).push(f); continue; }
    metricFields.push(f);
  }
  // values: filters, several values of one column kept together
  for (const v of valueTags) {
    if (v.field.table !== table.name) continue;
    // excluded values: one "is not" condition each, all of them applying together
    if (negated(v.start)) { spec.filters.push({ column: v.field.name, op: 'neq', value: v.value.label }); continue; }
    const have = spec.filters.find(f => f.column === v.field.name && f.op === 'in');
    if (have) have.values!.push(v.value.label); else spec.filters.push({ column: v.field.name, op: 'in', values: [v.value.label] });
  }
  // number filters, on the column next to the comparison
  for (const c of comparisons) {
    const prev = fieldTags.filter(t => t.end <= c.cue && t.end >= c.cue - 2 && t.cands[0].field.isNumber).pop();
    const next = fieldTags.find(t => t.start === c.after || t.start === c.after + 1);
    let f = prev?.cands[0].field ?? (next && next.cands[0].field.isNumber ? next.cands[0].field : undefined);
    if (!f && c.meaning) f = conceptField(table, c.meaning);
    if (!f) {
      // "over 30 minutes": the unit names the column
      const unit = toks[c.after];
      if (unit) f = schema.link([unit.s], { want: 'number', table: table.name, min: 0.6 })[0]?.field;
      if (f && unit) unit.used = true;
    }
    if (!f) return { clarify: { question: `Which column should be ${c.op === 'gt' || c.op === 'gte' ? 'above' : 'below'} ${c.num}?`, choices: table.fields.filter(x => x.isNumber).slice(0, 4).map(x => ({ label: x.name, ask: `${text} (${x.name})` })) } };
    if (prev || next) for (let i = metricFields.indexOf(f); i >= 0; i = metricFields.indexOf(f)) metricFields.splice(i, 1);
    spec.filters.push({ column: f.name, op: c.op, value: c.num });
  }
  // years and periods, on the date the question is about
  const chosen = periodDate(table, schema, toks, dateField);
  const dateOf = () => chosen.field;
  let dateNoted = false;
  const noteDate = () => { if (!dateNoted && chosen.note) assumptions.push(chosen.note); dateNoted = true; };
  for (const y of years) {
    const d = dateOf();
    if (!d) return { clarify: { question: `${table.name} has no date column to read ${y.y} from.`, choices: [] } };
    if (y.op === 'between') spec.filters.push({ column: d.name, op: 'between', value: String(SERIAL(y.y, 1, 1)), value2: String(SERIAL(y.y, 12, 31) + 0.99999) });
    else spec.filters.push({ column: d.name, op: y.op === 'gte' ? 'gte' : y.op, value: String(y.op === 'gt' ? SERIAL(y.y, 12, 31) + 0.99999 : SERIAL(y.y, 1, 1)) });
    noteDate();
  }
  for (const p of periods) {
    const d = dateOf();
    if (!d) return { clarify: { question: `${table.name} has no date column to read "${p.said.trim()}" from.`, choices: [] } };
    const placed = placePeriod(p, { name: d.name, latest: d.latest, earliest: d.earliest, monthly: d.monthly }, schema.fiscalStart);
    if ('problem' in placed) return { clarify: { question: placed.problem, choices: [] } };
    spec.filters.push(placed.op === 'between' ? { column: d.name, op: 'between', value: String(placed.from), value2: String(placed.to) } : { column: d.name, op: placed.op, value: String(placed.from) });
    if (placed.note) assumptions.push(placed.note);
    noteDate();
  }

  // "who earns the most": the people (or things) the table is about are ranked
  if (toks.some(t => t.w === 'who') && !groups.length && (sort || topN)) {
    const person = table.fields.find(f => !f.isNumber && !f.isDate && !f.isId && f.role === 'entity') ?? table.fields.find(f => !f.isNumber && !f.isDate && /\bname\b/i.test(f.name)) ?? table.idField;
    if (person) groups.push(person);
  }
  // ── groups ──
  // "top 3 products by sales", "best customer": the things ranked are the groups
  if ((sort || topN) && !groups.length) { const own = (f: Field) => !!f.entity?.length && f.entity.every(e => table.subject.includes(e));
    const ent = countFields.find(f => !f.isId && !own(f)) ?? (metricFields.length ? countFields.find(f => !own(f)) : undefined); if (ent && (metricFields.length || !countAsked)) { groups.push(ent); countFields.splice(countFields.indexOf(ent), 1); } }
  for (const g of groups) if (!spec.groupBy.some(x => x.column === g.name)) spec.groupBy.push({ column: g.name });
  if (grain || (dateField && groupSaid(fieldTags.find(t => t.cands[0].field === dateField)?.start ?? -1, fieldTags.find(t => t.cands[0].field === dateField)?.end ?? -1))) {
    const d = dateOf();
    if (!d) return { clarify: { question: `${table.name} has no date column to show over time.`, choices: [] } };
    noteDate();
    spec.groupBy.push({ column: d.name, level: grain ?? 'month' });
  }

  // ── what is measured ──
  const meaning = superlative ? SUPERLATIVE_MEANS[superlative] : undefined;
  // "best" and "worst" need to know which way is good: from the definitions, the request, or asked
  const judged = superlative && JUDGING.test(superlative);
  const judge = (f: Field): Clarification | null => {
    const d = goodDirection(f, schema, inlineDirection);
    if (d.ask) return d.ask(text);
    const best = HIGH.test(superlative!);
    sort = best === (d.way === 'higher') ? 'desc' : 'asc';
    if (d.note) assumptions.push(d.note);
    return null;
  };
  if (judged && metricFields[0]) { const c = judge(metricFields[0]); if (c) return { clarify: c }; }
  // a metric with a formula of its own is what is measured; numbers named inside it are not measured again
  if (defined) { metricFields.length = 0; spec.metrics.push({ measure: defined.name }); spec.define = [defined]; }
  // an unknown word where the number should be ("total bookings"): asked, never replaced by a count
  if (!defined && !metricFields.length && !countFields.length && !countAsked && !rowWords.length && !meaning && (agg === 'sum' || agg === 'avg' || agg === 'median' || /\bhow\s+much\b/.test(lower))) {
    const slot = unknown.filter(t => t.w.length > 2 && !SLOT_SAFE.test(t.w));
    if (slot.length) {
      const nums = table.fields.filter(f => f.isNumber).slice(0, 4);
      const word = slot.map(t => t.w).join(' ');
      return { clarify: { question: `I do not know what "${word}" means in ${table.name}, so I have not guessed. Which number is it?`, choices: nums.map(f => ({ label: f.name, ask: replaceSaid(text, word, f.name), learn: { term: { phrase: word, means: f.name, source: 'correction' as const }, note: `"${word}" means ${f.name}` } })) } };
    }
  }
  for (const f of metricFields) {
    if (spec.metrics.some(m => (m.field ?? m.measure) === f.name)) continue;
    let a: Agg | undefined = agg;
    if (!a && superlative && !spec.groupBy.length && !topN && f.kind === 'column') a = sort === 'asc' ? 'min' : 'max';
    if (!a && countAsked && f.kind === 'column' && (f.integers || f.numberKind === 'quantity')) a = 'sum';
    // the column's business definition: how it may be summarised, its unit and what its blanks mean
    const cd = f.kind === 'column' ? schema.columnDef(table.name, f.name) : undefined;
    if (cd?.aggregation === 'none') return { clarify: { question: `${f.name} is defined as a value that is never added up or averaged${cd.description ? ` (${cd.description})` : ''}. List it row by row, or change its definition in Business definitions.`, choices: [] } };
    if (!a && (cd?.aggregation === 'avg' || cd?.aggregation === 'sum')) a = cd.aggregation;
    if (f.kind === 'column' && (a ?? f.defaultAgg) === 'sum') {
      const level = levelOf(f, table, schema);
      if (level && !onePeriod(spec, level.date, level.monthly)) return { clarify: levelQuestion(f, level, text, table) };
    }
    for (const n of definitionNotes(f, cd)) assumptions.push(n);
    spec.metrics.push(f.kind === 'measure' ? { measure: f.name } : { field: f.name, agg: a ?? f.defaultAgg });
  }
  if (!spec.metrics.length) {
    const counted = countFields[0] ?? (!rowWords.length && (subjectHits.length || meaning?.count || countAsked) ? table.idField : undefined);
    if (counted) spec.metrics.push({ field: counted.name, agg: counted.isNumber ? 'sum' : 'countDistinct' });
    else if (countAsked || rowWords.length || meaning?.count) spec.metrics.push({ rows: true, agg: 'count' });
    else if (meaning?.concept && conceptField(table, meaning.concept)) {
      const f = conceptField(table, meaning.concept)!;
      spec.metrics.push({ field: f.name, agg: spec.groupBy.length ? f.defaultAgg : sort === 'asc' ? 'min' : 'max' });
    } else if (spec.groupBy.length || spec.filters.length) {
      const main = table.mainAmount;
      if (main && sort) {
        if (judged) { const c = judge(main); if (c) return { clarify: c }; }
        spec.metrics.push({ field: main.name, agg: main.defaultAgg }); assumptions.push(`Ranked by ${main.name}, the main amount in ${table.name}.`);
      }
      else if (table.idField) spec.metrics.push({ field: table.idField.name, agg: 'countDistinct' });
      else spec.metrics.push({ rows: true, agg: 'count' });
    } else {
      return { clarify: { question: `What should I calculate from ${table.name}? Name a number such as ${list(table.fields.filter(f => f.isNumber).slice(0, 3).map(f => f.name), 'or')}.`, choices: table.fields.filter(f => f.isNumber).slice(0, 4).map(f => ({ label: f.name, ask: `${text} ${f.name}` })) } };
    }
  } else if (countFields.length && !spec.groupBy.length && countAsked) {
    // "how many orders with sales over 100": the orders are counted, the number filters
    spec.metrics.unshift({ field: countFields[0].name, agg: 'countDistinct' });
  }
  // a superlative with a group ranks the groups; one with no group reads as the largest or smallest value
  if (sort && spec.groupBy.length) { spec.sort = sort; spec.topN = topN ?? (isPlural(groupWord(fieldTags, groups[0])) ? undefined : 1); }
  else if (topN) { spec.topN = topN; spec.sort = sort; }
  if (spec.topN && !spec.groupBy.length) {
    // "top 5 by revenue" with nothing to rank: rank the things the table is about
    const ent = table.fields.find(f => !f.isNumber && !f.isDate && f.entity && !f.isId) ?? table.idField;
    if (ent) spec.groupBy.push({ column: ent.name });
  }
  // a trend is shown as a line over time
  if (!chart.asked && /\btrends?\b|\bover\s+time\b/.test(lower) && spec.groupBy.some(g => g.level)) spec.chart = 'line';
  if (chart.asked && !spec.chart) spec.chart = spec.groupBy.some(g => g.level) ? 'line' : spec.topN || (spec.sort && spec.groupBy.length) ? 'bar' : spec.groupBy.length ? 'column' : 'card';
  // "reopen rate", "attrition ratio": a rate is not a count. The share of rows with a yes/no flag is
  // offered (and worked out once chosen); any other rate is asked, never replaced by a count
  const rateWord = toks.find(t => !t.used && /^(?:rate|rates|ratio|ratios|percentage|proportion)$/.test(t.w));
  if (rateWord && !spec.define && !spec.metrics.some(m => m.measure)) {
    const flagFilter = spec.filters.find(f => f.op === 'eq' && table.fields.find(x => x.name === f.column)?.isFlag);
    const counting = spec.metrics.length === 1 && (spec.metrics[0].rows || spec.metrics[0].agg === 'countDistinct');
    if (flagFilter && counting) {
      const m = spec.metrics[0];
      const things = m.rows ? 'rows' : `different ${m.field}`;
      if (!shareMode) return { clarify: { question: `By "${rateWord.w}" do you mean the share of ${things} where ${flagFilter.column} is ${flagFilter.value}? I have not assumed it.`, choices: [{ label: `Share of ${things} where ${flagFilter.column} is ${flagFilter.value}`, ask: `${text} (share)` }] } };
      const t = `'${table.name.replace(/'/g, "''")}'`;
      const count = m.rows ? `COUNTROWS(${t})` : `DISTINCTCOUNT(${t}[${m.field}])`;
      const name = `${flagFilter.column} rate`;
      const def: DefinedMetric = { name, dax: `DIVIDE(CALCULATE(${count}, ${t}[${flagFilter.column}] = "${flagFilter.value}"), ${count})`, description: `${things} where ${flagFilter.column} is ${flagFilter.value}, divided by all ${things}` };
      spec.filters = spec.filters.filter(f => f !== flagFilter);
      spec.metrics = [{ measure: name }];
      spec.define = [def];
      assumptions.push(`${name} = ${things} where ${flagFilter.column} is ${flagFilter.value} ÷ all ${things} in the rows used.`);
    } else return { clarify: { question: `I am not sure which rate "${text.trim()}" means here: a rate needs a numerator and a denominator that I cannot read from these columns. Define it in Business definitions, or ask for the counts it is made of.`, choices: [] } };
  }
  if (unknown.length && unknown.some(t => t.w.length > 3)) assumptions.push(`I did not use: ${unknown.map(t => t.w).join(', ')}.`);
  return { spec };
}

/** Superlatives that judge ("best", "worst") rather than measure ("highest", "most"). */
const JUDGING = /^(?:best|worst|better|worse|strongest|weakest|poorest)$/;
/** Amounts where more is plainly good, and ones where less is. Anything else is asked. */
const MORE_IS_GOOD = /revenue|sales|profit|income|earning|margin|gmv|turnover|booking|billed|billing|\bwon\b|\bwins?\b|retention|retained|conversion|converted|\bnps\b/i;
const LESS_IS_GOOD = /cost|expense|spend|\bloss|churn|attrition|defect|error|complaint|refund|return|delay|late|overdue|\bwait|downtime|incident|bug|fail|absence|absent|debt|arrears/i;

/** Which way is good for a column: the definition, then the request, then names nobody would read otherwise. */
function goodDirection(f: Field, schema: Schema, inline: 'higher' | 'lower' | undefined): { way?: 'higher' | 'lower'; note?: string; ask?: (text: string) => Clarification } {
  const def = f.kind === 'column' ? schema.columnDef(f.table, f.name)?.direction : undefined;
  if (def === 'neither') return { ask: () => ({ question: `${f.name} is defined as neither better high nor better low, so I will not call a value best or worst. Ask for the highest or lowest instead.`, choices: [] }) };
  if (def) return { way: def };
  if (inline) return { way: inline, note: `${inline === 'higher' ? 'Higher' : 'Lower'} ${f.name} is read as better, as the request says.` };
  if (LESS_IS_GOOD.test(f.name)) return { way: 'lower', note: `Lower ${f.name} is read as better.` };
  if (MORE_IS_GOOD.test(f.name) || f.numberKind === 'money') return { way: 'higher', note: f.kind === 'measure' || MORE_IS_GOOD.test(f.name) ? undefined : `Higher ${f.name} is read as better.` };
  return {
    ask: text => ({
      question: `Is a higher ${f.name} better or worse? I will not assume it.`,
      choices: [
        { label: `Higher ${f.name} is better`, ask: `${text} (higher is better)`, learn: { column: { table: f.table, column: f.name, patch: { direction: 'higher' } }, note: `higher ${f.name} is better` } },
        { label: `Lower ${f.name} is better`, ask: `${text} (lower is better)`, learn: { column: { table: f.table, column: f.name, patch: { direction: 'lower' } }, note: `lower ${f.name} is better` } },
      ],
    }),
  };
}

/** A level (MRR, a balance, headcount): one value per thing per date, so adding it across dates double counts. */
const LEVEL_NAME = /\b(?:mrr|arr|balance|balances|headcount|head\s+count|inventory|stock|on\s+hand|outstanding|backlog|subscribers|active\s+users|open\s+positions)\b/i;
function levelOf(f: Field, table: TableEntry, schema: Schema): { date: string; key?: string; monthly: boolean; defined: boolean } | null {
  const cd = schema.columnDef(table.name, f.name);
  if (cd?.aggregation && cd.aggregation !== 'last') return null;
  const snap = table.snapshot;
  if (cd?.aggregation === 'last') {
    const date = snap?.date ?? schema.tableDef(table.name)?.reportingDate ?? table.primaryDate?.name;
    if (!date) return null;
    return { date, key: snap?.key, monthly: !!table.fields.find(x => x.name === date)?.monthly, defined: true };
  }
  if (!snap || !LEVEL_NAME.test(f.name)) return null;
  return { date: snap.date, key: snap.key, monthly: !!table.fields.find(x => x.name === snap.date)?.monthly, defined: false };
}
/** Does the reading stay within one date of a level (one month for monthly data), or split by it? */
function onePeriod(spec: QuerySpec, date: string, monthly: boolean): boolean {
  if (spec.groupBy.some(g => g.column === date && (g.level === 'day' || (monthly && (g.level === 'month' || g.level === 'yearMonth'))))) return true;
  return spec.filters.some(x => {
    if (x.column !== date) return false;
    if (x.op === 'eq') return true;
    if (x.op !== 'between') return false;
    const a = Math.floor(Number(x.value)), b = Math.floor(Number(x.value2));
    if (!monthly) return a === b;
    const da = new Date(Date.UTC(1899, 11, 30) + a * 86400000), db = new Date(Date.UTC(1899, 11, 30) + b * 86400000);
    return da.getUTCFullYear() === db.getUTCFullYear() && da.getUTCMonth() === db.getUTCMonth();
  });
}
function levelQuestion(f: Field, level: { date: string; key?: string; monthly: boolean; defined: boolean }, text: string, table: TableEntry): Clarification {
  const per = level.monthly ? 'month' : 'date';
  const d = table.fields.find(x => x.name === level.date);
  const lastMonth = d?.latest !== undefined ? new Date(Date.UTC(1899, 11, 30) + Math.floor(d.latest) * 86400000) : undefined;
  const lastLabel = lastMonth ? `${lastMonth.toLocaleString('en-US', { month: 'long', timeZone: 'UTC' })} ${lastMonth.getUTCFullYear()}` : undefined;
  return {
    question: `${f.name} is a level${level.key ? ` (one value per ${level.key} per ${per})` : ''}${level.defined ? ', as its business definition says' : ''}: adding it across ${per}s counts it again for every ${per}. Show it by ${per}, or for one ${per}?`,
    choices: [
      { label: `${f.name} by ${per}`, ask: `${text} by ${level.monthly ? 'month' : 'day'}` },
      ...(lastLabel && level.monthly ? [{ label: `${f.name} in ${lastLabel}`, ask: `${text.replace(/\b(?:in|for|during)\s+(?:19|20)\d\d\b/i, '')} in ${lastLabel}` }] : []),
    ],
  };
}

/** What a column's definition adds to an answer: its currency, and what its blanks mean. */
function definitionNotes(f: Field, cd: ColumnDefinition | undefined): string[] {
  if (!cd) return [];
  const out: string[] = [];
  if (cd.currency) out.push(`${f.name} is in ${cd.currency.code}${cd.currency.convertedFrom ? `, converted from ${cd.currency.convertedFrom}${cd.currency.rateDate ? ` at the ${cd.currency.rateDate} rate` : ''}${cd.currency.rateSource ? ` (${cd.currency.rateSource})` : ''}` : ''}.`);
  else if (cd.unitLabel) out.push(`${f.name} is in ${cd.unitLabel}.`);
  const blank: Record<string, string> = { unknown: 'not known', unavailable: 'not available', notApplicable: 'does not apply', notYetOccurred: 'has not happened yet', zero: 'zero' };
  if (cd.blanks && cd.blanks !== 'zero') out.push(`A blank ${f.name} means it ${blank[cd.blanks]}; those rows are left out, not counted as zero.`);
  if (cd.blanks === 'zero') out.push(`A blank ${f.name} is defined as zero: totals are unchanged, but averages here leave blank rows out.`);
  return out;
}

/** Verbs that name the date of an event: "signed up in 2024" is on the signup date. */
const DATE_VERBS: [RegExp, RegExp][] = [
  [/^(?:sign|signed|signs|signing|signup|signups|joined|onboarded|registered|subscribed|started|activated)$/, /sign\s*-?up|signup|join|onboard|regist|subscri|start|activat/i],
  [/^(?:cancel|cancelled|canceled|cancels|cancellation|cancellations|churn|churned|churns|exited|resigned|terminated|ended|closed)$/, /cancel|churn|exit|leav|resign|terminat|\bend\b|clos/i],
  [/^(?:shipped|dispatched|delivered|sent)$/, /ship|dispatch|deliver|sent/i],
  [/^(?:hired|recruited)$/, /hire|join/i],
  [/^(?:ordered|purchased|bought|booked)$/, /order|purchas|book/i],
  [/^(?:invoiced|billed)$/, /invoice|bill/i],
  [/^(?:paid)$/, /pay|paid/i],
  [/^(?:born)$/, /birth|dob/i],
];
/** Dates that describe a thing's life (when it started or ended), not when a row was recorded. */
const LIFECYCLE = /sign\s*-?up|signup|\bstart|join|hire|onboard|birth|\bdob\b|cancel|churn|exit|leav|resign|terminat|\bend\b|\bclos|expir|\bdue\b|renewal|\btrial/i;

/**
 * The date periods are read from: the one named, the one an event verb names ("signed up in 2024"),
 * the reporting date in the table's definition, the only date recorded on each row (signup and
 * cancel dates describe an account's life, not when a row happened), or else the table's main date.
 */
function periodDate(table: TableEntry, schema: Schema, toks: Tok[], said: Field | undefined): { field?: Field; note?: string } {
  if (said) return { field: said };
  const dates = table.fields.filter(f => f.isDate && f.kind === 'column');
  for (const t of toks) {
    const verb = DATE_VERBS.find(([re]) => re.test(t.w));
    if (!verb) continue;
    const hits = dates.filter(f => verb[1].test(f.name));
    if (hits.length === 1) { t.used = true; return { field: hits[0], note: dates.length > 1 ? `"${t.w}" is read on ${hits[0].name}.` : undefined }; }
  }
  const def = schema.tableDef(table.name)?.reportingDate;
  const defined = def ? dates.find(f => f.name.toLowerCase() === def.toLowerCase()) : undefined;
  if (defined) return { field: defined, note: dates.length > 1 ? `Periods are read from ${defined.name}, the reporting date in the business definitions.` : undefined };
  if (dates.length <= 1) return { field: dates[0] ?? table.primaryDate };
  const recorded = dates.filter(f => !LIFECYCLE.test(f.name));
  if (recorded.length === 1) return { field: recorded[0], note: `Periods are read from ${recorded[0].name}; ${list(dates.filter(f => f !== recorded[0]).map(f => f.name), 'and')} ${dates.length > 2 ? 'describe' : 'describes'} when something started or ended, not when the row happened.` };
  const main = table.primaryDate && !LIFECYCLE.test(table.primaryDate.name) ? table.primaryDate : recorded[0] ?? table.primaryDate;
  return { field: main, note: main ? `Time is read from ${main.name}.` : undefined };
}

function isValueStart(w: string): boolean { return !STOP.has(w) || /^(?:same|first|last|home|new|high|low)$/.test(w); }

function nextToColumn(toks: Tok[], k: number, len: number, f: Field): boolean {
  const near = [toks[k - 1]?.s, toks[k + len]?.s].filter(Boolean) as string[];
  return f.forms.some(fm => fm.words.some(w => near.includes(w)));
}

function conceptField(t: TableEntry, concept: string): Field | undefined {
  const cw = CONCEPT_WORDS[concept];
  if (!cw) return t.fields.find(f => f.isNumber && f.concepts.includes(concept));
  const hits = t.fields.filter(f => f.isNumber && cw.names.test(f.name));
  return hits.length === 1 ? hits[0] : hits.find(f => f.concepts.includes(concept)) ?? hits[0];
}

const isPlural = (w: string | undefined) => !!w && /s$/i.test(w.trim()) && !/ss$/i.test(w.trim());
function groupWord(tags: Tag[], f: Field | undefined): string | undefined { return f ? tags.find(t => t.cands[0].field === f)?.said : undefined; }

export function list(xs: string[], last = 'or'): string { return xs.length <= 1 ? xs.join('') : `${xs.slice(0, -1).join(', ')} ${last} ${xs[xs.length - 1]}`; }

function replaceSaid(text: string, said: string, by: string): string {
  const re = new RegExp(said.split(' ').map(w => w.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')).join('[\\s_-]+'), 'i');
  return re.test(text) ? text.replace(re, by) : `${text} (${by})`;
}

/** The columns closest to what was said, as choices. */
function suggestions(schema: Schema, text: string, table?: string): Choice[] {
  const ws = tokenize(text).filter(w => !STOP.has(w) && !STRUCTURE.has(w));
  const scored = new Map<string, number>();
  for (const w of ws) for (const c of schema.link([stem(w)], { table, min: 0.4 })) scored.set(c.field.name, Math.max(scored.get(c.field.name) ?? 0, c.score));
  const picks = [...scored.entries()].sort((a, b) => b[1] - a[1]).slice(0, 4).map(([n]) => n);
  return picks.map(n => ({ label: n, ask: `total ${n}` }));
}
