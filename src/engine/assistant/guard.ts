// Checks around Ask's answers, worked out from the data itself rather than from a list of words:
// questions that are not about the data at all, a sum of identifiers or percentages, a period
// change on a Year column, "above average" lists, shares of rows, "with no …" counts, two numbers
// side by side; and, after an answer, what it leaves out (rows with no number, exact copies, shares
// of a total that crosses zero, "last month" counted from the data's last date).

import type { Model, Dataset } from '../model';
import type { FieldRef, Value } from '../types';
import type { Reply } from './types';
import type { Plan } from './read';
import { tokenize, stem, STOP, STRUCTURE, CONCEPT_WORDS, VALUE_SYNONYMS, ROW_WORDS, CHART_WORD, CHART_TYPES } from '../interpret/lexicon';
import { lookupLemma, lookupSynonyms } from '../dictionary';
import { isIdName, isIdentifierColumn } from '../understand';
import { formatValue } from '../format';
import { isDateFormat } from '../format';

// ── reading the data ─────────────────────────────────────────────────────

interface Col { tableId: string; table: string; ds: Dataset; k: number; name: string; stems: string[]; at: number }

const num = (v: Value | undefined): number | null => (typeof v === 'number' && Number.isFinite(v) ? v : null);
const isBlank = (v: Value | undefined) => v === null || v === undefined || (typeof v === 'string' && !v.trim());
const headerStems = (h: string) => tokenize(h).map(stem).filter(w => w && !['the', 'of', 'a'].includes(w));
const ID_STEMS = new Set(['id', 'code', 'no', 'key', 'number', 'num', 'nbr', '#', 'ref']);

function tables(model: Model): { id: string; name: string; ds: Dataset }[] {
  const out: { id: string; name: string; ds: Dataset }[] = [];
  for (const t of model.wb.tables) { const ds = model.dataset(t.id); if (ds && ds.rowCount) out.push({ id: t.id, name: t.name, ds }); }
  return out;
}

/** Columns named in a phrase, by their heading's words ("customers" names Customer ID), in the order said. */
export function columnsIn(phrase: string, model: Model): Col[] {
  const said = tokenize(phrase).map(stem);
  const out: Col[] = [];
  for (const t of tables(model)) t.ds.headers.forEach((h, k) => {
    const st = headerStems(h);
    if (!st.length) return;
    const core = st.filter(w => !ID_STEMS.has(w));
    const need = core.length ? core : st;
    const at = said.findIndex((w, i) => need.every((n, j) => said[i + j] === n));
    if (at >= 0) out.push({ tableId: t.id, table: t.name, ds: t.ds, k, name: h, stems: st, at });
  });
  // a short phrase that is part of one heading ("target" for Sales Target)
  const words = said.filter(w => !STOP.has(w) && !STRUCTURE.has(w) && /[a-z]/.test(w));
  if (!out.length && words.length && words.length <= 3) for (const t of tables(model)) t.ds.headers.forEach((h, k) => {
    const st = headerStems(h);
    if (words.every(w => st.includes(w))) out.push({ tableId: t.id, table: t.name, ds: t.ds, k, name: h, stems: st, at: said.indexOf(words[0]) });
  });
  // longest heading first where two overlap ("Sales Target" over "Sales")
  out.sort((a, b) => a.at - b.at || b.stems.length - a.stems.length);
  return out.filter((c, i) => !out.some((o, j) => j !== i && o.tableId === c.tableId && o.at <= c.at && o.at + o.stems.length >= c.at + c.stems.length && o.stems.length > c.stems.length));
}

const isNumberCol = (c: Col) => c.ds.types[c.k] === 'number';
const isDateCol = (ds: Dataset, k: number) => ds.types[k] === 'date' || (ds.types[k] === 'number' && isDateFormat(ds.formats[k] ?? ''));

/** A column of whole numbers that names an identifier (Customer ID, Store No): counted, never added up. */
export function isIdentifier(ds: Dataset, k: number): boolean {
  if (ds.types[k] !== 'number') return false;
  if (isIdentifierColumn(ds.headers[k], ds.cols[k])) return true;
  if (!isIdName(ds.headers[k])) return false;
  const xs = ds.cols[k];
  for (let i = 0; i < xs.length; i++) { const v = xs[i]; if (typeof v === 'number' && !Number.isInteger(v)) return false; }
  return !/amount|qty|quantity|count|total/i.test(ds.headers[k]);
}

/** A column of years held as numbers (2023, 2024): a period to group by and compare. */
export function isYearCol(ds: Dataset, k: number): boolean {
  if (ds.types[k] !== 'number') return false;
  const seen = new Set<number>();
  for (const v of ds.cols[k]) {
    if (v === null || v === '') continue;
    if (typeof v !== 'number' || !Number.isInteger(v) || v < 1900 || v > 2100) return false;
    seen.add(v);
    if (seen.size > 60) return false;
  }
  return seen.size >= 2 && (/\b(?:year|yr|fy|period)\b/i.test(ds.headers[k]) || seen.size <= 30);
}

/** Percent columns: formatted with %, or headed as a percentage, with values between -1 and 1. */
export function isPercentCol(ds: Dataset, k: number): boolean {
  if (ds.types[k] !== 'number') return false;
  const f = ds.formats[k] ?? '';
  if (f.includes('%')) return true;
  if (!/%|percent|pct|margin|rate|ratio|share/i.test(ds.headers[k])) return false;
  return ds.cols[k].every(v => typeof v !== 'number' || (v >= -1.0001 && v <= 1.0001));
}

const show = (ds: Dataset, k: number, v: number) => (ds.formats[k] ? formatValue(v, ds.formats[k]).text : '') || plainNum(v);
const plainNum = (x: number) => (Math.abs(x) >= 1000 ? Math.round(x).toLocaleString('en-US') : String(Math.round(x * 100) / 100));
/** a condition on the rows: the usual reading handles these */
const CONDITION = /\d|\b(?:where|with|whose|above|over|below|under|more\s+than|less\s+than|between|at\s+least|at\s+most|in|for|excluding|except|not)\b/i;
const pctOf = (x: number) => `${(Math.round(x * 1000) / 10).toFixed(1).replace(/\.0$/, '')}%`;
const plural = (n: number, w: string) => `${n.toLocaleString('en-US')} ${w}${n === 1 ? '' : /s$/.test(w) ? '' : 's'}`;

function reply(text: string, points: string[] = [], confidence = 0.9): Reply {
  return { text, points, followUps: [], confidence };
}

// ── words the data or the question language knows ────────────────────────

const ASK_WORDS = new Set(('trend forecast predict prediction projection growth grow grew change changed increase decrease decline dropped drop fall fell rise rose why ' +
  'compare comparison correlation correlate relationship percent percentage share proportion fraction ratio rate distribution outlier outliers anomaly anomalies ' +
  'summary summarise summarize overview insight insights pattern patterns everything anything something top bottom rank ranking list table chart ' +
  'missing blank blanks empty duplicate duplicates null nulls zero none no yes negative positive loss losses lose losing gain profit profitable ' +
  'month year quarter week day date today yesterday half first second last next previous current latest recent ytd mtd qtd ' +
  'who whom whose which what when where how many much count number total sum average mean median min max minimum maximum ' +
  'treemap scatter bubble histogram pie donut doughnut bar bars line area card kpi matrix funnel gauge waterfall map heatmap sparkline slicer dashboard report page visual').split(' '));

const valueWords = new WeakMap<Dataset, Set<string>>();
function wordsOfValues(ds: Dataset): Set<string> {
  let s = valueWords.get(ds);
  if (s) return s;
  s = new Set();
  ds.cols.forEach((col, k) => {
    if (ds.types[k] === 'number') return;
    const seen = new Set<Value>();
    for (const v of col) {
      if (typeof v !== 'string' || seen.has(v)) continue;
      seen.add(v);
      if (seen.size > 3000) break;
      for (const w of tokenize(v)) s!.add(stem(w));
    }
  });
  valueWords.set(ds, s);
  return s;
}

/** The meaningful words of a question that nothing knows: not a heading, a value, or a word of the question language. */
export function unknownWords(q: string, model: Model): { meaningful: string[]; unknown: string[] } {
  const toks = tokenize(q).filter(w => /[a-z]/.test(w) && !STOP.has(w) && !STRUCTURE.has(w));
  const heads = new Set<string>();
  const vals: Set<string>[] = [];
  for (const t of tables(model)) { t.ds.headers.forEach(h => headerStems(h).forEach(w => heads.add(w))); vals.push(wordsOfValues(t.ds)); heads.add(stem(t.name.toLowerCase())); }
  for (const m of model.wb.measures ?? []) headerStems(m.name).forEach(w => heads.add(w));
  const concept = new Set(Object.values(CONCEPT_WORDS).flatMap(c => c.say));
  const known = (w: string) => {
    const s = stem(w);
    if (heads.has(s) || vals.some(v => v.has(s)) || ASK_WORDS.has(w) || ASK_WORDS.has(s) || concept.has(w) || VALUE_SYNONYMS[w] || ROW_WORDS.has(w)) return true;
    // a word close to a heading (a typo: "Eastt", "slaes")
    for (const h of heads) if (h.length >= 4 && Math.abs(h.length - s.length) <= 1 && near(h, s)) return true;
    for (const v of vals) for (const h of v) if (h.length >= 4 && Math.abs(h.length - s.length) <= 1 && near(h, s)) return true;
    return !!lookupLemma(w) || lookupSynonyms(w).length > 0;
  };
  return { meaningful: toks, unknown: toks.filter(w => !known(w)) };
}

function near(a: string, b: string): boolean {
  if (a === b) return true;
  // one letter added, dropped, changed or two swapped
  let i = 0; while (i < a.length && a[i] === b[i]) i++;
  const ra = a.slice(i), rb = b.slice(i);
  return ra.slice(1) === rb.slice(1) || ra.slice(1) === rb || ra === rb.slice(1) || (ra.length >= 2 && ra[0] === rb[1] && ra[1] === rb[0] && ra.slice(2) === rb.slice(2));
}

// ── before answering ─────────────────────────────────────────────────────

const DESTROY = /^\s*(?:please\s+|can\s+you\s+|could\s+you\s+)?(?:delete|drop|truncate|erase|wipe|purge|destroy|remove|clear)\s+(?:all\s+|every\s+|the\s+|my\s+|this\s+)*(?:rows?|records?|tables?|data|database|columns?|sheets?|everything|workbook|file)\b|\b(?:drop|truncate)\s+table\b|\bdelete\s+from\b/i;
const CODE = /<\s*\/?\s*[a-z]+[^>]*>|;\s*--|\/\*|\*\/|\bjavascript:|\{\{|\}\}|\$\{/i;

/** Questions to answer, or turn down, before the usual reading. */
export function beforeAnswer(asked: string, model: Model): Reply | null {
  if (!tables(model).length) return null;
  if (DESTROY.test(asked)) return reply('Ask only reads your data: it never deletes or changes anything, and nothing was run. To remove rows, select them on the sheet and delete them, or write the step in Macros, where you can check it before it runs.', [], 1);
  if (CODE.test(asked)) return reply('That looks like code or markup, not a question about the data, so nothing was run. Ask in plain words, for example "total sales by region".', [], 1);
  const { meaningful, unknown } = unknownWords(asked, model);
  if (meaningful.length && unknown.length === meaningful.length && !columnsIn(asked, model).length) {
    return { ...reply(`I could not match "${asked.trim()}" to anything in this data, so I have not answered. Ask about a column (${tables(model)[0].ds.headers.slice(0, 5).join(', ')}) or a value in it.`, [], 0.1) };
  }
  return identifierSum(asked, model) ?? percentSum(asked, model) ?? noDate(asked, model) ?? periodChange(asked, model)
    ?? aboveAverage(asked, model) ?? shareOfRows(asked, model) ?? shareOfValue(asked, model) ?? countWithNo(asked, model) ?? sideBySide(asked, model);
}

/** "sum of customer id", "how many customers" when Customer ID is a number. */
function identifierSum(q: string, model: Model): Reply | null {
  const cols = columnsIn(q, model).filter(c => isIdentifier(c.ds, c.k));
  if (!cols.length) return null;
  const c = cols[0];
  const others = columnsIn(q, model).filter(o => o !== c && o.ds.types[o.k] === 'number' && !isIdentifier(o.ds, o.k));
  if (others.length) return null;
  const distinct = new Set(c.ds.cols[c.k].filter(v => !isBlank(v))).size;
  // only a bare "how many customers" / "sum of customer id": anything more is for the usual reading
  const rest = tokenize(q).filter(w => !STOP.has(w) && !/^(?:how|many|number|count|no|distinct|unique|different|sum|total|add|added|average|avg|mean|are|there|in)$/.test(w) && !c.stems.includes(stem(w)) && !(c.stems.some(x => ID_STEMS.has(x)) && ID_STEMS.has(w)));
  if (rest.length) return null;
  const counting = /\b(?:how\s+many|number\s+of|count(?:\s+of)?|no\.?\s+of|distinct|unique|different)\b/i.test(q);
  const adding = /\b(?:sum|total|add(?:ed)?\s+up|average|avg|mean)\b/i.test(q);
  // an identifier on every row is counted right by the usual reading; one that repeats (a customer on many orders) is not
  const repeats = distinct < c.ds.cols[c.k].filter(v => !isBlank(v)).length;
  if (counting && repeats && !/\bby\b|\bper\b|\beach\b/i.test(q) && !CONDITION.test(q.replace(/\b(?:how\s+many|number\s+of|count\s+of|in\s+(?:the\s+)?(?:data|table|file|sheet|total))\b/gi, ''))) return reply(`There are ${plural(distinct, 'different ' + c.name)} in ${c.table} (across ${plural(c.ds.rowCount, 'row')}).`, [`${c.name} is an identifier, so it is counted, not added up.`], 0.9);
  if (adding) return reply(`${c.name} is an identifier, so adding it up or averaging it means nothing. There are ${plural(distinct, 'different ' + c.name)} in ${c.table}.`, [], 0.9);
  return null;
}

/** Pairs of number columns where one is the other divided by a third: Margin = Profit / Sales. */
function ratioParts(ds: Dataset, k: number): [number, number] | null {
  const nums = ds.headers.map((_, j) => j).filter(j => j !== k && ds.types[j] === 'number' && !isIdentifier(ds, j) && !isPercentCol(ds, j));
  for (const a of nums) for (const b of nums) {
    if (a === b) continue;
    let ok = 0, n = 0;
    for (let i = 0; i < ds.rowCount; i++) {
      const p = num(ds.cols[k][i]), x = num(ds.cols[a][i]), y = num(ds.cols[b][i]);
      if (p === null || x === null || y === null || y === 0) continue;
      n++;
      if (Math.abs(x / y - p) <= 0.006) ok++;
    }
    if (n >= 3 && ok >= n * 0.9) return [a, b];
  }
  return null;
}

/** "total margin", "average margin" where Margin is a percentage. */
function percentSum(q: string, model: Model): Reply | null {
  const cols = columnsIn(q, model).filter(c => isPercentCol(c.ds, c.k));
  if (cols.length !== 1 || columnsIn(q, model).length > 1 || /\bby\b|\bper\b|\beach\b|\bwhere\b|\bfor\b/i.test(q)) return null;
  const c = cols[0], ds = c.ds;
  const total = /\b(?:sum|total|add(?:ed)?\s+up|overall)\b/i.test(q);
  const avg = /\b(?:average|avg|mean|typical|overall)\b/i.test(q);
  if (!total && !avg) return null;
  const parts = ratioParts(ds, c.k);
  if (parts) {
    const [a, b] = parts;
    let sa = 0, sb = 0;
    for (let i = 0; i < ds.rowCount; i++) { const x = num(ds.cols[a][i]), y = num(ds.cols[b][i]); if (x !== null && y !== null) { sa += x; sb += y; } }
    return reply(`Overall ${c.name} is ${pctOf(sa / sb)}: total ${ds.headers[a]} (${show(ds, a, sa)}) divided by total ${ds.headers[b]} (${show(ds, b, sb)}).`, [`${c.name} is ${ds.headers[a]} / ${ds.headers[b]} on each row, so the overall figure weights each row by its ${ds.headers[b]}. A plain average of the percentages would count a small row as much as a big one.`], 0.9);
  }
  const xs = ds.cols[c.k].map(num).filter((x): x is number => x !== null);
  if (!xs.length) return null;
  const mean = xs.reduce((s, x) => s + x, 0) / xs.length;
  if (total) return reply(`Percentages cannot be added up, so there is no total ${c.name}. The plain average across ${plural(xs.length, 'row')} is ${pctOf(mean)}.`, [`To get an overall ${c.name}, divide the total of the figure it is a share of by the total it is a share out of (for a margin, total profit by total revenue). This data has no columns that ${c.name} is made from.`], 0.8);
  return reply(`The plain average of ${c.name} is ${pctOf(mean)}, across ${plural(xs.length, 'row')}.`, [`This counts every row the same. An overall ${c.name} weighted by size needs the figures it is made from, which this data does not have.`], 0.75);
}

const TIME_ASK = /\b(?:trend|over\s+time|forecast|predict(?:ion)?|projection|next\s+(?:year|month|quarter|week)|time\s+series|seasonal(?:ity)?|month\s+(?:on|over)\s+month|year\s+(?:on|over)\s+year|yoy|mom)\b|\bwhy\s+(?:did|has|have|is|was)\b.*\b(?:drop|dropped|fall|fell|rise|rose|increase|decrease|decline|go\s+up|go\s+down|change)\b/i;

const hasPeriod = (ds: Dataset) => ds.headers.some((_, k) => isDateCol(ds, k) || isYearCol(ds, k));

/** "trend of score", "forecast next year" on a table with no date or year at all. */
function noDate(q: string, model: Model): Reply | null {
  if (!TIME_ASK.test(q)) return null;
  const named = columnsIn(q, model);
  const ts = named.length ? [...new Map(named.map(c => [c.tableId, c])).values()].map(c => ({ name: c.table, ds: c.ds })) : tables(model);
  if (ts.some(t => hasPeriod(t.ds))) return null;
  return reply(`There is no date or period in ${ts.map(t => t.name).join(' or ')}, so there is nothing to follow over time or forecast. Add a date (or year) column to see a trend, or ask about totals, averages or groups instead.`, [], 0.9);
}

const CHANGE = /\b(?:grow|grew|grown|growth|change|changed|increase[ds]?|decrease[ds]?|decline[ds]?|declined|rose|fell|improved?|dropped)\b/i;

/** "profit growth from 2023 to 2024", "which dept grew the most" when the period is a Year column. */
function periodChange(q: string, model: Model): Reply | null {
  if (!CHANGE.test(q)) return null;
  for (const t of tables(model)) {
    const ds = t.ds;
    if (ds.headers.some((_, k) => isDateCol(ds, k))) continue;   // real dates: the usual reading handles periods
    const yk = ds.headers.findIndex((_, k) => isYearCol(ds, k));
    if (yk < 0) continue;
    const named = columnsIn(q, model).filter(c => c.tableId === t.id && c.k !== yk);
    const vk = named.find(c => isNumberCol(c) && !isIdentifier(ds, c.k) && !isYearCol(ds, c.k))?.k
      ?? ds.headers.findIndex((_, k) => ds.types[k] === 'number' && k !== yk && !isIdentifier(ds, k) && !isPercentCol(ds, k));
    if (vk < 0) continue;
    const years = [...new Set(ds.cols[yk].filter((v): v is number => typeof v === 'number'))].sort((a, b) => a - b);
    const said = (q.match(/\b(?:19|20)\d\d\b/g) ?? []).map(Number).filter(y => years.includes(y));
    const [y0, y1] = said.length >= 2 ? [said[0], said[said.length - 1]] : [years[0], years[years.length - 1]];
    const gk = named.find(c => !isNumberCol(c) && c.k !== vk)?.k
      ?? (/\bwhich\b|\bby\b|\beach\b|\bper\b/i.test(q) ? ds.headers.findIndex((_, k) => ds.types[k] !== 'number' && !isDateCol(ds, k) && new Set(ds.cols[k]).size <= 50) : -1);
    const sumAt = (y: number, g?: Value) => { let s = 0; for (let i = 0; i < ds.rowCount; i++) if (ds.cols[yk][i] === y && (g === undefined || ds.cols[gk][i] === g)) s += num(ds.cols[vk][i]) ?? 0; return s; };
    const say = (a: number, b: number) => `${show(ds, vk, a)} in ${y0} to ${show(ds, vk, b)} in ${y1}, ${b >= a ? 'up' : 'down'} ${show(ds, vk, Math.abs(b - a))}${a > 0 ? ` (${b >= a ? '+' : '-'}${pctOf(Math.abs(b - a) / a)})` : ''}`;
    const vname = ds.headers[vk];
    if (gk < 0) {
      const a = sumAt(y0), b = sumAt(y1);
      return reply(`Total ${vname} went from ${say(a, b)}.`, [`The years come from the ${ds.headers[yk]} column.${a <= 0 ? ` No growth rate is given because ${y0} is not above zero.` : ''}`], 0.85);
    }
    const groups = [...new Set(ds.cols[gk].filter(v => !isBlank(v)))];
    const rows = groups.map(g => ({ g: String(g), a: sumAt(y0, g), b: sumAt(y1, g) })).map(r => ({ ...r, d: r.b - r.a })).sort((x, y) => y.d - x.d);
    const gname = ds.headers[gk];
    const most = /\b(?:least|lowest|worst|fell|declined|dropped|decrease)\b/i.test(q) ? rows[rows.length - 1] : rows[0];
    const points = rows.map(r => `${r.g}: ${say(r.a, r.b)}.`);
    if (most === rows[0] && most.d <= 0) return reply(`No ${gname} grew in ${vname} from ${y0} to ${y1}. The smallest fall was ${most.g}: ${say(most.a, most.b)}.`, points, 0.85);
    return reply(`${most.g} ${most === rows[0] ? 'grew the most' : 'fell the most'} in ${vname} from ${y0} to ${y1}: ${say(most.a, most.b)}.`, points, 0.85);
  }
  return null;
}

const ABOVE_AVG = /^(.*?)\s+(?:with|where|whose|having|that\s+have|who\s+have|who\s+has)\s+(?:a\s+|an\s+|the\s+|their\s+)?(.+?)\s+(?:is\s+|are\s+)?(above|over|higher\s+than|greater\s+than|more\s+than|below|under|lower\s+than|less\s+than)\s+(?:the\s+)?(average|mean|median)\b/i;

/** "names with score above average": the list, not the average. */
function aboveAverage(q: string, model: Model): Reply | null {
  const m = ABOVE_AVG.exec(q.replace(/[?.!]+$/, ''));
  if (!m) return null;
  const g = columnsIn(m[1], model)[0], v = columnsIn(m[2], model).find(isNumberCol);
  if (!v) return null;
  const ds = v.ds;
  const gk = g && g.tableId === v.tableId && !isNumberCol(g) ? g.k : ds.headers.findIndex((_, k) => ds.types[k] !== 'number' && !isDateCol(ds, k));
  if (gk < 0) return null;
  const xs = ds.cols[v.k].map(num).filter((x): x is number => x !== null);
  if (!xs.length) return null;
  const s = xs.slice().sort((a, b) => a - b);
  const median = /median/i.test(m[4]);
  const mid = median ? (s.length % 2 ? s[s.length >> 1] : (s[s.length / 2 - 1] + s[s.length / 2]) / 2) : xs.reduce((a, x) => a + x, 0) / xs.length;
  const up = /above|over|higher|greater|more/i.test(m[3]);
  // one row per item: each row against the middle; items on several rows: each item's average
  const by = new Map<string, number[]>();
  for (let i = 0; i < ds.rowCount; i++) { const k = ds.cols[gk][i], x = num(ds.cols[v.k][i]); if (isBlank(k) || x === null) continue; const key = String(k); by.set(key, [...(by.get(key) ?? []), x]); }
  const items = [...by].map(([k, a]) => ({ k, x: a.reduce((p, y) => p + y, 0) / a.length })).filter(r => (up ? r.x > mid : r.x < mid)).sort((a, b) => (up ? b.x - a.x : a.x - b.x));
  const word = median ? 'median' : 'average';
  const each = [...by.values()].some(a => a.length > 1) ? ` (each one's average ${v.name})` : '';
  if (!items.length) return reply(`No ${ds.headers[gk]} has ${v.name}${each} ${up ? 'above' : 'below'} the ${word} of ${show(ds, v.k, mid)}.`, [], 0.85);
  return reply(`${items.length} of ${by.size} ${ds.headers[gk]} values have ${v.name}${each} ${up ? 'above' : 'below'} the ${word} of ${show(ds, v.k, mid)}: ${items.slice(0, 10).map(r => `${r.k} (${show(ds, v.k, r.x)})`).join(', ')}${items.length > 10 ? `, and ${items.length - 10} more` : ''}.`, items.slice(10, 40).map(r => `${r.k}: ${show(ds, v.k, r.x)}`), 0.85);
}

/** The rows of a column that "have" it: above 0 for numbers, the value said, or filled in. */
function hasTest(ds: Dataset, k: number, phrase: string): ((v: Value) => boolean) | null {
  if (ds.types[k] === 'number') return v => (num(v) ?? 0) > 0;
  const said = tokenize(phrase).map(stem);
  const vals = [...new Set(ds.cols[k].filter(v => typeof v === 'string'))] as string[];
  const hit = vals.find(x => { const w = tokenize(x).map(stem); return w.length && w.every(t => said.includes(t)); });
  if (hit) return v => v === hit;
  return v => !isBlank(v);
}

const SHARE = /\b(?:what|which)\s+(?:percent(?:age)?|share|proportion|fraction|%)\s+of\s+(?:the\s+|all\s+|our\s+)?([a-z][\w ]*?)\s+(?:have|has|had|with|got|are|were|is|get|gets|received?)\s+(?:a\s+|an\s+|any\s+|the\s+)?(.+?)\s*\??$/i;

/** "what percent of orders have a discount": one share of the rows. */
function shareOfRows(q: string, model: Model): Reply | null {
  const m = SHARE.exec(q);
  if (!m) return null;
  const c = columnsIn(m[2], model)[0];
  if (!c) return null;
  const test = hasTest(c.ds, c.k, m[2]);
  if (!test) return null;
  const ds = c.ds;
  let yes = 0;
  for (let i = 0; i < ds.rowCount; i++) if (test(ds.cols[c.k][i])) yes++;
  const what = ds.types[c.k] === 'number' ? `${c.name} above 0` : m[2].trim();
  return reply(`${pctOf(yes / ds.rowCount)} of ${m[1].trim()} have ${what}: ${yes.toLocaleString('en-US')} of ${plural(ds.rowCount, 'row')}.`, [], 0.9);
}

const SHARE_IN = /^\s*(?:what\s+(?:is\s+|was\s+)?(?:the\s+)?|show\s+(?:me\s+)?(?:the\s+)?)?(?:percent(?:age)?|share|proportion|fraction|%)\s+of\s+(?:the\s+|all\s+|our\s+|total\s+)?([a-z][\w ]*?)\s+(?:are\s+|were\s+|is\s+)?(?:in|from|for|under|within|that\s+(?:are|were|came\s+from)|which\s+(?:are|were)|are|were)\s+(?:the\s+)?(.+?)\s*\??$/i;
const SHARE_OF_IN = /^\s*(?:what\s+(?:is\s+)?(?:the\s+)?)?(?:percent(?:age)?|share|proportion|fraction|%)\s+of\s+(?:the\s+)?(.+?)\s+in\s+(?:the\s+|all\s+|total\s+|our\s+)?([a-z]+)\s*\??$/i;
const COUNT_NOUN = /^(?:orders?|rows?|records?|transactions?|entries|lines?|deals?|tickets?|invoices?|bookings?|purchases?|sales?\s+count|customers?|clients?|employees?|staff|people|users?|accounts?|patients?|students?)$/i;

/**
 * "percentage of orders in Consumer segment", "share of Consumer in orders": the rows (or the distinct
 * customers, employees …) with one value, out of all of them. Without this the "of orders" was read
 * as a split by Order ID, giving every order its own 0.5% slice.
 */
function shareOfValue(q: string, model: Model): Reply | null {
  let noun: string | undefined, tail: string | undefined;
  const a = SHARE_IN.exec(q), b = SHARE_OF_IN.exec(q);
  if (a && COUNT_NOUN.test(a[1].trim())) { noun = a[1].trim(); tail = a[2]; }
  else if (b && COUNT_NOUN.test(b[2].trim())) { noun = b[2].trim(); tail = b[1]; }
  if (!noun || !tail || /\b(?:by|per|each|every|across)\b/i.test(tail)) return null;
  const said = ` ${tokenize(tail).join(' ')} `;
  let best: { t: ReturnType<typeof tables>[number]; k: number; v: string } | null = null;
  for (const t of tables(model)) t.ds.headers.forEach((_, k) => {
    if (t.ds.types[k] === 'number') return;
    const seen = new Set<string>();
    for (const v of t.ds.cols[k]) {
      if (typeof v !== 'string' || seen.has(v)) continue;
      seen.add(v);
      if (seen.size > 2000) break;
      const w = tokenize(v).join(' ');
      if (w.length >= 2 && said.includes(` ${w} `) && (!best || w.length > best.v.length)) best = { t, k, v };
    }
  });
  if (!best) return null;
  const { t, k, v } = best as { t: ReturnType<typeof tables>[number]; k: number; v: string };
  const ds = t.ds;
  // "customers", "employees": distinct people, when a column names them
  const who = /^(?:customers?|clients?|employees?|staff|people|users?|accounts?|patients?|students?)$/i.test(noun)
    ? columnsIn(noun, model).find(c => c.tableId === t.id && !isNumberCol(c)) ?? columnsIn(noun, model).find(c => c.tableId === t.id) : undefined;
  const lower = v.toLowerCase();
  const match = (i: number) => typeof ds.cols[k][i] === 'string' && (ds.cols[k][i] as string).toLowerCase() === lower;
  let yes: number, all: number;
  if (who) {
    const inV = new Set<Value>(), every = new Set<Value>();
    for (let i = 0; i < ds.rowCount; i++) { const id = ds.cols[who.k][i]; if (isBlank(id)) continue; every.add(id); if (match(i)) inV.add(id); }
    yes = inV.size; all = every.size;
  } else {
    yes = 0; all = ds.rowCount;
    for (let i = 0; i < ds.rowCount; i++) if (match(i)) yes++;
  }
  if (!all) return null;
  const nounWord = noun.toLowerCase().replace(/s?$/, 's').replace(/^(staff|people)s$/, '$1');
  // the other values of the same column, for context
  const counts = new Map<string, number>();
  for (let i = 0; i < ds.rowCount; i++) { const x = ds.cols[k][i]; if (typeof x === 'string' && x.trim()) counts.set(x, (counts.get(x) ?? 0) + 1); }
  const ranked = [...counts.entries()].sort((x, y) => y[1] - x[1]);
  const rank = ranked.findIndex(([x]) => x.toLowerCase() === lower) + 1;
  const points: string[] = [];
  if (ranked.length > 1 && ranked.length <= 12) points.push(`By ${ds.headers[k]}: ${ranked.map(([x, n]) => `${x} ${pctOf(n / ds.rowCount)}`).join(', ')} (of rows).`);
  const tied = ranked.length > 1 && ranked[0][1] === ranked[ranked.length - 1][1];
  if (rank && !tied) points.push(`${v} is ${rank === 1 ? 'the largest' : `number ${rank} of ${ranked.length}`} by ${ds.headers[k]}.`);
  return reply(`${pctOf(yes / all)} of ${nounWord} are ${v} (${ds.headers[k]}): ${yes.toLocaleString('en-US')} of ${all.toLocaleString('en-US')}${who ? `, counting each ${who.name} once` : ''}.`, points, 0.9);
}

const WITH_NO = /\b(?:count\s+of|number\s+of|no\.?\s+of|how\s+many)\s+(?:the\s+)?([a-z][\w ]*?)\s+(?:with|have|has|having|had|that\s+have|which\s+have|without)\s+(no|zero|missing|blank|empty|any|a|an)?\s*(.+?)\s*\??$/i;

/** "count of orders with no sales": the rows where it is blank, 0 or not a number. */
function countWithNo(q: string, model: Model): Reply | null {
  const m = WITH_NO.exec(q);
  if (!m) return null;
  const none = /^(no|zero|missing|blank|empty)$/i.test(m[2] ?? '') || /\bwithout\b/i.test(q);
  // "how many orders have sales over 500" is a condition the usual reading handles
  if (!none && /\d|\b(?:above|over|below|under|more|less|than|between|least|most)\b/i.test(m[3])) return null;
  const c = columnsIn(m[3], model)[0];
  if (!c) return null;
  const ds = c.ds;
  const test = none ? (v: Value) => (ds.types[c.k] === 'number' ? !num(v) : isBlank(v)) : hasTest(ds, c.k, m[3]);
  if (!test) return null;
  let n = 0;
  for (let i = 0; i < ds.rowCount; i++) if (test(ds.cols[c.k][i])) n++;
  const how = none ? (ds.types[c.k] === 'number' ? `no ${c.name} (blank, 0, or not a number)` : `no ${c.name}`) : ds.types[c.k] === 'number' ? `${c.name} above 0` : m[3].trim();
  return reply(`${n.toLocaleString('en-US')} of ${plural(ds.rowCount, 'row')} in ${c.table} have ${how}.`, [], 0.9);
}

const VS = /^(?:compare\s+|comparison\s+of\s+|show\s+)?(?:the\s+|total\s+)?(.+?)\s+(?:vs\.?|versus|against|compared\s+(?:to|with)|and)\s+(?:the\s+|total\s+)?(.+?)\s*\??$/i;

/** "compare sales vs target": two number columns side by side, not one split by the other. */
function sideBySide(q: string, model: Model): Reply | null {
  if (!/\b(?:compare|comparison|vs\.?|versus|against)\b/i.test(q) || /\bby\b|\bper\b|\beach\b/i.test(q) || CHART_WORD.test(q.toLowerCase()) || CHART_TYPES.some(([re]) => re.test(q.toLowerCase()))) return null;
  const m = VS.exec(q.replace(/^compare\s+/i, 'compare '));
  if (!m) return null;
  const a = columnsIn(m[1], model).find(isNumberCol), b = columnsIn(m[2], model).find(isNumberCol);
  if (!a || !b || a.tableId !== b.tableId || a.k === b.k || isIdentifier(a.ds, a.k) || isIdentifier(b.ds, b.k)) return null;
  const ds = a.ds;
  let sa = 0, sb = 0;
  for (let i = 0; i < ds.rowCount; i++) { sa += num(ds.cols[a.k][i]) ?? 0; sb += num(ds.cols[b.k][i]) ?? 0; }
  const agg = (k: number) => (isPercentCol(ds, k) ? 'average' : 'total');
  if (isPercentCol(ds, a.k) || isPercentCol(ds, b.k)) { sa /= ds.rowCount; sb /= ds.rowCount; }
  const diff = sa - sb;
  return reply(`${cap(agg(a.k))} ${a.name} is ${show(ds, a.k, sa)} against ${agg(b.k)} ${b.name} of ${show(ds, b.k, sb)}: ${diff >= 0 ? 'above' : 'below'} by ${show(ds, a.k, Math.abs(diff))}${sb > 0 ? ` (${pctOf(sa / sb)} of ${b.name})` : ''}.`, [], 0.85);
}

const cap = (s: string) => s.charAt(0).toUpperCase() + s.slice(1);

// ── after answering ──────────────────────────────────────────────────────

const dupCache = new WeakMap<Dataset, number>();
/** Rows that are exact copies of an earlier row. */
export function exactCopies(ds: Dataset): number {
  const c = dupCache.get(ds);
  if (c !== undefined) return c;
  if (ds.rowCount > 300_000) return 0;   // too big to compare row by row while answering
  const seen = new Set<string>();
  let n = 0;
  for (let i = 0; i < ds.rowCount; i++) {
    const key = JSON.stringify(ds.cols.map(col => col[i] ?? null));
    if (seen.has(key)) n++; else seen.add(key);
  }
  dupCache.set(ds, n);
  return n;
}

function valueField(plan: Plan | null): FieldRef | undefined {
  return plan?.values.find(v => v.table && v.column);
}

/** What the answer leaves out or could mislead on, added as points; confidence lowered for words it did not use. */
export function afterAnswer(r: Reply, asked: string, plan: Plan | null, model: Model): void {
  if (r.choices?.length) return;
  const f = valueField(plan);
  const at = f?.table && f.column ? model.column(f.table, f.column) : null;
  const notes: string[] = [];
  if (at) {
    const { ds, idx } = at;
    // shares of a total that crosses zero
    const xs = ds.cols[idx];
    let neg = false, pos = false;
    for (const v of xs) { if (typeof v === 'number') { if (v < 0) neg = true; else if (v > 0) pos = true; } }
    if (neg && pos) {
      const before = r.text;
      r.text = r.text.replace(/\s*\(([^()]*%[^()]*)\)/g, (all, inner: string) => (/total/i.test(inner) ? '' : all))
        .replace(/,\s*-?[\d.,]+%\s+of\s+the\s+total/gi, '')
        .replace(/(^|\.\s*)[^.]*\bmakes?\s+up\s+-?[\d.,]+%\s+of\s+the\s+total\.\s*/gi, '$1')
        .replace(/\.(?=[A-Z])/g, '. ');
      if (r.text !== before || /%\s+of\s+(?:the\s+)?total/i.test(r.text)) notes.push(`Shares of the total are left out: some ${ds.headers[idx]} figures are below zero, so a share of the total has no clear meaning.`);
    }
    // rows with no number
    if (ds.types[idx] === 'number' && f && f.agg !== 'count' && f.agg !== 'countDistinct') {
      let blank = 0, text = 0;
      const texts = new Set<string>();
      for (const v of xs) { if (isBlank(v)) blank++; else if (typeof v !== 'number') { text++; if (texts.size < 3) texts.add(String(v)); } }
      if (blank + text) notes.push(`${plural(blank + text, 'row')} of ${ds.rowCount.toLocaleString('en-US')} ${blank + text === 1 ? 'has' : 'have'} no number in ${ds.headers[idx]}${text ? ` (${blank ? `${blank} blank, ` : ''}${text} with text such as ${[...texts].map(t => `"${t}"`).join(', ')})` : ' (blank)'} and ${blank + text === 1 ? 'is' : 'are'} left out.`);
    }
    const copies = exactCopies(ds);
    if (copies) notes.push(`${plural(copies, 'row')} ${copies === 1 ? 'is an exact copy' : 'are exact copies'} of another row and ${copies === 1 ? 'is' : 'are'} counted again here. If ${copies === 1 ? 'it is a mistake' : 'they are mistakes'}, remove ${copies === 1 ? 'it' : 'them'} with Clean data.`);
    // "last month" counted from the data, not from today
    const rel = /\b(last|this|previous|current|latest|prior)\s+(month|quarter|year|week)\b/i.exec(asked);
    if (rel) {
      const dk = ds.headers.findIndex((_, k) => isDateCol(ds, k));
      if (dk >= 0) {
        let max = -Infinity;
        for (const v of ds.cols[dk]) if (typeof v === 'number' && v > max) max = v;
        const latest = new Date(Date.UTC(1899, 11, 30) + Math.floor(max) * 86400000);
        const now = new Date();
        if (Number.isFinite(max) && (latest.getUTCFullYear() !== now.getUTCFullYear() || latest.getUTCMonth() !== now.getUTCMonth())) {
          notes.push(`"${rel[0]}" is counted back from the latest date in the data (${latest.toLocaleDateString('en-GB', { day: 'numeric', month: 'short', year: 'numeric', timeZone: 'UTC' })}), not from today.`);
        }
      }
    }
  }
  // the grouping follows a relationship: say when the lookup repeats keys or another link is inactive
  if (plan?.dim?.table && f?.table && plan.dim.table !== f.table) notes.push(...model.pathNotes(f.table, plan.dim.table));
  if (notes.length) r.points = [...r.points, ...notes.filter(n => !r.points.includes(n))];
  // words of the question nothing used: the reading is less sure. Not for a macro's steps (rename a
  // sheet, filter into a new one): those carry out a command, made of workbook and sheet words that
  // are never data terms, so checking them against the data model would read wrong.
  const { meaningful, unknown } = r.macro ? { meaningful: [], unknown: [] } : unknownWords(asked, model);
  if (unknown.length && meaningful.length) {
    const cut = 0.85 - 0.5 * (unknown.length / meaningful.length);
    if (r.confidence > cut) r.confidence = Math.max(0.1, Math.round(cut * 100) / 100);
    r.points = [...r.points, `I did not use ${unknown.length === 1 ? 'the word' : 'the words'} ${unknown.map(w => `"${w}"`).join(', ')}: check the answer reads the question the way you meant.`];
  }
}

export { plainNum };
