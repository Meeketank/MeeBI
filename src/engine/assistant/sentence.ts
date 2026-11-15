// Whole-sentence reading for Ask: a question written at any level of English, from "sales total?" to
// "I would be grateful if you could tell me the aggregate value of all sales recorded in this dataset",
// is read as a whole and said again in the short form the rest of Ask answers best.
//
// The sentence is taken apart into what it asks for, not matched word by word:
//   - the number (a column of the data, or a word that means one: revenue, spent, earned, units…)
//   - how it is worked out (total, average, count)
//   - what it is split by (a column named by its heading or its plural: "regions", "categories")
//   - a ranking (highest / lowest, and how many: "our five largest customers")
//   - time (a year, two years compared, a trend over the months)
//   - a filter (a value of the data: "Technology", "West")
//   - a chart (pie, bar, line…)
// Courtesy, hedging and framing ("could you possibly", "I'm curious", "taking every order into account",
// "on record", "in this dataset") carry no meaning for the answer and are dropped.
//
// It only rewrites what it fully understands. A sentence with a part it does not model (a condition on
// a number, a negation, "why", a share or a margin, two splits) is left to the readers that handle it.

import type { Model } from '../model';
import { profileWorkbook, type ColumnProfile, type TableProfile } from '../understand';
import { pluralize } from '../understand';

const NUMBER_WORDS: Record<string, number> = { one: 1, two: 2, three: 3, four: 4, five: 5, six: 6, seven: 7, eight: 8, nine: 9, ten: 10, eleven: 11, twelve: 12, fifteen: 15, twenty: 20 };

/** Courtesy, hedges and framing: they never change the answer. Longest first. */
const FRAMING: RegExp[] = [
  /\b(?:i\s+would|i'd)\s+(?:be\s+(?:really\s+|very\s+)?(?:grateful|glad|thankful)|appreciate\s+it)\s+if\s+(?:you\s+)?(?:could|would|can|might)\s+(?:please\s+)?(?:tell\s+me|let\s+me\s+know|show\s+me|find\s+out|work\s+out|identify|list|give\s+me)?\b/g,
  /\b(?:could|can|would|will|might)\s+(?:you|u)\s+(?:please\s+|possibly\s+|kindly\s+|just\s+)?(?:tell\s+me|let\s+me\s+know|show\s+me|find\s+out|work\s+out|figure\s+out|identify|list|give\s+me|break\s+down|pull\s+up|tell)?\b/g,
  /\bwould\s+it\s+be\s+possible\s+(?:for\s+you\s+)?to\s+(?:see|get|have|show|know)?\b/g,
  /\b(?:i\s+(?:want|need|would\s+like|'d\s+like|wish|wanted)|i'd\s+like|we\s+(?:want|need|would\s+like))\s+to\s+(?:know|see|understand|find\s+out|check|learn|get\s+a\s+sense\s+of|get\s+an\s+idea\s+of|have)\b/g,
  /\b(?:i'?m|i\s+am)\s+(?:curious|wondering|interested\s+in\s+knowing|keen\s+to\s+know|trying\s+to\s+(?:understand|work\s+out|figure\s+out))(?:\s+(?:about|as\s+to))?\b/g,
  /\bi\s+(?:wonder|was\s+wondering)\b/g,
  /\bif\s+you\s+had\s+to\s+(?:name|pick|choose|say)\b/g,
  /\b(?:do\s+you\s+know|any\s+idea|tell\s+me|let\s+me\s+know|show\s+me|give\s+me|please|kindly|pls|plz|for\s+me|thanks|thank\s+you|in\s+short|in\s+brief|briefly|roughly|approximately|exactly|precisely|basically|actually|really|just|quickly)\b/g,
  /\b(?:taking|taken|with)\s+(?:every|each|all)\s+(?:of\s+the\s+)?[a-z]+\s+into\s+account\b/g,
  /\b(?:that\s+)?(?:we\s+have|we've\s+got|there\s+are|that\s+(?:have|has)\s+been\s+(?:placed|recorded|made|logged|captured|entered))\s+(?:on\s+record|in\s+(?:this|the)\s+(?:data(?:set)?|file|sheet|table|spreadsheet))?\b/g,
  /\b(?:on\s+record|in\s+(?:this|the|our)\s+(?:data(?:set)?|file|sheet|table|spreadsheet|records)|recorded|covered\s+by\s+the\s+data|that\s+appear(?:s)?|individual|altogether|overall|in\s+total|all\s+in\s+all|as\s+a\s+whole|to\s+date|so\s+far)\b/g,
  /\b(?:turns?\s+out\s+to\s+be|happens?\s+to\s+be|would\s+be|might\s+be|seems?\s+to\s+be|appears?\s+to\s+be)\b/g,
  /\bwhich\s+would\s+it\s+be\b/g,
];

/** Parts of a sentence this reader does not model: left to the readers that do. */
const OUT_OF_SCOPE = /\b(?:going\s+(?:up|down)|up\s+or\s+down|ris(?:e|es|ing)|fall(?:s|ing)?|increas\w*|decreas\w*|declin\w*|improv\w*|drop\w*|per\s+(?:order|customer|transaction|row|record|sale|item|entry|unit|employee|person|head)|why|how\s+come|reason|because|never|without|except|excluding|exclude|other\s+than|apart\s+from|not|n't|no\s+longer|where|whose|above|below|over\s+\d|under\s+\d|more\s+than\s+\d|less\s+than\s+\d|fewer\s+than|at\s+least|at\s+most|between|share\s+of|percent|percentage|%|margin|profitab\w*|rate|ratio|growth|grew|grow(?:ing|n)?|change[ds]?|forecast|predict|correlat\w*|relationship|impact|affect|drive[sr]?|depend\w*|last\s+\d+|last\s+(?:year|month|quarter|week)|this\s+(?:year|month|quarter|week)|previous|quarter|q[1-4]|ytd|mtd|year\s+to\s+date|median|percentile|outlier|distribution|spread|variance|deviation|duplicate|blank|missing|empty|null|copy|paste|delete|remove|rename|sheet|tab|macro|column|row|cell|filter\s+the|sort|highlight|format|freeze|dashboard|page|report|measure|formula|dax|sql|python|then|also|afterwards|after\s+that|as\s+well\s+as|along\s+with|together\s+with|respectively|within|inside)\b|[;\n]|\b(?:each|every|per|by)\s+\w+\s+(?:and|in\s+each|within|for\s+each)\b/i;

/** Words that carry no part of the question once its measure, split, filters, period and ask are read. */
const FILLER = new Set(`a an the of in on at to for from with into onto about as and or is are was were be been being am do does did done
has have had having can could will would shall should may might must i me my we us our ours you your it its they them their there here this
that these those what which who whom how much many one ones some any all whole total totals sum sums overall entire full value values figure
figures number amount amounts aggregate aggregated grand combined come comes came add adds added up give gives given get gets got show shows
shown see let know tell make made makes create draw plot illustrating illustrate showing breaks break breaking down split splits out
distributed distribution across different compare comparing compared each every per by alone only consider considering look looking
during year years period time stuff things thing brings bring brought generated generate generating delivered deliver delivers turns turn
performer performers performs perform performing terms term when it's comes respect regard regards regarding responsible spent spend
sell sold selling sale sales us offered given offer gave earned earn place placed so far like would whose dataset data our been
another other basis contributes contribute contributed contributing go goes went going identify list name pick if using use used
visualise visualize visualised visualized appear appears appearing then than
work worked need needed want wanted everything moved move moves looked look looks like`.split(/\s+/));

const CHART_NOUN = /\b(?:chart|graph|plot|diagram|visual(?:i[sz](?:e|ation))?|picture|draw|plotted)\b/;
const CHART_KIND: [RegExp, string][] = [
  [/\bpie\b/, 'pie'], [/\b(?:donut|doughnut|ring)\b/, 'donut'], [/\bline\b/, 'line'], [/\bbars?\b|\bbar\s*(?:chart|graph)\b/, 'bar'],
  [/\bcolumns?\s+(?:chart|graph)\b/, 'column'], [/\barea\b/, 'area'], [/\btreemap\b/, 'treemap'], [/\bfunnel\b/, 'funnel'],
];
const TREND = /\b(?:over\s+time|trend(?:s|ing)?|trajector\w*|evolv\w*|develop(?:ed|ing|ment)?|month[\s-]+(?:to|by|on)[\s-]+month|month\s+after\s+month|each\s+month|every\s+month|over\s+the\s+(?:months|period)|monthly|across\s+the\s+months|through\s+the\s+months|from\s+month\s+to\s+month)\b/;
const HIGH = /\b(?:highest|most|largest|greatest|biggest|top|best|strongest|leads?|leading|leader|number\s+one|maximum|max|heaviest|richest|first\s+place|ahead)\b/;
const LOW = /\b(?:lowest|least|smallest|fewest|worst|weakest|bottom|minimum|min|poorest|last\s+place|behind|lagg\w*|dragg\w*\s+\w*\s*down|struggl\w*|underperform\w*)\b/;
const AVG = /\b(?:average|avg|mean|typical(?:ly)?|on\s+average|per\s+(?:order|row|transaction|record|sale|item|entry))\b/;
const COUNT = /\b(?:how\s+many|number\s+of|count(?:\s+of)?|tally)\b/;
const COMPARE = /\b(?:vs\.?|versus|compar\w*|than|differen\w*|against|relative\s+to)\b/;
const SPLIT = /\b(?:by|per|for\s+(?:each|every|all)|across|split\s+(?:out\s+)?(?:by|across)?|broken\s+down\s+by|break\s+\w*\s*down\s+by|grouped\s+by|for\s+all|from\s+one\s+\w+\s+to\s+another|region\s+by\s+region|each\s+of\s+(?:the|our)|every|each|of\s+the\s+different|across\s+the\s+different|among\s+(?:all\s+)?(?:the\s+)?|out\s+of\s+(?:all\s+)?(?:the\s+)?|which|what)\b/;

interface Concept { col: ColumnProfile; words: RegExp; at?: number; weak?: boolean }

const VERB_ONLY = new Set(['sell', 'sold', 'selling', 'spent', 'spend', 'spending', 'earn', 'earned', 'earning']);

const esc = (s: string) => s.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
const spaced = (s: string) => s.replace(/([a-z])([A-Z])/g, '$1 $2').replace(/[_\-.]+/g, ' ').replace(/\s+/g, ' ').trim().toLowerCase();

/** Everyday words that name a kind of number, when a heading of that kind is in the data. */
function numberWords(name: string): string[] {
  const n = spaced(name);
  const out = [n, pluralize(n)];
  if (/\b(?:sales|revenue|amount|turnover|gmv|billing|value)\b/.test(n)) out.push('sales', 'sale', 'revenue', 'revenues', 'turnover', 'takings', 'sell', 'sold', 'selling', 'spent', 'spend', 'spending', 'money\\s+(?:did|do|does|have)\\s+\\w+\\s+(?:make|made|bring\\s+in|brought\\s+in|take|taken)\\s+from\\s+sell\\w*', 'volume\\s+of\\s+sales');
  if (/\bprofit\b/.test(n)) out.push('profit', 'profits', 'earn', 'earned', 'earning', 'earnings', 'make\\s+(?:the\\s+)?(?:most|least)\\s+money', 'makes?\\s+(?:the\\s+)?(?:most|least)\\s+money', 'made\\s+(?:the\\s+)?(?:most|least)\\s+money', 'bottom\\s+line');
  if (/\b(?:quantity|qty|units?|volume|pieces)\b/.test(n)) out.push('quantity', 'quantities', 'units', 'unit', 'pieces', 'items\\s+sold', 'volume');
  if (/\bdiscount/.test(n)) out.push('discount', 'discounts', 'markdown', 'markdowns', 'rebate');
  if (/\bcost\b/.test(n)) out.push('cost', 'costs', 'expense', 'expenses', 'spend\\s+on');
  return [...new Set(out)];
}

/** The ways a split column is named: its heading, its plural, and its last word ("Product Category" is a category). */
function groupWords(name: string): string[] {
  const n = spaced(name);
  const last = n.split(' ').pop()!;
  return [...new Set([n, pluralize(n), last, pluralize(last)])].filter(w => w.length >= 3);
}

const findAt = (s: string, words: string[]): number => {
  let best = -1;
  for (const w of words) {
    const m = new RegExp(`(?:^|[^a-z0-9])(${w.includes('\\') ? w : esc(w)})(?![a-z0-9])`, 'i').exec(s);
    if (m && (best < 0 || m.index < best)) best = m.index;
  }
  return best;
};

export interface SentenceReading {
  /** courtesy or framing was taken out */
  framed: boolean;
  measure?: string;
  agg: 'sum' | 'avg' | 'count';
  group?: string;
  rank?: 'high' | 'low';
  n?: number;
  years: number[];
  trend: boolean;
  compare: boolean;
  chart?: string;
  filters: string[];
  /** what the rows are ("orders") */
  rows: string;
}

/** Takes a sentence apart into what it asks for, or null when part of it is beyond this reader. */
export function readSentence(sentence: string, model: Model): SentenceReading | null {
  const profiles = profileWorkbook(model);
  const p: TableProfile | undefined = [...profiles].sort((a, b) => b.rows - a.rows)[0];
  if (!p) return null;
  let s = ` ${sentence.toLowerCase().replace(/[‘’]/g, "'").replace(/[“”"]/g, ' ').replace(/[?!.,:]+/g, ' ').replace(/\s+/g, ' ')} `;
  // "the largest share of sales" with a split is the highest sales; "volume of sales" is sales
  s = s.replace(/\b(?:largest|biggest|greatest|highest|most)\s+share\s+of\b/g, 'most').replace(/\b(?:volume|amount|level)\s+of\s+(sales|revenue|profit)\b/g, '$1');
  // "typical discount within each category": a split, when nothing is ranked inside it
  if (!HIGH.test(s) && !LOW.test(s)) s = s.replace(/\b(?:within|inside)\s+(each|every|all)\b/g, 'for $1');
  if (OUT_OF_SCOPE.test(s)) return null;
  const before = s.replace(/\s+/g, ' ').trim();
  for (const re of FRAMING) s = s.replace(re, ' ');
  s = s.replace(/\s+/g, ' ');
  const framed = s.trim() !== before;

  // the number asked about
  // a number named outright ("sales", "revenue") outweighs one only hinted at by a verb ("categories we sell in")
  let numbers: Concept[] = [...p.sums, ...p.averages].filter(c => c.role === 'measure').map(c => {
    const strong = findAt(s, numberWords(c.name).filter(w => !VERB_ONLY.has(w)));
    return { col: c, words: /x/, at: strong >= 0 ? strong : findAt(s, numberWords(c.name)), weak: strong < 0 };
  }).filter(c => c.at! >= 0);
  if (numbers.some(c => !c.weak)) numbers = numbers.filter(c => !c.weak);
  // "money" with no other word: the main amount, or profit when it is earned or made
  if (!numbers.length && /\b(?:money|cash|dough)\b/.test(s)) {
    const want = /\b(?:make|made|makes|earn\w*|net|keep|kept)\b/.test(s) && !/\bsell\w*|sales\b/.test(s) ? p.sums.find(c => /profit/i.test(c.name)) : undefined;
    const c = want ?? p.money ?? p.sums[0];
    if (c) numbers.push({ col: c, words: /x/, at: s.search(/\b(?:money|cash|dough)\b/) });
  }
  numbers.sort((a, b) => a.at! - b.at!);
  // two different numbers named: a comparison of numbers this reader does not model
  if (new Set(numbers.map(c => c.col.name)).size > 1) {
    // "sales revenue", "revenue from sales": the same number said twice
    const names = new Set(numbers.map(c => c.col.name));
    if (names.size > 1) return null;
  }
  const measure = numbers[0]?.col;

  // what it is split by
  const groupCols = [...p.categories, ...p.entities, ...p.buckets].filter(c => c.name !== measure?.name);
  const groups = groupCols.map(c => ({ col: c, at: findAt(s, groupWords(c.name)) })).filter(g => g.at >= 0).sort((a, b) => a.at - b.at);
  // values of the data named in the sentence are filters, not splits ("Technology" is a value of Category)
  const filters: string[] = [];
  const valueCols = [...p.categories, ...p.flags].filter(c => c.distinct <= 60);
  const ds = model.dataset(p.table.id);
  if (ds) for (const c of valueCols) {
    const k = ds.headers.indexOf(c.name);
    if (k < 0) continue;
    const seen = new Set<string>();
    for (const v of ds.cols[k]) {
      if (typeof v !== 'string' || seen.has(v)) continue;
      seen.add(v);
      const w = v.trim().toLowerCase();
      if (w.length < 3 || groupWords(c.name).includes(w)) continue;
      if (new RegExp(`(?:^|[^a-z0-9])${esc(w)}(?![a-z0-9])`).test(s)) filters.push(v.trim());
    }
  }
  // a split named next to a filter value of its own column ("the Technology category") is the filter's column, not a split
  const filterCols = new Set(valueCols.filter(c => filters.some(f => ds?.cols[ds.headers.indexOf(c.name)]?.includes(f))).map(c => c.name));
  const splitGroups = groups.filter(g => !filterCols.has(g.col.name));
  // "product category": two headings side by side name the last one
  const uniq = [...new Map(splitGroups.map(g => [g.col.name, g])).values()];
  let group: ColumnProfile | undefined = uniq[0]?.col;
  let qualifier: ColumnProfile | undefined;
  if (uniq.length > 1) {
    const [a, b] = uniq;
    const between = s.slice(a.at, b.at).trim().split(/\s+/).length;
    if (between <= 1) { group = b.col; qualifier = a.col; }
    else return null; // two splits: left to the readers that handle them
  }
  if (group && !SPLIT.test(s) && !HIGH.test(s) && !LOW.test(s) && !CHART_NOUN.test(s) && !/\b(?:pie|donut|doughnut)\b/.test(s)) group = undefined;

  const years = [...new Set([...s.matchAll(/\b(19\d{2}|20\d{2})\b/g)].map(m => Number(m[1])))].sort();
  // "monthly income" is a heading, not a trend: look for the trend in the words the number did not use
  const unNamed = measure ? numberWords(measure.name).sort((a, b) => b.length - a.length).reduce((t, w) => t.replace(new RegExp(`(?:^|(?<=[^a-z0-9]))${w.includes('\\') ? w : esc(w)}(?![a-z0-9])`, 'g'), ' '), s) : s;
  const trend = TREND.test(unNamed);
  const compare = years.length === 2 && (COMPARE.test(s) || /\bmore\b|\bless\b|\bhigher\b|\blower\b/.test(s));
  if (years.length > 2 || (years.length === 2 && !compare)) return null;
  // two values of one column ("male and female"), or a comparison with no years or split: left to the comparison readers
  if (COMPARE.test(s) && !compare && !group) return null;
  if (filters.length > 1 && valueCols.some(c => { const k = ds?.headers.indexOf(c.name) ?? -1; return k >= 0 && filters.filter(f => ds!.cols[k].includes(f)).length > 1; })) return null;
  let chart: string | undefined;
  const kind = CHART_KIND.find(([re]) => re.test(s))?.[1];
  if (CHART_NOUN.test(s) || (kind && !['line', 'bar', 'column', 'area'].includes(kind))) chart = kind ?? 'bar';
  // "bars" said with "visualise" or "draw": a bar chart
  if (!chart && /\bbars\b/.test(s) && /\b(?:visuali[sz]e|draw|show|using)\b/.test(s)) chart = 'bar';

  // a ranking and how many
  const nm = new RegExp(`\\b(?:top|bottom|best|worst|largest|biggest|smallest|first|our|the)?\\s*(\\d{1,2}|${Object.keys(NUMBER_WORDS).join('|')})\\s+(?:\\w+\\s+){0,2}?(?:${groupCols.flatMap(c => groupWords(c.name)).map(esc).join('|') || 'zzz'})\\b`).exec(s);
  const n = nm ? (Number(nm[1]) || NUMBER_WORDS[nm[1]]) : undefined;
  const high = HIGH.test(s), low = LOW.test(s);
  const pullsDown = /\b(?:dragg\w*|pull\w*|hold\w*|weigh\w*)\s+(?:\w+\s+){0,2}(?:down|back)\b/.test(s);
  const rank: SentenceReading['rank'] = pullsDown ? 'low' : high && !low ? 'high' : low && !high ? 'low' : undefined;

  // every word must be accounted for: a word this reader does not know ("Jan", "left", "older", "waterfall",
  // "customer 5") may change the answer, so the sentence is left to the readers that know it
  let rest = s;
  const strip = (re: RegExp) => { rest = rest.replace(new RegExp(re.source, 'g'), ' '); };
  const stripWords = (ws: string[]) => { for (const w of ws) rest = rest.replace(new RegExp(`(?:^|(?<=[^a-z0-9]))${w.includes('\\') ? w : esc(w)}(?![a-z0-9])`, 'g'), ' '); };
  if (measure) stripWords(numberWords(measure.name).sort((a, b) => b.length - a.length));
  for (const c of groupCols) if (c === group || c === qualifier || filterCols.has(c.name)) stripWords(groupWords(c.name));
  stripWords(filters.map(f => f.toLowerCase()).sort((a, b) => b.length - a.length));
  for (const re of [TREND, HIGH, LOW, AVG, COUNT, COMPARE, SPLIT, CHART_NOUN]) strip(re);
  if (chart) for (const [re, k] of CHART_KIND) if (k === chart) strip(re);
  strip(/\b(?:19|20)\d{2}\b/);
  if (nm) strip(new RegExp(`\\b${esc(nm[1])}\\b`));
  strip(/\b(?:money|cash|dough)\b/);
  if (compare) strip(/\b(?:more|less|higher|lower|bigger|smaller)\b/);
  stripWords([p.subject.many, p.subject.many.replace(/s$/, ''), 'rows', 'row', 'records', 'record', 'entries', 'entry', 'transactions', 'transaction'].map(w => w.toLowerCase()));
  const unknown = rest.split(/[^a-z0-9']+/).filter(w => w && !FILLER.has(w));
  if (unknown.length) return null;

  const agg: SentenceReading['agg'] = COUNT.test(s) && !measure ? 'count' : AVG.test(s) ? 'avg' : measure?.agg === 'avg' ? 'avg' : 'sum';
  if (!measure && agg !== 'count') return null;
  // "the number of customers": a count of the different values of a column, left to the readers that count them
  if (agg === 'count' && group && new RegExp(`\\b(?:how\\s+many|number\\s+of|count(?:\\s+of)?|tally\\s+of)\\s+(?:the\\s+|our\\s+|different\\s+|unique\\s+|distinct\\s+|individual\\s+)*(?:${groupWords(group.name).map(esc).join('|')})\\b`).test(s)) return null;
  // "which order has the highest revenue": a ranking of the rows themselves, left to the readers that list rows
  if (rank && !group) return null;
  return { framed, measure: measure?.name.trim(), agg, group: group?.name.trim(), rank, n, years, trend, compare, chart, filters, rows: p.subject.many };
}

/** The sentence said again in the short form Ask answers best, or null to read it as typed. */
export function simplifySentence(sentence: string, model: Model): string | null {
  const said = sentence.trim();
  const words = said.split(/\s+/).length;
  // short questions are read as typed; long or courteous ones are taken apart first
  const short = words < 5 || (words < 6 && !/\b(?:could|would|grateful|curious|wondering|possible|kindly|money|chart|graph|plot)\b/i.test(said));
  if (words < 3) return null;
  let r: SentenceReading | null;
  try { r = readSentence(said, model); } catch { r = null; }
  if (!r) return null;
  // a short question is read as typed, unless it ranks several of a split ("five best customers by sales")
  if (short && !(r.group && r.rank && r.n && r.n > 1 && r.measure && !r.chart)) return null;
  // a plainly worded chart request ("make a funnel of sales by segment") is read best by the chart readers
  if (r.chart && !r.framed) return null;
  const m = r.measure;
  const where = [r.filters.length ? `for ${r.filters.join(' and ')}` : '', r.years.length === 1 && !r.compare ? `in ${r.years[0]}` : ''].filter(Boolean).join(' ');
  const tail = where ? ` ${where}` : '';
  const aggWord = r.agg === 'avg' ? 'average' : 'total';
  let out: string;
  if (r.compare && m) out = `${m} ${r.years[0]} vs ${r.years[1]}${r.filters.length ? ` for ${r.filters.join(' and ')}` : ''}`;
  else if (r.trend && m) out = `monthly ${r.agg === 'avg' ? 'average ' : ''}${m} trend${tail}`;
  else if (r.agg === 'count' && !m) out = r.group ? `number of ${r.rows} by ${r.group}${tail}` : `how many ${r.rows} are there${tail}`;
  else if (!m) return null;
  else if (r.group && r.rank && r.n && r.n > 1) out = `${r.rank === 'high' ? 'top' : 'bottom'} ${r.n} ${pluralize(r.group.toLowerCase())} by ${m}${tail}`;
  else if (r.group && r.rank && !r.chart) out = `which ${r.group.toLowerCase()} has the ${r.rank === 'high' ? 'highest' : 'lowest'} ${r.agg === 'avg' ? 'average ' : ''}${m}${tail}`;
  else if (r.group) out = `${aggWord} ${m} by ${r.group.toLowerCase()}${tail}`;
  else out = `${aggWord} ${m}${tail}`;
  if (r.chart) {
    const what = out.replace(/^(?:total|average)\s+/, r.agg === 'avg' ? 'average ' : '');
    // "create a pie chart…": a chart to keep, so the command stays a command
    out = /\b(?:make|create|build|add|draw|plot|put|insert|generate|prepare)\b/i.test(said) ? `make a ${r.chart} chart of ${what}` : `${what} as a ${r.chart} chart`;
  }
  return out.toLowerCase() === said.toLowerCase() ? null : out;
}
