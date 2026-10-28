// "Help me understand this data": every column read the way an analyst reads it before
// answering anything. For each column: what type it is, the part it plays (an outcome to
// explain, a lever the business controls, a way to slice, a date, a key, background, or
// something to ignore), why it is likely in the dataset, what its values mean in words
// (scale, range, what high means, what a blank means), and the questions it opens up.
// Then a bank of business questions this data can answer, each one actually run, checked
// and given its chart, so every question in the list is known to work before it is asked.
// Nothing here is written for one dataset: the parts come from the columns' values and
// from the business ideas MeeBI already recognises in column names.

import { fmtNum, fmtPct, groupBy, list, median, plural, type Col, type Frame } from './frame';
import { blankMeaningOf } from './blanks';
import { serialToParts } from '../values';
import type { Analysis, Cell } from './types';

export type ColumnPart = 'outcome' | 'lever' | 'segment' | 'time' | 'key' | 'context' | 'score' | 'fairness' | 'ignore' | 'text';

const PART_NAME: Record<ColumnPart, string> = {
  outcome: 'Outcome', lever: 'Lever', segment: 'Segment', time: 'Time', key: 'Key', context: 'Background', score: 'Score', fairness: 'Fairness group', ignore: 'Ignore', text: 'Free text',
};

// business ideas, grouped by the part they usually play
const OUTCOMES = new Set(['attrition', 'profit', 'sales', 'returns', 'returnRate', 'margin', 'performance', 'engagement', 'productivity', 'rating', 'absence']);
const LEVERS = new Set(['salary', 'salaryHike', 'bonus', 'overtime', 'training', 'trainingCost', 'discount', 'unitPrice', 'shipMode', 'priority', 'travel', 'cost', 'shipCost', 'channel']);
const FAIRNESS = new Set(['gender', 'ethnicity', 'marital', 'age']);
const SEGMENTS = new Set(['department', 'role', 'level', 'region', 'market', 'country', 'state', 'city', 'segment', 'category', 'subCategory', 'industry', 'education', 'manager']);
const KEYS = new Set(['employee', 'customer', 'order', 'product', 'company']);

const WHY_HERE: Record<string, string> = {
  attrition: 'records who has left, so the business can see how many go, who goes and why',
  exitDate: 'records when someone left; with the joining date it rebuilds headcount and leavers year by year',
  hireDate: 'records when someone joined; it gives tenure and, with the leaving date, headcount year by year',
  tenure: 'how long someone has been here; early tenure is often when people leave',
  experience: 'total working experience, to separate career stage from time at this company',
  overtime: 'whether someone works extra hours, a common sign of workload pressure',
  satisfaction: 'a survey score of how satisfied people are; low scores often come before leaving',
  engagement: 'how engaged people are; it links wellbeing to performance and retention',
  performance: 'the appraisal result, to judge whether pay, promotion and training reward the right people',
  productivity: 'how much each person produces',
  salary: 'what someone is paid; it is checked for fairness and as a reason to stay or leave',
  salaryHike: 'the last pay rise, to see whether rises follow performance',
  bonus: 'variable pay, to see whether rewards follow results',
  gender: 'lets the business check representation and equal pay; compare groups, never judge one person by it',
  ethnicity: 'lets the business check representation and fairness across groups',
  age: 'career stage; also checked so that no age group is treated unfairly',
  marital: 'life stage, sometimes linked to travel and overtime tolerance',
  education: 'qualification, to see whether pay and roles follow it',
  distance: 'commute length, a practical reason people leave',
  travel: 'how often someone travels for work, a strain that can drive leaving',
  department: 'where someone works, the main way to compare teams',
  role: 'the job someone does, to compare like with like',
  level: 'seniority; pay and promotion are compared within the same level',
  training: 'how much training someone had, to judge whether training pays off',
  trainingCost: 'what training cost, to price its return',
  promotion: 'time since the last promotion; long waits can push people out',
  manager: 'who someone reports to; managers shape retention',
  absence: 'days away from work, a sign of strain or disengagement',
  employee: 'identifies each person; it is counted, never added up',
  sales: 'the money each row brought in; the headline size of the business',
  margin: 'the share of each sale kept as profit',
  profit: 'what is left after costs; the measure of whether sales create value',
  discount: 'the price cut given; heavy discounts are a common cause of losses',
  returns: 'goods sent back, a cost and a sign of quality problems',
  returnRate: 'the share of goods sent back',
  rating: 'how customers rated the product or service',
  channel: 'how the sale was made, to compare routes to market',
  quantity: 'how many units were sold',
  unitPrice: 'the price of one unit; a lever on volume and margin',
  cost: 'what the row cost; with sales it gives profit',
  shipCost: 'what shipping cost; it eats into profit',
  shipMode: 'how the order was shipped; a choice that trades speed for cost',
  priority: 'how urgent the order was; it should match the shipping mode',
  orderDate: 'when the order was placed; it gives trends, seasons and forecasts',
  shipDate: 'when the order left; with the order date it gives days to ship',
  market: 'the market the row belongs to, for comparing where the business sells',
  region: 'the region, for comparing parts of the business',
  country: 'the country, for comparing and mapping markets',
  state: 'the state or province, for a finer geography',
  city: 'the city, for the finest geography',
  segment: 'the kind of customer, for targeting',
  category: 'the product group, for comparing what sells and what pays',
  subCategory: 'the finer product group, where losses usually hide',
  product: 'identifies each product',
  company: 'identifies each company',
  industry: 'the industry, for comparing sectors',
  customer: 'identifies each customer; repeat buying and lifetime value come from it',
  order: 'identifies each order; several rows can share one order',
};

const MONTHS = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
const day = (s: number) => { const p = serialToParts(Math.floor(s)); return `${p.d} ${MONTHS[p.m - 1]} ${p.y}`; };
const words = (name: string) => name.replace(/([a-z])([A-Z])/g, '$1 $2').replace(/[_\-.]+/g, ' ').trim();
const SCORE_NAME = /satisf|rating|score|involvement|balance|engag|likert|survey|nps|feedback|happiness|morale|wellbeing|grade|stars?\b/i;

export interface ColumnReading {
  column: string;
  type: string;
  part: ColumnPart;
  why: string;
  meaning: string;
  blanks: string;
  /** a question this column opens up */
  ask?: string;
}

/** A small whole-number scale (1 to 4, 1 to 5, 0 to 10). */
function scaleOf(c: Col): { lo: number; hi: number } | null {
  if (c.p.type !== 'number' || c.p.binary) return null;
  const lo = c.p.min, hi = c.p.max;
  if (lo === undefined || hi === undefined) return null;
  if (!(Number.isInteger(lo) && Number.isInteger(hi)) || lo < 0 || hi > 10 || hi - lo < (SCORE_NAME.test(words(c.name)) ? 1 : 2) || c.p.distinct > 11) return null;
  return { lo, hi };
}

/** The business idea a column carries (attrition, pay, discount…), read the way the answers read it. */
export function conceptFor(f: Frame, c: Col): string | undefined {
  for (const id of Object.keys(WHY_HERE)) if (f.findAll(id).includes(c)) return id;
  return undefined;
}

/** The part a column plays, from what it holds and the business idea its name carries. */
export function partOf(f: Frame, c: Col): { part: ColumnPart; concept?: string } {
  const p = c.p;
  if (p.role === 'empty' || p.role === 'constant' || p.distinct <= 1) return { part: 'ignore' };
  const concept = conceptFor(f, c);
  // a survey scale is a score even when it measures engagement or satisfaction
  if (scaleOf(c) && SCORE_NAME.test(words(c.name)) && concept !== 'performance' && concept !== 'level') return { part: 'score', concept };
  if (p.role === 'text') return { part: 'text', concept };
  if (p.role === 'date' || p.type === 'date') return { part: 'time', concept };
  if (p.role === 'id' || (p.distinct >= f.n * 0.95 && p.type !== 'number' && f.n > 20)) return { part: 'key', concept };
  if (concept && OUTCOMES.has(concept)) return { part: 'outcome', concept };
  if (concept && FAIRNESS.has(concept)) return { part: 'fairness', concept };
  if (concept && LEVERS.has(concept)) return { part: 'lever', concept };
  if (concept && KEYS.has(concept)) return { part: 'key', concept };
  if (scaleOf(c) && SCORE_NAME.test(words(c.name))) return { part: 'score', concept };
  if (concept && SEGMENTS.has(concept)) return { part: 'segment', concept };
  if (p.role === 'flag') return { part: /churn|cancel|return|default|fraud|defect|complain|late|fail|lost|won|convert|click|claim|readmit|survived|outcome|target|label|result|status/i.test(c.name) ? 'outcome' : 'segment', concept };
  if (p.role === 'category' || p.role === 'bucket' || p.role === 'entity') return { part: p.role === 'entity' && p.distinct > 50 ? 'key' : 'segment', concept };
  if (p.role === 'measure') {
    if (p.kind === 'money' && /revenue|sales|income|amount|value|turnover|profit|gmv/i.test(c.name)) return { part: 'outcome', concept };
    if (/price|cost|spend|budget|discount|rate|hours|headcount|investment|marketing|ads?\b/i.test(c.name)) return { part: 'lever', concept };
    return { part: 'context', concept };
  }
  return { part: 'context', concept };
}

function typeOf(f: Frame, c: Col): string {
  const p = c.p;
  if (p.role === 'empty') return 'Empty';
  if (p.role === 'constant' || p.distinct <= 1) return 'Constant';
  if (p.type === 'date' || p.role === 'date') return 'Date';
  if (p.role === 'flag' || p.binary) return 'Yes / No';
  if (p.role === 'id') return 'Identifier';
  if (p.role === 'text') return 'Free text';
  const sc = scaleOf(c);
  if (p.type === 'number') {
    if (sc && (SCORE_NAME.test(words(c.name)) || /level|grade|tier|band|class|rating/i.test(c.name))) return `Ordered scale ${sc.lo} to ${sc.hi}`;
    if (/\bage\b|^age/i.test(words(c.name))) return 'Number: age in years';
    if (/years?|months?|days?|tenure/i.test(words(c.name)) && p.kind !== 'money') return 'Number: time span';
    const k = p.kind;
    const whole = p.min !== undefined && Number.isInteger(p.min) && Number.isInteger(p.max ?? 0);
    return k === 'money' ? 'Number: money' : k === 'percent' || k === 'rate' ? 'Number: percent or rate' : k === 'duration' ? 'Number: time span' : k === 'year' ? 'Number: year' : k === 'quantity' ? 'Number: count' : whole ? 'Number: whole' : 'Number: decimal';
  }
  return p.distinct <= 30 ? `Category (${p.distinct} values)` : `Name or label (${fmtNum(p.distinct, 0)} different)`;
}

function meaningOf(f: Frame, c: Col, part: ColumnPart): string {
  const p = c.p;
  if (part === 'ignore') return p.role === 'empty' ? 'Blank on every row.' : `Always "${p.top[0]?.label ?? ''}": it is the same on every row, so it cannot explain any difference. Leave it out.`;
  if (p.type === 'date' || p.role === 'date') {
    const v = f.num(c);
    let lo = Infinity, hi = -Infinity;
    for (let i = 0; i < f.n; i++) if (isFinite(v[i])) { if (v[i] < lo) lo = v[i]; if (v[i] > hi) hi = v[i]; }
    if (!isFinite(lo)) return 'Dates.';
    const years = serialToParts(hi).y - serialToParts(lo).y + 1;
    return `From ${day(lo)} to ${day(hi)} (${plural(years, 'calendar year')}).`;
  }
  if (p.role === 'flag' || p.binary) {
    const counts = groupBy(f, c);
    const filled = counts.reduce((s, g) => s + g.idx.length, 0);
    const lead = p.flagValue ?? counts[counts.length - 1]?.label;
    const g = counts.find(x => x.label === lead) ?? counts[counts.length - 1];
    return g ? `"${g.label}" on ${fmtNum(g.idx.length, 0)} of ${fmtNum(filled, 0)} rows (${fmtPct(g.idx.length / filled)}); the rest are ${list(counts.filter(x => x !== g).map(x => `"${x.label}"`).slice(0, 2), 'or')}.` : 'A yes/no marker.';
  }
  if (part === 'key') return `${fmtNum(p.distinct, 0)} different values over ${fmtNum(f.n, 0)} rows${p.distinct === p.filled ? ', one per row: it names the row' : `; about ${fmtNum(p.filled / Math.max(1, p.distinct), 1)} rows each, so several rows belong to one`}. Count it (distinct); never add it up.`;
  if (p.type === 'number') {
    const v = f.num(c);
    const med = median(v);
    const sc = scaleOf(c);
    if (sc && (part === 'score' || /level|grade|tier|band|rating/i.test(c.name))) {
      const share = groupBy(f, c).map(g => `${g.label}: ${fmtPct(g.idx.length / p.filled, 0)}`).sort((a, b) => Number(a.split(':')[0]) - Number(b.split(':')[0]));
      const best = part === 'score' || /rating|grade/i.test(c.name);
      return `A ${sc.lo} to ${sc.hi} scale: ${sc.hi} is the ${best ? 'best (most satisfied, highest rated)' : 'highest level'}, ${sc.lo} the ${best ? 'worst' : 'lowest'}. Average ${fmtNum(p.mean ?? NaN, 2)}. Spread: ${share.join(', ')}. Average it; adding it up means nothing.`;
    }
    const sum = p.agg === 'sum' && (p.kind === 'money' || p.kind === 'quantity' || /amount|sales|revenue|cost|qty|quantit|units|count|hours|profit|spend|value|price|income|salary|pay|budget|volume/i.test(c.name)) && !/years?|age|distance|rating|score|level/i.test(c.name);
    return `From ${fmtNum(p.min ?? NaN)} to ${fmtNum(p.max ?? NaN)}; typical (median) ${fmtNum(med)}, average ${fmtNum(p.mean ?? NaN)}. ${sum ? 'Add it up for totals, and divide totals for rates.' : 'Average it (or take the median); adding it up gives a meaningless number.'}${(p.min ?? 0) < 0 ? ' Below zero is a loss or a fall.' : ''}`;
  }
  if (p.role === 'text') return 'Written notes; read for themes, not counted.';
  const gs = groupBy(f, c);
  const filled = gs.reduce((s, g) => s + g.idx.length, 0);
  const top = gs.slice(0, 4).map(g => `${g.label} (${fmtPct(g.idx.length / filled, 0)})`);
  return `${plural(gs.length, 'group')}: ${list(top)}${gs.length > 4 ? ' and others' : ''}.${gs[0] && gs[0].idx.length / filled > 0.8 ? ' One value dominates, so splits by it compare a big group with small ones.' : ''}`;
}

/** Every column read for type, part, purpose and meaning. */
export function readColumns(f: Frame): ColumnReading[] {
  const cols = f.sheetCols;
  const parts = cols.map(c => ({ c, ...partOf(f, c) }));
  const outcome = parts.filter(x => x.part === 'outcome').sort((x, y) => Number(!(x.c.p.role === 'flag' || x.c.p.binary)) - Number(!(y.c.p.role === 'flag' || y.c.p.binary)))[0]?.c;
  return parts.map(({ c, part, concept }) => {
    const bm = blankMeaningOf(f, c);
    const why = concept && WHY_HERE[concept] ? cap(WHY_HERE[concept]) + '.'
      : part === 'outcome' ? 'The result the business wants to explain or improve.'
      : part === 'lever' ? 'Something the business can change; test it against the outcome before acting on it.'
      : part === 'segment' ? 'A way to split the rows into groups and compare them.'
      : part === 'score' ? 'A rating on a fixed scale; low scores are an early warning.'
      : part === 'time' ? 'Places each row in time, for trends, seasons and cohorts.'
      : part === 'key' ? 'Tells rows (or the things they describe) apart, and links this table to others.'
      : part === 'fairness' ? 'Lets the business check fairness and representation across groups.'
      : part === 'ignore' ? 'Probably left in by the system that exported the data.'
      : part === 'text' ? 'Notes written by people; context behind the numbers.'
      : 'Background about each row; it can explain differences in the outcome.';
    const name = c.name;
    const on = outcome && outcome !== c ? outcome.name : undefined;
    const ask = part === 'outcome' ? `What drives ${name}?`
      : part === 'time' ? (on ? `How has ${on} moved over time by ${name}?` : undefined)
      : part === 'key' || part === 'ignore' || part === 'text' ? undefined
      : on ? `Does ${on} differ by ${name}?` : undefined;
    return {
      column: name, type: typeOf(f, c), part, why, meaning: meaningOf(f, c, part),
      blanks: bm ? `${fmtPct(bm.blanks / Math.max(1, bm.rows), 0)} blank: ${bm.meaning}` : 'none',
      ask,
    };
  });
}

const cap = (s: string) => s.charAt(0).toUpperCase() + s.slice(1);

/** Business questions worth asking of this data, from the ideas its columns carry. */
export function candidateQuestions(f: Frame, readings: ColumnReading[]): string[] {
  const has = (id: string) => !!f.find(id);
  const qs: string[] = [];
  // people
  if (has('attrition') || has('exitDate')) {
    qs.push('What combinations of factors define high-risk attrition segments, and what interventions would help?');
    if (has('hireDate') && has('exitDate')) qs.push('Show attrition counts and rates by year');
  }
  if (f.findAll('satisfaction').length + f.findAll('engagement').length >= 2) qs.push('Build an engagement index, relate it to performance and find long-tenured staff showing signs of quiet quitting');
  if (has('gender') && has('salary')) qs.push('What is the diversity mix across job levels, and is pay equitable across genders for the same performance and role?');
  if (has('performance') && (has('salary') || has('salaryHike'))) qs.push('Which departments have the largest mismatch between performance and rewards such as pay rises and promotion recency?');
  if (has('training') && has('performance')) qs.push('What is the relationship between training and performance, and who has high training but below-average performance?');
  if ((has('attrition') || has('exitDate')) && has('department')) {
    const d = f.find('department')!;
    const top = groupBy(f, d)[0]?.label;
    if (top) qs.push(`If attrition in ${top} rises by 10%, what is the projected headcount and cost impact?`);
  }
  // money
  if (has('profit')) {
    qs.push('Where is the business losing money, and what discount policy should it set?');
    qs.push('Which areas create sales but destroy value?');
  }
  if (has('orderDate') && has('sales')) qs.push('What will sales look like next year, and how reliable is the forecast?');
  if (has('customer') && has('orderDate')) qs.push('Which customers are at risk of lapsing, and what is their lifetime value?');
  if (has('country') || has('market')) qs.push('Which markets should get growth investment and which should be deprioritised?');
  if (has('shipMode')) qs.push('Are orders shipped by the right mode for their priority?');
  // any data: the outcome, what drives it, where it concentrates and what moves with it
  const rank = (r: ColumnReading) => (r.type === 'Yes / No' ? 0 : /money/.test(r.type) ? 1 : 2);
  const outcomes = readings.filter(r => r.part === 'outcome').sort((x, y) => rank(x) - rank(y)).map(r => r.column);
  const segs = readings.filter(r => r.part === 'segment').map(r => r.column);
  const levers = readings.filter(r => (r.part === 'lever' || r.part === 'context' || r.part === 'score') && /^Number|^Ordered/.test(r.type)).map(r => r.column);
  for (const o of outcomes.slice(0, 2)) {
    if (!qs.some(q => q.includes(o))) qs.push(`What drives ${o}?`);
    if (segs[0]) qs.push(`Where does most of the ${o} come from: is it concentrated in a few ${segs[0]} groups?`);
    const lever = levers.find(l => l !== o);
    if (lever) qs.push(`What is the relationship between ${lever} and ${o}?`);
  }
  if (!outcomes.length && segs[0]) {
    const m = f.profile.measures[0]?.name;
    if (m) qs.push(`What drives ${m}?`, `Where does most of the ${m} come from: is it concentrated in a few ${segs[0]} groups?`);
  }
  return [...new Set(qs)].slice(0, 14);
}

export interface BankEntry { question: string; title: string; chart: string; proof: string; headline: string }

/** The data understood, and the business questions it can answer, each run and checked. */
export function dataGuide(f: Frame, question: string, run: (q: string) => Analysis | null): Analysis {
  const readings = readColumns(f);
  const a: Analysis = { intent: 'guide', title: 'Understanding the data', question, table: f.name, headline: '', findings: [], actions: [], tables: [], used: [], gaps: [], assumptions: [] };
  const by = (part: ColumnPart) => readings.filter(r => r.part === part).map(r => r.column);
  const subject = f.profile.subject;
  const outcomes = by('outcome'), levers = by('lever'), segs = [...by('segment'), ...by('fairness')], times = by('time'), keys = by('key'), scores = by('score'), ignore = by('ignore');
  // the bank: each question run now, so only questions with a real answer are offered
  const bank: BankEntry[] = [];
  for (const q of candidateQuestions(f, readings)) {
    let res: Analysis | null = null;
    try { res = run(q); } catch { res = null; }
    if (!res || res.intent === 'guide' || bank.some(b => b.title === res!.title && b.headline === res!.headline)) continue;
    const lead = res.tables.find(t => t.chart && t.rows.length > 1);
    bank.push({ question: q, title: res.title, chart: lead ? `${chartName(lead.chart!.type)}: ${lead.title}` : 'Table', proof: res.proof ? (res.proof.failed ? `${res.proof.failed} did not match` : `${res.proof.passed} checks passed`) : 'n/a', headline: res.headline });
  }
  a.headline = `${f.name} has ${fmtNum(f.n, 0)} rows, each one ${/^[aeiou]/i.test(subject.one) ? 'an' : 'a'} ${subject.one}, and ${readings.length} columns.${outcomes.length ? ` The outcome${outcomes.length === 1 ? '' : 's'} to explain: ${list(outcomes.slice(0, 4))}.` : ''} ${bank.length ? `It can answer ${plural(bank.length, 'business question')} below, each already worked out, checked and given its chart.` : ''}`.trim();
  const line = (label: string, xs: string[], what: string) => { if (xs.length) a.findings.push(`${label} (${xs.length}): ${list(xs.slice(0, 8))}${xs.length > 8 ? ' and more' : ''}. ${what}`); };
  line('Outcomes', outcomes, 'These are the results the business wants to explain or improve; most questions end on one of them.');
  line('Levers', levers, 'Things the business can change. Each is tested against the outcomes before it is recommended.');
  line('Scores', scores, 'Ratings on a fixed scale: averaged, never added up. Which way is better is not assumed; set it under Definitions, or MeeBI asks before calling a value best or worst.');
  line('Segments', segs, 'Ways to split the rows and compare groups. Fairness groups (gender, age, ethnicity) are compared as groups, never used to judge one person.');
  line('Dates', times, 'They place rows in time: trends, years, tenure and cohorts.');
  line('Keys', keys, 'They tell rows apart and link tables; they are counted, never added up.');
  if (ignore.length) a.findings.push(`Leave out ${list(ignore)}: ${ignore.length === 1 ? 'it is' : 'they are'} the same on every row, so ${ignore.length === 1 ? 'it' : 'they'} cannot explain any difference.`);
  // the grain: what one row is
  const id = f.profile.idCol;
  if (id) a.findings.push(id.distinct === f.n ? `${id.name} is different on every row, so it can serve as the key. That alone does not prove each row is one ${subject.one} (a row could be one line of one); confirm what one row is under Definitions before counting rows as ${subject.many}.` : `${id.name} repeats (${fmtNum(id.distinct, 0)} different over ${fmtNum(f.n, 0)} rows), so one ${id.name} can have several rows: count distinct ${id.name} values, not rows.`);
  // what can be built from what is there
  const built: string[] = [];
  if (f.find('hireDate') && f.find('exitDate')) built.push(`headcount, joiners and leavers year by year (from ${f.find('hireDate')!.name} and ${f.find('exitDate')!.name})`);
  if (f.find('profit') && f.find('sales')) built.push(`profit margin (${f.find('profit')!.name} ÷ ${f.find('sales')!.name})`);
  if (f.findAll('satisfaction').length + f.findAll('engagement').length >= 2) built.push(`an engagement index (the average of ${list([...f.findAll('satisfaction'), ...f.findAll('engagement')].slice(0, 4).map(c => c.name))})`);
  if (f.find('orderDate') && f.find('shipDate')) built.push('days to ship');
  if (built.length) a.findings.push(`Worked out from the columns: ${list(built)}.`);
  const blanky = readings.filter(r => r.blanks !== 'none');
  if (blanky.length) a.findings.push(`Blanks: ${list(blanky.slice(0, 4).map(r => `${r.column} (${r.blanks})`))}.`);
  a.tables.push({
    title: 'Data dictionary', headers: ['Column', 'Type', 'Part it plays', 'Why it is in the data', 'What it means', 'Blanks', 'A question it opens'],
    rows: readings.map(r => [r.column, r.type, PART_NAME[r.part], r.why, r.meaning, r.blanks, r.ask ?? ''] as Cell[]),
  });
  if (bank.length) a.tables.push({ title: 'Questions this data can answer', headers: ['Question', 'Answered by', 'Chart', 'Proof', 'Short answer'], rows: bank.map(b => [b.question, b.title, b.chart, b.proof, b.headline]) });
  const counts = (Object.keys(PART_NAME) as ColumnPart[]).map(k => [PART_NAME[k], readings.filter(r => r.part === k).length] as Cell[]).filter(r => (r[1] as number) > 0);
  a.tables.push({ title: 'Columns by the part they play', headers: ['Part', 'Columns'], rows: counts.sort((x, y) => (y[1] as number) - (x[1] as number)), formats: [undefined, '0'], chart: { label: 0, value: 1, type: 'bar', why: 'Ranked bars of how many columns play each part, so the shape of the data shows at a glance.' } });
  a.actions.push(
    outcomes.length ? `Start from the outcome: ${outcomes[0]}. Ask what drives it, then test each lever against it.` : 'Name the result that matters (sales, profit, leaving, a score) so questions have something to explain.',
    'Use the questions in the list: each one has already been worked out on this data, checked a second way, and given the chart that fits it.',
    ...(ignore.length ? [`Hide ${list(ignore.slice(0, 4))} from reports; ${ignore.length === 1 ? 'it adds' : 'they add'} nothing.`] : []),
  );
  a.asks = bank.map(b => b.question);
  a.assumptions.push('Parts are read from each column\'s values and from the business idea its name carries; rename a column to say what it holds if a reading looks wrong.');
  return a;
}

export function chartName(t: string | undefined): string {
  return t === 'line' ? 'Line' : t === 'stacked' ? '100% stacked bar' : t === 'heatmap' ? 'Heatmap' : t === 'scatter' ? 'Scatter' : t === 'diverging' ? 'Bars either side of zero' : t === 'column' ? 'Columns' : 'Ranked bars';
}
