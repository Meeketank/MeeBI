// The words people use for what they want, independent of any dataset: how to aggregate, how to
// split, which way to rank, what kind of chart, which time grain, and the everyday words for the
// usual business ideas ("money", "people", "left"). Column names never appear here: the schema
// linker (schema.ts) matches the rest of a sentence against the open workbook.

import type { Agg, DateLevel } from '../types';

/** Lower-case words of a sentence, keeping numbers, % and short forms with & or / ("R&D", "A/c"). */
export function tokenize(text: string): string[] {
  return text
    .replace(/([a-z])([A-Z])/g, '$1 $2')
    .replace(/[’‘]/g, "'")
    .toLowerCase()
    .replace(/(\d),(\d{3})/g, '$1$2')
    .match(/\d+\.\d+|[a-z0-9]+(?:[&/'][a-z0-9]+)*|%|#|[<>]=?|=/g) ?? [];
}

/** A plain stem: plural and possessive endings off, so "customers'", "customer" and "customers" agree. */
export function stem(w: string): string {
  let s = w.toLowerCase().replace(/'s?$/, '');
  if (s.length > 4 && s.endsWith('ies')) s = s.slice(0, -3) + 'y';
  else if (s.length > 4 && /(?:ch|sh|ss|x)es$/.test(s)) s = s.slice(0, -2);
  else if (s.length > 3 && s.endsWith('s') && !/(?:ss|us|is)$/.test(s)) s = s.slice(0, -1);
  return s;
}

/** Words that carry no meaning about the data. */
export const STOP = new Set(('a an the of in on at to for from by with and or but is are was were be been being do does did done ' +
  'what whats which who whom whose how when where why me my our we us you your i it its this that these those there their they them ' +
  'show tell give get see find list display let can could would will should please pls kindly just also all any some each every per ' +
  'as into than then so about have has had want need like know much many value values data table sheet column columns field fields ' +
  'number numbers figure figures amount amounts here overall altogether whole entire up out make made making me want wanna see look ' +
  'graph chart plot visual visualise visualize draw diagram picture view').split(' '));

/** Words that are about the shape of the answer, not about a column: never matched to the schema. */
export const STRUCTURE = new Set(('by per each every across wise grouped broken split break down breakdown according based ' +
  'top bottom first last highest lowest most least best worst biggest largest smallest greatest maximum minimum max min ' +
  'total sum average avg mean median typical count how many number no distinct unique different ' +
  'chart graph plot visual visualise visualize draw bar bars column line pie donut doughnut table matrix card kpi scatter area ' +
  'monthly yearly annually quarterly weekly daily month year quarter week day trend time over ' +
  'above below over under more less greater fewer than at least most between older younger longer shorter ' +
  'vs versus compare compared share split mix').split(' '));

/** "average", "avg", "mean", "typical" → avg; "total", "sum" → sum; … The first one said wins. */
export const AGG_WORDS: [RegExp, Agg][] = [
  [/^(?:average|avg|mean|typical|typically|usual|usually|normal)$/, 'avg'],
  [/^(?:median|middle|midpoint)$/, 'median'],
  [/^(?:total|sum|tot|overall|altogether|combined|cumulative|aggregate)$/, 'sum'],
  [/^(?:distinct|unique|different)$/, 'countDistinct'],
];

/** Superlatives: direction, and the plain aggregate when there is nothing to rank ("oldest age" is a max). */
export const HIGH = /^(?:most|highest|top|best|biggest|largest|greatest|maximum|max|peak|longest|oldest|busiest|slowest|latest|richest|costliest|priciest|heaviest|strongest|leading|major|no1|more|higher|bigger|larger)$/;
export const LOW = /^(?:least|lowest|bottom|worst|smallest|minimum|min|fewest|shortest|youngest|fastest|quickest|earliest|lightest|quietest|cheapest|poorest|weakest|lightest|less|lower|smaller)$/;
/** Superlatives that also say what is measured: "busiest" ranks by how many, "oldest" by age. */
export const SUPERLATIVE_MEANS: Record<string, { count?: true; concept?: string }> = {
  busiest: { count: true }, quietest: { count: true }, popular: { count: true },
  oldest: { concept: 'age' }, youngest: { concept: 'age' }, richest: { concept: 'money' }, poorest: { concept: 'money' },
  costliest: { concept: 'cost' }, priciest: { concept: 'price' }, cheapest: { concept: 'price' },
  longest: { concept: 'duration' }, shortest: { concept: 'duration' }, slowest: { concept: 'duration' }, fastest: { concept: 'duration' }, quickest: { concept: 'duration' },
  heaviest: { concept: 'weight' }, lightest: { concept: 'weight' }, biggest: {}, largest: {},
};

/** "how many", "number of", "no. of", "count of", "#": counting things. */
export const COUNT_LEAD = /\b(?:how\s+many|number\s+of|no\.?\s+of|num\s+of|count\s+of|count|counts|# of|#|tally\s+of|headcount|head\s+count|quantity\s+of\s+(?=rows|records))\b/;

/** Words that split an answer into groups. "X wise" comes after the group, the rest before. */
export const GROUP_BEFORE = /^(?:by|per|across|vs|versus)$/;
export const GROUP_PHRASES: RegExp[] = [/\bfor\s+(?:each|every)\b/g, /\b(?:broken|split|grouped|segmented|sliced|bucketed)\s+(?:down\s+)?by\b/g, /\bbreak(?:\s+|-)?down\s+(?:of\s+)?(?=\w+\s+by\b)/g, /\baccording\s+to\b/g, /\bbased\s+on\b/g, /\bin\s+each\b/g];

/** Time grains, and the words that mean "over time". */
export const GRAIN_WORDS: [RegExp, DateLevel][] = [
  [/^(?:monthly|month|months|mom|mth|mo|month-wise|monthwise)$/, 'month'],
  [/^(?:yearly|annual|annually|year|years|yoy|yr|yrs|year-wise|yearwise)$/, 'year'],
  [/^(?:quarterly|quarter|quarters|qtr|qoq)$/, 'quarter'],
  [/^(?:daily|day|days|date-wise|daywise|day-wise)$/, 'day'],
];
export const OVER_TIME = /\b(?:over\s+time|trend|trends|trending|time\s+series|timeline|progress(?:ion)?|history|historical)\b/;

/** Chart words. A type said outright wins; otherwise a chart word picks a sensible type. */
export const CHART_TYPES: [RegExp, string][] = [
  [/\b(?:pie)\b/, 'pie'], [/\b(?:donut|doughnut|ring)\b/, 'donut'], [/\b(?:line|lines|trend\s*line)\b(?=.*\b(?:chart|graph|plot)\b)|\bline\s+(?:chart|graph|plot)\b/, 'line'],
  [/\b(?:bar|bars|horizontal)\b/, 'bar'], [/\b(?:column|columns|vertical)\s+(?:chart|graph|plot)\b/, 'column'],
  [/\b(?:card|kpi|scorecard|big\s+number|single\s+number|tile)\b/, 'card'], [/\b(?:table|matrix|grid)\b(?=.*\bof\b|.*\bby\b)|\b(?:table|matrix)\s+(?:of|with|showing)\b/, 'table'],
  [/\b(?:scatter|bubble)\b/, 'scatter'], [/\barea\s+(?:chart|graph)\b/, 'area'], [/\b(?:histogram|distribution)\b/, 'histogram'], [/\btree\s*map\b/, 'treemap'],
];
export const CHART_WORD = /\b(?:chart|charts|graph|graphs|plot|plotted|visual|visualise|visualize|visualisation|visualization|draw|diagram|picture|pie|donut|doughnut|bar\s+graph|kpi\s+card|card\s+for)\b/;

/** Comparisons on numbers: "over 30", "at least 5", "more than 100", "older than 50". */
export const COMPARE: [RegExp, 'gt' | 'gte' | 'lt' | 'lte' | 'eq' | 'neq'][] = [
  [/\b(?:at\s+least|no\s+less\s+than|min(?:imum)?\s+of|>=|≥)\s*$/, 'gte'],
  [/\b(?:at\s+most|no\s+more\s+than|up\s+to|upto|max(?:imum)?\s+of|<=|≤)\s*$/, 'lte'],
  [/\b(?:below|under|less\s+than|fewer\s+than|lower\s+than|smaller\s+than|younger\s+than|shorter\s+than|lighter\s+than|cheaper\s+than|faster\s+than|quicker\s+than|earlier\s+than|before|within|<)\s*$/, 'lt'],
  [/\b(?:above|over|more\s+than|greater\s+than|exceeding|exceeds|after|beyond|[a-z]+er\s+than|>)\s*$/, 'gt'],
  [/\b(?:not|other\s+than|except|excluding|!=|<>)\s*$/, 'neq'],
  [/\b(?:equal\s+to|equals|exactly|=|is)\s*$/, 'eq'],
];
/** Comparison words that also say which column ("older than 50" is about age). */
export const COMPARE_MEANS: Record<string, string> = { older: 'age', younger: 'age', longer: 'duration', shorter: 'duration', slower: 'duration', faster: 'duration', heavier: 'weight', lighter: 'weight', costlier: 'cost', cheaper: 'price', pricier: 'price' };

/**
 * Everyday words for business ideas, used when a sentence names no column outright. Each idea lists
 * the words people say and the words column names use; schema.ts looks for the latter.
 */
export const CONCEPT_WORDS: Record<string, { say: string[]; names: RegExp; kinds?: string[] }> = {
  money: { say: ['money', 'earn', 'earned', 'earns', 'earning', 'make', 'made', 'bring', 'brings', 'brought', 'generate', 'generates', 'generated', 'income', 'takings', 'cash'], names: /revenue|sales|income|fee|amount|price|profit|billing|turnover|gmv|paid|value/i, kinds: ['money'] },
  sales: { say: ['sell', 'sells', 'sold', 'selling', 'sale', 'turnover', 'takings', 'gmv', 'billing', 'billed'], names: /sales|revenue|turnover|gmv|amount/i },
  salary: { say: ['pay', 'pays', 'paid', 'payroll', 'wage', 'wages', 'salary', 'salaries', 'earnings', 'ctc', 'compensation', 'income'], names: /salary|income|pay|wage|ctc|compensation|earning/i },
  cost: { say: ['cost', 'costs', 'spend', 'spent', 'expense', 'expenses', 'costliest'], names: /cost|expense|spend|cogs/i },
  price: { say: ['price', 'prices', 'priciest', 'cheapest', 'expensive', 'cheap'], names: /price|fee|rate|cost/i },
  people: { say: ['people', 'persons', 'person', 'staff', 'employees', 'employee', 'headcount', 'workers', 'worker', 'heads', 'folks'], names: /emp|employee|staff|person|name/i },
  age: { say: ['age', 'old', 'older', 'oldest', 'young', 'younger', 'youngest', 'aged'], names: /\bage\b|^age|age$/i },
  duration: { say: ['wait', 'waiting', 'long', 'longer', 'longest', 'time', 'duration', 'hours', 'minutes', 'days', 'shortest'], names: /wait|minutes|hours|days|duration|time|tenure|resolution/i },
  weight: { say: ['weight', 'weighs', 'heavy', 'heavier', 'heaviest', 'light', 'lighter', 'lightest', 'kg', 'kgs', 'kilos', 'tonnes', 'tons', 'lbs'], names: /weight|\bkg\b|kgs|mass|tonnes?|tons?|lbs?/i },
  units: { say: ['units', 'unit', 'pieces', 'items', 'qty', 'quantity', 'volume'], names: /qty|quantity|units|volume|pieces/i },
  tenure: { say: ['tenure', 'seniority', 'service', 'experience'], names: /tenure|years?\s*at|service|experience/i },
  left: { say: ['left', 'leave', 'leaving', 'quit', 'quitting', 'resigned', 'churn', 'churned', 'attrition', 'exited', 'departed', 'gone'], names: /attrition|left|churn|exit|status|active/i },
};

/** Verbs that hint at a measure ("sold", "earns", "pays"): used only when nothing else names one. */
export const VERB_HINTS = new Set(['sell', 'sells', 'sold', 'selling', 'earn', 'earns', 'earned', 'earning', 'make', 'makes', 'made', 'bring', 'brings', 'brought', 'generate', 'generates', 'generated', 'pay', 'pays', 'paid', 'spend', 'spends', 'spent', 'cost', 'costs', 'billed', 'charge', 'charges', 'charged']);

/** Everyday words for common values: "men" is Male, "women" Female. Matched only to values the data has. */
export const VALUE_SYNONYMS: Record<string, string[]> = {
  men: ['male', 'm'], man: ['male', 'm'], males: ['male'], guys: ['male'], boys: ['male'],
  women: ['female', 'f'], woman: ['female', 'f'], ladies: ['female'], females: ['female'], girls: ['female'],
  yes: ['y', 'true', '1'], no: ['n', 'false', '0'],
};

/** Words naming the rows themselves ("records", "rows", "entries"): counting them counts rows. */
export const ROW_WORDS = new Set(['row', 'rows', 'record', 'records', 'entry', 'entries', 'line', 'lines', 'observation', 'observations', 'transaction', 'transactions']);

/** Data types, as people say them. Several may be offered ("Decimal/Percentage"): the data decides. */
export const TYPE_NAMES: [RegExp, 'date' | 'datetime' | 'decimal' | 'whole' | 'percent' | 'currency' | 'text' | 'bool', string][] = [
  [/^(?:date\s*\/\s*time|datetime|timestamp)$/, 'datetime', 'Date/Time'],
  [/^(?:dates?)$/, 'date', 'Date'],
  [/^(?:fixed\s+decimal(?:\s+number)?|currency|money)$/, 'currency', 'Fixed decimal number'],
  [/^(?:decimals?(?:\s+numbers?)?|float|double|real|numeric)$/, 'decimal', 'Decimal Number'],
  [/^(?:whole(?:\s+numbers?)?|integers?|int(?:64)?|counts?)$/, 'whole', 'Whole Number'],
  [/^(?:percent(?:age)?s?|%)$/, 'percent', 'Percentage'],
  [/^(?:text|string|strings)$/, 'text', 'Text'],
  [/^(?:true\s*\/\s*false|boolean|yes\s*\/\s*no|flag)$/, 'bool', 'True/False'],
];
