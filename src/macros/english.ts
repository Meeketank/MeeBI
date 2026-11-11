import { normalizeLanguage } from '../engine/languageInput';
// Macros written in plain English, fully offline.
//
//   go to sheet a, there is a column "name", add a filter of "raju"
//   and save the results in a new sheet called b
//
// is translated into ordinary macro JavaScript (so it can be read, edited and
// saved like any macro) plus a numbered list of what each step will do.

import type { CondOp } from '../engine/types';
import type { StatFn } from './runtime';
import { matchHeaders, distance, normHeader } from './block';
import { translateFinance } from './finance-english';
import { translateMore, translateBrief } from './more-english';
import { translateExcelTools } from './excel-english';
import { readRowConditions, fixPercents, type ColumnInfo } from '../engine/conditions';
import { isEnglishWord } from '../engine/english';

export interface EnglishStep { say: string; code: string }
export interface EnglishProgram { steps: EnglishStep[]; code: string; problems: string[] }

type Cond = { column: string | null; op: CondOp | 'oneOf' | 'noneOf' | 'any'; value: string; value2?: string; any?: Cond[] };

const J = JSON.stringify;

// ── value placeholders: quoted text is lifted out before matching ───────
const Q = '\u0001';
function liftQuotes(text: string): { text: string; vals: string[] } {
  const vals: string[] = [];
  const t = text.replace(/"([^"]*)"|“([^”]*)”|'([^']*)'|‘([^’]*)’/g, (_m, a, b, c, d) => { vals.push(a ?? b ?? c ?? d ?? ''); return `${Q}${vals.length - 1}${Q}`; });
  return { text: t, vals };
}
const V = `(${Q}\\d+${Q}|[\\w.@%$₹€£#/\\-\u0003]+)`;
/** a value that may be several unquoted words (at the end of a clause) */
const VV = `(${Q}\\d+${Q}|[\\w.@%$₹€£#/\\- \u0003]+?)`;
/** several words that may include quoted values (rows where Name is "Raju") */
const VQ = `((?:${Q}\\d+${Q}|[\\w.@%$₹€£#/\\- \u0003])+?)`;

const OP_WORDS: [RegExp, CondOp][] = [
  [/^(?:is\s+not\s+equal\s+to|not\s+equal\s+to|is\s+not|isn't|isnt|!=|<>|not)\b/, 'neq'],
  [/^(?:does\s+not\s+contain|doesn't\s+contain|not\s+containing|without)\b/, 'notContains'],
  [/^(?:is\s+not\s+(?:empty|blank)|not\s+(?:empty|blank)|is\s+filled|has\s+a\s+value)\b/, 'notBlank'],
  [/^(?:is\s+(?:empty|blank|missing)|(?:empty|blank|missing))\b/, 'blank'],
  [/^(?:is\s+)?(?:greater\s+than\s+or\s+equal\s+to|more\s+than\s+or\s+equal\s+to|at\s+least|>=|≥|no\s+less\s+than)/, 'gte'],
  [/^(?:is\s+)?(?:less\s+than\s+or\s+equal\s+to|at\s+most|<=|≤|no\s+more\s+than|up\s+to)/, 'lte'],
  [/^(?:is\s+)?(?:greater\s+than|more\s+than|bigger\s+than|higher\s+than|larger\s+than|above|over|after|exceeds|>)/, 'gt'],
  [/^(?:is\s+)?(?:less\s+than|smaller\s+than|lower\s+than|fewer\s+than|below|under|before|<)/, 'lt'],
  [/^(?:is\s+)?between\b/, 'between'],
  [/^(?:starts?\s+with|begins?\s+with|starting\s+with|beginning\s+with)\b/, 'begins'],
  [/^(?:ends?\s+with|ending\s+with)\b/, 'ends'],
  [/^(?:contains|containing|includes|including|has|having|like|mentions)\b/, 'contains'],
  [/^(?:is\s+equal\s+to|equal\s+to|equals|equal|is|are|was|=|==|matches|of|as|for|to)(?=\s|$|\u0001)/, 'eq'],
];

const COLORS: Record<string, string> = {
  red: '#fecaca', green: '#bbf7d0', yellow: '#fef08a', blue: '#bfdbfe', orange: '#fed7aa', purple: '#e9d5ff', pink: '#fbcfe8', grey: '#e5e7eb', gray: '#e5e7eb',
};

const OP_SAY: Record<string, string> = {
  eq: 'is', neq: 'is not', has: 'includes', hasNot: "doesn't include", gt: 'is more than', gte: 'is at least', lt: 'is less than', lte: 'is at most', between: 'is between', contains: 'contains',
  notContains: "doesn't contain", begins: 'starts with', ends: 'ends with', blank: 'is empty', notBlank: 'is not empty',
};

// statistics beyond sum / average / count / max / min, longest phrases first
const EXTRA_STAT = String.raw`\d{1,2}(?:st|nd|rd|th)\s+percentile|p\d{1,2}|median|middle\s+value|most\s+common(?:\s+value)?|most\s+frequent(?:\s+value)?|mode|standard\s+deviation|std\s*dev|stdev|variance|spread|distinct\s+count|unique\s+count|count\s+of\s+(?:distinct|unique|different)|number\s+of\s+(?:distinct|unique|different)|how\s+many\s+(?:distinct|unique|different)|range|product|geometric\s+mean`;
// the ones safe to spot anywhere in a free sentence ("product", "mode" and "range" are often column names)
const FREE_STAT = String.raw`\d{1,2}(?:st|nd|rd|th)\s+percentile|median|most\s+common\s+value|standard\s+deviation|variance|number\s+of\s+(?:distinct|unique|different)|how\s+many\s+(?:distinct|unique|different)|geometric\s+mean`;
const STAT_SAY: Partial<Record<string, string>> = {
  median: 'median', mode: 'most common value', stdev: 'standard deviation', stdevp: 'standard deviation', variance: 'variance',
  distinct: 'number of different values', range: 'range (highest minus lowest)', product: 'product', geomean: 'geometric mean',
};
const ordinal = (n: number) => `${n}${n % 100 >= 11 && n % 100 <= 13 ? 'th' : ['th', 'st', 'nd', 'rd'][n % 10] ?? 'th'}`;

export function describeCond(c: Cond): string {
  if (c.op === 'any') return `(${(c.any ?? []).map(describeCond).join(' or ')})`;
  const col = c.column ? `${c.column} ` : 'value ';
  if ((c.op === 'has' || c.op === 'hasNot') && c.value.includes('|')) { const vs = c.value.split('|').map(v => `"${v}"`); return `${col}${OP_SAY[c.op]} ${vs.slice(0, -1).join(', ')} or ${vs[vs.length - 1]}`; }
  if (c.op === 'oneOf' || c.op === 'noneOf') { const vs = c.value.split('|').map(v => `"${v}"`); return `${col}${c.op === 'noneOf' ? 'is not' : 'is'} ${vs.length > 1 ? `${vs.slice(0, -1).join(', ')} or ${vs[vs.length - 1]}` : vs[0]}`; }
  if (c.op === 'blank' || c.op === 'notBlank') return `${col}${OP_SAY[c.op]}`;
  if (c.op === 'between') return `${col}is between ${c.value} and ${c.value2}`;
  if (/^(?:the\s+)?(?:average|avg|mean|median)$/i.test(c.value) && c.op !== 'eq') return `${col}${OP_SAY[c.op]} its ${c.value.replace(/^the\s+/i, '').replace(/^avg$/i, 'average')}`;
  return `${col}${OP_SAY[c.op]} ${/^-?\d+(\.\d+)?$/.test(c.value) ? c.value : `"${c.value}"`}`;
}

// ── forgiving input: typos in command words, filler words, casual phrasing ──

const KEYWORDS = ['filter', 'filters', 'sheet', 'sheets', 'column', 'columns', 'highlight', 'delete', 'remove', 'duplicates', 'duplicate', 'create', 'rename',
  'between', 'contains', 'containing', 'descending', 'ascending', 'called', 'named', 'results', 'result', 'greater', 'smaller', 'equal', 'equals', 'select', 'records',
  'format', 'currency', 'freeze', 'total', 'totals', 'average', 'sort', 'copy', 'save', 'paste', 'where', 'table', 'those', 'these', 'then', 'there', 'should',
  'shall', 'header', 'heading', 'bold', 'chart', 'empty', 'blank', 'unhide', 'hide', 'rows', 'percent', 'number', 'apply', 'keep', 'only', 'show', 'yellow',
  'green', 'orange', 'purple', 'maximum', 'minimum', 'count', 'insert', 'clear', 'value', 'values', 'with', 'into', 'worksheet', 'open', 'switch', 'navigate',
  'move', 'export', 'extract', 'matching', 'filtered', 'first', 'last', 'after', 'before', 'above', 'below', 'more', 'less', 'than', 'which', 'whose', 'name',
  'remove', 'amount', 'highest', 'lowest', 'largest', 'smallest', 'biggest', 'order', 'arrange', 'rank', 'new', 'create', 'blank', 'missing',
  'consider', 'student', 'students', 'marks', 'employee', 'employees', 'person', 'people', 'sum', 'sums', 'calculate', 'write', 'give', 'take'];
const KEYSET = new Set(KEYWORDS);
// everyday words that sit one letter away from a command word ("that" / "than", "them" / "then")
const COMMON = new Set(('that this them they their than then there these those with from into have having has had been were what when will your some each also only like just make want need ' +
  'name same sale sales shoe shot shut sort sorted soft fill film full tell till tile time tiny cell call calls coll hide wide side ride rows rose nose news ' +
  'data date dates done gone open over ever even here here were where while white which whom whose wish word work able also area ones once more most move ' +
  'mode made male mail main many mark mass less loss lost last list late lead left life line link load lock long look love team term test text then thin ' +
  'show slow snow shop stop stay step bold body both cold copy code coat cost total value valid saved sales city type year month week amount status region ' +
  'older newer elder young younger every bottom paint other else tell listing listed lists family families skill skills testing tester testers least either neither excluding except ' ).trim().split(' '));

const MACRO_TYPOS: Record<string, string> = {
  conder: 'consider', condiser: 'consider', cosnider: 'consider', consdier: 'consider', concider: 'consider', consder: 'consider',
  mak: 'make', shet: 'sheet', shett: 'sheet', mrks: 'marks', studnt: 'student', studet: 'student', persn: 'person',
  emplyee: 'employee', emloyee: 'employee', colum: 'column', clumn: 'column', toatl: 'total', calcualte: 'calculate', calulate: 'calculate',
  filte: 'filter', flter: 'filter', fltr: 'filter', hl: 'highlight', hlight: 'highlight',
};

/** Edit distance where swapping two neighbouring letters ("opne", "fliter") counts as one. */
function typoDistance(a: string, b: string): number {
  const d = distance(a, b, 2);
  if (d <= 1 || a.length !== b.length) return d;
  for (let i = 0; i < a.length - 1; i++) {
    if (a[i] !== b[i]) return a[i] === b[i + 1] && a[i + 1] === b[i] && a.slice(i + 2) === b.slice(i + 2) ? 1 : d;
  }
  return d;
}

/** Correct small typos in command words ("fliter" → "filter", "shet" → "sheet"); quoted text and known names are left alone. */
export function fixTypos(text: string, keep: string[] = []): string {
  const protect = new Set(keep.flatMap(k => k.toLowerCase().split(/[^a-z0-9]+/)).filter(Boolean));
  return text.replace(/[A-Za-z]{4,}/g, w => {
    const lw = w.toLowerCase();
    if (MACRO_TYPOS[lw]) return MACRO_TYPOS[lw];
    if (KEYSET.has(lw) || protect.has(lw) || COMMON.has(lw) || isEnglishWord(lw)) return w;
    let best: string | null = null, bd = 9;
    for (const k of KEYWORDS) {
      if (Math.abs(k.length - lw.length) > 2 || (k[0] !== lw[0] && k[1] !== lw[1])) continue;
      const d = typoDistance(lw, k);
      if (d < bd) { bd = d; best = k; }
    }
    return best && bd === 1 ? best : w;
  });
}

/** Rewrites casual phrasing into the forms the step patterns understand. */
function normalise(t: string): string {
  const NAME = `(${Q}\\d+${Q}|[\\w-]+)`;
  let s = t
    .replace(/\bcon(?:d|is)er\b/gi, 'consider')
    .replace(/\bmrks\b/gi, 'marks')
    .replace(/\bstudnts?\b/gi, 'student')
    .replace(/\bemplyees?\b/gi, 'employee')
    // everyday words for the same action
    .replace(/\balphabeti[sz]e\b/gi, 'sort').replace(/\b(?:organi[sz]e|re-?order|sequence)\b/gi, 'sort')
    .replace(/\b(?:from\s+)?(?:highest|largest|biggest|greatest|most|max(?:imum)?|high|big|z)\s+(?:to|-|→)\s+(?:lowest|smallest|least|min(?:imum)?|low|small|a)\b/gi, 'descending')
    .replace(/\b(?:from\s+)?(?:lowest|smallest|least|min(?:imum)?|low|small)\s+(?:to|-|→)\s+(?:highest|largest|biggest|greatest|most|max(?:imum)?|high|big)\b/gi, 'ascending')
    .replace(/\b(?:highest|largest|biggest|greatest|latest|newest|most)\s+(?:first|on\s+top|at\s+the\s+top)\b/gi, 'descending')
    .replace(/\b(?:lowest|smallest|least|earliest)\s+(?:first|on\s+top|at\s+the\s+top)\b/gi, 'ascending')
    .replace(/\b(?:tally(?:\s+up)?|tot\s+up|enumerate)\b/gi, 'count').replace(/\b(?:add\s+up|sum\s+up)\b/gi, 'total')
    .replace(/\b(?:lock|pin|fix|stick|keep)\s+(?:the\s+)?(top\s+row|header(?:\s+row)?|heading(?:\s+row)?|headings|first\s+row)(?:\s+(?:in\s+place|on\s+top|visible|at\s+the\s+top|while\s+scrolling))?/gi, 'freeze the $1')
    .replace(/\b(?:freeze|lock|pin)\s+(?:it|that|them|this)\b/gi, 'freeze the top row')
    .replace(/\bwhich\s+([a-z][\w /-]{0,30}?)\s+(?:has|have|got|is\s+with)\s+the\s+(?:most|highest\s+number\s+of|max(?:imum)?(?:\s+number\s+of)?|largest\s+number\s+of|biggest\s+number\s+of)\s+(?:people|rows|records|entries|employees|items|staff|folks|members|resources|candidates|orders)\b/gi, 'how many rows for each $1')
    .replace(/\b(?:find|get|show|tell\s+me|give\s+me|what\s+is|what's|whats)\s+(?:out\s+)?(?:the\s+)?(?:oldest|longest|largest|greatest|biggest|highest|top|peak|maximum)\s+(?=[a-z])/gi, 'max ')
    .replace(/\b(?:find|get|show|tell\s+me|give\s+me|what\s+is|what's|whats)\s+(?:out\s+)?(?:the\s+)?(?:newest|shortest|smallest|lowest|least|minimum)\s+(?=[a-z])/gi, 'min ')
    .replace(/\bgoto\b/gi, 'go to').replace(/\bgo\s+2\b/gi, 'go to').replace(/\bplz\b|\bpls\b|\bkindly\b/gi, '')
    .replace(/\b(?:can|could|would)\s+you\s+(?:please\s+)?/gi, '').replace(/\bi\s+(?:want|need|would\s+like)\s+(?:you\s+)?to\s+/gi, '').replace(/\blet'?s\s+/gi, '')
    // "… in new sheet and name it b" → "… in a new sheet called b"
    .replace(/\b(in|to|into|on|onto)\s+(?:a\s+|the\s+)?new\s+(sheet|tab|worksheet)\s*(?:,\s*)?(?:and\s+)?(?:then\s+)?(?:name|call|title|label)\s+(?:it|that|this)\s+(?:as\s+)?/gi, '$1 a new $2 called ')
    .replace(/\b(new\s+(?:sheet|tab|worksheet))\s+(?:with\s+(?:the\s+)?)?name\s+(?:as\s+)?(?=\S)/gi, '$1 called ')
    // boundary insertion: "make a new sheet called employees filter ..." -> "... employees then filter ..."
    .replace(new RegExp(`\\b(sheet|tab|worksheet)\\s+(?:called|named|titled|name[d]?\\s+as|as)?\\s*${NAME}\\s+(?=(?:filter|copy|put|save|add|take|consider|sort|delete|highlight|go\\s+to|calculate|write|format|where)\\b)`, 'gi'), '$1 called $2 then ')
    // "filter the name from employee column named ketan" -> "filter employee is \"ketan\""
    .replace(/\bfilter\s+(?:the\s+)?(?:name|value|data|records?|rows?|entries)?\s*(?:from|in|of|on)?\s*(?:the\s+)?([a-z0-9_ -]+?)\s+column\s+(?:named|called|is|=|as)\s+([a-z0-9_ -]+?)(?=\s+(?:and|then|to|into|in|on|with|where|from|for|also|,|\.)|$)/gi, 'filter $1 is "$2"')
    .replace(/\bfilter\s+(?:the\s+)?([a-z0-9_ -]+?)\s+column\s+(?:named|called|is|=|as)\s+([a-z0-9_ -]+?)(?=\s+(?:and|then|to|into|in|on|with|where|from|for|also|,|\.)|$)/gi, 'filter $1 is "$2"')
    // "consider person meeket from student name column" -> "filter student name is \"meeket\""
    .replace(/\bconsider\s+(?:the\s+)?(?:person|student|employee|candidate|client|user)?\s*([a-z0-9_-]+)\s+(?:from|in|on|of)\s+(?:the\s+)?(?:column\s+)?([a-z0-9_ -]+?)(?:\s+column)?(?=\s*(?:[.,;]|\band\b|\bthen\b|$))/gi, 'filter $2 is "$1"')
    .replace(/\s*(?:and\s+)?(?:then\s+)?give\s+(?:that|the)?\s*total\s+value\b/gi, '');

  const studentMatch = /\b(?:filter\s+(?:student|person|employee|name)?\s*(?:name)?\s*is\s*"([a-z0-9_-]+)"|consider\s+(?:person|student|employee)?\s*([a-z0-9_-]+)\b)/i.exec(s);
  const studName = studentMatch ? (studentMatch[1] ?? studentMatch[2]) : null;
  if (studName) {
    s = s.replace(/\b(?:make|create|add|open)\s+(?:a\s+|an\s+)?(?:new\s+)?(?:sheet|tab|worksheet)\s+(?:on|with|using|having|named|called)?\s*(?:the\s+)?(?:name\s+of\s+(?:the\s+)?(?:student|person|employee)|student(?:'s)?\s+name|person(?:'s)?\s+name|employee(?:'s)?\s+name)\b/gi, `make a new sheet called ${studName}`);
  }

  return s
    // "in the 'stock list' sheet, check …" → "go to sheet 'stock list' then check …"
    .replace(new RegExp(`(^|[.;,]\\s*|\\bthen\\s+)(?:in|on|inside|within|from|open|go\\s+to)\\s+(?:the\\s+)?(?!(?:new|another|separate|different|other|same|that|this|it|a|an)\\b)(${Q}\\d+${Q}|[a-z0-9][\\w-]*(?:\\s+[\\w-]+){0,3}?)\\s+(?:sheet|tab(?!le)|worksheet)\\s*,?\\s+(?!then\\b|and\\b|called\\b|named\\b)(?=[a-z])`, 'gi'), '$1go to sheet $2 then ')
    // "in sheet1 highlight …" → "go to sheet1 then highlight …"
    .replace(/(^|[.;,]\s*|\bthen\s+)(?:in|on|inside|within|from)\s+(?:the\s+)?((?:sheet|tab(?!le)|worksheet)\s*[^\s,]+)\s*,?\s+(?!then\b|and\b)(?=[a-z])/gi, '$1go to $2 then ')
    // "in that", "in it", "over there" carry no meaning on their own
    .replace(/(^|[\s,.;])(?:in|on|from)\s+(?:that|it|this|there)\s+(?=(?:filter|keep|show|find|select|get|take|copy|save|put|move|highlight|sort|delete|remove|there)\b)/gi, '$1')
    // one instruction per line stays one instruction per line
    .replace(/[^\S\n]+/g, ' ').replace(/ *\n[\s]*/g, '\n').trim();
}

/** how many of a sheet's values a sentence mentions (to tell which sheet it is about) */
function coverOf(cv: ColumnValues, text: string): number {
  const low = ` ${text.toLowerCase().replace(/[^a-z0-9\- ]+/g, ' ')} `;
  let n = 0;
  for (const x of Object.values(cv)) { if (x.numeric) continue; for (const v of x.values) { const k = v.trim().toLowerCase(); if (k.length >= 2 && low.includes(` ${k} `)) n++; } }
  return n;
}
const escRe = (x: string) => x.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');

/**
 * Everyday wording put the way the steps below read it, from the file's own headings and values:
 * greetings and polite openers dropped, casual verbs ("grab", "dump it in", "ditch") made plain,
 * "east region rows" read as the value East, "corporate guys" as Corporate, "went negative" as below 0,
 * "a fresh tab" as a new sheet, and "any orders that have X, move them to Y" as copy rows where X to Y.
 */
function casual(text: string, valueCols: Map<string, Set<string>>, headers: string[], cv: ColumnValues = {}, vals: string[] = []): string {
  const quote = (v: string) => { vals.push(v); return `${Q}${vals.length - 1}${Q}`; };
  const heads = new Map(headers.map(h => [h.toLowerCase(), h]));
  const numHeads = Object.keys(cv).filter(h => cv[h].numeric && !cv[h].date);
  const dateHead = Object.keys(cv).find(h => cv[h].date);
  // the number that says whether money was made or lost, found from its heading's meaning
  const gainHead = numHeads.find(h => /\b(?:net\s+)?(?:profit|margin|income|gain|earnings?|p\s*&\s*l|pnl|surplus|return)s?\b/i.test(h));
  let s = text
    .replace(/(^|[\n.;!?]\s*)(?:(?:yo|hey|hi|hello|hiya|ok(?:ay)?|so|well|right|alright|um+|uh+|hmm+)\b[\s,!]*)+/gi, '$1')
    .replace(/\bi'?d\s+(?:really\s+)?(?:like|love|want)\s+(?:you\s+)?to\s+/gi, '').replace(/\bi\s+(?:wanna|want\s+to|need\s+to|gotta)\s+/gi, '')
    .replace(/\b(?:do\s+me\s+a\s+favou?r\s+(?:and\s+)?|if\s+you\s+(?:can|could|don'?t\s+mind|would)\b,?\s*|for\s+me\b|please\b|kindly\b|plz\b|pls\b|thanks?(?:\s+you)?\b|cheers\b)/gi, '')
    .replace(/\b(?:can|could|would|will)\s+(?:you|u)\s+(?:please\s+)?(?:go\s+(?:and\s+)?)?/gi, '')
    // casual verbs
    .replace(/\b(?:dump|chuck|stick|shove|throw|stash|plonk|pop|drop)\s+((?:it|them|those|these|that|everything|all\s+of\s+(?:it|them))\s+)?(?=(?:in|into|onto|on|to|over\s+to)\b)/gi, 'copy $1')
    .replace(/\b(?:grab|fish\s+out|scoop\s+up|pull\s+together|round\s+up|collect\s+up)\b/gi, 'copy')
    .replace(/\b(?:ditch|trash|toss|nuke|bin|scrap|throw\s+(?:away|out)|chuck\s+out|wipe)\b(?=\s+(?:the\s+|all\s+|any\s+|every\s+)*(?:rows?|records?|entries|lines|ones|data)\b)/gi, 'delete')
    // "a fresh tab", "a separate sheet": a new sheet
    .replace(/\b(?:brand\s+new|fresh|separate|blank|empty|clean|another)\s+(sheet|tab|worksheet|page)\b/gi, 'new $1')
    // "sort everything by sales": the whole sheet is sorted anyway
    .replace(/\b(sort|arrange|order)\s+(?:everything|it\s+all|all\s+of\s+it|the\s+whole\s+(?:thing|sheet|lot)|the\s+(?:data|sheet|rows|table)|it)\s+(?=by\b)/gi, '$1 ')
    // "went negative", "is in the red": below zero; "turned positive": above zero
    .replace(/\b(?:is|are|was|were|went|goes|go|gone|turned|turns|became|becomes|fell|falls|dropped|drops)\s+(?:into\s+)?(?:negative|below\s+zero|under\s+zero|in\s+the\s+red|in\s+(?:a\s+)?loss|a\s+loss)\b/gi, 'is less than 0')
    .replace(/\b(?:is|are|was|were|went|goes|turned|became|stays?)\s+(?:positive|above\s+zero|over\s+zero|in\s+the\s+(?:black|green)|in\s+profit)\b/gi, 'is more than 0');
  // "loss making orders", "unprofitable deals": rows whose profit is below zero
  if (gainHead) s = s
    .replace(/\b(?:loss[\s-]*making|money[\s-]*losing|losing|unprofitable|loss|negative[\s-]*profit|in[\s-]*loss)\s+((?:[a-z]+\s+){0,1}?(?:orders|rows|records|entries|deals|items|sales|lines|ones|products|transactions|invoices|customers|accounts|data))\b/gi, `$1 where ${gainHead} is less than 0`)
    .replace(/\b(?:profitable|money[\s-]*making|in[\s-]*profit)\s+((?:orders|rows|records|entries|deals|items|sales|lines|ones|products|transactions|invoices|customers|accounts|data))\b/gi, `$1 where ${gainHead} is more than 0`)
    .replace(/\b(?:that|which|who|where)?\s*(?:lost|lose|loses|losing|made\s+a\s+loss|make\s+a\s+loss)\s+(?:money|cash)\b/gi, ` where ${gainHead} is less than 0`)
    .replace(/(?<!(?:called|named|titled|as)\s+)\b(?:the\s+)?(?:losses|loss[\s-]*makers)\b(?!\s+(?:sheet|tab))/gi, `rows where ${gainHead} is less than 0`);
  // "in 2023", "from March 2024", "before 2023": the date column's own dates
  if (dateHead) {
    const MON = ['jan', 'feb', 'mar', 'apr', 'may', 'jun', 'jul', 'aug', 'sep', 'oct', 'nov', 'dec'];
    const iso = (y: number, m: number, d: number) => `${y}-${String(m).padStart(2, '0')}-${String(d).padStart(2, '0')}`;
    const end = (y: number, m: number) => new Date(Date.UTC(y, m, 0)).getUTCDate();
    const monthRe = '(jan(?:uary)?|feb(?:ruary)?|mar(?:ch)?|apr(?:il)?|may|june?|july?|aug(?:ust)?|sep(?:t(?:ember)?)?|oct(?:ober)?|nov(?:ember)?|dec(?:ember)?)';
    const dh = dateHead;
    s = s
      .replace(new RegExp(`\\b(?:in|from|during|for|of|on|dated)\\s+(?:the\\s+month\\s+of\\s+)?${monthRe},?\\s+((?:19|20)\\d\\d)\\b`, 'gi'), (_m, mo: string, y: string) => {
        const m = MON.indexOf(mo.slice(0, 3).toLowerCase()) + 1; return `where ${dh} is between ${quote(iso(+y, m, 1))} and ${quote(iso(+y, m, end(+y, m)))}`; })
      .replace(/\b(?:in|from|during|for|of|dated)\s+(?:the\s+)?(?:year\s+)?((?:19|20)\d\d)\b(?!\s*(?:-|to|and)\s*\d)/gi, (_m, y: string) => `where ${dh} is between ${quote(iso(+y, 1, 1))} and ${quote(iso(+y, 12, 31))}`)
      .replace(/\b(?:before|prior\s+to|earlier\s+than)\s+((?:19|20)\d\d)\b/gi, (_m, y: string) => `where ${dh} is less than ${quote(iso(+y, 1, 1))}`)
      .replace(/\b(?:after|later\s+than)\s+((?:19|20)\d\d)\b/gi, (_m, y: string) => `where ${dh} is more than ${quote(iso(+y, 12, 31))}`)
      .replace(/\b(?:since|from)\s+((?:19|20)\d\d)\s+onwards?\b|\bsince\s+((?:19|20)\d\d)\b/gi, (_m, a: string, b: string) => `where ${dh} is at least ${quote(iso(+(a ?? b), 1, 1))}`)
      .replace(/\bwhere\s+(.+?)\s+where\s+/gi, 'where $1 and ');
  }
  // "a sheet called cat totals": a name of several words stays whole
  const STOP = '(?:then|and|with|where|having|containing|for|by|from|to|in|into|on|showing|keeping|only|just|which|that|filter|copy|put|save|add|take|sort|delete|highlight|go|calculate|write|format|count|make|create|also|please|after|before|so|listing|list|showing|holding|including|of|at|as|if|when|whose|who|but|or)';
  s = s.replace(new RegExp(`\\b((?:sheet|tab|worksheet)\\s+(?:called|named|titled|name[d]?\\s+as))\\s+(?!${Q})([a-z0-9][\\w-]*(?:\\s+(?!${STOP}\\b)[a-z0-9][\\w-]*){1,4})(?=\\s*(?:$|[.,;!?\\n]|\\s${STOP}\\b))`, 'gim'), (_m, lead: string, name: string) => `${lead} ${quote(name)}`);
  // "make a sheet of the orders where profit is less than 0": those rows, copied to a new sheet
  const STAT = /\b(?:count|number|how\s+many|sum|total|average|avg|mean|max|min|highest|lowest|median|per|each|wise|by)\b/i;
  s = s.replace(/^(\s*)(?:make|create|add|open|build|set\s+up|start|prepare|generate)\s+(?:me\s+)?(?:a\s+|an\s+)?(?:new\s+)?(sheet|tab|worksheet)\s+(?:(?:called|named|titled)\s+(\S+)\s+)?(?:containing|with|having|showing|holding|that\s+(?:has|shows)|which\s+(?:has|shows)|of|for)\s+(?!(?:just|only)\b)(.+)$/gim,
    (m, sp: string, kind: string, name: string | undefined, rest: string) => {
      if (STAT.test(rest)) {
        // a number per group: named after what it holds when no name was given
        if (name) return m;
        const title = rest.replace(new RegExp(`${Q}\\d+${Q}`, 'g'), '').replace(/\b(?:the|a|an|of|all)\b/gi, ' ').replace(/\s+/g, ' ').trim().replace(/\b\w/g, c => c.toUpperCase());
        return `${sp}${rest} in a new ${kind} called ${quote(title.slice(0, 31))}`;
      }
      return `${sp}copy ${rest} to a new ${kind} called ${name ?? 'NONAME'}`;
    });
  // "whatever orders have profit more than 100, move them to big wins": copy the rows where it holds there
  s = s.replace(/\b(?:whatever|whichever|any|all|every)\s+(?:of\s+the\s+)?((?:[a-z]+\s+){0,2}?)(?:that|which|who|where)?\s*(?:have|has|had|with|where|whose)\s+(.+?)\s*,?\s+(?:and\s+)?(?:then\s+)?(?:just\s+)?(?:copy|move|put|send|place|transfer|shift|add|paste|bring|take)\s+(?:them|those|these|it|all|those\s+ones|those\s+rows)\s+(?:over\s+)?(?:to|into|in|onto)\s+(?:the\s+)?(.+?)$/gim, (_m, nouns: string, cond: string, dest: string) => {
    const d = dest.replace(/^(?:a|an)\s+/i, '');
    const sheetSaid = /^new\s+(?:sheet|tab|worksheet)\b/i.test(d) ? `a ${d}` : /\b(?:sheet|tab|worksheet)\b/i.test(d) ? d.replace(/^(.+?)\s+(sheet|tab|worksheet)$/i, '$2 called $1') : `sheet called ${d}`;
    return `copy ${nouns}rows where ${cond} to ${sheetSaid}`;
  });
  // "move rows where … to big wins": a sheet, even when the word "sheet" is left out
  s = s.replace(/\b(copy|move|put|send|transfer)\s+(rows?|records?|entries|data)\s+(where|with|whose)\s+(.+?)\s+(?:over\s+)?(?:to|into|onto)\s+(?!(?:a|an|the)?\s*(?:new\s+)?(?:sheet|tab|worksheet)\b)([\w -]+?)\s*$/gim, (_m, v: string, r: string, w: string, cond: string, dest: string) =>
    `${v} ${r} ${w} ${cond} to a sheet called ${dest.replace(/\s+(?:sheet|tab|worksheet)$/i, '')}`);
  // "rows with blank customer", "missing email": the heading those words name is empty
  s = s.replace(/\b(?:blank|empty|missing|no)\s+([a-z][\w]*(?:\s+[a-z][\w]*)?)/gi, (m, w: string) => {
    const ws = w.toLowerCase().split(/\s+/);
    for (const n of [2, 1]) {
      if (ws.length < n) continue;
      const said = ws.slice(0, n).map(singular);
      const hits = headers.filter(h => { const hw = h.toLowerCase().split(/[^a-z0-9]+/).map(singular); return said.every(x => hw.includes(x)); });
      const best = hits.find(h => /\b(?:name|title)\b/i.test(h)) ?? hits[0];
      if (hits.length && best) return `${best} is empty${ws.length > n ? ' ' + w.split(/\s+/).slice(n).join(' ') : ''}`;
    }
    return m;
  });
  // "copy bob ray orders to bob": a name that is not a heading or a value is a sheet
  s = s.replace(/^(\s*(?:copy|move|put|send|transfer|paste)\s+(?!.*\b(?:sheet|tab|worksheet)\b)(?!.*\bwhere\b).+?\s+(?:over\s+)?(?:to|into|onto))\s+(?!(?:a|an|the|new)\b)([a-z0-9][\w-]*(?:\s+[a-z0-9][\w-]*){0,3})\s*$/gim, (m, lead: string, name: string) =>
    heads.has(name.toLowerCase()) || valueCols.has(name.toLowerCase()) ? m : `${lead} a sheet called ${quote(name)}`);
  // a new sheet with no name is named after the first value the sentence picks ("for corporate guys" gives Corporate)
  const firstValue = () => {
    const low = ` ${s.toLowerCase().replace(/[^a-z0-9& -]+/g, ' ')} `;
    let best: { at: number; v: string } | null = null;
    for (const k of valueCols.keys()) { if (k.length < 3) continue; const at = low.indexOf(` ${k} `); if (at >= 0 && (!best || at < best.at)) best = { at, v: k }; }
    return best ? best.v.replace(/\b\w/g, c => c.toUpperCase()) : 'Results';
  };
  // "make a new tab containing just name and sales for corporate": those columns of those rows, copied there
  s = s.replace(/NONAME/g, () => quote(firstValue()));
  s = s.replace(/^(\s*)(?:make|create|add|open|build|set\s+up|start)\s+(?:me\s+)?(?:a\s+|an\s+)?new\s+(sheet|tab|worksheet)\s+(?:(?:called|named|titled)\s+(\S+)\s+)?(?:containing|with|having|showing|holding|that\s+(?:has|shows)|which\s+(?:has|shows)|of)\s+((?:just|only)\b.+)$/gim,
    (_m, sp: string, kind: string, name: string | undefined, rest: string) => `${sp}give me ${rest} in a new ${kind} called ${name ?? firstValue()}`);
  s = s.replace(/\b(in|into|to|onto|on)\s+(?:a\s+)?new\s+(sheet|tab|worksheet)\b(?!\s+(?:called|named|titled|name|as)\b)(?!\s*,?\s*(?:and\s+)?(?:then\s+)?(?:name|call|title|label)\b)(?=\s*(?:[.;!?\n]|$|\band\b|\bthen\b))/gim, (_m, prep: string, kind: string) => `${prep} a new ${kind} called ${firstValue()}`);
  if (!valueCols.size) return s;
  const words = s.split(/(\s+)/);
  // "east region rows": the heading after a value of that heading only says which column the value is in
  // "corporate guys", "furniture stuff": everyday words after a value say nothing more
  const out: string[] = [];
  for (let i = 0; i < words.length; i++) {
    out.push(words[i]);
    if (/^\s+$/.test(words[i])) continue;
    for (let n = 3; n >= 1; n--) {
      const val = words.slice(i - 2 * (n - 1), i + 1).join('').toLowerCase();
      const cols = valueCols.get(val.replace(/[^a-z0-9& -]+/g, ''));
      if (!cols) continue;
      // a sheet's name is kept as written ("a sheet called Java folks")
      if (/^(?:called|named|titled|as|sheet|tab)$/i.test(words[i - 2 * n] ?? '')) break;
      const next = (words[i + 2] ?? '').toLowerCase(), next2 = `${next} ${(words[i + 4] ?? '').toLowerCase()}`;
      const head = [next2, next].find(h => heads.has(h) && cols.has(heads.get(h)!) || [...cols].some(c => c.toLowerCase() === h || singular(c) === singular(h)));
      if (head && !valueCols.has(head)) { words.splice(i + 1, head.split(' ').length * 2); break; }
      if (/^(?:guys|gals|folks|people|lot|crowd|ones|stuff|things|type|types|kind|bunch|team|side|lads|peeps)$/.test(next)) { words.splice(i + 1, 2); break; }
      break;
    }
  }
  return out.join('').replace(/[^\S\n]+/g, ' ');
}

/** One new sheet for each value of a column (or for each value named), copied from the sheet in use, which stays as it is. */
function splitIntoSheets(text: string, cv: ColumnValues, sheetNames: string[]): EnglishProgram | null {
  const t = text.toLowerCase().replace(/\s+/g, ' ').trim().replace(/[.!?]+$/, '');
  const heads = Object.keys(cv);
  const headIn = (w: string) => {
    const said = w.toLowerCase().split(/[^a-z0-9]+/).filter(x => x && !/^(the|a|an|each|every|column|field|wise)$/.test(x)).map(singular);
    if (!said.length) return undefined;
    const hits = heads.filter(h => { const hw = h.toLowerCase().split(/[^a-z0-9]+/).map(singular); return said.every(x => hw.includes(x)); });
    return hits.find(h => !cv[h].numeric) ?? hits[0];
  };
  const SHEETS = '(?:separate|different|individual|their\\s+own|its\\s+own|own|new|multiple|many|\\w+)?\\s*(?:sheets|tabs|worksheets|pages)';
  let head: string | undefined, values: string[] = [];
  let m = new RegExp(`^(?:please\\s+)?(?:split|separate|break|divide|distribute|segregate|spread)\\s+(?:up\\s+|out\\s+)?(?:the\\s+|this\\s+|my\\s+|all\\s+)?(?:data|rows|records|sheet|table|everything|it|orders|entries)?\\s*(?:by|per|on|based\\s+on|according\\s+to|as\\s+per|for\\s+each|into)\\s+(?:each\\s+|every\\s+)?([a-z0-9 _-]+?)(?:\\s+wise)?(?:\\s+(?:in|into|onto|to|across)\\s+(?:a\\s+)?${SHEETS})?$`).exec(t)
    ?? new RegExp(`^(?:please\\s+)?(?:split|separate|break|divide|segregate|distribute)\\s+(?:up\\s+|out\\s+)?(?:the\\s+|this\\s+|my\\s+|all\\s+)?(?:data|rows|records|sheet|table|everything|it|orders|entries)?\\s*([a-z0-9 _]+?)[\\s-]wise(?:\\s+(?:in|into|onto|to|across)\\s+(?:a\\s+)?${SHEETS})?$`).exec(t)
    ?? new RegExp(`^(?:please\\s+)?(?:make|create|give\\s+me|build|put|copy)?\\s*(?:a\\s+|one\\s+|separate\\s+|new\\s+)*(?:sheet|tab|worksheet)s?\\s+(?:for|per)\\s+(?:each|every|all)?\\s*([a-z0-9 _-]+?)$`).exec(t)
    ?? new RegExp(`^(?:please\\s+)?(?:make|create|give\\s+me|build)\\s+(?:separate|different|individual)?\\s*(?:sheets|tabs)\\s+(?:by|per|for\\s+each|for\\s+every|for)\\s+([a-z0-9 _-]+?)$`).exec(t);
  if (m && !/\binto\b/.test(t.slice(0, t.indexOf(m[1]))) || (m && new RegExp(`\\b(?:in|into|onto|to|across)\\s+(?:a\\s+)?${SHEETS}$`).test(t))) {
    head = headIn(m![1]);
    if (head) values = cv[head].values.filter(v => v !== '');
    // "split by region into sheets" said the column; "split corporate and consumer into sheets" said values
    if (!head) m = null;
  }
  if (!head) {
    const mv = new RegExp(`^(?:please\\s+)?(?:split|separate|segregate|divide|put|copy|move)\\s+(?:the\\s+)?(.+?)\\s+(?:rows\\s+|records\\s+|orders\\s+|data\\s+)?(?:in|into|onto|to)\\s+(?:two|three|four|five|\\d+)?\\s*${SHEETS}$`).exec(t);
    if (!mv) return null;
    const items = mv[1].split(/\s*(?:,|\band\b|&|\bor\b)\s*/).map(x => x.trim()).filter(Boolean);
    for (const h of heads) {
      if (cv[h].numeric) continue;
      const have = new Map(cv[h].values.map(v => [v.trim().toLowerCase(), v.trim()]));
      if (items.length >= 2 && items.every(x => have.has(x))) { head = h; values = items.map(x => have.get(x)!); break; }
    }
    if (!head) return null;
  }
  if (!head || !values.length) return null;
  if (values.length > 40) return { steps: [], code: '', problems: [`${head} has ${values.length} different values, too many to make a sheet for each. Pick a column with fewer values, or name the values you want.`] };
  const taken = new Set(sheetNames.map(n => n.toLowerCase()));
  const steps: EnglishStep[] = values.map(v => {
    const name = v.replace(/[\\/?*[\]:]/g, ' ').trim().slice(0, 31) || 'Blank';
    return { say: `Copy rows where ${head} is "${v}" to ${taken.has(name.toLowerCase()) ? `sheet "${name}" (replacing what's there)` : `a new sheet "${name}"`}`, code: `{ const n = sheet.copyRowsTo(${J(name)}, [[${J(head)}, 'eq', ${J(v)}]]); console.log(\`Copied \${n} row\${n === 1 ? '' : 's'} to "${name.replace(/[`$\\]/g, '')}"\`); }` };
  });
  return { steps, code: steps.map(x => x.code).join('\n'), problems: [] };
}

/** a list of values from one column ("Pune and Mumbai", "Pune, Mumbai or Delhi") becomes one "or" list, so "and" doesn't split it into two steps */
const OR = '\u0003';
function joinValueLists(text: string, valueCols: Map<string, Set<string>>): string {
  if (!valueCols.size) return text;
  const w = text.split(' ');
  const at = (i: number): { n: number; cols: Set<string> } | null => {
    for (let n = 3; n >= 1; n--) {
      if (i + n > w.length) continue;
      const k = w.slice(i, i + n).join(' ').replace(/[,.;]$/, '').toLowerCase();
      const cols = valueCols.get(k);
      if (cols) return { n, cols };
    }
    return null;
  };
  const out: string[] = [];
  for (let i = 0; i < w.length;) {
    const a = at(i);
    if (!a) { out.push(w[i]); i++; continue; }
    let words = w.slice(i, i + a.n);
    let j = i + a.n, cols = a.cols;
    for (;;) {
      const comma = /,$/.test(words[words.length - 1]);
      const sep = /^(?:and|or|&|\/)$/i.test(w[j] ?? '') ? 1 : 0;
      // "pune bengaluru and mumbai": values of one column side by side are a list too
      const b = at(j + sep);
      if (!comma && !sep && !b) break;
      const shared = b ? [...cols].filter(c => b.cols.has(c)) : [];
      if (!b || !shared.length) break;
      words[words.length - 1] = words[words.length - 1].replace(/,$/, '');
      words = [...words, OR, ...w.slice(j + sep, j + sep + b.n)];
      cols = new Set(shared);
      j = j + sep + b.n;
    }
    out.push(words.join(' '));
    i = j;
  }
  return out.join(' ');
}

// ── several steps in one sentence ───────────────────────────────────────
/**
 * "… and from that new count sheet wherever the count is greater than 4 make a new sheet called
 * count5 and copy those details there" → "… then go to sheet count then copy rows where the count
 * is greater than 4 to a new sheet called count5".
 */
export function chainPhrasing(text: string): string {
  const NAME = `(${Q}\\d+${Q}|[\\w-]+)`;
  return text
    .replace(/\bwhere\s*ever\b|\bwhereever\b|\bwherevr\b/gi, 'wherever')
    // "from that new count sheet", "using the newly made count tab": a sheet made a moment ago
    .replace(new RegExp(`(?:\\s*,)?\\s+(?:and\\s+)?(?:then\\s+)?(?:from|in|on|using|out\\s+of|inside)\\s+(?:that|this|the|those|these)\\s+(?:(?:new|newly\\s+(?:made|created)|above|same)\\s+)?${NAME}\\s+(?:sheet|tab|worksheet)\\b\\s*,?`, 'gi'), ' then go to sheet $1 then ')
    // "make a new sheet called Y filter X and add all the data of it in the sheet"
    .replace(new RegExp(`\\b(?:make|create|add|open|start)\\s+(?:a\\s+|an\\s+)?(?:new\\s+|another\\s+|separate\\s+)?(?:sheet|tab|worksheet)\\s+(?:called|named|titled|name[d]?\\s+as)?\\s*(?!called\\b|named\\b|titled\\b)${NAME}\\s*,?\\s*(?:then\\s+)?(?:filter|keep|take|where)\\s+(.+?)\\s+(?:and\\s+)?(?:then\\s+)?(?:add|copy|put|paste|save|write|send|bring|fill)\\s+(?:all\\s+|those\\s+|these\\s+|the\\s+|its\\s+|their\\s+)*(?:data|rows?|records?|entries?|details?|results?|ones|items)?(?:\\s+of\\s+it)?\\s+(?:in|into|to|on)\\s+(?:the|that|this)(?:\\s+(?:new\\s+)?(?:sheet|tab|worksheet))?`, 'gi'), 'copy rows where $2 to a new sheet called $1')
    // "wherever X is more than 4 make a new sheet called Y and copy those details there"
    .replace(new RegExp(`\\b(?:wherever|where|whenever|if)\\s+(.+?)\\s*,?\\s+(?:then\\s+)?(?:make|create|add|open|start)\\s+(?:a\\s+|an\\s+)?(?:new\\s+|another\\s+|separate\\s+)?(?:sheet|tab|worksheet)\\s+(?:called|named|titled|name[d]?\\s+as)?\\s*(?!called\\b|named\\b|titled\\b)${NAME}(?:\\s+and\\s+(?:then\\s+)?(?:(?:add|copy|put|paste|move|send|bring|place|save|write|fill)\\s+(?:and\\s+)?)+(?:(?:all|that|those|these|the|its|their|matching|such)\\s+)*(?:details?|rows?|records?|data|entries|ones|results?|lines|items)?(?:\\s+(?:over\\s+there|there|in\\s+it|into\\s+it|to\\s+it|here|in\\s+that|into\\s+that))?)?(?=\\s*(?:[.;!?\\n]|$|then\\b))`, 'gi'), 'copy rows where $1 to a new sheet called $2')
    // "in that sheet", "from the new sheet", "in it": the sheet named last in the sentence
    .replace(/(?:\s*,)?\s+(?:and\s+)?(?:then\s+)?(?:from|in|on|using|out\\s+of|inside)\s+(?:that|this|the\s+(?:new|same|above))\s+(?:new\s+)?(?:sheet|tab|worksheet)\b\s*,?/gi, (x, at: number, all: string) => {
      const named = [...all.slice(0, at).matchAll(new RegExp(`(?:sheet|tab|worksheet)\\s+(?:called|named|titled|name[d]?\\s+as)\\s+${NAME}`, 'gi'))].pop();
      return named ? ` then go to sheet ${named[1]} then ` : x;
    })
    .replace(/\s*\bthen\s+then\b/gi, ' then').replace(/^\s*then\s+/i, '');
}

// ── one number per group, however it is said ─────────────────────────────
const GROUP_STAT = String.raw`how\s+many|count|counts|number\s+of|sum|total|average|avg|mean|maximum|max|highest|minimum|min|lowest`;
/** "copy data in a new sheet called X having …", "… to a new sheet named X": the sheet a grouped table goes to */
const SHEET_TARGET = new RegExp(`(?:^|\\s+)(?:(?:to|in|into|on|onto|as|under)\\s+)?(?:a\\s+|an\\s+|the\\s+)?(?:(?:new|another|separate|different|fresh|blank|seperate)\\s+)*(?:sheet|tab|worksheet)(?![a-z])\\s*(?:(?:called|named|titled|name[d]?\\s+as|with\\s+(?:the\\s+)?name|:)\\s*)?(${Q}\\d+${Q}|[\\w-]+)(?=\\s|$)`, 'i');

const GROUP_STAT_RE = new RegExp(`\\b(?:${GROUP_STAT}|head\\s*counts?|tally)\\b`, 'i');
/** The heading some words are, all of them (filler aside), or null. Text headings only unless `any`. */
function headingFinder(headers: string[], numeric: Set<string>, any = false, statWordsOk = false): (words: string) => string | null {
  const pool = any ? headers : headers.filter(h => !numeric.has(h));
  return (words: string) => {
    const w = words.toLowerCase().replace(/[^a-z0-9 ]+/g, ' ').replace(/\b(?:the|a|an|each|every|all|their|its|respective|column|field|wise|different|corresponding|related|names?\s+of\s+the)\b/g, ' ').replace(/\s+/g, ' ').trim();
    if (!w || (!statWordsOk && GROUP_STAT_RE.test(w))) return null;
    const exact = pool.filter(h => h.trim().toLowerCase() === w);
    if (exact.length === 1) return exact[0];
    let m = matchHeaders(w, pool);
    // "customer" for Customer Name and Customer Success Unit: the thing itself is its name or ID
    if (m.length > 1) { const own = m.filter(h => new RegExp(`^${escRe(w)}s?\\s+(?:name|full\\s+name|title|id|code)$`, 'i').test(h.trim())); if (own.length) m = [own.find(h => /name|title/i.test(h)) ?? own[0]]; }
    const h = m.length === 1 || (m.length > 1 && w.split(' ').length > 1 && normHeader(m[0]) === normHeader(w)) ? m[0] : null;
    // every word said belongs to the heading ("people location" is not Location)
    const hw = h ? h.toLowerCase().split(/[^a-z0-9]+/).filter(Boolean) : [];
    return h && w.split(' ').every(x => hw.some(y => y === x || y.startsWith(x) || x.startsWith(y) || distance(x, y, 1) <= 1)) ? h : null;
  };
}
/** What a count is of: "count of employees", "count the employees", "how many staff", "employee count". */
export function countedNoun(head: string): string | null {
  const n = /\b(?:count|number)\s+of\s+(?:the\s+|all\s+|total\s+)*([a-z][a-z-]+)/i.exec(head)?.[1]
    ?? /\bhow\s+many\s+([a-z][a-z-]+)/i.exec(head)?.[1]
    ?? /\bcount\s+(?:up\s+)?(?:the\s+|all\s+|total\s+)*([a-z][a-z-]+)/i.exec(head)?.[1]
    ?? /\b([a-z][a-z-]+)\s+counts?\b/i.exec(head)?.[1];
  return n && !/^(?:rows?|records?|entries|entry|the|all|data|lines?|items?|values?|times?|each|every|per|of|is|are|where|by|for|in)$/i.test(n) ? n : null;
}
export const plural = (w: string) => (/s$/i.test(w) ? w : /[^aeiou]y$/i.test(w) ? w.slice(0, -1) + 'ies' : w + 's');
const singular = (w: string) => w.toLowerCase().replace(/ies$/, 'y').replace(/(?<!s)s$/, '');

// ── only some columns: "give me just the name and employee code of employees" ──
const PICK = '\u0007';
/**
 * Finds a list of the file's own headings that says which columns to keep ("just the name and
 * employee code", "only Name, Grade columns", "name and code, nothing else"). Each such list
 * leaves a marker at the start of its sentence and is replaced by "rows", so the rest of the
 * sentence (conditions, target sheet) reads as before. No list: nothing changes, all columns stay.
 */
export function pickColumns(text: string, headers: string[]): { text: string; picks: string[][] } {
  const picks: string[][] = [];
  if (!headers.length) return { text, picks };
  const heading = headingFinder(headers, new Set(), true, true);
  const VERB = '(?:give(?:\\s+me)?|show(?:\\s+me)?|get(?:\\s+me)?|copy|bring|put|extract|keep|take|list|pull(?:\\s+out)?|display|fetch|select|pick|send|move|paste|save|add|write|with|containing|having|showing|including|holding|want|need)';
  const STOP = '(?=\\s+(?:columns?\\s+|fields?\\s+|details?\\s+)?(?:of|for|from|in|inside|where|whose|who|which|that|to|into|on|onto|nothing\\s+else|and\\s+nothing|only|alone|but|then|if|when)\\b|\\s*[,.;!?]?\\s*$)';
  const re = new RegExp(`\\b${VERB}\\s+(?:me\\s+)?((?:(?:just|only|solely|simply|merely|the|their|its|columns?|fields?)\\s+)*)(.+?)${STOP}`, 'gi');
  const parts = text.split(/((?:[.;!?](?=\s|$)|\n)+|\s+then\s+)/i);
  for (let pi = 0; pi < parts.length; pi += 2) {
    const sentence = parts[pi];
    if (!sentence || !/\S/.test(sentence)) continue;
    // the thing the rows are ("of employees"), to tell "name" (Employee Name) from Customer Name
    const noun = /\bof\s+(?:the\s+|all\s+|those\s+|these\s+)?([a-z]+)/i.exec(sentence)?.[1];
    const resolve = (item: string): string | null => {
      const w = item.replace(/\b(?:the|their|its|his|her|columns?|fields?|details?|values?)\b/gi, ' ').replace(/\s+/g, ' ').trim();
      if (!w) return null;
      const own = noun && !/^(?:rows?|records?|data)$/i.test(noun) ? heading(`${noun.toLowerCase().replace(/ies$/, 'y').replace(/(?<!s)s$/, '')} ${w}`) : null;
      const one = w.split(' ').map(x => x.replace(/ies$/i, 'y').replace(/(?<![su])s$/i, '')).join(' ');
      return own ?? heading(w) ?? (one !== w ? heading(one) : null);
    };
    let out = sentence, done = false;
    for (const m of sentence.matchAll(re)) {
      if (done) break;
      const lead = m[1] ?? '';
      const items = m[2].split(/\s*(?:,|\band\b|&|\/|\bplus\b|\bas\s+well\s+as\b)\s*/i).map(x => x.trim()).filter(Boolean);
      if (!items.length || items.some(x => x.includes(Q) || /\d/.test(x))) continue;
      const cols = items.map(resolve);
      if (cols.some(c => !c)) continue;
      const after = sentence.slice((m.index ?? 0) + m[0].length);
      const said = /\b(?:just|only|solely|simply|merely|columns?|fields?)\b/i.test(lead) || /^\s*(?:columns?|fields?)?\s*(?:only|alone|and\s+nothing\s+else|nothing\s+else)\b/i.test(after) || /\bnothing\s+else\b|\bonly\b/i.test(sentence);
      // a single heading after "with" is a condition ("with category technical"), not a pick
      if (!said && (cols.length < 2 || /^(?:with|containing|having|including|holding)$/i.test(m[0].trim().split(/\s+/)[0]))) continue;
      picks.push([...new Set(cols as string[])]);
      const start = (m.index ?? 0) + m[0].length - m[2].length - lead.length;
      const rest = after.replace(/^\s*(?:columns?|fields?)\b/i, '').replace(/^\s*(?:,\s*)?(?:only|alone|and\s+nothing\s+else|nothing\s+else|but\s+nothing\s+else)\b/i, '');
      out = `${PICK}${picks.length - 1}${PICK} ${sentence.slice(0, start)}rows${rest}`.replace(/\s*,?\s*\b(?:and\s+)?nothing\s+else\b/gi, '').replace(/\s+/g, ' ');
      done = true;
    }
    parts[pi] = out;
  }
  return { text: parts.join(''), picks };
}

/**
 * A grouped count said over several clauses, in any order:
 *   "count the employees per customer and save this in a new sheet called 'count', add column
 *    Customer Success Unit as per customer name. Then, pull the customers with more than 4
 *    employees and put them in another sheet called 'count5'"
 * becomes
 *   "count of employees per Customer Name into a new sheet called count with extra columns
 *    Customer Success Unit then go to sheet count then copy rows where Count of Employees is more
 *    than 4 to a new sheet called count5".
 * Only rewrites when a clause is a number per one of the file's own headings.
 */
export function groupFlow(text: string, headers: string[], numeric: Set<string> = new Set()): string {
  if (!headers.length || !GROUP_STAT_RE.test(text)) return text;
  const textHeading = headingFinder(headers, numeric), anyHeading = headingFinder(headers, numeric, true);
  const NAME = `(${Q}\\d+${Q}|[\\w-]+)`;
  const SHEET = `(?:a\\s+|an\\s+|the\\s+)?(?:(?:new|another|separate|different|fresh|blank|second|other)\\s+)*(?:sheet|tab|worksheet)\\s*(?:(?:called|named|titled|name[d]?\\s+as|with\\s+(?:the\\s+)?name)\\s+)?${NAME}`;
  const IT = `(?:(?:this|that|it|them|these|those|the|all|result|results|data|table|output|summary|counts?|list|rows?|records?|ones|details?|customers?|same)\\s+)*`;
  const saveRe = new RegExp(`^(?:(?:also|then|and|please)\\s+)*(?:save|store|put|copy|paste|write|move|send|keep|place|output|dump|export|transfer|add|show|bring)\\s+${IT}(?:in|into|to|on|onto|as|under)\\s+${SHEET}\\s*$`, 'i');
  const AGAINST = '(?:as\\s+per|per|for\\s+each|for\\s+every|against(?:\\s+each)?|by|according\\s+to|from|based\\s+on|of|for|next\\s+to|beside|alongside|matching|with)';
  const addRe = new RegExp(`^(?:(?:also|then|and|please)\\s+)*(?:add|include|insert|append|show|bring|put|attach|pull\\s+in|get|with|plus)\\s+(?:(?:a|an|the|new|one|more|extra|another|its|their)\\s+)*(?:(?:columns?|cols?|fields?)\\s+)?(?:(?:name[ds]?|called|for|of|with|showing)\\s+)?(.+?)(?:\\s+(?:columns?|fields?))?(?:\\s+${AGAINST}\\s+(?:the\\s+|each\\s+|every\\s+)*(.+?))?(?:\\s+(?:too|also|as\\s+well))?\\s*$`, 'i');
  const pickRe = /^(?:(?:also|then|and|please|now)\s+)*(?:pull|get|take|extract|find|select|pick|filter|keep|list|show|copy|bring|fetch|grab|move|put)\s+(?:out\s+)?(?:only\s+)?(?:all\s+)?(?:the\s+|those\s+|these\s+)?(?:[a-z]+\s+){0,2}?(?:with|having|where|whose|that\s+have|which\s+have|who\s+have|that\s+has|which\s+has|who\s+has)\s+(.+?)\s*$/i;
  const CMP = '(more\\s+than|greater\\s+than|over|above|at\\s+least|less\\s+than|fewer\\s+than|under|below|at\\s+most|exactly|equal\\s+to|>=|<=|>|<|=)';
  const out: string[] = [];
  for (const sentence of text.split(/(\n)/)) {
    if (sentence === '\n') { out.push(sentence); continue; }
    const pieces = sentence.split(/\s*[.;!?](?=\s|$)\s*|\s*,\s*|\s+(?:and\s+)?then\s*,?\s+|\s+and\s+(?=(?:then\s+)?(?:also\s+)?(?:save|store|put|copy|paste|write|move|send|keep|place|output|dump|export|add|include|insert|append|attach|show|bring|pull|get|take|extract|make|create|filter|select|pick|list|fetch|grab)\b)/i).map(x => x.trim()).filter(Boolean);
    if (pieces.length < 2) { out.push(sentence); continue; }
    let group: { at: number; stat: string; by: string; target: string | null; extra: string[]; noun: string | null } | null = null;
    const res: string[] = [];
    let used = false;
    for (let i = 0; i < pieces.length; i++) {
      let piece = pieces[i].replace(/^(?:then|and|also|now|next|after\s+that|afterwards|finally)\s*,?\s+/i, '');
      // the sheet named inside the counting clause: "make a new sheet called count with employee count per customer"
      let inTarget: string | null = null;
      if (!group && GROUP_STAT_RE.test(piece)) {
        const tm = new RegExp(`(?:^|\\s+)(?:(?:make|create|add|build|prepare|generate|start|open|in|into|to|on|onto|under)\\s+)+${SHEET}(?:\\s+(?:with|having|containing|showing|holding|listing|of|for|that\\s+has|which\\s+has))?(?=\\s|$)`, 'i').exec(piece);
        if (tm) { inTarget = tm[1]; piece = `${piece.slice(0, tm.index)} ${piece.slice(tm.index + tm[0].length)}`.replace(/\s+/g, ' ').trim(); }
        // "for every customer name count the employees": the group said first
        const lead = /^(?:per|for\s+each|for\s+every|in\s+each|by|across)\s+(.+)$/i.exec(piece);
        if (lead) {
          const ws = lead[1].split(/\s+/);
          for (let k = Math.min(4, ws.length - 1); k >= 1; k--) {
            const rest = ws.slice(k).join(' ');
            if (GROUP_STAT_RE.test(rest) && textHeading(ws.slice(0, k).join(' '))) { piece = `${rest} per ${ws.slice(0, k).join(' ')}`; break; }
          }
        }
      }
      // a number per heading: "count the employees per customer", "employee count customer wise"
      const g = /^(.*?\b(?:how\s+many|count|counts|number\s+of|sum|total|average|avg|mean|maximum|max|minimum|min|head\s*counts?)\b.*?)\s+(?:per|by|for\s+each|for\s+every|in\s+each|as\s+per|according\s+to|grouped\s+by|based\s+on|across)\s+(?:the\s+|each\s+)*(.+?)(?:\s+wise)?$/i.exec(piece)
        ?? /^(.*?\b(?:count|counts|number\s+of|head\s*counts?)\b.*?)\s+(.+?)\s*-?\s*wise$/i.exec(piece);
      const gBy = g ? textHeading(g[2]) : null;
      if (g && gBy && !group) {
        group = { at: res.length, stat: g[1].replace(/^(?:please\s+)?(?:first\s+)?/i, ''), by: gBy, target: inTarget, extra: [], noun: countedNoun(g[1]) };
        res.push('');
        used = true;
        continue;
      }
      if (group) {
        // "save this in a new sheet called count"
        const sv = saveRe.exec(piece);
        if (sv && !group.target) { group.target = sv[1]; used = true; continue; }
        // "add column Customer Success Unit as per customer name"
        const ad = addRe.exec(piece);
        const col = ad ? anyHeading(ad[1].replace(/\b(?:name|named|called)\b/gi, ' ')) : null;
        if (ad && col && col !== group.by && (!ad[2] || textHeading(ad[2]) === group.by || /^(?:it|that|them|each|every|customer|row|one)$/i.test(ad[2].trim()))) { group.extra.push(col); used = true; continue; }
        // "pull the customers with more than 4 employees and put them in another sheet called count5"
        const pk = pickRe.exec(piece);
        const next = pieces[i + 1] ? saveRe.exec(pieces[i + 1].replace(/^(?:then|and|also)\s+/i, '')) : null;
        if (pk && group.target) {
          const valueHead = group.noun ? `Count of ${plural(group.noun).replace(/^./, x => x.toUpperCase())}` : null;
          const own = new RegExp(`\\s+(?:to|into|in|onto|on)\\s+${SHEET}\\s*$`, 'i').exec(pk[1]);
          let cond = (own ? pk[1].slice(0, own.index) : pk[1]).replace(/\s+(?:in|on|from)\s+(?:the\s+)?(?:new\s+|that\s+|this\s+)?(?:sheet|tab)\b.*$/i, '');
          const c1 = new RegExp(`^${CMP}\\s+(\\d+(?:\\.\\d+)?)\\s+([a-z]+)$`, 'i').exec(cond);
          if (c1 && valueHead && (singular(c1[3]) === singular(group.noun!) || /^(?:count|counts|people|members|staff|heads?)$/i.test(c1[3]))) cond = `${valueHead} is ${c1[1]} ${c1[2]}`;
          const tg = next ? next[1] : own?.[1];
          if (!/^go\s+to\s+sheet\b/i.test(res[res.length - 1] ?? '')) res.push(`go to sheet ${group.target}`);
          res.push(tg ? `copy rows where ${cond} to a new sheet called ${tg}` : `filter rows where ${cond}`);
          if (next) i++;
          used = true;
          continue;
        }
      }
      res.push(pieces[i].replace(/^(?:then|and|also|now|next|after\s+that|afterwards|finally)\s*,?\s+/i, ''));
    }
    if (!used || !group) { out.push(sentence); continue; }
    const noun = group.noun ? ` of ${plural(group.noun)}` : '';
    const stat = /^\s*(?:count|counts|how\s+many|number\s+of|head\s*counts?)\b/i.test(group.stat) || /\bcount\b/i.test(group.stat) && !/\b(?:sum|total|average|avg|mean|max|min)\b/i.test(group.stat) ? `count${noun}` : group.stat;
    res[group.at] = `${stat} per ${group.by}${group.target ? ` into a new sheet called ${group.target}` : ''}${group.extra.length ? ` with extra columns ${group.extra.join(` ${OR} `)}` : ''}`;
    out.push(res.filter(Boolean).join(' then ') + (/[.!?]\s*$/.test(sentence) ? '.' : ''));
  }
  return out.join('');
}

/**
 * Rewrites the many ways of asking for a number per group into "count of employees per
 * Customer Name": "as per", "according to", "customer wise", "group by X and count",
 * "customer name and count of employees", "count of employees with customer name".
 * A sheet named for the result is kept as "into a new sheet called X" at the end.
 * Only rewrites when one of the file's own text headings is the group; everything else is left alone.
 */
export function groupPhrasing(text: string, headers: string[], numeric: Set<string> = new Set()): string {
  if (!headers.length) return text;
  const statRe = GROUP_STAT_RE;
  const headingOf = headingFinder(headers, numeric);
  const one = (s: string): string => {
    if (!statRe.test(s)) return s;
    let t = ` ${s.trim()} `;
    // the sheet the result goes to, put back at the end once the rest is read
    let target: string | null = null;
    const tm = /\b(?:new|another|separate|different|fresh|blank|seperate)\b|\b(?:called|named|titled)\b/i.test(t) ? SHEET_TARGET.exec(t) : null;
    if (tm && !statRe.test(tm[1]) || (tm && tm[1].includes(Q))) { target = tm![1]; t = ` ${t.slice(0, tm!.index)} ${t.slice(tm!.index + tm![0].length)} `; }
    else if (tm && /^(?:count|counts|total|sum)$/i.test(tm[1]) && /\b(?:called|named|titled)\b/i.test(tm[0])) { target = tm[1]; t = ` ${t.slice(0, tm.index)} ${t.slice(tm.index + tm[0].length)} `; }
    t = t
      .replace(/\bhead\s*counts?\b/gi, 'count of people')
      .replace(/\b(?:according\s+to|as\s+per|based\s+on|on\s+the\s+basis\s+of|grouped\s+(?:by|on)|group(?:ed)?\s+(?:by|on)|with\s+respect\s+to|w\.?r\.?t\.?|categori[sz]ed\s+by|segregated\s+by|separated\s+by|split\s+(?:up\s+)?by|broken\s+(?:down\s+)?by|break\s*down\s+by|under\s+each|against\s+each|for\s+all|for\s+every|for\s+each|in\s+each|across\s+(?:all\s+)?(?:the\s+)?)\b/gi, ' per ')
      // "count where count of employees …": the first word only says what is wanted
      .replace(new RegExp(`^\\s*(?:${GROUP_STAT})\\s+(?:where|of|is|for)?\\s*(?=(?:the\\s+)?(?:${GROUP_STAT})\\b)`, 'i'), ' ')
      // what the result is made from, said before it ("copy data having …", "show me a table with …")
      .replace(/^\s*(?:please\s+)?(?:(?:copy|put|paste|write|save|send|place|move|store|show|give|list|display|make|create|build|prepare|generate|get|add|bring|fill|insert|output|calculate|find)\s+(?:me\s+|us\s+)?)?(?:(?:the|this|that|all|data|results?|output|table|summary|report|it|a|an|sheet|tab)\s+)*(?:having|containing|with|showing|that\s+has|which\s+has|holding|including|listing|of|for)\s+(?=.*\b(?:count|number|how|sum|total|average|avg|mean|max|min|highest|lowest)\b)/i, ' ');
    // "employee count customer name wise", "customer wise count"
    const wm = /\s*-?\s*\bwise\b/i.exec(t);
    if (wm) {
      const before = t.slice(0, wm.index).trim().split(/\s+/);
      for (let k = Math.min(4, before.length); k >= 1; k--) {
        const ws = before.slice(-k).join(' ');
        const h = statRe.test(ws) ? null : headingOf(ws);
        if (h) { t = ` ${before.slice(0, -k).join(' ')} ${t.slice(wm.index + wm[0].length)} per ${h} `; break; }
      }
    }
    // "per customer name and count employees" (from "group by …")
    t = t.replace(/^\s*per\s+(.+?)\s+(?:and|then|,|&)\s+(.+)$/i, (x, g: string, rest: string) => (headingOf(g) && statRe.test(rest) ? ` ${rest} per ${headingOf(g)} ` : x));
    // "customer name and count of employees", "count of employees with customer name"
    if (!/\bper\b|\bby\b|\beach\b/i.test(t)) {
      const parts = t.split(/\s+(?:and|with|along\s*with|alongside|next\s+to|against|vs\.?|versus|plus|&|,)\s+|\s*,\s*/i).map(x => x.trim()).filter(Boolean);
      if (parts.length === 2) {
        const [a, b] = parts;
        const ha = statRe.test(a) ? null : headingOf(a), hb = statRe.test(b) ? null : headingOf(b);
        if (ha && statRe.test(b)) t = ` ${b} per ${ha} `;
        else if (hb && statRe.test(a)) t = ` ${a} per ${hb} `;
      }
    }
    const grouped = new RegExp(`\\b(?:${GROUP_STAT}|people)\\b.*\\b(?:per|by)\\s+\\S`, 'i').test(t);
    if (!grouped) return s;
    return `${t.replace(/\s+/g, ' ').trim()}${target ? ` into a new sheet called ${target}` : ''}`;
  };
  return text.split(/((?:[.;!?](?=\s|$)|\n|\s+then\s+)+)/i).map((x, i) => (i % 2 ? x : one(x))).join('');
}

/** Splits text into clauses at sentence breaks, "then", "and", commas, and before "go to" (outside quotes). */
function clauses(text: string): string[] {
  let t = text.replace(/(\b(?:sum|total)\s+(?:of\s+)?(?:values?\s+of\s+)?)([^.\n]+)/gi, (all) => all.replace(/,/g, ' \u0004 '));
  t = t.replace(/\band\s+(?:in\s+)?next\s+column\b/gi, '\u0002 next column');
  // keep "between 10 and 20" together
  t = t.replace(/\bbetween\s+(\S+)\s+and\s+(\S+)/gi, 'between $1 \u0002 $2');
  t = t.replace(/\s+(?=(?:go|goto|switch|jump|navigate)\s+(?:to|there|into)\b)/gi, ' \n ');
  t = t.replace(/\s+(?=(?:then|after\s+that|afterwards|next(?!\s+(?:column|row|cell|sheet|tab))|finally)\b)/gi, ' \n ');
  // a new instruction often starts without any punctuation
  t = t.replace(/\s+(?=there\s+(?:shall|should|will|would|must|may|is|are)\b)/gi, ' \n ');
  t = t.replace(/\s+(?=(?:add|apply|put|set)\s+(?:an?\s+|the\s+)?filter\b)/gi, ' \n ');
  t = t.replace(/\s+(?=(?:save|copy|export|paste|move|send)\s+(?:the\s+|these\s+|those\s+|all\s+|matching\s+|filtered\s+)*(?:results?|rows|data|output|matches|records|entries|it|them)\b)/gi, ' \n ');
  const parts = t.split(/\n|[.;!]\s|[.;!]$|,(?![^\u0001]*\u0001\s*\d)|\s+and\s+(?:then\s+)?|\s+&\s+/i);
  return parts
    .map(p => p.replace(/\u0004/g, ',').replace(/\u0002/g, 'and').replace(/^\s*(?:and|then|after\s+that|afterwards|next|finally|also|please|now|ok|okay|,)\s+/i, '').replace(/^\s*(?:and|then|also|please)\s+/i, '').trim())
    .filter(p => p && !/^(?:and|then|please|ok|okay|thanks?|thank you)$/i.test(p));
}

/**
 * Splits text into whole instructions: at sentence breaks and "then", and at "and" or a comma
 * only when a new action follows. "the primary and secondary skills are both testing,
 * excluding QE++" stays one instruction, so its conditions are read together.
 */
function instructions(text: string): string[] {
  const ACT = '(?:go|goto|switch|navigate|sort|arrange|highlight|colou?r|copy|save|paste|export|freeze|bold|format|rename|hide|unhide|count|filter|create|make|put|move|send|then|add|apply|insert|clear|set|show|keep|calculate|find|what|how|take|write|consider|delete|remove)';
  let t = text.replace(/(\b(?:sum|total)\s+(?:of\s+)?(?:values?\s+of\s+)?)([^.\n]+)/gi, (all) => all.replace(/,/g, ' \u0004 '));
  t = t.replace(/\band\s+(?:in\s+)?next\s+column\b/gi, '\u0002 next column');
  t = t.replace(/\bbetween\s+(\S+)\s+and\s+(\S+)/gi, 'between $1 \u0002 $2');
  t = t.replace(/\s*(?:,\s*)?\b(?:and\s+)?(?:then|after\s+that|afterwards|next(?!\s+(?:column|row|cell|sheet|tab))|finally)\b\s*/gi, '\n');
  t = t.replace(new RegExp(`\\s*(?:,\\s*and|,|\\band)\\s+(?=(?:also\\s+|please\\s+)?${ACT}\\b)`, 'gi'), '\n');
  return t.split(/\n|[.;!](?=\s|$)/).map(x => x.replace(/\u0004/g, ',').replace(/\u0002/g, 'and').trim()).filter(Boolean);
}

/** "the client name column to Xoriant" → "client name is Xoriant" */
function tidyCond(body: string): string {
  return body
    .replace(/^(?:the\s+)?(?:name|value|entry|data|row)\s+(?:from|in|of|on)\s+(?:the\s+)?(?:column\s+)?(.+?)\s+(?:column\s+)?(?:named|called|is|=|as|to)\s+/i, '$1 is ')
    .replace(/^(?:on|in)\s+(?:the\s+)?(?:column\s+)?(.+?)\s+(?:column\s+)?(?:to|for|by|with|=|as)\s+/i, '$1 is ')
    .replace(/^(?:the\s+)?(.+?)\s+column\s+(?:named|called|to|for|by|with|=|as|is|on)\s+/i, '$1 is ')
    .replace(/^(?:the\s+)?column\s+(.+?)\s+(?:named|called|to|for|by|with|=|as|on)\s+/i, '$1 is ');
}

/** Translate English instructions to a macro. `sheetNames` lets it confirm sheet names. */
/** What each column of a sheet holds (for understanding values people type, like "Pune" or "non-billable"). */
export interface ColumnValues { [heading: string]: { values: string[]; numeric: boolean; items?: string[]; date?: boolean } }

export function translateEnglish(input: string, sheetNames: string[] = [], headersOf: (sheet: string | null) => string[] = () => [], valuesOf: (sheet: string | null) => ColumnValues = () => ({})): EnglishProgram {
  input = normalizeLanguage(input);
  // a data preparation brief (Power Query and Data view steps, then DAX definitions)
  const brief = translateBrief(input);
  if (brief) return brief;
  // "create a measure for revenue year to date": the data model writes the DAX
  const ms = /^\s*(?:please\s+)?(?:create|add|make|build|write|new|give me)\s+(?:me\s+)?(?:a\s+|an\s+)?(?:new\s+)?(?:dax\s+)?measure\b\s*(?:for|of|that\s+shows|showing|to\s+show|which\s+shows|with|:)?\s*(.+?)\s*$/i.exec(input.replace(/\s+/g, ' '));
  if (ms && ms[1].length > 1) {
    const what = ms[1].replace(/[.?!]+$/, '');
    const code = `wb.addMeasureFromWords(${J(what)});`;
    return { steps: [{ say: `Create a measure for ${what}`, code }], code, problems: [] };
  }
  // Goal Seek, Solver, data tables, scenarios, statement formats, templates…
  const fin = translateFinance(input);
  if (fin) return fin;
  // automations, hierarchies, roles, field parameters, the help centre, the tour…
  const more = translateMore(input);
  if (more) return more;
  // group/outline, table Total Row, Watch Window, Evaluate Formula
  const xl = translateExcelTools(input);
  if (xl) return xl;
  // sheets this macro makes (a grouped table) answer for their own headings, so a later step can filter them
  const made = new Map<string, ColumnValues>();
  const baseHeaders = headersOf, baseValues = valuesOf;
  headersOf = n => { const m = n ? made.get(n.toLowerCase()) : undefined; return m ? Object.keys(m) : baseHeaders(n); };
  valuesOf = n => (n ? made.get(n.toLowerCase()) : undefined) ?? baseValues(n);
  const lifted = liftQuotes(input.replace(/\r/g, ''));
  const vals = lifted.vals;
  const allHeaders = [...new Set([...sheetNames.flatMap(n => headersOf(n)), ...headersOf(null)])];
  // every value in the data, and the columns it is in ("pune" → Location)
  const valueCols = new Map<string, Set<string>>();
  const valueCase = new Map<string, string>();      // "pune" → "Pune", as the data writes it
  for (const cv of [valuesOf(null), ...sheetNames.map(n => valuesOf(n))]) for (const [h, x] of Object.entries(cv)) {
    if (x.numeric) continue;
    for (const v of x.values) { const k = v.trim().toLowerCase(); if (!k || k.length > 40) continue; (valueCols.get(k) ?? valueCols.set(k, new Set()).get(k)!).add(h); if (!valueCase.has(k)) valueCase.set(k, v.trim()); }
  }
  // "non billable" or "nonbillable" is the data's "Non-Billable"
  let spaced = lifted.text;
  for (const k of valueCols.keys()) {
    if (!/[-/]/.test(k) || k.length < 4) continue;
    const re = new RegExp(`(?<![\\w-])${k.split(/[-/]/).map(escRe).join('[\\s/-]?')}(?![\\w-])`, 'gi');
    spaced = spaced.replace(re, k);
  }
  const numericHeads = new Set<string>();
  for (const cv of [valuesOf(null), ...sheetNames.map(n => valuesOf(n))]) for (const [h, x] of Object.entries(cv)) if (x.numeric) numericHeads.add(h);
  // "split the data by region into sheets", "one tab per category", "separate corporate and consumer into two sheets"
  const split = splitIntoSheets(lifted.text, valuesOf(null), sheetNames);
  if (split) return split;
  const picked = pickColumns(groupPhrasing(groupFlow(chainPhrasing(joinValueLists(normalise(casual(fixTypos(spaced, [...sheetNames, ...allHeaders, ...valueCols.keys()]), valueCols, allHeaders, { ...Object.assign({}, ...sheetNames.map(n => valuesOf(n))), ...valuesOf(null) }, vals)), valueCols)), allHeaders, numericHeads), allHeaders, numericHeads), allHeaders);
  const text = picked.text;
  const val = (s: string | undefined) => {
    if (s === undefined) return '';
    const m = new RegExp(`^${Q}(\\d+)${Q}$`).exec(s.trim());
    return m ? vals[+m[1]] : s.trim().replace(/^(?:the|a|an)\s+/i, '');
  };
  const steps: EnglishStep[] = [];
  const problems: string[] = [];
  const sheets = new Set(sheetNames.map(n => n.toLowerCase()));
  let column: string | null = null;
  let filters: Cond[] = [];
  let sheetName: string | null = null;
  let lastCreated: string | null = null;
  let clauseSheet: string | null = null;     // the sheet in use when the current instruction started
  let lastPersonVal: string | null = null;
  /** a grouped table now lives on sheet `tg`: later steps can go there and filter its two columns */
  const madeTable = (tg: string, by: string, valueHead: string, extra: string[] = []) => {
    const here = sheetValues();
    made.set(tg.toLowerCase(), { [by]: { values: here[by]?.values ?? [], numeric: false }, [valueHead]: { values: [], numeric: true }, ...Object.fromEntries(extra.map(x => [x, here[x] ?? { values: [], numeric: false }])) });
    if (!sheetNames.some(n => n.toLowerCase() === tg.toLowerCase())) sheetNames = [...sheetNames, tg];
    sheets.add(tg.toLowerCase());
  };
  // the last number-per-group table, so "copy it to a new sheet called X" can put it there
  type GroupTable = { by: string; col: string | null; fn: StatFn; conds: Cond[]; valueHead: string; shownWhat: string; extra: string[] };
  let lastGroup: (GroupTable & { at: number }) | null = null;
  /** the step that writes a grouped table to sheet `tg` */
  const groupSheetStep = (tg: string, g: GroupTable): EnglishStep => ({
    say: `Make ${sheets.has(tg.toLowerCase()) ? `sheet "${tg}" (replacing what's there)` : `a new sheet "${tg}"`} with the ${g.shownWhat}: columns ${[g.by, g.valueHead, ...g.extra].slice(0, -1).join(', ')} and ${[g.by, g.valueHead, ...g.extra].slice(-1)[0]}`,
    code: `{ const n = sheet.statByTo(${J(tg)}, ${J(g.by)}, ${J(g.col ?? '')}, ${J(g.fn)}, ${condList(g.conds)}, ${J(g.valueHead)}${g.extra.length ? `, ${J(g.extra)}` : ''}); console.log(\`Wrote \${n} row\${n === 1 ? '' : 's'} to "${tg.replace(/[`$\\]/g, '')}"\`); wb.sheet(${J(tg)}).activate(); }`,
  });

  const knownHeaders = () => headersOf(sheetName);
  const flat = (x: string) => x.toLowerCase().replace(/[^a-z0-9]+/g, '');
  const sheetExpr = (name: string) => {
    const exact = sheetNames.find(n => n.toLowerCase() === name.toLowerCase())
      ?? sheetNames.find(n => flat(n) === flat(name))
      ?? (/^\d+$/.test(name.trim()) ? sheetNames.find(n => flat(n) === 'sheet' + name.trim()) : undefined)
      ?? sheetNames.find(n => flat(n) === flat(name.replace(/\b(sheet|tab)\b/gi, '')));
    return exact ?? name;
  };
  const isSheet = (name: string) => sheetNames.some(n => n.toLowerCase() === sheetExpr(name).toLowerCase());
  /** a column someone named loosely ("name" while talking about "Department Name") */
  const columnFor = (said: string | null): string | null => {
    if (!said) return column;
    const generic = /^(it|that|this|value|values|column|field|data|those|these|them)$/i.test(said.trim());
    if (generic && column) return column;
    if (column && said.trim().length >= 3) {
      const ctxWords = column.toLowerCase().split(/[^a-z0-9]+/);
      if (said.toLowerCase().split(/[^a-z0-9]+/).filter(Boolean).every(w => ctxWords.includes(w))) return column;
    }
    const hs = knownHeaders();
    if (hs.length) { const m = matchHeaders(said, hs); if (m.length === 1) return m[0]; }
    return said;
  };

  /** "name is raju" / "amount > 100" / "raju" (value only) */
  const parseCond = (s: string, allowBare: boolean): Cond | null => {
    let rest = s.trim().replace(/^(?:where|with|whose|if|when|that|which|for\s+rows\s+where|rows\s+where|only\s+rows\s+where|to\s+show)\s+/i, '').replace(/^(?:the\s+)?(?:column|field)\s+/i, '');
    // a known heading of several words first ("client name is Xoriant", "criticality is critical")
    const hs = knownHeaders();
    if (hs.length) {
      const ws = rest.split(' ');
      for (let k = Math.min(4, ws.length - 1); k >= 1; k--) {
        const said = ws.slice(0, k).join(' ');
        if (said.includes(Q)) continue;
        const hit = matchHeaders(said, hs);
        if (hit.length !== 1 && !hs.some(h => h.toLowerCase() === said.toLowerCase())) continue;
        const after = ws.slice(k).join(' ').replace(/^column\s+/i, '');
        for (const [re, op] of OP_WORDS) {
          const m = re.exec(after);
          if (!m || (op === 'eq' && /^(?:of|as|for|to)$/i.test(m[0].trim()))) continue;
          const tail = after.slice(m[0].length).trim();
          const colName = hs.find(h => h.toLowerCase() === said.toLowerCase()) ?? hit[0];
          if (op === 'blank' || op === 'notBlank') return { column: colName, op, value: '' };
          if (op === 'between') { const b = new RegExp(`^${V}\\s+(?:and|to|-)\\s+${V}`).exec(tail); if (b) return { column: colName, op, value: val(b[1]), value2: val(b[2]) }; continue; }
          const vm = new RegExp(`^${VV}\\s*$`).exec(tail);
          if (vm) return { column: colName, op, value: val(vm[1]) };
        }
      }
    }
    // "<column> <op> <value>"
    const colM = new RegExp(`^${V}\\s+`).exec(rest);
    if (colM) {
      const after = rest.slice(colM[0].length);
      for (const [re, op] of OP_WORDS) {
        const m = re.exec(after);
        if (!m) continue;
        if (op === 'eq' && /^(?:of|as|for|to)$/i.test(m[0].trim())) continue;
        const tail = after.slice(m[0].length).trim();
        if (op === 'blank' || op === 'notBlank') return { column: val(colM[1]), op, value: '' };
        if (op === 'between') {
          const b = new RegExp(`^${V}\\s+(?:and|to|-)\\s+${V}`).exec(tail);
          if (b) return { column: val(colM[1]), op, value: val(b[1]), value2: val(b[2]) };
          continue;
        }
        const vm = new RegExp(`^${VV}\\s*$`).exec(tail);
        if (vm) return { column: val(colM[1]), op, value: val(vm[1]) };
      }
    }
    // "<op> <value>" with the column from context: "greater than 100"
    for (const [re, op] of OP_WORDS) {
      const m = re.exec(rest);
      if (!m || (op === 'eq' && !/^(?:is|equals?|=|==)/i.test(m[0]))) continue;
      const tail = rest.slice(m[0].length).trim();
      const vm = new RegExp(`^${VV}(?:\\s+(?:on|in|for|from)\\s+(?:the\\s+)?(?:column\\s+)?${V})?\\s*$`).exec(tail);
      if (vm) return { column: vm[2] ? val(vm[2]) : null, op, value: val(vm[1]) };
    }
    if (!allowBare) return null;
    // value only: "of raju", "raju on column name"
    rest = rest.replace(/^(?:of|for|by|on|to|with|=|as|showing|only)\s+/i, '');
    const bare = new RegExp(`^${VV}(?:\\s+(?:on|in|for|from|under)\\s+(?:the\\s+)?(?:column|field)?\\s*${V}(?:\\s+column)?)?\\s*$`).exec(rest);
    if (bare && bare[1].trim()) {
      if (!bare[2]) {
        // "name raju": the first words are a known column heading
        const words = bare[1].trim();
        const hit = knownHeaders().filter(h => words.toLowerCase().startsWith(h.toLowerCase() + ' ')).sort((a, b) => b.length - a.length)[0];
        if (hit) return { column: hit, op: 'eq', value: val(words.slice(hit.length + 1)) };
        // "IT department", "in lead status": the value, then its column heading
        const hs2 = knownHeaders();
        const ws = words.replace(/^(?:in|from|of|with|having)\s+/i, '').split(' ');
        for (let k = Math.min(3, ws.length - 1); k >= 1 && hs2.length; k--) {
          const colWords = ws.slice(-k).join(' ');
          if (colWords.includes(Q)) continue;
          const m2 = matchHeaders(colWords, hs2);
          if (m2.length === 1 && m2[0].toLowerCase().split(/\s+/).length <= k + 1) return { column: m2[0], op: 'eq', value: val(ws.slice(0, -k).join(' ')) };
        }
      }
      return { column: bare[2] ? val(bare[2]) : null, op: 'eq', value: val(bare[1]) };
    }
    return null;
  };

  const condArgs = (c: Cond) => {
    const col = c.column ? J(c.column) : `sheet.columnWithValue(${J(c.value)})`;
    return `${col}, ${J(c.op)}, ${J(c.value)}${c.value2 !== undefined ? `, ${J(c.value2)}` : ''}`;
  };
  const condItem = (c: Cond): string => (c.op === 'any' ? `{ any: ${condList(c.any ?? [])} }` : `[${c.column ? J(c.column) : `sheet.columnWithValue(${J(c.value)})`}, ${J(c.op)}, ${J(c.value)}${c.value2 !== undefined ? `, ${J(c.value2)}` : ''}]`);
  const condList = (cs: Cond[]): string => `[${cs.map(condItem).join(', ')}]`;
  const withColumn = (c0: Cond): Cond => {
    const c = { ...c0, column: columnFor(c0.column) };
    // "Pune or Mumbai" / "Pune, Mumbai" → any of these values
    if ((c.op === 'eq' || c.op === 'neq') && new RegExp(`${OR}|\\s+or\\s+`).test(c.value)) {
      const vs = c.value.split(new RegExp(`\\s*(?:${OR}|\\bor\\b|,)\\s*`)).map(x => x.trim()).filter(Boolean);
      if (vs.length > 1) return { ...c, op: c.op === 'eq' ? 'oneOf' : 'noneOf', value: vs.join('|') };
    }
    return c;
  };

  // ── understanding free sentences from the data itself ──
  // "show me only pune rows", "critical ones from mumbai", "older than 60 days", "above 90 aging"
  const sheetValues = () => valuesOf(sheetName);
  const indexOf = () => {
    const idx = new Map<string, string[]>();
    for (const [h, x] of Object.entries(sheetValues())) {
      if (x.numeric) continue;
      for (const v of x.values) { const k = v.trim().toLowerCase(); if (k) (idx.get(k) ?? idx.set(k, []).get(k)!).push(h); }
    }
    return idx;
  };
  const numericCols = () => Object.entries(sheetValues()).filter(([, x]) => x.numeric).map(([h]) => h);
  const FILLER = new Set('a an the all any every each only just me us my our i we you show give get find list see display want need would like please rows row records record entries entry data lines items ones one those these them that this which who whose where with having has have are is was were be of for from in on at to by and or then also some please kindly can could will should shall there their its it what how many much sheet table'.split(' '));
  const NUM_OPS: [RegExp, CondOp][] = [
    [/^(?:at\s+least|minimum(?:\s+of)?|min(?:\s+of)?|not\s+less\s+than|>=|≥)$/, 'gte'],
    [/^(?:at\s+most|maximum(?:\s+of)?|max(?:\s+of)?|not\s+more\s+than|up\s+to|<=|≤)$/, 'lte'],
    [/^(?:above|over|more\s+than|greater\s+than|bigger\s+than|higher\s+than|larger\s+than|exceeding|exceeds?|older\s+than|longer\s+than|later\s+than|after|>)$/, 'gt'],
    [/^(?:below|under|less\s+than|fewer\s+than|lower\s+than|smaller\s+than|younger\s+than|newer\s+than|shorter\s+than|earlier\s+than|before|within|<)$/, 'lt'],
    [/^(?:exactly|equal\s+to|equals?|=|is|are|was)$/, 'eq'],
  ];
  const NUM_OP_RE = '(at\\s+least|at\\s+most|minimum(?:\\s+of)?|maximum(?:\\s+of)?|not\\s+(?:less|more)\\s+than|up\\s+to|above|over|(?:more|greater|bigger|higher|larger|less|fewer|lower|smaller|older|younger|newer|longer|shorter|later|earlier)\\s+than|exceeding|exceeds?|after|before|within|below|under|exactly|equal\\s+to|equals?|>=|<=|≥|≤|>|<|=|is|are|was)';
  /** the number column a phrase talks about ("aging", "days", "older") */
  const numColumnFor = (words: string, hint: string): string | null => {
    const nums = numericCols();
    if (!nums.length) return column && !words ? column : null;
    if (words.trim()) {
      const m = matchHeaders(words.trim(), nums); if (m.length) return m[0];
      // "employees with experience" → Experience (Yrs): try the words one by one, nearest first
      for (const w of words.trim().split(/\s+/).reverse()) { if (w.length < 3 || FILLER.has(w.toLowerCase())) continue; const m1 = matchHeaders(w, nums); if (m1.length === 1) return m1[0]; }
    }
    if (/\b(?:days?|old|older|newer|younger|aging|ageing|age|weeks?|pending|open\s+for)\b/i.test(hint)) {
      const d = nums.find(h => /aging|ageing|\bage\b|days|duration|tat|delay|elapsed|pending/i.test(h));
      if (d) return d;
    }
    if (column && nums.includes(column)) return column;
    return nums.length === 1 ? nums[0] : null;
  };
  /** Conditions found in free text: numbers with comparisons, then values from the data. */
  const condsFromText = (raw: string, negate = false): Cond[] => {
    const out: Cond[] = [];
    let t = ' ' + raw.replace(new RegExp(`${Q}(\\d+)${Q}`, 'g'), (_x, i) => vals[+i]).replace(/[,;]+/g, ' ').replace(/\s+/g, ' ').trim() + ' ';
    // between N and M
    t = t.replace(new RegExp(`\\s((?:[a-z][\\w-]*\\s+){0,3}?)(?:is\\s+|are\\s+)?between\\s+(-?[\\d.,]+)\\s+(?:and|to|-|${OR})\\s+(-?[\\d.,]+)\\s*((?:[a-z][\\w-]*\\s*){0,3})`, 'gi'), (all, before: string, a: string, b: string, after: string) => {
      const col = numColumnFor(before.replace(/\b(?:is|are|with|where|whose|having)\b/gi, '').trim(), all) ?? numColumnFor(after.trim(), all);
      if (!col) return all;
      out.push({ column: col, op: 'between', value: a.replace(/,/g, ''), value2: b.replace(/,/g, '') });
      return ' ';
    });
    // "aging above 90", "above 90 aging", "older than 60 days", "more than 5 units"
    t = t.replace(new RegExp(`\\s((?:[a-z][\\w-]*\\s+){0,3}?)(?:is\\s+|are\\s+|was\\s+|of\\s+)?${NUM_OP_RE}\\s*(-?[\\d][\\d.,]*)(?![\\w\\-/:])(?:\\s*(%|percent|days?|weeks?|months?|years?|hours?|hrs?)(?![a-z]))?((?:\\s+[a-z][\\w-]*){0,3})`, 'gi'), (all, before: string, opw: string, n: string, unit: string | undefined, after: string) => {
      const op = NUM_OPS.find(([re]) => re.test(opw.toLowerCase().replace(/\s+/g, ' ')))?.[1] ?? 'eq';
      const beforeCol = before.replace(/\b(?:where|whose|with|having|rows?|the|is|are|all|any|show|me|only|everything|anything|that|which|items?|ones?)\b/gi, ' ').trim();
      let col: string | null = null;
      let rest = after;
      // a heading named right after the number wins ("over 10000 revenue")
      const aw = after.trim().split(/\s+/).filter(Boolean);
      for (let k = Math.min(3, aw.length); k >= 1 && !col; k--) { const h = numericCols().find(x => normHeader(x) === normHeader(aw.slice(0, k).join(' '))); if (h) { col = h; rest = ' ' + aw.slice(k).join(' '); } }
      if (!col && beforeCol) col = numColumnFor(beforeCol, all);
      if (!col && after.trim()) {
        const ws = after.trim().split(/\s+/);
        for (let k = Math.min(3, ws.length); k >= 1 && !col; k--) { const c = numColumnFor(ws.slice(0, k).join(' '), ''); if (c && matchHeaders(ws.slice(0, k).join(' '), numericCols()).length) { col = c; rest = ' ' + ws.slice(k).join(' '); } }
      }
      col = col ?? numColumnFor('', `${all} ${unit ?? ''}`);
      if (!col) return all;
      let v = n.replace(/,/g, '');
      if (unit && /%|percent/.test(unit) && Number(v) > 1) {
        const vs = sheetValues()[col]?.values ?? [];
        if (vs.length && vs.every(x => Math.abs(Number(x)) <= 1.5)) v = String(Number(v) / 100);
      }
      out.push({ column: col, op: /younger|newer/i.test(opw) ? 'lt' : /older/i.test(opw) ? 'gt' : op, value: v });
      return ` ${rest} `;
    });
    // values from the data, longest phrase first, with "not / except / other than" in front turning them around
    const idx = indexOf();
    const headers = knownHeaders();
    const mentioned = (h: string) => h.toLowerCase().split(/[^a-z0-9]+/).filter(w => w.length > 2).some(w => new RegExp(`\\b${w}`, 'i').test(t));
    const ws = t.trim().split(' ').filter(Boolean);
    const found: { col: string; value: string; neg: boolean }[] = [];
    for (let i = 0; i < ws.length;) {
      let hit: { n: number; value: string; cols: string[] } | null = null;
      for (let n = Math.min(5, ws.length - i); n >= 1 && !hit; n--) {
        const phrase = ws.slice(i, i + n).join(' ');
        const key = phrase.replace(/^["'(]+|["'.)?!]+$/g, '').toLowerCase();
        if (n === 1 && FILLER.has(key) && !(phrase.length >= 2 && phrase === phrase.toUpperCase() && /[A-Z]/.test(phrase))) continue;   // "it" is filler, "IT" a department
        const cols = idx.get(key);
        if (cols) hit = { n, value: key, cols };
      }
      if (!hit) { i++; continue; }
      const prev = ws.slice(Math.max(0, i - 3), i).join(' ').toLowerCase().replace(/(?:\s+(?:the|those|these|all|any|of))+$/, '');
      const neg = negate !== /\b(?:not|except|excluding|exclude|without|other\s+than|but|no|minus|apart\s+from)$/.test(prev);   // a "not" in front turns it around
      const pick = hit.cols.find(mentioned) ?? hit.cols.find(c => headers.includes(c)) ?? hit.cols[0];
      const orig = sheetValues()[pick]?.values.find(v => v.trim().toLowerCase() === hit!.value) ?? hit.value;
      found.push({ col: pick, value: orig, neg });
      i += hit.n;
    }
    // yes/no columns named by their heading: "returned orders", "inactive employees", "not paid"
    const YES = /^(?:yes|y|true|1)$/i, NO = /^(?:no|n|false|0)$/i;
    for (const [h, x] of Object.entries(sheetValues())) {
      if (found.some(f => f.col === h) || x.values.length > 2 || !x.values.length) continue;
      const yes = x.values.find(v => YES.test(v.trim())), no = x.values.find(v => NO.test(v.trim()));
      if (!yes && !no) continue;
      const word = h.trim().toLowerCase().replace(/[^a-z0-9 ]+/g, ' ').trim();
      if (!word || word.length < 3 || word.split(' ').length > 2) continue;
      const m = new RegExp(`(?:^|\\s)(not\\s+|non-?\\s*|un|in)?${word.replace(/\s+/g, '\\s+')}(?:\\s|$)`, 'i').exec(t);
      if (!m) continue;
      const negated = !!m[1] !== negate;
      const v = negated ? (no ?? yes!) : (yes ?? no!);
      const op = negated && !no ? 'neq' : 'eq';
      found.push({ col: h, value: v, neg: op === 'neq' });
    }
    // several values of one column are "any of"
    const byCol = new Map<string, { vals: string[]; neg: boolean }>();
    for (const f of found) { const g = byCol.get(f.col) ?? byCol.set(f.col, { vals: [], neg: f.neg }).get(f.col)!; if (!g.vals.includes(f.value)) g.vals.push(f.value); g.neg = g.neg && f.neg; }
    for (const [col, g] of byCol) {
      // TRUE / FALSE cells compare as text through "one of"
      if (g.vals.length === 1 && !/^(?:true|false)$/i.test(g.vals[0])) out.push({ column: col, op: g.neg ? 'neq' : 'eq', value: g.vals[0] });
      else out.push({ column: col, op: g.neg ? 'noneOf' : 'oneOf', value: g.vals.join('|') });
    }
    return out;
  };
  /** the heading a free sentence names (for "average aging", "sort by client") */
  const headerIn = (raw: string, numericOnly = false): string | null => {
    const hs = numericOnly ? numericCols() : knownHeaders();
    if (!hs.length) return null;
    const ws = raw.toLowerCase().replace(/[^a-z0-9 ]+/g, ' ').split(/\s+/).filter(w => w && !FILLER.has(w));
    for (let n = Math.min(4, ws.length); n >= 1; n--) for (let i = 0; i + n <= ws.length; i++) {
      const m = matchHeaders(ws.slice(i, i + n).join(' '), hs);
      if (m.length === 1 || (m.length && n > 1)) return m[0];
    }
    return null;
  };

  /**
   * Conditions for a clause: the strict "Column is value" reading when it names a real column,
   * otherwise whatever values and numbers from the data the words mention.
   */
  const smartConds = (body: string, allowBare: boolean, negate = false): Cond[] => {
    const hs = knownHeaders();
    const strict = parseCond(body, allowBare);
    const full = strict ? withColumn(strict) : null;
    const real = full && (!hs.length || (full.column ? hs.includes(full.column) : indexOf().has(full.value.toLowerCase())));
    // "marked as Non-Billable" is not "Billable is are": a value the column never holds hands over to the data
    const known = full?.column ? sheetValues()[full.column] : undefined;
    const misfit = !!full && full.op === 'eq' && !!known && !known.numeric && known.values.length > 0 && !known.values.some(v => v.trim().toLowerCase() === full.value.trim().toLowerCase());
    if (misfit) { const loose = condsFromText(body, negate).map(withColumn); if (loose.length) return loose; }
    if (full && real) return [negate && full.op === 'eq' ? { ...full, op: 'neq' } : full];
    const loose = condsFromText(body, negate).map(withColumn);
    if (loose.length) return loose;
    return full ? [full] : [];
  };
  const fnOf = (w: string): StatFn => {
    const p = /(\d{1,2})(?:st|nd|rd|th)\s+percentile|^p(\d{1,2})$/.exec(w);
    if (p) return `p${p[1] ?? p[2]}` as StatFn;
    if (/median|middle/.test(w)) return 'median';
    if (/mode|most\s+(?:common|frequent)/.test(w)) return 'mode';
    if (/standard|std|stdev|spread/.test(w)) return 'stdev';
    if (/variance/.test(w)) return 'variance';
    if (/distinct|unique|different/.test(w)) return 'distinct';
    if (/^range$/.test(w)) return 'range';
    if (/product/.test(w)) return 'product';
    if (/geometric/.test(w)) return 'geomean';
    return /sum|total/.test(w) ? 'sum' : /av|mean/.test(w) ? 'average' : /count|number|how\s+many/.test(w) ? 'count' : /max|high|big|large|most|longest|oldest/.test(w) ? 'max' : 'min';
  };
  const statName = (fn: StatFn) => STAT_SAY[fn] ?? (/^p\d+$/.test(fn) ? `${ordinal(+fn.slice(1))} percentile` : fn);
  const statStep = (fn: StatFn, col: string | null, conds: Cond[]) => {
    const what = fn === 'count' && !col ? `number of ${conds.length ? 'rows where ' + conds.map(describeCond).join(' and ') : 'rows'}` : `${statName(fn)} of ${col}${conds.length ? ' where ' + conds.map(describeCond).join(' and ') : ''}`;
    steps.push({ say: `Show the ${what}`, code: `{ const v = sheet.stat(${J(col ?? '')}, ${J(fn)}${conds.length ? `, ${condList(conds)}` : ''}); console.log(${J(`${what}:`)}, v); ui.alert(${J(`${what[0].toUpperCase()}${what.slice(1)}: `)} + v.toLocaleString(undefined, { maximumFractionDigits: 2 })); }` });
  };
  /**
   * The last try for a sentence no pattern matched: work out the action from its
   * words (show, copy, delete, colour, count, sort …) and the rows from values and
   * numbers it mentions that are in the data.
   */
  const freeForm = (c: string, shown: string): boolean => {
    let t = c;
    // which sheet the rows come from: "from the supply sheet", "in sheet supply", "of supply"
    let source: string | null = null;
    for (const n of [...sheetNames].sort((a, b) => b.length - a.length)) {
      if (n.toLowerCase() === (lastCreated ?? '').toLowerCase()) continue;
      const re = new RegExp(`\\s*\\b(?:(?:from|in|of|on|inside|within)\\s+(?:the\\s+)?(?:(?:sheet|tab|worksheet)\\s+)?${escRe(n)}(?:\\s+(?:sheet|tab|worksheet))?|${escRe(n)}\\s+(?:sheet|tab|worksheet))(?![\\w])`, 'i');
      if (re.test(t)) { source = n; t = t.replace(re, ' ').replace(/\s+/g, ' ').trim(); break; }
    }
    // where the rows go: "in a separate sheet called X", "to another sheet named X", "into X sheet"
    let target: string | null = null;
    t = t.replace(new RegExp(`\\s*\\b(?:to|in|into|on|onto|as)\\s+(?:a\\s+|an\\s+|the\\s+)?(?:new|another|separate|different|other|fresh|blank)?\\s*(?:sheet|tab|worksheet|page)(?![a-z])\\s*(?:called|named|name[d]?\\s+as|titled|as|:)?\\s*${VV}\\s*$`, 'i'), (_x, n: string) => { target = val(n); return ''; });
    // "in it", "there", "into that sheet", "in the sheet": the sheet made a moment ago
    if (!target && lastCreated) t = t.replace(/\s*(?:\b(?:in|into|to|on|onto)\s+(?:it|there|that(?:\s+(?:new\s+)?sheet)?|this(?:\s+(?:new\s+)?sheet)?|(?:the|that|this)\s+(?:new\s+)?(?:sheet|tab|worksheet))|\s+(?:there|here))\s*$/i, () => { target = lastCreated; return ''; });
    // "make a sheet asha and add all the details of asha rao": fill the sheet just made
    if (!target && lastCreated && (sheetName === lastCreated || clauseSheet === lastCreated) && /\b(?:add|put|bring|fill|insert|copy|paste|get|take|write|move|send|show|list|keep)\b/i.test(t)) target = lastCreated;
    // the rows come from the sheet that holds the values named
    if (!source && (target || (sheetName && !sheetNames.some(n => n.toLowerCase() === sheetName!.toLowerCase())))) {
      // stay on the current sheet unless another one holds more of the values
      const here = sheetName && sheetNames.some(n => n.toLowerCase() === sheetName!.toLowerCase()) && sheetName.toLowerCase() !== String(target ?? '').toLowerCase() ? sheetName : null;
      const plain = t.replace(new RegExp(`${Q}(\\d+)${Q}`, 'g'), (_x, i) => vals[+i]);
      let best = here || sheetName === null ? coverOf(valuesOf(here), plain) : 0;
      for (const n of sheetNames) { if (n.toLowerCase() === String(target ?? '').toLowerCase() || n === here) continue; const k = coverOf(valuesOf(n), plain); if (k > best) { best = k; source = n; } }
    }
    const fromSheet = sheetName;
    if (source) { sheetName = source; filters = []; }
    const r = freeFormIn(t, c, target, shown);
    if (r && source && source !== fromSheet) steps.splice(r.at, 0, { say: `Go to sheet "${source}"`, code: `sheet = wb.sheet(${J(source)}); sheet.activate();` });
    if (!r) sheetName = fromSheet;
    return !!r;
  };
  const freeFormIn = (t: string, c: string, target: string | null, shown: string): { at: number } | null => {
    const at = steps.length;
    const done = (): { at: number } => ({ at });
    // a colour anywhere
    let color: string | null = null;
    t = t.replace(/\b(?:in|with|as|using)?\s*(red|green|yellow|blue|orange|purple|pink|grey|gray)\b(?:\s+colou?r)?/i, (_x, k: string) => { color = k.toLowerCase(); return ' '; });
    const lt = t.toLowerCase();
    const remove = /\b(?:delete|remove|erase|drop|get\s+rid\s+of|eliminate|discard|throw\s+away|clear\s+out|wipe)\b/.test(lt);
    const exclude = /\b(?:filter\s+out|hide|leave\s+out|skip|take\s+away)\b/.test(lt);   // "except" / "not" are read next to each value
    const paint = color !== null || /\b(?:highlight|colou?r|paint|shade|mark|flag|fill)\b/.test(lt);
    // a heading like "Total Experience" is not a request for a total
    const ltBare = knownHeaders().filter(h => /\s/.test(h.trim())).reduce((x, h) => x.replace(new RegExp(`\\b${escRe(h.trim().toLowerCase()).replace(/\\? /g, '\\s+')}\\b`, 'g'), ' '), lt);
    const copyTo = !!target && /\b(?:copy|put|move|send|add|bring|save|paste|transfer|export|place|take|extract|fill|insert|write)\b/.test(lt);
    const countQ = !copyTo && /\b(?:how\s+many|count|number\s+of|total\s+number)\b/.test(ltBare) && !/\b(?:distinct|unique|different)\b/.test(ltBare);
    const statW = copyTo ? null : new RegExp(`\\b(${FREE_STAT}|sum|total|average|avg|mean|maximum|max|highest|biggest|largest|longest|oldest|minimum|min|lowest|smallest|shortest|newest)\\b`).exec(ltBare);
    const sortW = /\b(?:sort|arrange|order|rank)\b/.test(lt);
    if (sortW && !countQ && !statW) {
      const col = headerIn(lt.replace(/\b(?:sort|arrange|order|rank|by|on|ascending|descending|high|low|to|first|last|a|z)\b/g, ' '));
      if (!col) return null;
      const desc = /desc|z\s*(?:to|-)\s*a|largest|biggest|highest|high\s+to|newest|latest|decreas|most|top/.test(lt);
      steps.push({ say: `Sort by ${col}, ${desc ? 'largest / Z first' : 'smallest / A first'}`, code: `sheet.sortBy(${J(col)}, ${!desc});` });
      return done();
    }
    const conds = condsFromText(t, exclude && !remove).map(withColumn);
    if (countQ || statW) {
      const fn = countQ ? 'count' : fnOf(statW![1]);
      // the column the number is about; a count with none counts rows
      let col = fn === 'count' ? null : headerIn(lt.replace(new RegExp(`\\b(?:${EXTRA_STAT})\\b`, 'g'), ' ').replace(/\b(?:sum|total|average|avg|mean|maximum|max|highest|biggest|largest|minimum|min|lowest|smallest|how\s+many|number\s+of)\b/g, ' '), true);
      if (fn !== 'count' && !col) col = numColumnFor('', lt);
      if (fn !== 'count' && !col) return null;
      statStep(fn, col, conds);
      return done();
    }
    if (!conds.length && !(target && /\b(?:all|every(?:thing)?|whole|entire|full)\b/.test(lt))) return null;
    const fs = [...filters.filter(f => !conds.some(x => x.column === f.column)), ...conds];
    const what = conds.map(describeCond).join(' and ');
    if (target) {
      const tg: string = target;
      steps.push({ say: `Copy ${fs.length ? `rows where ${fs.map(describeCond).join(' and ')}` : 'all rows'} to ${tg.toLowerCase() === (lastCreated ?? '').toLowerCase() ? `sheet "${tg}"` : sheets.has(tg.toLowerCase()) ? `sheet "${tg}" (replacing what's there)` : `a new sheet "${tg}"`}`, code: `{ const n = sheet.copyRowsTo(${J(tg)}${fs.length ? `, ${condList(fs)}` : ''}); console.log(\`Copied \${n} row\${n === 1 ? '' : 's'} to "${tg.replace(/[`$\\]/g, '')}"\`); }${tg.toLowerCase() === (lastCreated ?? '').toLowerCase() ? ` wb.sheet(${J(tg)}).activate();` : ''}` });
      return done();
    }
    if (remove) {
      steps.push({ say: `Delete rows where ${what}`, code: `console.log(\`Deleted \${sheet.deleteRowsWhere(${condList(conds)})} rows\`);` });
      return done();
    }
    if (paint) {
      const k = color ?? 'yellow';
      steps.push({ say: `Highlight rows where ${what} in ${k}`, code: `console.log(\`Highlighted \${sheet.highlightWhere(${condList(conds)}, 'eq', '', ${J(COLORS[k])})} rows\`);` });
      return done();
    }
    for (const x of conds) {
      filters.push(x);
      column = x.column ?? column;
      steps.push({ say: `Filter to rows where ${describeCond(x)}`, code: `sheet.filter(${condArgs(x)});` });
    }
    void shown;
    return done();
  };

  // no sheet named, but the values mentioned live on another sheet (say the last run left a results sheet open): work there
  if (sheetNames.length > 1 && !sheetNames.some(n => new RegExp(`\\b${n.toLowerCase().replace(/[.*+?^${}()|[\]\\]/g, '\\$&')}\\b`).test(text.toLowerCase()))) {
    const cover = (cv: ColumnValues) => coverOf(cv, text);
    const here = cover(valuesOf(null));
    let best: string | null = null, bestN = here;
    for (const n of sheetNames) { const c = cover(valuesOf(n)); if (c > bestN) { best = n; bestN = c; } }
    if (best) { sheetName = best; steps.push({ say: `Go to sheet "${best}" (that's where ${bestN > 1 ? 'these values are' : 'this value is'})`, code: `sheet = wb.sheet(${J(best)}); sheet.activate();` }); }
  }

  let lastWasFilter = false;
  let sortKeys: [string, boolean][] = [];

  /**
   * One whole instruction about rows (make a sheet of them, copy, keep, delete or colour them),
   * read by its structure: the action, the sheet the rows go to, and every condition however it
   * is worded ("primary and secondary skills are both testing, excluding QE++"). Anything it
   * can't account for word by word is left to the step patterns below.
   */
  const rowCommand = (instr: string): boolean => {
    try { return rowCommandIn(instr); } catch { return false; }
  };
  const rowCommandIn = (instr: string): boolean => {
    let t = ' ' + instr.replace(/\s+/g, ' ').trim() + ' ';
    const low = t.toLowerCase();
    if (/^\s*(?:go|goto|switch|jump|navigate|open|activate|there|use|look|check)\b/.test(low)) return false;
    // a sheet made a moment ago is empty: which rows go into it is for the steps that find the sheet holding them
    const onReal = !sheetName || sheetNames.some(n => n.toLowerCase() === sheetName!.toLowerCase());
    // these have their own steps (sorting, formats, numbers about the rows, sheet housekeeping)
    if (new RegExp(`\\b(?:sort|sorted|arrange|order\\s+by|rank|format|freeze|bold|chart|graph|plot|rename|duplicates?|totals?\\s+row|how\\s+many|count|sum|average|avg|mean|maximum|minimum|highest|lowest|biggest|smallest|largest|currency|unhide|hide|measure|cell|${EXTRA_STAT})\\b`, 'i').test(low.replace(new RegExp((onReal ? knownHeaders() : []).map(h => escRe(h.toLowerCase())).join('|') || '^$', 'g'), ' '))) return false;
    // where the rows go
    let target: string | null = null;
    const STOP = '(?:containing|contains|contain|with|where|whose|that|which|having|holding|showing|listing|including|of|for|from|and|filtered|only|in|by|except|excluding|without|but|to|who|has|have|all|every|everyone|any|rows?|records?|data)';
    const NAME = `(${Q}\\d+${Q}|(?!${STOP}\\b)[\\w.@&+#-]+(?:\\s+(?!${STOP}\\b)[\\w.@&+#-]+){0,3})`;
    const SHEET = '(?:sheet|tab|worksheet|page)';
    const CALLED = '(?:(?:called|named|titled|labell?ed|name(?:d)?\\s+as|with\\s+(?:the\\s+)?name|as|:)\\s*)?';
    const targets = [
      new RegExp(`\\s(?:(?:in|into|to|onto|on|as)\\s+)?(?:a\\s+|an\\s+|the\\s+)?(?:new|another|separate|different|fresh|blank|other|second)\\s+${SHEET}\\s+${CALLED}${NAME}(?=\\s)`, 'i'),
      new RegExp(`^\\s(?:create|make|add|build|generate|start|insert|prepare|set\\s+up)\\s+(?:me\\s+)?(?:a\\s+|an\\s+|one\\s+)?${SHEET}\\s+${CALLED}${NAME}(?=\\s)`, 'i'),
      new RegExp(`\\s(?:to|into|onto|in)\\s+(?:the\\s+|a\\s+|an\\s+)?${SHEET}\\s+${CALLED}${NAME}(?=\\s)`, 'i'),
      new RegExp(`\\s(?:to|into|onto)\\s+(?:the\\s+|a\\s+)?${NAME}\\s+${SHEET}(?=\\s)`, 'i'),
    ];
    for (const re of targets) {
      const m = re.exec(t);
      if (!m) continue;
      const name = val(m[1]).trim();
      if (!name || /^(?:it|this|that|there|here)$/i.test(name)) continue;
      target = name;
      t = t.slice(0, m.index) + ' ' + t.slice(m.index + m[0].length);
      break;
    }
    // where the rows come from: "from the Skills sheet"
    let source: string | null = null;
    for (const n of [...sheetNames].sort((a, b) => b.length - a.length)) {
      const e = escRe(n).replace(/\\? /g, '\\s+');
      // a short or everyday name ("data", "summary") only counts with the word sheet next to it
      const plainOk = n.trim().length >= 3 && !FILLER.has(n.trim().toLowerCase()) && !COMMON.has(n.trim().toLowerCase()) && !/^(?:data|sheet\d*|summary|report|total|list|new)$/i.test(n.trim());
      const re = new RegExp(`\\s(?:from|in|of|on|inside|within)\\s+(?:the\\s+)?(?:(?:${SHEET})\\s+(?:called\\s+|named\\s+)?(?:${e}|${Q}\\d+${Q})|(?:${e}|${Q}\\d+${Q})\\s+${SHEET}${plainOk ? `|${e}` : ''})(?=\\s)`, 'i');
      const m = re.exec(t);
      if (!m) continue;
      const q = new RegExp(`${Q}(\\d+)${Q}`).exec(m[0]);
      if (q && vals[+q[1]].toLowerCase() !== n.toLowerCase()) continue;
      source = n; t = t.slice(0, m.index) + ' ' + t.slice(m.index + m[0].length);
      break;
    }
    if (!source && !onReal) return false;
    // what to do with them
    let lt = t.toLowerCase();
    let color: string | null = null;
    t = t.replace(/\b(?:in|with|as|using)?\s*(red|green|yellow|blue|orange|purple|pink|grey|gray)\b(?:\s+colou?r)?/i, (_x, k: string) => { color = k.toLowerCase(); return ' '; });
    lt = t.toLowerCase();
    const del = /^\s*(?:delete|remove|drop|erase|discard|eliminate|get\s+rid\s+of|clear\s+out|wipe\s+out)\b/.test(lt);
    const paint = color !== null || /^\s*(?:highlight|colou?r|paint|shade|mark|flag)\b/.test(lt);
    const verbs = /^\s*(?:(?:please|now|also|just|then|and)\s+)*(?:create|make|build|generate|prepare|copy|move|put|save|extract|export|send|place|take|bring|pull|get|give|show|display|list|keep|filter|select|find|fetch|collect|gather|fill|populate|add|delete|remove|drop|erase|discard|eliminate|get\s+rid\s+of|clear\s+out|wipe\s+out|highlight|colou?r|paint|shade|mark|flag|only|isolate|separate|split\s+out)\b(?:\s+(?:out|up|me|it|in|with))?/i;
    // "filter out Mumbai", "leave out the QE++ ones": what follows is what goes
    t = t.replace(/^\s*(?:filter|leave|take|weed|throw)\s+out\b|^\s*(?:exclude|hide)\b/i, ' excluding ');
    const hadVerb = verbs.test(t) || /^\s*excluding\b/.test(t);
    t = t.replace(verbs, ' ');
    if (!hadVerb && !target && !/^\s*(?:only|rows|records|entries|where|whose|with|all|everyone|every|those|the)\b/i.test(t)) return false;
    const info: ColumnInfo[] = Object.entries(source ? valuesOf(source) : sheetValues()).map(([name, x]) => ({ name, numeric: x.numeric, values: x.values, items: x.items }));
    if (!info.length) return false;
    const r = readRowConditions(t, info, { quoted: vals, nouns: [...sheetNames, ...(sheetName ? [sheetName] : [])] });
    if (r.unclear && r.unsupported && !r.leftovers.length) {
      // "more than 10 years experience" with Xoriant Experience and Total Experience: ask, don't guess
      const cs = r.unclear.columns;
      problems.push(`"${r.unclear.word}" could mean ${cs.slice(0, -1).join(', ')} or ${cs[cs.length - 1]}. Say which one, for example "${cs[cs.length - 1]} more than 10".`);
      return true;
    }
    if (!r.conds.length || r.leftovers.length || r.unsupported) return false;
    const toCond = (c: (typeof r.conds)[number]): Cond => ({ column: c.column, op: c.op, value: c.value, value2: c.value2, any: c.any?.map(toCond) });
    const conds: Cond[] = fixPercents(r.conds, col => (info.find(x => x.name === col)?.values ?? []).map(Number)).map(toCond);
    const hasAny = conds.some(c => c.op === 'any');
    if (source && source.toLowerCase() !== (sheetName ?? '').toLowerCase()) {
      sheetName = source; filters = [];
      steps.push({ say: `Go to sheet "${source}"`, code: `sheet = wb.sheet(${J(source)}); sheet.activate();` });
    }
    const what = conds.map(describeCond).join(' and ');
    if (target) {
      const tg: string = target;
      const fs = [...filters.filter(f => !conds.some(x => x.column === f.column)), ...conds];
      const into = tg.toLowerCase() === (lastCreated ?? '').toLowerCase() ? `sheet "${tg}"` : sheets.has(tg.toLowerCase()) ? `sheet "${tg}" (replacing what's there)` : `a new sheet "${tg}"`;
      steps.push({ say: `Copy rows where ${fs.map(describeCond).join(' and ')} to ${into}`, code: `{ const n = sheet.copyRowsTo(${J(tg)}, ${condList(fs)}); console.log(\`Copied \${n} row\${n === 1 ? '' : 's'} to "${tg.replace(/[`$\\]/g, '')}"\`); }` });
      // carry on in the new sheet; the sheet the rows came from is left as it was
      steps.push({ say: `Go to sheet "${tg}"`, code: `sheet = wb.sheet(${J(tg)}); sheet.activate();` });
      sheetName = tg; lastCreated = tg; filters = []; column = null;
      return true;
    }
    if (del) { steps.push({ say: `Delete rows where ${what}`, code: `console.log(\`Deleted \${sheet.deleteRowsWhere(${condList(conds)})} rows\`);` }); return true; }
    if (paint) {
      const k = color ?? 'yellow';
      steps.push({ say: `Highlight rows where ${what} in ${k}`, code: `console.log(\`Highlighted \${sheet.highlightWhere(${condList(conds)}, 'eq', '', ${J(COLORS[k])})} rows\`);` });
      return true;
    }
    if (hasAny) {
      // the sheet's filter buttons work one column at a time, so "this or that" across columns needs a sheet of its own
      problems.push(`A filter on the sheet can't keep rows where ${what}, because that is "or" across different columns. Say where the rows should go instead, e.g. "copy rows where ${what.replace(/[()]/g, '')} to a new sheet called Results".`);
      return true;
    }
    for (const x of conds) {
      if (x.op === 'eq' && x.value) { lastPersonVal = x.value; }
      filters.push(x);
      column = x.column ?? column;
      steps.push({ say: `Filter to rows where ${describeCond(x)}${x.column ? '' : ' (in whichever column has it)'}`, code: `sheet.filter(${condArgs(x)});` });
    }
    lastWasFilter = true;
    return true;
  };
  function* units(): Generator<string> {
    for (const ins of instructions(text)) {
      if (rowCommand(ins)) continue;
      if (/^(?:(?:and|then)\s+)?(?:take\s+|calculate\s+|find\s+|get\s+|give\s+)?(?:the\s+)?(?:sum|total)\b/i.test(ins) ||
          /^(?:(?:and|then)\s+)?(?:in\s+(?:that|it|this)\s+)?(?:write|put|set|output)\s+(?:in\s+)?(?:the\s+)?format\b/i.test(ins)) {
        yield ins;
        continue;
      }
      // "delete rows where profit < 0 and region is east": every condition belongs to the one command
      if (/^(?:(?:please|now|also|just)\s+)*(?:delete|remove|drop|get\s+rid\s+of|highlight|colou?r|mark|shade|flag)\b[^,;]*\b(?:where|whose|with|if|when)\b/i.test(ins) && !/\b(?:then|after\s+that)\b/i.test(ins)) {
        yield ins;
        continue;
      }
      // "add a dropdown to B2:B10 with values Yes, No and Maybe": the comma-separated list is one command, not several
      if (/^add\s+(?:a\s+)?drop-?down\b.*\bwith\s+values?\b/i.test(ins)) {
        yield ins;
        continue;
      }
      yield* clauses(ins);
    }
  }

  // the columns a sentence asked to keep, for the next copy it makes
  let pendingCols: string[] | null = null;
  let colsChecked = 0;
  /** the first copy made after a column list keeps only those columns */
  const applyCols = () => {
    for (; colsChecked < steps.length; colsChecked++) {
      const st = steps[colsChecked];
      if (!pendingCols || !st.code.includes('sheet.copyRowsTo(')) continue;
      const cols: string[] = pendingCols;
      st.code = st.code.replace(/((?:const|let)\s+\w+\s*=\s*)?sheet\.copyRowsTo\(/, (_x, lhs) => `sheet.onlyColumns(${J(cols)}); ${lhs ?? ''}sheet.copyRowsTo(`);
      st.say = `${st.say}, keeping only ${cols.length > 1 ? `${cols.slice(0, -1).join(', ')} and ${cols[cols.length - 1]}` : cols[0]}`;
      pendingCols = null;
    }
  };
  for (const raw0 of units()) {
    applyCols();
    const raw = raw0.replace(new RegExp(`${PICK}(\\d+)${PICK}\\s*`, 'g'), (_x, i) => { pendingCols = picked.picks[+i]; return ''; }).trim();
    if (!raw) continue;
    const wasSort = sortKeys.length > 0 && steps[steps.length - 1]?.code.startsWith('sheet.sort');
    if (!wasSort) sortKeys = [];
    const wasFilter = lastWasFilter;
    lastWasFilter = false;
    const shown = raw.replace(/\s+/g, ' ').trim().replace(new RegExp(`${Q}(\\d+)${Q}`, 'g'), (_x, i) => `"${vals[+i]}"`);
    clauseSheet = sheetName;
    let c = raw.replace(/\s+/g, ' ').trim();
    // a sheet named in passing ("from stock list", "in the stock list sheet", "the stock list rows"): go there first.
    // Not for "make a copy of the sheet Orders called Backup": the sheet named there is what gets duplicated,
    // not somewhere to navigate to first, and pulling it out would leave "called Backup" an orphaned fragment.
    if (!/^(?:go|goto|switch|jump|navigate|open|select|activate)\b/i.test(c) && !/^(?:create|make|add|insert|new)\s+(?:a\s+|an\s+|the\s+|another\s+)?(?:new\s+|blank\s+|empty\s+)?(?:sheet|tab|worksheet)\b/i.test(c)
      && !/^(?:duplicate|clone)\b|^(?:make\s+(?:a\s+)?copy\s+of|copy)\b.*\b(?:sheet|tab)\b/i.test(c)) {
      const before = c, beforeSheet = sheetName, beforeSteps = steps.length;
      c = c.replace(new RegExp(`${Q}(\\d+)${Q}`, 'g'), (x, i) => (isSheet(vals[+i]) ? vals[+i] : x));
      for (const n of [...sheetNames].sort((a, b) => b.length - a.length)) {
        if (n.toLowerCase() === (lastCreated ?? '').toLowerCase()) continue;
        const e = escRe(n).replace(/\\? /g, '\\s+');
        const notTarget = `(?<!\\b(?:to|into|called|named|titled|name|new|another|separate|sheet|tab)\\s+(?:the\\s+)?)`;
        // a short or everyday name ("a", "data", "summary") only counts with the word sheet next to it
        const plainOk = n.trim().length >= 3 && !FILLER.has(n.trim().toLowerCase()) && !COMMON.has(n.trim().toLowerCase()) && !/^(?:data|sheet\d*|summary|report|total|list|new)$/i.test(n.trim());
        const res = [
          new RegExp(`\\s*\\b(?:in|from|of|on|within|inside|across)\\s+(?:the\\s+)?(?:sheet|tab|worksheet)\\s+${e}(?![\\w-])`, 'i'),
          ...(plainOk ? [new RegExp(`\\s*\\b(?:in|from|of|on|within|inside|across)\\s+(?:the\\s+)?${e}(?:\\s+(?:sheet|tab|worksheet))?(?![\\w-])`, 'i')] : []),
          ...(/^(?:a|an|the|new|this|that|it)$/i.test(n.trim()) ? [] : [new RegExp(`\\s*${notTarget}\\b${plainOk ? '(?:the\\s+)?' : 'the\\s+'}${e}\\s+(?:sheet|tab|worksheet)\\b`, 'i')]),
          ...(plainOk && /\s/.test(n.trim()) ? [new RegExp(`\\s*${notTarget}\\b(?:the\\s+)?${e}(?![\\w-])`, 'i')] : []),
        ];
        const hit = res.find(re => re.test(c));
        if (!hit) continue;
        c = c.replace(hit, ' ').replace(/\s+/g, ' ').replace(/\s+([,.])/g, '$1').trim();
        if ((sheetName ?? '').toLowerCase() !== n.toLowerCase()) {
          sheetName = n; filters = [];
          steps.push({ say: `Go to sheet "${n}"`, code: `sheet = wb.sheet(${J(n)}); sheet.activate();` });
        }
        break;
      }
      // "hide the summary sheet": the sheet is what the instruction acts on, so leave it in place
      if (/^(?:hide|unhide|show|delete|remove|drop|rename|duplicate|copy|clear|protect|unprotect|open|activate|select|go\s+to)$/i.test(c)) { c = before; sheetName = beforeSheet; steps.length = beforeSteps; }
      else if (!c || /^(?:the|data|sheet|tab|it|there|rows?|please|now)$/i.test(c)) continue;
    }
    const lc = c.toLowerCase();
    let m: RegExpExecArray | null;

    // ── everyday single commands on the sheet in use ──
    /** the heading some words name, when they name exactly one (and not a sheet) */
    const headingNamed = (said: string): string | null => {
      const w = val(said).replace(/\s+column$/i, '').trim();
      if (!w || isSheet(w)) return null;
      const hs = knownHeaders();
      const hit = hs.length ? matchHeaders(w, hs) : [];
      return hit.length === 1 ? hit[0] : null;
    };
    // "rename sales to revenue" when Sales is a column; "rename column sales to revenue"
    if ((m = new RegExp(`^rename\\s+(?:the\\s+)?(column|field|heading|header)?\\s*${VV}\\s+(?:column\\s+|field\\s+)?(?:to|as)\\s+${VV}$`, 'i').exec(c))) {
      const head = headingNamed(m[2]);
      if (head || (m[1] && !isSheet(val(m[2])))) {
        const from = head ?? val(m[2]), to = val(m[3]);
        steps.push({ say: `Rename column "${from}" to "${to}"`, code: `sheet.renameColumn(${J(from)}, ${J(to)});` });
        continue;
      }
    }
    // "fill blanks with 0", "fill empty cells in region with Unknown"
    if ((m = new RegExp(`^(?:fill|replace)\\s+(?:all\\s+|the\\s+|any\\s+)*(?:blanks?|blank\\s+cells?|empty(?:\\s+cells?)?|gaps|missing(?:\\s+values)?|nulls?)(?:\\s+(?:in|of|on)\\s+(?:the\\s+)?${VV}(?:\\s+column)?)?\\s+(?:with|by|as|to)\\s+${VV}$`, 'i').exec(c))) {
      const col = m[1] ? headingNamed(m[1]) ?? val(m[1]) : null;
      const raw = val(m[2]);
      const value = /^-?\d+(?:\.\d+)?$/.test(raw) ? Number(raw) : raw;
      steps.push({ say: `Fill empty cells${col ? ` in ${col}` : ''} with ${J(value)}`, code: `console.log(\`Filled \${sheet.fillBlanks(${J(value)}${col ? `, ${J(col)}` : ''})} empty cells\`);` });
      continue;
    }
    // "delete row 5" (a sheet row number)
    if ((m = /^(?:delete|remove|drop)\s+(?:the\s+)?row\s+(?:number\s+|no\.?\s+)?(\d+)$/i.exec(c))) {
      steps.push({ say: `Delete row ${m[1]}`, code: `sheet.deleteRow(${+m[1]});` });
      continue;
    }
    // "delete sheet" / "delete this sheet": the sheet in use
    if (/^(?:delete|remove|drop)\s+(?:the\s+|this\s+|current\s+|the\s+current\s+)?(?:sheet|tab|worksheet)$/i.test(c)) {
      steps.push({ say: `Delete sheet ${sheetName ? `"${sheetName}"` : '(this one)'}`, code: sheetName ? `wb.deleteSheet(${J(sheetName)});` : 'wb.deleteSheet(sheet.name);' });
      continue;
    }
    // "make sales bold", "bold the sales column"
    if ((m = new RegExp(`^(?:make\\s+)?(?:the\\s+)?${VV}\\s+(?:column\\s+)?bold$`, 'i').exec(c)) || (m = new RegExp(`^bold\\s+(?:the\\s+)?${VV}(?:\\s+column)?$`, 'i').exec(c))) {
      const head = headingNamed(m[1]);
      if (head) { steps.push({ say: `Make column ${head} bold`, code: `sheet.boldColumn(${J(head)});` }); continue; }
    }

    // "copy it / the data / the result to a new sheet called X" right after a number per group
    if (lastGroup && lastGroup.at === steps.length - 1 && (m = new RegExp(`^(?:copy|put|paste|move|save|send|write|place|store|export|output|show|keep|add)\\s+(?:(?:the|this|that|these|those|it|them|all|data|results?|output|table|summary|counts?|numbers?|above|same|details?)\\s+)*(?:to|in|into|on|onto|as)\\s+(?:a\\s+|an\\s+|the\\s+)?(?:(?:new|another|separate|different|fresh|blank)\\s+)*(?:sheet|tab|worksheet)\\s*(?:called|named|titled|name[d]?\\s+as|:)?\\s*${VV}\\s*$`, 'i').exec(c))) {
      const g = lastGroup, tg = sheetExpr(val(m[1]));
      if (!/^(?:sheet|tab)$/i.test(tg)) {
        steps[g.at] = groupSheetStep(tg, g);
        madeTable(tg, g.by, g.valueHead, g.extra);
        continue;
      }
    }

    // a number per group: "how many people in each grade", "total amount by region", "count rows per city"
    let cg = c;
    // "… into a new sheet called X": the table goes on its own sheet
    let groupTarget: string | null = null;
    const gt = new RegExp(`\\s+into\\s+a\\s+new\\s+sheet\\s+called\\s+${V}\\s*$`, 'i').exec(cg);
    if (gt) { groupTarget = sheetExpr(val(gt[1])); cg = cg.slice(0, gt.index); }
    // "… with extra columns Customer Success Unit": more about each group on the new sheet
    let groupExtra: string[] = [];
    const gx = /\s+with\s+extra\s+columns?\s+(.+)$/i.exec(cg);
    if (gx) { groupExtra = gx[1].split(new RegExp(`\\s*(?:${OR}|,|\\band\\b)\\s*`)).map(x => x.trim()).filter(Boolean); cg = cg.slice(0, gx.index); }
    if (!gt && gx) { const gt2 = new RegExp(`\\s+into\\s+a\\s+new\\s+sheet\\s+called\\s+${V}\\s*$`, 'i').exec(cg); if (gt2) { groupTarget = sheetExpr(val(gt2[1])); cg = cg.slice(0, gt2.index); } }
    const onSheet = /^(.*)\s+(?:in|on|from|of)\s+(?:the\s+)?(.+?)\s+(?:sheet|tab|worksheet)\s*\??$/i.exec(cg);
    if (onSheet && isSheet(val(onSheet[2]))) cg = onSheet[1];
    if (new RegExp(`\\b(?:${EXTRA_STAT}|how\\s+many|count|number\\s+of|sum|total|average|avg|mean|maximum|max|highest|minimum|min|lowest)\\b`, 'i').test(cg)
      && (m = /^(.*?)\s*\b(?:grouped\s+by|broken\s+down\s+by|split\s+by|for\s+each|for\s+every|in\s+each|in\s+every|per|by|each|across(?:\s+all)?(?:\s+the)?)\s+(?:the\s+)?(?:column\s+)?(.+?)\s*\??$/i.exec(cg))) {
      // "how many employees per customer where location is Pune": the rows kept come after the group
      const tail = /^(.+?)\s+((?:where|whose|if|when|for\s+rows\s+where|only\s+where|with|having)\s+.+)$/i.exec(m[2]);
      if (tail && !/\b(?:where|whose|if|when|with|having)\s/i.test(m[1])) { m[2] = tail[1]; m[1] = `${m[1]} ${tail[2]}`; }
      const prevSheet = sheetName;
      let moved = !!onSheet && isSheet(val(onSheet[2]));
      if (moved) sheetName = sheetExpr(val(onSheet![2]));
      // the column isn't on this sheet: use the sheet that has it
      else if (knownHeaders().length && !matchHeaders(val(m[2]), knownHeaders()).length) {
        const other = sheetNames.find(n => matchHeaders(val(m![2]), headersOf(n)).length > 0);
        if (other) { moved = true; sheetName = other; }
      }
      let by = columnFor(val(m[2])) ?? headerIn(m[2]);
      // "per customer" with Customer Name and Customer Success Unit: the customer's name
      if (by && knownHeaders().length && !knownHeaders().includes(by)) by = headingFinder(knownHeaders(), new Set(), true)(by) ?? by;
      if (!by) sheetName = prevSheet;
      if (by && !/\b(?:sort|arrange|order|rank|organi[sz]e|alphabeti[sz]e)\b/i.test(m[1]) && new RegExp(`\\b(?:${EXTRA_STAT}|how\\s+many|count|number\\s+of|sum|total|average|avg|mean|maximum|max|highest|minimum|min|lowest)\\b`, 'i').test(m[1].replace(/\s+(?:where|with|whose|if|when|for\s+rows\s+where)\s+.*$/i, ''))) {
        if (moved && sheetName !== prevSheet) { filters = []; steps.push({ say: `Go to sheet "${sheetName}"`, code: `sheet = wb.sheet(${J(sheetName!)}); sheet.activate();` }); }
        const head = m[1].replace(/\s+(?:where|with|whose|if|when|for\s+rows\s+where)\s+.*$/i, '');
        const whereTxt = m[1].slice(head.length).replace(/^\s*(?:where|with|whose|if|when|for\s+rows\s+where)\s+/i, '');
        const w = new RegExp(`\\b(${EXTRA_STAT}|how\\s+many|count|number\\s+of|sum|total|average|avg|mean|maximum|max|highest|minimum|min|lowest)\\b`, 'i').exec(head)![1].toLowerCase();
        const fn = fnOf(w);
        const rest = head.replace(new RegExp(`\\b(?:${EXTRA_STAT})\\b`, 'gi'), ' ').replace(/\b(?:how\s+many|count|number\s+of|sum|total|average|avg|mean|maximum|max|highest|minimum|min|lowest|of|the|what|is|are|show|me|tell|give|find|get|there|people|rows?|records?|entries|employees|items)\b/gi, ' ');
        const col = fn === 'count' ? null : (headerIn(rest, true) ?? numColumnFor('', rest.toLowerCase()));
        if (fn === 'count' || col) {
          const conds = whereTxt ? smartConds(whereTxt, false) : [];
          const what = `${fn === 'count' ? 'number of rows' : `${statName(fn)} of ${col}`} for each ${by}${conds.length ? ' where ' + conds.map(describeCond).join(' and ') : ''}`;
          // what is being counted, for the new sheet's heading ("Count of Employees")
          const noun = fn === 'count' ? countedNoun(head) : null;
          const counted = noun && !headerIn(noun) ? plural(noun).replace(/^./, x => x.toUpperCase()) : null;
          // a count of people is of different people: the ID (or name) column that goes with the word, when one does
          let cfn: StatFn = fn, ccol = col;
          if (fn === 'count' && noun) {
            const stem = singular(noun).slice(0, Math.max(3, Math.min(5, singular(noun).length)));
            const own = knownHeaders().filter(h => h !== by && h.toLowerCase().split(/[^a-z0-9]+/).some(w => w.startsWith(stem)));
            const idc = own.find(h => /\b(?:id|code|number|no|num|key)\b|#/i.test(h)) ?? own.find(h => /\bname\b/i.test(h));
            if (idc) { cfn = 'distinct'; ccol = idc; }
          }
          const valueHead = fn === 'count' ? (counted ? `Count of ${counted}` : 'Count') : `${statName(fn).replace(/^./, x => x.toUpperCase())} of ${col}`;
          const shownWhat = `${fn === 'count' ? (counted ? `number of ${counted.toLowerCase()}${cfn === 'distinct' ? ` (different ${ccol})` : ''}` : 'number of rows') : `${statName(fn)} of ${col}`} for each ${by}${conds.length ? ' where ' + conds.map(describeCond).join(' and ') : ''}`;
          const extraCols = groupExtra.map(x => headerIn(x) ?? x).filter(x => x !== by);
          if (groupTarget) {
            const tg = groupTarget;
            if (tg.toLowerCase() === (sheetName ?? clauseSheet ?? '').toLowerCase()) problems.push(`The table can't replace the sheet it is worked out from. Give the new sheet another name than "${tg}".`);
            // the same table shown a moment ago ("count … per customer. copy it to a new sheet …") is replaced, not shown twice
            const prev = steps[steps.length - 1];
            if (prev?.code.includes(`sheet.statBy(${J(by)}, ${J(col ?? '')}, ${J(fn)}`) || prev?.code.includes(`sheet.statBy(${J(by)}, ${J(ccol ?? '')}, ${J(cfn)}`)) steps.pop();
            steps.push(groupSheetStep(tg, { by, col: ccol, fn: cfn, conds, valueHead, shownWhat, extra: extraCols }));
            lastGroup = { at: steps.length - 1, by, col: ccol, fn: cfn, conds, valueHead, shownWhat, extra: extraCols };
            madeTable(tg, by, valueHead, extraCols);
            continue;
          }
          lastGroup = { at: steps.length, by, col: ccol, fn: cfn, conds, valueHead, shownWhat, extra: extraCols };
          const sayWhat = cfn === 'distinct' && fn === 'count' ? shownWhat : what;
          steps.push({ say: `Show the ${sayWhat}`, code: `{ const t = sheet.statBy(${J(by)}, ${J(ccol ?? '')}, ${J(cfn)}${conds.length ? `, ${condList(conds)}` : ''}); const lines = t.map(([k, v]) => k + ': ' + v.toLocaleString(undefined, { maximumFractionDigits: 2 })); console.log(${J(`${sayWhat}:`)}); lines.forEach(l => console.log(l)); ui.alert(${J(`${sayWhat[0].toUpperCase()}${sayWhat.slice(1)}:\n`)} + lines.join('\\n')); }` });
          continue;
        }
        if (moved && sheetName !== prevSheet) steps.pop();
      }
      sheetName = prevSheet;
    }

    // move sheet to the start/end: "move the sheet Orders to the end", "move this sheet to the start"
    if ((m = new RegExp(`^move\\s+(?:the\\s+)?(?:sheet|tab|worksheet)(?![a-z])\\s*(?:called|named)?\\s*${V}?\\s+to\\s+(?:the\\s+)?(start|beginning|front|end|back|last|first)$`, 'i').exec(c)) || (m = new RegExp(`^move\\s+(?:it|this(?:\\s+sheet)?)()\\s+to\\s+(?:the\\s+)?(start|beginning|front|end|back|last|first)$`, 'i').exec(c))
      || ((m = new RegExp(`^move\\s+(?:the\\s+)?${VV}\\s+(?:sheet|tab|worksheet)\\s+to\\s+(?:the\\s+)?(start|beginning|front|end|back|last|first)$`, 'i').exec(c)) && isSheet(val(m[1])))) {
      const name = m[1] ? sheetExpr(val(m[1])) : null;
      const toEnd = /^(?:end|back|last)$/i.test(m[2]);
      steps.push({ say: `Move sheet ${name ? `"${name}"` : '(this one)'} to the ${toEnd ? 'end' : 'start'}`, code: `wb.moveSheet(${name ? J(name) : 'sheet.name'}, ${J(toEnd ? 'end' : 'start')});` });
      continue;
    }

    // go to a sheet
    if ((m = new RegExp(`^(?:go|goto|switch|jump|navigate|move|open|select|activate)\\s*(?:to|into|in|on)?\\s*(?:the\\s+)?(?:sheet|tab|worksheet|page)(?![a-z])\\s*(?:called|named|name[d]?\\s+as|:)?\\s*${VV}(?:\\s+(?:sheet|tab))?$`, 'i').exec(c))
      || (m = new RegExp(`^(?:go|goto|switch|jump|navigate)\\s+(?:to|into)\\s+${V}\\s+(?:sheet|tab|worksheet)$`, 'i').exec(c))) {
      const name = sheetExpr(val(m[1]));
      if (sheets.size && !sheets.has(name.toLowerCase())) problems.push(`There's no sheet called "${name}" right now.`);
      sheetName = name; filters = [];
      steps.push({ say: `Go to sheet "${name}"`, code: `sheet = wb.sheet(${J(name)}); sheet.activate();` });
      continue;
    }
    if (((m = new RegExp(`^(?:go|switch|jump|navigate|move|open|select|activate|look)\\s*(?:to|into|in|on|at)?\\s*(?:the\\s+)?${VV}$`, 'i').exec(c))
      || (m = new RegExp(`^(?:in|inside|within|on|from)\\s+(?:the\\s+)?${VV}$`, 'i').exec(c))) && isSheet(val(m[1].replace(/\\s+(?:sheet|tab)$/i, '')))) {
      m[1] = m[1].replace(/\s+(?:sheet|tab)$/i, '');
      const name = sheetExpr(val(m[1]));
      sheetName = name; filters = [];
      steps.push({ say: `Go to sheet "${name}"`, code: `sheet = wb.sheet(${J(name)}); sheet.activate();` });
      continue;
    }
    // "go to table 1", "in table 2", "use the Sales table"
    if ((m = new RegExp(`^(?:(?:go|switch|jump|navigate|move|open|select|use|pick|take|look)\\s*(?:to|into|in|on|at)?\\s*|in\\s+|inside\\s+|within\\s+|from\\s+)?(?:the\\s+)?(?:table|tbl)\\s*(?:no\\.?|number|#|called|named)?\\s*${V}$`, 'i').exec(c))
      || (m = new RegExp(`^(?:(?:go|switch|move|open|select|use|pick)\\s*(?:to|into|in)?\\s*|in\\s+)?(?:the\\s+)?(first|second|third|fourth|fifth|1st|2nd|3rd|4th|5th)\\s+table$`, 'i').exec(c))) {
      const raw = val(m[1]);
      const ord: Record<string, number> = { first: 1, second: 2, third: 3, fourth: 4, fifth: 5, '1st': 1, '2nd': 2, '3rd': 3, '4th': 4, '5th': 5 };
      const which = ord[raw.toLowerCase()] ?? (/^\d+$/.test(raw) ? +raw : raw);
      filters = [];
      const code = `sheet.useTable(${J(which)});`;
      if (steps[steps.length - 1]?.code !== code) steps.push({ say: typeof which === 'number' ? `Use table ${which} on this sheet` : `Use the table "${which}"`, code });   // "go to table 1 then in table 1" says it twice
      continue;
    }
    if (/^(?:go|move|jump)\s+(?:there|to\s+it|to\s+that(?:\s+column)?|to\s+the\s+column)$/i.test(c) || /^(?:ok|okay|now|there|in\s+(?:that|it|this|there))$/i.test(c)) continue;

    // "there shall be a column name as "name"" → remember the column
    if ((m = new RegExp(`^(?:there\\s+(?:shall|should|will|would|must|may)?\\s*(?:be|is|are|has)\\s+|it\\s+has\\s+|which\\s+has\\s+|find\\s+|use\\s+|in\\s+|look\\s+(?:at|in)\\s+|pick\\s+|take\\s+)?(?:a\\s+|an\\s+|the\\s+)?(?:column|field|header|heading)\\s*(?:name[d]?|called|titled|labell?ed|with\\s+(?:the\\s+)?name)?\\s*(?:as|is|=|:|of)?\\s*${V}(?:\\s+column)?$`, 'i').exec(c))) {
      column = val(m[1]);
      steps.push({ say: `Use the column "${column}"`, code: `sheet.findColumn(${J(column)});` });
      continue;
    }

    // "check the 'Billable' column", "look at the status column" → remember the column
    if ((m = new RegExp(`^(?:check|see|look\\s+(?:at|in|into)|consider|refer\\s+to|focus\\s+on|use|take|pick|open|go\\s+to|select)\\s+(?:the\\s+)?${VV}\\s+(?:column|field)$`, 'i').exec(c)) && columnFor(val(m[1]))) {
      column = columnFor(val(m[1]))!;
      steps.push({ say: `Use the column "${column}"`, code: `sheet.findColumn(${J(column)});` });
      continue;
    }

    // "there shall be xyz name" / "there is Raju in Name": a value and the column it is in → a filter
    if ((m = new RegExp(`^(?:there\\s+(?:shall|should|will|would|must|may|might|can)?\\s*(?:be|is|are|has|have)|it\\s+has|which\\s+has|having|find|look\\s+for|search\\s+for|search)\\s+(?:a\\s+|an\\s+|the\\s+)?(?:value\\s+)?${VV}$`, 'i').exec(c))
      && !/^(?:sum|total|average|avg|mean|max(?:imum)?|min(?:imum)?|highest|lowest|biggest|smallest|largest|count|number\s+of|how\s+many)\b/i.test(m[1].trim())) {
      const body = m[1].trim();
      const q = new RegExp(`^(${Q}\\d+${Q})\\s+(?:(?:in|under|on|for)\\s+(?:the\\s+)?)?(?:column\\s+)?(.+?)(?:\\s+column)?$`).exec(body)
        ?? new RegExp(`^(.+?)\\s+(?:in|under|on)\\s+(?:the\\s+)?(?:column\\s+)?(.+?)(?:\\s+column)?$`, 'i').exec(body);
      let cond: Cond | null = null;
      if (q) cond = { column: val(q[2]), op: 'eq', value: val(q[1]) };
      else {
        // "xyz name": the last words are a heading
        const ws = body.split(' ');
        const hs = knownHeaders();
        for (let k = Math.min(3, ws.length - 1); k >= 1 && !cond; k--) {
          const colWords = ws.slice(-k).join(' ');
          if ((hs.length && matchHeaders(colWords, hs).length) || (!hs.length && k === 1 && /^(name|city|status|type|region|category|department|product|customer|client|id|code|location|state|country)$/i.test(colWords))) cond = { column: colWords, op: 'eq', value: val(ws.slice(0, -k).join(' ')) };
        }
      }
      if (cond && cond.value) {
        const full = withColumn(cond);
        if (full.column) column = full.column;
        filters.push(full);
        steps.push({ say: `Filter to rows where ${describeCond(full)}`, code: `sheet.filter(${condArgs(full)});` });
        lastWasFilter = true;
        continue;
      }
    }

    // create a sheet
    if ((m = new RegExp(`^(?:create|make|add|insert|open)\\s+(?:a\\s+)?(?:new\\s+)?(?:blank\\s+)?(?:sheet|tab|worksheet)(?:\\s+(?:called|named|name[d]?\\s+as|as|:))?\\s*${VV}?$`, 'i').exec(c))) {
      const name = m[1] ? val(m[1]) : '';
      if (name) { sheetName = name; filters = []; lastCreated = name; }
      steps.push({ say: name ? `Create a sheet "${name}"` : 'Create a new sheet', code: name ? `sheet = wb.sheetOrNew(${J(name)}); sheet.activate();` : 'sheet = wb.addSheet(); sheet.activate();' });
      continue;
    }

    // copy / save results to a sheet
    if ((m = new RegExp(`^(?:save|copy|paste|put|move|write|export|send|store|output|place|dump|keep|extract|filter|take|get|bring|show|list|pull|collect|gather|select|fetch)\\b(.*?)\\b(?:to|in|into|on|onto|as|under)\\s+(?:a\\s+|the\\s+)?(new\\s+)?(?:sheet|tab|worksheet|page)(?![a-z])\\s*(?:called|named|name[d]?\\s+as|name|as|:)?\\s*${VV}(?:\\s+(?:sheet|tab))?$`, 'i').exec(c))
      || (m = new RegExp(`^(?:save|copy|paste|put|move|write|export|send|store|output|place|filter|take|get|bring)\\b(.*?)\\b(?:to|in|into|on)\\s+(new\\s+)?${V}\\s+(?:sheet|tab)$`, 'i').exec(c))) {
      const target = val(m[3]);
      // "filter Amount > 100 into a new sheet called Big": the condition rides along
      const FILL = '(?:all|those|these|the|results?|rows?|data|output|them|it|matching|filtered|records?|entries|of|only|ones|lines|everything|and|then|items|out|that|this)\\b';
      const middle = tidyCond(m[1].replace(/,/g, ' ').trim().replace(new RegExp(`^(?:${FILL}\\s*)*`, 'i'), '').replace(new RegExp(`(?:\\s+${FILL})+$`, 'i'), '').trim());
      if (middle) {
        const cs = smartConds(middle, true);
        if (!cs.length) { problems.push(`I couldn't tell which rows to copy in: "${shown}". Try: copy rows where Name is "Raju" to a new sheet called B.`); continue; }
        for (const full of cs) { if (full.column) column = full.column; filters = [...filters.filter(f => f.column !== full.column), full]; }
      }
      const fs = filters.map(withColumn);
      const what = fs.length ? `rows where ${fs.map(describeCond).join(' and ')}` : 'all rows';
      const exists = sheets.has(target.toLowerCase());
      steps.push({
        say: `Copy ${what} to ${exists ? `sheet "${target}" (replacing what's there)` : `a new sheet "${target}"`}`,
        code: `{ const n = sheet.copyRowsTo(${J(target)}${fs.length ? `, ${condList(fs)}` : ''}); console.log(\`Copied \${n} row\${n === 1 ? '' : 's'} to "${target.replace(/[`$\\]/g, '')}"\`); }`,
      });
      continue;
    }

    // clear filters
    if (/^(?:clear|remove|turn\s+off|reset|delete)\s+(?:the\s+|all\s+)?filters?$/i.test(c)) {
      filters = [];
      steps.push({ say: 'Remove the filter', code: 'sheet.clearFilter();' });
      continue;
    }

    // filter
    if ((m = /^(?:add|apply|put|set|create|use)?\s*(?:an?\s+|the\s+)?(?:auto\s*)?filter(?:s)?\b(?!\s+out\b)(?!\s*views?\b)\s*(.*)$/i.exec(c))
      || (m = /^(?:keep|show|display|select|find|get|list)\s+(?:only\s+)?(?:the\s+)?(?:rows?|records?|entries|data|people|items)?\s*((?:where|with|whose|that|which|for|of)\b.*)$/i.exec(c))
      || (m = /^(?:only\s+(?:show|keep)|show\s+only|keep\s+only)\s+(.*)$/i.exec(c))
      || (m = /^((?:where|whose)\s+.*)$/i.exec(c))) {
      const body = tidyCond(m[1].trim());
      if (!body.replace(/\b(?:all|those|these|them|it|rows?|records?|entries|data|the|results?|matching|ones|everything|out|that|this)\b/gi, '').trim()) {
        // "filter all those": the filter from the earlier step
        if (filters.length) { lastWasFilter = true; continue; }
        problems.push(`What should be filtered? Try: filter Name is "Raju". (from "${shown}")`); continue;
      }
      const cs = smartConds(body.replace(/^(?:(?:all|those|these|every|only|the)\s+)+(?=\S)/i, ''), true);
      if (!cs.length) { problems.push(`I couldn't tell what to filter in: "${shown}". Try: filter Name is "Raju".`); continue; }
      for (const full of cs) {
        if (full.column) column = full.column;
        if (full.op === 'eq' && full.value) { lastPersonVal = full.value; }
        filters.push(full);
        steps.push({ say: `Filter to rows where ${describeCond(full)}${full.column ? '' : ' (in whichever column has it)'}`, code: `sheet.filter(${condArgs(full)});` });
      }
      lastWasFilter = true;
      continue;
    }

    // multi-column sum: "take sum of value of english_marks, hindi_marks, maths_marks and give that total value"
    if ((m = /^(?:take\s+|calculate\s+|find\s+|get\s+|give\s+(?:me\s+)?|show\s+)?(?:the\s+)?(?:sum|total)\s+(?:of\s+)?(?:values?\s+of\s+)?(.+?)(?:\s+and\s+give\s+(?:that\s+|the\s+)?total(?:\s+value)?|\s+and\s+show\s+(?:that\s+|the\s+)?total)?$/i.exec(c)) && !/\b(?:where|whose|for|in|with|among|across|by|per|each|wise|if|when)\b/i.test(m[1])) {
      const rawCols = m[1].split(new RegExp(`\\s*(?:${OR}|,|\\band\\b)\\s*`)).map(x => x.trim().replace(/^values?\s+of\s+/i, '').replace(/^column\s+/i, '').replace(/\s+column$/i, '')).filter(Boolean);
      if (rawCols.length > 1 || (rawCols.length === 1 && knownHeaders().length && matchHeaders(rawCols[0], knownHeaders()).length > 0)) {
        const matchedCols = rawCols.map(rc => {
          const hit = matchHeaders(rc, knownHeaders());
          return hit.length === 1 ? hit[0] : rc;
        });
        const conds = filters.map(withColumn);
        const what = `sum of ${matchedCols.join(', ')}${conds.length ? ' where ' + conds.map(describeCond).join(' and ') : ''}`;
        steps.push({
          say: `Calculate ${what}`,
          code: `{ var total = sheet.sumColumns(${J(matchedCols)}${conds.length ? `, ${condList(conds)}` : ''}); console.log(${J(`${what}:`)}, total); ui.alert(${J(`${what[0].toUpperCase()}${what.slice(1)}: `)} + total.toLocaleString(undefined, { maximumFractionDigits: 2 })); }`
        });
        continue;
      }
    }

    // write formatted sheet: "in that write in format name and in next column its total marks"
    if ((m = /^(?:and\s+)?(?:in\s+(?:that|it|this)\s+)?(?:write|put|set|output)\s+(?:in\s+)?(?:the\s+)?format\s*[:]?\s*(.+)$/i.exec(c))
      || (m = /^(?:and\s+)?(?:in\s+(?:that|it|this)\s+)?(?:format\s+)?(?:write|put|columns?)\s+([a-z0-9_-]+)\s+and\s+(?:in\s+next\s+column\s+(?:its\s+)?)?(.+)$/i.exec(c))) {
      let h1 = 'Name', h2 = 'Total Marks';
      if (m[2]) {
        h1 = m[1].trim().replace(/\b[a-z]/g, x => x.toUpperCase());
        h2 = m[2].trim().replace(/^(?:(?:in\s+)?next\s+column\s+(?:its\s+)?|its\s+)/i, '').replace(/\b[a-z]/g, x => x.toUpperCase());
      } else {
        const parts = m[1].split(/\s+and\s+(?:(?:in\s+)?next\s+column\s+(?:its\s+)?)?|,\s*/i);
        if (parts.length >= 2) {
          h1 = parts[0].trim().replace(/\b[a-z]/g, x => x.toUpperCase());
          h2 = parts[1].trim().replace(/^(?:(?:in\s+)?next\s+column\s+(?:its\s+)?|its\s+)/i, '').replace(/\b[a-z]/g, x => x.toUpperCase());
        }
      }
      // the person the total is for, or "Total" when the sentence named nobody
      const val1 = lastPersonVal ?? 'Total';
      // only a sheet this macro has just made is written over; otherwise the answer goes on a new
      // sheet, so the data being read is never wiped
      const madeSheet = steps.some(x => /\bwb\.(?:sheetOrNew|addSheet)\(/.test(x.code));
      let into = '';
      if (!madeSheet) {
        const taken = new Set(sheetNames.map(n => n.toLowerCase()));
        let name = 'Summary';
        for (let k = 2; taken.has(name.toLowerCase()); k++) name = `Summary ${k}`;
        into = `sheet = wb.sheetOrNew(${J(name)}); sheet.activate(); `;
      }
      steps.push({
        say: `Write ${h1} and ${h2} into ${madeSheet ? 'the new sheet' : 'a new sheet'}`,
        code: `{ ${into}sheet.clear(sheet.usedRange(), "all"); sheet.setValues("A1", [[${J(h1)}, ${J(h2)}], [${J(val1)}, typeof total !== 'undefined' ? total : 0]]); sheet.format("A1:B1", { bold: true }); }`
      });
      continue;
    }

    // delete a column: "delete column offered", "remove the Offered column"
    if ((m = new RegExp(`^(?:delete|remove|drop|get\\s+rid\\s+of)\\s+(?:the\\s+)?(?:whole\\s+|entire\\s+)?(?:column|field)\\s+(?:called\\s+|named\\s+)?${VV}$`, 'i').exec(c)) || (m = new RegExp(`^(?:delete|remove|drop|get\\s+rid\\s+of)\\s+(?:the\\s+)?${VV}\\s+(?:column|field)$`, 'i').exec(c))) {
      const col = columnFor(val(m[1])) ?? val(m[1]);
      steps.push({ say: `Delete the column ${col}`, code: `sheet.deleteColumn(${J(col)});` });
      continue;
    }
    // "sort by Location then by Aging descending": the next key of the same sort
    if ((m = /^(?:and\s+)?(?:then\s+)?by\s+(?:the\s+)?(.+?)\s*(?:in\s+)?(ascending|asc|a\s*(?:to|-)\s*z|smallest\s+first|lowest\s+first|low\s+to\s+high|descending|desc|z\s*(?:to|-)\s*a|largest\s+first|biggest\s+first|highest\s+first|high\s+to\s+low|newest\s+first|latest\s+first)?(?:\s+order)?$/i.exec(c)) && sortKeys.length) {
      const desc = !!m[2] && /desc|z\s*(?:to|-)\s*a|largest|biggest|highest|high\s+to|newest|latest/i.test(m[2]);
      sortKeys.push([val(m[1]), !desc]);
      const last = steps[steps.length - 1];
      last.say = `Sort by ${sortKeys.map(([k, asc]) => `${k} (${asc ? 'smallest / A first' : 'largest / Z first'})`).join(', then ')}`;
      last.code = `sheet.sortByMany(${J(sortKeys)});`;
      continue;
    }

    // delete rows where …
    if ((m = /^(?:delete|remove|drop|get\s+rid\s+of)\s+(?:all\s+)?(?:the\s+)?(?:rows?|records?|entries|lines)\s+(.*)$/i.exec(c))) {
      const cs = smartConds(m[1], false);
      if (!cs.length) { problems.push(`Which rows should go? Try: delete rows where Status is "Cancelled". (from "${shown}")`); continue; }
      steps.push({ say: `Delete rows where ${cs.map(describeCond).join(' and ')}`, code: `console.log(\`Deleted \${sheet.deleteRowsWhere(${condList(cs)})} rows\`);` });
      continue;
    }

    // duplicates
    if (/\b(?:remove|delete|drop|get\s+rid\s+of|clean|take\s+out|eliminate|clear|no)\b.*\b(?:duplicates?|repeats?|repeated(?:\s+rows)?|copies)\b|\bde-?dup(?:e|licate)?\b|\bunique\s+rows\s+only\b/i.test(lc)) {
      steps.push({ say: 'Remove duplicate rows', code: 'console.log(`Removed ${sheet.removeDuplicates()} duplicate rows`);' });
      continue;
    }

    // delete / hide / unhide / rename sheet
    if ((m = new RegExp(`^(?:delete|remove|drop|close)\\s+(?:the\\s+)?(?:sheet|tab|worksheet)(?![a-z])\\s*(?:called|named)?\\s*${V}$`, 'i').exec(c)) || (m = new RegExp(`^(?:delete|remove|drop)\\s+(?:the\\s+)?${V}\\s+(?:sheet|tab|worksheet)$`, 'i').exec(c))) {
      const name = sheetExpr(val(m[1]));
      steps.push({ say: `Delete sheet "${name}"`, code: `wb.deleteSheet(${J(name)});` });
      continue;
    }
    if ((m = new RegExp(`^(hide|unhide|show)\\s+(?:the\\s+)?(?:sheet|tab|worksheet)(?![a-z])\\s*(?:called|named)?\\s*${V}?$`, 'i').exec(c)) || (m = /^(hide|unhide)\s+(?:it|this(?:\s+sheet)?)$/i.exec(c))
      || ((m = new RegExp(`^(hide|unhide|show)\\s+(?:the\\s+)?${VV}\\s+(?:sheet|tab|worksheet)$`, 'i').exec(c)) && isSheet(val(m[2])))) {
      const hide = m[1].toLowerCase() === 'hide';
      const name = m[2] ? sheetExpr(val(m[2])) : null;
      steps.push({ say: `${hide ? 'Hide' : 'Unhide'} sheet ${name ? `"${name}"` : '(this one)'}`, code: `wb.${hide ? 'hideSheet' : 'unhideSheet'}(${name ? J(name) : 'sheet.name'});` });
      continue;
    }
    if ((m = new RegExp(`^(protect|unprotect)\\s+(?:the\\s+)?(?:sheet|tab|worksheet)(?![a-z])\\s*(?:called|named)?\\s*${V}?(?:\\s+with\\s+(?:the\\s+)?password\\s+${V})?$`, 'i').exec(c)) || (m = /^(protect|unprotect)\s+(?:it|this(?:\s+sheet)?)()$/i.exec(c))
      || ((m = new RegExp(`^(protect|unprotect)\\s+(?:the\\s+)?${VV}\\s+(?:sheet|tab|worksheet)$`, 'i').exec(c)) && isSheet(val(m[2])))) {
      const protect = m[1].toLowerCase() === 'protect';
      const name = m[2] ? sheetExpr(val(m[2])) : null;
      const pw = m[3] ? val(m[3]) : null;
      steps.push({ say: `${protect ? 'Protect' : 'Unprotect'} sheet ${name ? `"${name}"` : '(this one)'}`, code: `wb.${protect ? 'protectSheet' : 'unprotectSheet'}(${name ? J(name) : 'sheet.name'}${pw ? `, ${J(pw)}` : ''});` });
      continue;
    }
    // protect / unprotect the whole workbook (structure, not a sheet's cells)
    if ((m = new RegExp(`^(protect|unprotect)\\s+(?:the\\s+)?workbook(?:\\s+with\\s+(?:the\\s+)?password\\s+${V})?$`, 'i').exec(c))) {
      const protect = m[1].toLowerCase() === 'protect';
      const pw = m[2] ? val(m[2]) : null;
      steps.push({ say: `${protect ? 'Protect' : 'Unprotect'} the workbook`, code: `wb.${protect ? 'protectWorkbook' : 'unprotectWorkbook'}(${pw ? J(pw) : ''});` });
      continue;
    }
    // wrap / unwrap text in a column
    if ((m = new RegExp(`^(?:wrap|unwrap)\\s+text\\s+(?:in|for|on)\\s+(?:the\\s+)?${VV}(?:\\s+column)?$`, 'i').exec(c))) {
      const wrap = /^wrap/i.test(c), col = val(m[1]);
      steps.push({ say: `${wrap ? 'Wrap' : 'Unwrap'} text in ${col}`, code: `sheet.wrapColumn(${J(col)}, ${wrap});` });
      continue;
    }
    if ((m = new RegExp(`^rename\\s+(?:the\\s+)?(?:sheet|tab)?\\s*(?:${V}\\s+)?(?:to|as)\\s+${V}$`, 'i').exec(c)) || (m = new RegExp(`^rename\\s+(?:it|this(?:\\s+sheet)?)()\\s+(?:to|as)\\s+${V}$`, 'i').exec(c))) {
      const from = m[1] ? sheetExpr(val(m[1])) : null, to = val(m[2]);
      steps.push({ say: `Rename sheet ${from ? `"${from}"` : '(this one)'} to "${to}"`, code: from ? `wb.sheet(${J(from)}).rename(${J(to)});` : `sheet.rename(${J(to)});` });
      if (!from || from === sheetName) sheetName = to;
      continue;
    }

    // duplicate sheet: "duplicate this sheet as Backup", "make a copy of the sheet Orders called Backup",
    // "copy the sheet Sales to Sales2024", or with no new name at all ("duplicate this sheet")
    if ((m = new RegExp(`^(?:duplicate|clone)\\s+(?:the\\s+)?(?:sheet|tab)?\\s*(?:${V}\\s+)?(?:as|called|named|to)\\s+${V}$`, 'i').exec(c))
      || (m = new RegExp(`^(?:duplicate|clone)\\s+(?:it|this(?:\\s+sheet)?)()\\s+(?:as|called|named|to)\\s+${V}$`, 'i').exec(c))
      || (m = new RegExp(`^(?:make\\s+(?:a\\s+)?copy\\s+of|copy)\\s+(?:the\\s+)?(?:sheet|tab)?\\s*(?:${V}\\s+)?(?:as|called|named|to)\\s+${V}$`, 'i').exec(c))
      || (m = new RegExp(`^(?:make\\s+(?:a\\s+)?copy\\s+of|copy)\\s+(?:it|this(?:\\s+sheet)?)()\\s+(?:as|called|named|to)\\s+${V}$`, 'i').exec(c))
      || (m = new RegExp(`^(?:duplicate|clone)\\s+(?:the\\s+)?(?:sheet|tab)?\\s*${V}?$`, 'i').exec(c))
      || (m = /^(?:duplicate|clone)\s+(?:it|this(?:\s+sheet)?)$/i.exec(c))) {
      const from = m[1] ? sheetExpr(val(m[1])) : null;
      const to = m[2] ? val(m[2]) : null;
      steps.push({ say: `Duplicate sheet ${from ? `"${from}"` : '(this one)'}${to ? ` as "${to}"` : ''}`, code: `${from ? `wb.sheet(${J(from)})` : 'sheet'}.duplicate(${to ? J(to) : ''});` });
      continue;
    }

    // sort
    if ((m = /^(?:sort|order|arrange|rank)\s+(?:the\s+)?(?:data|rows|table|sheet|list|it)?\s*(?:by|on|using|according\s+to)?\s*(?:the\s+)?(?:column\s+)?(.*?)\s*(?:in\s+)?(ascending|asc|a\s*(?:to|-)\s*z|smallest\s+first|lowest\s+first|low\s+to\s+high|oldest\s+first|increasing|descending|desc|z\s*(?:to|-)\s*a|largest\s+first|biggest\s+first|highest\s+first|high\s+to\s+low|newest\s+first|latest\s+first|decreasing)?(?:\s+order)?$/i.exec(c))) {
      const col = m[1] ? val(m[1]) : column;
      if (!col) { problems.push(`Which column should I sort by? (from "${shown}")`); continue; }
      const desc = !!m[2] && /desc|z\s*(?:to|-)\s*a|largest|biggest|highest|high\s+to|newest|latest|decreas/i.test(m[2]);
      steps.push({ say: `Sort by ${col}, ${desc ? 'largest / Z first' : 'smallest / A first'}`, code: `sheet.sortBy(${J(col)}, ${!desc});` });
      sortKeys = [[col, !desc]];
      continue;
    }

    // highlight
    if ((m = /^(?:highlight|colou?r|mark|shade|flag|paint|fill)\s+(.*)$/i.exec(c))) {
      // the colour can be anywhere: "colour the rows red where …", "highlight … in orange"
      let colorWord = 'yellow', hadColor = false;
      const body = m[1].replace(/\b(?:in|with|as|using)?\s*(red|green|yellow|blue|orange|purple|pink|grey|gray)\b(?:\s+colou?r)?/i, (_x, k: string) => { colorWord = k.toLowerCase(); hadColor = true; return ' '; })
        .replace(/^\s*(?:the\s+)?(?:rows?|cells?|values?|records?|entries|everything|all)?\s*/i, '').trim();
      const cs = smartConds(body, true);
      if (!cs.length) { problems.push(`What should be highlighted? Try: highlight rows where Amount > 1000. (from "${shown}")`); continue; }
      steps.push({ say: `Highlight rows where ${cs.map(describeCond).join(' and ')}${hadColor ? ` in ${colorWord}` : ''}`, code: `console.log(\`Highlighted \${sheet.highlightWhere(${condList(cs)}, 'eq', '', ${J(COLORS[colorWord])})} rows\`);` });
      continue;
    }

    // bold / italic / underline header
    if (/\bbold\b/.test(lc) && /\b(?:header|headers|heading|headings|first\s+row|titles?|top\s+row)\b/.test(lc)) {
      steps.push({ say: 'Make the heading row bold', code: 'sheet.boldHeader();' });
      continue;
    }
    if (/\bitalic(?:ize|ise)?\b/.test(lc) && /\b(?:header|headers|heading|headings|first\s+row|titles?|top\s+row)\b/.test(lc)) {
      steps.push({ say: 'Italicize the heading row', code: 'sheet.italicHeader();' });
      continue;
    }
    if (/\bunderlin(?:e|ed|ing)\b/.test(lc) && /\b(?:header|headers|heading|headings|first\s+row|titles?|top\s+row)\b/.test(lc)) {
      steps.push({ say: 'Underline the heading row', code: 'sheet.underlineHeader();' });
      continue;
    }

    // freeze
    if ((m = /^freeze\s+(?:the\s+)?(top\s+row|header(?:s|\s+row)?|heading(?:s|\s+row)?|first\s+row|first\s+column|panes?)$/i.exec(c))) {
      const col = /column/i.test(m[1]);
      steps.push({ say: col ? 'Freeze the first column' : 'Freeze the top row', code: col ? 'sheet.freeze(0, 1);' : 'sheet.freeze(1);' });
      continue;
    }
    // unfreeze ("unlock"/"unpin"/"unfix"/"unstick" only count here with a row/column/panes word next to
    // them, since "unlock the sheet" on its own means unprotect, not unfreeze)
    if (/^(?:unfreeze|un-freeze|remove\s+the\s+freeze)(?:\s+(?:the\s+)?(?:top\s+row|header(?:s|\s+row)?|heading(?:s|\s+row)?|first\s+row|first\s+column|panes?|sheet|tab|worksheet))?$/i.test(c)
      || /^(?:unlock|unpin|unfix|unstick)\s+(?:the\s+)?(?:top\s+row|header(?:s|\s+row)?|heading(?:s|\s+row)?|first\s+row|first\s+column|panes?)$/i.test(c)) {
      steps.push({ say: 'Unfreeze panes', code: 'sheet.freeze(0, 0);' });
      continue;
    }

    // insert row(s): "insert a row at the top", "insert 2 rows at row 3", "insert a row above/below row 5"
    if ((m = /^insert\s+(?:(?:a|an)\s+|(\d+)\s+)?rows?\s+at\s+the\s+top$/i.exec(c))) {
      const n = m[1] ? +m[1] : 1;
      steps.push({ say: `Insert ${n === 1 ? 'a row' : `${n} rows`} at the top`, code: `sheet.insertRows(1, ${n});` });
      continue;
    }
    if ((m = /^insert\s+(?:(?:a|an)\s+|(\d+)\s+)?rows?\s+(?:at|above)\s+row\s+(\d+)$/i.exec(c))) {
      const n = m[1] ? +m[1] : 1, row = +m[2];
      steps.push({ say: `Insert ${n === 1 ? 'a row' : `${n} rows`} at row ${row}`, code: `sheet.insertRows(${row}, ${n});` });
      continue;
    }
    if ((m = /^insert\s+(?:(?:a|an)\s+|(\d+)\s+)?rows?\s+below\s+row\s+(\d+)$/i.exec(c))) {
      const n = m[1] ? +m[1] : 1, row = +m[2] + 1;
      steps.push({ say: `Insert ${n === 1 ? 'a row' : `${n} rows`} at row ${row}`, code: `sheet.insertRows(${row}, ${n});` });
      continue;
    }

    // insert column: "insert a column before Sales", "insert a column after Segment"
    if ((m = new RegExp(`^insert\\s+(?:a\\s+)?column\\s+(before|after)\\s+(?:the\\s+)?${VV}(?:\\s+column)?$`, 'i').exec(c))) {
      const col = val(m[2]), after = m[1].toLowerCase() === 'after';
      steps.push({ say: `Insert a column ${after ? 'after' : 'before'} ${col}`, code: `sheet.insertColumn${after ? 'After' : 'Before'}(${J(col)});` });
      continue;
    }

    // row height: "set the row height of row 1 to 30"
    if ((m = /^(?:set|change)\s+(?:the\s+)?row\s+height\s+of\s+row\s+(\d+)\s+to\s+(\d+(?:\.\d+)?)$/i.exec(c))) {
      const row = +m[1], h = +m[2];
      steps.push({ say: `Set the height of row ${row} to ${h}`, code: `sheet.setRowHeight(${row}, ${h});` });
      continue;
    }

    // autofilter: "turn on/add autofilter", "turn off/remove autofilter"
    if (/^(?:turn\s+on|enable|add|apply)\s+(?:the\s+)?auto-?filter(?:\s+(?:to|on|for)\s+this\s+sheet)?$/i.test(c)) {
      steps.push({ say: 'Turn on autofilter', code: 'sheet.setAutoFilter(true);' });
      continue;
    }
    if (/^(?:turn\s+off|disable|remove|clear)\s+(?:the\s+)?auto-?filter(?:\s+(?:from|on|for)\s+this\s+sheet)?$/i.test(c)) {
      steps.push({ say: 'Turn off autofilter', code: 'sheet.setAutoFilter(false);' });
      continue;
    }

    // align a column: "center-align the Sales column", "left align the Name column"
    if ((m = new RegExp(`^(left|center|centre|right)[\\s-]?align\\s+(?:the\\s+)?${VV}(?:\\s+column)?$`, 'i').exec(c))) {
      const align = m[1].toLowerCase() === 'centre' ? 'center' : m[1].toLowerCase(), col = val(m[2]);
      steps.push({ say: `${align[0].toUpperCase()}${align.slice(1)}-align ${col}`, code: `sheet.alignColumn(${J(col)}, ${J(align)});` });
      continue;
    }
    // "align the Sales column right/left/center"
    if ((m = new RegExp(`^align\\s+(?:the\\s+)?${VV}\\s+column\\s+(left|center|centre|right)$`, 'i').exec(c))) {
      const col = val(m[1]), align = m[2].toLowerCase() === 'centre' ? 'center' : m[2].toLowerCase();
      steps.push({ say: `${align[0].toUpperCase()}${align.slice(1)}-align ${col}`, code: `sheet.alignColumn(${J(col)}, ${J(align)});` });
      continue;
    }

    // border around a range: "add a border around A1:C10", "put a border around A1:C10"
    if ((m = new RegExp(`^(?:add|put|draw)\\s+(?:a\\s+)?border\\s+around\\s+${V}\\s*(?:to|through|:)\\s*${V}$`, 'i').exec(c))) {
      const range = `${val(m[1])}:${val(m[2])}`;
      steps.push({ say: `Add a border around ${range}`, code: `sheet.borderRange(${J(range)});` });
      continue;
    }

    // tidy a sheet: "tidy up the sheet", "auto-format the sheet", "clean up this sheet"
    if (/^(?:tidy\s+up|auto-?format|clean\s+up)\s+(?:the|this)\s+sheet$/i.test(c)) {
      steps.push({ say: 'Tidy up the sheet', code: 'console.log(`Tidied up the sheet: ${sheet.autoFormat().join(\'; \') || \'nothing to change\'}`);' });
      continue;
    }

    // color scales and data bars (conditional formatting): "add a color scale to B2:B10", "add data bars to B2:B10"
    if ((m = new RegExp(`^add\\s+(?:a\\s+)?colou?r\\s+scale\\s+(?:to|on|in)\\s+${V}\\s*(?:to|through|:)\\s*${V}$`, 'i').exec(c))) {
      const range = `${val(m[1])}:${val(m[2])}`;
      steps.push({ say: `Add a colour scale to ${range}`, code: `sheet.addColorScale(${J(range)});` });
      continue;
    }
    if ((m = new RegExp(`^add\\s+data\\s+bars\\s+(?:to|on|in)\\s+${V}\\s*(?:to|through|:)\\s*${V}$`, 'i').exec(c))) {
      const range = `${val(m[1])}:${val(m[2])}`;
      steps.push({ say: `Add data bars to ${range}`, code: `sheet.addDataBars(${J(range)});` });
      continue;
    }
    if ((m = new RegExp(`^(?:remove|delete|clear)\\s+(?:the\\s+)?conditional\\s+format(?:ting)?\\s+(?:from|on)\\s+${V}\\s*(?:to|through|:)\\s*${V}$`, 'i').exec(c))) {
      const range = `${val(m[1])}:${val(m[2])}`;
      steps.push({ say: `Remove conditional formatting from ${range}`, code: `sheet.removeConditionalFormat(${J(range)});` });
      continue;
    }

    // comments: "add a comment to A1 saying Check this", "resolve the comment on A1", "delete the comment on A1"
    if ((m = new RegExp(`^add\\s+(?:a\\s+)?comment\\s+(?:to|on)\\s+${V}\\s+saying\\s+${VV}$`, 'i').exec(c))
      || (m = new RegExp(`^add\\s+(?:a\\s+)?comment\\s+saying\\s+${VV}\\s+(?:to|on)\\s+${V}$`, 'i').exec(c))) {
      const atStart = /^add\s+(?:a\s+)?comment\s+(?:to|on)/i.test(c);
      const cellRef = val(atStart ? m[1] : m[2]), text = val(atStart ? m[2] : m[1]);
      steps.push({ say: `Add a comment to ${cellRef}`, code: `sheet.addComment(${J(cellRef)}, ${J(text)});` });
      continue;
    }
    if ((m = new RegExp(`^(?:resolve|reopen)\\s+(?:the\\s+)?comment\\s+(?:on|at)\\s+${V}$`, 'i').exec(c))) {
      const cellRef = val(m[1]), resolved = /^resolve/i.test(c);
      steps.push({ say: `${resolved ? 'Resolve' : 'Reopen'} the comment on ${cellRef}`, code: `sheet.resolveComment(${J(cellRef)}, ${resolved});` });
      continue;
    }
    if ((m = new RegExp(`^(?:remove|delete)\\s+(?:the\\s+)?comment\\s+(?:from|on)\\s+${V}$`, 'i').exec(c))) {
      const cellRef = val(m[1]);
      steps.push({ say: `Remove the comment from ${cellRef}`, code: `sheet.deleteComment(${J(cellRef)});` });
      continue;
    }

    // text to columns: "split A1:A10 into columns using a comma", "split the text in A1:A10 by comma"
    if ((m = new RegExp(`^split\\s+(?:the\\s+text\\s+in\\s+)?${V}\\s*(?:to|through|:)\\s*${V}\\s+(?:into\\s+columns\\s+)?(?:using|by)\\s+(?:a\\s+)?${VV}$`, 'i').exec(c))) {
      const range = `${val(m[1])}:${val(m[2])}`, raw = val(m[3]).toLowerCase();
      const delim = raw === 'comma' ? ',' : raw === 'space' ? ' ' : raw === 'tab' ? '\t' : raw === 'semicolon' ? ';' : raw === 'pipe' ? '|' : raw;
      steps.push({ say: `Split ${range} into columns using "${delim}"`, code: `sheet.textToColumns(${J(range)}, ${J(delim)});` });
      continue;
    }

    // unlock / lock a range for editing on a protected sheet: "unlock the range A1:A10", "lock A1:A10"
    if ((m = new RegExp(`^(unlock|lock)\\s+(?:the\\s+range\\s+)?${V}\\s*(?:to|through|:)\\s*${V}$`, 'i').exec(c))) {
      const unlock = m[1].toLowerCase() === 'unlock', range = `${val(m[2])}:${val(m[3])}`;
      steps.push({ say: `${unlock ? 'Unlock' : 'Lock'} ${range}`, code: `sheet.setUnlocked(${J(range)}, ${unlock});` });
      continue;
    }

    // autofit columns: "autofit all columns to content", "autofit the columns", "autofit column width"
    if (/^auto-?fit\s+(?:all\s+)?(?:the\s+)?columns?(?:\s+(?:width|to\s+(?:content|fit)))?$/i.test(c)) {
      steps.push({ say: 'Autofit the columns to their content', code: 'sheet.autoFitColumns();' });
      continue;
    }

    // page breaks: "insert a page break before row 20", "insert a page break before column C", "insert a page break at B20"
    if ((m = new RegExp(`^(?:insert|add)\\s+(?:a\\s+)?page\\s*-?break\\s+before\\s+row\\s+(\\d+)$`, 'i').exec(c))) {
      const cellRef = `A${m[1]}`;
      steps.push({ say: `Insert a page break before row ${m[1]}`, code: `sheet.insertPageBreak(${J(cellRef)});` });
      continue;
    }
    if ((m = new RegExp(`^(?:insert|add)\\s+(?:a\\s+)?page\\s*-?break\\s+before\\s+column\\s+${V}$`, 'i').exec(c))) {
      const col = val(m[1]), cellRef = `${col}1`;
      steps.push({ say: `Insert a page break before column ${col}`, code: `sheet.insertPageBreak(${J(cellRef)});` });
      continue;
    }
    if ((m = new RegExp(`^(?:insert|add)\\s+(?:a\\s+)?page\\s*-?break\\s+(?:at|on)\\s+${V}$`, 'i').exec(c))) {
      const cellRef = val(m[1]);
      steps.push({ say: `Insert a page break at ${cellRef}`, code: `sheet.insertPageBreak(${J(cellRef)});` });
      continue;
    }
    if ((m = new RegExp(`^(?:remove|delete)\\s+(?:the\\s+)?page\\s*-?break\\s+before\\s+row\\s+(\\d+)$`, 'i').exec(c))) {
      const cellRef = `A${m[1]}`;
      steps.push({ say: `Remove the page break before row ${m[1]}`, code: `sheet.removePageBreak(${J(cellRef)});` });
      continue;
    }
    if ((m = new RegExp(`^(?:remove|delete)\\s+(?:the\\s+)?page\\s*-?break\\s+before\\s+column\\s+${V}$`, 'i').exec(c))) {
      const col = val(m[1]), cellRef = `${col}1`;
      steps.push({ say: `Remove the page break before column ${col}`, code: `sheet.removePageBreak(${J(cellRef)});` });
      continue;
    }
    if ((m = new RegExp(`^(?:remove|delete)\\s+(?:the\\s+)?page\\s*-?break\\s+(?:at|on)\\s+${V}$`, 'i').exec(c))) {
      const cellRef = val(m[1]);
      steps.push({ say: `Remove the page break at ${cellRef}`, code: `sheet.removePageBreak(${J(cellRef)});` });
      continue;
    }
    if (/^(?:remove|delete|reset)\s+all\s+page\s*-?breaks$/i.test(c)) {
      steps.push({ say: 'Reset all page breaks', code: 'sheet.resetPageBreaks();' });
      continue;
    }

    // filter views: "create a filter view from A1:C10 named Open orders", "show the filter view Open orders",
    // "close the filter view", "rename the filter view Open orders to Active", "delete/duplicate the filter view Open orders"
    if ((m = new RegExp(`^(?:create|make)\\s+(?:a\\s+)?filter\\s+view\\s+(?:from\\s+${V}\\s*(?:to|through|:)\\s*${V})\\s+(?:named|called)\\s+${VV}$`, 'i').exec(c))
      || (m = new RegExp(`^(?:create|make)\\s+(?:a\\s+)?filter\\s+view\\s+(?:named|called)\\s+${VV}\\s+from\\s+${V}\\s*(?:to|through|:)\\s*${V}$`, 'i').exec(c))) {
      const fromStart = /^(?:create|make)\s+(?:a\s+)?filter\s+view\s+from/i.test(c);
      const range = fromStart ? `${val(m[1])}:${val(m[2])}` : `${val(m[2])}:${val(m[3])}`, name = val(fromStart ? m[3] : m[1]);
      steps.push({ say: `Create a filter view "${name}" from ${range}`, code: `sheet.createFilterView(${J(range)}, ${J(name)});` });
      continue;
    }
    if ((m = new RegExp(`^show\\s+(?:the\\s+)?filter\\s+view\\s+${VV}$`, 'i').exec(c))) {
      const name = val(m[1]);
      steps.push({ say: `Show the filter view "${name}"`, code: `sheet.showFilterView(${J(name)});` });
      continue;
    }
    if (/^close\s+(?:the\s+)?filter\s+view$/i.test(c)) {
      steps.push({ say: 'Close the filter view', code: 'sheet.showFilterView();' });
      continue;
    }
    if ((m = new RegExp(`^rename\\s+(?:the\\s+)?filter\\s+view\\s+${VV}\\s+to\\s+${VV}$`, 'i').exec(c))) {
      const name = val(m[1]), newName = val(m[2]);
      steps.push({ say: `Rename the filter view "${name}" to "${newName}"`, code: `sheet.renameFilterView(${J(name)}, ${J(newName)});` });
      continue;
    }
    if ((m = new RegExp(`^(?:remove|delete)\\s+(?:the\\s+)?filter\\s+view\\s+${VV}$`, 'i').exec(c))) {
      const name = val(m[1]);
      steps.push({ say: `Delete the filter view "${name}"`, code: `sheet.deleteFilterView(${J(name)});` });
      continue;
    }
    if ((m = new RegExp(`^duplicate\\s+(?:the\\s+)?filter\\s+view\\s+${VV}$`, 'i').exec(c))) {
      const name = val(m[1]);
      steps.push({ say: `Duplicate the filter view "${name}"`, code: `sheet.duplicateFilterView(${J(name)});` });
      continue;
    }

    // named ranges: "name the range A1:A10 Prices", "name A1:A10 as Prices", "remove the name Prices"
    if ((m = new RegExp(`^name\\s+(?:the\\s+range\\s+)?${V}\\s*(?:to|through|:)\\s*${V}\\s+(?:as\\s+)?${V}$`, 'i').exec(c))) {
      const range = `${val(m[1])}:${val(m[2])}`, name = val(m[3]);
      steps.push({ say: `Name ${range} as ${name}`, code: `sheet.nameRange(${J(range)}, ${J(name)});` });
      continue;
    }
    if ((m = new RegExp(`^(?:remove|delete)\\s+(?:the\\s+)?name(?:d\\s+range)?\\s+${V}$`, 'i').exec(c))) {
      const name = val(m[1]);
      steps.push({ say: `Remove the name ${name}`, code: `sheet.deleteName(${J(name)});` });
      continue;
    }

    // dropdown lists (data validation): "add a dropdown to B2:B10 with values Yes, No", "remove the dropdown from B2:B10"
    if ((m = new RegExp(`^add\\s+(?:a\\s+)?drop-?down(?:\\s+list)?\\s+(?:to|in|on)\\s+${V}\\s*(?:to|through|:)\\s*${V}\\s+with\\s+values?\\s+(.+)$`, 'i').exec(c))) {
      const range = `${val(m[1])}:${val(m[2])}`, options = val(m[3]).replace(/\s*,?\s+and\s+/i, ', ').split(/\s*,\s*/).filter(Boolean);
      steps.push({ say: `Add a dropdown to ${range} with ${options.join(', ')}`, code: `sheet.addDropdown(${J(range)}, ${J(options)});` });
      continue;
    }
    if ((m = new RegExp(`^(?:remove|delete)\\s+(?:the\\s+)?drop-?down(?:\\s+list)?\\s+(?:from|on)\\s+${V}\\s*(?:to|through|:)\\s*${V}$`, 'i').exec(c))) {
      const range = `${val(m[1])}:${val(m[2])}`;
      steps.push({ say: `Remove the dropdown from ${range}`, code: `sheet.removeDropdown(${J(range)});` });
      continue;
    }

    // cell notes: "add a note to A1 saying Follow up", "add a note saying Follow up to A1", "remove the note from A1"
    if ((m = new RegExp(`^add\\s+(?:a\\s+)?note\\s+(?:to|on)\\s+${V}\\s+saying\\s+${VV}$`, 'i').exec(c))
      || (m = new RegExp(`^add\\s+(?:a\\s+)?note\\s+saying\\s+${VV}\\s+(?:to|on)\\s+${V}$`, 'i').exec(c))) {
      const atStart = /^add\s+(?:a\s+)?note\s+(?:to|on)/i.test(c);
      const cellRef = val(atStart ? m[1] : m[2]), text = val(atStart ? m[2] : m[1]);
      steps.push({ say: `Add a note to ${cellRef}`, code: `sheet.setNote(${J(cellRef)}, ${J(text)});` });
      continue;
    }
    if ((m = new RegExp(`^(?:remove|delete)\\s+(?:the\\s+)?note\\s+(?:from|on)\\s+${V}$`, 'i').exec(c))) {
      const cellRef = val(m[1]);
      steps.push({ say: `Remove the note from ${cellRef}`, code: `sheet.setNote(${J(cellRef)}, null);` });
      continue;
    }

    // hyperlinks: "link A1 to https://example.com", "add a link in A1 to https://example.com", "remove the link from A1"
    if ((m = new RegExp(`^link\\s+${V}\\s+to\\s+(\\S+)$`, 'i').exec(c))
      || (m = new RegExp(`^add\\s+(?:a\\s+)?(?:hyper-?)?link\\s+(?:in|on|at)\\s+${V}\\s+to\\s+(\\S+)$`, 'i').exec(c))) {
      const cellRef = val(m[1]), url = val(m[2]);
      steps.push({ say: `Link ${cellRef} to ${url}`, code: `sheet.setLink(${J(cellRef)}, ${J(url)});` });
      continue;
    }
    if ((m = new RegExp(`^(?:remove|delete)\\s+(?:the\\s+)?(?:hyper-?)?link\\s+(?:from|on)\\s+${V}$`, 'i').exec(c))) {
      const cellRef = val(m[1]);
      steps.push({ say: `Remove the link from ${cellRef}`, code: `sheet.setLink(${J(cellRef)}, null);` });
      continue;
    }

    // checkboxes: "add checkboxes to A2:A10", "insert a checkbox in B3"
    if ((m = new RegExp(`^(?:add|insert)\\s+checkboxes?\\s+(?:to|in|into|on)\\s+${V}\\s*(?:to|through|:)\\s*${V}$`, 'i').exec(c))) {
      const range = `${val(m[1])}:${val(m[2])}`;
      steps.push({ say: `Add checkboxes to ${range}`, code: `sheet.insertCheckboxes(${J(range)});` });
      continue;
    }
    if ((m = new RegExp(`^(?:add|insert)\\s+(?:a\\s+)?checkbox(?:es)?\\s+(?:to|in|at|into|on)\\s+${V}$`, 'i').exec(c))) {
      const cellRef = val(m[1]);
      steps.push({ say: `Add a checkbox to ${cellRef}`, code: `sheet.insertCheckboxes(${J(cellRef)});` });
      continue;
    }

    // hide / unhide / show a column: "hide column C", "hide the Sales column", "unhide column C"
    if ((m = new RegExp(`^(hide|unhide|show)\\s+column\\s+${V}$`, 'i').exec(c))
      || (m = new RegExp(`^(hide|unhide|show)\\s+(?:the\\s+)?${VV}\\s+column$`, 'i').exec(c))) {
      const hide = m[1].toLowerCase() === 'hide', col = val(m[2]);
      steps.push({ say: `${hide ? 'Hide' : 'Unhide'} column ${col}`, code: `sheet.hideColumn(${J(col)}, ${hide});` });
      continue;
    }
    // hide / unhide / show a row: "hide row 5", "unhide row 5"
    if ((m = /^(hide|unhide|show)\s+(?:the\s+)?row\s+(\d+)$/i.exec(c))) {
      const hide = m[1].toLowerCase() === 'hide', row = +m[2];
      steps.push({ say: `${hide ? 'Hide' : 'Unhide'} row ${row}`, code: `sheet.hideRow(${row}, ${hide});` });
      continue;
    }

    // find and replace: "replace Pune with Mumbai", "find and replace all Jan with January"
    if ((m = new RegExp(`^(?:find\\s+and\\s+)?replace\\s+(?:all\\s+)?${VV}\\s+with\\s+${VV}$`, 'i').exec(c))) {
      const find = val(m[1]), replace = val(m[2]);
      steps.push({ say: `Replace "${find}" with "${replace}"`, code: `console.log(\`Replaced \${sheet.replaceAll(${J(find)}, ${J(replace)})} occurrence(s)\`);` });
      continue;
    }

    // merge / unmerge cells: "merge cells A1 to C1", "merge cells A1:C1", "unmerge cells A1:C1"
    if ((m = new RegExp(`^merge\\s+(?:the\\s+)?cells?\\s+(?:from\\s+)?${V}\\s*(?:to|through|:)\\s*${V}$`, 'i').exec(c))) {
      const range = `${val(m[1])}:${val(m[2])}`;
      steps.push({ say: `Merge cells ${range}`, code: `sheet.mergeCells(${J(range)});` });
      continue;
    }
    if ((m = new RegExp(`^(?:unmerge|split)\\s+(?:the\\s+)?(?:merged\\s+)?cells?\\s+(?:from\\s+)?${V}\\s*(?:to|through|:)\\s*${V}$`, 'i').exec(c))) {
      const range = `${val(m[1])}:${val(m[2])}`;
      steps.push({ say: `Unmerge cells ${range}`, code: `sheet.unmergeCells(${J(range)});` });
      continue;
    }

    // column width: "set the column width of Sales to 20", "set the width of the Sales column to 20"
    if ((m = new RegExp(`^(?:set|change)\\s+(?:the\\s+)?column\\s+width\\s+of\\s+(?:the\\s+)?${VV}\\s+to\\s+(\\d+(?:\\.\\d+)?)$`, 'i').exec(c))
      || (m = new RegExp(`^(?:set|change)\\s+(?:the\\s+)?width\\s+of\\s+(?:the\\s+)?${VV}\\s+column\\s+to\\s+(\\d+(?:\\.\\d+)?)$`, 'i').exec(c))) {
      const col = val(m[1]), w = +m[2];
      steps.push({ say: `Set the width of ${col} to ${w}`, code: `sheet.setColumnWidth(${J(col)}, ${w});` });
      continue;
    }

    // tab colour: "change the tab color of Orders to red", "remove the tab color"
    if ((m = new RegExp(`^(?:change|set)\\s+(?:the\\s+)?tab\\s+colou?r(?:\\s+of\\s+(?:the\\s+)?${VV})?\\s+to\\s+${VV}$`, 'i').exec(c))) {
      const name = m[1] ? sheetExpr(val(m[1])) : null;
      const colorWord = val(m[2]).toLowerCase().trim();
      const hex = COLORS[colorWord] ?? (/^#[0-9a-f]{3,8}$/i.test(colorWord) ? colorWord : null);
      if (!hex) { problems.push(`I don't know the color "${colorWord}". Try a name like red, blue or green, or a hex code like #ff0000.`); continue; }
      steps.push({ say: `Set the tab colour of ${name ? `"${name}"` : '(this one)'} to ${colorWord}`, code: `${name ? `wb.sheet(${J(name)})` : 'sheet'}.setTabColor(${J(hex)});` });
      continue;
    }
    if (/^(?:clear|remove)\s+(?:the\s+)?tab\s+colou?r$/i.test(c)) {
      steps.push({ say: 'Clear the tab colour', code: 'sheet.setTabColor();' });
      continue;
    }

    // format a column: "make created date column date format", "format aging as number with no decimals"
    if ((m = new RegExp(`^(?:make|set|change|convert|turn|format|put)\\s+(?:the\\s+)?(?:column\\s+)?${VV}(?:\\s+column)?\\s+(?:to\\s+|in\\s+|into\\s+|as\\s+)?(?:a\\s+|an\\s+)?(date|number|whole\\s+number|currency|money|percent(?:age)?|text)\\s+(?:format|style|type)$`, 'i').exec(c))) {
      const col = val(m[1]);
      const f = m[2].toLowerCase();
      const kind = /percent/.test(f) ? 'percent' : /date/.test(f) ? 'date' : /whole/.test(f) ? 'integer' : /number/.test(f) ? 'number' : f === 'text' ? 'text' : 'currency';
      steps.push({ say: `Format ${col} as ${kind}`, code: `sheet.formatColumn(${J(col)}, ${J(kind)});` });
      continue;
    }
    if ((m = new RegExp(`^(.*?)\\s+(?:with\\s+no|without(?:\\s+any)?|no)\\s+decimals?(?:\\s+places?)?$`, 'i').exec(c)) && /^(?:format|show|display|make|set|convert|change)\b/i.test(c)) {
      const col = m[1].replace(/^(?:format|show|display|make|set|convert|change)\s+(?:the\s+)?(?:column\s+)?/i, '').replace(/\s+(?:column)?\s*(?:as|in|to|into)\s+(?:a\s+)?(?:numbers?|integers?)$/i, '').replace(/\s+column$/i, '').trim();
      steps.push({ say: `Format ${col} as a whole number`, code: `sheet.formatColumn(${J(col)}, 'integer');` });
      continue;
    }
    // format a column
    if ((m = new RegExp(`^(?:format|show|display|make|set|convert|change)\\s+(?:the\\s+)?(?:column\\s+)?${V}(?:\\s+column)?\\s+(?:as|in|to|into)\\s+(?:a\\s+|an\\s+)?(currency|money|rupees?|inr|dollars?|usd|euros?|eur|pounds?|gbp|yen|jpy|dirhams?|aed|[a-z]{3}|percent(?:age)?s?|%|dates?|numbers?|integers?|whole\\s+numbers?|text)(?:\\s+(?:in\\s+)?([a-z]{3}))?$`, 'i').exec(c))) {
      const col = val(m[1]);
      const f = m[2].toLowerCase();
      const alias: Record<string, string> = { rupee: 'INR', rupees: 'INR', dollar: 'USD', dollars: 'USD', euro: 'EUR', euros: 'EUR', pound: 'GBP', pounds: 'GBP', yen: 'JPY', dirham: 'AED', dirhams: 'AED' };
      const code = m[3]?.toUpperCase() ?? alias[f] ?? (/^[a-z]{3}$/.test(f) && !['text'].includes(f) ? f.toUpperCase() : undefined);
      const kind = /percent|%/.test(f) ? 'percent' : /date/.test(f) ? 'date' : /integer|whole/.test(f) ? 'integer' : /number/.test(f) ? 'number' : f === 'text' ? 'text' : 'currency';
      steps.push({ say: `Format ${col} as ${kind}${kind === 'currency' && code ? ` (${code})` : ''}`, code: `sheet.formatColumn(${J(col)}, ${J(kind)}${kind === 'currency' && code ? `, ${J(code)}` : ''});` });
      continue;
    }

    // totals row
    if ((m = new RegExp(`^(?:add|insert|put|create|show|give|calculate)\\s+(?:a\\s+|the\\s+|me\\s+)?(?:grand\\s+)?totals?(?:\\s+row)?(?:\\s+(?:for|of|under|to|on)\\s+(?:the\\s+)?(?:column\\s+)?${VV})?(?:\\s+(?:at|to|in)\\s+(?:the\\s+)?(?:bottom|end|last\\s+row)(?:\\s+of\\s+(?:the\\s+)?(?:data|table|sheet))?)?$`, 'i').exec(c))
      || (m = /^(?:add|put)\s+(?:a\s+)?(?:row\s+)?(?:at|to)\s+(?:the\s+)?(?:bottom|end)\s+(?:with|for|showing)\s+(?:the\s+)?totals?()$/i.exec(c))) {
      const col = m[1] ? val(m[1]) : null;
      steps.push({ say: col ? `Add a Total row for ${col}` : 'Add a Total row under the data', code: `sheet.addTotalRow(${col ? `[${J(col)}]` : ''});` });
      continue;
    }

    // set a cell
    if ((m = new RegExp(`^(?:set|put|write|enter|type|fill)\\s+(?:cell\\s+)?([a-z]{1,3}\\d+)\\s+(?:to|=|as|with)\\s+${VV}$`, 'i').exec(c))
      || (m = new RegExp(`^(?:put|write|enter|type)\\s+${VV}\\s+(?:in|into|at|to)\\s+(?:cell\\s+)?([a-z]{1,3}\\d+)$`, 'i').exec(c))) {
      const [cell, v] = /^[a-z]{1,3}\d+$/i.test(m[1]) ? [m[1], m[2]] : [m[2], m[1]];
      const value = val(v);
      steps.push({ say: `Put ${value.startsWith('=') ? value : `"${value}"`} in ${cell.toUpperCase()}`, code: `sheet.setValue(${J(cell.toUpperCase())}, ${J(value)});` });
      continue;
    }

    // clear a range
    if ((m = /^(?:clear|empty|erase|blank)\s+(?:the\s+)?(?:cells?\s+|range\s+)?([a-z]{1,3}\d+(?::[a-z]{1,3}\d+)?)$/i.exec(c))) {
      steps.push({ say: `Clear ${m[1].toUpperCase()}`, code: `sheet.clear(${J(m[1].toUpperCase())});` });
      continue;
    }

    // chart
    if ((m = /^(?:add|insert|create|make|draw|show|plot|build)?\s*(?:a\s+|an\s+)?(line|bar|column|pie|donut|doughnut|area|scatter|waterfall|funnel|histogram|treemap|tree\s*map|sunburst|radar|spider|bubble|gauge|pareto|box(?:\s+and\s+whiskers?|\s+plot)?|heat\s*map|stock|polar(?:\s+area)?|kpi|card)?\s*(?:chart|graph|plot|visual)?\b(?:\s+(?:of|for)\s+.*)?$/i.exec(c)) && (/\b(?:chart|graph|plot|visual)\b/i.test(c) || /^(?:histogram|treemap|tree\s*map|sunburst|waterfall|pareto|heat\s*map|box\s+and\s+whiskers?)$/i.test(m[1] ?? ''))) {
      const word = (m[1] ?? 'column').toLowerCase().replace(/\s+/g, ' ');
      const type = word === 'doughnut' ? 'donut' : word.startsWith('box') ? 'boxWhisker' : word.startsWith('heat') ? 'heatmap' : word.startsWith('tree') ? 'treemap' : word.startsWith('polar') ? 'polarArea' : word === 'spider' ? 'radar' : word === 'card' ? 'kpi' : word;
      steps.push({ say: `Add a ${type} chart of the data`, code: `sheet.addChart(sheet.dataRange(), ${J(type)});` });
      continue;
    }

    // a single number about a column
    if ((m = new RegExp(`^(?:what\\s+is|what's|show|tell\\s+me|calculate|find|get|give\\s+me|display)?\\s*(?:the\\s+)?(${EXTRA_STAT}|sum|total|average|avg|mean|count|number|how\\s+many|maximum|max|highest|biggest|minimum|min|lowest|smallest)\\s+(?:of\\s+|in\\s+)?(?:the\\s+)?(?:column\\s+)?${VQ}$`, 'i').exec(c))) {
      const w = m[1].toLowerCase();
      const fn = fnOf(w);
      const col = val(m[2]);
      // "count rows where …", "average aging for pune": a condition rides along
      // "count rows where Skills contains java", "average Amount where City is Pune": a spelled-out condition
      const wm = /^(?:(?:rows?|records?|entries|lines|items|people)\s+|(.+?)\s+)?(?:where|whose|with|if|when)\s+(.+)$/i.exec(col);
      if (wm) {
        const conds = smartConds(wm[2], false).map(k => ({ ...k, value: valueCase.get(k.value.toLowerCase()) ?? k.value }));
        const on = wm[1] ? columnFor(val(wm[1])) : null;
        if (conds.length && (fn === 'count' ? !wm[1] || on : on)) { statStep(fn, fn === 'count' ? on : on, conds); continue; }
      }
      if (/^(?:rows?|records?|entries|lines|items)\b|\s(?:where|for|in|of|with|when|if|among|from|having|whose|at|on)\s/i.test(col) || (knownHeaders().length && !matchHeaders(col, knownHeaders()).length) || (fn === 'count' && indexOf().has(col.toLowerCase()))
        || (fn === 'count' && !knownHeaders().some(h => normHeader(h) === normHeader(col)) && condsFromText(col).length > 0)) {
        if (freeForm(c, shown)) continue;
      }
      statStep(fn, columnFor(col) ?? col, []);
      continue;
    }

    // "… where city is Pune and amount > 10": a bare condition right after a filter adds to it
    if (wasFilter) {
      const more = parseCond(c, false);
      if (more?.column) {
        filters.push(more);
        column = more.column;
        steps.push({ say: `Also filter to rows where ${describeCond(more)}`, code: `sheet.filter(${condArgs(more)});` });
        lastWasFilter = true;
        continue;
      }
    }
    if (freeForm(c, shown)) { lastWasFilter = steps[steps.length - 1]?.code.startsWith('sheet.filter(') ?? false; continue; }
    problems.push(`I didn't understand: "${shown}". Name a value from your data (like Pune) or a column (like Aging) and I'll pick it up.`);
  }
  applyCols();

  // copying rows to another sheet never changes the sheet they come from: the copy already carries
  // the conditions, so a filter set on the source only for that copy is dropped
  const pending: number[] = [];
  const drop = new Set<number>();
  steps.forEach((st, i) => {
    if (st.code.startsWith('sheet.filter(')) pending.push(i);
    else if (st.code.includes('sheet.copyRowsTo(')) { pending.forEach(k => drop.add(k)); pending.length = 0; }
    else if (/^sheet = wb\.sheet\(|sheet\.clearFilter\(\)/.test(st.code)) pending.length = 0;
  });
  if (drop.size) { const kept = steps.filter((_, i) => !drop.has(i)); steps.length = 0; steps.push(...kept); }

  const code = [
    `// Written in plain English:`,
    ...input.trim().split('\n').map(l => `//   ${l}`),
    '',
    ...steps.map((st, i) => `// ${i + 1}. ${st.say}\n${st.code}`),
  ].join('\n');
  return { steps, code, problems };
}

export const ENGLISH_EXAMPLES = [
  'show me only Pune rows',
  'i want all critical ones from Mumbai in a separate sheet called Mumbai critical',
  'how many orders were returned in the North',
  'go to sheet Sales, there is a column "Name", add a filter of "Raju" and save the results in a new sheet called Raju orders',
  'filter Amount greater than 1000 then copy the rows to a new sheet called Big deals',
  'go to sheet Sales. remove duplicates. sort by Amount descending. make the header bold. freeze the top row',
  'highlight rows where Status is "Pending" in yellow',
  'delete rows where Qty is empty, then add a total row',
  'format column Amount as currency in USD',
  'what is the average of Amount',
  'set B10 to 5 million by changing B2',
  'make a loan schedule for 50 lakh at 8.5% for 20 years',
  'show in lakhs, then show negatives in brackets',
];

