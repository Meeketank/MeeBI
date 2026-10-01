// Macros written in plain English, fully offline.
//
//   go to sheet a, there is a column "name", add a filter of "raju"
//   and save the results in a new sheet called b
//
// is translated into ordinary macro JavaScript (so it can be read, edited and
// saved like any macro) plus a numbered list of what each step will do.

import type { CondOp } from '../engine/types';
import { matchHeaders, distance } from './block';

export interface EnglishStep { say: string; code: string }
export interface EnglishProgram { steps: EnglishStep[]; code: string; problems: string[] }

type Cond = { column: string | null; op: CondOp; value: string; value2?: string };

const J = JSON.stringify;

// ── value placeholders: quoted text is lifted out before matching ───────
const Q = '\u0001';
function liftQuotes(text: string): { text: string; vals: string[] } {
  const vals: string[] = [];
  const t = text.replace(/"([^"]*)"|“([^”]*)”|'([^']*)'|‘([^’]*)’/g, (_m, a, b, c, d) => { vals.push(a ?? b ?? c ?? d ?? ''); return `${Q}${vals.length - 1}${Q}`; });
  return { text: t, vals };
}
const V = `(${Q}\\d+${Q}|[\\w.@%$₹€£#/\\-]+)`;
/** a value that may be several unquoted words (at the end of a clause) */
const VV = `(${Q}\\d+${Q}|[\\w.@%$₹€£#/\\- ]+?)`;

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
  eq: 'is', neq: 'is not', gt: 'is more than', gte: 'is at least', lt: 'is less than', lte: 'is at most', between: 'is between', contains: 'contains',
  notContains: "doesn't contain", begins: 'starts with', ends: 'ends with', blank: 'is empty', notBlank: 'is not empty',
};

export function describeCond(c: Cond): string {
  const col = c.column ? `${c.column} ` : 'value ';
  if (c.op === 'blank' || c.op === 'notBlank') return `${col}${OP_SAY[c.op]}`;
  if (c.op === 'between') return `${col}is between ${c.value} and ${c.value2}`;
  return `${col}${OP_SAY[c.op]} ${/^-?\d+(\.\d+)?$/.test(c.value) ? c.value : `"${c.value}"`}`;
}

// ── forgiving input: typos in command words, filler words, casual phrasing ──

const KEYWORDS = ['filter', 'filters', 'sheet', 'sheets', 'column', 'columns', 'highlight', 'delete', 'remove', 'duplicates', 'duplicate', 'create', 'rename',
  'between', 'contains', 'containing', 'descending', 'ascending', 'called', 'named', 'results', 'result', 'greater', 'smaller', 'equal', 'equals', 'select', 'records',
  'format', 'currency', 'freeze', 'total', 'totals', 'average', 'sort', 'copy', 'save', 'paste', 'where', 'table', 'those', 'these', 'then', 'there', 'should',
  'shall', 'header', 'heading', 'bold', 'chart', 'empty', 'blank', 'unhide', 'hide', 'rows', 'percent', 'number', 'apply', 'keep', 'only', 'show', 'yellow',
  'green', 'orange', 'purple', 'maximum', 'minimum', 'count', 'insert', 'clear', 'value', 'values', 'with', 'into', 'worksheet', 'open', 'switch', 'navigate',
  'move', 'export', 'extract', 'matching', 'filtered', 'first', 'last', 'after', 'before', 'above', 'below', 'more', 'less', 'than', 'which', 'whose', 'name',
  'remove', 'amount', 'highest', 'lowest', 'largest', 'smallest', 'biggest', 'order', 'arrange', 'rank', 'new', 'create', 'blank', 'missing'];
const KEYSET = new Set(KEYWORDS);
// everyday words that sit one letter away from a command word ("that" / "than", "them" / "then")
const COMMON = new Set(('that this them they their than then there these those with from into have been were what when will your some each also only like just make want need ' +
  'name same sale sales shoe shot shut sort sorted soft fill film full tell till tile time tiny cell call calls coll hide wide side ride rows rose nose news ' +
  'data date dates done gone open over ever even here here were where while white which whom whose wish word work able also area ones once more most move ' +
  'mode made male mail main many mark mass less loss lost last list late lead left life line link load lock long look love team term test text then thin ' +
  'show slow snow shop stop stay step bold body both cold copy code coat cost total value valid saved sales city type year month week amount status region').split(' '));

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
    if (KEYSET.has(lw) || protect.has(lw) || COMMON.has(lw)) return w;
    let best: string | null = null, bd = 9;
    for (const k of KEYWORDS) {
      if (Math.abs(k.length - lw.length) > 1 || (k[0] !== lw[0] && k[1] !== lw[1])) continue;
      const d = typoDistance(lw, k);
      if (d < bd) { bd = d; best = k; }
    }
    return best && (bd === 1 || (bd === 2 && lw.length >= 7)) ? best : w;
  });
}

/** Rewrites casual phrasing into the forms the step patterns understand. */
function normalise(t: string): string {
  return t
    .replace(/\bgoto\b/gi, 'go to').replace(/\bgo\s+2\b/gi, 'go to').replace(/\bplz\b|\bpls\b|\bkindly\b/gi, '')
    .replace(/\b(?:can|could|would)\s+you\s+(?:please\s+)?/gi, '').replace(/\bi\s+(?:want|need|would\s+like)\s+(?:you\s+)?to\s+/gi, '').replace(/\blet'?s\s+/gi, '')
    // "… in new sheet and name it b" → "… in a new sheet called b"
    .replace(/\b(in|to|into|on|onto)\s+(?:a\s+|the\s+)?new\s+(sheet|tab|worksheet)\s*(?:,\s*)?(?:and\s+)?(?:then\s+)?(?:name|call|title|label)\s+(?:it|that|this)\s+(?:as\s+)?/gi, '$1 a new $2 called ')
    .replace(/\b(new\s+(?:sheet|tab|worksheet))\s+(?:with\s+(?:the\s+)?)?name\s+(?:as\s+)?(?=\S)/gi, '$1 called ')
    // "in sheet1 highlight …" → "go to sheet1 then highlight …"
    .replace(/(^|[.;,]\s*|\bthen\s+)(?:in|on|inside|within|from)\s+(?:the\s+)?((?:sheet|tab(?!le)|worksheet)\s*[^\s,]+)\s*,?\s+(?!then\b|and\b)(?=[a-z])/gi, '$1go to $2 then ')
    // "in that", "in it", "over there" carry no meaning on their own
    .replace(/(^|[\s,.;])(?:in|on|from)\s+(?:that|it|this|there)\s+(?=(?:filter|keep|show|find|select|get|take|copy|save|put|move|highlight|sort|delete|remove|there)\b)/gi, '$1')
    .replace(/\s+/g, ' ');
}

/** Splits text into clauses at sentence breaks, "then", "and", commas, and before "go to" (outside quotes). */
function clauses(text: string): string[] {
  // keep "between 10 and 20" together
  let t = text.replace(/\bbetween\s+(\S+)\s+and\s+(\S+)/gi, 'between $1 \u0002 $2');
  t = t.replace(/\s+(?=(?:go|goto|switch|jump|navigate)\s+(?:to|there|into)\b)/gi, ' \n ');
  t = t.replace(/\s+(?=(?:then|after\s+that|afterwards|next|finally)\b)/gi, ' \n ');
  // a new instruction often starts without any punctuation
  t = t.replace(/\s+(?=there\s+(?:shall|should|will|would|must|may|is|are)\b)/gi, ' \n ');
  t = t.replace(/\s+(?=(?:add|apply|put|set)\s+(?:an?\s+|the\s+)?filter\b)/gi, ' \n ');
  t = t.replace(/\s+(?=(?:save|copy|export|paste|move|send)\s+(?:the\s+|these\s+|those\s+|all\s+|matching\s+|filtered\s+)*(?:results?|rows|data|output|matches|records|entries|it|them)\b)/gi, ' \n ');
  const parts = t.split(/\n|[.;!]\s|[.;!]$|,(?![^\u0001]*\u0001\s*\d)|\s+and\s+(?:then\s+)?|\s+&\s+/i);
  return parts
    .map(p => p.replace(/\u0002/g, 'and').replace(/^\s*(?:and|then|after\s+that|afterwards|next|finally|also|please|now|ok|okay|,)\s+/i, '').replace(/^\s*(?:and|then|also|please)\s+/i, '').trim())
    .filter(p => p && !/^(?:and|then|please|ok|okay|thanks?|thank you)$/i.test(p));
}

/** "the client name column to Xoriant" → "client name is Xoriant" */
function tidyCond(body: string): string {
  return body
    .replace(/^(?:on|in)\s+(?:the\s+)?(?:column\s+)?(.+?)\s+(?:column\s+)?(?:to|for|by|with|=|as)\s+/i, '$1 is ')
    .replace(/^(?:the\s+)?(.+?)\s+column\s+(?:to|for|by|with|=|as|is|on)\s+/i, '$1 is ')
    .replace(/^(?:the\s+)?column\s+(.+?)\s+(?:to|for|by|with|=|as|on)\s+/i, '$1 is ');
}

/** Translate English instructions to a macro. `sheetNames` lets it confirm sheet names. */
export function translateEnglish(input: string, sheetNames: string[] = [], headersOf: (sheet: string | null) => string[] = () => []): EnglishProgram {
  const lifted = liftQuotes(input.replace(/\r/g, ''));
  const vals = lifted.vals;
  const allHeaders = [...new Set([...sheetNames.flatMap(n => headersOf(n)), ...headersOf(null)])];
  const text = normalise(fixTypos(lifted.text, [...sheetNames, ...allHeaders]));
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
  const condList = (cs: Cond[]) => `[${cs.map(c => `[${c.column ? J(c.column) : `sheet.columnWithValue(${J(c.value)})`}, ${J(c.op)}, ${J(c.value)}${c.value2 !== undefined ? `, ${J(c.value2)}` : ''}]`).join(', ')}]`;
  const withColumn = (c: Cond): Cond => ({ ...c, column: columnFor(c.column) });

  let lastWasFilter = false;
  for (const raw of clauses(text)) {
    const wasFilter = lastWasFilter;
    lastWasFilter = false;
    const c = raw.replace(/\s+/g, ' ').trim();
    const lc = c.toLowerCase();
    let m: RegExpExecArray | null;
    const shown = c.replace(new RegExp(`${Q}(\\d+)${Q}`, 'g'), (_x, i) => `"${vals[+i]}"`);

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

    // "there shall be xyz name" / "there is Raju in Name": a value and the column it is in → a filter
    if ((m = new RegExp(`^(?:there\\s+(?:shall|should|will|would|must|may|might|can)?\\s*(?:be|is|are|has|have)|it\\s+has|which\\s+has|having|find|look\\s+for|search\\s+for|search)\\s+(?:a\\s+|an\\s+|the\\s+)?(?:value\\s+)?${VV}$`, 'i').exec(c))) {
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
      if (name) { sheetName = name; filters = []; }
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
        const cond = parseCond(middle, true);
        if (!cond) { problems.push(`I couldn't tell which rows to copy in: "${shown}". Try: copy rows where Name is "Raju" to a new sheet called B.`); continue; }
        const full = withColumn(cond);
        if (full.column) column = full.column;
        filters.push(full);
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
    if ((m = /^(?:add|apply|put|set|create|use)?\s*(?:an?\s+|the\s+)?(?:auto\s*)?filter(?:s)?\b\s*(.*)$/i.exec(c))
      || (m = /^(?:keep|show|display|select|find|get|list)\s+(?:only\s+)?(?:the\s+)?(?:rows?|records?|entries|data|people|items)?\s*((?:where|with|whose|that|which|for|of)\b.*)$/i.exec(c))
      || (m = /^(?:only\s+(?:show|keep)|show\s+only|keep\s+only)\s+(.*)$/i.exec(c))
      || (m = /^((?:where|whose)\s+.*)$/i.exec(c))) {
      const body = tidyCond(m[1].trim());
      if (!body.replace(/\b(?:all|those|these|them|it|rows?|records?|entries|data|the|results?|matching|ones|everything|out|that|this)\b/gi, '').trim()) {
        // "filter all those": the filter from the earlier step
        if (filters.length) { lastWasFilter = true; continue; }
        problems.push(`What should be filtered? Try: filter Name is "Raju". (from "${shown}")`); continue;
      }
      const cond = parseCond(body.replace(/^(?:(?:all|those|these|every|only|the)\s+)+(?=\S)/i, ''), true);
      if (!cond) { problems.push(`I couldn't tell what to filter in: "${shown}". Try: filter Name is "Raju".`); continue; }
      const full = withColumn(cond);
      if (full.column) column = full.column;
      filters.push(full);
      steps.push({ say: `Filter to rows where ${describeCond(full)}${full.column ? '' : ' (in whichever column has it)'}`, code: `sheet.filter(${condArgs(full)});` });
      lastWasFilter = true;
      continue;
    }

    // delete rows where …
    if ((m = /^(?:delete|remove|drop|get\s+rid\s+of)\s+(?:all\s+)?(?:the\s+)?(?:rows?|records?|entries|lines)\s+(.*)$/i.exec(c))) {
      const cond = parseCond(m[1], false);
      if (!cond) { problems.push(`Which rows should go? Try: delete rows where Status is "Cancelled". (from "${shown}")`); continue; }
      const full = withColumn(cond);
      steps.push({ say: `Delete rows where ${describeCond(full)}`, code: `console.log(\`Deleted \${sheet.deleteRowsWhere(${condArgs(full)})} rows\`);` });
      continue;
    }

    // duplicates
    if (/\b(?:remove|delete|drop|get\s+rid\s+of|clean)\b.*\bduplicates?\b|\bde-?dup(?:e|licate)\b/i.test(lc)) {
      steps.push({ say: 'Remove duplicate rows', code: 'console.log(`Removed ${sheet.removeDuplicates()} duplicate rows`);' });
      continue;
    }

    // delete / hide / unhide / rename sheet
    if ((m = new RegExp(`^(?:delete|remove)\\s+(?:the\\s+)?(?:sheet|tab|worksheet)\\s+${V}$`, 'i').exec(c))) {
      const name = sheetExpr(val(m[1]));
      steps.push({ say: `Delete sheet "${name}"`, code: `wb.deleteSheet(${J(name)});` });
      continue;
    }
    if ((m = new RegExp(`^(hide|unhide|show)\\s+(?:the\\s+)?(?:sheet|tab|worksheet)(?![a-z])\\s*(?:called|named)?\\s*${V}?$`, 'i').exec(c)) || (m = /^(hide|unhide)\s+(?:it|this(?:\s+sheet)?)$/i.exec(c))) {
      const hide = m[1].toLowerCase() === 'hide';
      const name = m[2] ? sheetExpr(val(m[2])) : null;
      steps.push({ say: `${hide ? 'Hide' : 'Unhide'} sheet ${name ? `"${name}"` : '(this one)'}`, code: `wb.${hide ? 'hideSheet' : 'unhideSheet'}(${name ? J(name) : 'sheet.name'});` });
      continue;
    }
    if ((m = new RegExp(`^rename\\s+(?:the\\s+)?(?:sheet|tab)?\\s*(?:${V}\\s+)?(?:to|as)\\s+${V}$`, 'i').exec(c)) || (m = new RegExp(`^rename\\s+(?:it|this(?:\\s+sheet)?)()\\s+(?:to|as)\\s+${V}$`, 'i').exec(c))) {
      const from = m[1] ? sheetExpr(val(m[1])) : null, to = val(m[2]);
      steps.push({ say: `Rename sheet ${from ? `"${from}"` : '(this one)'} to "${to}"`, code: from ? `wb.sheet(${J(from)}).rename(${J(to)});` : `sheet.rename(${J(to)});` });
      if (!from || from === sheetName) sheetName = to;
      continue;
    }

    // sort
    if ((m = /^(?:sort|order|arrange|rank)\s+(?:the\s+)?(?:data|rows|table|sheet|list|it)?\s*(?:by|on|using|according\s+to)?\s*(?:the\s+)?(?:column\s+)?(.*?)\s*(?:in\s+)?(ascending|asc|a\s*(?:to|-)\s*z|smallest\s+first|lowest\s+first|low\s+to\s+high|oldest\s+first|increasing|descending|desc|z\s*(?:to|-)\s*a|largest\s+first|biggest\s+first|highest\s+first|high\s+to\s+low|newest\s+first|latest\s+first|decreasing)?(?:\s+order)?$/i.exec(c))) {
      const col = m[1] ? val(m[1]) : column;
      if (!col) { problems.push(`Which column should I sort by? (from "${shown}")`); continue; }
      const desc = !!m[2] && /desc|z\s*(?:to|-)\s*a|largest|biggest|highest|high\s+to|newest|latest|decreas/i.test(m[2]);
      steps.push({ say: `Sort by ${col}, ${desc ? 'largest / Z first' : 'smallest / A first'}`, code: `sheet.sortBy(${J(col)}, ${!desc});` });
      continue;
    }

    // highlight
    if ((m = /^(?:highlight|colou?r|mark|shade|flag)\s+(?:the\s+)?(?:rows?|cells?|values?|records?|entries)?\s*(.*?)(?:\s+(?:in|with|as|using)\s+(red|green|yellow|blue|orange|purple|pink|grey|gray))?$/i.exec(c))) {
      const cond = parseCond(m[1], true);
      if (!cond) { problems.push(`What should be highlighted? Try: highlight rows where Amount > 1000. (from "${shown}")`); continue; }
      const full = withColumn(cond);
      const color = COLORS[(m[2] ?? 'yellow').toLowerCase()];
      steps.push({ say: `Highlight rows where ${describeCond(full)}${m[2] ? ` in ${m[2]}` : ''}`, code: `sheet.highlightWhere(${full.column ? J(full.column) : `sheet.columnWithValue(${J(full.value)})`}, ${J(full.op)}, ${J(full.value)}, ${J(color)}${full.value2 !== undefined ? `, ${J(full.value2)}` : ''});` });
      continue;
    }

    // bold header
    if (/\bbold\b/.test(lc) && /\b(?:header|headers|heading|headings|first\s+row|titles?|top\s+row)\b/.test(lc)) {
      steps.push({ say: 'Make the heading row bold', code: 'sheet.boldHeader();' });
      continue;
    }

    // freeze
    if ((m = /^freeze\s+(?:the\s+)?(top\s+row|header|headers|heading|first\s+row|first\s+column|panes?)$/i.exec(c))) {
      const col = /column/i.test(m[1]);
      steps.push({ say: col ? 'Freeze the first column' : 'Freeze the top row', code: col ? 'sheet.freeze(0, 1);' : 'sheet.freeze(1);' });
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
    if ((m = new RegExp(`^(?:add|insert|put|create|show)\\s+(?:a\\s+|the\\s+)?(?:grand\\s+)?totals?(?:\\s+row)?(?:\\s+(?:for|of|under|to|on)\\s+(?:the\\s+)?(?:column\\s+)?${VV})?$`, 'i').exec(c))) {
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
    if ((m = /^(?:add|insert|create|make|draw|show|plot|build)?\s*(?:a\s+|an\s+)?(line|bar|column|pie|donut|doughnut|area|scatter)?\s*(?:chart|graph|plot|visual)\b(?:\s+(?:of|for)\s+.*)?$/i.exec(c))) {
      const type = (m[1] ?? 'column').toLowerCase().replace('doughnut', 'donut');
      steps.push({ say: `Add a ${type} chart of the data`, code: `sheet.addChart(sheet.dataRange(), ${J(type)});` });
      continue;
    }

    // a single number about a column
    if ((m = new RegExp(`^(?:what\\s+is|what's|show|tell\\s+me|calculate|find|get|give\\s+me|display)?\\s*(?:the\\s+)?(sum|total|average|avg|mean|count|number|maximum|max|highest|biggest|minimum|min|lowest|smallest)\\s+(?:of\\s+)?(?:the\\s+)?(?:column\\s+)?${VV}$`, 'i').exec(c))) {
      const w = m[1].toLowerCase();
      const fn = /sum|total/.test(w) ? 'sum' : /av|mean/.test(w) ? 'average' : /count|number/.test(w) ? 'count' : /max|high|big/.test(w) ? 'max' : 'min';
      const col = val(m[2]);
      steps.push({ say: `Show the ${fn} of ${col}`, code: `{ const v = sheet.stat(${J(col)}, ${J(fn)}); console.log(${J(`${fn} of ${col}:`)}, v); ui.alert(${J(`${fn[0].toUpperCase()}${fn.slice(1)} of ${col}: `)} + v.toLocaleString()); }` });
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
    problems.push(`I didn't understand: "${shown}"`);
  }

  const code = [
    `// Written in plain English:`,
    ...input.trim().split('\n').map(l => `//   ${l}`),
    '',
    ...steps.map((st, i) => `// ${i + 1}. ${st.say}\n${st.code}`),
  ].join('\n');
  return { steps, code, problems };
}

export const ENGLISH_EXAMPLES = [
  'go to sheet Sales, there is a column "Name", add a filter of "Raju" and save the results in a new sheet called Raju orders',
  'filter Amount greater than 1000 then copy the rows to a new sheet called Big deals',
  'go to sheet Sales. remove duplicates. sort by Amount descending. make the header bold. freeze the top row',
  'highlight rows where Status is "Pending" in yellow',
  'delete rows where Qty is empty, then add a total row',
  'format column Amount as currency in USD',
  'what is the average of Amount',
];
