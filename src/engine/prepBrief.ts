import { normalizeLanguage } from './languageInput';
// A data preparation brief, read the way an analyst would read it: plain sentences about Power Query
// and the Data view ("Load Sheet1 and rename the query to Orders", "Quantity = Whole Number",
// "Remove the Postal Code column", "Set Row ID to Don't summarize", "Trim the Product Name column",
// "Always use the Market → Region hierarchy") followed by DAX definitions (Total Sales = SUM (...),
// Calendar = ADDCOLUMNS ( CALENDAR (...), ... )) and // comments ("mark as date table; relate
// Calendar[Date] to Orders[Order Date]; sort Month by Month No").
//
// This file only reads the text into steps; store/prepBrief.ts does them and reports on each one.
// Nothing here is tied to one brief: names are matched against the data when the steps run.

import type { ColumnDataType, ColumnSummarize } from './types';
import type { TextOp } from './pipeline';

export type PrepCheck =
  | { kind: 'notUnique'; column: string; across?: string }
  | { kind: 'mapsToMany'; column: string; other: string }
  | { kind: 'repeatAcross'; column: string; across: string }
  | { kind: 'dateRange'; subject: string; from: string; to: string }
  | { kind: 'datesFallIn'; columns: string[]; month: string };

export type PrepAction =
  | { kind: 'audit'; mode: 'grain' | 'blanks' | 'identity'; columns?: string[]; expression?: string; tolerance?: number; /** the grain said in the brief: an entity and a period ("subscription", "month") */ keys?: string[] }
  | { kind: 'load'; source: string }
  | { kind: 'rename'; from?: string; to: string }
  | { kind: 'types'; columns: string; type: ColumnDataType; label: string }
  | { kind: 'remove'; columns: string[] }
  | { kind: 'removeRows'; what: 'duplicate' | 'blank' }
  | { kind: 'summarize'; columns: string[]; how: ColumnSummarize }
  | { kind: 'text'; columns: string[]; op: TextOp }
  | { kind: 'hierarchy'; levels: string[]; name?: string }
  | { kind: 'calendar'; on?: string; from?: string; to?: string }
  | { kind: 'relate'; a: string; b: string }
  | { kind: 'markDate'; table: string; column?: string }
  | { kind: 'sortBy'; table?: string; column: string; by: string }
  | { kind: 'countAs'; noun: string; columns: string[] }
  | { kind: 'check'; check: PrepCheck }
  | { kind: 'table'; name: string; dax: string }
  | { kind: 'measure'; name: string; dax: string }
  | { kind: 'column'; name: string; dax: string }
  | { kind: 'note'; text: string; why?: 'report' | 'guidance' | 'definitions' | 'never' }
  | { kind: 'unknown'; text: string };

export interface PrepStep { action: PrepAction; said: string }

/** The order steps run in, whatever order a brief says them: tables first, then types, the calendar, relationships and measures, checks last. */
export const PHASE: Record<PrepAction['kind'], number> = {
  audit: 8, load: 0, rename: 1, types: 2, remove: 2, removeRows: 2, summarize: 2, text: 2,
  table: 3, calendar: 4, relate: 4.5, markDate: 4.5, sortBy: 4.5, hierarchy: 4.5, column: 4.8, measure: 5, countAs: 7, check: 8, note: 9, unknown: 9,
};
export interface PrepPlan { steps: PrepStep[]; definitions: number }

/** DAX functions that give a table: a definition that starts with one is a calculated table. */
const TABLE_FNS = /^(?:ADDCOLUMNS|CALENDAR|CALENDARAUTO|SUMMARIZE|SUMMARIZECOLUMNS|SELECTCOLUMNS|FILTER|VALUES|DISTINCT|ALL|ALLNOBLANKROW|GENERATESERIES|GENERATE|GENERATEALL|DATATABLE|UNION|INTERSECT|EXCEPT|CROSSJOIN|NATURALINNERJOIN|NATURALLEFTOUTERJOIN|TOPN|ROW|GROUPBY|TREATAS|DATESBETWEEN|DATESINPERIOD)\s*\(/i;

const ARROW = String.raw`\s*(?:→|->|=>|›|»|>|→)\s*`;
const VERBS = /^(?:load|import|rename|check|set|change|convert|remove|delete|drop|trim|clean|create|build|make|add|relate|link|connect|join|mark|sort|hide|count|format|split|merge|replace|filter|keep|fix|apply|calculate|define|write)\b/i;

export const stripListPrefix = (s: string) =>
  s.trim()
   .replace(/^[\s•\-*·▪▫\u2022\u25E6\u2023\u25AA\u25AB\t]+/, '')
   .replace(/^(?:step\s+)?(?:\d+[\.\):]|\([a-z0-9]+\)|[a-z][\.\)])\s*/i, '')
   .trim();

const clean = (s: string) => stripListPrefix(s).replace(/^(?:the|a|an)\s+/i, '').replace(/\s+(?:columns?|fields?)$/i, '').replace(/^(?:columns?|fields?)\s+/i, '').replace(/[.,;:!]+$/, '').trim();
/** "A, B and C" as a list */
export const listOf = (s: string) => s.split(/\s*,\s*(?:and\s+|&\s+)?|\s+(?:and|&)\s+/i).map(clean).filter(Boolean);

// ── finding the DAX definitions ─────────────────────────────────────────

/** Where the expression starting at `i` ends: brackets balanced, strings skipped, operators followed. */
function exprEnd(text: string, i: number): number {
  let j = i;
  const operand = (): boolean => {
    while (j < text.length && /\s/.test(text[j]) && text[j] !== '\n') j++;
    const rest = text.slice(j);
    let m: RegExpExecArray | null;
    if ((m = /^-?\d+(?:\.\d+)?%?/.exec(rest))) { j += m[0].length; return true; }
    if ((m = /^"(?:[^"]|"")*"/.exec(rest))) { j += m[0].length; return true; }
    if ((m = /^(?:'[^']+'|[A-Za-z_][\w]*)?\[[^\]\n]+\]/.exec(rest))) { j += m[0].length; return true; }
    if ((m = /^[A-Za-z_][\w.]*\s*\(/.exec(rest)) || rest[0] === '(') {
      j += m ? m[0].length : 1;
      let depth = 1;
      while (j < text.length && depth > 0) {
        const ch = text[j];
        if (ch === '"') { const q = /^"(?:[^"]|"")*"/.exec(text.slice(j)); j += q ? q[0].length : 1; continue; }
        if (ch === '/' && text[j + 1] === '/') { while (j < text.length && text[j] !== '\n') j++; continue; }
        if (ch === '(') depth++; else if (ch === ')') depth--;
        j++;
      }
      return true;
    }
    if ((m = /^(?:TRUE|FALSE|BLANK)\b/i.exec(rest))) { j += m[0].length; return true; }
    return false;
  };
  if (!operand()) return i;
  for (;;) {
    const save = j;
    const op = /^[ \t]*(?:&&|\|\||<>|<=|>=|[-+*/&<>=^])[ \t]*/.exec(text.slice(j));
    if (!op) break;
    j += op[0].length;
    if (!operand()) { j = save; break; }
  }
  return j;
}

interface Found { start: number; end: number; name: string; dax: string; comment?: string; as?: 'column' | 'measure' | 'table' }

/** Functions that work over many rows or the filter context: a definition using one is a measure, not a row-by-row column. */
const AGGREGATING = /\b(?:SUM|SUMX|AVERAGE|AVERAGEX|AVERAGEA|MIN|MINX|MAX|MAXX|COUNT|COUNTA|COUNTAX|COUNTX|COUNTROWS|COUNTBLANK|DISTINCTCOUNT|DISTINCTCOUNTNOBLANK|CALCULATE|CALCULATETABLE|RANKX|TOPN|MEDIAN|MEDIANX|PRODUCTX|STDEV\.[SP]|STDEVX\.[SP]|VAR\.[SP]|PERCENTILE\.(?:INC|EXC)|PERCENTILEX\.(?:INC|EXC)|CONCATENATEX|SELECTEDVALUE|HASONEVALUE|ISFILTERED|ISINSCOPE|VALUES|ALL|ALLEXCEPT|ALLSELECTED|REMOVEFILTERS|KEEPFILTERS|FILTER|SUMMARIZE|SAMEPERIODLASTYEAR|DATEADD|DATESYTD|DATESMTD|DATESQTD|TOTALYTD|TOTALMTD|TOTALQTD|PARALLELPERIOD|PREVIOUSYEAR|PREVIOUSMONTH|PREVIOUSQUARTER|DATESINPERIOD|DATESBETWEEN|FIRSTDATE|LASTDATE|USERELATIONSHIP|CROSSFILTER|TREATAS)\s*\(/i;

/**
 * Is this definition a calculated column (worked out on each row) rather than a measure? It is when
 * it says so ("Discount Band (calculated column) = ..."), or when it reads only columns of its own
 * row (Orders[Discount], Orders[Order Date]) and uses no function that works over many rows.
 */
export function isRowFormula(dax: string): boolean {
  const body = dax.replace(/"(?:[^"]|"")*"/g, '""');
  if (!/(?:'[^']+'|[A-Za-z_][\w]*)\s*\[[^\]]+\]/.test(body)) return false;
  if (AGGREGATING.test(body)) return false;
  // a bare [Name] is a measure reference
  if (/(?:^|[^\w'\]])\[[^\]]+\]/.test(body.replace(/(?:'[^']+'|[A-Za-z_][\w]*)\s*\[[^\]]+\]/g, 'X'))) return false;
  return true;
}

/** "Name = FUNCTION ( ... )" anywhere in the text, with any // comment that follows it. */
function findDefinitions(text: string): Found[] {
  const out: Found[] = [];
  // "Discount Band (calculated column) = SWITCH (...)", "% Late Deliveries = DIVIDE (...)"
  const re = /(^|[\n.;:)\]"]|(?<=\S)\s{2,})[ \t]*([A-Za-z%][\w %&#/'-]{0,60}?)[ \t]*(?:\(\s*(calculated\s+columns?|calc(?:ulated)?\s+col(?:umn)?|new\s+column|columns?|measures?|calculated\s+tables?|tables?)\s*\)[ \t]*)?=[ \t]*(?=(?:[A-Za-z_][\w.]*[ \t]*\(|'[^'\n]+'\[|\[|[A-Za-z_][\w]*\[))/g;
  let m: RegExpExecArray | null;
  while ((m = re.exec(text))) {
    const name = m[2].trim().replace(/^(?:(?:please\s+)?(?:create|add|make|write|define|build)\s+)?(?:a\s+|an\s+|the\s+)?(?:new\s+)?(?:calculated\s+)?(?:measure|column|table)\s+(?:called\s+|named\s+)?/i, '').trim();
    // "the three dates = Date;" is a sentence, not a definition: definitions name things in one to six words
    if (!name || name.split(/\s+/).length > 6 || /^(?:the|a|an|and|or|if|so|where|when|with)\s/i.test(name)) continue;
    const at = m.index + m[0].length;
    const end = exprEnd(text, at);
    if (end <= at) continue;
    const dax = text.slice(at, end).replace(/\s+/g, ' ').replace(/\(\s+/g, '( ').trim();
    if (!/[([]/.test(dax)) continue;
    const tag = m[3]?.toLowerCase();
    const as = !tag ? undefined : /table/.test(tag) ? 'table' as const : /col/.test(tag) ? 'column' as const : 'measure' as const;
    out.push({ start: m.index + m[1].length, end, name, dax, as });
    // the closing bracket is where the next definition may start
    re.lastIndex = /[)\]"]/.test(text[end - 1]) ? end - 1 : end;
  }
  return out;
}

// ── reading sentences ───────────────────────────────────────────────────

const TYPE_WORDS: [RegExp, ColumnDataType, string][] = [
  [/^date\s*\/\s*time$|^datetime$/i, 'datetime', 'Date/Time'],
  [/^dates?$/i, 'date', 'Date'],
  [/^(?:fixed\s+decimal(?:\s+number)?|currency)$/i, 'currency', 'Fixed decimal number'],
  [/^(?:decimal(?:\s+numbers?)?|numbers?|float|double|real)$/i, 'decimal', 'Decimal Number'],
  [/^(?:whole(?:\s+numbers?)?|integers?|int(?:64)?)$/i, 'whole', 'Whole Number'],
  [/^(?:percent(?:age)?s?)$/i, 'percent', 'Percentage'],
  [/^(?:text|string)$/i, 'text', 'Text'],
  [/^(?:true\s*\/\s*false|boolean|yes\s*\/\s*no)$/i, 'bool', 'True/False'],
];
const TYPE_ALT = String.raw`date\s*\/\s*time|datetime|dates?|fixed\s+decimal(?:\s+number)?|currency|decimal(?:\s+numbers?)?|whole(?:\s+numbers?)?|integers?|int(?:64)?|percent(?:age)?s?|text|string|true\s*\/\s*false|boolean|numbers?`;
const typeOf = (w: string) => TYPE_WORDS.find(([re]) => re.test(w.trim()));
/** The type for these columns. Several offered ("Decimal/Percentage"): a percentage for a % or rate column, else the first. */
function typeFor(columns: string, said: string): [RegExp, ColumnDataType, string] | undefined {
  const options = said.split(/\s*\/\s*(?=[a-z])/i).map(typeOf).filter((x): x is [RegExp, ColumnDataType, string] => !!x);
  if (/^date\s*\/\s*time$/i.test(said.trim())) return typeOf(said);
  if (options.length > 1) return options.find(o => o[1] === 'percent' && /%|percent|pct|rate|ratio|share/i.test(columns)) ?? options[0];
  return options[0];
}

const SUMMARIZE: [RegExp, ColumnSummarize][] = [
  [/^(?:don'?t\s+summari[sz]e|do\s+not\s+summari[sz]e|no\s+summari[sz]ation|none|not\s+summari[sz]ed)$/i, 'none'],
  [/^sum$/i, 'sum'], [/^(?:average|avg|mean)$/i, 'average'], [/^count$/i, 'count'], [/^(?:distinct\s+count|count\s+\(distinct\))$/i, 'distinctCount'],
  [/^(?:min(?:imum)?)$/i, 'min'], [/^(?:max(?:imum)?)$/i, 'max'],
];
const SUM_ALT = String.raw`don'?t\s+summari[sz]e|do\s+not\s+summari[sz]e|no\s+summari[sz]ation|not\s+summari[sz]ed|none|sum|average|avg|count|distinct\s+count|minimum|maximum|min|max`;

const TEXT_OPS: [RegExp, TextOp][] = [[/^trim/i, 'trim'], [/^clean/i, 'clean'], [/^upper/i, 'upper'], [/^lower/i, 'lower'], [/^(?:capitali[sz]e|proper)/i, 'proper']];

type Reader = (s: string, ctx: { it?: string }) => PrepAction[] | null;

const READERS: Reader[] = [
  s => /^(?:verify|check|inspect)\s+(?:the\s+)?(?:grain\s+and\s+duplicates|duplicates\s+and\s+grain)$/i.test(s) ? [{ kind: 'audit', mode: 'grain' }] : null,
  s => {
    const m = /^(?:preserve|keep|leave)\s+(?:the\s+)?blanks\s+in\s+(.+)$/i.exec(s);
    return m ? [{ kind: 'audit', mode: 'blanks', columns: listOf(m[1]) }] : null;
  },
  s => {
    const m = /^(?:validate|verify|check)\s+(.+?\s*=\s*.+?)(?:,?\s+allowing\s+rounding\s+differences)?$/i.exec(s);
    if (!m) return null;
    return m[1].split(/\s+and\s+(?=[^=]+\s*=)/i).map(expression => ({ kind: 'audit' as const, mode: 'identity' as const, expression, tolerance: 0.01 }));
  },
  // notes about the brief itself
  s => (/^(?:complete|do|follow)\s+(?:these|the\s+following|all\s+these)\s+steps\b/i.test(s) || /^mention\s+(?:them|these|this|it|each|every)/i.test(s)
    ? [{ kind: 'note', text: s, why: 'report' }] : null),
  s => (/^(?:create|build|make|add|write)\b.*\b(?:below|following|underneath|beneath)\b/i.test(s) ? [{ kind: 'note', text: s, why: 'definitions' }] : null),
  s => (/^(?:build|create|make|base|write)\s+(?:all\s+)?(?:the\s+)?(?:other|further|remaining|new)\s+measures\b/i.test(s) ? [{ kind: 'note', text: s, why: 'guidance' }] : null),
  s => (/^(?:build|create|make|write|add)\s+(?:all\s+)?these\b/i.test(s) ? [{ kind: 'note', text: s, why: 'definitions' }] : null),
  // several types in one sentence: "Set dates to Date, amounts to Decimal, counts to Whole Number and Discount % to Decimal/Percentage"
  s => {
    const body = s.replace(/^(?:set|change|convert|make|cast|turn)\s+(?:the\s+)?(?:data\s+)?(?:types?\s+(?:of\s+)?)?/i, '');
    const parts = body.split(/\s*[,;]\s*(?:and\s+)?|\s+and\s+(?=[^,]+?\s+(?:to|as|=|into)\s+)/i).map(x => x.trim()).filter(Boolean);
    if (parts.length < 2) return null;
    const out: PrepAction[] = [];
    for (const part of parts) {
      const m = new RegExp(String.raw`^(.+?)\s*(?:=|:|\bto\b|\bas\b|\binto\b)\s*(?:a\s+|an\s+)?((?:${TYPE_ALT})(?:\s*\/\s*(?:${TYPE_ALT}))*)(?:\s+type)?$`, 'i').exec(part);
      if (!m) return null;
      const t = typeFor(m[1], m[2]);
      if (!t) return null;
      out.push({ kind: 'types', columns: m[1].trim(), type: t[1], label: t[2] });
    }
    return out;
  },
  // "Do NOT sum Record ID or DISTINCTCOUNT Customer ID to count billed subscription-months"
  s => {
    const m = /^(?:do\s+not|don'?t|never|avoid)\s+(?:ever\s+)?(?:sum(?:ming)?|add(?:ing)?\s+up|total(?:ling)?|aggregat(?:e|ing))\s+(?:the\s+)?(.+?)(\s+(?:or|and|nor)\s+(?:distinct\s*count|distinctcount|count|average|use)\b.*|\s+(?:to|when|for|in)\s+.*)?$/i.exec(s);
    if (!m || /^(?:it|this|that|them|these|those)$/i.test(m[1].trim())) return null;
    const out: PrepAction[] = [{ kind: 'summarize', columns: listOf(m[1]), how: 'none' }];
    // the rest of the rule is kept, and checked against the measures
    if (m[2]) out.push({ kind: 'note', text: s, why: 'never' });
    return out;
  },
  // load
  s => {
    const m = /^(?:load|import|bring\s+in|connect\s+to)\s+(?:the\s+)?(?:data\s+(?:from|in)\s+(?:the\s+)?)?(?:(?:sheet|table|query|worksheet|tab)\s+)?(.+?)(?:\s+(?:sheet|table|query|worksheet|tab))?$/i.exec(s);
    return m ? [{ kind: 'load', source: clean(m[1]) }] : null;
  },
  // rename the query / table
  s => {
    const m = /^(?:rename|call|name)\s+(?:the\s+|this\s+|that\s+)?(?:query|table|sheet|it)?\s*(?:(.+?)\s+)?(?:to|as|into)\s+(.+)$/i.exec(s) ?? /^(?:rename|call|name)\s+(?:the\s+|this\s+)?(?:query|table|it)\s+()(.+)$/i.exec(s);
    if (!m) return null;
    const from = m[1] ? clean(m[1]) : undefined;
    return [{ kind: 'rename', from: from && !/^(?:query|table|it|this)$/i.test(from) ? from : undefined, to: clean(m[2]) }];
  },
  // Summarize by: "Set Row ID to Don't summarize", "don't summarize Row ID", "summarize Sales by Average"
  s => {
    let m = new RegExp(String.raw`^(?:set|change|make|mark|switch)\s+(?:the\s+)?(?:summari[sz]ation|summari[sz]e\s+by|default\s+summari[sz]ation)\s+(?:of|for|on)\s+(.+?)\s+(?:to|as)\s+(${SUM_ALT})$`, 'i').exec(s)
      ?? new RegExp(String.raw`^(?:set|change|make|mark|switch)\s+(?:the\s+)?(.+?)(?:\s+columns?)?(?:'s\s+summari[sz]ation)?\s+(?:to|as)\s+(${SUM_ALT})$`, 'i').exec(s);
    if (m && (/summari/i.test(m[2]) || /summari/i.test(s))) {
      const how = SUMMARIZE.find(([re]) => re.test(m![2].trim()))?.[1];
      if (how) return [{ kind: 'summarize', columns: listOf(m[1]), how }];
    }
    m = /^(?:don'?t|do\s+not|never)\s+summari[sz]e\s+(?:the\s+)?(.+?)$/i.exec(s);
    if (m) return [{ kind: 'summarize', columns: listOf(m[1]), how: 'none' }];
    m = /^(.+?)\s*(?:=|:)\s*(?:don'?t|do\s+not)\s+summari[sz]e$/i.exec(s);
    return m ? [{ kind: 'summarize', columns: listOf(m[1]), how: 'none' }] : null;
  },
  // remove rows
  s => {
    const m = /^(?:remove|delete|drop)\s+(?:the\s+|all\s+(?:the\s+)?|any\s+)?(duplicate|blank|empty)\s+rows$|^(?:remove|delete|drop)\s+(?:the\s+)?(duplicates)$/i.exec(s);
    return m ? [{ kind: 'removeRows', what: /dup/i.test(m[1] ?? m[2]) ? 'duplicate' : 'blank' }] : null;
  },
  // remove columns
  s => {
    const m = /^(?:remove|delete|drop|exclude|get\s+rid\s+of)\s+(?:the\s+)?(?:columns?\s+)?(.+?)(?:\s+columns?)?(?:\s+from\s+(?:the\s+)?(?:query|table|data|model).*)?$/i.exec(s);
    return m ? [{ kind: 'remove', columns: listOf(m[1]) }] : null;
  },
  // text clean-up
  s => {
    const m = /^(trim|clean|upper[\s-]?case|lower[\s-]?case|capitali[sz]e|proper[\s-]?case)\s+(?:the\s+)?(?:(?:extra\s+|leading\s+and\s+trailing\s+|trailing\s+|leading\s+)?(?:spaces?|whitespace|text|values)\s+(?:in|from|of)\s+(?:the\s+)?)?(.+?)$/i.exec(s);
    if (!m) return null;
    const op = TEXT_OPS.find(([re]) => re.test(m[1]))![1];
    return [{ kind: 'text', columns: listOf(m[2]), op }];
  },
  // hierarchies: "use the Market → Region hierarchy", "create a hierarchy Category > Sub-Category > Product Name"
  s => {
    const chain = String.raw`((?:[A-Za-z][\w&'\- ]*?${ARROW})+[A-Za-z][\w&'\- ]*?)`;
    const m = new RegExp(String.raw`(?:^|\s)(?:the\s+|a\s+)?${chain}\s+hierarchy\b`, 'i').exec(s)
      ?? new RegExp(String.raw`hierarchy\s+(?:called\s+.+?\s+)?(?:of|with|from|using|:)?\s*(?:levels\s+)?${chain}$`, 'i').exec(s);
    if (!m) return null;
    const levels = m[1].split(new RegExp(ARROW)).map(clean).filter(Boolean);
    // "use the Market": only the words after the last little word name the first level
    if (levels.length) levels[0] = levels[0].replace(/^.*\b(?:the|use|a|an|of|with|using|by|is|are)\s+/i, '').trim();
    if (levels.length < 2) return null;
    const out: PrepAction[] = [{ kind: 'hierarchy', levels }];
    const never = /\bnever\s+(?:use\s+)?(.+?)\s+(?:on\s+its\s+own|alone|by\s+itself)/i.exec(s);
    if (never) out.push({ kind: 'note', text: `never ${never[1]} on its own`, why: 'never' });
    return out;
  },
  // the calendar
  s => {
    const m = /^(?:build|create|make|add|generate)\s+(?:a\s+|the\s+|your\s+)?(?:calendar|date)(?:\s+(?:table|dimension))?(?:\s+(?:on|from|based\s+on|using|for|over|covering|spanning|that\s+covers|running)\s+(?:the\s+)?(.+?))?$/i.exec(s);
    if (!m) return null;
    // "covering Jan 2023–Dec 2025", "from 2023 to 2025": a span of time, not a column
    const MON = String.raw`((?:[A-Za-z]{3,9}\s+)?\d{4})`;
    const range = m[1] ? new RegExp(String.raw`^(?:from\s+)?${MON}\s*(?:-|\u2013|\u2014|to|until|through|till|thru)\s*${MON}$`, 'i').exec(m[1].trim()) : null;
    if (range) return [{ kind: 'calendar', from: range[1], to: range[2] }];
    return [{ kind: 'calendar', on: m[1] ? clean(m[1]) : undefined }];
  },
  // relationships
  (s, ctx) => {
    const m = /^(?:relate|link|connect|join)\s+(.+?)\s+(?:to|with|and)\s+(.+?)$/i.exec(s)
      ?? /^(?:create|add|make|set\s+up)\s+(?:a\s+|the\s+)?relationship\s+(?:between|from)\s+(.+?)\s+(?:and|to)\s+(.+)$/i.exec(s);
    if (!m) return null;
    const side = (x: string) => (/^(?:it|this|that|this\s+table|the\s+table)$/i.test(x.trim()) ? ctx.it ?? x.trim() : x.trim().replace(/^the\s+/i, ''));
    return [{ kind: 'relate', a: side(m[1]), b: side(m[2]) }];
  },
  // mark as date table
  (s, ctx) => {
    const m = /^mark\s+(?:(?:it|this|this\s+table|the\s+table)\s+|(?:the\s+)?(.+?)\s+)?as\s+(?:a\s+|the\s+)?date\s+table(?:\s+(?:on|using|with|by)\s+(?:the\s+)?(.+?))?$/i.exec(s);
    if (!m) return null;
    const table = m[1] ? clean(m[1]) : ctx.it;
    return table ? [{ kind: 'markDate', table, column: m[2] ? clean(m[2]) : undefined }] : [{ kind: 'unknown', text: s }];
  },
  // sort by column
  (s, ctx) => {
    const m = /^sort\s+(?:the\s+)?(.+?)(?:\s+column)?\s+by\s+(?:the\s+)?(.+?)(?:\s+column)?$/i.exec(s);
    if (!m || /^(?:ascending|descending|value|values|size|largest|smallest|a\s*-\s*z|z\s*-\s*a)\b/i.test(m[2])) return null;
    const ref = /^'?(.+?)'?\[(.+)\]$/.exec(m[1].trim());
    return [{ kind: 'sortBy', table: ref ? ref[1] : ctx.it, column: ref ? ref[2] : clean(m[1]), by: clean(m[2].replace(/^'?.+?'?\[(.+)\]$/, '$1')) }];
  },
  // count rows as distinct combinations: "Count orders as distinct Order ID + Customer ID, not DISTINCTCOUNT of Order ID"
  s => {
    const m = /^count\s+(?:the\s+)?([a-z][\w ]{0,30}?)\s+(?:as|by)\s+(?:the\s+)?(?:distinct|unique)\s+(?:combinations?\s+of\s+|pairs?\s+of\s+)?(.+?)(?:\s*,?\s+(?:not|rather\s+than|instead\s+of)\s+.+)?$/i.exec(s);
    if (!m) return null;
    const cols = m[2].split(/\s*(?:\+|&|,|\band\b)\s*/i).map(clean).filter(Boolean);
    return [{ kind: 'countAs', noun: m[1].trim(), columns: cols }];
  },
  // facts about the data, checked against it
  s => {
    const m = /^(.+?)\s+is\s+not\s+unique\b(.*)$/i.exec(s);
    if (!m) return null;
    const across = /\b(?:different|other|several|many|more\s+than\s+one)\s+([a-z][\w ]*?)(?:\s*$|[,.])/i.exec(m[2]);
    return [{ kind: 'check', check: { kind: 'notUnique', column: clean(m[1]), across: across ? clean(across[1]) : undefined } }];
  },
  s => {
    const m = /^(.+?)\s+(?:maps?|belongs?|links?|points?|goes|go|is\s+shared)\s+(?:to|with|by)\s+(?:more\s+than\s+one|several|many|multiple|two\s+or\s+more)\s+(.+?)$/i.exec(s);
    return m ? [{ kind: 'check', check: { kind: 'mapsToMany', column: clean(m[1]), other: clean(m[2]) } }] : null;
  },
  s => {
    const m = /^(.+?)(?:\s+names|\s+values)?\s+(?:repeat|recur|are\s+repeated|appear|are\s+reused)\s+(?:across|in\s+(?:several|many|different|other|more\s+than\s+one))\s+(.+)$/i.exec(s);
    return m ? [{ kind: 'check', check: { kind: 'repeatAcross', column: clean(m[1]), across: clean(m[2]) } }] : null;
  },
  s => {
    const MON = String.raw`((?:[A-Za-z]{3,9}\s+)?\d{4})`;
    const m = new RegExp(String.raw`^(.+?)\s+(?:run|runs|go|goes|span|spans|range|ranges|are|is|cover|covers)\s+from\s+${MON}\s+(?:to|until|through|till|-)\s+${MON}$`, 'i').exec(s);
    return m ? [{ kind: 'check', check: { kind: 'dateRange', subject: clean(m[1]), from: m[2], to: m[3] } }] : null;
  },
  s => {
    const m = /^(?:some|a\s+few|several|many|a\s+number\s+of)\s+(.+?)\s+dates?\s+(?:fall|are|land|go|end\s+up)\s+(?:in|into|within)\s+((?:[A-Za-z]{3,9}\s+)?\d{4})$/i.exec(s);
    return m ? [{ kind: 'check', check: { kind: 'datesFallIn', columns: listOf(m[1]), month: m[2] } }] : null;
  },
  // data types: "the three dates = Date", "Quantity = Whole Number", "set Sales to Decimal Number"
  s => {
    const body = s.replace(/^(?:check|set|change|fix|confirm|verify|make\s+sure(?:\s+of)?|review)\s+(?:that\s+)?(?:the\s+|all\s+)?(?:data\s+)?types?(?:\s+of\s+(?:the\s+)?columns)?\s*(?::|,|-|so\s+that|as\s+follows:?)?\s*/i, '')
      .replace(/^(?:set|change|convert|make|turn)\s+(?:the\s+)?(?:data\s+)?(?:type\s+of\s+)?/i, '');
    const m = new RegExp(String.raw`^(.+?)\s*(?:=|:|→|->|\bshould\s+be\b|\bmust\s+be\b|\bis\b|\bare\b|\bto\b|\bas\b|\binto\b|(?=\s+an?\s+))\s*(?:a\s+|an\s+|the\s+)?(?:type\s+)?((?:${TYPE_ALT})(?:\s*\/\s*(?:${TYPE_ALT}))*)(?:\s+(?:type|format))?$`, 'i').exec(body)
      ?? (/^(?:set|change|convert|make|turn|cast)\s/i.test(s) ? new RegExp(String.raw`^(.+?)\s+(?:a\s+|an\s+)?((?:${TYPE_ALT})(?:\s*\/\s*(?:${TYPE_ALT}))*)(?:\s+(?:type|format))?$`, 'i').exec(body) : null);
    // "Check the data types:" heads the type steps that follow it
    if (!m) return /^(?:check|review|verify|set)\s+(?:the\s+|all\s+)?(?:data\s+)?types$/i.test(s) ? [] : null;
    const t = typeFor(m[1], m[2]);
    return t ? [{ kind: 'types', columns: m[1].trim(), type: t[1], label: t[2] }] : null;
  },
  // guidance
  s => (/^(?:always\s+|only\s+)?use\s+.+?\s+(?:for|when|in)\s+.+$/i.test(s) || /^(?:never|don'?t|do\s+not|avoid)\s+(?:use\s+)?/i.test(s) || /^(?:always|only)\s+use\b/i.test(s)
    ? [{ kind: 'note', text: s, why: /^(?:never|don'?t|do\s+not|avoid)/i.test(s) ? 'never' : 'guidance' }] : null),
  // field definitions & schema lines ("Row ID: Running row number (not a business value; never sum it)")
  s => {
    const colon = /^([A-Za-z][\w /,'-]{0,60}?)\s*:\s*(.+)$/.exec(s);
    if (!colon) return null;
    const col = colon[1].trim();
    const desc = colon[2].trim();
    if (/\b(?:never\s+sum|don'?t\s+sum|do\s+not\s+sum|not\s+a\s+business\s+value|no\s+summari[sz]ation)\b/i.test(desc)) {
      return [{ kind: 'summarize', columns: listOf(col), how: 'none' }, { kind: 'note', text: s, why: 'guidance' }];
    }
    return [{ kind: 'note', text: s, why: 'guidance' }];
  },
  // data quality / cleaning checks: "Check for missing values, duplicates, and outliers"
  s => {
    const m = /^(?:check|audit|inspect|clean|handle)\s+(?:for\s+)?(?:missing(?:\s+values)?|duplicates?|outliers?|blanks?)/i.exec(s);
    return m ? [{ kind: 'removeRows', what: 'duplicate' }, { kind: 'note', text: s, why: 'guidance' }] : null;
  },
  // "Create derived fields:" or "derived fields:"
  s => (/^(?:create|make|add|calculate|build)\s+(?:the\s+)?derived\s+(?:fields?|columns?|measures?)\b/i.test(s) ? [{ kind: 'note', text: s, why: 'guidance' }] : null),
  // derived field / column / measure assignments: "Engagement Index = average of JobSatisfaction + ..."
  s => {
    const m = /^([A-Za-z][\w /,'-]{1,50}?)\s*=\s*(.+)$/.exec(s);
    if (!m) return null;
    const name = m[1].trim();
    const desc = m[2].trim();
    if (/^(?:the|a|an|and|or|if|so|where|when|with)\b/i.test(name)) return null;
    if (TYPE_WORDS.some(([re]) => re.test(desc))) return null;
    return [{ kind: 'note', text: `${name} = ${desc}`, why: 'guidance' }];
  },
  // Deliverables and business question headings
  s => (/^(?:deliverables|interactive\s+dashboard|executive\s+(?:visual\s+)?report|what-if\s+scenario(?:\s+calculator)?)\b/i.test(s) ? [{ kind: 'note', text: s, why: 'report' }] : null),
  // Analytical / business brief tasks & goals (visualize, segment, identify, recommend, correlate, track, suggest, propose, analyze, build/create dashboard/report/heatmap/calculator/index)
  s => {
    if (/^(?:visuali[sz]e|segment|identify|recommend|correlate|track|suggest|propose|analy[sz]e|compare|model|calculate)\b/i.test(s)) {
      return [{ kind: 'note', text: s, why: 'guidance' }];
    }
    if (/^(?:create|build|make|add|design|develop|include|use|show|showcase|provide)\b.*\b(?:dashboard|report|visual|chart|heatmap|index|calculator|matrix|funnel|tree|drill-down|filter|scenario|target|intervention|strategy|policy|overview|comparison|outcome|slab|rate|composition|headcount)\b/i.test(s)) {
      return [{ kind: 'note', text: s, why: 'guidance' }];
    }
    return null;
  },
  // "Dataset Fields to Use" or "Fields to Use" header
  s => (/^(?:dataset\s+)?fields?\s+(?:to\s+use|used)\b/i.test(s) ? [{ kind: 'note', text: s, why: 'guidance' }] : null),
  // comma-separated list of dataset fields without verbs
  s => {
    const items = listOf(s);
    if (items.length >= 4 && !VERBS.test(s)) {
      return [{ kind: 'note', text: `Dataset fields: ${items.join(', ')}`, why: 'guidance' }];
    }
    return null;
  },
];

/** Sentences of the prose, one instruction or fact each. */
function clauses(prose: string): string[] {
  // a line broken in the middle of a sentence joins the next one
  const lines = prose.split('\n').map(l => l.trim()).filter(Boolean);
  const joined: string[] = [];
  for (const l of lines) {
    const prev = joined[joined.length - 1];
    const isNewItem = /^[\s•\-*·▪▫\u2022\u25E6\u2023\u25AA\u25AB]|^(?:step\s+)?(?:\d+[\.\):]|\([a-z0-9]+\))/i.test(l);
    const dangling = prev !== undefined && /\b(?:by|to|as|from|in|on|into|of|and|with|then|or|→|->|=)$/i.test(prev);
    if (!isNewItem && prev !== undefined && (dangling || (!/[.!?:;]$/.test(prev) && /^[a-z(]/.test(l)))) {
      joined[joined.length - 1] = `${prev} ${l}`;
    } else {
      joined.push(l);
    }
  }
  const out: string[] = [];
  const VERB_AFTER = String.raw`(?=(?:rename|load|set|remove|delete|drop|trim|clean|create|build|make|add|relate|link|connect|mark|sort|hide|change|convert|call|name|mention|use|count)\b)`;
  for (const line of joined) {
    const unbulleted = stripListPrefix(line);
    // Don't strip parentheses if they contain crucial instructions like "never sum" or "don't summarize"
    let flat = unbulleted.replace(/[’‘]/g, "'").replace(/[“”]/g, '"');
    if (/^(?:validate|verify|check)\s+.*=/i.test(flat)) {
      // Arithmetic parentheses express precedence, not optional prose.
    } else if (!/\b(?:never|don'?t|do\s+not)\s+sum\b/i.test(flat)) {
      flat = flat.replace(/\s*\([^()]*\)/g, '');
    } else {
      flat = flat.replace(/\(([^()]*)\)/g, '; $1; ');
    }
    flat = flat.replace(/\s+/g, ' ').trim();
    // ("Whole Number.Remove the" is two sentences whose line break was lost in a one-line box)
    for (const sentence of flat.split(/(?<=[a-z0-9%)\]"'])[.!?]+\s+(?=[A-Z])|(?<=[.!?])\s+(?=[A-Z])|(?<=[a-z%)\]])\.(?=[A-Z][a-z])/)) {
      // "Trim the Product Name column: three names end with a space" is an instruction, then a reason
      const colon = /^([^:]+?):\s+(.+)$/.exec(sentence);
      const colonHead = colon ? stripListPrefix(colon[1]) : '';
      const parts = (colon && VERBS.test(colonHead) ? [colon[1], colon[2]] : [sentence]).flatMap(x => x.split(/\s*;\s*/));
      for (const part of parts) {
        const pieces = part.split(new RegExp(String.raw`\s*,?\s+(?:and|then|and\s+then)\s+${VERB_AFTER}|\s*,\s+so\s+|\s*,\s+${VERB_AFTER}|\s*,\s+(?=never\b)`, 'i'));
        for (const p of pieces) {
          const t = stripListPrefix(p.trim().replace(/^(?:and|then|also|please|so)\s+/i, '').replace(/[.!?,;:]+$/, ''));
          if (t) out.push(t);
        }
      }
    }
  }
  return out;
}

/** The steps a brief asks for, or null when the text does not read as a data preparation brief. */
export function planBrief(input: string, options: { singleTask?: boolean } = {}): PrepPlan | null {
  const text = normalizeLanguage(input).replace(/\r/g, '');
  if (text.trim().length < 12) return null;
  const defs = findDefinitions(text);
  // the prose: everything that is not a definition; a // comment belongs to the definition before it
  const pieces: { text: string; it?: string; comment?: boolean }[] = [];
  let at = 0;
  defs.forEach((d, k) => {
    pieces.push(...splitComments(text.slice(at, d.start), k ? defs[k - 1].name : undefined));
    pieces.push({ text: `\u0000${k}` });
    at = d.end;
  });
  pieces.push(...splitComments(text.slice(at), defs.length ? defs[defs.length - 1].name : undefined));

  const steps: PrepStep[] = [];
  let it: string | undefined;
  let modelKinds = 0, recognised = 0;
  for (const p of pieces) {
    const dm = /^\u0000(\d+)$/.exec(p.text);
    if (dm) {
      const d = defs[+dm[1]];
      const isTable = d.as === 'table' || (!d.as && TABLE_FNS.test(d.dax));
      const isColumn = !isTable && (d.as === 'column' || (!d.as && isRowFormula(d.dax)));
      steps.push({ action: isTable ? { kind: 'table', name: d.name, dax: d.dax } : isColumn ? { kind: 'column', name: d.name, dax: d.dax } : { kind: 'measure', name: d.name, dax: d.dax }, said: `${d.name} = ${d.dax}` });
      if (isTable) it = d.name;
      continue;
    }
    for (const c of clauses(p.comment ? p.text.replace(/\n/g, ' ') : p.text)) {
      const ctx = { it: p.it ?? it };
      let acts: PrepAction[] | null = null;
      for (const read of READERS) { acts = read(c, ctx); if (acts) break; }
      if (!acts) acts = [VERBS.test(c) ? { kind: 'unknown', text: c } : { kind: 'note', text: c }];
      for (const a of acts) {
        steps.push({ action: a, said: c });
        if (a.kind !== 'note' && a.kind !== 'unknown') recognised++;
        if (['audit', 'types', 'summarize', 'calendar', 'relate', 'markDate', 'sortBy', 'hierarchy', 'countAs', 'check'].includes(a.kind)) modelKinds++;
        if (a.kind === 'calendar') it = defs.find(d => /\bCALENDAR(?:AUTO)?\s*\(/i.test(d.dax))?.name ?? 'Calendar';
        if (a.kind === 'load') it = a.source;
        if (a.kind === 'rename') it = a.to;
      }
    }
  }
  // "Verify grain": the grain the brief names elsewhere ("billed subscription-months", "one row per order per day")
  const grain = /\bone\s+row\s+per\s+([a-z]+)(?:\s+(?:per|and|by)\s+([a-z]+))?/i.exec(text) ?? /\b([a-z]{3,})[-\s](month|day|week|year|quarter)s?\b/i.exec(text.replace(/\b(?:billed|active|paid|monthly|unique)\s+/gi, ''));
  if (grain) for (const st of steps) if (st.action.kind === 'audit' && st.action.mode === 'grain' && !st.action.keys) st.action.keys = [grain[1].toLowerCase(), ...(grain[2] ? [grain[2].toLowerCase()] : [])];
  // a brief: several model steps, or definitions with instructions around them, or structured business analytics briefs
  const hasBusinessBrief = /(?:Step\s*\d+:|Deliverables\b|Data\s+Preparation\b|Interactive\s+Dashboard|Executive\s+Visual\s+Report|Employee\s+Attrition)/i.test(text)
    || (/(?:^|\n)\s*1[\.\)]\s+[A-Za-z]/m.test(text) && /(?:^|\n)\s*2[\.\)]\s+[A-Za-z]/m.test(text) && text.length > 200);
  const isBrief = defs.length >= 2 || (defs.length >= 1 && recognised >= 1) || (modelKinds >= 2 && recognised >= 3) || hasBusinessBrief;
  return isBrief || options.singleTask ? { steps, definitions: defs.length } : null;
}

/** Prose with // comments split out; a comment runs to the end of the text before the next definition. */
function splitComments(s: string, owner: string | undefined): { text: string; it?: string; comment?: boolean }[] {
  const out: { text: string; it?: string; comment?: boolean }[] = [];
  const i = s.indexOf('//');
  if (i < 0) { if (s.trim()) out.push({ text: s }); return out; }
  if (s.slice(0, i).trim()) out.push({ text: s.slice(0, i) });
  const rest = s.slice(i);
  // A comment extends across lines while indented or part of the same block, but stops at a blank line before prose or a non-comment line
  const lines = rest.split('\n');
  let commentEndLine = lines.length;
  for (let idx = 0; idx < lines.length; idx++) {
    const l = lines[idx];
    if (idx === 0) continue; // First line has `//`
    if (!l.trim()) {
      // Check if any subsequent non-empty line is indented or has `//`
      const nextNonEmpty = lines.slice(idx + 1).find(x => x.trim().length > 0);
      if (nextNonEmpty && (nextNonEmpty.startsWith('//') || /^\s+/.test(nextNonEmpty))) {
        continue;
      }
      commentEndLine = idx;
      break;
    }
    if (/^\s+/.test(l) || l.trim().startsWith('//')) {
      continue;
    }
    // Non-empty line starting at column 0 without `//`
    commentEndLine = idx;
    break;
  }
  const commentText = lines.slice(0, commentEndLine).join('\n').replace(/\/\/+/g, ';');
  const proseText = lines.slice(commentEndLine).join('\n');
  out.push({ text: commentText, it: owner, comment: true });
  if (proseText.trim()) out.push({ text: proseText });
  return out;
}

/** "Jan 2022" or "2022" as the first or last day it covers (Excel serials). */
export function monthSerial(text: string, end: boolean): number | null {
  const m = /^(?:([A-Za-z]{3,9})\s+)?(\d{4})$/.exec(text.trim());
  if (!m) return null;
  const y = +m[2];
  const MONTHS = ['jan', 'feb', 'mar', 'apr', 'may', 'jun', 'jul', 'aug', 'sep', 'oct', 'nov', 'dec'];
  const mi = m[1] ? MONTHS.indexOf(m[1].slice(0, 3).toLowerCase()) : end ? 11 : 0;
  if (mi < 0) return null;
  const t = end ? Date.UTC(y, mi + 1, 0) : Date.UTC(y, mi, 1);
  return Math.round((t - Date.UTC(1899, 11, 30)) / 86400000);
}

/** What a step will do, in a few words (shown before running). */
export function describeAction(a: PrepAction): string {
  switch (a.kind) {
    case 'audit': return a.mode === 'grain' ? `Inspect row grain${a.keys?.length ? ` (one row per ${a.keys.join(' per ')})` : ''} and duplicate rows` : a.mode === 'blanks' ? `Preserve and explain blanks in ${a.columns?.join(', ')}` : `Validate ${a.expression} (absolute tolerance ${a.tolerance})`;
    case 'load': return `Load ${a.source}`;
    case 'rename': return `Rename ${a.from ?? 'the query'} to ${a.to}`;
    case 'types': return `Set ${a.columns} to ${a.label}`;
    case 'remove': return `Remove ${a.columns.join(', ')}`;
    case 'removeRows': return `Remove ${a.what} rows`;
    case 'summarize': return `Set ${a.columns.join(', ')} to ${a.how === 'none' ? "Don't summarize" : a.how}`;
    case 'text': return `${a.op === 'trim' ? 'Trim' : a.op === 'clean' ? 'Clean' : a.op === 'upper' ? 'Upper case' : a.op === 'lower' ? 'Lower case' : 'Capitalize'} ${a.columns.join(', ')}`;
    case 'hierarchy': return `Make the ${a.levels.join(' > ')} hierarchy`;
    case 'calendar': return `Build the calendar${a.on ? ` on ${a.on}` : ''}${a.from && a.to ? ` covering ${a.from} to ${a.to}` : ''}`;
    case 'relate': return `Relate ${a.a} to ${a.b}`;
    case 'markDate': return `Mark ${a.table} as the date table`;
    case 'sortBy': return `Sort ${a.column} by ${a.by}`;
    case 'countAs': return `Count ${a.noun} as distinct ${a.columns.join(' + ')}`;
    case 'check': return `Check: ${checkWords(a.check)}`;
    case 'table': return `Make the table ${a.name}`;
    case 'measure': return `Make the measure ${a.name}`;
    case 'column': return `Make the calculated column ${a.name}`;
    case 'note': return `Note: ${a.text}`;
    case 'unknown': return `Not understood: ${a.text}`;
  }
}

export function checkWords(c: PrepCheck): string {
  switch (c.kind) {
    case 'notUnique': return `${c.column} is not unique${c.across ? ` across ${c.across}` : ''}`;
    case 'mapsToMany': return `${c.column} maps to more than one ${c.other}`;
    case 'repeatAcross': return `${c.column} repeats across ${c.across}`;
    case 'dateRange': return `${c.subject} run from ${c.from} to ${c.to}`;
    case 'datesFallIn': return `some ${c.columns.join(' and ')} dates fall in ${c.month}`;
  }
}

