// What a sentence about the open data asks for, in a shape every language can
// be written from: one table, the groups, the values worked out, the filters,
// the order and how many rows. DAX, Power Query M, SQL and pandas are all
// written from this one reading, so the four always agree with each other.
//
// The words are read with MeeBI's own question reader (typos, everyday names
// for columns, "top 5", "by month"), then this adds what a chart does not need
// but code does: number conditions ("units over 5"), "not" and "excluding",
// plain row listings, ratios ("profit divided by sales") and new columns
// ("price times units").

import type { Model } from '../model';
import type { Agg, DateLevel, FieldRef } from '../types';
import { answer } from '../nlq';
import { readQuestion } from '../vocabulary';
import { isIdName, isIdentifierColumn } from '../understand';

export type AggFn = 'sum' | 'avg' | 'count' | 'countRows' | 'countDistinct' | 'min' | 'max' | 'median';

export interface IntentValue {
  /** the name of the result column ("Total Revenue") */
  name: string;
  fn: AggFn;
  /** the column summarised (none for a row count) */
  column?: string;
  /** a model measure used as is (only DAX can run it; the others get its simple form when it has one) */
  measure?: { name: string; formula: string };
}

export interface IntentGroup { column: string; level?: DateLevel }

export type CondOp = 'eq' | 'ne' | 'in' | 'notIn' | 'gt' | 'ge' | 'lt' | 'le' | 'between' | 'year';
export interface IntentCond { column: string; op: CondOp; values: (string | number)[]; type: 'text' | 'number' | 'date' | 'boolean' }

export interface DataIntent {
  kind: 'summary' | 'rows' | 'column';
  table: string;
  tableId: string;
  groups: IntentGroup[];
  values: IntentValue[];
  /** one value divided by another, shown after the values */
  ratio?: { name: string; num: IntentValue; den: IntentValue; percent: boolean };
  filters: IntentCond[];
  /** for a row listing: the columns shown (all when empty) */
  columns: string[];
  /** a new column worked out on every row */
  newColumn?: { name: string; left: string; op: '+' | '-' | '*' | '/'; right: string | number };
  sort?: { by: string; desc: boolean };
  limit?: number;
  /** the reading in plain words */
  said: string;
  /** what could not be carried into the code, said plainly */
  notes: string[];
}

const AGG_OF: Partial<Record<Agg, AggFn>> = { sum: 'sum', avg: 'avg', count: 'count', countDistinct: 'countDistinct', min: 'min', max: 'max', median: 'median' };
const FN_WORD: Record<AggFn, string> = { sum: 'Total', avg: 'Average', count: 'Count of', countRows: 'Number of', countDistinct: 'Distinct', min: 'Lowest', max: 'Highest', median: 'Median' };

export const valueName = (fn: AggFn, column?: string) => (fn === 'countRows' ? 'Rows' : `${FN_WORD[fn]} ${column}`);

const escRe = (s: string) => s.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
/** The ways people type a column's name: "Unit_Price" is also "unit price". */
const spellings = (c: string) => [...new Set([c.toLowerCase(), c.toLowerCase().replace(/[_\-.]+/g, ' ').replace(/\s+/g, ' ').trim()])];

/** Strip what tells MeeBI which language or how to say it, leaving the ask itself. */
export function cleanAsk(text: string): string {
  return text
    .replace(/[•▪◦●■►▸‣⁃]/g, ' ')
    .replace(/\r?\n+/g, '. ')
    .replace(/\b(?:in|as|using|with|into|to)\s+(?:a\s+)?(?:dax|power\s*query|m|sql|duckdb|python|pandas)(?:\s+(?:code|query|script|measure|formula|language|statement))?\b/gi, ' ')
    .replace(/^\s*(?:(?:please|pls|kindly|can you|could you)\s+)*(?:(?:write|generate|give me|make|create|build|show me|get me|produce)\b\s*)?(?:me\s+)?(?:(?:an?|the)\s+)?(?:(?:dax|power\s*query|m|sql|python|pandas)\s+)?(?:(?:code|query|script|measure|statement|formula)\b\s*)?(?:(?:for|to|that|which|showing|of)\s+)?/i, '')
    .replace(/\s*\.\s*\./g, '.').replace(/\s+/g, ' ').trim();
}

/** The column named in a field reference, with the table it lives on. */
function colOf(model: Model, f: FieldRef): { tableId: string; table: string; column: string } | null {
  if (!f.table || !f.column) return null;
  const t = model.table(f.table);
  return t ? { tableId: t.id, table: t.name, column: f.column } : null;
}

function valueOf(model: Model, f: FieldRef, notes: string[]): { v: IntentValue; tableId?: string } | null {
  if (f.measure) {
    const m = model.measure(f.measure);
    if (!m) return null;
    const simple = model.simpleMeasure(m);
    const fn = simple?.agg ? AGG_OF[simple.agg] : undefined;
    if (simple?.column && fn) return { v: { name: m.name, fn, column: simple.column, measure: { name: m.name, formula: m.formula } }, tableId: simple.table };
    notes.push(`The measure ${m.name} is used as it is in DAX; the other languages need its formula written out (${m.formula.replace(/\s+/g, ' ').slice(0, 80)}).`);
    return { v: { name: m.name, fn: 'sum', measure: { name: m.name, formula: m.formula } }, tableId: m.tableId };
  }
  const c = colOf(model, f);
  if (!c) return null;
  let fn: AggFn = (f.agg && AGG_OF[f.agg]) ?? 'sum';
  // a count with a label like "Orders" counts rows
  if (fn === 'count' && f.label) return { v: { name: f.label, fn: 'countRows' }, tableId: c.tableId };
  // a code (SKU, UPC/EAN, tariff or catalog number) is counted, never added up or averaged
  if (fn === 'sum' || fn === 'avg' || fn === 'median') {
    const ds = model.dataset(c.tableId);
    const k = ds ? ds.headers.indexOf(c.column) : -1;
    if (ds && k >= 0 && ds.types[k] === 'number' && isIdentifierColumn(c.column, ds.cols[k])) {
      fn = 'countDistinct';
      notes.push(`${c.column} is an identifier (a code, not an amount), so the code counts its different values instead of adding them up.`);
    }
  }
  return { v: { name: valueName(fn, c.column), fn, column: c.column }, tableId: c.tableId };
}

const OPS: [RegExp, CondOp][] = [
  [/^(?:is |are |was |were )?(?:greater than or equal to|more than or equal to|at least|no less than|>=|minimum of|min)$/, 'ge'],
  [/^(?:is |are |was |were )?(?:less than or equal to|at most|no more than|<=|maximum of|max|up to)$/, 'le'],
  [/^(?:is |are |was |were )?(?:greater than|more than|over|above|higher than|bigger than|exceeds|exceeding|exceed|>)$/, 'gt'],
  [/^(?:is |are |was |were )?(?:less than|fewer than|under|below|lower than|smaller than|<)$/, 'lt'],
  [/^(?:is |are |was |were )?(?:equal to|equals|equal|exactly|=|==|is|of)$/, 'eq'],
  [/^(?:is |are |was |were )?(?:not equal to|not|!=|<>)$/, 'ne'],
];
const OP_WORDS = '(?:is |are |was |were )?(?:greater than or equal to|more than or equal to|less than or equal to|greater than|more than|less than|fewer than|higher than|lower than|bigger than|smaller than|at least|at most|no less than|no more than|not equal to|equal to|equals|exactly|exceeding|exceeds|exceed|over|above|under|below|up to|>=|<=|!=|<>|==|=|>|<)';
const NUM = '(-?\\d[\\d,]*(?:\\.\\d+)?)\\s*(k|m|mn|million|thousand|lakh|lakhs|cr|crore|%)?';
const scaleNum = (n: string, unit?: string) => {
  let v = Number(n.replace(/,/g, ''));
  const u = (unit ?? '').toLowerCase();
  if (u === 'k' || u === 'thousand') v *= 1e3; else if (u === 'm' || u === 'mn' || u === 'million') v *= 1e6;
  else if (u === 'lakh' || u === 'lakhs') v *= 1e5; else if (u === 'cr' || u === 'crore') v *= 1e7; else if (u === '%') v /= 100;
  return v;
};
const opOf = (w: string): CondOp => OPS.find(([re]) => re.test(w.trim()))?.[1] ?? 'eq';

/** Number conditions on the number columns: "units over 5", "more than 5 units", "price between 10 and 50". */
function numberConditions(text: string, cols: string[]): { conds: IntentCond[]; used: [number, number][] } {
  const conds: IntentCond[] = [], used: [number, number][] = [];
  for (const c of cols) for (const sp of spellings(c)) {
    const name = escRe(sp);
    const between = new RegExp(`\\b${name}\\s+(?:is\\s+|are\\s+)?between\\s+${NUM}\\s+(?:and|to|-)\\s+${NUM}`, 'g');
    for (const m of text.matchAll(between)) { conds.push({ column: c, op: 'between', values: [scaleNum(m[1], m[2]), scaleNum(m[3], m[4])], type: 'number' }); used.push([m.index!, m.index! + m[0].length]); }
    const after = new RegExp(`\\b${name}\\s+${OP_WORDS}\\s+${NUM}`, 'g');
    for (const m of text.matchAll(after)) {
      if (used.some(([a, b]) => m.index! >= a && m.index! < b)) continue;
      const op = opOf(m[0].slice(sp.length).replace(new RegExp(`${NUM}$`), '').trim());
      conds.push({ column: c, op, values: [scaleNum(m[1], m[2])], type: 'number' }); used.push([m.index!, m.index! + m[0].length]);
    }
    const before = new RegExp(`${OP_WORDS}\\s+${NUM}\\s+${name}\\b`, 'g');
    for (const m of text.matchAll(before)) {
      if (used.some(([a, b]) => m.index! >= a && m.index! < b)) continue;
      const opText = m[0].slice(0, m[0].search(/-?\d/)).trim();
      conds.push({ column: c, op: opOf(opText), values: [scaleNum(m[1], m[2])], type: 'number' }); used.push([m.index!, m.index! + m[0].length]);
    }
  }
  return { conds, used };
}

const NEG = /\b(?:not|excluding|exclude|except|without|other than|apart from|but not|isn't|isnt|aren't|no)\s+(?:the\s+|for\s+|in\s+)?$/;

/** Read a sentence about the open data. Null when it does not name anything in the data. */
export function readIntent(model: Model, sentence: string): DataIntent | null {
  if (!model.wb.tables.length) return null;
  const asked = cleanAsk(sentence);
  if (!asked) return null;
  const tidied = readQuestion(asked, model).text || asked;
  const low = ' ' + tidied.toLowerCase().replace(/[“”"]/g, '').replace(/[?!]+/g, ' ').replace(/\s+/g, ' ') + ' ';
  let r: ReturnType<typeof answer> = null;
  try { r = answer(tidied, model); } catch { r = null; }
  if (!r) return null;
  const v = r.visual;
  const notes: string[] = [];

  // the home table: where the first value or group lives
  const firstRef = v.values[0] ?? v.category[0];
  let tableId = firstRef?.table ?? (firstRef?.measure ? model.measure(firstRef.measure)?.tableId : undefined) ?? model.wb.tables[0].id;
  const values: IntentValue[] = [];
  for (const f of v.values) {
    const got = valueOf(model, f, notes);
    if (!got) continue;
    if (got.tableId && got.tableId !== tableId && !values.length) tableId = got.tableId;
    if (got.tableId && got.tableId !== tableId) { notes.push(`${got.v.name} is on another table, so it is left out; join the tables first to use both.`); continue; }
    values.push(got.v);
  }
  const table = model.table(tableId);
  if (!table) return null;
  const ds = model.dataset(tableId);
  if (!ds) return null;
  const typeOf = (c: string) => ds.types[ds.headers.indexOf(c)] ?? 'text';
  const numberCols = ds.headers.filter((_, i) => ds.types[i] === 'number');

  const groups: IntentGroup[] = [];
  for (const f of v.category) {
    const c = colOf(model, f);
    if (!c) continue;
    if (c.tableId !== tableId) { notes.push(`${c.column} is on ${c.table}, not ${table.name}; the code groups by columns of ${table.name} only.`); continue; }
    // "top 5 products by profit": a number column after "by" is what to rank by, not a group
    if (typeOf(c.column) === 'number' && !isIdName(c.column) && !/year|month|quarter|week|day|age|level|grade|rating|score|band|bucket|size/i.test(c.column)) {
      if (!values.some(x => x.column === c.column)) values.push({ name: valueName('sum', c.column), fn: 'sum', column: c.column });
      continue;
    }
    groups.push({ column: c.column, level: typeOf(c.column) === 'date' ? (f.dateLevel ?? 'yearMonth') : undefined });
  }
  // the row count the reader adds when it found no value is not wanted once a value is there
  if (values.length > 1) for (let i = values.length - 1; i >= 0; i--) if (values[i].fn === 'countRows' && !/\b(how many|number of|count)\b/.test(low)) values.splice(i, 1);
  // a value named first ("profit by product") leads, not one moved over from the groups
  const firstNamed = values.map(x => ({ x, at: x.column ? Math.min(...spellings(x.column).map(sp => { const i = low.indexOf(' ' + sp + ' '); return i < 0 ? 1e9 : i; })) : 1e9 })).sort((a, b) => a.at - b.at);
  if (firstNamed.length > 1 && firstNamed[0].at < 1e9) { values.length = 0; values.push(...firstNamed.map(y => y.x)); }

  // filters the question reader found (values of a column), with "not"/"excluding" read here
  const filters: IntentCond[] = [];
  for (const f of v.filters) {
    if (f.topN) continue;
    const c = colOf(model, f.field);
    if (!c || c.tableId !== tableId) continue;
    if (f.field.dateLevel === 'year' && f.values?.length) { filters.push({ column: c.column, op: 'year', values: f.values.map(k => Number(k.replace(/^y/, ''))), type: 'date' }); continue; }
    if (!f.values?.length) continue;
    const t = typeOf(c.column);
    const ci = ds.headers.indexOf(c.column);
    // keys are lower case: the value as it is written in the data
    const vals = f.values.map(k => { const x = k.replace(/^[snb]/, ''); return t === 'text' && ci >= 0 ? realValue(ds.cols[ci], x) : x; });
    const typed = vals.map(x => (t === 'number' && x !== '' && !Number.isNaN(Number(x)) ? Number(x) : x));
    const neg = vals.some(x => { const i = low.indexOf(' ' + x.toLowerCase() + ' '); return i >= 0 && NEG.test(low.slice(Math.max(0, i - 24), i + 1)); });
    const prev = filters.find(p => p.column === c.column && (neg ? p.op === 'ne' || p.op === 'notIn' : p.op === 'eq' || p.op === 'in'));
    if (prev) { prev.values.push(...typed); prev.op = neg ? 'notIn' : 'in'; continue; }
    filters.push({ column: c.column, op: neg ? 'ne' : 'eq', values: typed, type: t === 'date' ? 'date' : t === 'bool' ? 'boolean' : t === 'number' ? 'number' : 'text' });
  }
  const nc = numberConditions(low, numberCols);
  for (const c of nc.conds) if (!filters.some(f => f.column === c.column && f.op === c.op && f.values.join() === c.values.join())) filters.push(c);
  // a value only named in a number condition is a filter, not something to total
  const condCols = new Set(nc.conds.map(c => c.column));
  const namedElsewhere = (col: string) => spellings(col).some(sp => {
    let at = 0;
    for (const m of low.matchAll(new RegExp(`\\b${escRe(sp)}\\b`, 'g'))) { if (!nc.used.some(([a, b]) => m.index! >= a && m.index! < b)) at++; }
    return at > 0;
  });
  for (let i = values.length - 1; i >= 0; i--) {
    const col = values[i].column;
    if (col && condCols.has(col) && !namedElsewhere(col) && values.length > 1) values.splice(i, 1);
  }

  // a new column worked out on each row
  const rowWords = /\b(new column|calculated column|add (?:a )?column|for each row|for every row|per row|on each row|each row)\b/.test(low);
  const arith = new RegExp(`\\b(${numberCols.flatMap(spellings).map(escRe).sort((a, b) => b.length - a.length).join('|')})\\s+(times|multiplied by|x|\\*|plus|\\+|added to|minus|less|-|divided by|over|\\/)\\s+(${[...numberCols.flatMap(spellings).map(escRe).sort((a, b) => b.length - a.length), '\\d+(?:\\.\\d+)?'].join('|')})\\b`);
  const am = numberCols.length ? arith.exec(low) : null;
  const byName = (w: string) => numberCols.find(c => spellings(c).includes(w));
  const opWord = (w: string): '+' | '-' | '*' | '/' => (/times|multiplied|^x$|\*/.test(w) ? '*' : /plus|\+|added/.test(w) ? '+' : /minus|less|-/.test(w) ? '-' : '/');
  const said = r.interpretation.replace(/ as a \w+\.$/, '.');

  if (am && rowWords) {
    const left = byName(am[1])!, right = byName(am[3]) ?? Number(am[3]);
    const op = opWord(am[2]);
    const named = /\b(?:called|named)\s+([a-z][\w ]{1,30}?)(?:\s+(?:as|that|which|=)|$)/.exec(low.trim())?.[1];
    const name = named ? named.replace(/\b\w/g, m => m.toUpperCase()) : `${left} ${{ '*': 'x', '+': 'plus', '-': 'minus', '/': 'per' }[op]} ${right}`;
    return { kind: 'column', table: table.name, tableId, groups: [], values: [], filters, columns: [], newColumn: { name, left, op, right }, limit: 20, said: `A new column ${name}: ${left} ${op} ${right} on every row of ${table.name}.`, notes };
  }

  // one value divided by another: "revenue divided by units", "cost as a % of revenue", "profit margin"
  let ratio: DataIntent['ratio'];
  if (am && am[2] && opWord(am[2]) === '/' && byName(am[3])) {
    const a = byName(am[1])!, b = byName(am[3])!;
    ratio = { name: `${a} per ${b}`, num: { name: valueName('sum', a), fn: 'sum', column: a }, den: { name: valueName('sum', b), fn: 'sum', column: b }, percent: false };
  } else {
    const pct = new RegExp(`\\b(${numberCols.flatMap(spellings).map(escRe).join('|')})\\s+as\\s+(?:a\\s+)?(?:%|percent|percentage|share)\\s+of\\s+(${numberCols.flatMap(spellings).map(escRe).join('|')})\\b`).exec(low);
    if (numberCols.length && pct) {
      const a = byName(pct[1])!, b = byName(pct[2])!;
      ratio = { name: `${a} % of ${b}`, num: { name: valueName('sum', a), fn: 'sum', column: a }, den: { name: valueName('sum', b), fn: 'sum', column: b }, percent: true };
    } else if (/\bmargin\b/.test(low)) {
      const profit = numberCols.find(c => /profit|margin|earning|income/i.test(c) && !/%|pct|percent|rate/i.test(c));
      const sales = numberCols.find(c => /sales|revenue|turnover|amount/i.test(c) && c !== profit);
      if (profit && sales) ratio = { name: `${profit} Margin %`, num: { name: valueName('sum', profit), fn: 'sum', column: profit }, den: { name: valueName('sum', sales), fn: 'sum', column: sales }, percent: true };
    }
  }
  if (ratio) {
    for (const x of [ratio.num, ratio.den]) if (!values.some(y => y.column === x.column && y.fn === x.fn)) values.push(x);
    // a count of rows the reader added only because it found no value is not wanted
    for (let i = values.length - 1; i >= 0; i--) if (values[i].fn === 'countRows') values.splice(i, 1);
  }

  // rows, not totals: "list the orders where units over 5", "show rows for east"
  const listing = !ratio && !/\b(?:how many|number of|count|total|totals|sum|average|avg|mean|median)\b/.test(low)
    && (/^\s*(?:list|show(?: me)?(?: all| the)? (?:rows|records|orders|entries|lines|transactions|details)|display|select|find|get)\b/.test(low) || (!groups.length && /\b(?:list|rows|records|entries|lines|details|every|each)\b/.test(low)))
    && !/\b(?:by|per|for each|group(?:ed)? by)\s+(?!(?:\w+\s+)?(?:desc|asc|descending|ascending))/.test(low.replace(/\b(?:sorted|ordered|order|sort)\s+by\b/g, ' '));
  if (listing) {
    // the columns named before the conditions ("list region, product and sales where …")
    const head = low.split(/\b(?:where|with|whose|that|which|sorted|ordered|order by|sort by|for|in|having|if|when)\b/)[0];
    const shown = ds.headers.filter(h => spellings(h).some(sp => new RegExp(`\\b${escRe(sp)}\\b`).test(head)));
    const top = /\b(?:top|first|last|bottom)\s+(\d+)\b/.exec(low);
    const sortCol = /\b(?:sorted|ordered|order|sort)\s+by\s+([a-z][\w ]*?)(?:\s+(desc|descending|asc|ascending|highest first|lowest first))?\b(?:\s|$)/.exec(low);
    const sb = sortCol ? ds.headers.find(h => spellings(h).some(sp => sortCol[1].trim() === sp || sortCol[1].startsWith(sp + ' '))) : undefined;
    return {
      kind: 'rows', table: table.name, tableId, groups: [], values: [], filters, columns: shown.length > 1 ? shown : [], limit: top ? Number(top[1]) : 100,
      sort: sb ? { by: sb, desc: /desc|highest/.test(sortCol?.[2] ?? '') } : undefined,
      said: `Rows of ${table.name}${filters.length ? ' where ' + filters.map(condWords).join(' and ') : ''}.`, notes,
    };
  }

  // "how many orders": rows counted, not distinct order dates
  const many = /\b(?:how many|number of|count of|no of|count)\s+(?:the\s+)?([a-z]+)/.exec(low)?.[1];
  for (let i = 0; i < values.length; i++) {
    const x = values[i];
    if ((x.fn === 'countDistinct' || x.fn === 'count') && x.column && typeOf(x.column) === 'date') values[i] = { name: many ? `Number of ${many.replace(/^\w/, m => m.toUpperCase())}` : 'Rows', fn: 'countRows' };
  }
  // "average discount" with no discount column: not something this data can answer
  if ((!values.length || values.every(x => x.fn === 'countRows')) && !many && /\b(average|avg|mean|total|sum|max|maximum|min|minimum|median|highest|lowest)\b/.test(low)) return null;
  if (!values.length) values.push({ name: many ? `Number of ${many.replace(/^\w/, m => m.toUpperCase())}` : 'Rows', fn: 'countRows' });
  // order and how many
  let sort: DataIntent['sort'];
  const lead = ratio ? ratio.name : values[0].name;
  if (v.topN) sort = { by: lead, desc: v.topN > 0 };
  else if (groups.some(g => g.level)) sort = { by: groups.find(g => g.level)!.column, desc: false };
  else if (groups.length) sort = v.sort?.by === 'category' ? { by: groups[0].column, desc: v.sort.dir === 'desc' } : { by: lead, desc: v.sort?.dir !== 'asc' };
  const topWords = /\b(top|best|highest|largest|biggest|bottom|worst|lowest|smallest|least)\s+(\d+)\b/.exec(low);
  if (topWords && groups.length) sort = { by: lead, desc: !/bottom|worst|lowest|smallest|least/.test(topWords[1]) };
  const limit = topWords && groups.length ? Number(topWords[2]) : v.topN ? Math.abs(v.topN) : undefined;
  if (groups.length && groups.every(g => isIdName(g.column))) notes.push(`${groups[0].column} looks like an ID, so there may be one group per row.`);
  const parts = ratio ? [`${ratio.name} (from ${list(values.map(x => x.name.toLowerCase()))})`] : [list(values.map(x => x.name.toLowerCase()))];
  if (groups.length) parts.push(`by ${list(groups.map(g => g.level ? `${g.column} (${g.level === 'yearMonth' ? 'month' : g.level})` : g.column))}`);
  if (filters.length) parts.push(`where ${filters.map(condWords).join(' and ')}`);
  if (limit) parts.push(`${sort?.desc === false ? 'bottom' : 'top'} ${limit}`);
  return { kind: 'summary', table: table.name, tableId, groups, values, ratio, filters, columns: [], sort, limit, said: (parts.join(' ').replace(/^\w/, m => m.toUpperCase()) + '.') || said, notes };
}

/** The value as written in the data, for a lower-case key. */
function realValue(col: unknown[], key: string): string {
  const k = key.toLowerCase();
  for (let i = 0; i < col.length && i < 200000; i++) { const x = col[i]; if (typeof x === 'string' && x.toLowerCase() === k) return x; }
  return key;
}

function list(p: string[]) { return p.length <= 1 ? (p[0] ?? '') : `${p.slice(0, -1).join(', ')} and ${p[p.length - 1]}`; }

/** A condition in words: "Region is East", "Units over 5". */
export function condWords(c: IntentCond): string {
  const v = c.values.map(x => (typeof x === 'number' ? x.toLocaleString('en-US') : x));
  switch (c.op) {
    case 'eq': return `${c.column} is ${v[0]}`;
    case 'ne': return `${c.column} is not ${v[0]}`;
    case 'in': return `${c.column} is ${list(v.map(String)).replace(/ and ([^,]+)$/, ' or $1')}`;
    case 'notIn': return `${c.column} is not ${list(v.map(String)).replace(/ and ([^,]+)$/, ' or $1')}`;
    case 'gt': return `${c.column} over ${v[0]}`;
    case 'ge': return `${c.column} at least ${v[0]}`;
    case 'lt': return `${c.column} under ${v[0]}`;
    case 'le': return `${c.column} at most ${v[0]}`;
    case 'between': return `${c.column} between ${v[0]} and ${v[1]}`;
    case 'year': return `${c.column} in ${c.values.join(' or ')}`;
  }
}
