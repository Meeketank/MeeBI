// DAX written from plain English, typed however people type: misspelt words, chat spelling,
// everyday names for columns ("sales" for Revenue), and loose grammar. One sentence becomes
//   - a measure ("profit margin for east and west in 2025", "sales divided by units"),
//   - a calculated column ("new column price times units", "revenue minus cost for each row"),
//   - or a DAX query / pivot ("pivot of revenue by region and product", "units by month as a table").
// The sentence is first tidied and spell-checked against the open data, then every phrase that
// names a column or measure is rewritten to its real name, so the readers below work on clean text.
// Fully offline. Anything it writes runs in MeeBI's own DAX engine.

import type { Model } from './model';
import type { Table } from './types';
import { readQuestion } from './vocabulary';
import { buildPhrases, matchPhrases } from './nlq';
import { measureFromEnglish, colRef, tableRef, dateColumnFor, type EnglishMeasure } from './quickMeasures';
import { bigColumnTotals } from './bigStats';
import { isIdentifierColumn } from './understand';

export interface DaxDraft {
  kind: 'measure' | 'column' | 'query';
  name: string;
  /** the DAX: a measure expression, a calculated column expression, or a whole DAX query */
  dax: string;
  /** for a calculated column, the same thing as a MeeBI table formula ([@Price]*[@Units]) */
  formula?: string;
  /** the table a calculated column goes on, or a measure's home table */
  tableId?: string;
  format?: 'percent' | 'whole';
  explain: string;
  /** misspellings that were put right, [typed, meant] */
  fixes: [string, string][];
}

const norm = (s: string) => s.toLowerCase().replace(/["“”'’]/g, ' ').replace(/[^a-z0-9%$.\-/*+<>= ]+/g, ' ').replace(/\s+/g, ' ').trim();
const title = (s: string) => s.replace(/\s+/g, ' ').trim().replace(/(^|\s)\S/g, m => m.toUpperCase()).replace(/ (By|For|Of|And|Per|Vs|In|To|As|Or|Not) /g, m => m.toLowerCase());
const q = (s: string) => `"${s.replace(/"/g, '""')}"`;

interface Col { table: Table; column: string; type: string }

/** Rewrite every phrase that names a column or measure to its real name ("slaes" → "revenue", "qty" → "units"). */
function canonical(model: Model, text: string): string {
  // "how much did we sell", "what did we earn": the money column; "units sold": just units
  const money = moneyColumn(model);
  let t0 = norm(text);
  for (const c of numberColumns(model)) t0 = t0.replace(new RegExp(`\\b(${norm(c).replace(/[.*+?^${}()|[\]\\]/g, '\\$&')}) (?:sold|bought|ordered|shipped|purchased|delivered)\\b`, 'g'), '$1');
  if (money) t0 = t0.replace(/\bhow much (?:money )?(?:did|do|have|has|does|will)? ?(?:we|i|they|you|it|the company)? ?(?:sell|sold|selling|make|made|earn|earned|bring in|brought in|generate|generated|take in|took in)\b/g, 'total ' + norm(money.h))
    .replace(/\b(?:what|how much) (?:were|was|are|is) (?:the |our |my )?(?:sales|takings|turnover|income)\b/g, 'total ' + norm(money.h));
  const tokens = t0.split(' ').filter(Boolean);
  let phrases: ReturnType<typeof buildPhrases>;
  try { phrases = buildPhrases(model); } catch { return tokens.join(' '); }
  const hits = matchPhrases(tokens, phrases.filter(p => p.kind === 'column' || p.kind === 'measure'));
  const out: string[] = [];
  let i = 0;
  for (const h of hits) {
    while (i < h.start) out.push(tokens[i++]);
    const name = h.p.kind === 'measure' ? model.wb.measures.find(m => m.id === h.p.ref.measure)?.name : h.p.ref.column;
    out.push(name ? norm(name) : tokens.slice(h.start, h.end).join(' '));
    i = h.end;
  }
  while (i < tokens.length) out.push(tokens[i++]);
  return out.join(' ');
}

function numberColumns(model: Model): string[] {
  return model.wb.tables.flatMap(t => { const ds = model.dataset(t.id); return ds ? ds.headers.filter((_, i) => ds.types[i] === 'number') : []; });
}
function findNumber(model: Model, re: RegExp): { t: Table; h: string } | null {
  for (const t of model.wb.tables) { const ds = model.dataset(t.id); const h = ds?.headers.find((x, i) => re.test(x.toLowerCase()) && ds.types[i] === 'number'); if (h) return { t, h }; }
  return null;
}
/** The column that holds money taken (revenue, sales, amount). */
const moneyColumn = (model: Model) => findNumber(model, /revenue|sales|turnover|amount|income|value|total/);

/** Columns named in the text, longest first, with where they are. */
function columnsIn(model: Model, text: string): (Col & { at: number; len: number })[] {
  const t = ' ' + text + ' ';
  const out: (Col & { at: number; len: number })[] = [];
  for (const table of model.wb.tables) {
    const ds = model.dataset(table.id);
    if (!ds) continue;
    ds.headers.forEach((h, i) => {
      const n = norm(h);
      if (!n) return;
      for (const form of [n, n + 's', n.replace(/s$/, '')]) {
        const at = t.indexOf(' ' + form + ' ');
        if (at >= 0) { out.push({ table, column: h, type: ds.types[i], at, len: form.length }); break; }
      }
    });
  }
  // a column inside a longer column name ("price" in "unit price") is not a column of its own
  return out.filter(c => !out.some(o => o !== c && o.at <= c.at && o.at + o.len >= c.at + c.len && o.len > c.len)).sort((a, b) => a.at - b.at);
}

/** Text values of the data mentioned in the text ("east", "widget"), longest first. */
function valuesIn(model: Model, text: string): { table: Table; column: string; value: string; at: number }[] {
  const t = ' ' + text + ' ';
  const out: { table: Table; column: string; value: string; at: number }[] = [];
  for (const table of model.wb.tables) {
    const ds = model.dataset(table.id);
    if (!ds || ds.rowCount > 500000) continue;
    ds.headers.forEach((h, i) => {
      if (ds.types[i] !== 'text') return;
      const seen = new Set<string>();
      for (const v of (table.big && bigColumnTotals(table, h)?.values?.map(x => x.label)) || ds.cols[i]) {
        if (typeof v !== 'string' || v.trim().length < 2) continue;
        const n = norm(v);
        if (!n || seen.has(n)) continue;
        seen.add(n);
        if (seen.size > 3000) break;
        const at = t.indexOf(' ' + n + ' ');
        if (at >= 0) out.push({ table, column: h, value: v.trim(), at });
      }
    });
  }
  // a value inside a longer value ("east" in "north east") belongs to the longer one
  return out.filter(v => !out.some(o => o !== v && o.at <= v.at && o.at + norm(o.value).length >= v.at + norm(v.value).length && o.value.length > v.value.length));
}

/** A measure for a piece of the sentence: an existing measure, or one written from the words. */
function measureFor(model: Model, words: string): EnglishMeasure | null {
  const w = words.trim();
  if (!w) return null;
  const existing = model.wb.measures.find(m => norm(m.name) === w || norm(m.name) === w.replace(/^(the |total |sum of |sum )/, ''));
  if (existing) return { name: existing.name, formula: `[${existing.name}]`, explain: existing.name };
  // profit with no profit column: money taken minus cost
  if (/^(?:the |total |our |net |gross )*(?:profit|profits|earnings|margin amount)$/.test(w) && !findNumber(model, /profit/)) {
    const rev = moneyColumn(model), cost = findNumber(model, /cost|cogs|expense|spend/);
    if (rev && cost) return { name: 'Profit', formula: `SUM(${colRef(rev.t.name, rev.h)}) - SUM(${colRef(cost.t.name, cost.h)})`, explain: `${rev.h} minus ${cost.h}` };
  }
  return measureFromEnglish(model, w);
}

const YEAR = /\b(?:in|for|during|of|from)? ?(?:the )?(?:year )?((?:19|20)\d\d)\b/;
const MONTHS = ['january', 'february', 'march', 'april', 'may', 'june', 'july', 'august', 'september', 'october', 'november', 'december'];

/** Filters the sentence asks for, and the sentence with them taken out. */
function readFilters(model: Model, text: string, home: Table | undefined): { filters: string[]; names: string[]; rest: string } {
  const filters: string[] = [], names: string[] = [];
  let rest = ' ' + text + ' ';
  const date = home ? dateColumnFor(model, home) : undefined;
  const d = date && colRef(date.table.name, date.column);
  // time: "in 2025", "this year", "last 30 days", "last 3 months", "in march"
  if (d) {
    const y = YEAR.exec(rest);
    if (y) {
      const yr = +y[1];
      const m = new RegExp(`\\b(${MONTHS.join('|')}|${MONTHS.map(x => x.slice(0, 3)).join('|')})\\b`).exec(rest);
      if (m) {
        const mi = MONTHS.findIndex(x => x.startsWith(m[1].slice(0, 3)));
        filters.push(`DATESBETWEEN(${d}, DATE(${yr}, ${mi + 1}, 1), EOMONTH(DATE(${yr}, ${mi + 1}, 1), 0))`); names.push(`${title(MONTHS[mi])} ${yr}`);
        rest = rest.replace(m[0], ' ');
      } else { filters.push(`DATESBETWEEN(${d}, DATE(${yr}, 1, 1), DATE(${yr}, 12, 31))`); names.push(String(yr)); }
      rest = rest.replace(y[0], ' ');
    }
    const last = /\b(?:in |over |for |during )?(?:the )?(?:last|past|previous) (\d+)? ?(days?|weeks?|months?|quarters?|years?)\b/.exec(rest);
    if (last && !/\b(vs|versus|compared|than) (the )?(last|previous)\b/.test(rest) && !/\blast year\b/.test(last[0]) === !!last[1]) {
      const n = +(last[1] ?? 1), unit = last[2].replace(/s$/, '').toUpperCase();
      const [k, u] = unit === 'WEEK' ? [n * 7, 'DAY'] : [n, unit];
      filters.push(`DATESINPERIOD(${d}, MAX(${d}), -${k}, ${u})`); names.push(`Last ${n} ${last[2].replace(/s$/, '')}${n > 1 ? 's' : ''}`);
      rest = rest.replace(last[0], ' ');
    }
    const thisP = /\b(this|current) (year|month|quarter)\b/.exec(rest);
    if (thisP) {
      const u = thisP[2];
      const start = u === 'year' ? `DATE(YEAR(TODAY()), 1, 1)` : u === 'month' ? `DATE(YEAR(TODAY()), MONTH(TODAY()), 1)` : `DATE(YEAR(TODAY()), 3 * INT((MONTH(TODAY()) - 1) / 3) + 1, 1)`;
      filters.push(`DATESBETWEEN(${d}, ${start}, TODAY())`); names.push(`This ${u}`);
      rest = rest.replace(thisP[0], ' ');
    }
  }
  // text values: "east or west", "east and west", "not east", "excluding widget", "other than gadget"
  const vals = valuesIn(model, rest.trim());
  const byCol = new Map<string, { table: Table; column: string; keep: string[]; drop: string[] }>();
  for (const v of vals) {
    const before = rest.slice(Math.max(0, v.at - 20), v.at + 1);
    const neg = /\b(not|except|excluding|exclude|without|other than|apart from|but not|minus)\s+(the\s+)?$/.test(before);
    const key = v.table.id + '|' + v.column;
    const g = byCol.get(key) ?? byCol.set(key, { table: v.table, column: v.column, keep: [], drop: [] }).get(key)!;
    (neg ? g.drop : g.keep).push(v.value);
    rest = rest.replace(new RegExp(`(\\b(not|except|excluding|exclude|without|other than|apart from|but not)\\s+(the\\s+)?)?\\b${norm(v.value).replace(/[.*+?^${}()|[\]\\]/g, '\\$&')}\\b`), ' ');
  }
  for (const g of byCol.values()) {
    const c = colRef(g.table.name, g.column);
    if (g.keep.length === 1) { filters.push(`${c} = ${q(g.keep[0])}`); names.push(g.keep[0]); }
    else if (g.keep.length > 1) { filters.push(g.keep.map(v => `${c} = ${q(v)}`).join(' || ')); names.push(g.keep.join(' or ')); }
    if (g.drop.length) { filters.push(g.drop.map(v => `${c} <> ${q(v)}`).join(' && ')); names.push(`not ${g.drop.join(' or ')}`); }
  }
  // numbers: "units over 5", "price between 10 and 50", "revenue at least 100"
  const cols = columnsIn(model, rest.trim()).filter(c => c.type === 'number');
  for (const c of cols) {
    const n = norm(c.column).replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    const between = new RegExp(`\\b${n}s? (?:is |are |of )?between (-?[\\d.]+) and (-?[\\d.]+)`).exec(rest);
    const cmp = new RegExp(`\\b${n}s? (?:is |are |of )?(over|above|more than|greater than|bigger than|at least|min(?:imum)? of|under|below|less than|fewer than|smaller than|at most|max(?:imum)? of|equal to|equals|exactly|=|>=|<=|>|<) (-?[\\d.]+)`).exec(rest);
    const ref = colRef(c.table.name, c.column);
    if (between) { filters.push(`${ref} >= ${between[1]} && ${ref} <= ${between[2]}`); names.push(`${c.column} ${between[1]} to ${between[2]}`); rest = rest.replace(between[0], ' '); }
    else if (cmp) {
      const w = cmp[1];
      const op = /^(over|above|more|greater|bigger|>)$|over|above|more|greater|bigger/.test(w) && w !== '>=' ? '>' : /at least|min|>=/.test(w) ? '>=' : /under|below|less|fewer|smaller|^<$/.test(w) ? '<' : /at most|max|<=/.test(w) ? '<=' : '=';
      filters.push(`${ref} ${op} ${cmp[2]}`); names.push(`${c.column} ${op} ${cmp[2]}`); rest = rest.replace(cmp[0], ' ');
    }
  }
  // blanks: "where region is blank", "with no region"
  for (const c of columnsIn(model, rest.trim())) {
    const n = norm(c.column).replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    const blank = new RegExp(`\\b(?:${n} (?:is |are )?(?:blank|empty|missing)|(?:no|without|missing) ${n})\\b`).exec(rest);
    const notBlank = new RegExp(`\\b(?:${n} (?:is |are )?(?:not blank|not empty|filled)|with (?:a |an )?${n})\\b`).exec(rest);
    if (blank) { filters.push(`ISBLANK(${colRef(c.table.name, c.column)})`); names.push(`no ${c.column}`); rest = rest.replace(blank[0], ' '); }
    else if (notBlank && /not blank|not empty|filled/.test(notBlank[0])) { filters.push(`NOT(ISBLANK(${colRef(c.table.name, c.column)}))`); names.push(`with ${c.column}`); rest = rest.replace(notBlank[0], ' '); }
  }
  rest = rest.replace(/\b(for|in|where|with|of|and|or|only|the)\s*$/g, ' ').replace(/\s+/g, ' ').trim();
  return { filters, names, rest };
}

/** Two values put together: "x divided by y", "x minus y", "ratio of x to y", "x as a % of y", "margin". */
function combine(model: Model, text: string): EnglishMeasure | null {
  const ops: [RegExp, (a: string, b: string) => string, string, EnglishMeasure['format']?][] = [
    [/^(?:the )?ratio (?:of|between) (.+?) (?:to|and|vs|versus) (.+)$/, (a, b) => `DIVIDE(${a}, ${b})`, '{a} to {b} Ratio'],
    [/^(.+?) (?:as a |as )?(?:%|percent|percentage|share) of (.+)$/, (a, b) => `DIVIDE(${a}, ${b})`, '{a} as % of {b}', 'percent'],
    [/^(?:the )?(?:percent(?:age)? |% )?(?:change|difference|growth) (?:from|between) (.+?) (?:to|and) (.+)$/, (a, b) => `DIVIDE(${b} - ${a}, ${a})`, 'Change from {a} to {b}', 'percent'],
    [/^(?:the )?difference between (.+?) and (.+)$/, (a, b) => `${a} - ${b}`, '{a} minus {b}'],
    [/^(.+?) (?:divided by|over|\/|per) (.+)$/, (a, b) => `DIVIDE(${a}, ${b})`, '{a} per {b}'],
    [/^(.+?) (?:minus|less|-|take away|subtract) (.+)$/, (a, b) => `${a} - ${b}`, '{a} minus {b}'],
    [/^(.+?) (?:plus|\+|added to|and also) (.+)$/, (a, b) => `${a} + ${b}`, '{a} plus {b}'],
    [/^(.+?) (?:times|multiplied by|\*|x) (.+)$/, (a, b) => `${a} * ${b}`, '{a} times {b}'],
  ];
  for (const [re, make, label, format] of ops) {
    const m = re.exec(text);
    if (!m) continue;
    // "per region" is a breakdown, not a division: the right side must be a value
    const a = measureFor(model, m[1]), b = measureFor(model, m[2]);
    if (!a || !b) continue;
    const wrap = (x: string) => (/^[A-Z.]+\(|^\[[^\]]+\]$/.test(x) && !/^VAR /.test(x) ? x : `(${x})`);
    return { name: label.replace('{a}', a.name).replace('{b}', b.name), formula: make(wrap(a.formula), wrap(b.formula)), format, explain: label.replace('{a}', a.explain).replace('{b}', b.explain) };
  }
  // "profit margin", "margin %": profit (or revenue minus cost) over revenue
  if (/\bmargins?\b/.test(text)) {
    const rev = moneyColumn(model), profit = findNumber(model, /profit|margin|gain/), cost = findNumber(model, /cost|cogs|expense|spend/);
    if (rev && (profit || cost)) {
      const r = `SUM(${colRef(rev.t.name, rev.h)})`;
      const p = profit ? `SUM(${colRef(profit.t.name, profit.h)})` : `${r} - SUM(${colRef(cost!.t.name, cost!.h)})`;
      return { name: 'Margin %', formula: `DIVIDE(${p}, ${r})`, format: 'percent', explain: `${profit ? profit.h : `${rev.h} minus ${cost!.h}`} as a share of ${rev.h}` };
    }
  }
  // "weighted average price by units"
  const wa = /\bweighted (?:average|avg|mean) (?:of )?(.+?) (?:by|weighted by|using) (.+)$/.exec(text);
  if (wa) {
    const [x] = columnsIn(model, wa[1]).filter(c => c.type === 'number'), [w] = columnsIn(model, wa[2]).filter(c => c.type === 'number');
    if (x && w && x.table.id === w.table.id) return { name: `Weighted Average ${x.column} by ${w.column}`, formula: `DIVIDE(SUMX(${tableRef(x.table.name)}, ${colRef(x.table.name, x.column)} * ${colRef(w.table.name, w.column)}), SUM(${colRef(w.table.name, w.column)}))`, explain: `average ${x.column} weighted by ${w.column}` };
  }
  return null;
}

/** A calculated column: "new column price times units", "revenue minus cost for each row", "category of units over 10 as big else small". */
function calcColumn(model: Model, text: string): DaxDraft | null {
  const body = text.replace(/^(?:add |make |create |new |a |an )*(?:calculated |calc )?column (?:called \w+ )?(?:for |that is |with |showing |of |as |=)?/, '').replace(/\b(?:for|on|in) (?:each|every) (?:row|line|record)\b|\bper row\b|\brow by row\b/, '').trim();
  const cols = columnsIn(model, body);
  if (!cols.length) return null;
  const home = cols[0].table;
  const ref = (c: Col) => colRef(c.table.name, c.column);
  const at = (c: Col) => `[@[${c.column}]]`;
  // if / else: "big if units over 10 else small", "if units > 10 then big otherwise small"
  const iff = /\bif (.+?) (over|above|more than|greater than|under|below|less than|at least|at most|equals?|is|=|>|<|>=|<=) (\S+)(?: then)?,? (?:show |say |call it |put )?(\S+(?: \S+)?)?,? (?:else|otherwise) (\S+(?: \S+)?)$/.exec(body);
  if (iff) {
    const [c] = columnsIn(model, iff[1]);
    if (c) {
      const op = /over|above|more|greater|^>$/.test(iff[2]) ? '>' : /under|below|less|^<$/.test(iff[2]) ? '<' : /at least|>=/.test(iff[2]) ? '>=' : /at most|<=/.test(iff[2]) ? '<=' : '=';
      const lit = (s: string) => (/^-?\d+(\.\d+)?$/.test(s) ? s : q(title(s)));
      const yes = lit(iff[4] ?? 'Yes'), no = lit(iff[5]);
      return { kind: 'column', name: `${c.column} Group`, dax: `IF(${ref(c)} ${op} ${lit(iff[3])}, ${yes}, ${no})`, formula: `=IF(${at(c)}${op}${lit(iff[3])},${yes},${no})`, tableId: c.table.id, explain: `${yes} when ${c.column} ${op} ${iff[3]}, otherwise ${no}`, fixes: [] };
    }
  }
  const OPS: [RegExp, string, string][] = [[/ (?:times|multiplied by|\*|x) /, '*', 'times'], [/ (?:divided by|over|\/|per) /, '/', 'per'], [/ (?:minus|less|-|take away) /, '-', 'minus'], [/ (?:plus|\+|and|added to) /, '+', 'plus']];
  for (const [re, op, word] of OPS) {
    const parts = body.split(re);
    if (parts.length !== 2) continue;
    const [a] = columnsIn(model, parts[0]).filter(c => c.type === 'number'), [b] = columnsIn(model, parts[1]).filter(c => c.type === 'number');
    const num = /^-?\d+(\.\d+)?%?$/.exec(parts[1].trim());
    if (!a || (!b && !num)) continue;
    const right = b ? ref(b) : num![0].endsWith('%') ? String(parseFloat(num![0]) / 100) : num![0];
    const rightAt = b ? at(b) : right;
    const dax = op === '/' ? `DIVIDE(${ref(a)}, ${right})` : `${ref(a)} ${op} ${right}`;
    const formula = op === '/' ? `=IFERROR(${at(a)}/${rightAt},"")` : `=${at(a)}${op}${rightAt}`;
    return { kind: 'column', name: title(`${a.column} ${word} ${b ? b.column : num![0]}`), dax, formula, tableId: a.table.id, explain: `${a.column} ${word} ${b ? b.column : num![0]} on every row`, fixes: [] };
  }
  // text pieces: "year of date", "month name of order date", "first 3 letters of product", "upper case region"
  const c = cols[0];
  const fns: [RegExp, string, string, string][] = [
    [/\byear\b/, `YEAR(${ref(c)})`, `=YEAR(${at(c)})`, 'Year'], [/\bmonth name\b/, `FORMAT(${ref(c)}, "mmmm")`, `=TEXT(${at(c)},"mmmm")`, 'Month Name'],
    [/\bmonth\b/, `MONTH(${ref(c)})`, `=MONTH(${at(c)})`, 'Month'], [/\bquarter\b/, `"Q" & QUARTER(${ref(c)})`, `="Q"&ROUNDUP(MONTH(${at(c)})/3,0)`, 'Quarter'],
    [/\b(weekday|day name|day of week)\b/, `FORMAT(${ref(c)}, "dddd")`, `=TEXT(${at(c)},"dddd")`, 'Weekday'],
    [/\b(upper ?case|capitals?)\b/, `UPPER(${ref(c)})`, `=UPPER(${at(c)})`, 'Upper'], [/\blower ?case\b/, `LOWER(${ref(c)})`, `=LOWER(${at(c)})`, 'Lower'],
    [/\b(length|number of characters)\b/, `LEN(${ref(c)})`, `=LEN(${at(c)})`, 'Length'], [/\btrim(med)?\b/, `TRIM(${ref(c)})`, `=TRIM(${at(c)})`, 'Trimmed'],
    [/\bround(ed)?\b/, `ROUND(${ref(c)}, 0)`, `=ROUND(${at(c)},0)`, 'Rounded'],
  ];
  const first = /\bfirst (\d+) (?:letters|characters|chars)\b/.exec(body);
  if (first) return { kind: 'column', name: `${c.column} First ${first[1]}`, dax: `LEFT(${ref(c)}, ${first[1]})`, formula: `=LEFT(${at(c)},${first[1]})`, tableId: home.id, explain: `the first ${first[1]} characters of ${c.column}`, fixes: [] };
  for (const [re, dax, formula, word] of fns) if (re.test(body)) return { kind: 'column', name: `${c.column} ${word}`, dax, formula, tableId: home.id, explain: `${word.toLowerCase()} of ${c.column} on every row`, fixes: [] };
  return null;
}

/** "pivot of revenue by region and product", "units by month", "table of sales per city sorted by sales". */
function pivotQuery(model: Model, text: string, fixes: [string, string][]): DaxDraft | null {
  // "top 5 customers by revenue", "bottom 3 products by units": the things are the rows, the value ranks them
  const ranked = /^(?:the )?(top|best|biggest|highest|bottom|worst|lowest|smallest) (\d+) (.+?) (?:by|on|for|in terms of) (.+)$/.exec(text);
  if (ranked && columnsIn(model, ranked[3]).some(c => c.type !== 'number')) {
    const p = pivotQuery(model, `${ranked[4]} by ${ranked[3]}`, fixes);
    if (p) {
      const low = /bottom|worst|lowest|smallest/.test(ranked[1]);
      const val = /ORDER BY (\[[^\]]+\]|\S+)/.exec(p.dax);
      const first = /"([^"]+)", /.exec(p.dax)?.[1];
      const body = p.dax.replace(/^EVALUATE\n/, '').replace(/\nORDER BY .*$/, '');
      const key = first ? `[${first}]` : val?.[1] ?? '';
      return { ...p, name: title(`${ranked[1]} ${ranked[2]} ${ranked[3]} by ${ranked[4]}`), dax: `EVALUATE\nTOPN(${ranked[2]}, ${body}, ${key}, ${low ? 'ASC' : 'DESC'})\nORDER BY ${key}${low ? '' : ' DESC'}`, explain: `the ${low ? 'lowest' : 'highest'} ${ranked[2]} ${ranked[3]} by ${ranked[4]}` };
    }
  }
  const m = /^(?:a |an |the )?(?:pivot(?: table)?|summary|summarise|summarize|breakdown|table|matrix|report|show(?: me)?|list|give(?: me)?|get)?(?: of| for| with)? ?(.+?) (?:by|per|for each|for every|across|split by|broken down by|grouped by|group by) (.+)$/.exec(text);
  if (!m) return null;
  let groupsText = m[2], order = '';
  const sort = /\b(?:sorted|sort|ordered|order|ranked|rank) (?:by )?(.+?)( desc| descending| highest first| largest first| asc| ascending| lowest first)?$/.exec(groupsText);
  if (sort) groupsText = groupsText.slice(0, sort.index).trim();
  const topN = /^(?:top|first|best|biggest) (\d+) /.exec(m[1] + ' ') ?? /\b(?:top|first) (\d+)\b/.exec(groupsText);
  const groups: Col[] = [];
  const dateWords: [RegExp, string][] = [[/\byears?\b|\byearly\b|\bannual(ly)?\b/, 'Year'], [/\bquarters?\b|\bquarterly\b/, 'Quarter'], [/\bmonths?\b|\bmonthly\b/, 'Month'], [/\bweeks?\b|\bweekly\b/, 'Week'], [/\bdays?\b|\bdaily\b|\bdates?\b/, 'Date']];
  for (const c of columnsIn(model, groupsText)) if (c.type !== 'number' || groups.length === 0) groups.push(c);
  const values = m[1].replace(/^(?:top|first|best|biggest) \d+ /, '').split(/,| and | & /).map(s => s.trim()).filter(Boolean);
  const ms = values.map(v => measureFor(model, v)).filter((x): x is EnglishMeasure => !!x);
  if (!ms.length) return null;
  // a date level ("by month") with no date column named: the measure's own date column, by that level
  let level: { lvl: string; table: Table; ref: string; expr: string } | null = null;
  if (!groups.some(g => g.type === 'date')) {
    const lvl = dateWords.find(([re]) => re.test(groupsText))?.[1];
    const home = model.wb.tables.find(t => ms.some(x => x.formula.includes(tableRef(t.name) + '['))) ?? model.wb.tables[0];
    const d = lvl && home ? dateColumnFor(model, home) : undefined;
    if (lvl && d) {
      const dr = colRef(d.table.name, d.column);
      if (lvl === 'Date') groups.push({ table: d.table, column: d.column, type: 'date' });
      else level = { lvl, table: d.table, ref: dr, expr: lvl === 'Year' ? `YEAR(${dr})` : lvl === 'Quarter' ? `YEAR(${dr}) & " Q" & QUARTER(${dr})` : lvl === 'Month' ? `FORMAT(${dr}, "yyyy-mm")` : `YEAR(${dr}) & " W" & FORMAT(WEEKNUM(${dr}), "00")` };
    }
  }
  if (!groups.length && !level) return null;
  let body: string;
  if (level) {
    // each period is a row; the measure is worked out for the period (and the other groups, by context transition)
    const periods = `DISTINCT(SELECTCOLUMNS(${tableRef(level.table.name)}, "${level.lvl}", ${level.expr}))`;
    const rowsOf = groups.length ? `CROSSJOIN(${groups.map(g => `VALUES(${colRef(g.table.name, g.column)})`).join(', ')}, ${periods})` : periods;
    const cols = ms.map(x => `${q(x.name)}, VAR p = [${level!.lvl}] RETURN CALCULATE(${x.formula.replace(/\n/g, ' ')}, FILTER(ALL(${level!.ref}), ${level!.expr} = p))`);
    body = `ADDCOLUMNS(\n  ${rowsOf},\n  ${cols.join(',\n  ')}\n)`;
    if (groups.length) body = `FILTER(\n  ${body.replace(/\n/g, '\n  ')},\n  [${ms[0].name}] <> 0\n)`;
  } else body = `SUMMARIZECOLUMNS(\n  ${groups.map(g => colRef(g.table.name, g.column)).join(',\n  ')},\n  ${ms.map(x => `${q(x.name)}, ${x.formula.replace(/\n/g, ' ')}`).join(',\n  ')}\n)`;
  if (topN) body = `TOPN(${topN[1]}, ${body}, [${ms[0].name}], DESC)`;
  const sortBy = sort ? (ms.find(x => norm(x.name).includes(norm(sort[1])) || norm(sort[1]).includes(norm(x.name))) ?? null) : topN ? ms[0] : null;
  const sortCol = sortBy ? `[${sortBy.name}]` : level ? `[${level.lvl}]` : colRef(groups[0].table.name, groups[0].column);
  const desc = !!sortBy && !/asc|lowest first/.test(sort?.[2] ?? '');
  order = `\nORDER BY ${sortCol}${desc ? ' DESC' : ''}`;
  if (level) groups.push({ table: level.table, column: level.lvl, type: 'date-level:' + level.lvl });
  const by = groups.map(g => (g.type.startsWith('date-level:') ? g.type.split(':')[1] : g.column)).join(' and ');
  return { kind: 'query', name: title(`${ms.map(x => x.name).join(' and ')} by ${by}`), dax: `EVALUATE\n${body}${order}`, explain: `${ms.map(x => x.explain).join(' and ')} for each ${by}`, fixes };
}

/** Read one sentence and write the DAX for it. */
/** SUM or AVERAGE of an identifier column (SKU, UPC/EAN, tariff code) rewritten as DISTINCTCOUNT. */
export function identifierSafe(model: Model, dax: string): { dax: string; changed: string[] } {
  const changed: string[] = [];
  const out = dax.replace(/\b(SUM|AVERAGE|MEDIAN)\(\s*('(?:[^']|'')+'|[A-Za-z_][\w.]*)\[([^\]]+)\]\s*\)/g, (m, _fn: string, t: string, c: string) => {
    const tname = t.startsWith("'") ? t.slice(1, -1).replace(/''/g, "'") : t;
    const table = model.wb.tables.find(x => x.name === tname);
    const ds = table ? model.dataset(table.id) : undefined;
    const k = ds ? ds.headers.findIndex(h => h.trim().toLowerCase() === c.trim().toLowerCase()) : -1;
    if (!ds || k < 0 || ds.types[k] !== 'number' || !isIdentifierColumn(ds.headers[k], ds.cols[k])) return m;
    if (!changed.includes(ds.headers[k])) changed.push(ds.headers[k]);
    return `DISTINCTCOUNT(${t}[${c}])`;
  });
  return { dax: out, changed };
}

export function daxFromEnglish(model: Model, sentence: string): DaxDraft | null {
  const raw = sentence.trim().replace(/[?!]+$/, '').replace(/\.$/, '');
  if (!raw) return null;
  const tidied = readQuestion(raw, model);
  const fixes = tidied.fixes;
  // what kind of thing is asked for, and the words that say it
  let text = canonical(model, tidied.text);
  text = text.replace(/^(?:please |pls |kindly |can you |could you |i want |i need |i would like |write |make |create |give me |build |generate |show me |get me |a |an |the |dax |code |formula |for )+/g, '').trim();
  const asColumn = /\b(calculated column|calc column|new column|add (?:a )?column|column (?:for|that|with|called)|for each row|for every row|per row|row by row|on each row)\b/.test(text);
  const asQuery = /^(?:dax )?(?:query|pivot|pivot table|summary|summarise|summarize|breakdown|table of|matrix|report)\b/.test(text) || /\b(?:as a |in a )(?:table|pivot|pivot table|matrix)\b/.test(text) || /\b(?:by|per|for each|across|grouped by|broken down by) .+ (?:and|,) /.test(text);
  text = text.replace(/^(?:a |an |the )?(?:dax )?(?:measure|calculation|calc|kpi|metric)(?: (?:for|of|that shows|showing|to show|which shows|called))? /, '').replace(/ (?:as a |in a )(?:table|pivot table|pivot|matrix)$/, '').trim();

  if (asColumn) { const c = calcColumn(model, text); if (c) return { ...c, fixes }; }
  // "revenue by region", "units for each month": a breakdown, unless it is a measure that uses the category itself
  const breakdown = /\b(by|per|for each|for every|across|broken down by|grouped by|split by)\b/.test(text.replace(/\b(divided|multiplied|weighted|increased|decreased) by\b/g, '')) && !/\b(rank|ranking|running|cumulative|ytd|year to date|weighted)\b/.test(text) && !(/\bper\b/.test(text) && /\b(average|avg|mean|typical|highest|lowest|max|min)\b/.test(text));
  if (asQuery || breakdown) { const p = pivotQuery(model, text.replace(/^(?:dax )?query (?:for |of )?/, ''), fixes); if (p) return p; }

  // a measure: filters first, then what is worked out from what is left
  const firstCol = columnsIn(model, text)[0];
  const home = firstCol?.table ?? model.wb.tables[0];
  const { filters, names, rest } = readFilters(model, text, home);
  const made = combine(model, rest) ?? measureFromEnglish(model, rest) ?? measureFromEnglish(model, text) ?? measureFromEnglish(model, tidied.text) ?? measureFromEnglish(model, raw)
    ?? (filters.length ? measureFor(model, rest) : null);
  if (!made) {
    // nothing to work out yet "by" something: a breakdown after all
    const p = pivotQuery(model, text, fixes);
    return p;
  }
  // filters measureFromEnglish already wrote in are not added twice
  const own = filters.filter(f => !made.formula.includes(f));
  const ownNames = names.filter((_, i) => !made.formula.includes(filters[i]));
  let dax = made.formula;
  // "sum of SKU", "average UPC": codes are counted, never added up or averaged
  const safe = identifierSafe(model, dax);
  if (safe.changed.length) {
    dax = safe.dax;
    made.name = made.name.replace(/^(?:Total|Sum of|Average|Avg)\s+/i, 'Distinct ');
    made.explain = `${safe.changed.join(' and ')} ${safe.changed.length > 1 ? 'are identifiers' : 'is an identifier'} (a code, not an amount), so the different values are counted instead of added up`;
  }
  if (own.length) dax = /^VAR /.test(dax) || dax.includes('\n') ? `CALCULATE(\n  ${dax.replace(/\n/g, '\n  ')},\n  ${own.join(',\n  ')}\n)` : `CALCULATE(${dax}, ${own.join(', ')})`;
  // "number of orders": a count of rows is named for the things counted
  const thing = /\b(orders|transactions|records|sales|deals|invoices|bookings|purchases|tickets|rows|entries|lines)\b/.exec(text)?.[1];
  if (/ Rows$/.test(made.name) && thing) made.name = `Number of ${title(thing)}`;
  const name = title(made.name + (ownNames.length ? ` for ${ownNames.join(' and ')}` : ''));
  const homeId = model.wb.tables.find(t => dax.includes(tableRef(t.name) + '['))?.id;
  return { kind: 'measure', name, dax, tableId: homeId, format: made.format, explain: made.explain + (ownNames.length ? ` for ${ownNames.join(' and ')}` : ''), fixes };
}
