// English-to-Excel formula converter. Reads an instruction such as "total sales where region is North"
// against the columns of a table and writes the formula, with the cell ranges filled in.

import { cellText, letters, numberOf, type DataSet } from './tableData';

export interface FormulaAnswer {
  formula: string;
  /** one line saying what the formula does, in words */
  explains: string;
  /** what it gives: one number for the table, or a value for each row (fill down) */
  scope: 'total' | 'row';
  /** the other ways the same words could be read */
  alternatives: { formula: string; explains: string }[];
  /** columns that were found in the words */
  columns: string[];
}

export interface FormulaContext {
  data: DataSet;
  /** sheet row of the first data row (2 when the headings are in row 1) */
  firstRow?: number;
  /** sheet column of the table's first column (0 = A) */
  firstCol?: number;
  sheet?: string;
}

const sing = (w: string) => w.toLowerCase().replace(/ies$/, 'y').replace(/(?:es|s)$/, '');
const norm = (s: string) => s.toLowerCase().replace(/[^a-z0-9 ]+/g, ' ').replace(/\s+/g, ' ').trim();

/** Columns named in `text`, in the order mentioned, longest names first so "Sales Amount" beats "Sales". */
export function columnsMentioned(text: string, headers: string[]): { index: number; at: number; end: number }[] {
  const t = ' ' + norm(text) + ' ';
  const found: { index: number; at: number; end: number }[] = [];
  const taken: [number, number][] = [];
  const order = headers.map((h, i) => ({ h: norm(h), i })).filter(x => x.h).sort((a, b) => b.h.length - a.h.length);
  for (const { h, i } of order) {
    const forms = new Set([h, sing(h), h + 's', h.split(' ').map(sing).join(' ')]);
    for (const f of forms) {
      let from = 0;
      for (;;) {
        const at = t.indexOf(` ${f}`, from);
        if (at < 0) break;
        const after = t[at + f.length + 1];
        const endOk = after === ' ' || after === undefined;
        const end = at + f.length + 2;
        if (endOk && !taken.some(([x, y]) => at < y && end > x)) { found.push({ index: i, at, end }); taken.push([at, end]); break; }
        from = at + 1;
      }
      if (found.some(x => x.index === i)) break;
    }
    // "column C" / "col c"
  }
  const re = /\bcol(?:umn)?\s+([a-z]{1,2})\b/gi;
  let m: RegExpExecArray | null;
  while ((m = re.exec(text))) {
    let n = 0; for (const ch of m[1].toUpperCase()) n = n * 26 + ch.charCodeAt(0) - 64;
    if (n - 1 < headers.length && !found.some(x => x.index === n - 1)) found.push({ index: n - 1, at: m.index, end: m.index + m[0].length });
  }
  return found.sort((a, b) => a.at - b.at);
}

type Op = '=' | '<>' | '>' | '<' | '>=' | '<=' | 'contains' | 'starts' | 'ends';
const OPS: { re: RegExp; op: Op }[] = [
  { re: /\b(?:is|are|was|equals?|equal to|=|==|of|is exactly)\b/, op: '=' },
  { re: /\b(?:is not|isn't|are not|not equal to|other than|except|<>|!=)\b/, op: '<>' },
  { re: /\b(?:greater than or equal to|at least|>=|not less than|minimum of)\b/, op: '>=' },
  { re: /\b(?:less than or equal to|at most|<=|not more than|up to)\b/, op: '<=' },
  { re: /\b(?:greater than|more than|over|above|exceeds?|larger than|bigger than|higher than|>)\b/, op: '>' },
  { re: /\b(?:less than|under|below|smaller than|lower than|fewer than|<)\b/, op: '<' },
  { re: /\b(?:contains?|containing|includes?|including|has)\b/, op: 'contains' },
  { re: /\b(?:starts? with|beginning with|begins? with)\b/, op: 'starts' },
  { re: /\b(?:ends? with|ending with)\b/, op: 'ends' },
];

interface Cond { col: number; op: Op; value: string; numeric: boolean }

const q = (s: string) => `"${s.replace(/"/g, '""')}"`;
function criterion(c: Cond): string {
  switch (c.op) {
    case '=': return c.numeric ? c.value : q(c.value);
    case 'contains': return q(`*${c.value}*`);
    case 'starts': return q(`${c.value}*`);
    case 'ends': return q(`*${c.value}`);
    default: return q(`${c.op}${c.value}`);
  }
}

/** Conditions after "where / for / if / when / with / in": "region is North and units > 5". */
function conditionsIn(clause: string, data: DataSet): Cond[] {
  const out: Cond[] = [];
  const parts = clause.split(/\s*(?:,|\band\b|&)\s*/i).map(p => p.trim()).filter(Boolean);
  for (const part of parts) {
    const cols = columnsMentioned(part, data.headers);
    const quoted = /["“'‘]([^"”'’]+)["”'’]/.exec(part);
    let col = cols[0];
    if (!col) continue;
    const rest = part.slice(Math.min(part.length, norm(part).indexOf(norm(data.headers[col.index])) + data.headers[col.index].length)).trim() || part;
    let op: Op = '=';
    let opAt = -1, opLen = 0;
    const sym = /^\s*(>=|<=|<>|!=|==|=|>|<)\s*/.exec(rest);
    if (sym) { op = sym[1] === '==' ? '=' : sym[1] === '!=' ? '<>' : (sym[1] as Op); opAt = 0; opLen = sym[0].length; }
    else for (const o of [...OPS].reverse()) {
      // the more specific operators are tried first (they come later in the list)
      const m = o.re.exec(rest.toLowerCase());
      if (m && (opAt < 0 || m[0].length > opLen)) { op = o.op; opAt = m.index; opLen = m[0].length; }
    }
    let value = quoted ? quoted[1] : opAt >= 0 ? (sym ? rest.slice(opLen) : rest.slice(opAt + opLen)).trim() : rest.replace(new RegExp(norm(data.headers[col.index]), 'i'), '').trim();
    value = value.replace(/^(?:the|a|an|to)\s+/i, '').replace(/[.?!]+$/, '').replace(/^["“'‘]|["”'’]$/g, '').trim();
    if (!value && cols[1]) value = data.headers[cols[1].index];
    if (!value) continue;
    const numeric = numberOf(value) !== null && (op !== '=' || data.rows.some(r => numberOf(r[col.index]) !== null && cellText(r[col.index]).replace(/,/g, '') === value.replace(/,/g, '')));
    out.push({ col: col.index, op, value: numeric ? String(numberOf(value)) : value, numeric });
  }
  return out;
}

export function numericColumns(data: DataSet): number[] {
  return data.headers.map((_, c) => c).filter(c => {
    const vals = data.rows.map(r => r[c]).filter(v => cellText(v) !== '');
    return vals.length > 0 && vals.filter(v => numberOf(v) !== null).length >= vals.length * 0.8;
  });
}

/** Turn a plain-English instruction into a formula for `ctx.data`. Returns null when it can't tell. */
export function englishToFormula(text: string, ctx: FormulaContext): FormulaAnswer | null {
  const { data } = ctx;
  const first = ctx.firstRow ?? 2;
  const last = first + Math.max(data.rows.length, 1) - 1;
  const off = ctx.firstCol ?? 0;
  const rng = (c: number) => `$${letters(c + off)}$${first}:$${letters(c + off)}$${last}`;
  const cellOf = (c: number) => `${letters(c + off)}${first}`;
  const t = text.trim().replace(/^=+/, '').replace(/[?.!]+$/, '');
  const low = t.toLowerCase();
  const mentioned = columnsMentioned(t, data.headers);
  const nums = numericColumns(data);
  const colName = (c: number) => data.headers[c];
  const alt: FormulaAnswer['alternatives'] = [];
  const done = (formula: string, explains: string, scope: 'total' | 'row', cols: number[] = []): FormulaAnswer => ({ formula, explains, scope, alternatives: alt, columns: cols.map(colName) });

  // split "<what> where <conditions>"
  const split = /^(.*?)\s+(?:where|for which|for|if|when|with|whose|having|in which|only if|only for|only when)\s+(.*)$/i.exec(t);
  const head = split ? split[1] : t;
  const conds = split ? conditionsIn(split[2], data) : [];
  const target = columnsMentioned(head, data.headers).map(m => m.index).filter(c => !conds.some(k => k.col === c && !nums.includes(c)));
  const valueCol = target.find(c => nums.includes(c)) ?? (conds.length ? undefined : mentioned.map(m => m.index).find(c => nums.includes(c)));
  const condText = (cs: Cond[]) => cs.map(c => `${colName(c.col)} ${{ '=': 'is', '<>': 'is not', '>': '>', '<': '<', '>=': '≥', '<=': '≤', contains: 'contains', starts: 'starts with', ends: 'ends with' }[c.op]} ${c.value}`).join(' and ');
  const pairs = (cs: Cond[]) => cs.map(c => `${rng(c.col)}, ${criterion(c)}`).join(', ');

  const has = (re: RegExp) => re.test(low);

  // --- per-row questions -------------------------------------------------
  let m: RegExpExecArray | null;
  if (has(/\brunning (?:total|sum)|cumulative (?:total|sum)|total so far/) && valueCol !== undefined) {
    const L = letters(valueCol + off);
    return done(`=SUM($${L}$${first}:${L}${first})`, `Running total of ${colName(valueCol)}, going down the rows. Fill down.`, 'row', [valueCol]);
  }
  if (has(/\brank\b/) && valueCol !== undefined) {
    alt.push({ formula: `=RANK(${cellOf(valueCol)}, ${rng(valueCol)}, 1)`, explains: 'Rank with the smallest as 1' });
    return done(`=RANK(${cellOf(valueCol)}, ${rng(valueCol)}, 0)`, `Rank of ${colName(valueCol)} among all rows, biggest as 1. Fill down.`, 'row', [valueCol]);
  }
  if ((m = /(?:percent(?:age)?|share|%)\s*(?:of|contribution)?\s*(?:of\s+)?(?:the\s+)?(?:total|all|sum)/i.exec(low) || /(?:as a? )?(?:percent(?:age)?|%) of total/i.exec(low)) && valueCol !== undefined) {
    return done(`=${cellOf(valueCol)}/SUM(${rng(valueCol)})`, `Each ${colName(valueCol)} as a share of the total. Format as %. Fill down.`, 'row', [valueCol]);
  }
  if (has(/(?:percent(?:age)?|%)\s*(?:change|growth|increase|decrease|difference)|growth (?:rate|from)|\bchange from\b/) && nums.length) {
    const cs = (mentioned.length >= 2 ? mentioned.map(x => x.index) : nums).filter(c => nums.includes(c));
    if (cs.length >= 2) return done(`=(${cellOf(cs[1])}-${cellOf(cs[0])})/${cellOf(cs[0])}`, `Percentage change from ${colName(cs[0])} to ${colName(cs[1])}. Format as %. Fill down.`, 'row', cs.slice(0, 2));
  }
  // "days between date and today", "days since order date"
  if (has(/\b(?:days?|number of days)\b.*\b(?:between|from|since|until|till|to)\b|\bhow many days\b|\bdays (?:since|ago|old)\b/) && mentioned.length === 1 && has(/\b(?:today|now|since|ago|old)\b/)) {
    const c = mentioned[0].index;
    const untilNow = !has(/\b(?:until|till|to go|left|remaining)\b/);
    return done(untilNow ? `=TODAY()-${cellOf(c)}` : `=${cellOf(c)}-TODAY()`, `Days ${untilNow ? `from ${colName(c)} to today` : `from today to ${colName(c)}`}. Format as a number. Fill down.`, 'row', [c]);
  }
  if (has(/\b(?:days?|number of days)\b.*\b(?:between|from)\b|\bdifference in days\b|\bhow many days\b/) && mentioned.length >= 2) {
    const [a, b] = mentioned.map(x => x.index);
    return done(`=${cellOf(b)}-${cellOf(a)}`, `Days from ${colName(a)} to ${colName(b)}. Format as a number. Fill down.`, 'row', [a, b]);
  }
  if (has(/\bage\b.*\b(?:birth|dob)|\bfrom (?:the )?(?:birth|dob)/) && mentioned.length) {
    return done(`=DATEDIF(${cellOf(mentioned[0].index)}, TODAY(), "Y")`, `Age in whole years from ${colName(mentioned[0].index)}. Fill down.`, 'row', [mentioned[0].index]);
  }
  if ((m = /\b(year|month|day|weekday|quarter)\b.*\b(?:of|from)\b/.exec(low)) && mentioned.length) {
    const c = mentioned[0].index; const k = m[1];
    const f = k === 'year' ? `=YEAR(${cellOf(c)})` : k === 'month' ? `=MONTH(${cellOf(c)})` : k === 'day' ? `=DAY(${cellOf(c)})` : k === 'weekday' ? `=TEXT(${cellOf(c)}, "dddd")` : `="Q"&ROUNDUP(MONTH(${cellOf(c)})/3, 0)`;
    return done(f, `The ${k} of ${colName(c)}. Fill down.`, 'row', [c]);
  }
  if (has(/\b(?:combine|join|concatenate|merge|put together)\b/) && mentioned.length >= 2) {
    const cs = mentioned.map(x => x.index);
    const sep = /comma/.test(low) ? ', ' : /dash|hyphen/.test(low) ? ' - ' : /no space|nothing/.test(low) ? '' : ' ';
    return done(`=TEXTJOIN(${q(sep)}, TRUE, ${cs.map(cellOf).join(', ')})`, `${cs.map(colName).join(' and ')} joined${sep.trim() ? ` with "${sep.trim()}"` : sep ? ' with a space' : ''}. Fill down.`, 'row', cs);
  }
  if ((m = /\b(upper ?case|lower ?case|proper|title case|capitali[sz]e|trim|clean|length|remove (?:extra )?spaces)\b/.exec(low)) && mentioned.length) {
    const c = cellOf(mentioned[0].index); const k = m[1];
    const f = /upper/.test(k) ? `=UPPER(${c})` : /lower/.test(k) ? `=LOWER(${c})` : /proper|title|capital/.test(k) ? `=PROPER(${c})` : /length/.test(k) ? `=LEN(${c})` : `=TRIM(${c})`;
    return done(f, `${/trim|clean|spaces/.test(k) ? 'Removes extra spaces from' : /length/.test(k) ? 'Counts the characters in' : 'Changes the capitals of'} ${colName(mentioned[0].index)}. Fill down.`, 'row', [mentioned[0].index]);
  }
  // a value per row from two columns: "sales minus profit", "profit / sales", "profit as a percentage of sales"
  const numMentioned = mentioned.map(x => x.index).filter(c => nums.includes(c));
  const ARITH: { re: RegExp; op: string; say: string }[] = [
    { re: /\b(?:minus|less|subtract(?:ed)?|take away)\b|\s-\s/, op: '-', say: 'minus' },
    { re: /\b(?:plus|added to)\b|\s\+\s/, op: '+', say: 'plus' },
    { re: /\b(?:times|multiplied by|multiply)\b|\s[*x×]\s/, op: '*', say: 'times' },
    { re: /\b(?:divided by|over|per|ratio of|ratio)\b|\s\/\s/, op: '/', say: 'divided by' },
  ];
  const pct = /\b(?:percent(?:age)?|%|share)\b.*\b(?:of|to)\b/.test(low) && !/\b(?:total|all|sum|change|growth)\b/.test(low);
  const arith = ARITH.find(a => a.re.test(low));
  if ((arith || pct) && numMentioned.length >= 2 && !split) {
    const [a, b] = numMentioned;
    if (pct) {
      // "percentage of profit to sales": the first named is the part
      return done(`=IFERROR(${cellOf(a)}/${cellOf(b)}, "")`, `${colName(a)} as a share of ${colName(b)}. Format as %. Fill down.`, 'row', [a, b]);
    }
    const f = arith!.op === '/' ? `=IFERROR(${cellOf(a)}/${cellOf(b)}, "")` : `=${cellOf(a)}${arith!.op}${cellOf(b)}`;
    return done(f, `${colName(a)} ${arith!.say} ${colName(b)}. Fill down.`, 'row', [a, b]);
  }
  // "profit margin": a gain column over the column it is earned on (the other money column)
  if (has(/\bmargin\b/) && nums.length >= 2) {
    const a = numMentioned[0] ?? nums.find(c => /profit|margin|gain|earning|income/i.test(colName(c)));
    const b = numMentioned[1] ?? nums.find(c => c !== a && /sales|revenue|turnover|amount|price|value/i.test(colName(c)));
    if (a !== undefined && b !== undefined && a !== b) return done(`=IFERROR(${cellOf(a)}/${cellOf(b)}, "")`, `${colName(a)} as a share of ${colName(b)} (margin). Format as %. Fill down.`, 'row', [a, b]);
  }
  // "sales if profit is greater than 10 else 0": the value when the test holds, otherwise the other
  if ((m = /^(.+?)\s+if\s+(.+?)\s*,?\s+(?:else|otherwise)\s+(.+)$/i.exec(t)) && !/\bthen\b/i.test(t)) {
    const cs = conditionsIn(m[2], data);
    if (cs.length) {
      const side = (s: string) => {
        const col = columnsMentioned(s, data.headers)[0];
        if (col && norm(s).replace(/^(?:the )/, '') === norm(data.headers[col.index])) return cellOf(col.index);
        const v = s.trim().replace(/^["“'‘]|["”'’]$/g, '');
        return numberOf(v) !== null ? String(numberOf(v)) : /^(?:blank|nothing|empty)$/i.test(v) ? '""' : q(v);
      };
      const test = cs.map(c => `${cellOf(c.col)}${c.op === '=' ? '=' : c.op}${c.numeric ? c.value : q(c.value)}`).filter(() => true);
      const ok = cs.every(c => ['=', '<>', '>', '<', '>=', '<='].includes(c.op));
      if (ok) return done(`=IF(${test.length > 1 ? `AND(${test.join(', ')})` : test[0]}, ${side(m[1])}, ${side(m[3])})`, `${m[1].trim()} when ${condText(cs)}, otherwise ${m[3].trim()}. Fill down.`, 'row', cs.map(c => c.col));
    }
  }
  if ((m = /\bif\b\s+(.+?)\s*,?\s*\bthen\b\s+(.+?)\s*(?:,?\s*\b(?:else|otherwise)\b\s+(.+))?$/i.exec(t))) {
    const cs = conditionsIn(m[1], data);
    if (cs.length) {
      const lit = (s: string) => { const v = s.trim().replace(/^["“'‘]|["”'’]$/g, ''); return numberOf(v) !== null ? String(numberOf(v)) : q(v); };
      const test = cs.map(c => {
        const ref = cellOf(c.col);
        const v = c.numeric ? c.value : q(c.value);
        return c.op === 'contains' ? `ISNUMBER(SEARCH(${v}, ${ref}))` : c.op === 'starts' ? `LEFT(${ref}, ${c.value.length})=${v}` : c.op === 'ends' ? `RIGHT(${ref}, ${c.value.length})=${v}` : `${ref}${c.op}${v}`;
      });
      const cond = test.length > 1 ? `AND(${test.join(', ')})` : test[0];
      return done(`=IF(${cond}, ${lit(m[2])}, ${m[3] ? lit(m[3]) : '""'})`, `If ${condText(cs)} gives ${m[2].trim()}${m[3] ? `, otherwise ${m[3].trim()}` : ', otherwise blank'}. Fill down.`, 'row', cs.map(c => c.col));
    }
  }
  if (has(/\b(?:look ?up|find|get|fetch|bring)\b/) && mentioned.length >= 2 && /\b(?:for|of|by|using|matching)\b/.test(low)) {
    const [want, key] = mentioned.map(x => x.index);
    return done(`=XLOOKUP(${cellOf(key)}, ${rng(key)}, ${rng(want)}, "Not found")`, `Finds this row's ${colName(key)} in the ${colName(key)} column and returns its ${colName(want)}. Use it with another sheet's ranges to pull data across.`, 'row', [want, key]);
  }
  if (has(/\b(?:unique|distinct)\b.*\b(?:count|number)|\b(?:count|number)\b.*\b(?:unique|distinct)\b|how many (?:different|unique|distinct)/) && mentioned.length) {
    return done(`=COUNTA(UNIQUE(${rng(mentioned[0].index)}))`, `How many different values ${colName(mentioned[0].index)} has.`, 'total', [mentioned[0].index]);
  }
  if (has(/\b(?:unique|distinct)\b|\bremove duplicates\b|\bwithout duplicates\b|\bno duplicates\b/) && mentioned.length) {
    return done(`=UNIQUE(${rng(mentioned[0].index)})`, `The list of different values in ${colName(mentioned[0].index)} (spills down).`, 'total', [mentioned[0].index]);
  }
  if ((m = /\btop\s+(\d+)\b|\b(\d+)\s+(?:largest|biggest|highest)\b/.exec(low)) && valueCol !== undefined) {
    const n = +(m[1] ?? m[2]);
    return done(`=TAKE(SORT(${rng(valueCol)}, 1, -1), ${n})`, `The ${n} largest ${colName(valueCol)} values (spills down).`, 'total', [valueCol]);
  }
  if ((m = /\b(?:(\d+)(?:st|nd|rd|th)|second|third|fourth|fifth)\s+(largest|biggest|highest|smallest|lowest)/.exec(low)) && valueCol !== undefined) {
    const ord: Record<string, number> = { second: 2, third: 3, fourth: 4, fifth: 5 };
    const k = m[1] ? +m[1] : ord[/second|third|fourth|fifth/.exec(low)![0]];
    return done(`=${/smallest|lowest/.test(m[2]) ? 'SMALL' : 'LARGE'}(${rng(valueCol)}, ${k})`, `The ${k}${['th', 'st', 'nd', 'rd'][k % 10 > 3 || (k >= 11 && k <= 13) ? 0 : k % 10]} ${/smallest|lowest/.test(m[2]) ? 'smallest' : 'largest'} ${colName(valueCol)}.`, 'total', [valueCol]);
  }

  // --- totals ------------------------------------------------------------
  const kind: { re: RegExp; sum: string; ifs?: string; label: string }[] = [
    { re: /\b(?:sum|total|add up|adds?|altogether|combined|how much)\b/, sum: 'SUM', ifs: 'SUMIFS', label: 'Total' },
    { re: /\b(?:average|mean|avg|typical)\b/, sum: 'AVERAGE', ifs: 'AVERAGEIFS', label: 'Average' },
    { re: /\b(?:max(?:imum)?|highest|largest|biggest|top|most)\b/, sum: 'MAX', ifs: 'MAXIFS', label: 'Largest' },
    { re: /\b(?:min(?:imum)?|lowest|smallest|least|bottom|fewest)\b/, sum: 'MIN', ifs: 'MINIFS', label: 'Smallest' },
    { re: /\b(?:median|middle value)\b/, sum: 'MEDIAN', label: 'Median' },
    { re: /\b(?:count|how many|number of|no\.? of)\b/, sum: 'COUNT', ifs: 'COUNTIFS', label: 'Count' },
  ];
  const k = kind.find(x => x.re.test(low));
  if (k) {
    if (k.label === 'Count') {
      if (conds.length) return done(`=COUNTIFS(${pairs(conds)})`, `Counts the rows where ${condText(conds)}.`, 'total', conds.map(c => c.col));
      const c = target[0] ?? mentioned[0]?.index;
      if (c !== undefined) {
        alt.push({ formula: `=COUNTA(${rng(c)})`, explains: 'Counts every non-empty cell (text too)' });
        alt.push({ formula: `=COUNTBLANK(${rng(c)})`, explains: 'Counts the empty cells instead' });
        return done(nums.includes(c) ? `=COUNT(${rng(c)})` : `=COUNTA(${rng(c)})`, `How many entries ${colName(c)} has.`, 'total', [c]);
      }
      return done(`=COUNTA(${rng(0)})`, 'How many rows the table has.', 'total', [0]);
    }
    const c = valueCol ?? (nums.length === 1 ? nums[0] : undefined);
    if (c !== undefined) {
      if (conds.length && k.ifs) {
        const f = k.ifs === 'AVERAGEIFS' || k.ifs === 'SUMIFS' ? `=${k.ifs}(${rng(c)}, ${pairs(conds)})` : `=${k.ifs}(${rng(c)}, ${pairs(conds)})`;
        return done(f, `${k.label} of ${colName(c)} where ${condText(conds)}.`, 'total', [c, ...conds.map(x => x.col)]);
      }
      return done(`=${k.sum}(${rng(c)})`, `${k.label} of ${colName(c)}.`, 'total', [c]);
    }
  }
  // "sales for North" without a verb: total
  if (valueCol !== undefined && conds.length) return done(`=SUMIFS(${rng(valueCol)}, ${pairs(conds)})`, `Total of ${colName(valueCol)} where ${condText(conds)}.`, 'total', [valueCol, ...conds.map(c => c.col)]);
  return null;
}

/** Examples to show beside the box. */
export function formulaExamples(data: DataSet): string[] {
  const nums = numericColumns(data);
  const textCol = data.headers.findIndex((_, c) => !nums.includes(c));
  const out: string[] = [];
  if (nums[0] !== undefined) { out.push(`total ${data.headers[nums[0]]}`, `average ${data.headers[nums[0]]}`, `running total of ${data.headers[nums[0]]}`, `rank of ${data.headers[nums[0]]}`); }
  if (nums[0] !== undefined && textCol >= 0) {
    const v = cellText(data.rows.find(r => cellText(r[textCol]))?.[textCol]);
    if (v) out.push(`total ${data.headers[nums[0]]} where ${data.headers[textCol]} is ${v}`, `count where ${data.headers[textCol]} is ${v}`);
  }
  return out.slice(0, 6);
}
