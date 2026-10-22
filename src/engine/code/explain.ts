// Code back to English: what each part of a DAX query, an M query, SQL or a
// Python script does, in plain words, and (when the code has the usual shape
// of a summary: totals by groups, filters, top N) the one sentence it answers,
// so it can be written again in another language.

import { daxEnglish } from '../explainEnglish';
import { stripDaxComments } from '../dax';
import { describeM } from '../mSteps';
import { splitSqlStatements, stripSqlComments, list, type CodeLang } from './common';

export interface Explained { summary: string; lines: string[] }

const cap = (s: string) => s.replace(/^\s*\w/, m => m.toUpperCase());
const dot = (s: string) => (/[.!?]$/.test(s.trim()) ? s.trim() : `${s.trim()}.`);

/** Split on commas at the top level (not inside brackets or strings). */
export function splitTop(s: string): string[] {
  const out: string[] = [];
  let depth = 0, cur = '', q: string | null = null;
  for (const ch of s) {
    if (q) { cur += ch; if (ch === q) q = null; continue; }
    if (ch === '"' || ch === "'") q = ch;
    else if (ch === '[') q = ']';
    if (ch === '(' || ch === '{') depth++;
    if (ch === ')' || ch === '}') depth--;
    if (ch === ',' && depth === 0) { out.push(cur.trim()); cur = ''; continue; }
    cur += ch;
  }
  if (cur.trim()) out.push(cur.trim());
  return out;
}

/** The text inside the brackets that open at `open`. */
function inside(s: string, open: number): string {
  let depth = 0;
  for (let i = open; i < s.length; i++) {
    if (s[i] === '"') { const j = s.indexOf('"', i + 1); if (j > 0) { i = j; continue; } }
    if (s[i] === '(') depth++;
    else if (s[i] === ')') { depth--; if (!depth) return s.slice(open + 1, i); }
  }
  return s.slice(open + 1);
}

const colOf = (s: string) => /\[([^\]]+)\]\s*$/.exec(s.trim())?.[1] ?? s.trim().replace(/^["'`]|["'`]$/g, '');

// ── DAX ───────────────────────────────────────────────────────────────────

const AGG_WORD: Record<string, string> = { SUM: 'total', AVERAGE: 'average', AVG: 'average', MIN: 'lowest', MAX: 'highest', MEDIAN: 'median', COUNT: 'count of', COUNTROWS: 'number of rows', DISTINCTCOUNT: 'distinct count of', 'COUNT DISTINCT': 'distinct count of' };

function daxTableEnglish(body: string): string {
  const b = body.trim();
  const fn = /^([A-Z][A-Z0-9.]*)\s*\(/i.exec(b)?.[1]?.toUpperCase();
  if (!fn) return `Returns ${b.replace(/\s+/g, ' ').slice(0, 80)}`;
  const args = splitTop(inside(b, b.indexOf('(')));
  const named = (a: string[]) => { const out: string[] = []; for (let i = 0; i < a.length; i++) if (/^"/.test(a[i]) && a[i + 1]) { out.push(`${a[i].replace(/"/g, '')} = ${(daxEnglish(a[i + 1]) ?? a[i + 1]).replace(/\.$/, '').toLowerCase()}`); i++; } return out; };
  switch (fn) {
    case 'SUMMARIZECOLUMNS': {
      const firstName = args.findIndex(a => /^"/.test(a));
      const groups = (firstName < 0 ? args : args.slice(0, firstName)).filter(a => /\]$/.test(a)).map(colOf);
      return `One row for each ${list(groups)} that has data, with ${list(named(args))}`;
    }
    case 'CALCULATETABLE': return `${daxTableEnglish(args[0])}, counting only rows where ${list(args.slice(1).map(a => (daxEnglish(a) ?? a).replace(/\.$/, '').replace(/^\w/, m => m.toLowerCase())))}`;
    case 'TOPN': return `The ${args[0]} ${/ASC\s*$/i.test(args[3] ?? '') ? 'lowest' : 'top'} rows${args[2] ? ` by ${colOf(args[2])}` : ''} of: ${daxTableEnglish(args[1]).replace(/^\w/, m => m.toLowerCase())}`;
    case 'ROW': return `One row with ${list(named(args))}`;
    case 'ADDCOLUMNS': return `${daxTableEnglish(args[0])}, plus ${list(named(args.slice(1)))}`;
    case 'SELECTCOLUMNS': return `${daxTableEnglish(args[0])}, showing ${list(named(args.slice(1)))}`;
    case 'FILTER': return `${daxTableEnglish(args[0])}, keeping rows where ${(daxEnglish(args[1]) ?? args[1]).replace(/\.$/, '').replace(/^\w/, m => m.toLowerCase())}`;
    case 'DATATABLE': { const cols: string[] = []; for (let i = 0; i + 1 < args.length - 1; i += 2) cols.push(args[i].replace(/"/g, '')); const rows = (args[args.length - 1].match(/\{[^{}]*\}/g) ?? []).length; return `A table typed in: ${rows} row${rows === 1 ? '' : 's'} with ${list(cols)}`; }
    case 'VALUES': case 'DISTINCT': {
      const sc = /^SELECTCOLUMNS\s*\(/i.exec(args[0].trim());
      if (sc) { const a = splitTop(inside(args[0].trim(), args[0].trim().indexOf('('))); return `Each distinct ${a[1]?.replace(/"/g, '')} (${(daxEnglish(a[2] ?? '') ?? a[2] ?? '').replace(/\.$/, '').replace(/^\w/, m => m.toLowerCase())})`; }
      return `The distinct values of ${colOf(args[0])}`;
    }
    case 'CROSSJOIN': return `Every combination of ${list(args.map(a => daxTableEnglish(a).replace(/^the distinct values of /i, '')))}`;
    case 'SUMMARIZE': return `${colOf(args[0])} grouped by ${list(args.slice(1).filter(a => !/^"/.test(a)).map(colOf))}`;
    default: return (daxEnglish(b) ?? `Runs ${fn}`).replace(/\.$/, '');
  }
}

function explainDax(code: string): Explained {
  const text = stripDaxComments(code);
  const lines: string[] = [];
  const measures = [...text.matchAll(/MEASURE\s+((?:'[^']+'|[\w ]+?)?\s*\[([^\]]+)\])\s*=\s*([\s\S]*?)(?=\n\s*(?:MEASURE|EVALUATE|VAR|COLUMN|TABLE)\b|$)/gi)];
  for (const m of measures) lines.push(`Measure ${m[2]}: ${(daxEnglish(m[3].trim()) ?? m[3].trim()).replace(/^\w/, c => c.toLowerCase())}`);
  const evals = text.split(/\bEVALUATE\b/i).slice(1);
  evals.forEach((e, i) => {
    const [body, order] = e.split(/\bORDER\s+BY\b/i);
    let s = `${evals.length > 1 ? `Result ${i + 1}: ` : 'The result: '}${daxTableEnglish(body.replace(/\bDEFINE\b[\s\S]*$/i, '')).replace(/^\w/, c => c.toLowerCase())}`;
    if (order) s += `, sorted by ${order.trim().split(/,/).map(o => `${colOf(o.replace(/\s+(ASC|DESC)\s*$/i, ''))} ${/DESC/i.test(o) ? '(highest first)' : '(lowest first)'}`).join(', ')}`;
    lines.push(dot(s));
  });
  if (!evals.length && !measures.length) {
    const m = /^\s*(?:(?:'[^']+'|[\w ]+?)?\[([^\]]+)\]|([\w ]+?))\s*=\s*([\s\S]+)$/.exec(text);
    const expr = m ? m[3] : text;
    const e = daxEnglish(expr.trim());
    lines.push(dot(`${m ? `${(m[1] ?? m[2]).trim()} is ` : ''}${(e ?? 'a DAX expression that could not be read').replace(/\.$/, '').replace(/^\w/, c => (m ? c.toLowerCase() : c.toUpperCase()))}`));
  }
  return { summary: lines[lines.length - 1] ?? 'Empty.', lines };
}

// ── SQL ───────────────────────────────────────────────────────────────────

function sqlExpr(e: string): string {
  const t = e.trim();
  const agg = /^(SUM|AVG|AVERAGE|MIN|MAX|MEDIAN|COUNT)\s*\(\s*(DISTINCT\s+)?([^()]*)\)$/i.exec(t);
  if (agg) {
    const f = agg[1].toUpperCase(); const c = agg[3].trim();
    if (f === 'COUNT' && c === '*') return 'the number of rows';
    const word = agg[2] ? 'distinct count of' : AGG_WORD[f] ?? f.toLowerCase();
    return /^"?[\w ]+"?$/.test(c) ? `the ${word} ${c.replace(/^"|"$/g, '')}` : `the ${word === 'total' ? 'total of' : word} ${c.replace(/"/g, '')} over all rows`;
  }
  if (/\bNULLIF\b/i.test(t) && /\//.test(t)) { const [a, b] = t.split('/'); return `${sqlExpr(a)} divided by ${sqlExpr(b.replace(/NULLIF\s*\(\s*([\s\S]*?),\s*0\s*\)/i, '$1'))} (blank when it would divide by zero)`; }
  if (/^ROUND\s*\(/i.test(t)) { const a = splitTop(inside(t, t.indexOf('('))); return `${sqlExpr(a[0])}, rounded to ${a[1] ?? 0} decimals`; }
  if (/^COALESCE\s*\(/i.test(t)) { const a = splitTop(inside(t, t.indexOf('('))); return `${sqlExpr(a[0])} (or ${a[1]} when there is none)`; }
  if (/^strftime\s*\(/i.test(t)) return `the month of ${splitTop(inside(t, t.indexOf('(')))[0].replace(/"/g, '')}`;
  if (/^year\s*\(/i.test(t)) return `the year of ${inside(t, t.indexOf('(')).replace(/"/g, '')}`;
  if (/^\(\s*SELECT\b/i.test(t)) return 'a value looked up with a subquery';
  return t.replace(/"/g, '').replace(/\s+/g, ' ');
}

function sqlCondEnglish(c: string): string {
  return c.trim().replace(/"/g, '')
    .replace(/\s+NOT\s+IN\s*\(([^)]*)\)/i, ' is not any of $1').replace(/\s+IN\s*\(([^)]*)\)/i, ' is one of $1')
    .replace(/\s+BETWEEN\s+(\S+)\s+AND\s+(\S+)/i, ' is between $1 and $2').replace(/\s*<>\s*|\s*!=\s*/g, ' is not ').replace(/\s*>=\s*/g, ' is at least ').replace(/\s*<=\s*/g, ' is at most ')
    .replace(/\s*>\s*/g, ' is over ').replace(/\s*<\s*/g, ' is under ').replace(/\s*=\s*/g, ' is ').replace(/\bIS NOT NULL\b/i, 'is not blank').replace(/\bIS NULL\b/i, 'is blank')
    .replace(/\s+LIKE\s+'%([^%']*)%'/i, ' contains "$1"').replace(/'/g, '"');
}

/** The clauses of one SELECT at the top level. */
function clauses(sql: string): Record<string, string> {
  const out: Record<string, string> = {};
  const KW = /\b(WITH|SELECT|FROM|WHERE|GROUP\s+BY|HAVING|ORDER\s+BY|LIMIT|QUALIFY)\b/gi;
  let depth = 0, last: { kw: string; at: number } | null = null, q: string | null = null;
  for (let i = 0; i < sql.length; i++) {
    const ch = sql[i];
    if (q) { if (ch === q) q = null; continue; }
    if (ch === "'" || ch === '"') { q = ch; continue; }
    if (ch === '(') depth++;
    if (ch === ')') depth--;
    if (depth !== 0 || !/[A-Za-z]/.test(ch) || (i > 0 && /[\w"]/.test(sql[i - 1]))) continue;
    KW.lastIndex = i;
    const m = KW.exec(sql);
    if (m && m.index === i) {
      if (last) out[last.kw] = (out[last.kw] ? out[last.kw] + ' ' : '') + sql.slice(last.at, i).trim();
      last = { kw: m[1].toUpperCase().replace(/\s+/g, ' '), at: i + m[0].length };
      i += m[0].length - 1;
    }
  }
  if (last) out[last.kw] = sql.slice(last.at).trim();
  return out;
}

function explainSelect(sql: string): string[] {
  const c = clauses(sql);
  const lines: string[] = [];
  if (c.WITH) lines.push('First it works out a named step (WITH …) that the main query reads from.');
  if (c.SELECT) {
    const items = splitTop(c.SELECT.replace(/^DISTINCT\s+/i, ''));
    const said = items.map(it => { const m = /^([\s\S]*?)\s+AS\s+("?)([^"]+)\2$/i.exec(it); return m ? `${m[3]} (${sqlExpr(m[1])})` : it.trim() === '*' || /\.\*$/.test(it.trim()) ? 'every column' : sqlExpr(it); });
    lines.push(`It shows ${list(said)}${/^DISTINCT\b/i.test(c.SELECT) ? ', without repeats' : ''}.`);
  }
  if (c.FROM) {
    const joins = c.FROM.split(/\b(?:(?:LEFT|RIGHT|INNER|FULL|CROSS)\s+(?:OUTER\s+)?)?JOIN\b/i);
    lines.push(`From ${joins[0].trim().replace(/"/g, '').replace(/\s+\w+$/, '')}${joins.length > 1 ? `, joined to ${list(joins.slice(1).map(j => j.trim().split(/\s+ON\s+/i)[0].replace(/"/g, '').replace(/\s+\w+$/, '')))} on matching keys` : ''}.`);
  }
  if (c.WHERE) lines.push(`Only rows where ${c.WHERE.split(/\s+AND\s+/i).map(sqlCondEnglish).join(' and ')}.`);
  if (c['GROUP BY']) {
    const items = splitTop(c.SELECT ?? '').map(it => (/\s+AS\s+("?)([^"]+)\1$/i.exec(it)?.[2] ?? it).replace(/"/g, '').trim());
    lines.push(`One row per ${c['GROUP BY'].split(',').map(g => g.trim().replace(/"/g, '')).map(g => (/^\d+$/.test(g) ? items[Number(g) - 1] ?? `column ${g}` : g)).join(' and ')} (the totals are worked out for each).`);
  }
  if (c.HAVING) lines.push(`Then keeps the groups where ${sqlCondEnglish(c.HAVING)}.`);
  if (c['ORDER BY']) lines.push(`Sorted by ${c['ORDER BY'].split(',').map(o => `${o.replace(/\s+(ASC|DESC)\s*$/i, '').trim().replace(/"/g, '')} ${/DESC/i.test(o) ? '(highest first)' : '(lowest first)'}`).join(', ')}.`);
  if (c.LIMIT) lines.push(`At most ${c.LIMIT.replace(/;$/, '')} rows.`);
  return lines;
}

function explainSql(code: string): Explained {
  const lines: string[] = [];
  const stmts = splitSqlStatements(code);
  stmts.forEach((st, i) => {
    const s = stripSqlComments(st).trim();
    const n = stmts.length > 1 ? `${i + 1}. ` : '';
    const create = /^CREATE\s+(?:OR\s+REPLACE\s+)?(TABLE|VIEW)\s+(?:IF\s+NOT\s+EXISTS\s+)?("?[\w ]+"?)\s*(\(([\s\S]*)\))?/i.exec(s);
    if (create && create[1].toUpperCase() === 'TABLE' && create[4]) { lines.push(`${n}Makes a table ${create[2].replace(/"/g, '')} with columns ${list(splitTop(create[4]).map(x => x.trim().split(/\s+/)[0].replace(/"/g, '')).filter(x => !/^(PRIMARY|CHECK|CONSTRAINT|FOREIGN|UNIQUE)$/i.test(x)))}.`); return; }
    if (create) { lines.push(`${n}Saves a ${create[1].toLowerCase()} called ${create[2].replace(/"/g, '')} from a query:`); lines.push(...explainSelect(s.replace(/^[\s\S]*?\bAS\b\s*/i, ''))); return; }
    const ins = /^INSERT\s+INTO\s+("?[\w ]+"?)[\s\S]*?\bVALUES\b([\s\S]*)$/i.exec(s);
    if (ins) { const rows = (ins[2].match(/\((?:[^()']|'[^']*')*\)/g) ?? []).length; lines.push(`${n}Adds ${rows} row${rows === 1 ? '' : 's'} to ${ins[1].replace(/"/g, '')}.`); return; }
    if (/^(UPDATE|DELETE)\b/i.test(s)) { lines.push(`${n}${/^UPDATE/i.test(s) ? 'Changes' : 'Deletes'} rows of ${/^(?:UPDATE|DELETE\s+FROM)\s+("?[\w ]+"?)/i.exec(s)?.[1]?.replace(/"/g, '') ?? 'a table'}${/\bWHERE\b/i.test(s) ? ` where ${sqlCondEnglish(s.split(/\bWHERE\b/i)[1])}` : ' (every row: there is no WHERE)'}.`); return; }
    if (/^(SELECT|WITH|FROM)\b/i.test(s)) { const sel = explainSelect(s); if (n) sel[0] = n + sel[0]; lines.push(...sel); return; }
    lines.push(`${n}Runs: ${s.split('\n')[0].slice(0, 80)}`);
  });
  return { summary: lines.find(l => /^(?:\d+\. )?It shows/.test(l)) ?? lines[0] ?? 'Empty.', lines };
}

// ── M ─────────────────────────────────────────────────────────────────────

function explainM(code: string, tables: string[]): Explained {
  try {
    const steps = describeM(code, tables);
    const lines = steps.map(s => { const e = mStepEnglish(s.code) ?? s.english; return `${s.name}: ${e.replace(/^\w/, c => c.toUpperCase())}${/[.]$/.test(e) ? '' : '.'}`; });
    const last = /\n\s*in\s+([^\n]+?)\s*$/.exec(code)?.[1]?.replace(/^#"|"$/g, '').trim();
    if (last) lines.push(`The query returns ${last}.`);
    return { summary: lines[lines.length - 2] ?? lines[0] ?? 'Empty.', lines };
  } catch (e) {
    return { summary: 'The M could not be read.', lines: [`It has a mistake: ${(e as Error).message}`] };
  }
}

function mCondEnglish(c: string): string {
  return c.replace(/\[([^\]]+)\]\s*<>\s*null\s+and\s+/g, '').replace(/List\.Contains\(\{([^}]*)\},\s*\[([^\]]+)\]\)/g, '$2 is one of $1').replace(/\[([^\]]+)\]/g, '$1')
    .replace(/\s*<>\s*/g, ' is not ').replace(/\s*>=\s*/g, ' is at least ').replace(/\s*<=\s*/g, ' is at most ').replace(/\s*>\s*/g, ' is over ').replace(/\s*<\s*/g, ' is under ').replace(/\s*=\s*/g, ' is ').replace(/#"/g, '"');
}
const M_AGG: Record<string, string> = { 'List.Sum': 'total', 'List.Average': 'average', 'List.Min': 'lowest', 'List.Max': 'highest', 'List.Median': 'median', 'List.NonNullCount': 'count of', 'List.Count': 'count of' };
/** The common steps read in more detail than the step list gives. */
function mStepEnglish(step: string): string | null {
  const t = step.trim();
  let m = /^Table\.SelectRows\([^,]+,\s*each\s+([\s\S]+)\)$/.exec(t);
  if (m) return `keep the rows where ${mCondEnglish(m[1])}`;
  m = /^Table\.Group\([^,]+,\s*\{([^}]*)\}\s*,\s*\{([\s\S]*)\}\s*\)$/.exec(t);
  if (m) {
    const aggs = [...m[2].matchAll(/\{\s*"([^"]+)"\s*,\s*each\s+([\w.]+)\(\s*(?:\[([^\]]+)\]|_)?/g)].map(a => `${a[1]} (${a[2] === 'Table.RowCount' ? 'number of rows' : `${M_AGG[a[2]] ?? a[2]} ${a[3] ?? ''}`.trim()})`);
    const by = m[1].split(',').map(x => x.trim().replace(/"/g, '')).filter(Boolean);
    return `${by.length ? `one row per ${list(by)}` : 'one row for the whole table'}, with ${list(aggs)}`;
  }
  m = /^Table\.AddColumn\([^,]+,\s*"([^"]+)"\s*,\s*(?:each|\(\w+\)\s*=>)\s+([\s\S]+?)(?:,\s*(?:type\s+\w+|Int64\.Type))?\)$/.exec(t);
  if (m) return `add the column ${m[1]} = ${m[2].replace(/\[([^\]]+)\]/g, '$1').replace(/\s+/g, ' ').slice(0, 120)}`;
  m = /^Table\.Sort\([^,]+,\s*\{\{\s*"([^"]+)"\s*,\s*Order\.(\w+)/.exec(t);
  if (m) return `sort by ${m[1]}, ${m[2] === 'Descending' ? 'highest first' : 'lowest first'}`;
  m = /^Table\.FirstN\([^,]+,\s*(\d+)\)$/.exec(t);
  if (m) return `keep the first ${m[1]} rows`;
  if (/^#table\(/.test(t)) { const cols = /type table \[([^\]]*)\]/.exec(t)?.[1]?.split(',').map(x => x.split('=')[0].trim()) ?? []; const rows = (t.match(/^\s*\{[^{}]*\}/gm) ?? []).length; return `make a table of ${rows || 'the'} row${rows === 1 ? '' : 's'} typed in, with ${list(cols)}`; }
  if (/^if\s+List\.AllTrue/.test(t)) return 'check every value first, and stop with a clear error if one is wrong';
  return null;
}

// ── Python ────────────────────────────────────────────────────────────────

const PY_LINE: [RegExp, (m: RegExpExecArray) => string][] = [
  [/^import\s+([\w.]+)(?:\s+as\s+(\w+))?/, m => `Loads the ${m[1]} library${m[2] ? ` (as ${m[2]})` : ''}.`],
  [/^from\s+([\w.]+)\s+import\s+(.+)/, m => `Loads ${m[2]} from ${m[1]}.`],
  [/^(\w+)\s*=\s*meebi\.table\(\s*["']([^"']+)["']\s*\)/, m => `Reads the table ${m[2]} into ${m[1]} (a pandas DataFrame).`],
  [/^meebi\.set_table\(\s*["']([^"']+)["']\s*,\s*(\w+)/, m => `Writes ${m[2]} to its own sheet called ${m[1]}.`],
  [/^(\w+)\s*=\s*(\w+)\[(.+)\](?:\.copy\(\))?$/, m => /==|!=|>|<|isin|between|&|\|/.test(m[3]) ? `Keeps the rows of ${m[2]} where ${pyCond(m[3])}.` : `Picks ${m[3].replace(/[[\]"']/g, '')} from ${m[2]}.`],
  [/^(\w+)\[["']([^"']+)["']\]\s*=\s*(.+)$/, m => `Makes the column ${m[2]} in ${m[1]}: ${pyExpr(m[3])}.`],
  [/^(\w+)\s*=\s*\(?\s*$/, m => `Builds ${m[1]} over the next lines:`],
  [/\.groupby\(\s*\[?([^\])]*)\]?/, m => `Groups by ${m[1].replace(/["']/g, '')}.`],
  [/\.agg\(\*\*\{(.+)\}\)/, m => `Works out ${m[1].split(/\),\s*/).map(p => { const x = /["']([^"']+)["']\s*:\s*\(\s*["']([^"']+)["']\s*,\s*["'](\w+)["']/.exec(p); return x ? `${x[1]} (${x[3]} of ${x[2]})` : p; }).join(', ')}.`],
  [/^(\w+)\s*=\s*\1\.sort_values\(([^,)]+)(?:,\s*ascending\s*=\s*(\w+))?/, m => `Sorts by ${m[2].replace(/["'[\]]/g, '')}, ${m[3] === 'False' ? 'highest first' : 'lowest first'}.`],
  [/^(\w+)\s*=\s*\1\.head\((\d+)\)/, m => `Keeps the first ${m[2]} rows.`],
  [/^def\s+(\w+)\(([^)]*)\)/, m => `Defines ${m[1]}(${m[2]}), a reusable step.`],
  [/^assert\s+(.+?),\s*["'](.+)["']/, m => `Checks that ${m[1].replace(/setup\[["'](\w+)["']\]/g, '$1')}; if not it stops with "${m[2]}".`],
  [/^for\s+(.+?)\s+in\s+(.+):/, m => `Repeats for each ${m[1]} in ${m[2]}.`],
  [/^print\((.+)\)$/, m => `Prints ${m[1].length > 50 ? 'a result' : m[1]}.`],
  [/^return\s+(.+)/, m => `Gives back ${m[1].length > 60 ? 'the result' : m[1]}.`],
  [/^(\w+)\s*=\s*pd\.DataFrame\(/, m => `Makes the table ${m[1]} from the values typed in.`],
  [/^(\w+)\s*=\s*(.+)$/, m => `Sets ${m[1]} to ${pyExpr(m[2])}.`],
];
function pyCond(c: string): string {
  return c.replace(/\(?\s*(\w+)\[["']([^"']+)["']\]\s*(==|!=|>=|<=|>|<)\s*([^)&|]+)\)?/g, (_, __, col, op, v) => `${col} ${({ '==': 'is', '!=': 'is not', '>=': 'is at least', '<=': 'is at most', '>': 'is over', '<': 'is under' } as Record<string, string>)[op]} ${v.trim()}`)
    .replace(/~?(\w+)\[["']([^"']+)["']\]\.isin\(\[([^\]]*)\]\)/g, (all, _d, col, vs) => `${col} ${all.startsWith('~') ? 'is not' : 'is'} one of ${vs}`)
    .replace(/(\w+)\[["']([^"']+)["']\]\.between\(([^,]+),\s*([^)]+)\)/g, '$2 is between $3 and $4').replace(/\s*&\s*/g, ' and ').replace(/\s*\|\s*/g, ' or ').replace(/"/g, '');
}
function pyExpr(e: string): string {
  return e.replace(/(\w+)\[["']([^"']+)["']\]/g, '$2').replace(/\.dt\.to_period\(["']M["']\)\.astype\(str\)/, ' (its month)').replace(/\.dt\.year/, ' (its year)').replace(/\.round\((\d+)\)/, ', rounded to $1 decimals').replace(/\.replace\(0,\s*pd\.NA\)/g, ' (blank when 0)').trim();
}

function explainPython(code: string): Explained {
  const lines: string[] = [];
  for (const raw of code.split('\n')) {
    const line = raw.replace(/\s+#.*$/, '').trim();
    if (!line || line.startsWith('#') || /^["']{3}/.test(line) || /^[)\]}]+,?$/.test(line)) continue;
    if (/^\{.*\},?$/.test(line)) { if (!/^Adds a row/.test(lines[lines.length - 1] ?? '')) lines.push('Adds a row of values (one per line).'); continue; }
    const hit = PY_LINE.find(([re]) => re.test(line));
    if (hit) { lines.push(hit[1](hit[0].exec(line)!)); continue; }
    if (/^\w+$/.test(line)) { lines.push(`Shows ${line} below the editor.`); continue; }
    lines.push(`Runs ${line.length > 70 ? line.slice(0, 70) + '…' : line}`);
  }
  const dedup = lines.filter((l, i) => l !== lines[i - 1]);
  return { summary: dedup.find(l => /^Works out|^Groups by|^Keeps the rows/.test(l)) ?? dedup[0] ?? 'Empty.', lines: dedup };
}

/** What the code does, in plain English, part by part. */
export function explainCode(lang: CodeLang, code: string, tables: string[] = []): Explained {
  if (!code.trim()) return { summary: 'There is no code yet.', lines: [] };
  const r = lang === 'dax' ? explainDax(code) : lang === 'sql' ? explainSql(code) : lang === 'm' ? explainM(code, tables) : explainPython(code);
  return { summary: cap(r.summary), lines: r.lines.map(cap) };
}

// ── the sentence a summary query answers (for writing it in another language) ──

const FN_SAY: Record<string, string> = { sum: 'total', mean: 'average', average: 'average', avg: 'average', min: 'lowest', max: 'highest', median: 'median', count: 'count of', size: 'number of rows', nunique: 'distinct count of', countrows: 'number of rows', distinctcount: 'distinct count of', 'list.sum': 'total', 'list.average': 'average', 'list.min': 'lowest', 'list.max': 'highest', 'list.median': 'median', 'list.nonnullcount': 'count of', 'table.rowcount': 'number of rows' };
const valSay = (fn: string, col?: string) => { const w = FN_SAY[fn.toLowerCase()] ?? 'total'; return w === 'number of rows' ? 'number of rows' : `${w} ${col ?? ''}`.trim(); };
const opSay: Record<string, string> = { '=': 'is', '==': 'is', '<>': 'is not', '!=': 'is not', '>': 'over', '>=': 'at least', '<': 'under', '<=': 'at most' };

function condSay(col: string, op: string, v: string): string {
  const val = v.trim().replace(/^['"]|['"]$/g, '');
  if (op === '=' || op === '==') return /^-?\d/.test(val) ? `where ${col} = ${val}` : `for ${val}`;
  if (op === '<>' || op === '!=') return /^-?\d/.test(val) ? `where ${col} <> ${val}` : `not ${val}`;
  return `where ${col} ${opSay[op]} ${val}`;
}

/** The sentence a summary query answers ("total Sales by Region for East top 5"), or null for other code. */
export function askFromCode(lang: CodeLang, code: string): string | null {
  const vals: string[] = [], groups: string[] = [], conds: string[] = [];
  let top = '';
  if (lang === 'sql') {
    const st = splitSqlStatements(code).map(s => stripSqlComments(s).trim()).filter(s => /^SELECT\b/i.test(s));
    if (st.length !== 1) return null;
    const c = clauses(st[0]);
    if (!c.SELECT || !c.FROM || /\bJOIN\b|\(\s*SELECT/i.test(c.FROM + c.SELECT)) return null;
    const gb = (c['GROUP BY'] ?? '').split(',').map(x => x.trim()).filter(Boolean);
    const items = splitTop(c.SELECT);
    items.forEach((it, i) => {
      const e = it.replace(/\s+AS\s+.*$/i, '').trim();
      const a = /^(SUM|AVG|MIN|MAX|MEDIAN|COUNT)\s*\(\s*(DISTINCT\s+)?([^()]*)\)$/i.exec(e);
      if (a) vals.push(a[3].trim() === '*' ? 'number of rows' : a[2] ? `distinct count of ${a[3].replace(/"/g, '')}` : valSay(a[1] === 'AVG' ? 'avg' : a[1], a[3].replace(/"/g, '')));
      else if (gb.includes(String(i + 1)) || gb.some(g => g.replace(/"/g, '') === e.replace(/"/g, ''))) {
        const lvl = /^strftime\(\s*"?([^",]+)"?/i.exec(e) ? `${/^strftime\(\s*"?([^",]+)"?/i.exec(e)![1]} by month` : /^year\(\s*"?([^")]+)"?\)/i.exec(e) ? `${/^year\(\s*"?([^")]+)"?\)/i.exec(e)![1]} by year` : e.replace(/"/g, '');
        groups.push(lvl);
      }
    });
    if (!vals.length) return null;
    for (const w of (c.WHERE ?? '').split(/\s+AND\s+/i).filter(Boolean)) {
      const m = /^"?([^"<>=!]+?)"?\s*(=|<>|!=|>=|<=|>|<)\s*(.+)$/.exec(w.trim());
      const inn = /^"?([^"]+?)"?\s+(NOT\s+)?IN\s*\(([^)]*)\)/i.exec(w.trim());
      const yr = /^year\(\s*"?([^")]+)"?\)\s*=\s*(\d{4})/i.exec(w.trim());
      if (yr) conds.push(`in ${yr[2]}`);
      else if (inn) conds.push(`${inn[2] ? 'not ' : 'for '}${inn[3].split(',').map(x => x.trim().replace(/^'|'$/g, '')).join(' or ')}`);
      else if (m) conds.push(condSay(m[1].trim(), m[2], m[3]));
      else return null;
    }
    if (c.LIMIT) top = `${/\bASC\b/i.test(c['ORDER BY'] ?? '') ? 'bottom' : 'top'} ${c.LIMIT.replace(/;$/, '').trim()}`;
  } else if (lang === 'dax') {
    const t = stripDaxComments(code);
    const measures = new Map<string, string>();
    for (const m of t.matchAll(/MEASURE\s+(?:'[^']+'|[\w ]+?)?\s*\[([^\]]+)\]\s*=\s*(\w+)\s*\(\s*(?:'[^']+'|[\w ]+?)?\s*(?:\[([^\]]+)\])?\s*\)/gi)) measures.set(m[1], valSay(m[2], m[3]));
    const dated = /SELECTCOLUMNS\(\s*(?:'[^']+'|[\w ]+?)\s*,\s*"(\w+)"\s*,\s*(?:FORMAT|YEAR|QUARTER)\(\s*(?:'[^']+'|[\w ]+?)?\[([^\]]+)\]/i.exec(t);
    if (dated) {
      groups.push(`${dated[2]} by ${dated[1].toLowerCase()}`);
      for (const v of t.matchAll(/VALUES\(\s*(?:'[^']+'|[\w ]+?)?\[([^\]]+)\]\)/gi)) groups.unshift(v[1]);
      for (const m of t.matchAll(/CALCULATE\(\s*\[([^\]]+)\]/gi)) if (measures.has(m[1])) vals.push(measures.get(m[1])!);
    }
    const sc = dated ? null : /SUMMARIZECOLUMNS\s*\(/i.exec(t);
    const row = /\bROW\s*\(/i.exec(t);
    const call = sc ?? (dated ? null : row);
    if (!call && !dated) return null;
    const args = call ? splitTop(inside(t, call.index + call[0].length - 1)) : [];
    for (let i = 0; i < args.length; i++) {
      if (/^"/.test(args[i]) && args[i + 1]) {
        const e = args[i + 1].trim();
        const ref = /^\[([^\]]+)\]$/.exec(e);
        const f = /^(\w+)\s*\(\s*(?:'[^']+'|[\w ]+?)?\s*(?:\[([^\]]+)\])?\s*\)$/.exec(e);
        if (ref && measures.has(ref[1])) vals.push(measures.get(ref[1])!);
        else if (f) vals.push(valSay(f[1], f[2]));
        else return null;
        i++;
      } else if (/\]$/.test(args[i])) groups.push(colOf(args[i]));
    }
    const ct = /CALCULATETABLE\s*\(/i.exec(t);
    if (ct) for (const f of splitTop(inside(t, ct.index + ct[0].length - 1)).slice(1)) {
      const m = /^(?:'[^']+'|[\w ]+?)?\[([^\]]+)\]\s*(=|<>|>=|<=|>|<)\s*(.+)$/.exec(f.trim());
      const inn = /^(NOT\s*\()?(?:'[^']+'|[\w ]+?)?\[([^\]]+)\]\s+IN\s*\{([^}]*)\}/i.exec(f.trim());
      if (inn) conds.push(`${inn[1] ? 'not ' : 'for '}${inn[3].split(',').map(x => x.trim().replace(/^"|"$/g, '')).join(' or ')}`);
      else if (m) conds.push(condSay(m[1], m[2], m[3]));
      else return null;
    }
    const tn = /TOPN\s*\(\s*(\d+)/i.exec(t);
    if (tn) top = `${/,\s*ASC\s*\)\s*(?:ORDER|$)/i.test(t) ? 'bottom' : 'top'} ${tn[1]}`;
  } else if (lang === 'm') {
    const g = /Table\.Group\([^,]+,\s*\{([^}]*)\}\s*,\s*\{([\s\S]*?)\}\s*\)\s*,?\s*\n/.exec(code);
    if (!g) return null;
    groups.push(...g[1].split(',').map(x => x.trim().replace(/^"|"$/g, '')).filter(Boolean));
    for (const a of g[2].matchAll(/each\s+([\w.]+)\(\s*(?:\[([^\]]+)\]|_)?/g)) vals.push(valSay(a[1], a[2]?.replace(/^#"|"$/g, '')));
    const sel = /Table\.SelectRows\([^,]+,\s*each\s+([^\n]+)\)/.exec(code);
    if (sel) for (const p of sel[1].split(/\s+and\s+/)) {
      const m = /^\[([^\]]+)\]\s*(=|<>|>=|<=|>|<)\s*(.+)$/.exec(p.trim());
      if (m && !/null/.test(m[3])) conds.push(condSay(m[1], m[2], m[3]));
    }
    const fn = /Table\.FirstN\([^,]+,\s*(\d+)\)/.exec(code);
    if (fn) top = `${/Order\.Ascending/.test(code) ? 'bottom' : 'top'} ${fn[1]}`;
  } else {
    const gb = /\.groupby\(\s*\[?([^\])]*)\]?/.exec(code);
    if (gb) groups.push(...gb[1].split(',').map(x => x.trim().replace(/^["']|["']$/g, '')).filter(x => x && !/as_index/.test(x)));
    for (const a of code.matchAll(/["'][^"']+["']\s*:\s*\(\s*["']([^"']+)["']\s*,\s*["'](\w+)["']\s*\)/g)) vals.push(valSay(a[2], a[1]));
    const simple = /\.groupby\([^)]*\)\[["']([^"']+)["']\]\.(sum|mean|min|max|median|count|nunique)\(/.exec(code);
    if (simple) vals.push(valSay(simple[2], simple[1]));
    if (!vals.length) return null;
    for (const m of code.matchAll(/df\[["']([^"']+)["']\]\s*(==|!=|>=|<=|>|<)\s*([^)\]&|]+)/g)) conds.push(condSay(m[1], m[2], m[3]));
    const h = /\.head\((\d+)\)/.exec(code);
    if (h) top = `${/ascending\s*=\s*True/.test(code) ? 'bottom' : 'top'} ${h[1]}`;
  }
  if (!vals.length) return null;
  return [top && groups.length ? `${top} ${groups.join(' and ')} by ${vals.join(' and ')}` : `${vals.join(' and ')}${groups.length ? ` by ${groups.join(' and ')}` : ''}`, ...conds].join(' ').replace(/\s+/g, ' ').trim();
}
