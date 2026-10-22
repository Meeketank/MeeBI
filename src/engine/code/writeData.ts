// Code for a question about the open data, written from one reading (intent.ts)
// in each language. Every writer also says, step by step, what its code does,
// so the explanation always matches the code shown.

import type { DateLevel } from '../types';
import type { DataIntent, IntentCond, IntentValue } from './intent';
import { condWords } from './intent';
import { daxCol, daxTableName, daxText, mField, mName, mText, pyText, sqlId, sqlText, type CodeLang } from './common';

export interface Written { code: string; steps: string[] }

const LEVEL_NAME: Record<DateLevel, string> = { year: 'Year', quarter: 'Quarter', month: 'Month', yearMonth: 'Month', day: 'Day', weekday: 'Weekday' };
const groupName = (g: { column: string; level?: DateLevel }) => (g.level ? LEVEL_NAME[g.level] : g.column);

// ── DAX ───────────────────────────────────────────────────────────────────

function daxAgg(t: string, v: IntentValue): string {
  if (v.measure && !v.column) return `[${v.measure.name}]`;
  const c = v.column ? daxCol(t, v.column) : '';
  switch (v.fn) {
    case 'sum': return `SUM(${c})`;
    case 'avg': return `AVERAGE(${c})`;
    case 'min': return `MIN(${c})`;
    case 'max': return `MAX(${c})`;
    case 'median': return `MEDIAN(${c})`;
    case 'count': return `COUNT(${c})`;
    case 'countDistinct': return `DISTINCTCOUNT(${c})`;
    case 'countRows': return `COUNTROWS(${daxTableName(t)})`;
  }
}

const daxLit = (x: string | number) => (typeof x === 'number' ? String(x) : daxText(x));

function daxCond(t: string, c: IntentCond): string {
  const col = daxCol(t, c.column);
  const v = c.values;
  switch (c.op) {
    case 'eq': return `${col} = ${daxLit(v[0])}`;
    case 'ne': return `${col} <> ${daxLit(v[0])}`;
    case 'in': return `${col} IN {${v.map(daxLit).join(', ')}}`;
    case 'notIn': return `NOT(${col} IN {${v.map(daxLit).join(', ')}})`;
    case 'gt': return `${col} > ${v[0]}`;
    case 'ge': return `${col} >= ${v[0]}`;
    case 'lt': return `${col} < ${v[0]}`;
    case 'le': return `${col} <= ${v[0]}`;
    case 'between': return `${col} >= ${v[0]} && ${col} <= ${v[1]}`;
    case 'year': return v.length === 1 ? `YEAR(${col}) = ${v[0]}` : `YEAR(${col}) IN {${v.join(', ')}}`;
  }
}

const daxLevel = (t: string, g: { column: string; level?: DateLevel }) => {
  const c = daxCol(t, g.column);
  switch (g.level) {
    case 'year': return `YEAR(${c})`;
    case 'quarter': return `"Q" & QUARTER(${c})`;
    case 'month': case 'yearMonth': return `FORMAT(${c}, "yyyy-mm")`;
    case 'weekday': return `FORMAT(${c}, "dddd")`;
    default: return `FORMAT(${c}, "yyyy-mm-dd")`;
  }
};

export function daxFor(it: DataIntent): Written {
  const t = it.table, T = daxTableName(t);
  const steps: string[] = [];
  const filters = it.filters.map(c => daxCond(t, c));
  if (it.kind === 'column' && it.newColumn) {
    const n = it.newColumn;
    const right = typeof n.right === 'number' ? String(n.right) : daxCol(t, n.right);
    const expr = n.op === '/' ? `DIVIDE(${daxCol(t, n.left)}, ${right})` : `${daxCol(t, n.left)} ${n.op} ${right}`;
    steps.push(`ADDCOLUMNS works out ${n.name} on every row of ${t}: ${n.left} ${n.op} ${n.right}${n.op === '/' ? ' (DIVIDE gives a blank instead of an error when it would divide by zero)' : ''}.`);
    steps.push(`TOPN keeps the first ${it.limit ?? 20} rows so you can check it; "Save as column" adds it to the table for good.`);
    const base = filters.length ? `CALCULATETABLE(${T}, ${filters.join(', ')})` : T;
    return { code: `// New column: ${n.name}\n// Calculated column formula: ${expr}\nEVALUATE\nTOPN(\n  ${it.limit ?? 20},\n  ADDCOLUMNS(${base}, ${daxText(n.name)}, ${expr})\n)`, steps };
  }
  if (it.kind === 'rows') {
    const base = filters.length ? `CALCULATETABLE(${T}, ${filters.join(', ')})` : T;
    let body = `TOPN(${it.limit ?? 100}, ${base}${it.sort ? `, ${daxCol(t, it.sort.by)}, ${it.sort.desc ? 'DESC' : 'ASC'}` : ''})`;
    if (it.columns.length) body = `SELECTCOLUMNS(\n  ${body},\n  ${it.columns.map(c => `${daxText(c)}, ${daxCol(t, c)}`).join(',\n  ')}\n)`;
    if (filters.length) steps.push(`CALCULATETABLE keeps only the rows where ${it.filters.map(condWords).join(' and ')}.`);
    steps.push(`TOPN returns up to ${it.limit ?? 100} rows${it.sort ? `, by ${it.sort.by} ${it.sort.desc ? 'highest first' : 'lowest first'}` : ''}.`);
    if (it.columns.length) steps.push(`SELECTCOLUMNS shows only ${it.columns.join(', ')}.`);
    const order = it.sort ? `\nORDER BY ${it.columns.length ? `[${it.sort.by}]` : daxCol(t, it.sort.by)} ${it.sort.desc ? 'DESC' : 'ASC'}` : '';
    return { code: `EVALUATE\n${body}${order}`, steps };
  }

  // measures first, so they can be saved to the model and reused
  const vals = [...it.values];
  const defs = vals.map(v => `  MEASURE ${T}[${v.name}] = ${daxAgg(t, v)}`);
  if (it.ratio) defs.push(`  MEASURE ${T}[${it.ratio.name}] = DIVIDE([${it.ratio.num.name}], [${it.ratio.den.name}])`);
  const names = [...vals.map(v => v.name), ...(it.ratio ? [it.ratio.name] : [])];
  steps.push(`DEFINE MEASURE writes ${names.length === 1 ? 'the measure' : `${names.length} measures`} for this query: ${vals.map(v => `${v.name} = ${daxAgg(t, v)}`).join('; ')}${it.ratio ? `; ${it.ratio.name} = DIVIDE(${it.ratio.num.name}, ${it.ratio.den.name}), which gives a blank rather than an error when ${it.ratio.den.name} is 0` : ''}.`);
  let body: string;
  const plain = it.groups.filter(g => !g.level), dated = it.groups.find(g => g.level);
  if (!it.groups.length) {
    body = `ROW(\n  ${names.map(n => `${daxText(n)}, [${n}]`).join(',\n  ')}\n)`;
    steps.push('ROW returns one row with each number.');
  } else if (!dated) {
    body = `SUMMARIZECOLUMNS(\n  ${plain.map(g => daxCol(t, g.column)).join(',\n  ')},\n  ${names.map(n => `${daxText(n)}, [${n}]`).join(',\n  ')}\n)`;
    steps.push(`SUMMARIZECOLUMNS makes one row for each ${plain.map(g => g.column).join(' and ')} that has data, and works out the measures for it.`);
  } else {
    const lvl = LEVEL_NAME[dated.level!];
    const periods = `DISTINCT(SELECTCOLUMNS(${T}, ${daxText(lvl)}, ${daxLevel(t, dated)}))`;
    const rowsOf = plain.length ? `CROSSJOIN(${plain.map(g => `VALUES(${daxCol(t, g.column)})`).join(', ')}, ${periods})` : periods;
    const cols = names.map(n => `${daxText(n)}, VAR p = [${lvl}] RETURN CALCULATE([${n}], FILTER(ALL(${daxCol(t, dated.column)}), ${daxLevel(t, dated)} = p))`);
    body = `ADDCOLUMNS(\n  ${rowsOf},\n  ${cols.join(',\n  ')}\n)`;
    if (plain.length) body = `FILTER(\n  ${body.replace(/\n/g, '\n  ')},\n  NOT(ISBLANK([${names[0]}]))\n)`;
    steps.push(`Each ${lvl.toLowerCase()} of ${dated.column} becomes a row (${daxLevel(t, dated)})${plain.length ? `, for each ${plain.map(g => g.column).join(' and ')}` : ''}; CALCULATE works the measures out for just that ${lvl.toLowerCase()}.`);
    if (plain.length) steps.push('FILTER drops the combinations that have no data.');
  }
  if (filters.length) {
    body = `CALCULATETABLE(\n  ${body.replace(/\n/g, '\n  ')},\n  ${filters.join(',\n  ')}\n)`;
    steps.push(`CALCULATETABLE applies the filter${filters.length > 1 ? 's' : ''} first: ${it.filters.map(condWords).join(' and ')}.`);
  }
  if (it.limit && it.groups.length) {
    body = `TOPN(\n  ${it.limit},\n  ${body.replace(/\n/g, '\n  ')},\n  [${it.sort?.by ?? names[0]}], ${it.sort?.desc === false ? 'ASC' : 'DESC'}\n)`;
    steps.push(`TOPN keeps the ${it.sort?.desc === false ? 'bottom' : 'top'} ${it.limit} by ${it.sort?.by ?? names[0]}.`);
  }
  const sortRef = (by: string) => (names.includes(by) ? `[${by}]` : dated && by === dated.column ? `[${LEVEL_NAME[dated.level!]}]` : daxCol(t, by));
  const order = it.sort && it.groups.length ? `\nORDER BY ${sortRef(it.sort.by)} ${it.sort.desc ? 'DESC' : 'ASC'}` : '';
  if (order) steps.push(`ORDER BY sorts by ${it.sort!.by}, ${it.sort!.desc ? 'highest first' : 'lowest first'}.`);
  return { code: `DEFINE\n${defs.join('\n')}\nEVALUATE\n${body}${order}`, steps };
}

// ── SQL (DuckDB, the engine inside MeeBI) ────────────────────────────────

function sqlAgg(v: IntentValue): string {
  const c = v.column ? sqlId(v.column) : '*';
  switch (v.fn) {
    case 'sum': return `SUM(${c})`;
    case 'avg': return `AVG(${c})`;
    case 'min': return `MIN(${c})`;
    case 'max': return `MAX(${c})`;
    case 'median': return `MEDIAN(${c})`;
    case 'count': return `COUNT(${c})`;
    case 'countDistinct': return `COUNT(DISTINCT ${c})`;
    case 'countRows': return 'COUNT(*)';
  }
}
const sqlLit = (x: string | number) => (typeof x === 'number' ? String(x) : sqlText(x));
function sqlCond(c: IntentCond): string {
  const col = sqlId(c.column), v = c.values;
  switch (c.op) {
    case 'eq': return `${col} = ${sqlLit(v[0])}`;
    case 'ne': return `${col} <> ${sqlLit(v[0])}`;
    case 'in': return `${col} IN (${v.map(sqlLit).join(', ')})`;
    case 'notIn': return `${col} NOT IN (${v.map(sqlLit).join(', ')})`;
    case 'gt': return `${col} > ${v[0]}`;
    case 'ge': return `${col} >= ${v[0]}`;
    case 'lt': return `${col} < ${v[0]}`;
    case 'le': return `${col} <= ${v[0]}`;
    case 'between': return `${col} BETWEEN ${v[0]} AND ${v[1]}`;
    case 'year': return v.length === 1 ? `year(${col}) = ${v[0]}` : `year(${col}) IN (${v.join(', ')})`;
  }
}
const sqlLevel = (g: { column: string; level?: DateLevel }) => {
  const c = sqlId(g.column);
  switch (g.level) {
    case 'year': return `year(${c})`;
    case 'quarter': return `'Q' || quarter(${c})`;
    case 'month': case 'yearMonth': return `strftime(${c}, '%Y-%m')`;
    case 'weekday': return `dayname(${c})`;
    case 'day': return `CAST(${c} AS DATE)`;
    default: return c;
  }
};

export function sqlFor(it: DataIntent): Written {
  const steps: string[] = [];
  const from = sqlId(it.table);
  const where = it.filters.length ? `\nWHERE ${it.filters.map(sqlCond).join('\n  AND ')}` : '';
  if (where) steps.push(`WHERE keeps the rows where ${it.filters.map(condWords).join(' and ')}.`);
  if (it.kind === 'column' && it.newColumn) {
    const n = it.newColumn;
    const right = typeof n.right === 'number' ? String(n.right) : sqlId(n.right);
    const expr = n.op === '/' ? `${sqlId(n.left)} / NULLIF(${right}, 0)` : `${sqlId(n.left)} ${n.op} ${right}`;
    steps.unshift(`SELECT *, … AS ${n.name} adds the new column to every row: ${n.left} ${n.op} ${n.right}${n.op === '/' ? ' (NULLIF stops a divide by zero: the answer is NULL instead)' : ''}.`);
    steps.push(`LIMIT ${it.limit ?? 20} shows the first rows to check.`);
    return { code: `SELECT\n  *,\n  ${expr} AS ${sqlId(n.name)}\nFROM ${from}${where}\nLIMIT ${it.limit ?? 20};`, steps };
  }
  if (it.kind === 'rows') {
    const cols = it.columns.length ? it.columns.map(sqlId).join(', ') : '*';
    const order = it.sort ? `\nORDER BY ${sqlId(it.sort.by)} ${it.sort.desc ? 'DESC' : 'ASC'}` : '';
    steps.unshift(`SELECT ${it.columns.length ? it.columns.join(', ') : 'every column'} FROM ${it.table}.`);
    if (order) steps.push(`ORDER BY ${it.sort!.by} ${it.sort!.desc ? 'highest first' : 'lowest first'}.`);
    steps.push(`LIMIT ${it.limit ?? 100} rows.`);
    return { code: `SELECT ${cols}\nFROM ${from}${where}${order}\nLIMIT ${it.limit ?? 100};`, steps };
  }
  const sel: string[] = [];
  for (const g of it.groups) sel.push(g.level ? `${sqlLevel(g)} AS ${sqlId(groupName(g))}` : sqlId(g.column));
  for (const v of it.values) sel.push(`${sqlAgg(v)} AS ${sqlId(v.name)}`);
  if (it.ratio) sel.push(`${sqlAgg(it.ratio.num)} / NULLIF(${sqlAgg(it.ratio.den)}, 0)${it.ratio.percent ? '' : ''} AS ${sqlId(it.ratio.name)}`);
  steps.unshift(`SELECT works out ${it.values.map(v => `${v.name} (${sqlAgg(v)})`).join(', ')}${it.ratio ? ` and ${it.ratio.name} (NULLIF stops a divide by zero)` : ''} from ${it.table}.`);
  const group = it.groups.length ? `\nGROUP BY ${it.groups.map((_, i) => i + 1).join(', ')}` : '';
  if (group) steps.push(`GROUP BY makes one row per ${it.groups.map(groupName).join(' and ')}${it.groups.some(g => g.level) ? ` (${it.groups.filter(g => g.level).map(g => `${groupName(g).toLowerCase()} of ${g.column}`).join(', ')})` : ''}.`);
  const sortCol = it.sort ? (it.groups.some(g => g.column === it.sort!.by && g.level) ? groupName(it.groups.find(g => g.column === it.sort!.by)!) : it.sort.by) : '';
  const order = it.sort && it.groups.length ? `\nORDER BY ${sqlId(sortCol)} ${it.sort.desc ? 'DESC' : 'ASC'}` : '';
  if (order) steps.push(`ORDER BY ${it.sort!.by}, ${it.sort!.desc ? 'highest first' : 'lowest first'}.`);
  const limit = it.limit && it.groups.length ? `\nLIMIT ${it.limit}` : '';
  if (limit) steps.push(`LIMIT keeps the first ${it.limit}.`);
  return { code: `SELECT\n  ${sel.join(',\n  ')}\nFROM ${from}${where}${group}${order}${limit};`, steps };
}

// ── Power Query M ─────────────────────────────────────────────────────────

function mAgg(v: IntentValue): string {
  const c = v.column ? `[${mField(v.column)}]` : '';
  switch (v.fn) {
    case 'sum': return `List.Sum(${c})`;
    case 'avg': return `List.Average(${c})`;
    case 'min': return `List.Min(${c})`;
    case 'max': return `List.Max(${c})`;
    case 'median': return `List.Median(${c})`;
    case 'count': return `List.NonNullCount(${c})`;
    case 'countDistinct': return `List.Count(List.Distinct(${c}))`;
    case 'countRows': return 'Table.RowCount(_)';
  }
}
const mLit = (x: string | number) => (typeof x === 'number' ? String(x) : mText(x));
function mCond(c: IntentCond): string {
  const col = `[${mField(c.column)}]`, v = c.values;
  switch (c.op) {
    case 'eq': return `${col} = ${mLit(v[0])}`;
    case 'ne': return `${col} <> ${mLit(v[0])}`;
    case 'in': return `List.Contains({${v.map(mLit).join(', ')}}, ${col})`;
    case 'notIn': return `not List.Contains({${v.map(mLit).join(', ')}}, ${col})`;
    case 'gt': return `${col} <> null and ${col} > ${v[0]}`;
    case 'ge': return `${col} <> null and ${col} >= ${v[0]}`;
    case 'lt': return `${col} <> null and ${col} < ${v[0]}`;
    case 'le': return `${col} <> null and ${col} <= ${v[0]}`;
    case 'between': return `${col} <> null and ${col} >= ${v[0]} and ${col} <= ${v[1]}`;
    case 'year': return v.length === 1 ? `Date.Year(${col}) = ${v[0]}` : `List.Contains({${v.join(', ')}}, Date.Year(${col}))`;
  }
}
const mLevel = (g: { column: string; level?: DateLevel }) => {
  const c = `[${mField(g.column)}]`;
  switch (g.level) {
    case 'year': return { e: `Date.Year(${c})`, t: 'Int64.Type' };
    case 'quarter': return { e: `"Q" & Text.From(Date.QuarterOfYear(${c}))`, t: 'type text' };
    case 'weekday': return { e: `Date.DayOfWeekName(${c})`, t: 'type text' };
    case 'day': return { e: `Date.From(${c})`, t: 'type date' };
    default: return { e: `Date.ToText(Date.From(${c}), "yyyy-MM")`, t: 'type text' };
  }
};

export function mFor(it: DataIntent): Written {
  const steps: string[] = [];
  const lines: [string, string][] = [['Source', `Excel.CurrentWorkbook(){[Name = ${mText(it.table)}]}[Content]`]];
  steps.push(`Source reads the table ${it.table} from this workbook (in Power BI, point it at your own source instead).`);
  const prev = () => mName(lines[lines.length - 1][0]);
  if (it.filters.length) {
    lines.push(['Filtered Rows', `Table.SelectRows(${prev()}, each ${it.filters.map(mCond).join(' and ')})`]);
    steps.push(`Filtered Rows keeps the rows where ${it.filters.map(condWords).join(' and ')} (each … runs the test on every row).`);
  }
  if (it.kind === 'column' && it.newColumn) {
    const n = it.newColumn;
    const right = typeof n.right === 'number' ? String(n.right) : `[${mField(n.right)}]`;
    const expr = n.op === '/' ? `if ${right} = 0 or ${right} = null then null else [${mField(n.left)}] / ${right}` : `[${mField(n.left)}] ${n.op} ${right}`;
    lines.push([`Added ${n.name}`, `Table.AddColumn(${prev()}, ${mText(n.name)}, each ${expr}, type number)`]);
    steps.push(`Added ${n.name} works it out on every row: ${n.left} ${n.op} ${n.right}${n.op === '/' ? ' (null instead of an error when dividing by zero)' : ''}.`);
  } else if (it.kind === 'rows') {
    if (it.columns.length) { lines.push(['Chosen Columns', `Table.SelectColumns(${prev()}, {${it.columns.map(mText).join(', ')}})`]); steps.push(`Chosen Columns keeps ${it.columns.join(', ')}.`); }
    if (it.sort) { lines.push(['Sorted Rows', `Table.Sort(${prev()}, {{${mText(it.sort.by)}, Order.${it.sort.desc ? 'Descending' : 'Ascending'}}})`]); steps.push(`Sorted Rows orders by ${it.sort.by}.`); }
    lines.push(['Kept First Rows', `Table.FirstN(${prev()}, ${it.limit ?? 100})`]);
    steps.push(`Kept First Rows keeps ${it.limit ?? 100} rows.`);
  } else {
    for (const g of it.groups.filter(x => x.level)) {
      const l = mLevel(g);
      lines.push([`Added ${groupName(g)}`, `Table.AddColumn(${prev()}, ${mText(groupName(g))}, each ${l.e}, ${l.t})`]);
      steps.push(`Added ${groupName(g)} turns ${g.column} into its ${groupName(g).toLowerCase()} so rows can be grouped by it.`);
    }
    const aggs = it.values.map(v => `{${mText(v.name)}, each ${mAgg(v)}, type number}`);
    if (it.ratio) for (const x of [it.ratio.num, it.ratio.den]) if (!it.values.some(v => v.name === x.name)) aggs.push(`{${mText(x.name)}, each ${mAgg(x)}, type number}`);
    lines.push([it.groups.length ? 'Grouped Rows' : 'Totals', `Table.Group(${prev()}, {${it.groups.map(g => mText(groupName(g))).join(', ')}}, {\n        ${aggs.join(',\n        ')}\n    })`]);
    steps.push(it.groups.length
      ? `Grouped Rows makes one row per ${it.groups.map(groupName).join(' and ')} and works out ${it.values.map(v => v.name).join(', ')} (${it.values.map(mAgg).join(', ')}).`
      : `Totals groups the whole table into one row and works out ${it.values.map(v => v.name).join(', ')}.`);
    if (it.ratio) {
      const n = `[${mField(it.ratio.num.name)}]`, d = `[${mField(it.ratio.den.name)}]`;
      lines.push([`Added ${it.ratio.name}`, `Table.AddColumn(${prev()}, ${mText(it.ratio.name)}, each if ${d} = 0 or ${d} = null then null else ${n} / ${d}, type number)`]);
      steps.push(`Added ${it.ratio.name} divides ${it.ratio.num.name} by ${it.ratio.den.name}, and gives null instead of an error when it would divide by zero.`);
    }
    if (it.sort && it.groups.length) {
      const g = it.groups.find(x => x.column === it.sort!.by);
      lines.push(['Sorted Rows', `Table.Sort(${prev()}, {{${mText(g ? groupName(g) : it.sort.by)}, Order.${it.sort.desc ? 'Descending' : 'Ascending'}}})`]);
      steps.push(`Sorted Rows orders by ${it.sort.by}, ${it.sort.desc ? 'highest first' : 'lowest first'}.`);
    }
    if (it.limit && it.groups.length) { lines.push(['Kept First Rows', `Table.FirstN(${prev()}, ${it.limit})`]); steps.push(`Kept First Rows keeps the first ${it.limit}.`); }
  }
  const code = `let\n${lines.map(([n, e]) => `    ${mName(n)} = ${e}`).join(',\n')}\nin\n    ${prev()}`;
  return { code, steps };
}

// ── Python (pandas) ──────────────────────────────────────────────────────

const PD_FN: Record<IntentValue['fn'], string> = { sum: 'sum', avg: 'mean', min: 'min', max: 'max', median: 'median', count: 'count', countDistinct: 'nunique', countRows: 'size' };
const pyLit = (x: string | number) => (typeof x === 'number' ? String(x) : pyText(x));
function pyCond(c: IntentCond): string {
  const col = `df[${pyText(c.column)}]`, v = c.values;
  switch (c.op) {
    case 'eq': return `(${col} == ${pyLit(v[0])})`;
    case 'ne': return `(${col} != ${pyLit(v[0])})`;
    case 'in': return `${col}.isin([${v.map(pyLit).join(', ')}])`;
    case 'notIn': return `~${col}.isin([${v.map(pyLit).join(', ')}])`;
    case 'gt': return `(${col} > ${v[0]})`;
    case 'ge': return `(${col} >= ${v[0]})`;
    case 'lt': return `(${col} < ${v[0]})`;
    case 'le': return `(${col} <= ${v[0]})`;
    case 'between': return `${col}.between(${v[0]}, ${v[1]})`;
    case 'year': return v.length === 1 ? `(${col}.dt.year == ${v[0]})` : `${col}.dt.year.isin([${v.join(', ')}])`;
  }
}
const pyLevel = (g: { column: string; level?: DateLevel }) => {
  const c = `df[${pyText(g.column)}]`;
  switch (g.level) {
    case 'year': return `${c}.dt.year`;
    case 'quarter': return `"Q" + ${c}.dt.quarter.astype(str)`;
    case 'weekday': return `${c}.dt.day_name()`;
    case 'day': return `${c}.dt.date`;
    default: return `${c}.dt.to_period("M").astype(str)`;
  }
};

export function pyFor(it: DataIntent): Written {
  const steps: string[] = [];
  const L: string[] = ['import pandas as pd', '', `df = meebi.table(${pyText(it.table)})`];
  steps.push(`meebi.table reads ${it.table} as a pandas DataFrame (dates come in as dates).`);
  if (it.filters.length) {
    L.push(`df = df[${it.filters.map(pyCond).join(' & ')}].copy()`);
    steps.push(`The filter keeps the rows where ${it.filters.map(condWords).join(' and ')}.`);
  }
  if (it.kind === 'column' && it.newColumn) {
    const n = it.newColumn;
    const right = typeof n.right === 'number' ? String(n.right) : `df[${pyText(n.right)}]`;
    const expr = n.op === '/' ? `df[${pyText(n.left)}] / ${typeof n.right === 'number' ? right : `${right}.replace(0, pd.NA)`}` : `df[${pyText(n.left)}] ${n.op} ${right}`;
    L.push(`df[${pyText(n.name)}] = ${expr}`, `result = df.head(${it.limit ?? 20})`);
    steps.push(`A new column ${n.name} is worked out for every row at once (no loop needed): ${n.left} ${n.op} ${n.right}.`);
    steps.push(`result shows the first ${it.limit ?? 20} rows.`);
  } else if (it.kind === 'rows') {
    let e = 'df';
    if (it.columns.length) e += `[[${it.columns.map(pyText).join(', ')}]]`;
    if (it.sort) e += `.sort_values(${pyText(it.sort.by)}, ascending=${it.sort.desc ? 'False' : 'True'})`;
    e += `.head(${it.limit ?? 100})`;
    L.push(`result = ${e}`);
    steps.push(`result keeps ${it.columns.length ? it.columns.join(', ') : 'every column'}${it.sort ? `, sorted by ${it.sort.by}` : ''}, first ${it.limit ?? 100} rows.`);
  } else {
    for (const g of it.groups.filter(x => x.level)) {
      L.push(`df[${pyText(groupName(g))}] = ${pyLevel(g)}`);
      steps.push(`A ${groupName(g)} column is made from ${g.column} so rows can be grouped by it.`);
    }
    const anyCol = it.values.find(v => v.column)?.column ?? it.groups[0]?.column;
    const named = (v: IntentValue) => `${pyText(v.name)}: (${pyText(v.column ?? anyCol ?? '')}, ${pyText(PD_FN[v.fn])})`;
    const vals = [...it.values];
    if (it.ratio) for (const x of [it.ratio.num, it.ratio.den]) if (!vals.some(v => v.name === x.name)) vals.push(x);
    if (it.groups.length) {
      L.push('result = (', `    df.groupby([${it.groups.map(g => pyText(groupName(g))).join(', ')}], as_index=False)`, `      .agg(**{${vals.map(named).join(', ')}})`, ')');
      steps.push(`groupby makes one row per ${it.groups.map(groupName).join(' and ')}; agg works out ${vals.map(v => `${v.name} (${PD_FN[v.fn]})`).join(', ')}.`);
    } else {
      const one = (v: IntentValue) => (v.fn === 'countRows' ? 'len(df)' : `df[${pyText(v.column!)}].${PD_FN[v.fn]}()`);
      L.push(`result = pd.DataFrame([{${vals.map(v => `${pyText(v.name)}: ${one(v)}`).join(', ')}}])`);
      steps.push(`One row with ${vals.map(v => v.name).join(', ')}.`);
    }
    if (it.ratio) {
      L.push(`result[${pyText(it.ratio.name)}] = result[${pyText(it.ratio.num.name)}] / result[${pyText(it.ratio.den.name)}].replace(0, pd.NA)`);
      steps.push(`${it.ratio.name} divides ${it.ratio.num.name} by ${it.ratio.den.name}; .replace(0, pd.NA) stops a divide by zero.`);
    }
    if (it.sort && it.groups.length) {
      const g = it.groups.find(x => x.column === it.sort!.by);
      L.push(`result = result.sort_values(${pyText(g ? groupName(g) : it.sort.by)}, ascending=${it.sort.desc ? 'False' : 'True'})`);
      steps.push(`sort_values orders by ${it.sort.by}, ${it.sort.desc ? 'highest first' : 'lowest first'}.`);
    }
    if (it.limit && it.groups.length) { L.push(`result = result.head(${it.limit})`); steps.push(`head keeps the first ${it.limit}.`); }
  }
  L.push('', '# meebi.set_table("Result", result)  # remove the # to put the result on its own sheet', 'result');
  steps.push('The last line shows result below the editor; "Run and load to a sheet" keeps it as a table.');
  return { code: L.join('\n'), steps };
}

export function writeData(lang: CodeLang, it: DataIntent): Written {
  return lang === 'dax' ? daxFor(it) : lang === 'sql' ? sqlFor(it) : lang === 'm' ? mFor(it) : pyFor(it);
}
