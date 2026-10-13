// Quick measures (like Power BI's), what-if parameters, and measures written
// from a plain English description. Everything here produces DAX text that
// the data model evaluates.

import type { Model } from './model';
import type { Table } from './types';
import { bigColumnTotals } from './bigStats';

export interface QuickInputs {
  /** The value being calculated, e.g. [Total Sales] or SUM(Sales[Revenue]). */
  base: string;
  /** A second value for ratios and differences. */
  base2?: string;
  /** A category column, e.g. Customers[Region]. */
  category?: string;
  /** A date column, e.g. Sales[Date]. */
  date?: string;
  /** A filter value for the category column. */
  value?: string;
  /** A count: months for rolling averages, N for top N. */
  n?: number;
}

export type QuickNeed = 'base2' | 'category' | 'date' | 'value' | 'n';

export interface QuickMeasure {
  id: string;
  group: 'Per category' | 'Filters' | 'Time intelligence' | 'Totals' | 'Maths' | 'Text';
  label: string;
  needs: QuickNeed[];
  format?: 'percent' | 'whole';
  make(p: QuickInputs): string;
}

/** Inside an iterator a plain aggregation needs CALCULATE to follow the row; a measure does that by itself. */
const cx = (b?: string) => (b && !/^\[[^\]]+\]$/.test(b.trim()) ? `CALCULATE(${b})` : b ?? '');
const q = (s: string) => `"${s.replace(/"/g, '""')}"`;
const lit = (s: string) => (s !== '' && !isNaN(Number(s)) ? s : q(s));

export const QUICK_MEASURES: QuickMeasure[] = [
  { id: 'avgPer', group: 'Per category', label: 'Average per category', needs: ['category'], make: p => `AVERAGEX(VALUES(${p.category}), ${cx(p.base)})` },
  { id: 'varPer', group: 'Per category', label: 'Variance per category', needs: ['category'], make: p => `VAR avg = AVERAGEX(VALUES(${p.category}), ${cx(p.base)})\nRETURN AVERAGEX(VALUES(${p.category}), (${cx(p.base)} - avg) ^ 2)` },
  { id: 'maxPer', group: 'Per category', label: 'Highest value per category', needs: ['category'], make: p => `MAXX(VALUES(${p.category}), ${cx(p.base)})` },
  { id: 'minPer', group: 'Per category', label: 'Lowest value per category', needs: ['category'], make: p => `MINX(VALUES(${p.category}), ${cx(p.base)})` },
  { id: 'wavgPer', group: 'Per category', label: 'Weighted average per category', needs: ['category', 'base2'], make: p => `DIVIDE(SUMX(VALUES(${p.category}), ${cx(p.base)} * ${cx(p.base2)}), SUMX(VALUES(${p.category}), ${cx(p.base2)}))` },
  { id: 'rank', group: 'Per category', label: 'Rank by value', needs: ['category'], format: 'whole', make: p => `IF(HASONEVALUE(${p.category}), RANKX(ALL(${p.category}), ${cx(p.base)}), BLANK())` },
  { id: 'topN', group: 'Per category', label: 'Total of the top N', needs: ['category', 'n'], make: p => `SUMX(TOPN(${p.n ?? 5}, VALUES(${p.category}), ${cx(p.base)}), ${cx(p.base)})` },

  { id: 'filtered', group: 'Filters', label: 'Filtered value', needs: ['category', 'value'], make: p => `CALCULATE(${p.base}, ${p.category} = ${lit(p.value ?? '')})` },
  { id: 'diffFiltered', group: 'Filters', label: 'Difference from filtered value', needs: ['category', 'value'], make: p => `VAR target = CALCULATE(${p.base}, ${p.category} = ${lit(p.value ?? '')})\nRETURN IF(ISBLANK(target), BLANK(), ${p.base} - target)` },
  { id: 'pctFiltered', group: 'Filters', label: '% difference from filtered value', needs: ['category', 'value'], format: 'percent', make: p => `VAR target = CALCULATE(${p.base}, ${p.category} = ${lit(p.value ?? '')})\nRETURN DIVIDE(${p.base} - target, target)` },
  { id: 'newCustomers', group: 'Filters', label: 'Value from new customers', needs: ['category', 'date'], make: p => `VAR firstDay = MIN(${p.date})\nRETURN CALCULATE(${p.base}, FILTER(VALUES(${p.category}), CALCULATE(MIN(${p.date}), ALL(${p.date})) >= firstDay))` },

  { id: 'ytd', group: 'Time intelligence', label: 'Year to date total', needs: ['date'], make: p => `TOTALYTD(${p.base}, ${p.date})` },
  { id: 'qtd', group: 'Time intelligence', label: 'Quarter to date total', needs: ['date'], make: p => `TOTALQTD(${p.base}, ${p.date})` },
  { id: 'mtd', group: 'Time intelligence', label: 'Month to date total', needs: ['date'], make: p => `TOTALMTD(${p.base}, ${p.date})` },
  { id: 'lastYear', group: 'Time intelligence', label: 'Same period last year', needs: ['date'], make: p => `CALCULATE(${p.base}, SAMEPERIODLASTYEAR(${p.date}))` },
  { id: 'yoy', group: 'Time intelligence', label: 'Year over year change', needs: ['date'], format: 'percent', make: p => change(p, 'YEAR') },
  { id: 'qoq', group: 'Time intelligence', label: 'Quarter over quarter change', needs: ['date'], format: 'percent', make: p => change(p, 'QUARTER') },
  { id: 'mom', group: 'Time intelligence', label: 'Month over month change', needs: ['date'], format: 'percent', make: p => change(p, 'MONTH') },
  { id: 'rolling', group: 'Time intelligence', label: 'Rolling average (months)', needs: ['date', 'n'], make: p => `DIVIDE(CALCULATE(${p.base}, DATESINPERIOD(${p.date}, MAX(${p.date}), -${p.n ?? 3}, MONTH)), ${p.n ?? 3})` },

  { id: 'running', group: 'Totals', label: 'Running total', needs: ['date'], make: p => `CALCULATE(${p.base}, FILTER(ALL(${p.date}), ${p.date} <= MAX(${p.date})))` },
  { id: 'pctTotal', group: 'Totals', label: '% of grand total', needs: [], format: 'percent', make: p => `DIVIDE(${p.base}, CALCULATE(${p.base}, ALL()))` },
  { id: 'pctCategory', group: 'Totals', label: '% of category total', needs: ['category'], format: 'percent', make: p => `DIVIDE(${p.base}, CALCULATE(${p.base}, ALLSELECTED(${p.category})))` },
  { id: 'totalCategory', group: 'Totals', label: 'Total for category (filters not applied)', needs: ['category'], make: p => `CALCULATE(${p.base}, ALL(${p.category}))` },

  { id: 'add', group: 'Maths', label: 'Addition', needs: ['base2'], make: p => `${p.base} + ${p.base2}` },
  { id: 'sub', group: 'Maths', label: 'Subtraction', needs: ['base2'], make: p => `${p.base} - ${p.base2}` },
  { id: 'mul', group: 'Maths', label: 'Multiplication', needs: ['base2'], make: p => `${p.base} * ${p.base2}` },
  { id: 'div', group: 'Maths', label: 'Division', needs: ['base2'], make: p => `DIVIDE(${p.base}, ${p.base2})` },
  { id: 'pctDiff', group: 'Maths', label: 'Percentage difference', needs: ['base2'], format: 'percent', make: p => `DIVIDE(${p.base} - ${p.base2}, ${p.base2})` },
  { id: 'corr', group: 'Maths', label: 'Correlation coefficient', needs: ['category', 'base2'], make: p => correlation(p) },

  { id: 'stars', group: 'Text', label: 'Star rating (out of 5)', needs: [], make: p => `VAR score = ROUND(${p.base}, 0)\nRETURN REPT("★", MIN(score, 5)) & REPT("☆", 5 - MIN(score, 5))` },
  { id: 'list', group: 'Text', label: 'List of values', needs: ['category'], make: p => `CONCATENATEX(VALUES(${p.category}), ${p.category}, ", ", ${p.category}, ASC)` },
];

function change(p: QuickInputs, unit: string): string {
  return `VAR before = CALCULATE(${p.base}, DATEADD(${p.date}, -1, ${unit}))\nRETURN DIVIDE(${p.base} - before, before)`;
}

function correlation(p: QuickInputs): string {
  const v = `VALUES(${p.category})`;
  return [
    `VAR cnt = COUNTROWS(${v})`,
    `VAR sumx = SUMX(${v}, ${cx(p.base)})`,
    `VAR sumy = SUMX(${v}, ${cx(p.base2)})`,
    `VAR sumxy = SUMX(${v}, ${cx(p.base)} * ${cx(p.base2)})`,
    `VAR sqx = SUMX(${v}, ${cx(p.base)} ^ 2)`,
    `VAR sqy = SUMX(${v}, ${cx(p.base2)} ^ 2)`,
    `RETURN DIVIDE(cnt * sumxy - sumx * sumy, SQRT(cnt * sqx - sumx ^ 2) * SQRT(cnt * sqy - sumy ^ 2))`,
  ].join('\n');
}

/** Table reference as DAX writes it ('Sales Data' needs quotes). */
export function tableRef(name: string): string {
  return /^[A-Za-z_][A-Za-z0-9_.]*$/.test(name) ? name : `'${name.replace(/'/g, "''")}'`;
}
export const colRef = (table: string, column: string) => `${tableRef(table)}[${column.replace(/]/g, ']]')}]`;

// ── What-if parameters ────────────────────────────────────────────────────

export interface WhatIf { name: string; min: number; max: number; step: number; value: number }

/** The parameter table (one column of values) and the measure that reads the chosen value. */
export function whatIfParts(p: WhatIf): { grid: (number | string)[][]; measureName: string; formula: (tableName: string) => string; error?: string } {
  const measureName = `${p.name} Value`;
  const formula = (t: string) => `SELECTEDVALUE(${colRef(t, p.name)}, ${p.value})`;
  if (!(p.step > 0)) return { grid: [], measureName, formula, error: 'The increment must be more than 0.' };
  if (p.max < p.min) return { grid: [], measureName, formula, error: 'The maximum must be at least the minimum.' };
  const count = Math.floor((p.max - p.min) / p.step + 1e-9) + 1;
  if (count > 1000) return { grid: [], measureName, formula, error: `That makes ${count} values. Use a larger increment (1,000 values at most).` };
  const grid: (number | string)[][] = [[p.name]];
  for (let i = 0; i < count; i++) grid.push([parseFloat((p.min + i * p.step).toPrecision(12))]);
  return { grid, measureName, formula };
}

// ── Measures from plain English ──────────────────────────────────────────

export interface EnglishMeasure { name: string; formula: string; format?: 'percent' | 'whole'; explain: string }

interface ColHit { table: Table; column: string; type: string; at: number; len: number }

const NUMBER_WORDS: Record<string, number> = { one: 1, two: 2, three: 3, four: 4, five: 5, six: 6, seven: 7, eight: 8, nine: 9, ten: 10, twelve: 12, twenty: 20 };

const norm = (s: string) => s.toLowerCase().replace(/["“”]/g, ' ').replace(/[_\-]+/g, ' ').replace(/\s+/g, ' ').trim();
const title = (s: string) => s.replace(/\s+/g, ' ').trim().replace(/(^|\s)\S/g, m => m.toUpperCase()).replace(/ (By|For|Of|And|Per|Vs|In) /g, m => m.toLowerCase());

/** Find every column and measure named in the text (longest names first). */
function findNames(model: Model, text: string) {
  const t = ' ' + norm(text) + ' ';
  const cols: ColHit[] = [];
  for (const table of model.wb.tables) {
    const ds = model.dataset(table.id);
    if (!ds) continue;
    ds.headers.forEach((h, i) => {
      const n = norm(h);
      if (!n) return;
      for (const form of new Set([n, n.endsWith('s') ? n.slice(0, -1) : n + 's'])) {
        const at = t.indexOf(' ' + form + ' ');
        if (at >= 0) { cols.push({ table, column: h, type: ds.types[i], at, len: form.length }); break; }
      }
    });
  }
  const measures = model.wb.measures
    .map(m => ({ m, at: t.indexOf(' ' + norm(m.name) + ' '), len: norm(m.name).length }))
    .filter(x => x.at >= 0)
    .sort((a, b) => b.len - a.len);
  // drop columns hidden inside a longer column or measure name
  const spans = [...measures.map(x => [x.at, x.at + x.len]), ...cols.map(c => [c.at, c.at + c.len])];
  const covered = (c: ColHit) => spans.some(([a, b]) => a <= c.at && c.at + c.len <= b && b - a > c.len);
  return { cols: cols.filter(c => !covered(c)).sort((a, b) => b.len - a.len), measures, text: t };
}

export function dateColumnFor(model: Model, table: Table): { table: Table; column: string } | undefined {
  const tables = [table, ...model.wb.tables.filter(x => x.id !== table.id && model.reachable(table.id).has(x.id))];
  for (const t of tables) {
    const ds = model.dataset(t.id);
    const i = ds?.types.findIndex(x => x === 'date') ?? -1;
    if (ds && i >= 0) return { table: t, column: ds.headers[i] };
  }
  return undefined;
}

/** A text column value mentioned in the sentence ("for the West region", "where product is Widget"). */
function findValue(model: Model, text: string, skip: Set<string>): { table: Table; column: string; value: string } | undefined {
  let best: { table: Table; column: string; value: string } | undefined;
  for (const table of model.wb.tables) {
    const ds = model.dataset(table.id);
    if (!ds || ds.rowCount > 200000) continue;
    ds.headers.forEach((h, i) => {
      if (ds.types[i] !== 'text' || skip.has(table.id + '|' + h)) return;
      const seen = new Set<string>();
      // a big table's sheet holds a preview: its values over every row, when known
      for (const v of (table.big && bigColumnTotals(table, h)?.values?.map(x => x.label)) || ds.cols[i]) {
        if (typeof v !== 'string' || v.length < 2) continue;
        const n = norm(v);
        if (seen.has(n)) continue;
        seen.add(n);
        if (seen.size > 2000) break;
        if (text.includes(' ' + n + ' ') && (!best || n.length > best.value.length)) best = { table, column: h, value: v.trim() };
      }
    });
  }
  return best;
}

/**
 * Turn a sentence like "sales year to date", "revenue last year", "rank customers by revenue",
 * "average order value per region" or "units for the West region" into a DAX measure.
 */
export function measureFromEnglish(model: Model, sentence: string): EnglishMeasure | null {
  const raw = sentence.trim().replace(/[?.!]+$/, '');
  if (!raw) return null;
  const { cols, measures, text } = findNames(model, raw);
  const has = (re: RegExp) => re.test(text);
  const numberIn = (re: RegExp) => {
    const m = re.exec(text);
    if (!m) return undefined;
    const w = m[1];
    return /^\d+$/.test(w) ? Number(w) : NUMBER_WORDS[w];
  };

  // what is being counted or added up
  const numeric = cols.filter(c => c.type === 'number');
  const counts = has(/\b(how many|number of|count of|count)\b/);
  const distinct = has(/\b(distinct|unique|different)\b/);
  let base = '', baseLabel = '', baseTable: Table | undefined;
  let format: EnglishMeasure['format'];
  // "rank customers by revenue": the value is what follows "by"
  const byAt = text.indexOf(' by ');
  const afterBy = (x: { at: number }) => byAt >= 0 && x.at > byAt;
  const pickMeasure = measures.find(afterBy) ?? measures[0];
  const pickNumeric = numeric.find(afterBy) ?? numeric[0];
  if (pickMeasure && !(distinct && cols.length)) {
    base = `[${pickMeasure.m.name}]`; baseLabel = pickMeasure.m.name;
    baseTable = model.table(pickMeasure.m.tableId);
  } else if (distinct && cols.length) {
    const c = cols[0];
    base = `DISTINCTCOUNT(${colRef(c.table.name, c.column)})`; baseLabel = `Distinct ${c.column}`; baseTable = c.table; format = 'whole';
  } else if (pickNumeric && !(counts && !has(/\b(total|sum)\b/) && !numeric.some(afterBy))) {
    const c = pickNumeric;
    const agg = has(/\b(average|avg|mean|typical)\b/) && !has(/\bper\b/) ? 'AVERAGE'
      : has(/\b(max|maximum|highest|biggest|largest|top value|most)\b/) && !has(/\btop \w+ \w+/) ? 'MAX'
      : has(/\b(min|minimum|lowest|smallest|least)\b/) ? 'MIN'
      : has(/\bmedian\b/) ? 'MEDIAN'
      : counts ? 'COUNT' : 'SUM';
    const word = { SUM: 'Total', AVERAGE: 'Average', MAX: 'Highest', MIN: 'Lowest', MEDIAN: 'Median', COUNT: 'Count of' }[agg];
    base = `${agg}(${colRef(c.table.name, c.column)})`; baseLabel = `${word} ${c.column}`; baseTable = c.table;
    if (agg === 'COUNT') format = 'whole';
  } else if (counts || has(/\b(rows|records|orders|transactions|lines)\b/)) {
    const table = cols[0]?.table ?? model.wb.tables.find(t => text.includes(' ' + norm(t.name))) ?? model.wb.tables[0];
    if (!table) return null;
    if (cols[0] && cols[0].type === 'text' && !has(/\b(rows|records)\b/)) {
      base = `DISTINCTCOUNT(${colRef(table.name, cols[0].column)})`; baseLabel = `Number of ${cols[0].column}`;
    } else { base = `COUNTROWS(${tableRef(table.name)})`; baseLabel = `${table.name} rows`; }
    baseTable = table; format = 'whole';
  }
  if (!base || !baseTable) return null;

  let category: { table: Table; column: string } | undefined = cols.find(c => c.type !== 'number' && c.type !== 'date' && !base.includes(`[${c.column}]`));
  if (!category) {
    // "rank customers by revenue": a table named in the sentence stands for its first text column
    const named = model.wb.tables.find(t => t.id !== baseTable!.id && [norm(t.name), norm(t.name).replace(/s$/, '')].some(n => text.includes(' ' + n + ' ') || text.includes(' ' + n + 's ')));
    const ds = named && model.dataset(named.id);
    const i = ds ? ds.types.findIndex(x => x === 'text') : -1;
    if (named && ds && i >= 0) category = { table: named, column: ds.headers[i] };
  }
  const date = cols.find(c => c.type === 'date') ?? dateColumnFor(model, baseTable);
  const dateRef = date ? colRef(date.table.name, date.column) : undefined;
  const catRef = category ? colRef(category.table.name, category.column) : undefined;
  const p: QuickInputs = { base, date: dateRef, category: catRef };
  const use = (id: string, extra: Partial<QuickInputs> = {}) => {
    const qm = QUICK_MEASURES.find(x => x.id === id)!;
    if (qm.needs.includes('date') && !dateRef) return null;
    if (qm.needs.includes('category') && !(extra.category ?? catRef)) return null;
    return { formula: qm.make({ ...p, ...extra }), format: qm.format ?? format, label: qm.label };
  };

  let made: { formula: string; format?: EnglishMeasure['format']; label: string } | null = null;
  let name = '';
  const n = numberIn(/\b(\d+|one|two|three|four|five|six|seven|eight|nine|ten|twelve|twenty)\b/);
  if (has(/\b(year to date|ytd|so far this year)\b/)) { made = use('ytd'); name = `${baseLabel} YTD`; }
  else if (has(/\b(quarter to date|qtd)\b/)) { made = use('qtd'); name = `${baseLabel} QTD`; }
  else if (has(/\b(month to date|mtd)\b/)) { made = use('mtd'); name = `${baseLabel} MTD`; }
  else if (has(/\b(year over year|yoy|vs last year|versus last year|compared to last year|growth|change from last year|annual change)\b/)) { made = use('yoy'); name = `${baseLabel} YoY %`; }
  else if (has(/\b(month over month|mom|vs last month|versus last month|monthly change|monthly growth)\b/)) { made = use('mom'); name = `${baseLabel} MoM %`; }
  else if (has(/\b(quarter over quarter|qoq|vs last quarter|quarterly change|quarterly growth)\b/)) { made = use('qoq'); name = `${baseLabel} QoQ %`; }
  else if (has(/\b(last year|previous year|prior year|same period last year|a year ago)\b/)) { made = use('lastYear'); name = `${baseLabel} Last Year`; }
  else if (has(/\b(running total|cumulative|running sum|to date total)\b/)) { made = use('running'); name = `${baseLabel} Running Total`; }
  else if (has(/\b(rolling|moving)\b/)) { made = use('rolling', { n: n ?? 3 }); name = `${baseLabel} ${n ?? 3} Month Rolling Average`; }
  else if (has(/\b(rank|ranking|position)\b/)) { made = use('rank'); name = `${baseLabel} Rank${category ? ' by ' + category.column : ''}`; }
  else if (has(/\btop\b/) && category) { made = use('topN', { n: n ?? 5 }); name = `${baseLabel} Top ${n ?? 5} ${category.column}`; }
  else if (has(/(%|\bpercent|\bshare\b|\bproportion\b|\bportion\b)/)) {
    made = category && has(/\b(of (the )?(category|group)|within)\b/) ? use('pctCategory') : use('pctTotal');
    name = `${baseLabel} % of Total`;
  } else if (has(/\b(list|names of|which)\b/) && category) { made = use('list'); name = `List of ${category.column}`; }
  else if (has(/\b(per|each|by|for every)\b/) && category && has(/\b(average|avg|mean|typical)\b/)) { made = use('avgPer'); name = `Average ${baseLabel} per ${category.column}`; }
  else if (has(/\b(per|each|by|for every)\b/) && category && has(/\b(max|maximum|highest|biggest|largest|best)\b/)) { made = use('maxPer'); name = `Highest ${baseLabel} per ${category.column}`; }
  else if (has(/\b(per|each|by|for every)\b/) && category && has(/\b(min|minimum|lowest|smallest|worst)\b/)) { made = use('minPer'); name = `Lowest ${baseLabel} per ${category.column}`; }
  else if (has(/\b(star|stars|rating)\b/)) { made = use('stars'); name = `${baseLabel} Stars`; }

  // conditions: "for the West region", "where product is Widget", "with units over 5"
  const conds: string[] = [];
  const condNames: string[] = [];
  const skip = new Set<string>();
  const cmp = /\b([a-z][a-z0-9 ]*?) (?:is |are |of )?(over|above|more than|greater than|at least|under|below|less than|at most|fewer than|equal to|equals) (-?\d+(?:\.\d+)?)\b/g;
  for (let m; (m = cmp.exec(text));) {
    const words = m[1].split(' ');
    const phrase = words.join(' ');
    const col = numeric.find(c => { const n = norm(c.column); return [n, n + 's', n.replace(/s$/, '')].some(x => phrase === x || phrase.endsWith(' ' + x)); });
    if (!col) continue;
    const op = /over|above|more|greater/.test(m[2]) ? '>' : /at least/.test(m[2]) ? '>=' : /under|below|less|fewer/.test(m[2]) ? '<' : /at most/.test(m[2]) ? '<=' : '=';
    conds.push(`${colRef(col.table.name, col.column)} ${op} ${m[3]}`);
    condNames.push(`${col.column} ${op} ${m[3]}`);
    skip.add(col.table.id + '|' + col.column);
  }
  const val = findValue(model, text, skip);
  if (val && !(made && made.label === 'List of values')) {
    conds.push(`${colRef(val.table.name, val.column)} = ${q(val.value)}`);
    condNames.push(val.value);
  }

  let formula = made?.formula ?? base;
  if (!made) name = baseLabel;
  if (conds.length) {
    formula = /^VAR /.test(formula) ? `CALCULATE(\n${formula},\n${conds.join(', ')})` : `CALCULATE(${formula}, ${conds.join(', ')})`;
    name += ' for ' + condNames.join(' and ');
  }
  if (!made && !conds.length && base === `[${pickMeasure?.m.name}]`) return null; // nothing new to make
  const explain = made ? `${made.label} of ${baseLabel}` : baseLabel;
  return { name: title(name).replace(/\bYtd\b/, 'YTD').replace(/\bQtd\b/, 'QTD').replace(/\bMtd\b/, 'MTD').replace(/\bYoy\b/, 'YoY').replace(/\bMom\b/, 'MoM').replace(/\bQoq\b/, 'QoQ'), formula, format: made?.format ?? format, explain: explain + (condNames.length ? ` for ${condNames.join(' and ')}` : '') };
}
