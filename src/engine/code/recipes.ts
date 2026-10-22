// Everyday data tasks asked in any words ("make a python code to remove duplicates",
// "dax for running total of sales", "sql to rank customers by profit"), written in
// DAX, Power Query (M), SQL and Python from the columns of the loaded data. Each
// task picks its columns from what the ask names, and falls back to the columns
// that fit (a date for a running total, a number to add up, a category to group).
// Every writer also says, step by step, what its code does.

import type { Model } from '../model';
import type { Value } from '../types';
import { serialToParts } from '../values';
import { daxCol, daxTableName, daxText, mField, mName, mText, pyText, sqlId, sqlText, num as fmtNum, type CodeLang } from './common';

export interface RCol { name: string; type: string }
/** What a task is written against: one table, the columns that fit each role, and numbers read from the ask. */
export interface RCtx {
  text: string;
  table: string;
  cols: RCol[];
  /** columns the ask names, in the order it names them */
  said: string[];
  nums: string[]; dates: string[]; cats: string[]; texts: string[];
  num?: string; num2?: string; date?: string; cat?: string; cat2?: string;
  /** a count from the ask ("top 3", "last 30 days", "3-month") */
  n?: number;
  values: (col: string) => Value[];
  other?: { table: string; key: string; cols: string[] };
  /** columns the ask names that live in another table */
  elsewhere?: { column: string; table: string }[];
}
export interface RWritten { code: string; steps: string[] }
export interface Recipe {
  id: string;
  /** a short name for the task, used as the title and in "Take it further" */
  name: string;
  /** how strongly the ask reads as this task (0 = not at all) */
  match: (t: string, c: RCtx | null) => number;
  /** what it needs from the data; missing roles mean it is written but cannot run as is */
  needs: ('num' | 'date' | 'cat' | 'cat2' | 'num2' | 'text' | 'other')[];
  /** one line on what it does, with the columns it picked */
  said: (c: RCtx) => string;
  write: (lang: CodeLang, c: RCtx) => RWritten;
  checks?: (c: RCtx, lang: CodeLang) => string[];
  /** false when the code reads a file or makes a table that is not in the workbook */
  runs?: boolean;
}

// ── small writers ─────────────────────────────────────────────────────────

const T = (c: RCtx) => daxTableName(c.table);
const C = (c: RCtx, col: string) => daxCol(c.table, col);
const Q = (s: string) => sqlId(s);
const F = (c: RCtx) => sqlId(c.table);
const P = (s: string) => pyText(s);
const pyHead = (c: RCtx, extra: string[] = []) => ['import pandas as pd', ...extra, '', `df = meebi.table(${P(c.table)})`];
const pyTail = ['', '# meebi.set_table("Result", result)  # remove the # to put the result on its own sheet', 'result'];
const pcol = (col: string) => `df[${P(col)}]`;
/** Power Query steps written as let … in, with each step name quoted when it needs it. */
function mLet(steps: [string, string][]): string {
  const body = steps.map(([n, e], i) => `    ${mName(n)} = ${e.replace(/\n/g, '\n    ')}${i < steps.length - 1 ? ',' : ''}`).join('\n');
  return `let\n${body}\nin\n    ${mName(steps[steps.length - 1][0])}`;
}
const mSource = (c: RCtx): [string, string] => ['Source', `Excel.CurrentWorkbook(){[Name = ${mText(c.table)}]}[Content]`];
const mRec = (col: string) => (/^#/.test(mField(col)) ? `[${mField(col)}]` : `[${col}]`);
const mList = (xs: string[]) => `{${xs.map(mText).join(', ')}}`;
const daxMonth = (c: RCtx) => `FORMAT(${C(c, c.date!)}, "yyyy-mm")`;
const daxMonthNo = (c: RCtx) => `YEAR(${C(c, c.date!)}) * 12 + MONTH(${C(c, c.date!)})`;
const sqlMonth = (c: RCtx) => `strftime(${Q(c.date!)}, '%Y-%m')`;
const sqlMonthNo = (c: RCtx) => `(year(${Q(c.date!)}) * 12 + month(${Q(c.date!)}))`;
const mMonth = (c: RCtx) => `Date.ToText(Date.From(${mRec(c.date!)}), "yyyy-MM")`;
const mMonthNo = (c: RCtx) => `Date.Year(Date.From(${mRec(c.date!)})) * 12 + Date.Month(Date.From(${mRec(c.date!)}))`;
const pyDate = (c: RCtx) => `pd.to_datetime(${pcol(c.date!)})`;
const lit = (v: string | number) => (typeof v === 'number' ? String(v) : daxText(v));
const sqlLit = (v: string | number) => (typeof v === 'number' ? String(v) : sqlText(v));
const pyLit = (v: string | number) => (typeof v === 'number' ? String(v) : P(v));
const mLit = (v: string | number) => (typeof v === 'number' ? String(v) : mText(v));
const words = (xs: string[]) => (xs.length <= 1 ? xs.join('') : `${xs.slice(0, -1).join(', ')} and ${xs[xs.length - 1]}`);
const isoOf = (serial: number) => { const p = serialToParts(serial); return { y: p.y, m: p.m, d: p.d, iso: `${p.y}-${String(p.m).padStart(2, '0')}-${String(p.d).padStart(2, '0')}` }; };
const numsOf = (c: RCtx, col: string) => c.values(col).filter((v): v is number => typeof v === 'number' && Number.isFinite(v));

/** A value's quantile in the data (for bands when the ask gives no limits). */
function quantile(xs: number[], p: number): number {
  if (!xs.length) return 0;
  const s = [...xs].sort((a, b) => a - b);
  const i = (s.length - 1) * p, lo = Math.floor(i), hi = Math.ceil(i);
  return s[lo] + (s[hi] - s[lo]) * (i - lo);
}
const nice = (x: number) => { if (!Number.isFinite(x) || x === 0) return 0; const k = 10 ** Math.max(0, Math.floor(Math.log10(Math.abs(x))) - 1); return Math.round(x / k) * k; };

// period words: "month on month" vs "year on year"
const monthly = (t: string) => /\b(month|monthly|mom|m-o-m|months)\b/.test(t) && !/\b(yoy|year[- ]?(over|on)[- ]?year)\b/.test(t);

// ── the tasks ─────────────────────────────────────────────────────────────

const R: Recipe[] = [];

// Running total
R.push({
  id: 'running', name: 'Running total by month', needs: ['date', 'num'],
  match: t => (/\b(running|cumulative|cumul|cum\.?|accumulated|rolling sum)\s*(total|sum|count|amount)?\b|\bcumsum\b|\brunning\b/.test(t) && !/\b(average|avg|mean)\b/.test(t) ? 9 : 0),
  said: c => `A running total of ${c.num} month by month${partOf(c) ? `, restarting for each ${partOf(c)}` : ''}, using ${c.date} for the months.`,
  write: (lang, c) => {
    const v = c.num!, run = `Running ${v}`, part = partOf(c);
    if (part) {
      if (lang === 'dax') return {
        code: [
          `// ${run} for each ${part}: each month's ${v}, and the total of that ${part}'s months up to it`,
          'EVALUATE',
          'ADDCOLUMNS(',
          `    DISTINCT(SELECTCOLUMNS(${T(c)}, ${daxText(part)}, ${C(c, part)}, "Month", ${daxMonth(c)})),`,
          `    ${daxText(v)}, VAR p = [${part}] VAR m = [Month] RETURN CALCULATE(SUM(${C(c, v)}), FILTER(ALL(${T(c)}), ${C(c, part)} = p && ${daxMonth(c)} = m)),`,
          `    ${daxText(run)}, VAR p = [${part}] VAR m = [Month] RETURN CALCULATE(SUM(${C(c, v)}), FILTER(ALL(${T(c)}), ${C(c, part)} = p && ${daxMonth(c)} <= m))`,
          ')',
          `ORDER BY [${part}], [Month]`,
        ].join('\n'),
        steps: [`One row per ${part} and month.`, `VAR p and VAR m hold the row's ${part} and month; the first CALCULATE adds up that month, the second every month up to it, for the same ${part} only.`, `ALL(${c.table}) clears the filters so the earlier months are counted.`],
      };
      if (lang === 'sql') return {
        code: ['SELECT', `  ${Q(part)}, month, ${Q(v)},`, `  SUM(${Q(v)}) OVER (PARTITION BY ${Q(part)} ORDER BY month) AS ${Q(run)}`, 'FROM (', `  SELECT ${Q(part)}, ${sqlMonth(c)} AS month, SUM(${Q(v)}) AS ${Q(v)}`, `  FROM ${F(c)}`, '  GROUP BY 1, 2', ') AS m', `ORDER BY ${Q(part)}, month;`].join('\n'),
        steps: [`The inner query totals each ${part} and month.`, `PARTITION BY ${part} restarts the running SUM for each ${part}; ORDER BY month adds the months in order.`],
      };
      if (lang === 'm') return {
        code: mLet([
          mSource(c),
          ['Added Month', `Table.AddColumn(Source, "Month", each ${mMonth(c)}, type text)`],
          ['Grouped', `Table.Buffer(Table.Group(#"Added Month", {${mText(part)}, "Month"}, {{${mText(v)}, each List.Sum(${mRec(v)}), type number}}))`],
          ['Added Running', `Table.AddColumn(Grouped, ${mText(run)}, (row) => List.Sum(Table.SelectRows(Grouped, each ${mRec(part)} = Record.Field(row, ${mText(part)}) and [Month] <= row[Month])[${v}]), type number)`],
          ['Sorted', `Table.Sort(#"Added Running", {{${mText(part)}, Order.Ascending}, {"Month", Order.Ascending}})`],
        ]),
        steps: [`Grouped totals each ${part} and month.`, `Added Running adds up the rows of the same ${part} up to this month.`],
      };
      return {
        code: [...pyHead(c), `df["Month"] = ${pyDate(c)}.dt.to_period("M").astype(str)`, `result = df.groupby([${P(part)}, "Month"], as_index=False)[${P(v)}].sum().sort_values([${P(part)}, "Month"])`, `result[${P(run)}] = result.groupby(${P(part)})[${P(v)}].cumsum()`, ...pyTail].join('\n'),
        steps: [`groupby totals each ${part} and month.`, `groupby(${P(part)}).cumsum() adds up the months, starting again for each ${part}.`],
      };
    }
    if (lang === 'dax') return {
      code: [
        `// ${run}: each month's ${v}, and the total of every month up to it`,
        'EVALUATE',
        'ADDCOLUMNS(',
        `    DISTINCT(SELECTCOLUMNS(${T(c)}, "Month", ${daxMonth(c)})),`,
        `    ${daxText(v)}, VAR m = [Month] RETURN CALCULATE(SUM(${C(c, v)}), FILTER(ALL(${C(c, c.date!)}), ${daxMonth(c)} = m)),`,
        `    ${daxText(run)}, VAR m = [Month] RETURN CALCULATE(SUM(${C(c, v)}), FILTER(ALL(${C(c, c.date!)}), ${daxMonth(c)} <= m))`,
        ')',
        'ORDER BY [Month]',
      ].join('\n'),
      steps: [
        `SELECTCOLUMNS turns each ${c.date} into its month (YYYY-MM, so months sort in order) and DISTINCT keeps one row per month.`,
        `For each month, VAR m holds that month; the first CALCULATE adds up ${v} for dates in that month only.`,
        `The second CALCULATE uses <= m, so it adds up every month up to and including this one: the running total.`,
        'ALL removes any filter on the dates first, so slicers do not cut the earlier months out of the running total.',
        'As a measure for a visual, the usual form is CALCULATE(SUM(...), FILTER(ALL(Dates[Date]), Dates[Date] <= MAX(Dates[Date]))).',
      ],
    };
    if (lang === 'sql') return {
      code: [
        `-- ${run}: each month's ${v}, and the total of every month up to it`,
        'SELECT',
        '  month,',
        `  ${Q(v)},`,
        `  SUM(${Q(v)}) OVER (ORDER BY month) AS ${Q(run)}`,
        'FROM (',
        `  SELECT ${sqlMonth(c)} AS month, SUM(${Q(v)}) AS ${Q(v)}`,
        `  FROM ${F(c)}`,
        '  GROUP BY 1',
        ') AS m',
        'ORDER BY month;',
      ].join('\n'),
      steps: [
        `The inner query makes one row per month (strftime writes ${c.date} as YYYY-MM) with the month's ${v}.`,
        'SUM(...) OVER (ORDER BY month) is a window function: for each row it adds up that row and every row before it, so it is a running total without a self-join.',
        'Add PARTITION BY a column inside OVER(...) to restart the running total for each group, e.g. each year or each region.',
      ],
    };
    if (lang === 'm') return {
      code: mLet([
        mSource(c),
        ['Added Month', `Table.AddColumn(Source, "Month", each ${mMonth(c)}, type text)`],
        ['Grouped', `Table.Group(#"Added Month", {"Month"}, {{${mText(v)}, each List.Sum(${mRec(v)}), type number}})`],
        ['Sorted', 'Table.Sort(Grouped, {{"Month", Order.Ascending}})'],
        ['Buffered', 'Table.Buffer(Sorted)'],
        ['Added Index', 'Table.AddIndexColumn(Buffered, "Index", 1, 1, Int64.Type)'],
        ['Added Running', `Table.AddColumn(#"Added Index", ${mText(run)}, each List.Sum(List.FirstN(Buffered[${v}], [Index])), type number)`],
        ['Removed Index', 'Table.RemoveColumns(#"Added Running", {"Index"})'],
      ]),
      steps: [
        `Added Month writes each ${c.date} as YYYY-MM; Grouped makes one row per month with its ${v}.`,
        'Sorted puts the months in order and Table.Buffer keeps that order in memory, so the running total reads a fixed list.',
        `Added Index numbers the months 1, 2, 3…; Added Running adds up the first [Index] values of ${v}, which is the total so far.`,
        'Removed Index tidies the helper column away.',
      ],
    };
    return {
      code: [
        ...pyHead(c),
        `df["Month"] = ${pyDate(c)}.dt.to_period("M").astype(str)`,
        `result = df.groupby("Month", as_index=False)[${P(v)}].sum().sort_values("Month")`,
        `result[${P(run)}] = result[${P(v)}].cumsum()`,
        ...pyTail,
      ].join('\n'),
      steps: [
        `to_period("M") turns each ${c.date} into its month; groupby adds up ${v} per month.`,
        'cumsum() adds each month to the total of the months before it.',
        'For a running total inside each group, use result.groupby("Region")[...].cumsum() instead.',
      ],
    };
  },
  checks: c => [`Months with no rows do not appear; the running total carries on from the month before.`, `It runs over all of ${c.table}; filter first to run it for one part of the data.`],
});

function partOf(c: RCtx): string | undefined {
  return c.said.find(x => c.texts.includes(x) && new RegExp(`\\b(per|by|for each|for every|each|every|within|across)\\s+${x.toLowerCase().replace(/[.*+?^${}()|[\]\\]/g, '\\$&')}`).test(c.text));
}

// Moving average
R.push({
  id: 'moving', name: 'Moving average by month', needs: ['date', 'num'],
  match: t => (/\b(moving|rolling|trailing)\s*(\d+[- ]?(month|period)s?\s*)?(average|avg|mean)\b|\b(moving|rolling) (avg|average|mean)\b|\b\d+[- ]?month (moving|rolling)/.test(t) ? 10 : 0),
  said: c => `A ${c.n ?? 3}-month moving average of ${c.num}, from ${c.date}.`,
  write: (lang, c) => {
    const v = c.num!, k = c.n && c.n > 1 && c.n <= 24 ? c.n : 3, avg = `${k}-Month Average`;
    if (lang === 'dax') return {
      code: [
        `// ${avg} of ${v}: this month and the ${k - 1} before it, divided by ${k}`,
        'EVALUATE',
        'ADDCOLUMNS(',
        `    DISTINCT(SELECTCOLUMNS(${T(c)}, "Month", ${daxMonth(c)}, "MonthNo", ${daxMonthNo(c)})),`,
        `    ${daxText(v)}, VAR k = [MonthNo] RETURN CALCULATE(SUM(${C(c, v)}), FILTER(ALL(${C(c, c.date!)}), ${daxMonthNo(c)} = k)),`,
        `    ${daxText(avg)}, VAR k = [MonthNo] RETURN DIVIDE(CALCULATE(SUM(${C(c, v)}), FILTER(ALL(${C(c, c.date!)}), ${daxMonthNo(c)} <= k && ${daxMonthNo(c)} > k - ${k})), ${k})`,
        ')',
        'ORDER BY [MonthNo]',
      ].join('\n'),
      steps: [
        'Each month gets a MonthNo (year × 12 + month) so "the 2 months before" is simple arithmetic, even across a new year.',
        `${v} is the month's own total; ${avg} adds up the months from k − ${k - 1} to k and divides by ${k}.`,
        `A month with no rows counts as 0, so the average stays a true ${k}-month average.`,
      ],
    };
    if (lang === 'sql') return {
      code: [
        `-- ${avg} of ${v}: this month and the ${k - 1} before it, divided by ${k}`,
        'WITH m AS (',
        `  SELECT ${sqlMonth(c)} AS month, ${sqlMonthNo(c)} AS month_no, SUM(${Q(v)}) AS ${Q(v)}`,
        `  FROM ${F(c)}`,
        '  GROUP BY 1, 2',
        ')',
        'SELECT',
        `  month, ${Q(v)},`,
        `  SUM(${Q(v)}) OVER (ORDER BY month_no RANGE BETWEEN ${k - 1} PRECEDING AND CURRENT ROW) / ${k} AS ${Q(avg)}`,
        'FROM m',
        'ORDER BY month_no;',
      ].join('\n'),
      steps: [
        'm makes one row per month with a month number (year × 12 + month).',
        `RANGE BETWEEN ${k - 1} PRECEDING AND CURRENT ROW takes the months whose number is within ${k - 1} of this one (gaps count as 0), and / ${k} makes it the average.`,
        `ROWS BETWEEN instead of RANGE would take the ${k} rows before, skipping over months that have no data.`,
      ],
    };
    if (lang === 'm') return {
      code: mLet([
        mSource(c),
        ['Added Month', `Table.AddColumn(Source, "Month", each ${mMonth(c)}, type text)`],
        ['Added MonthNo', `Table.AddColumn(#"Added Month", "MonthNo", each ${mMonthNo(c)}, Int64.Type)`],
        ['Grouped', `Table.Buffer(Table.Group(#"Added MonthNo", {"Month", "MonthNo"}, {{${mText(v)}, each List.Sum(${mRec(v)}), type number}}))`],
        ['Added Average', `Table.AddColumn(Grouped, ${mText(avg)}, (row) => List.Sum(Table.SelectRows(Grouped, each [MonthNo] <= row[MonthNo] and [MonthNo] > row[MonthNo] - ${k})[${v}]) / ${k}, type number)`],
        ['Sorted', 'Table.Sort(#"Added Average", {{"MonthNo", Order.Ascending}})'],
      ]),
      steps: [
        'Added Month and Added MonthNo give each row its month and a month number (year × 12 + month).',
        `Grouped makes one row per month; Table.Buffer keeps it in memory because each row looks at the others.`,
        `Added Average picks the months within ${k - 1} of this one, adds up ${v} and divides by ${k}.`,
      ],
    };
    return {
      code: [
        ...pyHead(c),
        `d = ${pyDate(c)}`,
        'df["MonthNo"] = d.dt.year * 12 + d.dt.month',
        `m = df.groupby("MonthNo")[${P(v)}].sum()`,
        '# every month in the range, with 0 for months that have no rows',
        'm = m.reindex(range(m.index.min(), m.index.max() + 1), fill_value=0)',
        `result = m.to_frame(${P(v)})`,
        `result[${P(avg)}] = m.rolling(${k}, min_periods=1).sum() / ${k}`,
        'result["Month"] = [f"{(n - 1) // 12}-{(n - 1) % 12 + 1:02d}" for n in result.index]',
        `result = result.reset_index(drop=True)[["Month", ${P(v)}, ${P(avg)}]]`,
        ...pyTail,
      ].join('\n'),
      steps: [
        'MonthNo is year × 12 + month; groupby adds up the month totals.',
        'reindex fills in the months with no rows as 0, so the window is always calendar months.',
        `rolling(${k}).sum() / ${k} is the moving average; min_periods=1 lets the first months show a value too.`,
      ],
    };
  },
  checks: c => [`Change ${c.n ?? 3} to another number of months in the code, or ask "6-month moving average".`],
});

// Year to date
R.push({
  id: 'ytd', name: 'Year-to-date total', needs: ['date', 'num'],
  match: t => (/\b(ytd|year[- ]to[- ]date|fiscal ytd)\b/.test(t) ? 10 : 0),
  said: c => `${c.num} year to date: each month adds to the year's total, starting again each January (${c.date}).`,
  write: (lang, c) => {
    const v = c.num!, ytd = `${v} YTD`;
    if (lang === 'dax') return {
      code: [
        `// ${ytd}: the total from January up to each month, restarting every year`,
        'EVALUATE',
        'ADDCOLUMNS(',
        `    DISTINCT(SELECTCOLUMNS(${T(c)}, "Month", ${daxMonth(c)}, "Year", YEAR(${C(c, c.date!)}))),`,
        `    ${daxText(v)}, VAR m = [Month] RETURN CALCULATE(SUM(${C(c, v)}), FILTER(ALL(${C(c, c.date!)}), ${daxMonth(c)} = m)),`,
        `    ${daxText(ytd)}, VAR m = [Month] VAR y = [Year] RETURN CALCULATE(SUM(${C(c, v)}), FILTER(ALL(${C(c, c.date!)}), YEAR(${C(c, c.date!)}) = y && ${daxMonth(c)} <= m))`,
        ')',
        'ORDER BY [Month]',
      ].join('\n'),
      steps: [
        'One row per month, with its year beside it.',
        `${ytd} adds up ${v} for dates in the same year up to and including the month.`,
        'With a date table marked as such, the measure TOTALYTD(SUM(...), Dates[Date]) does the same; add a year-end date such as "30/6" for a fiscal year.',
      ],
    };
    if (lang === 'sql') return {
      code: [
        `-- ${ytd}: the total from January up to each month, restarting every year`,
        'SELECT',
        `  month, ${Q(v)},`,
        `  SUM(${Q(v)}) OVER (PARTITION BY yr ORDER BY month) AS ${Q(ytd)}`,
        'FROM (',
        `  SELECT year(${Q(c.date!)}) AS yr, ${sqlMonth(c)} AS month, SUM(${Q(v)}) AS ${Q(v)}`,
        `  FROM ${F(c)}`,
        '  GROUP BY 1, 2',
        ') AS m',
        'ORDER BY month;',
      ].join('\n'),
      steps: ['The inner query totals each month and keeps its year.', 'PARTITION BY yr restarts the running SUM every year; ORDER BY month adds the months in order.'],
    };
    if (lang === 'm') return {
      code: mLet([
        mSource(c),
        ['Added Month', `Table.AddColumn(Source, "Month", each ${mMonth(c)}, type text)`],
        ['Added Year', `Table.AddColumn(#"Added Month", "Year", each Date.Year(Date.From(${mRec(c.date!)})), Int64.Type)`],
        ['Grouped', `Table.Buffer(Table.Group(#"Added Year", {"Year", "Month"}, {{${mText(v)}, each List.Sum(${mRec(v)}), type number}}))`],
        ['Added YTD', `Table.AddColumn(Grouped, ${mText(ytd)}, (row) => List.Sum(Table.SelectRows(Grouped, each [Year] = row[Year] and [Month] <= row[Month])[${v}]), type number)`],
        ['Sorted', 'Table.Sort(#"Added YTD", {{"Month", Order.Ascending}})'],
      ]),
      steps: ['Each row gets its month and year; Grouped totals each month.', `Added YTD adds up the months of the same year up to this one.`],
    };
    return {
      code: [
        ...pyHead(c),
        `d = ${pyDate(c)}`,
        'df["Year"] = d.dt.year',
        'df["Month"] = d.dt.to_period("M").astype(str)',
        `result = df.groupby(["Year", "Month"], as_index=False)[${P(v)}].sum().sort_values("Month")`,
        `result[${P(ytd)}] = result.groupby("Year")[${P(v)}].cumsum()`,
        ...pyTail,
      ].join('\n'),
      steps: ['groupby totals each month with its year.', 'groupby("Year").cumsum() adds up the months, starting again each year.'],
    };
  },
  checks: () => ['Year to date here uses calendar years; for a fiscal year, change the year column to the fiscal year.'],
});

// Growth: year on year, or month on month
R.push({
  id: 'growth', name: 'Growth vs the period before', needs: ['date', 'num'],
  match: t => (/\b(yoy|y-o-y|mom|m-o-m|year[- ]?(over|on|vs)[- ]?year|month[- ]?(over|on|vs)[- ]?month|growth|grew|growing|vs\.? (last|previous|prior) (year|month)|compared? (to|with) (last|previous|prior) (year|month)|previous (year|month)|prior (year|month)|last year|change from|percent change|% change|increase over)\b/.test(t) ? 8 : 0),
  said: c => `${c.num} ${monthly(c.text) ? 'month on month' : 'year on year'}: each ${monthly(c.text) ? 'month' : 'year'} beside the one before, with the change and the growth %.`,
  write: (lang, c) => {
    const v = c.num!, byMonth = monthly(c.text), per = byMonth ? 'Month' : 'Year', prev = `Previous ${per}`;
    const keyDax = byMonth ? daxMonthNo(c) : `YEAR(${C(c, c.date!)})`;
    if (lang === 'dax') return {
      code: [
        `// ${v} ${byMonth ? 'month on month' : 'year on year'}`,
        'EVALUATE',
        'ADDCOLUMNS(',
        '    ADDCOLUMNS(',
        `        DISTINCT(SELECTCOLUMNS(${T(c)}, ${byMonth ? `"Month", ${daxMonth(c)}, ` : ''}"Key", ${keyDax})),`,
        `        ${daxText(v)}, VAR k = [Key] RETURN CALCULATE(SUM(${C(c, v)}), FILTER(ALL(${C(c, c.date!)}), ${keyDax} = k)),`,
        `        ${daxText(prev)}, VAR k = [Key] RETURN CALCULATE(SUM(${C(c, v)}), FILTER(ALL(${C(c, c.date!)}), ${keyDax} = k - 1))`,
        '    ),',
        `    "Change", [${v}] - [${prev}],`,
        `    "Growth %", DIVIDE([${v}] - [${prev}], [${prev}])`,
        ')',
        'ORDER BY [Key]',
      ].join('\n'),
      steps: [
        byMonth ? 'Key is year × 12 + month, so "the month before" is Key − 1 even in January.' : `Key is the year of ${c.date}.`,
        `The inner ADDCOLUMNS works out ${v} for the ${per.toLowerCase()} and for the ${per.toLowerCase()} before (Key − 1).`,
        'The outer ADDCOLUMNS can then use both: Change is the difference, Growth % divides it by the previous value.',
        'DIVIDE gives a blank instead of an error for the first period, which has nothing before it.',
        'As measures with a date table: CALCULATE([Total], SAMEPERIODLASTYEAR(Dates[Date])) or DATEADD(Dates[Date], -1, MONTH).',
      ],
    };
    const keySql = byMonth ? sqlMonthNo(c) : `year(${Q(c.date!)})`;
    if (lang === 'sql') return {
      code: [
        `-- ${v} ${byMonth ? 'month on month' : 'year on year'}`,
        'WITH p AS (',
        `  SELECT ${byMonth ? `${sqlMonth(c)} AS month, ` : ''}${keySql} AS k, SUM(${Q(v)}) AS ${Q(v)}`,
        `  FROM ${F(c)}`,
        `  GROUP BY ${byMonth ? '1, 2' : '1'}`,
        ')',
        'SELECT',
        `  ${byMonth ? 'p.month' : 'p.k AS year'},`,
        `  p.${Q(v)},`,
        `  q.${Q(v)} AS ${Q(prev)},`,
        `  p.${Q(v)} - q.${Q(v)} AS change,`,
        `  (p.${Q(v)} - q.${Q(v)}) / NULLIF(q.${Q(v)}, 0) AS growth_pct`,
        'FROM p',
        'LEFT JOIN p AS q ON q.k = p.k - 1',
        'ORDER BY p.k;',
      ].join('\n'),
      steps: [
        `p totals ${v} per ${per.toLowerCase()} with a number k${byMonth ? ' (year × 12 + month)' : ''}.`,
        'The LEFT JOIN finds the period with k − 1, so a missing period shows as blank instead of comparing with the wrong one (which LAG would do).',
        'NULLIF(…, 0) stops a divide by zero when the previous value is 0.',
      ],
    };
    if (lang === 'm') {
      const keyM = byMonth ? mMonthNo(c) : `Date.Year(Date.From(${mRec(c.date!)}))`;
      return {
        code: mLet([
          mSource(c),
          ...(byMonth ? [['Added Month', `Table.AddColumn(Source, "Month", each ${mMonth(c)}, type text)`] as [string, string]] : []),
          ['Added Key', `Table.AddColumn(${byMonth ? '#"Added Month"' : 'Source'}, "Key", each ${keyM}, Int64.Type)`],
          ['Grouped', `Table.Buffer(Table.Group(#"Added Key", {${byMonth ? '"Month", ' : ''}"Key"}, {{${mText(v)}, each List.Sum(${mRec(v)}), type number}}))`],
          ['Added Previous', `Table.AddColumn(Grouped, ${mText(prev)}, (row) => List.Sum(Table.SelectRows(Grouped, each [Key] = row[Key] - 1)[${v}]), type number)`],
          ['Added Change', `Table.AddColumn(#"Added Previous", "Change", each if [${prev}] = null then null else [${v}] - [${prev}], type number)`],
          ['Added Growth', `Table.AddColumn(#"Added Change", "Growth %", each if [${prev}] = null or [${prev}] = 0 then null else ([${v}] - [${prev}]) / [${prev}], type number)`],
          ['Sorted', 'Table.Sort(#"Added Growth", {{"Key", Order.Ascending}})'],
        ]),
        steps: [
          `Each row gets a Key for its ${per.toLowerCase()}; Grouped totals ${v} per Key.`,
          `Added Previous looks up the row with Key − 1 (blank when there is none).`,
          'Change and Growth % compare the two, leaving a blank where there is nothing to compare.',
        ],
      };
    }
    return {
      code: [
        ...pyHead(c),
        `d = ${pyDate(c)}`,
        `df["Key"] = ${byMonth ? 'd.dt.year * 12 + d.dt.month' : 'd.dt.year'}`,
        `result = df.groupby("Key", as_index=False)[${P(v)}].sum()`,
        `prev = result.assign(Key=result["Key"] + 1).rename(columns={${P(v)}: ${P(prev)}})`,
        'result = result.merge(prev, on="Key", how="left").sort_values("Key")',
        `result["Change"] = result[${P(v)}] - result[${P(prev)}]`,
        `result["Growth %"] = result["Change"] / result[${P(prev)}].replace(0, pd.NA)`,
        ...pyTail,
      ].join('\n'),
      steps: [
        `Key is the ${byMonth ? 'month number (year × 12 + month)' : 'year'}; groupby totals ${v} per Key.`,
        'prev is the same table moved on by one period, so merging on Key puts each period beside the one before (gaps stay blank, unlike shift()).',
        'Growth % divides the change by the previous value; .replace(0, pd.NA) avoids dividing by zero.',
      ],
    };
  },
  checks: c => [`The first ${monthly(c.text) ? 'month' : 'year'} has nothing before it, so its change is blank.`, 'A part year compared with a full year will look like a fall; compare the same months with "year to date".'],
});

// Rank
R.push({
  id: 'rank', name: 'Rank', needs: ['cat', 'num'],
  match: t => (/\b(rank|ranks|ranking|ranked|position|leaderboard|league table|order of)\b/.test(t) && !/\btop\s*\d*\s*\w*\s*(in|per|for|within)\s+(each|every)\b/.test(t) ? 8 : 0),
  said: c => `Rank each ${c.cat} by total ${c.num}, highest first.`,
  write: (lang, c) => {
    const g = c.cat!, v = c.num!, tot = `Total ${v}`;
    if (lang === 'dax') return {
      code: [
        'DEFINE',
        `    MEASURE ${T(c)}[${tot}] = SUM(${C(c, v)})`,
        `    MEASURE ${T(c)}[Rank] = RANKX(ALL(${C(c, g)}), [${tot}], , DESC, DENSE)`,
        'EVALUATE',
        `SUMMARIZECOLUMNS(${C(c, g)}, ${daxText(tot)}, [${tot}], "Rank", [Rank])`,
        'ORDER BY [Rank]',
      ].join('\n'),
      steps: [
        `${tot} adds up ${v}.`,
        `RANKX goes through every ${g} (ALL removes the filter on it, so it ranks against all of them, not just itself) and gives the position of this one's total; DESC puts the biggest first, DENSE gives ties the same rank with no gap after.`,
        `SUMMARIZECOLUMNS makes one row per ${g} with the total and the rank; ORDER BY [Rank] lists them in order.`,
        '"Save as measures" keeps Rank in the model, so a table visual can show it next to any ' + g + '.',
      ],
    };
    if (lang === 'sql') return {
      code: [
        'SELECT',
        `  ${Q(g)},`,
        `  SUM(${Q(v)}) AS ${Q(tot)},`,
        `  DENSE_RANK() OVER (ORDER BY SUM(${Q(v)}) DESC) AS rank`,
        `FROM ${F(c)}`,
        `GROUP BY ${Q(g)}`,
        'ORDER BY rank;',
      ].join('\n'),
      steps: [`GROUP BY makes one row per ${g} with its total.`, 'DENSE_RANK() OVER (ORDER BY … DESC) numbers the rows from the biggest total; ties share a rank. RANK() would leave a gap after a tie, ROW_NUMBER() never ties.'],
    };
    if (lang === 'm') return {
      code: mLet([
        mSource(c),
        ['Grouped', `Table.Group(Source, {${mText(g)}}, {{${mText(tot)}, each List.Sum(${mRec(v)}), type number}})`],
        ['Sorted', `Table.Sort(Grouped, {{${mText(tot)}, Order.Descending}})`],
        ['Added Rank', 'Table.AddIndexColumn(Sorted, "Rank", 1, 1, Int64.Type)'],
      ]),
      steps: [`Grouped totals ${v} per ${g}.`, 'Sorted puts the biggest first and Added Rank numbers the rows 1, 2, 3… (ties get different numbers; compare the totals to spot them).'],
    };
    return {
      code: [
        ...pyHead(c),
        `result = df.groupby(${P(g)}, as_index=False)[${P(v)}].sum().rename(columns={${P(v)}: ${P(tot)}})`,
        `result["Rank"] = result[${P(tot)}].rank(method="dense", ascending=False).astype(int)`,
        'result = result.sort_values("Rank")',
        ...pyTail,
      ].join('\n'),
      steps: [`groupby totals ${v} per ${g}.`, 'rank(method="dense", ascending=False) gives 1 to the biggest; ties share a rank.'],
    };
  },
});

// Top N in each group
R.push({
  id: 'topPer', name: 'Top items in each group', needs: ['cat', 'cat2', 'num'],
  match: t => (/\b(top|best|highest|biggest|bottom|worst|lowest)\s*(\d+)?\s*[\w ]{0,20}?\s*(in|per|for|within|of|by)\s+(each|every|all)\b|\bfor (each|every) \w+.{0,30}\b(top|best|highest)\b|\b(top|best)\s*\d*\s*\w+\s+per\s+\w+/.test(t) ? 11 : 0),
  said: c => `The top ${c.n ?? 3} ${c.cat2} in each ${c.cat}, by ${c.num}.`,
  write: (lang, c) => {
    const g = c.cat!, item = c.cat2!, v = c.num!, k = c.n ?? 3, low = /\b(bottom|worst|lowest|least)\b/.test(c.text);
    if (lang === 'dax') return {
      code: [
        `// The ${low ? 'bottom' : 'top'} ${k} ${item} in each ${g}, by ${v}`,
        'EVALUATE',
        'FILTER(',
        '    ADDCOLUMNS(',
        `        SUMMARIZECOLUMNS(${C(c, g)}, ${C(c, item)}, ${daxText(v)}, SUM(${C(c, v)})),`,
        `        "Rank", VAR grp = ${C(c, g)} VAR amt = [${v}]`,
        `            RETURN COUNTROWS(FILTER(SUMMARIZECOLUMNS(${C(c, g)}, ${C(c, item)}, "Other", SUM(${C(c, v)})), ${C(c, g)} = grp && [Other] ${low ? '<' : '>'} amt)) + 1`,
        '    ),',
        `    [Rank] <= ${k}`,
        ')',
        `ORDER BY ${C(c, g)}, [Rank]`,
      ].join('\n'),
      steps: [
        `SUMMARIZECOLUMNS makes one row per ${g} and ${item} with the total ${v}.`,
        `Rank counts how many ${item} in the same ${g} have a ${low ? 'smaller' : 'bigger'} total, plus 1: the position inside its own group.`,
        `FILTER keeps ranks 1 to ${k}; ORDER BY lists each ${g} in turn.`,
        `With a measure, the same is TOPN(${k}, VALUES(${C(c, item)}), [Total]) inside GENERATE(VALUES(${C(c, g)}), …).`,
      ],
    };
    if (lang === 'sql') return {
      code: [
        `-- The ${low ? 'bottom' : 'top'} ${k} ${item} in each ${g}, by ${v}`,
        'SELECT *',
        'FROM (',
        '  SELECT',
        `    ${Q(g)}, ${Q(item)},`,
        `    SUM(${Q(v)}) AS ${Q(v)},`,
        `    RANK() OVER (PARTITION BY ${Q(g)} ORDER BY SUM(${Q(v)}) ${low ? 'ASC' : 'DESC'}) AS rank`,
        `  FROM ${F(c)}`,
        `  GROUP BY ${Q(g)}, ${Q(item)}`,
        ') AS r',
        `WHERE rank <= ${k}`,
        `ORDER BY ${Q(g)}, rank;`,
      ].join('\n'),
      steps: [`GROUP BY totals ${v} per ${g} and ${item}.`, `RANK() OVER (PARTITION BY ${g} …) restarts the numbering in each ${g}.`, `The outer WHERE keeps ranks up to ${k} (ties can give more than ${k} rows; use ROW_NUMBER() for exactly ${k}). DuckDB also has QUALIFY for this in one step.`],
    };
    if (lang === 'm') return {
      code: mLet([
        mSource(c),
        ['Grouped', `Table.Group(Source, {${mText(g)}, ${mText(item)}}, {{${mText(v)}, each List.Sum(${mRec(v)}), type number}})`],
        ['Top per group', `Table.Group(Grouped, {${mText(g)}}, {{"Rows", each Table.FirstN(Table.Sort(_, {{${mText(v)}, Order.${low ? 'Ascending' : 'Descending'}}}), ${k}), type table}})`],
        ['Expanded', `Table.ExpandTableColumn(#"Top per group", "Rows", {${mText(item)}, ${mText(v)}})`],
      ]),
      steps: [`Grouped totals ${v} per ${g} and ${item}.`, `Top per group groups again by ${g}; for each one it sorts the rows and keeps the first ${k} (Table.FirstN).`, 'Expanded opens the nested tables back into rows.'],
    };
    return {
      code: [
        ...pyHead(c),
        `t = df.groupby([${P(g)}, ${P(item)}], as_index=False)[${P(v)}].sum()`,
        `result = (t.sort_values([${P(g)}, ${P(v)}], ascending=[True, ${low ? 'True' : 'False'}])`,
        `            .groupby(${P(g)}).head(${k}))`,
        ...pyTail,
      ].join('\n'),
      steps: [`groupby totals ${v} per ${g} and ${item}.`, `sort_values puts each ${g}'s ${low ? 'smallest' : 'biggest'} first and groupby(...).head(${k}) keeps the first ${k} of each.`],
    };
  },
});

// Share of total
R.push({
  id: 'share', name: 'Share of the total', needs: ['cat', 'num'],
  match: t => (/\b(share|percent(age)? of (the )?(grand )?total|% of (the )?(grand )?total|contribution|contributes|proportion|mix|split of|breakdown in %|as a percent(age)?)\b/.test(t) && !/\b(as a % of|divided by)\s+(sales|revenue|\w+)\b/.test(t.replace(/total/g, '')) ? 8 : 0),
  said: c => `Each ${c.cat}'s ${c.num} and its share of the grand total.`,
  write: (lang, c) => {
    const g = c.cat!, v = c.num!;
    if (lang === 'dax') return {
      code: [
        'DEFINE',
        `    MEASURE ${T(c)}[Total ${v}] = SUM(${C(c, v)})`,
        `    MEASURE ${T(c)}[% of Total] = DIVIDE([Total ${v}], CALCULATE([Total ${v}], ALL(${T(c)})))`,
        'EVALUATE',
        `SUMMARIZECOLUMNS(${C(c, g)}, ${daxText(`Total ${v}`)}, [Total ${v}], "% of Total", [% of Total])`,
        `ORDER BY [Total ${v}] DESC`,
      ].join('\n'),
      steps: [
        `Total ${v} adds up ${v} for the current ${g}.`,
        `% of Total divides it by CALCULATE([Total ${v}], ALL(${c.table})): ALL removes every filter, so that part is always the grand total.`,
        `Use ALLSELECTED(${c.table}) instead of ALL to get the share of what is selected in slicers, not of everything.`,
        'Format the measure as a percentage after "Save as measures".',
      ],
    };
    if (lang === 'sql') return {
      code: ['SELECT', `  ${Q(g)},`, `  SUM(${Q(v)}) AS ${Q(v)},`, `  SUM(${Q(v)}) / SUM(SUM(${Q(v)})) OVER () AS share_of_total`, `FROM ${F(c)}`, `GROUP BY ${Q(g)}`, `ORDER BY ${Q(v)} DESC;`].join('\n'),
      steps: [`GROUP BY gives each ${g}'s total.`, 'SUM(SUM(x)) OVER () is the total of all the groups (an empty OVER () means "every row of the result"), so dividing gives the share.'],
    };
    if (lang === 'm') return {
      code: mLet([
        mSource(c),
        ['Grouped', `Table.Group(Source, {${mText(g)}}, {{${mText(v)}, each List.Sum(${mRec(v)}), type number}})`],
        ['Grand Total', `List.Sum(Grouped[${v}])`],
        ['Added Share', `Table.AddColumn(Grouped, "% of Total", each [${v}] / #"Grand Total", Percentage.Type)`],
        ['Sorted', `Table.Sort(#"Added Share", {{${mText(v)}, Order.Descending}})`],
      ]),
      steps: [`Grouped totals ${v} per ${g}.`, 'Grand Total is a single number step: the sum of the grouped column.', 'Added Share divides each row by it; Percentage.Type shows it as a %.'],
    };
    return {
      code: [...pyHead(c), `result = df.groupby(${P(g)}, as_index=False)[${P(v)}].sum()`, `result["% of Total"] = result[${P(v)}] / result[${P(v)}].sum()`, `result = result.sort_values(${P(v)}, ascending=False)`, ...pyTail].join('\n'),
      steps: [`groupby totals ${v} per ${g}.`, 'Dividing by the column\'s sum gives each share; the shares add up to 1 (100%).'],
    };
  },
});

// Pareto / ABC
R.push({
  id: 'pareto', name: 'Pareto (ABC) analysis', needs: ['cat', 'num'],
  match: t => (/\b(pareto|abc (analysis|class|classification)|80\s*\/\s*20|80-20 rule|cumulative (share|percent|%))\b/.test(t) ? 11 : 0),
  said: c => `A Pareto (ABC) view of ${c.cat} by ${c.num}: biggest first, the running share of the total, and a class A (first 80%), B (next 15%) or C (the rest).`,
  write: (lang, c) => {
    const g = c.cat!, v = c.num!;
    if (lang === 'dax') return {
      code: [
        'EVALUATE',
        'ADDCOLUMNS(',
        '    ADDCOLUMNS(',
        `        SUMMARIZECOLUMNS(${C(c, g)}, ${daxText(v)}, SUM(${C(c, v)})),`,
        `        "Cumulative %", VAR amt = [${v}]`,
        `            RETURN DIVIDE(SUMX(FILTER(SUMMARIZECOLUMNS(${C(c, g)}, "Other", SUM(${C(c, v)})), [Other] >= amt), [Other]), CALCULATE(SUM(${C(c, v)}), ALL(${T(c)})))`,
        '    ),',
        '    "Class", SWITCH(TRUE(), [Cumulative %] <= 0.8, "A", [Cumulative %] <= 0.95, "B", "C")',
        ')',
        `ORDER BY [${v}] DESC`,
      ].join('\n'),
      steps: [
        `SUMMARIZECOLUMNS totals ${v} per ${g}.`,
        `Cumulative % adds up every ${g} at least as big as this one and divides by the grand total: how much of the total the biggest ones make, down to this one.`,
        'Class A is the first 80%, B up to 95%, C the rest. Change 0.8 and 0.95 to use other cut-offs.',
      ],
    };
    if (lang === 'sql') return {
      code: [
        'WITH t AS (',
        `  SELECT ${Q(g)}, SUM(${Q(v)}) AS ${Q(v)} FROM ${F(c)} GROUP BY ${Q(g)}`,
        '), c AS (',
        `  SELECT *, SUM(${Q(v)}) OVER (ORDER BY ${Q(v)} DESC ROWS UNBOUNDED PRECEDING) / SUM(${Q(v)}) OVER () AS cumulative_pct FROM t`,
        ')',
        "SELECT *, CASE WHEN cumulative_pct <= 0.8 THEN 'A' WHEN cumulative_pct <= 0.95 THEN 'B' ELSE 'C' END AS class",
        'FROM c',
        `ORDER BY ${Q(v)} DESC;`,
      ].join('\n'),
      steps: [`t totals ${v} per ${g}.`, 'The first window adds up the totals from the biggest down; the second is the grand total, so their ratio is the cumulative share.', 'CASE gives the A/B/C class.'],
    };
    if (lang === 'm') return {
      code: mLet([
        mSource(c),
        ['Grouped', `Table.Group(Source, {${mText(g)}}, {{${mText(v)}, each List.Sum(${mRec(v)}), type number}})`],
        ['Sorted', `Table.Buffer(Table.Sort(Grouped, {{${mText(v)}, Order.Descending}}))`],
        ['Grand Total', `List.Sum(Sorted[${v}])`],
        ['Added Index', 'Table.AddIndexColumn(Sorted, "Index", 1, 1, Int64.Type)'],
        ['Added Cumulative', `Table.AddColumn(#"Added Index", "Cumulative %", each List.Sum(List.FirstN(Sorted[${v}], [Index])) / #"Grand Total", Percentage.Type)`],
        ['Added Class', 'Table.AddColumn(#"Added Cumulative", "Class", each if [#"Cumulative %"] <= 0.8 then "A" else if [#"Cumulative %"] <= 0.95 then "B" else "C", type text)'],
        ['Removed Index', 'Table.RemoveColumns(#"Added Class", {"Index"})'],
      ]),
      steps: [`Grouped and Sorted total ${v} per ${g}, biggest first.`, 'Added Cumulative adds up the first [Index] rows and divides by the grand total.', 'Added Class sets A, B or C from the cumulative share.'],
    };
    return {
      code: [
        ...pyHead(c),
        `result = df.groupby(${P(g)}, as_index=False)[${P(v)}].sum().sort_values(${P(v)}, ascending=False)`,
        `result["Cumulative %"] = result[${P(v)}].cumsum() / result[${P(v)}].sum()`,
        'result["Class"] = pd.cut(result["Cumulative %"], [0, 0.8, 0.95, float("inf")], labels=["A", "B", "C"])',
        ...pyTail,
      ].join('\n'),
      steps: [`groupby totals ${v} per ${g}, biggest first.`, 'cumsum() / sum() is the cumulative share.', 'pd.cut puts each share into A (up to 80%), B (up to 95%) or C.'],
    };
  },
});

// Bands / buckets / if-then columns
/** "segment customers by total sales": band each customer's total, not each row. */
function bandGroup(c: RCtx): string | undefined {
  const g = c.said.find(x => c.texts.includes(x));
  return g && /\b(total|totals|per|each|overall|lifetime|sum)\b|\bby\b/.test(c.text) && c.said.indexOf(g) < c.said.indexOf(c.num ?? '') ? g : undefined;
}
function groupTotals(c: RCtx, g: string): number[] {
  const m = new Map<string, number>();
  const gs = c.values(g), vs = c.values(c.num!);
  gs.forEach((k, i) => { const v = vs[i]; if (typeof v === 'number') m.set(String(k), (m.get(String(k)) ?? 0) + v); });
  return [...m.values()];
}
function bandRule(c: RCtx): { col: string; cuts: number[]; labels: string[]; custom: boolean } {
  const v = c.num!;
  // "if sales > 100 then "Big" else "Small""
  const m = /\bif\b[^.]*?(>=|<=|>|<|=|above|over|more than|greater than|below|under|less than)\s*\$?(-?[\d,]+(?:\.\d+)?)[^.]*?\bthen\s+["']?([\w -]+?)["']?\s*(?:,|\belse\b|\botherwise\b)\s*(?:else\s+)?["']?([\w -]+?)["']?\s*$/i.exec(c.text);
  if (m) {
    const x = Number(m[2].replace(/,/g, '')), up = /^(>|>=|above|over|more than|greater than)$/i.test(m[1]);
    return up ? { col: v, cuts: [x], labels: [m[4].trim(), m[3].trim()], custom: true } : { col: v, cuts: [x], labels: [m[3].trim(), m[4].trim()], custom: true };
  }
  const given = [...c.text.matchAll(/(?:above|over|more than|greater than|>=?|below|under|less than|<=?|between|and|to|-)\s*\$?(\d[\d,]*(?:\.\d+)?)\b/g)].map(x => Number(x[1].replace(/,/g, ''))).filter(x => x !== c.n || x > 50);
  const cuts = [...new Set(given)].sort((a, b) => a - b).slice(0, 4);
  if (cuts.length) return { col: v, cuts, labels: cuts.length === 1 ? ['Low', 'High'] : cuts.length === 2 ? ['Low', 'Medium', 'High'] : Array.from({ length: cuts.length + 1 }, (_, i) => `Band ${i + 1}`), custom: true };
  const grp = bandGroup(c);
  const xs = grp ? groupTotals(c, grp) : numsOf(c, v);
  const a = nice(quantile(xs, 1 / 3)), b = nice(quantile(xs, 2 / 3));
  return { col: v, cuts: a < b ? [a, b] : [b || 1], labels: a < b ? ['Low', 'Medium', 'High'] : ['Low', 'High'], custom: false };
}
R.push({
  id: 'bands', name: 'Bands (buckets) for a number', needs: ['num'],
  match: t => (/\b(band|bands|bucket|buckets|bin|bins|binning|categori[sz]e|classify|classification|tier|tiers|segment|segments|slab|slabs|grade|label each|flag (each|rows))\b|\bif\b.+\bthen\b|\bhigh,? medium,? (and |or )?low\b|\bconditional column\b/.test(t) ? 7 : 0),
  said: c => { const b = bandRule(c), grp = bandGroup(c); return `${grp ? `Each ${grp}'s total ${b.col}, put in a band: ` : `A ${b.col} Band column: `}${b.labels.map((l, i) => i === 0 ? `${l} below ${fmtNum(b.cuts[0])}` : i === b.labels.length - 1 ? `${l} from ${fmtNum(b.cuts[i - 1])}` : `${l} from ${fmtNum(b.cuts[i - 1])} to below ${fmtNum(b.cuts[i])}`).join(', ')}${b.custom ? '' : ' (limits from the data: the lower and upper third)'}.`; },
  write: (lang, c) => {
    const b = bandRule(c), v = b.col, name = `${v} Band`;
    const desc = b.cuts.map((x, i) => [x, b.labels[i + 1]] as const).reverse();
    const grp = bandGroup(c);
    if (grp) {
      const tot = `Total ${v}`;
      if (lang === 'dax') return {
        code: ['EVALUATE', 'ADDCOLUMNS(', `    SUMMARIZECOLUMNS(${C(c, grp)}, ${daxText(tot)}, SUM(${C(c, v)})),`, `    "Band", SWITCH(TRUE(), ${desc.map(([x, l]) => `[${tot}] >= ${x}, ${daxText(l)}`).join(', ')}, ${daxText(b.labels[0])})`, ')', `ORDER BY [${tot}] DESC`].join('\n'),
        steps: [`SUMMARIZECOLUMNS adds up ${v} for each ${grp}.`, 'ADDCOLUMNS then puts each total in a band with SWITCH(TRUE(), …), testing the biggest limit first.', `As a measure, the same SWITCH on SUM(${C(c, v)}) works in a table visual with ${grp} on the rows.`],
      };
      if (lang === 'sql') return {
        code: ['WITH t AS (', `  SELECT ${Q(grp)}, SUM(${Q(v)}) AS ${Q(tot)}`, `  FROM ${F(c)}`, `  GROUP BY ${Q(grp)}`, ')', 'SELECT *,', `  CASE ${desc.map(([x, l]) => `WHEN ${Q(tot)} >= ${x} THEN ${sqlText(l)}`).join(' ')} ELSE ${sqlText(b.labels[0])} END AS band`, 'FROM t', `ORDER BY ${Q(tot)} DESC;`].join('\n'),
        steps: [`t totals ${v} per ${grp}.`, 'CASE puts each total in a band.'],
      };
      if (lang === 'm') return {
        code: mLet([mSource(c), ['Grouped', `Table.Group(Source, {${mText(grp)}}, {{${mText(tot)}, each List.Sum(${mRec(v)}), type number}})`], ['Added Band', `Table.AddColumn(Grouped, "Band", each ${desc.map(([x, l]) => `if [${tot}] >= ${x} then ${mText(l)} else `).join('')}${mText(b.labels[0])}, type text)`], ['Sorted', `Table.Sort(#"Added Band", {{${mText(tot)}, Order.Descending}})`]]),
        steps: [`Grouped totals ${v} per ${grp}.`, 'Added Band is a conditional column on the total.'],
      };
      return {
        code: [...pyHead(c), `result = df.groupby(${P(grp)}, as_index=False)[${P(v)}].sum().rename(columns={${P(v)}: ${P(tot)}})`, `result["Band"] = pd.cut(result[${P(tot)}], [float("-inf"), ${b.cuts.join(', ')}, float("inf")], labels=[${b.labels.map(P).join(', ')}], right=False)`, `result = result.sort_values(${P(tot)}, ascending=False)`, 'print(result["Band"].value_counts())', ...pyTail].join('\n'),
        steps: [`groupby totals ${v} per ${grp}.`, 'pd.cut puts each total in a band.'],
      };
    }
    if (lang === 'dax') {
      const sw = `SWITCH(TRUE(), ${desc.map(([x, l]) => `${C(c, v)} >= ${x}, ${daxText(l)}`).join(', ')}, ${daxText(b.labels[0])})`;
      return {
        code: [
          `// ${name}: as a calculated column, the formula is the SWITCH part`,
          'EVALUATE',
          `ADDCOLUMNS(${T(c)}, ${daxText(name)}, ${sw})`,
          '',
          `// How many rows fall in each band`,
          'EVALUATE',
          `UNION(${b.labels.map(l => `ROW("Band", ${daxText(l)}, "Rows", COUNTROWS(FILTER(${T(c)}, ${sw} = ${daxText(l)})))`).join(', ')})`,
        ].join('\n'),
        steps: [
          'SWITCH(TRUE(), …) checks each test in turn and returns the label of the first one that is true, so the biggest limit is tested first.',
          `Rows that pass no test get "${b.labels[0]}".`,
          'The second query counts the rows in each band.',
          `"Save as column" adds ${name} to ${c.table}, so pivots and slicers can use it.`,
        ],
      };
    }
    if (lang === 'sql') return {
      code: [
        'SELECT',
        '  *,',
        `  CASE ${desc.map(([x, l]) => `WHEN ${Q(v)} >= ${x} THEN ${sqlText(l)}`).join(' ')} ELSE ${sqlText(b.labels[0])} END AS ${Q(name)}`,
        `FROM ${F(c)};`,
      ].join('\n'),
      steps: ['CASE checks each WHEN in order and returns the first that matches; ELSE catches the rest (including blanks).', `Wrap it as SELECT ${Q(name)}, COUNT(*) FROM (…) GROUP BY 1 to count each band.`],
    };
    if (lang === 'm') return {
      code: mLet([
        mSource(c),
        ['Added Band', `Table.AddColumn(Source, ${mText(name)}, each ${desc.map(([x, l]) => `if ${mRec(v)} <> null and ${mRec(v)} >= ${x} then ${mText(l)} else `).join('')}${mText(b.labels[0])}, type text)`],
      ]),
      steps: ['Added Band is a conditional column: if … then … else, tested from the biggest limit down.', 'The <> null test keeps blanks in the lowest band instead of failing.'],
    };
    return {
      code: [
        ...pyHead(c),
        `result = df.copy()`,
        `result[${P(name)}] = pd.cut(result[${P(v)}], [float("-inf"), ${b.cuts.join(', ')}, float("inf")], labels=[${b.labels.map(P).join(', ')}], right=False)`,
        `print(result[${P(name)}].value_counts())`,
        ...pyTail,
      ].join('\n'),
      steps: ['pd.cut puts each value between the limits; right=False means a value equal to a limit goes into the band above it.', 'value_counts() prints how many rows fall in each band.'],
    };
  },
  checks: c => { const b = bandRule(c); return b.custom ? ['A value exactly on a limit goes into the band above.'] : [`The limits ${b.cuts.map(x => fmtNum(x)).join(' and ')} came from the data; write your own, e.g. "band ${c.num?.toLowerCase()} below 100, 100 to 500, above 500".`]; },
});

// Duplicates
const dupKey = (c: RCtx) => (c.said.length && (/\bduplicat\w*\s+(of\s+|in\s+|by\s+|on\s+)?\w+/.test(c.text) || /\b(more than once|again|twice|multiple times|repeat)\b/.test(c.text)) ? (c.said.filter(x => !c.nums.includes(x)).length ? c.said.filter(x => !c.nums.includes(x)) : c.said).slice(0, 2) : c.cols.map(x => x.name));
R.push({
  id: 'dedupe', name: 'Remove duplicate rows', needs: [],
  match: t => (/\b(remov\w*|drop\w*|delet\w*|get rid of|eliminat\w*|exclud\w*|without|clean\w*|dedup\w*)\b[^.]*\bdup(e|licate)s?|\bdedup(e|licate)?\b|\b(distinct|unique) rows\b|\bkeep (only )?(the )?(first|unique)\b/.test(t) ? 10 : 0),
  said: c => { const k = dupKey(c); return k.length === c.cols.length ? `${c.table} with exact duplicate rows removed (rows that match on every column).` : `${c.table} with one row kept for each ${words(k)}.`; },
  write: (lang, c) => {
    const k = dupKey(c), all = k.length === c.cols.length;
    if (lang === 'dax') return {
      code: all
        ? ['// One row for each different combination of every column', 'EVALUATE', `SUMMARIZECOLUMNS(${c.cols.map(x => C(c, x.name)).join(', ')})`].join('\n')
        : [`// One row per ${words(k)}, with the other columns from its first row`, 'EVALUATE', `SUMMARIZECOLUMNS(${k.map(x => C(c, x)).join(', ')}, ${c.cols.filter(x => !k.includes(x.name)).slice(0, 6).map(x => `${daxText(x.name)}, ${x.type === 'number' || x.type === 'date' ? 'MIN' : 'FIRSTNONBLANK'}(${x.type === 'number' || x.type === 'date' ? C(c, x.name) : `${C(c, x.name)}, 1`})`).join(', ')})`].join('\n'),
      steps: all
        ? ['SUMMARIZECOLUMNS with every column and no values gives one row for each different combination: exact duplicates collapse into one.', 'In a model you would usually remove duplicates in Power Query before loading; DAX shows the clean set.']
        : [`SUMMARIZECOLUMNS groups by ${words(k)} so each appears once.`, 'For the other columns, MIN and FIRSTNONBLANK pick one value from the duplicates; change them if another row should win.'],
    };
    if (lang === 'sql') return {
      code: all
        ? ['SELECT DISTINCT *', `FROM ${F(c)};`].join('\n')
        : ['SELECT *', `FROM ${F(c)}`, `QUALIFY ROW_NUMBER() OVER (PARTITION BY ${k.map(Q).join(', ')}${c.date ? ` ORDER BY ${Q(c.date)} DESC` : ''}) = 1;`].join('\n'),
      steps: all
        ? ['SELECT DISTINCT keeps one copy of rows that match on every column.']
        : [`ROW_NUMBER() OVER (PARTITION BY ${words(k)}) numbers the copies of each key 1, 2, 3…${c.date ? `, newest ${c.date} first` : ''}.`, 'QUALIFY (DuckDB, Snowflake, BigQuery) keeps number 1; elsewhere wrap it in a subquery with WHERE rn = 1.'],
    };
    if (lang === 'm') return {
      code: mLet([mSource(c), ['Removed Duplicates', all ? 'Table.Distinct(Source)' : `Table.Distinct(Source, ${mList(k)})`]]),
      steps: [all ? 'Table.Distinct keeps the first copy of rows that match on every column.' : `Table.Distinct with ${words(k)} keeps the first row for each key and drops the rest.`, 'This is the Remove Duplicates button on the Home tab of Power Query. Sort first (and Table.Buffer) if a particular row should be kept.'],
    };
    return {
      code: [...pyHead(c), `result = df.drop_duplicates(${all ? '' : `subset=[${k.map(P).join(', ')}], keep="first"`})`, 'print(f"{len(df) - len(result)} duplicate rows removed")', ...pyTail].join('\n'),
      steps: [all ? 'drop_duplicates() drops rows that match an earlier row on every column.' : `drop_duplicates(subset=…) looks only at ${words(k)}; keep="first" keeps the first copy (use "last" for the latest).`, 'The print line says how many were dropped.'],
    };
  },
  checks: () => ['Text that differs only by spaces or capitals is not a duplicate; ask to "trim and clean text" first.'],
});

R.push({
  id: 'findDup', name: 'Find duplicates', needs: [],
  match: t => (/\b(find|show|list|identify|flag|check|count|which|any|highlight|spot|detect)\b[^.]*\bdup(e|licate)s?\b|\bduplicates?\b|\brepeated (rows|values|entries)\b|\b(appear|appears|ordered|bought|purchased|came|visited|occur\w*)\s+(more than once|again|twice|multiple times)\b|\brepeat (customers?|buyers?|orders?|visitors?)\b/.test(t) ? 7 : 0),
  said: c => { const k = dupKey(c); return `Rows of ${c.table} that appear more than once${k.length === c.cols.length ? ' (the same on every column)' : ` on ${words(k)}`}, with how many copies.`; },
  write: (lang, c) => {
    const k = dupKey(c);
    if (lang === 'dax') return {
      code: ['EVALUATE', 'FILTER(', `    SUMMARIZECOLUMNS(${k.map(x => C(c, x)).join(', ')}, "Copies", COUNTROWS(${T(c)})),`, '    [Copies] > 1', ')', 'ORDER BY [Copies] DESC'].join('\n'),
      steps: [`SUMMARIZECOLUMNS groups the rows by ${k.length === c.cols.length ? 'every column' : words(k)} and counts them.`, 'FILTER keeps the groups with more than one row: the duplicates.'],
    };
    if (lang === 'sql') return {
      code: [`SELECT ${k.map(Q).join(', ')}, COUNT(*) AS copies`, `FROM ${F(c)}`, `GROUP BY ${k.map(Q).join(', ')}`, 'HAVING COUNT(*) > 1', 'ORDER BY copies DESC;'].join('\n'),
      steps: [`GROUP BY ${k.length === c.cols.length ? 'every column' : words(k)} and COUNT(*) count the copies.`, 'HAVING filters after grouping, keeping only counts above 1.'],
    };
    if (lang === 'm') return {
      code: mLet([mSource(c), ['Counted', `Table.Group(Source, ${mList(k)}, {{"Copies", each Table.RowCount(_), Int64.Type}})`], ['Duplicates', 'Table.SelectRows(Counted, each [Copies] > 1)'], ['Sorted', 'Table.Sort(Duplicates, {{"Copies", Order.Descending}})']]),
      steps: ['Counted groups the rows and counts each group (Table.RowCount).', 'Duplicates keeps the groups with more than one row.'],
    };
    return {
      code: [...pyHead(c), `cols = [${k.map(P).join(', ')}]`, 'result = df[df.duplicated(subset=cols, keep=False)].sort_values(cols)', 'print(f"{len(result)} rows are part of a duplicate set")', ...pyTail].join('\n'),
      steps: ['duplicated(keep=False) marks every copy, not just the second one, so you see all the rows involved.', 'sort_values puts copies next to each other.'],
    };
  },
});

// Fill blanks
R.push({
  id: 'fill', name: 'Fill blank values', needs: [],
  match: t => (/\b(fill|replace|handle|impute|substitute|treat)\b[^.]*\b(blank|blanks|null|nulls|missing|empty|nan|na|n\/a|gaps?)\b|\bfill ?down\b|\bforward[- ]fill\b|\bffill\b|\bcoalesce\b/.test(t) ? 9 : 0),
  said: c => {
    const down = /\bfill ?down|forward[- ]fill|ffill|previous (value|row)/.test(c.text);
    return down ? `Blanks filled down with the value above (${words(c.said.length ? c.said : c.cols.map(x => x.name).slice(0, 3))}).` : `Blanks filled: number columns with ${/\b(mean|average)\b/.test(c.text) ? 'the column average' : /\bmedian\b/.test(c.text) ? 'the column median' : '0'}, text columns with "${fillText(c)}".`;
  },
  write: (lang, c) => {
    const down = /\bfill ?down|forward[- ]fill|ffill|previous (value|row)/.test(c.text);
    const target = c.said.length ? c.cols.filter(x => c.said.includes(x.name)) : c.cols;
    const nums = target.filter(x => x.type === 'number').map(x => x.name), txt = target.filter(x => x.type === 'text').map(x => x.name);
    const how = /\b(mean|average)\b/.test(c.text) ? 'avg' : /\bmedian\b/.test(c.text) ? 'median' : 'zero';
    const word = fillText(c);
    if (down) {
      const cols = target.map(x => x.name);
      if (lang === 'm') return { code: mLet([mSource(c), ['Filled Down', `Table.FillDown(Source, ${mList(cols)})`]]), steps: ['Table.FillDown copies the last value that is not blank into the blanks below it (Transform > Fill > Down).', 'Sort first if the order matters: it fills in the order the rows are in.'] };
      if (lang === 'python') return { code: [...pyHead(c), 'result = df.copy()', `cols = [${cols.map(P).join(', ')}]`, 'result[cols] = result[cols].ffill()', ...pyTail].join('\n'), steps: ['ffill() (forward fill) copies the last value above into each blank.'] };
      if (lang === 'sql') {
        const ord = c.date ? Q(c.date) : 'rowid';
        return { code: ['SELECT', `  ${c.cols.map(x => cols.includes(x.name) ? `LAST_VALUE(${Q(x.name)} IGNORE NULLS) OVER (ORDER BY ${ord} ROWS UNBOUNDED PRECEDING) AS ${Q(x.name)}` : Q(x.name)).join(',\n  ')}`, `FROM ${F(c)};`].join('\n'), steps: [`LAST_VALUE(… IGNORE NULLS) OVER (ORDER BY ${c.date ?? 'the row order'} …) takes the latest value that is not blank, up to this row.`, 'SQL tables have no order of their own, so ORDER BY decides what "above" means.'] };
      }
      return {
        code: [`// Fill down needs an order; this uses ${c.date ?? 'the first column'}. Power Query (Table.FillDown) is the usual place for it.`, 'EVALUATE', `ADDCOLUMNS(${T(c)}, ${cols.slice(0, 4).map(x => `${daxText(`${x} Filled`)}, VAR k = ${C(c, c.date ?? c.cols[0].name)} RETURN IF(ISBLANK(${C(c, x)}), CALCULATE(LASTNONBLANKVALUE(${C(c, c.date ?? c.cols[0].name)}, MAX(${C(c, x)})), FILTER(ALL(${T(c)}), ${C(c, c.date ?? c.cols[0].name)} < k)), ${C(c, x)})`).join(', ')})`].join('\n'),
        steps: ['For each row with a blank, LASTNONBLANKVALUE finds the value of the latest earlier row that has one.', 'DAX works on whole tables, not row order, so it needs a column to order by; doing this in Power Query is simpler and faster.'],
      };
    }
    const numFill = (x: string) => (how === 'zero' ? '0' : how === 'avg' ? (lang === 'dax' ? `AVERAGE(${C(c, x)})` : lang === 'sql' ? `AVG(${Q(x)}) OVER ()` : lang === 'm' ? `List.Average(Source[${x}])` : `result[${P(x)}].mean()`) : (lang === 'dax' ? `MEDIAN(${C(c, x)})` : lang === 'sql' ? `MEDIAN(${Q(x)}) OVER ()` : lang === 'm' ? `List.Median(Source[${x}])` : `result[${P(x)}].median()`));
    if (lang === 'dax') return {
      code: ['EVALUATE', `SELECTCOLUMNS(${T(c)},`, c.cols.map(x => `    ${daxText(x.name)}, ${nums.includes(x.name) ? `IF(ISBLANK(${C(c, x.name)}), ${numFill(x.name)}, ${C(c, x.name)})` : txt.includes(x.name) ? `IF(LEN(${C(c, x.name)}) = 0, ${daxText(word)}, ${C(c, x.name)})` : C(c, x.name)}`).join(',\n'), ')'].join('\n'),
      steps: ['SELECTCOLUMNS rebuilds the table column by column.', `IF(ISBLANK(...)) swaps a blank number for ${how === 'zero' ? '0' : how === 'avg' ? 'the column average' : 'the column median'}; LEN(...) = 0 catches empty text as well as blanks and puts "${word}".`, 'Inside a measure, COALESCE(SUM(...), 0) shows 0 instead of blank.'],
    };
    if (lang === 'sql') return {
      code: ['SELECT', c.cols.map(x => `  ${nums.includes(x.name) ? `COALESCE(${Q(x.name)}, ${numFill(x.name)}) AS ${Q(x.name)}` : txt.includes(x.name) ? `COALESCE(NULLIF(TRIM(${Q(x.name)}), ''), ${sqlText(word)}) AS ${Q(x.name)}` : Q(x.name)}`).join(',\n'), `FROM ${F(c)};`].join('\n'),
      steps: ['COALESCE returns the first value that is not NULL, so blanks get the fill value.', `NULLIF(TRIM(x), '') turns empty or space-only text into NULL first, so it is filled too.`],
    };
    if (lang === 'm') return {
      code: mLet([
        mSource(c),
        ...(nums.length ? [['Filled Numbers', how === 'zero' ? `Table.ReplaceValue(Source, null, 0, Replacer.ReplaceValue, ${mList(nums)})` : `Table.TransformColumns(Source, {${nums.map(x => `{${mText(x)}, each if _ = null then ${numFill(x)} else _, type number}`).join(', ')}})`] as [string, string]] : []),
        ...(txt.length ? [['Filled Text', `Table.TransformColumns(${nums.length ? '#"Filled Numbers"' : 'Source'}, {${txt.map(x => `{${mText(x)}, each if _ = null or Text.Trim(_) = "" then ${mText(word)} else _, type text}`).join(', ')}})`] as [string, string]] : []),
      ]),
      steps: [how === 'zero' ? 'Table.ReplaceValue swaps null for 0 in the number columns (Transform > Replace Values).' : `The number columns swap null for the column ${how === 'avg' ? 'average' : 'median'}.`, `The text columns swap null or empty text for "${word}".`],
    };
    return {
      code: [...pyHead(c), 'result = df.copy()', ...nums.map(x => `result[${P(x)}] = result[${P(x)}].fillna(${numFill(x)})`), ...(txt.length ? [`text_cols = [${txt.map(P).join(', ')}]`, `result[text_cols] = result[text_cols].replace(r"^\\s*$", pd.NA, regex=True).fillna(${P(word)})`] : []), 'print(df.isna().sum())  # blanks per column before filling', ...pyTail].join('\n'),
      steps: ['fillna puts the fill value into blanks; .replace(r"^\\s*$", …) turns empty text into a blank first.', 'The print line shows how many blanks each column had.'],
    };
  },
  checks: c => [`Filling blanks with 0 changes averages and counts; leave them blank if "no value" means "unknown". The text fill is "${fillText(c)}"; say "fill blanks with N/A" for another word.`],
});
function fillText(c: RCtx): string { return /\bwith\s+["']([^"']+)["']/.exec(c.text)?.[1] ?? /\bwith\s+(unknown|n\/a|na|none|other|missing|not known|tbc|-)\b/i.exec(c.text)?.[1] ?? 'Unknown'; }

// Rows with blanks
R.push({
  id: 'blankRows', name: 'Rows with blank values', needs: [],
  match: (t, c) => (/\b(show|list|find|get|which|rows?|records?|where|select|filter)\b[^.]*\b(is |are |has |have |with )?(blank|blanks|empty|missing|null|nulls|nan)\b/.test(t) && !/\b(fill|replace|count|how many|profile|per column|impute)\b/.test(t) && (!!c?.said.length || /\b(rows?|records?|where)\b/.test(t)) ? 8 : 0),
  said: c => `Rows of ${c.table} where ${words(blankCols(c))} ${blankCols(c).length > 1 ? 'have a blank' : 'is blank'}.`,
  write: (lang, c) => {
    const cs = blankCols(c);
    const isText = (x: string) => c.texts.includes(x);
    if (lang === 'dax') return { code: ['EVALUATE', `FILTER(${T(c)}, ${cs.map(x => (isText(x) ? `LEN(${C(c, x)}) = 0` : `ISBLANK(${C(c, x)})`)).join(' || ')})`].join('\n'), steps: ['ISBLANK is true for an empty cell; LEN(...) = 0 also catches text that is an empty string.', `|| means "or": a row is kept when any of ${words(cs)} is blank.`] };
    if (lang === 'sql') return { code: ['SELECT *', `FROM ${F(c)}`, `WHERE ${cs.map(x => (isText(x) ? `NULLIF(TRIM(${Q(x)}), '') IS NULL` : `${Q(x)} IS NULL`)).join('\n   OR ')};`].join('\n'), steps: ["IS NULL finds empty values (= NULL never matches, because NULL is not equal to anything).", "NULLIF(TRIM(x), '') counts empty or space-only text as blank too."] };
    if (lang === 'm') return { code: mLet([mSource(c), ['Blank Rows', `Table.SelectRows(Source, each ${cs.map(x => (isText(x) ? `${mRec(x)} = null or Text.Trim(Text.From(${mRec(x)})) = ""` : `${mRec(x)} = null`)).join(' or ')})`]]), steps: ['Table.SelectRows keeps rows where the test is true; null is a missing value in Power Query.'] };
    return { code: [...pyHead(c), `cols = [${cs.map(P).join(', ')}]`, 'blank = df[cols].isna() | df[cols].astype("string").apply(lambda s: s.str.strip() == "")', 'result = df[blank.any(axis=1)]', 'print(f"{len(result)} of {len(df)} rows have a blank")', ...pyTail].join('\n'), steps: ['isna() finds missing values; the strip() == "" test adds empty text.', 'any(axis=1) keeps a row when any of the columns is blank.'] };
  },
});
function blankCols(c: RCtx): string[] { return c.said.length ? c.said.slice(0, 4) : c.cols.map(x => x.name).slice(0, 12); }

// Profile / data quality
R.push({
  id: 'profile', name: 'Profile the data (blanks, distinct values, ranges)', needs: [],
  match: t => (/\b(profile|profiling|data quality|quality check|describe (the )?(data|table|dataset)|summari[sz]e (the )?(data|table|dataset|columns)|explore|exploratory|eda|overview of (the )?data|missing values|null count|count (of )?(nulls|blanks|missing)|blanks? per column|column (stats|statistics|summary)|data (summary|audit|health)|check (the )?data|validate (the )?data)\b/.test(t) ? 8 : 0),
  said: c => `A profile of ${c.table}: for each of its ${c.cols.length} columns, its type, how many values are blank, how many are different, and the smallest and largest.`,
  write: (lang, c) => {
    const cols = c.cols.slice(0, 30);
    if (lang === 'dax') return {
      code: ['EVALUATE', 'UNION(', cols.map(x => `    ROW("Column", ${daxText(x.name)}, "Type", ${daxText(x.type)}, "Rows", COUNTROWS(${T(c)}), "Blanks", COUNTBLANK(${C(c, x.name)}), "Distinct", DISTINCTCOUNT(${C(c, x.name)}), "Min", ${x.type === 'number' || x.type === 'date' ? `FORMAT(MIN(${C(c, x.name)}), ${x.type === 'date' ? '"yyyy-mm-dd"' : '"General Number"'})` : `FIRSTNONBLANK(${C(c, x.name)}, 1)`}, "Max", ${x.type === 'number' || x.type === 'date' ? `FORMAT(MAX(${C(c, x.name)}), ${x.type === 'date' ? '"yyyy-mm-dd"' : '"General Number"'})` : `LASTNONBLANK(${C(c, x.name)}, 1)`})`).join(',\n'), ')'].join('\n'),
      steps: ['Each ROW describes one column: COUNTBLANK counts the blanks, DISTINCTCOUNT the different values.', 'Min and Max are written as text so numbers, dates and words can share one column; for text they are the first and last value alphabetically.', 'UNION stacks the rows into one table.'],
    };
    if (lang === 'sql') return {
      code: [cols.map(x => `SELECT ${sqlText(x.name)} AS column_name, ${sqlText(x.type)} AS type, COUNT(*) AS rows, COUNT(*) - COUNT(${Q(x.name)}) AS blanks, COUNT(DISTINCT ${Q(x.name)}) AS distinct_values, CAST(MIN(${Q(x.name)}) AS VARCHAR) AS min, CAST(MAX(${Q(x.name)}) AS VARCHAR) AS max FROM ${F(c)}`).join('\nUNION ALL\n') + ';', '', '-- DuckDB also has a one-line profile:', `-- SUMMARIZE ${F(c)};`].join('\n'),
      steps: ['One SELECT per column: COUNT(*) − COUNT(col) is the number of NULLs, COUNT(DISTINCT col) the different values.', 'MIN and MAX are cast to text so every column fits one result; UNION ALL stacks them.', 'In DuckDB, SUMMARIZE table gives a similar profile with averages and quartiles.'],
    };
    if (lang === 'm') return {
      code: mLet([
        mSource(c),
        ['Profile', 'Table.FromRecords(List.Transform(Table.ColumnNames(Source), (name) =>\n    let values = Table.Column(Source, name), filled = List.Select(values, each _ <> null and _ <> "")\n    in [Column = name, Rows = List.Count(values), Blanks = List.Count(values) - List.Count(filled), Distinct = List.Count(List.Distinct(filled)), Min = List.Min(filled), Max = List.Max(filled)]))'],
      ]),
      steps: ['Table.ColumnNames lists the columns; List.Transform builds one record per column.', 'Blanks are values that are null or empty text; Distinct counts the different filled values.', 'Table.FromRecords turns the records into a table. In Power Query Desktop, View > Column quality and Column profile show the same on screen.'],
    };
    return {
      code: [
        ...pyHead(c),
        'result = pd.DataFrame({',
        '    "Type": df.dtypes.astype(str),',
        '    "Rows": len(df),',
        '    "Blanks": df.isna().sum(),',
        '    "Blank %": (df.isna().mean() * 100).round(1),',
        '    "Distinct": df.nunique(),',
        '    "Min": df.apply(lambda s: s.dropna().min() if s.notna().any() else None),',
        '    "Max": df.apply(lambda s: s.dropna().max() if s.notna().any() else None),',
        '}).reset_index(names="Column")',
        'print(df.describe().T)  # count, mean, std and quartiles of the number columns',
        ...pyTail,
      ].join('\n'),
      steps: ['isna().sum() counts the blanks per column and isna().mean() their share.', 'nunique() counts the different values.', 'describe() prints count, mean, standard deviation and quartiles for the number columns.'],
    };
  },
});

// Summary statistics
R.push({
  id: 'stats', name: 'Summary statistics', needs: ['num'],
  match: t => (/\b(statistics|stats|median|standard deviation|std ?dev|stdev|variance|percentiles?|quartiles?|iqr|distribution|spread|descriptive)\b/.test(t) && !/\b(outlier|anomal)/.test(t) ? 7 : 0),
  said: c => `Summary statistics of ${c.num}${c.cat && /\bby\b|\bper\b|\beach\b/.test(c.text) ? ` for each ${c.cat}` : ''}: count, total, average, median, smallest, largest, standard deviation and quartiles.`,
  write: (lang, c) => {
    const v = c.num!, by = c.cat && /\bby\b|\bper\b|\beach\b/.test(c.text) ? c.cat : undefined;
    if (lang === 'dax') {
      const parts = [`"Count", COUNT(${C(c, v)})`, `"Total", SUM(${C(c, v)})`, `"Average", AVERAGE(${C(c, v)})`, `"Median", MEDIAN(${C(c, v)})`, `"Min", MIN(${C(c, v)})`, `"Max", MAX(${C(c, v)})`, `"Std Dev", STDEV.S(${C(c, v)})`, `"25th %", PERCENTILE.INC(${C(c, v)}, 0.25)`, `"75th %", PERCENTILE.INC(${C(c, v)}, 0.75)`];
      return {
        code: ['EVALUATE', by ? `SUMMARIZECOLUMNS(${C(c, by)},\n    ${parts.join(',\n    ')}\n)` : `ROW(\n    ${parts.join(',\n    ')}\n)`].join('\n'),
        steps: [by ? `SUMMARIZECOLUMNS gives one row per ${by}, each statistic worked out for its rows.` : 'ROW makes a single row with every statistic.', 'STDEV.S is the sample standard deviation (STDEV.P for a whole population); PERCENTILE.INC(…, 0.25) and 0.75 are the quartiles.', 'MEDIAN and percentiles are not thrown off by a few very big values the way the average is.'],
      };
    }
    if (lang === 'sql') return {
      code: ['SELECT', ...(by ? [`  ${Q(by)},`] : []), `  COUNT(${Q(v)}) AS count,`, `  SUM(${Q(v)}) AS total,`, `  AVG(${Q(v)}) AS average,`, `  MEDIAN(${Q(v)}) AS median,`, `  MIN(${Q(v)}) AS min,`, `  MAX(${Q(v)}) AS max,`, `  STDDEV_SAMP(${Q(v)}) AS std_dev,`, `  QUANTILE_CONT(${Q(v)}, 0.25) AS p25,`, `  QUANTILE_CONT(${Q(v)}, 0.75) AS p75`, `FROM ${F(c)}${by ? `\nGROUP BY ${Q(by)}\nORDER BY ${Q(by)}` : ''};`].join('\n'),
      steps: ['Each line is one aggregate; QUANTILE_CONT interpolates between values like PERCENTILE.INC in Excel.', 'In SQL Server use PERCENTILE_CONT(0.25) WITHIN GROUP (ORDER BY x) OVER () instead; MEDIAN and QUANTILE_CONT are DuckDB and Postgres-style names.'],
    };
    if (lang === 'm') {
      const aggs = `{{"Count", each List.Count(List.RemoveNulls(${mRec(v)})), Int64.Type}, {"Total", each List.Sum(${mRec(v)}), type number}, {"Average", each List.Average(${mRec(v)}), type number}, {"Median", each List.Median(${mRec(v)}), type number}, {"Min", each List.Min(${mRec(v)}), type number}, {"Max", each List.Max(${mRec(v)}), type number}, {"Std Dev", each List.StandardDeviation(List.RemoveNulls(${mRec(v)})), type number}}`;
      return {
        code: mLet([mSource(c), ...(by ? [['Statistics', `Table.Group(Source, {${mText(by)}}, ${aggs})`] as [string, string]] : [['Grouped', `Table.Group(Table.AddColumn(Source, "All", each "All"), {"All"}, ${aggs})`] as [string, string], ['Statistics', 'Table.RemoveColumns(Grouped, {"All"})'] as [string, string]])]),
        steps: [by ? `Table.Group makes one row per ${by}.` : 'Grouping on a constant column puts every row in one group, so the result is one row.', 'Each pair is a column name and the list function that works it out; List.StandardDeviation is the sample standard deviation.'],
      };
    }
    return {
      code: [...pyHead(c), by ? `result = df.groupby(${P(by)})[${P(v)}].describe()` : `result = df[${P(v)}].describe().to_frame()`, by ? `result["median"] = df.groupby(${P(by)})[${P(v)}].median()` : `result.loc["median"] = df[${P(v)}].median()`, ...pyTail].join('\n'),
      steps: ['describe() gives count, mean, std, min, the quartiles (25%, 50%, 75%) and max in one call.', 'The 50% row is the median; it is added by name too.'],
    };
  },
});

// Outliers
R.push({
  id: 'outliers', name: 'Find outliers', needs: ['num'],
  match: t => (/\b(outliers?|anomal(y|ies|ous)|unusual|abnormal|extreme values?|z-?scores?|stand out|odd values|spikes?)\b/.test(t) ? 9 : 0),
  said: c => `Rows where ${c.num} is unusually high or low: more than ${zLimit(c)} standard deviations from the average (a z-score).`,
  write: (lang, c) => {
    const v = c.num!, z = zLimit(c);
    if (lang === 'dax') return {
      code: [`// Rows of ${c.table} whose ${v} is more than ${z} standard deviations from the average`, 'EVALUATE', 'FILTER(', `    ADDCOLUMNS(${T(c)}, "Z-Score", DIVIDE(${C(c, v)} - AVERAGE(${C(c, v)}), STDEV.P(${C(c, v)}))),`, `    ABS([Z-Score]) > ${z}`, ')', 'ORDER BY [Z-Score] DESC'].join('\n'),
      steps: ['The z-score is how many standard deviations a value is from the average: 0 is average, 2 is far above it, −2 far below.', 'AVERAGE and STDEV.P inside ADDCOLUMNS see the whole column, so every row is compared with all rows.', `FILTER keeps rows beyond ±${z}.`],
    };
    if (lang === 'sql') return {
      code: ['WITH s AS (', `  SELECT AVG(${Q(v)}) AS mean, STDDEV_POP(${Q(v)}) AS sd FROM ${F(c)}`, ')', 'SELECT t.*,', `  (t.${Q(v)} - s.mean) / NULLIF(s.sd, 0) AS z_score`, `FROM ${F(c)} AS t CROSS JOIN s`, `WHERE ABS((t.${Q(v)} - s.mean) / NULLIF(s.sd, 0)) > ${z}`, 'ORDER BY z_score DESC;'].join('\n'),
      steps: ['s works out the average and standard deviation once.', 'CROSS JOIN puts them beside every row; the WHERE keeps the rows far from the average.', 'NULLIF stops a divide by zero when every value is the same.'],
    };
    if (lang === 'm') return {
      code: mLet([
        mSource(c),
        ['Values', `List.RemoveNulls(Source[${v}])`],
        ['Mean', 'List.Average(Values)'],
        // the population standard deviation, as STDEV.P in DAX (List.StandardDeviation is the sample one)
        ['Std Dev', 'Number.Sqrt(List.Average(List.Transform(Values, each Number.Power(_ - Mean, 2))))'],
        ['Added Z', `Table.AddColumn(Source, "Z-Score", each if ${mRec(v)} = null or #"Std Dev" = 0 then null else (${mRec(v)} - Mean) / #"Std Dev", type number)`],
        ['Outliers', `Table.SelectRows(#"Added Z", each [#"Z-Score"] <> null and Number.Abs([#"Z-Score"]) > ${z})`],
      ]),
      steps: ['Mean and Std Dev are single-number steps worked out from the column.', 'Added Z works out each row\'s z-score; Outliers keeps those beyond ±' + z + '.'],
    };
    return {
      code: [...pyHead(c), `x = ${pcol(v)}`, 'df["Z-Score"] = (x - x.mean()) / x.std(ddof=0)', `result = df[df["Z-Score"].abs() > ${z}].sort_values("Z-Score", ascending=False)`, '', '# The IQR rule is another common test: below Q1 - 1.5*IQR or above Q3 + 1.5*IQR', 'q1, q3 = x.quantile([0.25, 0.75])', 'iqr_outliers = df[(x < q1 - 1.5 * (q3 - q1)) | (x > q3 + 1.5 * (q3 - q1))]', 'print(f"{len(result)} by z-score, {len(iqr_outliers)} by the IQR rule")', ...pyTail].join('\n'),
      steps: ['The z-score compares each value with the average, in standard deviations.', 'The IQR rule uses quartiles instead, so a few huge values do not hide the others; the print line compares the two.'],
    };
  },
  checks: () => ['With few rows, one big value raises the standard deviation and can hide itself; try a limit of 2, or the IQR rule in the Python version.'],
});
function zLimit(c: RCtx): number { const m = /\b(\d(?:\.\d)?)\s*(standard deviations?|std|sd|sigma)\b/.exec(c.text); return m ? Number(m[1]) : 2; }

// Date table
R.push({
  id: 'dateTable', name: 'Date (calendar) table', needs: [],
  match: t => (/\b(date|calendar|time)\s*(table|dimension|dim)\b|\bdim ?date\b|\bcalendar\b/.test(t) ? 10 : 0),
  said: c => { const r = dateRange(c); return `A date table from ${r.from.iso} to ${r.to.iso}${c.date ? ` (whole years around ${c.date})` : ''}, with year, quarter, month, month name, year-month and weekday.`; },
  write: (lang, c) => {
    const r = dateRange(c);
    if (lang === 'dax') return {
      code: ['// Add it with New table, then mark it as a date table and relate Date to your date column', 'EVALUATE', 'ADDCOLUMNS(', `    CALENDAR(DATE(${r.from.y}, ${r.from.m}, ${r.from.d}), DATE(${r.to.y}, ${r.to.m}, ${r.to.d})),`, '    "Year", YEAR([Date]),', '    "Quarter", "Q" & QUARTER([Date]),', '    "Month No", MONTH([Date]),', '    "Month", FORMAT([Date], "mmm"),', '    "Year Month", FORMAT([Date], "yyyy-mm"),', '    "Weekday No", WEEKDAY([Date], 2),', '    "Weekday", FORMAT([Date], "ddd")', ')'].join('\n'),
      steps: ['CALENDAR makes one row per day between the two dates (whole years, as time intelligence needs).', 'ADDCOLUMNS adds the parts people filter and group by.', 'WEEKDAY(…, 2) numbers Monday as 1; sort the Month column by Month No so months are not alphabetical.', c.date ? `CALENDAR(DATE(YEAR(MIN(${C(c, c.date)})), 1, 1), DATE(YEAR(MAX(${C(c, c.date)})), 12, 31)) grows with the data instead of fixed dates.` : 'Swap the fixed dates for MIN and MAX of your date column so it grows with the data.'],
    };
    if (lang === 'sql') return {
      code: ['SELECT', '  CAST(d AS DATE) AS date,', '  year(d) AS year,', "  'Q' || quarter(d) AS quarter,", '  month(d) AS month_no,', "  strftime(d, '%b') AS month,", "  strftime(d, '%Y-%m') AS year_month,", '  isodow(d) AS weekday_no,', "  strftime(d, '%a') AS weekday", `FROM range(DATE '${r.from.iso}', DATE '${r.to.iso}' + INTERVAL 1 DAY, INTERVAL 1 DAY) AS t(d)`, 'ORDER BY date;'].join('\n'),
      steps: ['range(start, end, INTERVAL 1 DAY) makes one row per day (DuckDB); in Postgres use generate_series, in SQL Server a recursive CTE.', 'isodow numbers Monday as 1.'],
    };
    if (lang === 'm') return {
      code: mLet([
        ['Start', `#date(${r.from.y}, ${r.from.m}, ${r.from.d})`],
        ['End', `#date(${r.to.y}, ${r.to.m}, ${r.to.d})`],
        ['Dates', 'List.Dates(Start, Duration.Days(End - Start) + 1, #duration(1, 0, 0, 0))'],
        ['Table', 'Table.FromList(Dates, Splitter.SplitByNothing(), type table [Date = date])'],
        ['Added Year', 'Table.AddColumn(Table, "Year", each Date.Year([Date]), Int64.Type)'],
        ['Added Quarter', 'Table.AddColumn(#"Added Year", "Quarter", each "Q" & Text.From(Date.QuarterOfYear([Date])), type text)'],
        ['Added Month No', 'Table.AddColumn(#"Added Quarter", "Month No", each Date.Month([Date]), Int64.Type)'],
        ['Added Month', 'Table.AddColumn(#"Added Month No", "Month", each Date.ToText([Date], "MMM"), type text)'],
        ['Added Year Month', 'Table.AddColumn(#"Added Month", "Year Month", each Date.ToText([Date], "yyyy-MM"), type text)'],
        ['Added Weekday', 'Table.AddColumn(#"Added Year Month", "Weekday", each Date.ToText([Date], "ddd"), type text)'],
      ]),
      steps: ['List.Dates makes the list of days; Table.FromList turns it into a typed Date column.', 'Each Added step is one column of the calendar.', c.date ? `To follow the data, set Start to Date.StartOfYear(List.Min(${c.table}[${c.date}])).` : ''].filter(Boolean),
    };
    return {
      code: ['import pandas as pd', '', `d = pd.date_range("${r.from.iso}", "${r.to.iso}", freq="D")`, 'result = pd.DataFrame({', '    "Date": d,', '    "Year": d.year,', '    "Quarter": "Q" + d.quarter.astype(str),', '    "Month No": d.month,', '    "Month": d.strftime("%b"),', '    "Year Month": d.strftime("%Y-%m"),', '    "Weekday": d.strftime("%a"),', '})', ...pyTail].join('\n'),
      steps: ['pd.date_range makes one row per day; the other columns come from the date\'s parts.'],
    };
  },
  runs: true,
});
function dateRange(c: RCtx) {
  const xs = c.date ? numsOf(c, c.date) : [];
  const yr = (n: number) => isoOf(n).y;
  const y1 = xs.length ? yr(Math.min(...xs)) : new Date().getFullYear(), y2 = xs.length ? yr(Math.max(...xs)) : y1;
  const iso = (y: number, m: number, d: number) => ({ y, m, d, iso: `${y}-${String(m).padStart(2, '0')}-${String(d).padStart(2, '0')}` });
  return { from: iso(y1, 1, 1), to: iso(y2, 12, 31) };
}

// Date parts and date differences
R.push({
  id: 'dateParts', name: 'Year, quarter, month and weekday from a date', needs: ['date'],
  match: t => (/\b(extract|get|add|split|pull|derive|break)\b[^.]*\b(year|month|quarter|weekday|day name|week number|day of week)\b|\b(day of week|weekday|month name)\s+(column|from)\b|\bdate parts?\b/.test(t) ? 8 : 0),
  said: c => `New columns from ${c.date}: Year, Quarter, Month, Month Name and Weekday.`,
  write: (lang, c) => {
    const d = c.date!;
    if (lang === 'dax') return { code: ['EVALUATE', `ADDCOLUMNS(${T(c)},`, `    "Year", YEAR(${C(c, d)}),`, `    "Quarter", "Q" & QUARTER(${C(c, d)}),`, `    "Month", MONTH(${C(c, d)}),`, `    "Month Name", FORMAT(${C(c, d)}, "mmmm"),`, `    "Weekday", FORMAT(${C(c, d)}, "dddd")`, ')'].join('\n'), steps: ['YEAR, QUARTER and MONTH return numbers; FORMAT with "mmmm" or "dddd" returns the name.', 'Each part can be saved as a calculated column; a date table does this once for every date table.'] };
    if (lang === 'sql') return { code: ['SELECT *,', `  year(${Q(d)}) AS year,`, `  'Q' || quarter(${Q(d)}) AS quarter,`, `  month(${Q(d)}) AS month,`, `  monthname(${Q(d)}) AS month_name,`, `  dayname(${Q(d)}) AS weekday`, `FROM ${F(c)};`].join('\n'), steps: ['year(), quarter(), month(), monthname() and dayname() take the parts of the date (DuckDB; EXTRACT(YEAR FROM d) works in most databases).'] };
    if (lang === 'm') return { code: mLet([mSource(c), ['Added Year', `Table.AddColumn(Source, "Year", each Date.Year(Date.From(${mRec(d)})), Int64.Type)`], ['Added Quarter', `Table.AddColumn(#"Added Year", "Quarter", each "Q" & Text.From(Date.QuarterOfYear(Date.From(${mRec(d)}))), type text)`], ['Added Month', `Table.AddColumn(#"Added Quarter", "Month", each Date.Month(Date.From(${mRec(d)})), Int64.Type)`], ['Added Month Name', `Table.AddColumn(#"Added Month", "Month Name", each Date.MonthName(Date.From(${mRec(d)})), type text)`], ['Added Weekday', `Table.AddColumn(#"Added Month Name", "Weekday", each Date.DayOfWeekName(Date.From(${mRec(d)})), type text)`]]), steps: ['Date.From makes sure the value is a date; Date.Year, Date.QuarterOfYear, Date.Month, Date.MonthName and Date.DayOfWeekName take the parts (Add Column > Date in the ribbon).'] };
    return { code: [...pyHead(c), `d = ${pyDate(c)}`, 'df["Year"] = d.dt.year', 'df["Quarter"] = "Q" + d.dt.quarter.astype(str)', 'df["Month"] = d.dt.month', 'df["Month Name"] = d.dt.month_name()', 'df["Weekday"] = d.dt.day_name()', 'result = df', ...pyTail].join('\n'), steps: ['pd.to_datetime makes sure the column is a date; the .dt accessor gives its parts.'] };
  },
});

R.push({
  id: 'dateDiff', name: 'Days between dates', needs: ['date'],
  match: t => (/\b(days? between|date diff(erence)?|datediff|days since|days until|days to|how (long|old)|age|aging|ageing|tenure|overdue|elapsed|duration)\b/.test(t) ? 8 : 0),
  said: c => (c.dates.length >= 2 && c.said.filter(x => c.dates.includes(x)).length >= 2 ? `Days between ${c.said.filter(x => c.dates.includes(x))[0]} and ${c.said.filter(x => c.dates.includes(x))[1]} for each row.` : `Days from ${c.date} to today for each row, and an age band.`),
  write: (lang, c) => {
    const two = c.said.filter(x => c.dates.includes(x));
    const a = two.length >= 2 ? two[0] : c.date!, b = two.length >= 2 ? two[1] : null;
    if (lang === 'dax') return { code: ['EVALUATE', `ADDCOLUMNS(${T(c)},`, `    "Days", DATEDIFF(${C(c, a)}, ${b ? C(c, b) : 'TODAY()'}, DAY)${b ? '' : ','}`, ...(b ? [] : [`    "Age Band", VAR d = DATEDIFF(${C(c, a)}, TODAY(), DAY) RETURN SWITCH(TRUE(), d <= 30, "0-30", d <= 60, "31-60", d <= 90, "61-90", "90+")`]), ')'].join('\n'), steps: [`DATEDIFF(start, end, DAY) counts whole days from ${a} to ${b ?? 'today (TODAY())'}; use MONTH or YEAR for other units.`, ...(b ? [] : ['Age Band groups the days the way an ageing report does; change the limits to suit.'])] };
    if (lang === 'sql') return { code: ['SELECT *,', `  date_diff('day', ${Q(a)}, ${b ? Q(b) : 'CURRENT_DATE'}) AS days${b ? '' : ','}`, ...(b ? [] : [`  CASE WHEN date_diff('day', ${Q(a)}, CURRENT_DATE) <= 30 THEN '0-30' WHEN date_diff('day', ${Q(a)}, CURRENT_DATE) <= 60 THEN '31-60' WHEN date_diff('day', ${Q(a)}, CURRENT_DATE) <= 90 THEN '61-90' ELSE '90+' END AS age_band`]), `FROM ${F(c)};`].join('\n'), steps: [`date_diff('day', start, end) counts days (DuckDB; DATEDIFF(day, a, b) in SQL Server, b - a in Postgres).`] };
    if (lang === 'm') return { code: mLet([mSource(c), ['Added Days', `Table.AddColumn(Source, "Days", each Duration.Days(${b ? `Date.From(${mRec(b)})` : 'Date.From(DateTime.LocalNow())'} - Date.From(${mRec(a)})), Int64.Type)`], ...(b ? [] : [['Added Age Band', 'Table.AddColumn(#"Added Days", "Age Band", each if [Days] <= 30 then "0-30" else if [Days] <= 60 then "31-60" else if [Days] <= 90 then "61-90" else "90+", type text)'] as [string, string]])]), steps: ['Subtracting two dates gives a duration; Duration.Days turns it into a number of days.', ...(b ? [] : ['DateTime.LocalNow() is the time of the refresh, so the days move on each refresh.'])] };
    return { code: [...pyHead(c), `start = pd.to_datetime(df[${P(a)}])`, `end = ${b ? `pd.to_datetime(df[${P(b)}])` : 'pd.Timestamp.today().normalize()'}`, 'df["Days"] = (end - start).dt.days', ...(b ? [] : ['df["Age Band"] = pd.cut(df["Days"], [-float("inf"), 30, 60, 90, float("inf")], labels=["0-30", "31-60", "61-90", "90+"])']), 'result = df', ...pyTail].join('\n'), steps: ['Subtracting dates gives a time difference; .dt.days takes the whole days.'] };
  },
  checks: () => ['"Today" moves every day, so the numbers change each time it runs.'],
});

// Last N days / months
R.push({
  id: 'lastN', name: 'Rows in the last N days or months', needs: ['date'],
  match: t => (/\b(last|past|previous|recent|latest|trailing)\s+(\d+|one|two|three|six|twelve)\s+(days?|weeks?|months?|years?|quarters?)\b|\b(last|this|previous) (month|quarter|year)\b/.test(t) ? 7 : 0),
  said: c => { const p = period(c); return `Rows of ${c.table} in the last ${p.n} ${p.unit}${p.n > 1 ? 's' : ''}, counted back from the latest ${c.date} in the data.`; },
  write: (lang, c) => {
    const p = period(c), d = c.date!, months = p.unit === 'month' ? p.n : p.unit === 'quarter' ? p.n * 3 : p.unit === 'year' ? p.n * 12 : 0, days = p.unit === 'day' ? p.n : p.unit === 'week' ? p.n * 7 : 0;
    if (lang === 'dax') return { code: [`// The last ${p.n} ${p.unit}(s) up to the latest date in the data (use TODAY() for "up to today")`, 'EVALUATE', `VAR LastDate = MAXX(ALL(${T(c)}), ${C(c, d)})`, months ? `VAR StartDate = EDATE(LastDate, -${months})` : `VAR StartDate = LastDate - ${days}`, 'RETURN', `    FILTER(${T(c)}, ${C(c, d)} > StartDate && ${C(c, d)} <= LastDate)`].join('\n'), steps: [`LastDate is the latest ${d} in the whole table.`, months ? `EDATE moves back ${months} month(s), keeping the day of the month.` : `Dates are numbers of days, so subtracting ${days} moves back ${days} days.`, 'FILTER keeps rows after the start and up to the latest date.'] };
    if (lang === 'sql') return { code: ['SELECT *', `FROM ${F(c)}`, `WHERE ${Q(d)} > (SELECT MAX(${Q(d)}) FROM ${F(c)}) - INTERVAL ${months ? `${months} MONTH` : `${days} DAY`}`, `ORDER BY ${Q(d)};`].join('\n'), steps: [`The subquery finds the latest ${d}; INTERVAL moves back from it.`, 'Use CURRENT_DATE instead of the subquery to count back from today.'] };
    if (lang === 'm') return { code: mLet([mSource(c), ['Last Date', `List.Max(List.Transform(Source[${d}], each Date.From(_)))`], ['Start Date', months ? `Date.AddMonths(#"Last Date", -${months})` : `Date.AddDays(#"Last Date", -${days})`], ['Kept Recent', `Table.SelectRows(Source, each Date.From(${mRec(d)}) > #"Start Date")`]]), steps: ['Last Date is the latest date in the column; Start Date moves back from it.', 'Kept Recent keeps the rows after the start date (Date.From(DateTime.LocalNow()) counts back from today instead).'] };
    return { code: [...pyHead(c), `d = ${pyDate(c)}`, `start = d.max() - ${months ? `pd.DateOffset(months=${months})` : `pd.Timedelta(days=${days})`}`, 'result = df[d > start].sort_values(' + P(d) + ')', ...pyTail].join('\n'), steps: ['d.max() is the latest date; DateOffset/Timedelta moves back from it.', 'pd.Timestamp.today() instead of d.max() counts back from today.'] };
  },
});
function period(c: RCtx): { n: number; unit: 'day' | 'week' | 'month' | 'quarter' | 'year' } {
  const w: Record<string, number> = { one: 1, two: 2, three: 3, six: 6, twelve: 12 };
  const m = /\b(?:last|past|previous|recent|latest|trailing)\s+(\d+|one|two|three|six|twelve)\s+(day|week|month|quarter|year)s?\b/.exec(c.text);
  if (m) return { n: w[m[1]] ?? Number(m[1]), unit: m[2] as 'day' };
  const one = /\b(?:last|this|previous) (month|quarter|year)\b/.exec(c.text);
  return { n: 1, unit: (one?.[1] ?? 'month') as 'month' };
}

// Text: split, combine, clean
R.push({
  id: 'split', name: 'Split a text column', needs: ['text'],
  match: t => (/\bsplit\b/.test(t) && !/\bsplit (by|the data|into (train|test))\b/.test(t) ? 7 : /\b(first|last) name\b/.test(t) ? 6 : 0),
  said: c => `${splitCol(c)} split at "${splitDelim(c)}" into ${splitCol(c)} 1 and ${splitCol(c)} 2.`,
  write: (lang, c) => {
    const col = splitCol(c), dl = splitDelim(c), a = `${col} 1`, b = `${col} 2`;
    if (lang === 'dax') return { code: ['EVALUATE', `ADDCOLUMNS(${T(c)},`, `    ${daxText(a)}, VAR s = ${C(c, col)} VAR p = SEARCH(${daxText(dl)}, s, 1, 0) RETURN IF(p = 0, s, LEFT(s, p - 1)),`, `    ${daxText(b)}, VAR s = ${C(c, col)} VAR p = SEARCH(${daxText(dl)}, s, 1, 0) RETURN IF(p = 0, BLANK(), MID(s, p + ${dl.length}, LEN(s)))`, ')'].join('\n'), steps: [`SEARCH finds the first "${dl}" (0 when there is none, thanks to the last argument).`, 'LEFT takes the text before it, MID the text after it; with no delimiter the whole text stays in the first part.'] };
    if (lang === 'sql') return { code: ['SELECT *,', `  split_part(${Q(col)}, ${sqlText(dl)}, 1) AS ${Q(a)},`, `  NULLIF(substr(${Q(col)}, length(split_part(${Q(col)}, ${sqlText(dl)}, 1)) + ${dl.length + 1}), '') AS ${Q(b)}`, `FROM ${F(c)};`].join('\n'), steps: [`split_part(text, '${dl}', 1) is the part before the first delimiter.`, 'The second part is everything after it (so "Mary Ann Smith" keeps "Ann Smith" together).'] };
    if (lang === 'm') return { code: mLet([mSource(c), ['Split', `Table.SplitColumn(Source, ${mText(col)}, Splitter.SplitTextByEachDelimiter({${mText(dl)}}, QuoteStyle.Csv, false), {${mText(a)}, ${mText(b)}})`]]), steps: ['Splitter.SplitTextByEachDelimiter splits at the first delimiter only (false = from the left), into two columns.', 'This is Split Column > By Delimiter > Left-most delimiter in the ribbon.'] };
    return { code: [...pyHead(c), `parts = df[${P(col)}].astype("string").str.split(${P(dl)}, n=1, expand=True)`, `df[${P(a)}] = parts[0]`, `df[${P(b)}] = parts[1] if parts.shape[1] > 1 else pd.NA`, 'result = df', ...pyTail].join('\n'), steps: ['str.split(…, n=1, expand=True) splits at the first delimiter only, into two columns.'] };
  },
});
function splitCol(c: RCtx): string {
  const said = c.said.find(x => c.texts.includes(x));
  if (said) return said;
  return c.texts.find(x => c.values(x).some(v => typeof v === 'string' && /[ ,;|/-]/.test(v.trim()))) ?? c.texts[0] ?? c.cols[0].name;
}
function splitDelim(c: RCtx): string {
  const m = /\b(?:by|on|at)\s+(?:the\s+)?(?:a\s+)?(comma|space|dash|hyphen|slash|semicolon|pipe|underscore|["'](.+?)["'])/.exec(c.text);
  const map: Record<string, string> = { comma: ',', space: ' ', dash: '-', hyphen: '-', slash: '/', semicolon: ';', pipe: '|', underscore: '_' };
  if (m) return m[2] ?? map[m[1]];
  const vals = c.values(splitCol(c)).filter((v): v is string => typeof v === 'string');
  for (const d of [', ', ',', ' - ', '-', '/', '|', ';', ' ']) if (vals.some(v => v.trim().includes(d))) return d;
  return ' ';
}

R.push({
  id: 'combine', name: 'Combine text columns', needs: ['text'],
  match: t => (/\b(combine|concat|concatenate|join|merge|glue|put together)\b[^.]*\b(columns?|fields?|names?|text|address|key)\b/.test(t) && !/\btables?\b/.test(t) ? 7 : 0),
  said: c => `A new column joining ${words(combineCols(c))} with " - " between them.`,
  write: (lang, c) => {
    const cs = combineCols(c), name = cs.join(' & ');
    if (lang === 'dax') return { code: ['EVALUATE', `ADDCOLUMNS(${T(c)}, ${daxText(name)}, ${cs.map(x => C(c, x)).join(' & " - " & ')})`].join('\n'), steps: ['& joins text in DAX; numbers and dates are turned into text automatically.', 'COMBINEVALUES(" - ", …) does the same and is faster for relationship keys.'] };
    if (lang === 'sql') return { code: [`SELECT *, concat_ws(' - ', ${cs.map(Q).join(', ')}) AS ${Q(name)}`, `FROM ${F(c)};`].join('\n'), steps: ['concat_ws puts the separator between the values and skips NULLs (|| would make the whole result NULL).'] };
    if (lang === 'm') return { code: mLet([mSource(c), ['Added Combined', `Table.AddColumn(Source, ${mText(name)}, each Text.Combine(List.Transform({${cs.map(x => mRec(x)).join(', ')}}, each if _ = null then null else Text.From(_)), " - "), type text)`]]), steps: ['Text.From turns numbers and dates into text; Text.Combine joins the list with " - " and skips nulls.'] };
    return { code: [...pyHead(c), `df[${P(name)}] = df[[${cs.map(P).join(', ')}]].astype("string").agg(lambda r: " - ".join(x for x in r if pd.notna(x)), axis=1)`, 'result = df', ...pyTail].join('\n'), steps: ['astype("string") turns every column into text; join puts " - " between the values that are not blank.'] };
  },
});
function combineCols(c: RCtx): string[] { const s = c.said.length >= 2 ? c.said : [...c.said, ...c.texts.filter(x => !c.said.includes(x))]; return s.slice(0, 3).length >= 2 ? s.slice(0, 3) : c.cols.slice(0, 2).map(x => x.name); }

R.push({
  id: 'clean', name: 'Clean up text', needs: ['text'],
  match: t => (/\b(clean|cleanup|clean up|trim|tidy|proper case|title case|upper ?case|lower ?case|capitali[sz]e|remove (extra |leading |trailing )?(spaces|whitespace)|standardi[sz]e|normali[sz]e)\b/.test(t) && !/\bdup/.test(t) ? 7 : 0),
  said: c => `${words(cleanCols(c))} trimmed of extra spaces and written in ${caseOf(c)} case.`,
  write: (lang, c) => {
    const cs = cleanCols(c), k = caseOf(c);
    const dax = (x: string) => { const s = `TRIM(${C(c, x)})`; return k === 'upper' ? `UPPER(${s})` : k === 'lower' ? `LOWER(${s})` : `VAR s = ${s} RETURN UPPER(LEFT(s, 1)) & LOWER(MID(s, 2, LEN(s)))`; };
    if (lang === 'dax') return { code: ['EVALUATE', `SELECTCOLUMNS(${T(c)},`, c.cols.map(x => `    ${daxText(x.name)}, ${cs.includes(x.name) ? dax(x.name) : C(c, x.name)}`).join(',\n'), ')'].join('\n'), steps: ['TRIM removes spaces at the ends and doubles inside.', k === 'proper' ? 'DAX has no PROPER: the first letter is made capital and the rest small (only the first word gets a capital; Power Query\'s Text.Proper does every word).' : `${k === 'upper' ? 'UPPER' : 'LOWER'} changes the case.`, 'Cleaning is usually best done in Power Query, before the data reaches the model.'] };
    const sqlF = (x: string) => { const s = `trim(regexp_replace(${Q(x)}, '\\s+', ' ', 'g'))`; return k === 'upper' ? `upper(${s})` : k === 'lower' ? `lower(${s})` : `upper(left(${s}, 1)) || lower(substr(${s}, 2))`; };
    if (lang === 'sql') return { code: ['SELECT', c.cols.map(x => `  ${cs.includes(x.name) ? `${sqlF(x.name)} AS ${Q(x.name)}` : Q(x.name)}`).join(',\n'), `FROM ${F(c)};`].join('\n'), steps: ["regexp_replace(…, '\\s+', ' ', 'g') turns runs of spaces, tabs and line breaks into one space; trim removes them at the ends.", `${k === 'proper' ? 'The first letter is made capital (DuckDB has no INITCAP; Postgres and Oracle do).' : `${k}() changes the case.`}`] };
    if (lang === 'm') return { code: mLet([mSource(c), ['Cleaned', `Table.TransformColumns(Source, {${cs.map(x => `{${mText(x)}, each if _ = null then null else ${k === 'upper' ? 'Text.Upper' : k === 'lower' ? 'Text.Lower' : 'Text.Proper'}(Text.Clean(Text.Trim(Text.From(_)))), type text}`).join(', ')}})`]]), steps: ['Text.Trim removes spaces at the ends, Text.Clean removes characters that do not print (like line breaks).', `${k === 'upper' ? 'Text.Upper' : k === 'lower' ? 'Text.Lower' : 'Text.Proper capitalises every word;'} changes the case (Transform > Format in the ribbon).`] };
    return { code: [...pyHead(c), `for col in [${cs.map(P).join(', ')}]:`, `    df[col] = df[col].astype("string").str.strip().str.replace(r"\\s+", " ", regex=True).str.${k === 'upper' ? 'upper' : k === 'lower' ? 'lower' : 'title'}()`, 'result = df', ...pyTail].join('\n'), steps: ['str.strip() trims the ends; replace(r"\\s+", " ") turns runs of spaces into one.', `str.${k === 'upper' ? 'upper' : k === 'lower' ? 'lower' : 'title'}() changes the case.`] };
  },
});
function cleanCols(c: RCtx): string[] { const s = c.said.filter(x => c.texts.includes(x)); return s.length ? s : c.texts.slice(0, 6); }
function caseOf(c: RCtx): 'upper' | 'lower' | 'proper' { return /\bupper ?case|capitals|caps\b/.test(c.text) ? 'upper' : /\blower ?case\b/.test(c.text) ? 'lower' : 'proper'; }

// Join two tables
R.push({
  id: 'join', name: 'Join two tables', needs: ['other'],
  match: (t, c) => (/\b(join|merge|lookup|look up|vlookup|xlookup|bring in|pull in|match|combine|enrich|relate)\b[^.]*\b(tables?|with|from|to|onto|against)\b/.test(t) && (c?.other || /\btables?\b/.test(t)) ? 9 : 0),
  said: c => (c.other ? `${c.table} with the columns of ${c.other.table} brought in, matched on ${c.other.key} (a left join: every row of ${c.table} stays).` : `${c.table} joined to another table on ${c.cat ?? c.cols[0].name}. Load the second table to run it.`),
  write: (lang, c) => {
    const o = c.other ?? { table: 'OtherTable', key: c.cat ?? c.cols[0].name, cols: ['Value'] };
    const OT = daxTableName(o.table), add = o.cols.filter(x => x !== o.key).slice(0, 5);
    if (lang === 'dax') return { code: [`// Each row of ${c.table} with ${words(add)} from ${o.table}, matched on ${o.key}`, 'EVALUATE', `ADDCOLUMNS(${T(c)},`, add.map(x => `    ${daxText(x)}, LOOKUPVALUE(${daxCol(o.table, x)}, ${daxCol(o.table, o.key)}, ${C(c, o.key)})`).join(',\n'), ')'].join('\n'), steps: [`LOOKUPVALUE finds the row of ${o.table} whose ${o.key} matches this row's, like XLOOKUP, and returns the column asked for.`, `It needs ${o.key} to be unique in ${o.table}; with a relationship between the tables, RELATED(${OT}[...]) does the same faster.`, 'Rows with no match get a blank: a left join.'] };
    if (lang === 'sql') return { code: [`SELECT a.*, ${add.map(x => `b.${Q(x)}`).join(', ')}`, `FROM ${F(c)} AS a`, `LEFT JOIN ${Q(o.table)} AS b`, `  ON a.${Q(o.key)} = b.${Q(o.key)};`].join('\n'), steps: [`LEFT JOIN keeps every row of ${c.table} and adds the matching row of ${o.table}; no match gives NULLs.`, 'INNER JOIN would keep only rows found in both. If the key repeats in the second table, rows multiply: check it is unique first.'] };
    if (lang === 'm') return { code: mLet([mSource(c), ['Other', `Excel.CurrentWorkbook(){[Name = ${mText(o.table)}]}[Content]`], ['Merged', `Table.NestedJoin(Source, {${mText(o.key)}}, Other, {${mText(o.key)}}, "Other", JoinKind.LeftOuter)`], ['Expanded', `Table.ExpandTableColumn(Merged, "Other", ${mList(add)})`]]), steps: ['Table.NestedJoin is Merge Queries: each row gets a small table of its matching rows from the other query.', 'JoinKind.LeftOuter keeps every row of the first table.', 'Table.ExpandTableColumn opens the matching columns into the row.'] };
    return { code: ['import pandas as pd', '', `left = meebi.table(${P(c.table)})`, `right = meebi.table(${P(o.table)})`, `result = left.merge(right[[${[o.key, ...add].map(P).join(', ')}]], on=${P(o.key)}, how="left", validate="many_to_one")`, ...pyTail].join('\n'), steps: ['merge(…, how="left") is a left join: every row of the first table, with matches from the second.', 'validate="many_to_one" stops with an error if the key repeats in the second table, instead of quietly duplicating rows.'] };
  },
  checks: c => (c.other ? [`Keys must match exactly (same spelling, no extra spaces, same type). Rows of ${c.table} with no match get blanks.`] : ['Only one table is loaded, so OtherTable is a stand-in: load the second table and rename it in the code.']),
});

// Unpivot and pivot
R.push({
  id: 'unpivot', name: 'Unpivot columns into rows', needs: ['num', 'num2'],
  match: t => (/\b(unpivot|melt|wide to long|columns (in)?to rows|long format|stack (the )?columns|normali[sz]e (the )?(table|columns))\b/.test(t) ? 10 : 0),
  said: c => `${words(unpCols(c))} turned from columns into rows: one row per original row and column, with Attribute (the column name) and Value.`,
  write: (lang, c) => {
    const u = unpCols(c), keep = c.cols.map(x => x.name).filter(x => !u.includes(x));
    if (lang === 'dax') return { code: ['EVALUATE', 'UNION(', u.map(x => `    SELECTCOLUMNS(${T(c)}, ${keep.map(k => `${daxText(k)}, ${C(c, k)}, `).join('')}"Attribute", ${daxText(x)}, "Value", ${C(c, x)})`).join(',\n'), ')'].join('\n'), steps: ['Each SELECTCOLUMNS keeps the other columns and takes one of the columns as Value, with its name as Attribute.', 'UNION stacks them. Power Query\'s Unpivot is the usual place for this; DAX shows the result.'] };
    if (lang === 'sql') return { code: [`UNPIVOT ${F(c)}`, `ON ${u.map(Q).join(', ')}`, 'INTO NAME attribute VALUE value;'].join('\n'), steps: ['UNPIVOT (DuckDB, SQL Server, Snowflake) turns the listed columns into attribute/value rows.', 'Elsewhere, one SELECT per column joined with UNION ALL does the same.'] };
    if (lang === 'm') return { code: mLet([mSource(c), ['Unpivoted', `Table.UnpivotOtherColumns(Source, ${mList(keep)}, "Attribute", "Value")`]]), steps: ['Table.UnpivotOtherColumns keeps the listed columns and unpivots all the others, so new columns added later are unpivoted too.'] };
    return { code: [...pyHead(c), `result = df.melt(id_vars=[${keep.map(P).join(', ')}], value_vars=[${u.map(P).join(', ')}], var_name="Attribute", value_name="Value")`, ...pyTail].join('\n'), steps: ['melt keeps id_vars and turns value_vars into Attribute/Value rows.'] };
  },
});
function unpCols(c: RCtx): string[] { const s = c.said.filter(x => c.nums.includes(x)); return (s.length >= 2 ? s : c.nums).slice(0, 8); }

R.push({
  id: 'pivot', name: 'Pivot rows into columns', needs: ['cat', 'cat2', 'num'],
  match: t => (/\b(pivot|crosstab|cross[- ]tab|cross[- ]tabulat|matrix|long to wide|rows (in)?to columns|wide format|spread)\b/.test(t) ? 8 : 0),
  said: c => `A grid with one row per ${c.cat}, one column per ${c.cat2}, and the total ${c.num} where they meet.`,
  write: (lang, c) => {
    const r = c.cat!, k = c.cat2!, v = c.num!;
    const vals = [...new Set(c.values(k).filter(x => x !== null && x !== '' && x !== undefined))].slice(0, 12) as (string | number)[];
    if (lang === 'dax') return { code: ['EVALUATE', `SUMMARIZECOLUMNS(${C(c, r)},`, vals.map(x => `    ${daxText(String(x))}, CALCULATE(SUM(${C(c, v)}), ${C(c, k)} = ${lit(x)})`).join(',\n') + ',', `    "Total", SUM(${C(c, v)})`, ')', `ORDER BY ${C(c, r)}`].join('\n'), steps: [`SUMMARIZECOLUMNS makes one row per ${r}.`, `Each column is CALCULATE with a filter on one ${k}; the values (${vals.slice(0, 4).join(', ')}${vals.length > 4 ? '…' : ''}) came from the data, so add new ones as they appear.`, 'In a report, a matrix visual with ' + k + ' on Columns does this without listing values.'] };
    if (lang === 'sql') return { code: ['SELECT', `  ${Q(r)},`, vals.map(x => `  SUM(CASE WHEN ${Q(k)} = ${sqlLit(x)} THEN ${Q(v)} END) AS ${Q(String(x))},`).join('\n'), `  SUM(${Q(v)}) AS total`, `FROM ${F(c)}`, `GROUP BY ${Q(r)}`, `ORDER BY ${Q(r)};`].join('\n'), steps: [`SUM(CASE WHEN … THEN ${v} END) adds up only the rows of one ${k}; this works in every database.`, `DuckDB also has PIVOT ${c.table} ON ${k} USING SUM(${v}) GROUP BY ${r}, which finds the values itself.`] };
    if (lang === 'm') return { code: mLet([mSource(c), ['Kept', `Table.SelectColumns(Source, {${mText(r)}, ${mText(k)}, ${mText(v)}})`], ['Pivoted', `Table.Pivot(Table.TransformColumns(Kept, {{${mText(k)}, Text.From, type text}}), List.Distinct(List.Transform(Kept[${k}], Text.From)), ${mText(k)}, ${mText(v)}, List.Sum)`]]), steps: ['Kept keeps just the three columns, so the others do not split the rows.', `Table.Pivot makes a column for each distinct ${k} (found when it refreshes) and adds up ${v} with List.Sum.`] };
    return { code: [...pyHead(c), `result = df.pivot_table(index=${P(r)}, columns=${P(k)}, values=${P(v)}, aggfunc="sum", fill_value=0, margins=True, margins_name="Total").reset_index()`, ...pyTail].join('\n'), steps: ['pivot_table makes one row per index value and one column per columns value; aggfunc="sum" adds them up.', 'margins=True adds a Total row and column; fill_value=0 shows 0 where there is nothing.'] };
  },
  checks: () => ['Blank cells in the DAX and SQL versions mean there were no rows for that pair.'],
});

// Correlation
R.push({
  id: 'corr', name: 'Correlation between two numbers', needs: ['num', 'num2'],
  match: t => (/\b(correlat\w*|relationship between|related to|r-?squared|pearson|does \w+ (affect|drive|impact))\b/.test(t) ? 9 : 0),
  said: c => `How closely ${c.num} and ${c.num2} move together: the Pearson correlation, from −1 to 1.`,
  write: (lang, c) => {
    const a = c.num!, b = c.num2!;
    if (lang === 'dax') return { code: ['EVALUATE', 'ROW("Correlation",', `    VAR t = FILTER(${T(c)}, NOT(ISBLANK(${C(c, a)})) && NOT(ISBLANK(${C(c, b)})))`, '    VAR n = COUNTROWS(t)', `    VAR ma = AVERAGEX(t, ${C(c, a)})`, `    VAR mb = AVERAGEX(t, ${C(c, b)})`, `    VAR cov = SUMX(t, (${C(c, a)} - ma) * (${C(c, b)} - mb))`, `    VAR sa = SQRT(SUMX(t, (${C(c, a)} - ma) ^ 2))`, `    VAR sb = SQRT(SUMX(t, (${C(c, b)} - mb) ^ 2))`, '    RETURN DIVIDE(cov, sa * sb),', '    "Rows", COUNTROWS(FILTER(' + T(c) + ', NOT(ISBLANK(' + C(c, a) + ')) && NOT(ISBLANK(' + C(c, b) + '))))', ')'].join('\n'), steps: ['DAX has no CORREL, so it is worked out: t keeps rows with both numbers, ma and mb are the averages.', 'cov adds up how the two move together; sa and sb are their spreads. Their ratio is Pearson\'s r.', 'Near 1: they rise together. Near −1: one rises as the other falls. Near 0: no straight-line link.'] };
    if (lang === 'sql') return { code: [`SELECT corr(${Q(a)}, ${Q(b)}) AS correlation, regr_slope(${Q(b)}, ${Q(a)}) AS slope, regr_r2(${Q(b)}, ${Q(a)}) AS r_squared, COUNT(*) AS rows`, `FROM ${F(c)}`, `WHERE ${Q(a)} IS NOT NULL AND ${Q(b)} IS NOT NULL;`].join('\n'), steps: ['corr() is Pearson\'s r; regr_slope says how much ' + b + ' changes per 1 of ' + a + '; regr_r2 is the share of the variation the line explains.'] };
    if (lang === 'm') return { code: mLet([mSource(c), ['Pairs', `Table.SelectRows(Source, each ${mRec(a)} <> null and ${mRec(b)} <> null)`], ['A', `Pairs[${a}]`], ['B', `Pairs[${b}]`], ['MeanA', 'List.Average(A)'], ['MeanB', 'List.Average(B)'], ['Cov', 'List.Sum(List.Transform(List.Positions(A), each (A{_} - MeanA) * (B{_} - MeanB)))'], ['SA', 'Number.Sqrt(List.Sum(List.Transform(A, each Number.Power(_ - MeanA, 2))))'], ['SB', 'Number.Sqrt(List.Sum(List.Transform(B, each Number.Power(_ - MeanB, 2))))'], ['Result', '#table({"Correlation", "Rows"}, {{Cov / (SA * SB), List.Count(A)}})']]), steps: ['Pairs keeps rows with both numbers; A and B are the two lists.', 'Cov, SA and SB are the parts of Pearson\'s formula; Result divides them.'] };
    return { code: [...pyHead(c), `pair = df[[${P(a)}, ${P(b)}]].dropna()`, `r = pair[${P(a)}].corr(pair[${P(b)}])`, `spearman = pair[${P(a)}].corr(pair[${P(b)}], method="spearman")`, 'result = pd.DataFrame([{"Correlation": r, "Spearman": spearman, "Rows": len(pair)}])', ...pyTail].join('\n'), steps: ['corr() is Pearson\'s r; method="spearman" uses ranks, so it also catches links that are not straight lines.'] };
  },
  checks: () => ['Correlation is not cause: two numbers can move together because a third one drives both.'],
});

// Trend and forecast
R.push({
  id: 'trend', name: 'Trend line and next-month forecast', needs: ['date', 'num'],
  match: t => (/\b(trend|trend ?line|forecast|predict|prediction|projection|project(ed)?|regression|linear fit|line of best fit|slope|extrapolat)\w*\b/.test(t) ? 7 : 0),
  said: c => `A straight-line trend through ${c.num} per month, how much it changes each month, and the next month's forecast.`,
  write: (lang, c) => {
    const v = c.num!;
    if (lang === 'dax') return { code: ['EVALUATE', 'ROW(', '    "Slope per month",', `    VAR m = ADDCOLUMNS(DISTINCT(SELECTCOLUMNS(${T(c)}, "k", ${daxMonthNo(c)})), "y", VAR k = [k] RETURN CALCULATE(SUM(${C(c, v)}), FILTER(ALL(${C(c, c.date!)}), ${daxMonthNo(c)} = k)))`, '    VAR mx = AVERAGEX(m, [k]) VAR my = AVERAGEX(m, [y])', '    RETURN DIVIDE(SUMX(m, ([k] - mx) * ([y] - my)), SUMX(m, ([k] - mx) ^ 2)),', '    "Next month forecast",', `    VAR m = ADDCOLUMNS(DISTINCT(SELECTCOLUMNS(${T(c)}, "k", ${daxMonthNo(c)})), "y", VAR k = [k] RETURN CALCULATE(SUM(${C(c, v)}), FILTER(ALL(${C(c, c.date!)}), ${daxMonthNo(c)} = k)))`, '    VAR mx = AVERAGEX(m, [k]) VAR my = AVERAGEX(m, [y])', '    VAR b = DIVIDE(SUMX(m, ([k] - mx) * ([y] - my)), SUMX(m, ([k] - mx) ^ 2))', '    RETURN my + b * (MAXX(m, [k]) + 1 - mx),', `    "Months", COUNTROWS(DISTINCT(SELECTCOLUMNS(${T(c)}, "k", ${daxMonthNo(c)})))`, ')'].join('\n'), steps: ['m is the month totals, with k = year × 12 + month as the x axis.', 'The slope is the least-squares line: Σ(x − x̄)(y − ȳ) / Σ(x − x̄)². It is how much the total changes per month.', 'The forecast follows the line one month past the last one. LINESTX does the same fit in newer Power BI.'] };
    if (lang === 'sql') return { code: ['WITH m AS (', `  SELECT ${sqlMonthNo(c)} AS k, SUM(${Q(v)}) AS y`, `  FROM ${F(c)}`, '  GROUP BY 1', ')', 'SELECT', '  regr_slope(y, k) AS slope_per_month,', '  regr_intercept(y, k) + regr_slope(y, k) * (MAX(k) + 1) AS next_month_forecast,', '  regr_r2(y, k) AS r_squared,', '  COUNT(*) AS months', 'FROM m;'].join('\n'), steps: ['m totals each month; k is year × 12 + month.', 'regr_slope and regr_intercept fit the least-squares line; the forecast is the line at the next k.', 'r_squared near 1 means the months sit close to the line; near 0 means the line says little.'] };
    if (lang === 'm') return { code: mLet([mSource(c), ['Added K', `Table.AddColumn(Source, "k", each ${mMonthNo(c)}, Int64.Type)`], ['Months', `Table.Group(#"Added K", {"k"}, {{"y", each List.Sum(${mRec(v)}), type number}})`], ['X', 'Months[k]'], ['Y', 'Months[y]'], ['MX', 'List.Average(X)'], ['MY', 'List.Average(Y)'], ['Slope', 'List.Sum(List.Transform(List.Positions(X), each (X{_} - MX) * (Y{_} - MY))) / List.Sum(List.Transform(X, each Number.Power(_ - MX, 2)))'], ['Result', '#table({"Slope per month", "Next month forecast", "Months"}, {{Slope, MY + Slope * (List.Max(X) + 1 - MX), List.Count(X)}})']]), steps: ['Months totals each month by its number k.', 'Slope is the least-squares formula over the two lists; the forecast follows the line to the next month.'] };
    return { code: [...pyHead(c, ['import numpy as np']), `d = ${pyDate(c)}`, 'df["k"] = d.dt.year * 12 + d.dt.month', `m = df.groupby("k")[${P(v)}].sum()`, 'slope, intercept = np.polyfit(m.index, m.values, 1)', 'result = pd.DataFrame([{', '    "Slope per month": slope,', '    "Next month forecast": intercept + slope * (m.index.max() + 1),', '    "Months": len(m),', '}])', ...pyTail].join('\n'), steps: ['m is the month totals by month number.', 'np.polyfit(x, y, 1) fits a straight line; the forecast is the line at the next month.', 'For seasonality use statsmodels\' ExponentialSmoothing, or MeeBI\'s Forecast sheet.'] };
  },
  checks: () => ['A straight line ignores seasons; with fewer than 6 months, treat the forecast as a rough guide.'],
});

// Distinct count
R.push({
  id: 'distinct', name: 'Count of different values', needs: ['cat'],
  match: t => (/\b(count (of )?(distinct|unique|different)|distinct count|unique count|how many (different|unique|distinct)|number of (distinct|unique|different)|list (the )?(distinct|unique) values)\b/.test(t) ? 9 : 0),
  said: c => { const [what, by] = distinctPair(c); return `How many different ${what} there are${by ? ` in each ${by}` : ''}.`; },
  write: (lang, c) => {
    const [what, by] = distinctPair(c), name = `Distinct ${what}`;
    if (lang === 'dax') return { code: ['EVALUATE', by ? `SUMMARIZECOLUMNS(${C(c, by)}, ${daxText(name)}, DISTINCTCOUNT(${C(c, what)}))` : `ROW(${daxText(name)}, DISTINCTCOUNT(${C(c, what)}), "Rows", COUNTROWS(${T(c)}))`, ...(by ? [`ORDER BY [${name}] DESC`] : [])].join('\n'), steps: ['DISTINCTCOUNT counts each different value once (a blank counts as one value; DISTINCTCOUNTNOBLANK skips it).', by ? `SUMMARIZECOLUMNS does it per ${by}.` : 'Rows is shown beside it to compare.'] };
    if (lang === 'sql') return { code: [`SELECT ${by ? `${Q(by)}, ` : ''}COUNT(DISTINCT ${Q(what)}) AS ${Q(name)}${by ? '' : ', COUNT(*) AS rows'}`, `FROM ${F(c)}${by ? `\nGROUP BY ${Q(by)}\nORDER BY 2 DESC` : ''};`].join('\n'), steps: ['COUNT(DISTINCT x) counts each different value once and skips NULLs.'] };
    if (lang === 'm') return { code: mLet([mSource(c), ['Counted', by ? `Table.Group(Source, {${mText(by)}}, {{${mText(name)}, each List.Count(List.Distinct(List.RemoveNulls(${mRec(what)}))), Int64.Type}})` : `#table({${mText(name)}, "Rows"}, {{List.Count(List.Distinct(List.RemoveNulls(Source[${what}]))), Table.RowCount(Source)}})`]]), steps: ['List.Distinct keeps one of each value and List.Count counts them; List.RemoveNulls leaves blanks out.'] };
    return { code: [...pyHead(c), by ? `result = df.groupby(${P(by)})[${P(what)}].nunique().reset_index(name=${P(name)}).sort_values(${P(name)}, ascending=False)` : `result = pd.DataFrame([{${P(name)}: df[${P(what)}].nunique(), "Rows": len(df)}])`, ...pyTail].join('\n'), steps: ['nunique() counts the different values, skipping blanks.'] };
  },
});
function distinctPair(c: RCtx): [string, string | undefined] {
  const s = c.said;
  const by = /\b(by|per|for each|in each|each)\s+(\w[\w ]*)/.exec(c.text) ? s.find(x => new RegExp(`\\b(by|per|each)\\s+${x.toLowerCase()}`).test(c.text)) : undefined;
  const what = s.find(x => x !== by) ?? c.cat2 ?? c.cat ?? c.cols[0].name;
  return [what, by && by !== what ? by : undefined];
}

// First rows / preview
R.push({
  id: 'preview', name: 'Show the first rows', needs: [],
  match: t => (/\b(first|top|sample|preview|head|peek)\s*(\d+)?\s*(rows|records|lines)\b|\bshow (me )?(the )?(data|table|rows)\b|\bselect (all|everything)\b|\bload (the )?table\b/.test(t) ? 6 : 0),
  said: c => `The first ${c.n ?? 10} rows of ${c.table}${c.said.length ? `, columns ${words(c.said)}` : ''}.`,
  write: (lang, c) => {
    const n = c.n ?? 10, cols = c.said.length ? c.said : [];
    if (lang === 'dax') return { code: ['EVALUATE', `TOPN(${n}, ${cols.length ? `SELECTCOLUMNS(${T(c)}, ${cols.map(x => `${daxText(x)}, ${C(c, x)}`).join(', ')})` : T(c)})`].join('\n'), steps: [`TOPN(${n}, table) returns ${n} rows (TOPN with an order column picks the biggest).`] };
    if (lang === 'sql') return { code: [`SELECT ${cols.length ? cols.map(Q).join(', ') : '*'}`, `FROM ${F(c)}`, `LIMIT ${n};`].join('\n'), steps: [`LIMIT ${n} stops after ${n} rows.`] };
    if (lang === 'm') return { code: mLet([mSource(c), ...(cols.length ? [['Kept Columns', `Table.SelectColumns(Source, ${mList(cols)})`] as [string, string]] : []), ['Kept First Rows', `Table.FirstN(${cols.length ? '#"Kept Columns"' : 'Source'}, ${n})`]]), steps: [`Table.FirstN keeps the first ${n} rows.`] };
    return { code: [...pyHead(c), `result = df${cols.length ? `[[${cols.map(P).join(', ')}]]` : ''}.head(${n})`, 'print(df.shape)  # (rows, columns)', ...pyTail].join('\n'), steps: [`head(${n}) shows the first ${n} rows; df.shape prints how big the table is.`] };
  },
});

// Reading files (code to use outside MeeBI, or for Power Query)
R.push({
  id: 'readFile', name: 'Read a file', needs: [],
  match: t => (/\b(read|load|import|open|ingest)\b[^\n]{0,60}?\b(csv|excel|xlsx|xls|json|parquet|text file|txt|file)\b/.test(t) && !/\b(read|load|import|open)\s+(the\s+)?(table|data|sheet|rows)\b(?![^\n]*\.(csv|xlsx|json|parquet))/.test(t) ? 8 : 0),
  said: c => `Code that reads ${fileOf(c).name} (${fileOf(c).kind.toUpperCase()}) into a table.`,
  write: (lang, c) => {
    const f = fileOf(c);
    if (lang === 'm') {
      const src = f.kind === 'csv' ? `Csv.Document(File.Contents(${mText(`C:\\Data\\${f.name}`)}), [Delimiter = ",", Encoding = 65001, QuoteStyle = QuoteStyle.Csv])` : f.kind === 'json' ? `Json.Document(File.Contents(${mText(`C:\\Data\\${f.name}`)}))` : f.kind === 'parquet' ? `Parquet.Document(File.Contents(${mText(`C:\\Data\\${f.name}`)}))` : `Excel.Workbook(File.Contents(${mText(`C:\\Data\\${f.name}`)}), null, true){[Item = "Sheet1", Kind = "Sheet"]}[Data]`;
      return { code: mLet([['Source', src], ...(f.kind === 'csv' || f.kind === 'xlsx' ? [['Promoted Headers', 'Table.PromoteHeaders(Source, [PromoteAllScalars = true])'] as [string, string]] : f.kind === 'json' ? [['As Table', 'Table.FromRecords(Source)'] as [string, string]] : [])]), steps: ['File.Contents reads the file from the path (change C:\\Data\\ to where it is).', f.kind === 'csv' ? 'Csv.Document splits the lines; Encoding 65001 is UTF-8.' : f.kind === 'json' ? 'Json.Document reads the JSON; Table.FromRecords turns a list of objects into rows.' : f.kind === 'parquet' ? 'Parquet.Document keeps the column types stored in the file.' : 'Excel.Workbook lists the sheets; {[Item = "Sheet1"]} picks one.', 'In MeeBI, Get data reads the file straight into a table; this M is for Power BI Desktop or Excel.'] };
    }
    if (lang === 'sql') return { code: [`SELECT *`, `FROM ${f.kind === 'csv' ? `read_csv_auto('${f.name}')` : f.kind === 'json' ? `read_json_auto('${f.name}')` : f.kind === 'parquet' ? `read_parquet('${f.name}')` : `st_read('${f.name}')`}`, 'LIMIT 100;'].join('\n'), steps: ['DuckDB reads files directly in FROM; read_csv_auto finds the delimiter, header and column types.', f.kind === 'xlsx' ? 'For Excel, DuckDB needs its spatial extension (st_read) or the excel extension; in MeeBI use Get data instead.' : 'In MeeBI, Get data → Big file registers the file so SQL can query it by name.'] };
    if (lang === 'python') return { code: ['import pandas as pd', '', f.kind === 'csv' ? `df = pd.read_csv(${P(f.name)})` : f.kind === 'json' ? `df = pd.read_json(${P(f.name)})` : f.kind === 'parquet' ? `df = pd.read_parquet(${P(f.name)})` : `df = pd.read_excel(${P(f.name)}, sheet_name=0)`, 'print(df.dtypes)', 'df.head()', '', '# Inside MeeBI, files are loaded with Get data; then use:', `# df = meebi.table(${P(c.table || 'Table1')})`].join('\n'), steps: [`pd.read_${f.kind === 'xlsx' ? 'excel' : f.kind} reads the file into a DataFrame; dtypes shows the type it chose for each column.`, 'MeeBI\'s Python runs in the browser, so it reads workbook tables with meebi.table rather than files on disk.'] };
    return { code: [`// DAX reads tables that are already in the model; it cannot open files.`, `// Load ${f.name} with Get data (or the Power Query version of this), then:`, 'EVALUATE', `TOPN(100, ${c.table ? T(c) : "'Table1'"})`].join('\n'), steps: ['DAX works on loaded tables only; Power Query (M) is the part of Power BI and Excel that reads files.', 'Switch to the Power Query tab for the code that reads the file.'] };
  },
  runs: false,
});
function fileOf(c: RCtx): { name: string; kind: 'csv' | 'xlsx' | 'json' | 'parquet' } {
  const m = /([\w./\\-]+\.(csv|xlsx|xls|json|parquet|txt))\b/i.exec(c.text);
  const kind = (m?.[2] ?? /\b(excel|xlsx|xls)\b/.exec(c.text)?.[1] ?? /\b(json|parquet|csv)\b/.exec(c.text)?.[1] ?? 'csv').toLowerCase();
  const k = kind === 'excel' || kind === 'xls' ? 'xlsx' : kind === 'txt' ? 'csv' : kind as 'csv';
  return { name: m?.[1] ?? `data.${k}`, kind: k };
}

// Create a table from a described list of columns
R.push({
  id: 'createTable', name: 'Create a table', needs: [],
  match: t => (/\b(create|make|build|define|design)\b\s+(a |an |the )?(new )?(\w+ )?(table|schema|ddl)\b/.test(t) && /\b(columns?|fields?|with)\b/.test(t) ? 8 : 0),
  said: c => { const s = newTable(c); return `A new table ${s.name} with ${words(s.cols.map(x => `${x.name} (${x.type})`))}.`; },
  write: (lang, c) => {
    const s = newTable(c);
    const sample = (x: { name: string; type: string }, i: number) => (x.type === 'number' ? (i + 1) * 100 : x.type === 'date' ? '2026-01-31' : x.type === 'id' ? i + 1 : `${x.name} ${i + 1}`);
    if (lang === 'sql') return { code: [`CREATE TABLE ${Q(s.name)} (`, s.cols.map((x, i) => `  ${Q(x.name)} ${x.type === 'number' ? 'DECIMAL(18, 2)' : x.type === 'date' ? 'DATE' : x.type === 'id' ? 'INTEGER' : 'VARCHAR(200)'}${i === 0 && x.type === 'id' ? ' PRIMARY KEY' : ''}${x.type === 'id' || i === 0 ? ' NOT NULL' : ''}`).join(',\n'), ');', '', `INSERT INTO ${Q(s.name)} VALUES`, [0, 1].map(i => `  (${s.cols.map(x => { const v = sample(x, i); return x.type === 'date' ? `DATE '${v}'` : sqlLit(v); }).join(', ')})`).join(',\n') + ';', '', `SELECT * FROM ${Q(s.name)};`].join('\n'), steps: ['CREATE TABLE sets each column\'s type: DECIMAL for amounts (exact, unlike FLOAT), DATE for dates, VARCHAR for text.', 'The first column is the key when it is an id; NOT NULL makes it required.', 'INSERT adds two example rows to check the shape.'] };
    if (lang === 'dax') return { code: ['// As a calculated table (New table), with two example rows', 'EVALUATE', 'DATATABLE(', s.cols.map(x => `    ${daxText(x.name)}, ${x.type === 'number' ? 'DOUBLE' : x.type === 'id' ? 'INTEGER' : x.type === 'date' ? 'DATETIME' : 'STRING'},`).join('\n'), '    {', [0, 1].map(i => `        {${s.cols.map(x => { const v = sample(x, i); return x.type === 'date' ? `"${v}"` : lit(v); }).join(', ')}}`).join(',\n'), '    }', ')'].join('\n'), steps: ['DATATABLE names each column with its type and lists the rows in braces.', 'Typed-in tables are for small lookups; real data is better loaded through Power Query.'] };
    if (lang === 'm') return { code: mLet([['Source', `#table(\n    type table [${s.cols.map(x => `${mField(x.name)} = ${x.type === 'number' ? 'number' : x.type === 'id' ? 'Int64.Type' : x.type === 'date' ? 'date' : 'text'}`).join(', ')}],\n    {\n${[0, 1].map(i => `        {${s.cols.map(x => { const v = sample(x, i); return x.type === 'date' ? `#date(2026, 1, 31)` : mLit(v); }).join(', ')}}`).join(',\n')}\n    }\n)`]]), steps: ['#table takes the column types (type table [...]) and a list of rows.', 'This is what Enter Data creates in Power BI.'] };
    return { code: ['import pandas as pd', '', 'result = pd.DataFrame({', s.cols.map(x => `    ${P(x.name)}: pd.Series([${[0, 1].map(i => pyLit(sample(x, i) as string | number)).join(', ')}], dtype=${x.type === 'number' ? '"float"' : x.type === 'id' ? '"Int64"' : x.type === 'date' ? '"datetime64[ns]"' : '"string"'}),`).join('\n'), '})', 'print(result.dtypes)', '', '# meebi.set_table(' + P(s.name) + ', result)  # remove the # to add it to the workbook', 'result'].join('\n'), steps: ['Each column is a Series with its type, so the table starts with the right types.', 'meebi.set_table adds it to the workbook as a table.'] };
  },
  runs: true,
});
function newTable(c: RCtx): { name: string; cols: { name: string; type: string }[] } {
  const name = /\b(?:called|named)\s+["']?([A-Za-z_][\w ]{0,30}?)["']?(?=\s+(?:with|that|having|for|containing)\b|[,.:]|$)/i.exec(c.text)?.[1]?.trim() ?? /\b(?:create|make|build|define)\s+(?:a |an |the )?(?:new )?(\w+)\s+table\b/i.exec(c.text)?.[1] ?? 'NewTable';
  const list = /\b(?:columns?|fields?|with)\s*(?:like|such as|for|:|-)?\s*(.+)$/i.exec(c.text.replace(/\n/g, ', '))?.[1] ?? '';
  const parts = list.split(/,|;|\band\b|\n/).map(x => x.replace(/^\s*(?:a|an|the|columns?|fields?)\s+/i, '').replace(/\(.*?\)/g, '').trim()).filter(x => x && x.length <= 40 && /^[A-Za-z]/.test(x)).slice(0, 15);
  const cols = (parts.length ? parts : ['Id', 'Name', 'Amount', 'Date']).map(x => {
    const n = x.split(/\s+/).map(w => w[0].toUpperCase() + w.slice(1)).join(' ');
    const type = /\b(id|no|number|code)$/i.test(n) && !/phone/i.test(n) ? 'id' : /date|day|time|dob|birth|created|updated|joined/i.test(n) ? 'date' : /amount|price|cost|total|value|salary|qty|quantity|rate|balance|sales|revenue|score|age|units|tax|discount|fee/i.test(n) ? 'number' : 'text';
    return { name: n, type };
  });
  return { name: name[0].toUpperCase() + name.slice(1), cols };
}

// A chart: the numbers behind it in every language, and the picture in Python
R.push({
  id: 'chart', name: 'Chart', needs: ['num'],
  match: t => (/\b(plot|plots|plotting|chart|graph|visuali[sz]e|visual|bar chart|line chart|pie chart|histogram|scatter)\b/.test(t) ? 7 : 0),
  said: c => { const k = chartKind(c); return `A ${k.kind} chart of ${k.y}${k.x ? ` by ${k.x}` : ''}.`; },
  write: (lang, c) => {
    const k = chartKind(c), v = k.y;
    if (k.kind === 'scatter' || k.kind === 'histogram') {
      if (lang === 'python') return { code: [...pyHead(c, ['import matplotlib.pyplot as plt']), `fig, ax = plt.subplots(figsize=(8, 4.5))`, k.kind === 'scatter' ? `ax.scatter(${pcol(k.x!)}, ${pcol(v)}, alpha=0.7)` : `ax.hist(${pcol(v)}.dropna(), bins=20, edgecolor="white")`, k.kind === 'scatter' ? `ax.set_xlabel(${P(k.x!)}); ax.set_ylabel(${P(v)})` : `ax.set_xlabel(${P(v)}); ax.set_ylabel("Rows")`, `ax.set_title(${P(k.kind === 'scatter' ? `${v} against ${k.x}` : `Spread of ${v}`)})`, 'plt.tight_layout()', 'plt.show()', '', `result = df[[${[k.x, v].filter(Boolean).map(x => P(x!)).join(', ')}]].describe()`, 'result'].join('\n'), steps: [k.kind === 'scatter' ? 'ax.scatter puts one dot per row: a cloud that slopes up means the two rise together.' : 'ax.hist counts the rows in 20 equal ranges of the value, showing where most values sit.', 'In MeeBI, put this in a Python visual on a dashboard (Analytics) to see the picture; here the table below it shows the numbers.'] };
      const stats = R.find(x => x.id === (k.kind === 'scatter' ? 'corr' : 'stats'))!;
      return stats.write(lang, c);
    }
    const x = k.x!, byMonth = !!k.month;
    const summary: RWritten = byMonth ? R.find(r => r.id === 'running')!.write(lang, c) : R.find(r => r.id === 'share')!.write(lang, { ...c, cat: x });
    if (lang === 'python') {
      return {
        code: [
          ...pyHead(c, ['import matplotlib.pyplot as plt']),
          ...(byMonth ? [`df["Month"] = ${pyDate(c)}.dt.to_period("M").astype(str)`] : []),
          `result = df.groupby(${P(byMonth ? 'Month' : x)}, as_index=False)[${P(v)}].sum()${byMonth ? `.sort_values("Month")` : `.sort_values(${P(v)}, ascending=False)`}`,
          '',
          'fig, ax = plt.subplots(figsize=(8, 4.5))',
          k.kind === 'line' ? `ax.plot(result[${P(byMonth ? 'Month' : x)}], result[${P(v)}], marker="o")` : k.kind === 'pie' ? `ax.pie(result[${P(v)}], labels=result[${P(x)}], autopct="%1.0f%%", startangle=90)` : `ax.bar(result[${P(byMonth ? 'Month' : x)}], result[${P(v)}])`,
          ...(k.kind === 'pie' ? [] : [`ax.set_ylabel(${P(v)})`, 'ax.tick_params(axis="x", rotation=45)', 'ax.spines[["top", "right"]].set_visible(False)']),
          `ax.set_title(${P(`${v} by ${byMonth ? 'month' : x}`)})`,
          'plt.tight_layout()',
          'plt.show()',
          '',
          'result',
        ].join('\n'),
        steps: [`groupby adds up ${v} per ${byMonth ? 'month' : x}.`, `matplotlib draws a ${k.kind} chart: ${k.kind === 'line' ? 'plot joins the points in order, good for change over time' : k.kind === 'pie' ? 'pie shows each part of the whole; keep it to a few slices' : 'bar compares sizes, biggest first'}.`, 'In MeeBI, a Python visual on a dashboard (Analytics) shows the picture; here you see the numbers it is drawn from.'],
      };
    }
    return { code: summary.code, steps: [...summary.steps, `${lang === 'dax' ? 'DAX' : lang === 'sql' ? 'SQL' : 'Power Query'} gives the numbers, not the picture: put the result on a sheet and insert a ${k.kind} chart, or build it in Analytics with ${byMonth ? 'month' : x} on the axis and ${v} as the value.`] };
  },
});
function chartKind(c: RCtx): { kind: 'bar' | 'line' | 'pie' | 'scatter' | 'histogram'; x?: string; y: string; month?: boolean } {
  const t = c.text;
  const y = c.num ?? 'Value';
  if (/\bscatter\b/.test(t) && c.num2) return { kind: 'scatter', x: c.said.filter(x => c.nums.includes(x))[1] ? c.said.filter(x => c.nums.includes(x))[0] : c.num2, y: c.said.filter(x => c.nums.includes(x))[1] ?? y };
  if (/\b(histogram|distribution)\b/.test(t)) return { kind: 'histogram', y };
  const month = !!c.date && (/\b(month|monthly|over time|trend|time|daily|weekly|line)\b/.test(t) || (!c.said.some(x => c.texts.includes(x)) && /\bline\b/.test(t)));
  const kind = /\bpie|donut|doughnut\b/.test(t) ? 'pie' : /\bline\b/.test(t) || month ? 'line' : 'bar';
  return { kind, x: month ? c.date : c.said.find(x => c.texts.includes(x)) ?? c.cat, y, month };
}

export const RECIPES: readonly Recipe[] = R;

// ── choosing the columns ─────────────────────────────────────────────────

const ID_LIKE = /\b(id|key|code|no|number|zip|postcode|phone)\b|_id$|[a-z]ID$|Id$/;
const AMOUNT = /\b(sales|revenue|amount|total|value|profit|price|cost|spend|income|turnover|margin|qty|quantity|units|volume|balance|salary|score)\b/i;

/** The table and columns an ask is about, from the words it uses and the shape of the data. */
export function recipeContext(model: Model | null, text: string): RCtx | null {
  const t = text.toLowerCase();
  const tables = model?.wb.tables ?? [];
  const named = (h: string) => { const w = h.toLowerCase().replace(/[^a-z0-9 ]/g, ' ').trim(); if (!w) return -1; const re = new RegExp(`\\b${w.replace(/\s+/g, '\\s*')}(e?s)?\\b`); const m = re.exec(t.replace(/[_-]/g, ' ')); return m ? m.index : -1; };
  if (!tables.length || !model) return null;
  // the table the ask names, else the one whose columns it names most, else the first
  const scored = tables.map(tb => { const ds = model.dataset(tb.id); return { tb, ds, s: (named(tb.name) >= 0 ? 5 : 0) + (ds ? ds.headers.filter(h => named(h) >= 0).length : 0) }; }).filter(x => x.ds);
  if (!scored.length) return null;
  scored.sort((a, b) => b.s - a.s);
  // "bring in target from the Targets table": the named table is the one to look up from
  const joinWords = /\b(join|merge|lookup|look up|vlookup|xlookup|bring in|pull in|enrich|add)\b/.test(t);
  const fromT = joinWords ? scored.find(x => new RegExp(`\\b(from|in|using)\\s+(the\\s+)?${x.tb.name.toLowerCase().replace(/[.*+?^${}()|[\]\\]/g, '\\$&')}`).test(t)) : undefined;
  if (fromT && scored.length > 1) { scored.splice(scored.indexOf(fromT), 1); scored.splice(1, 0, fromT); }
  // "segment customers by total revenue": Customers is named, but Revenue lives in Sales,
  // which has a Customer column, so work on Sales and group by that column
  let entity: { col: string; at: number } | undefined;
  {
    const top = scored[0], at = named(top.tb.name);
    const numHere = top.ds!.headers.some((h, i) => named(h) >= 0 && top.ds!.types[i] === 'number');
    if (at >= 0 && !numHere && !joinWords) {
      const stem = top.tb.name.toLowerCase().replace(/[^a-z0-9]/g, '').replace(/(ies)$/, 'y').replace(/s$/, '');
      const alt = scored.slice(1).find(x => x.ds!.headers.some((h, i) => named(h) >= 0 && x.ds!.types[i] === 'number') && x.ds!.headers.some(h => h.toLowerCase().replace(/[^a-z0-9]/g, '').startsWith(stem)));
      if (alt && stem.length > 2) {
        const hs = alt.ds!.headers.filter(h => h.toLowerCase().replace(/[^a-z0-9]/g, '').startsWith(stem));
        const col = hs.find(h => !ID_LIKE.test(h)) ?? hs[0];
        scored.splice(scored.indexOf(alt), 1); scored.unshift(alt);
        entity = { col, at };
      }
    }
  }
  const { tb, ds } = scored[0];
  const cols: RCol[] = ds!.headers.map((h, i) => ({ name: h, type: ds!.types[i] === 'number' ? 'number' : ds!.types[i] === 'date' ? 'date' : ds!.types[i] === 'bool' ? 'bool' : 'text' }));
  const said = cols.map(c => ({ c: c.name, i: entity?.col === c.name ? entity.at : named(c.name) })).filter(x => x.i >= 0).sort((a, b) => a.i - b.i).map(x => x.c);
  const values = (col: string) => ds!.cols[ds!.headers.indexOf(col)] ?? [];
  const nums = cols.filter(c => c.type === 'number').map(c => c.name);
  const dates = cols.filter(c => c.type === 'date').map(c => c.name);
  const texts = cols.filter(c => c.type === 'text').map(c => c.name);
  const distinct = (c: string) => new Set(values(c)).size;
  const cats = texts.filter(c => !ID_LIKE.test(c)).sort((a, b) => { const da = distinct(a), db = distinct(b); const good = (d: number) => (d >= 2 && d <= 60 ? 0 : 1); return good(da) - good(db) || da - db; });
  const numPref = [...said.filter(x => nums.includes(x)), ...nums.filter(x => /\b(sales|revenue|amount|turnover)\b/i.test(x)), ...nums.filter(x => AMOUNT.test(x) && !ID_LIKE.test(x)), ...nums.filter(x => !ID_LIKE.test(x)), ...nums];
  const catPref = [...said.filter(x => texts.includes(x)), ...cats, ...texts];
  const uniq = (xs: string[]) => [...new Set(xs)];
  const np = uniq(numPref), cp = uniq(catPref);
  // "top 3 products in each region": the group is the one after each/per
  let cat: string | undefined = cp[0], cat2: string | undefined = cp[1];
  const per = /\b(?:in|per|for|within|by)\s+(?:each|every)\s+([a-z][\w ]*)|\bper\s+([a-z][\w ]*)/.exec(t);
  if (per) { const g = cp.find(x => (per[1] ?? per[2]).startsWith(x.toLowerCase().replace(/s$/, ''))); if (g) { cat = g; cat2 = cp.find(x => x !== g); } }
  const nMatch = /\b(?:top|bottom|first|last|best|worst|past|previous|head|sample)\s+(\d{1,4})\b|\b(\d{1,3})[- ]?(?:month|period|day|week)s?\b|\b(\d{1,4})\s+(?:rows|records)\b/.exec(t);
  const n = nMatch ? Number(nMatch[1] ?? nMatch[2] ?? nMatch[3]) : undefined;
  // another table that shares a column, for joins
  let other: RCtx['other'];
  for (const x of scored.slice(1)) {
    const key = x.ds!.headers.find(h => ds!.headers.includes(h));
    if (key) {
      const want = x.ds!.headers.filter(h => named(h) >= 0 && h !== key);
      other = { table: x.tb.name, key, cols: want.length ? [key, ...want] : x.ds!.headers };
      if (named(x.tb.name) >= 0) break;
    }
  }
  const elsewhere = scored.slice(1).filter(x => !entity || x !== scored[1]).flatMap(x => x.ds!.headers.filter(h => named(h) >= 0 && !ds!.headers.includes(h)).map(h => ({ column: h, table: x.tb.name })));
  return {
    text: t, table: tb.name, cols, said, nums, dates, cats: cp, texts, values, elsewhere,
    num: np[0], num2: np[1], date: said.find(x => dates.includes(x)) ?? dates[0], cat, cat2, n, other,
  };
}

/** The task an ask reads as, if any. */
export function findRecipe(text: string, ctx: RCtx | null): Recipe | null {
  let t = text.toLowerCase();
  // a column called "Segment" or "Grade" is a column, not a request for bands
  for (const col of ctx?.cols ?? []) {
    const w = col.name.toLowerCase();
    if (/^(name|id|code|value|type|date)$/.test(w)) continue;
    if (w.length > 2 && !/^(date|calendar|year|month|day|week|quarter)$/.test(w)) t = t.replace(new RegExp(`\\b${w.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')}s?\\b`, 'g'), ' col ');
  }
  t = t.replace(/\s+/g, ' ');
  let best: Recipe | null = null, top = 0;
  for (const r of R) { const s = r.match(t, ctx); if (s > top) { top = s; best = r; } }
  return best;
}

/** Roles a task needs that the data does not have. */
export function missingRoles(r: Recipe, c: RCtx): string[] {
  const has: Record<string, boolean> = { num: !!c.num, num2: !!c.num2, date: !!c.date, cat: !!c.cat, cat2: !!c.cat2, text: c.texts.length > 0, other: !!c.other };
  const word: Record<string, string> = { num: 'a number column', num2: 'a second number column', date: 'a date column', cat: 'a text column to group by', cat2: 'a second text column', text: 'a text column', other: 'a second table' };
  return r.needs.filter(x => !has[x] && !(x === 'other')).map(x => word[x]);
}

/** A stand-in context when no data is loaded, so the code still shows the shape. */
export function sampleContext(text: string): RCtx {
  const cols: RCol[] = [{ name: 'Date', type: 'date' }, { name: 'Region', type: 'text' }, { name: 'Product', type: 'text' }, { name: 'Sales', type: 'number' }, { name: 'Profit', type: 'number' }];
  return { text: text.toLowerCase(), table: 'Sales', cols, said: [], nums: ['Sales', 'Profit'], dates: ['Date'], cats: ['Region', 'Product'], texts: ['Region', 'Product'], num: 'Sales', num2: 'Profit', date: 'Date', cat: 'Region', cat2: 'Product', values: () => [] };
}

/** Other tasks that fit the same data, for "Take it further". */
export function relatedRecipes(r: Recipe, c: RCtx): Recipe[] {
  const near: Record<string, string[]> = {
    running: ['ytd', 'moving', 'growth'], moving: ['running', 'trend', 'growth'], ytd: ['running', 'growth'], growth: ['running', 'trend', 'ytd'],
    rank: ['topPer', 'share', 'pareto'], topPer: ['rank', 'share'], share: ['pareto', 'rank'], pareto: ['share', 'rank'],
    bands: ['stats', 'outliers'], blankRows: ['fill', 'profile'], dedupe: ['findDup', 'clean', 'profile'], findDup: ['dedupe', 'profile'], fill: ['profile', 'clean'],
    profile: ['stats', 'findDup', 'fill'], stats: ['outliers', 'bands'], outliers: ['stats', 'bands'], dateTable: ['dateParts', 'ytd'],
    dateParts: ['dateTable', 'dateDiff'], dateDiff: ['dateParts', 'bands'], lastN: ['growth', 'running'], split: ['clean', 'combine'], combine: ['split', 'clean'],
    clean: ['dedupe', 'split'], join: ['findDup', 'profile'], unpivot: ['pivot'], pivot: ['unpivot', 'share'], corr: ['trend', 'stats'], trend: ['moving', 'growth'],
    distinct: ['findDup', 'profile'], chart: ['share', 'trend', 'running'], preview: ['profile', 'stats'], readFile: ['profile', 'clean'], createTable: ['dateTable'],
  };
  return (near[r.id] ?? []).map(id => R.find(x => x.id === id)!).filter(x => x && !missingRoles(x, c).length);
}

/** Example asks for each task, written with the loaded columns. */
export function recipeExample(r: Recipe, c: RCtx): string {
  const v = c.num?.toLowerCase() ?? 'sales', g = c.cat?.toLowerCase() ?? 'region', g2 = c.cat2?.toLowerCase() ?? 'product';
  const ex: Record<string, string> = {
    running: `running total of ${v} by month`, moving: `3-month moving average of ${v}`, ytd: `${v} year to date`, growth: `${v} growth year over year`,
    rank: `rank ${g} by ${v}`, blankRows: `show rows where ${(c.num2 ?? v).toLowerCase()} is blank`, topPer: `top 3 ${g2} in each ${g} by ${v}`, share: `each ${g}'s share of total ${v}`, pareto: `pareto analysis of ${g} by ${v}`,
    bands: `band ${v} into high, medium and low`, dedupe: 'remove duplicate rows', findDup: 'find duplicate rows', fill: 'fill blanks with 0 and Unknown',
    profile: 'profile the data: blanks and distinct values per column', stats: `statistics of ${v}`, outliers: `find outliers in ${v}`, dateTable: 'make a date table',
    dateParts: `extract year, month and weekday from ${c.date?.toLowerCase() ?? 'the date'}`, dateDiff: `days since ${c.date?.toLowerCase() ?? 'the date'}`, lastN: 'rows in the last 30 days',
    split: `split ${(c.texts[0] ?? 'name').toLowerCase()} by space`, combine: `combine ${g} and ${g2} into one column`, clean: 'trim and clean the text columns',
    join: c.other ? `join ${c.table} with ${c.other.table}` : 'join with another table', unpivot: 'unpivot the number columns', pivot: `pivot ${v} with ${g} as rows and ${g2} as columns`,
    corr: `correlation between ${v} and ${(c.num2 ?? 'profit').toLowerCase()}`, trend: `trend and forecast of ${v}`, distinct: `count distinct ${g2} by ${g}`,
    chart: `bar chart of ${v} by ${g}`, preview: 'show the first 10 rows', readFile: 'read a csv file', createTable: 'create a customers table with id, name, email and joined date',
  };
  return ex[r.id] ?? r.name.toLowerCase();
}
