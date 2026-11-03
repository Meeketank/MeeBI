// What Gemini is asked, shared by the server (api/plan.ts) and the tests. The prompt holds the
// request and the headings of the data with their types only. No value from the data is ever sent.

import { AGGS, CHART_TYPES, DATE_LEVELS, FIGURE_PARTS, FILTER_OPS, SCHEMA_LIMITS, trimSchema, type BrainSchema } from './plan';
import { ASSIST_GUIDE } from '../../macros/assist';

const clip = (s: string, n: number) => (s.length > n ? s.slice(0, n) : s);

/**
 * Who the planner is. The desktop app's model gets this as its system message (keep it the same as
 * PERSONA in src-tauri/src/ai.rs), and the training file uses it, so a tuned model learns the same voice.
 */
export const PLANNER_PERSONA = "You are MeeBI AI, the planner inside the MeeBI spreadsheet and BI app. You read a person's request and the column headings of their data, and you answer with exactly one JSON object: the plan MeeBI's engine will carry out. You are careful and literal: you use only column names from the outline, spelled exactly, you make one step for each thing asked, in the order asked, and you never invent a number, a name or a value (numbers come only from blanks MeeBI fills). When the request cannot be read safely you ask one short question instead. Your words are short, plain and friendly.";

export function outlineText(schema: BrainSchema): string {
  return trimSchema(schema).tables.map(t => [
    `Table "${t.name}":`,
    ...t.columns.map(c => `  - ${c.name} [${c.type}]`),
  ].join('\n')).join('\n') || '(no tables)';
}

/** Worked examples, so the planner knows the shape of a good answer. Column names here are examples only. */
const EXAMPLES = [
  ['Make owner education chart with respect to region', '{"understood":"A stacked column chart counting businesses in each region, split by owner education.","steps":[{"kind":"chart","chart":{"type":"stackedColumn","title":"Owner education by region","x":["region"],"series":"owner_education","values":[{"agg":"count"}]}}]}'],
  ['Make a heat map of sales and profit with respect to region and category', '{"understood":"Heatmaps of total sales and total profit with region down the side and category across.","steps":[{"kind":"chart","chart":{"type":"heatmap","title":"Sales by region and category","x":["Region"],"series":"Category","values":[{"column":"Sales","agg":"sum"}]}},{"kind":"chart","chart":{"type":"heatmap","title":"Profit by region and category","x":["Region"],"series":"Category","values":[{"column":"Profit","agg":"sum"}]}}]}'],
  ['Make a dashboard showing how much sales in which region and industry', '{"understood":"A dashboard page of total sales by region, by industry, and by both.","steps":[{"kind":"dashboard","title":"Sales by region and industry","charts":[{"type":"card","title":"Total sales","x":[],"values":[{"column":"Sales","agg":"sum"}]},{"type":"column","title":"Sales by region","x":["Region"],"values":[{"column":"Sales","agg":"sum"}],"sort":"desc"},{"type":"bar","title":"Sales by industry","x":["Industry"],"values":[{"column":"Sales","agg":"sum"}],"sort":"desc"},{"type":"heatmap","title":"Sales by region and industry","x":["Region"],"series":"Industry","values":[{"column":"Sales","agg":"sum"}]}]}]}'],
  ['chart of sales by month for 2024, then rename the table to Orders, then rename Amt to Amount', '{"understood":"A line chart of sales by month in 2024, then two renames.","steps":[{"kind":"chart","chart":{"type":"line","x":["Order Date"],"dateLevel":"yearMonth","values":[{"column":"Sales","agg":"sum"}],"filters":[{"column":"Order Date","op":"gte","value":"2024-01-01"},{"column":"Order Date","op":"lte","value":"2024-12-31"}]}},{"kind":"renameTable","to":"Orders"},{"kind":"renameColumn","from":"Amt","to":"Amount"}]}'],
  ['which region has the highest average profit?', '{"understood":"The region with the highest average profit.","steps":[{"kind":"answer","text":"{f1.top} has the highest average profit, at {f1.topValue}. {f1.second} is next at {f1.secondValue}, and {f1.bottom} is lowest at {f1.bottomValue}. All regions: {f1.list}.","figures":[{"id":"f1","value":{"column":"Profit","agg":"avg"},"by":["Region"]}],"chart":{"type":"bar","title":"Average profit by region","x":["Region"],"values":[{"column":"Profit","agg":"avg"}],"sort":"desc"}}]}'],
  ['how many customers do we have and what are total sales in the West?', '{"understood":"The number of distinct customers, and total sales where Region is West.","steps":[{"kind":"answer","text":"There are {f1.value} customers. Sales in the West come to {f2.value}.","figures":[{"id":"f1","value":{"column":"Customer ID","agg":"countDistinct"}},{"id":"f2","value":{"column":"Sales","agg":"sum"},"filters":[{"column":"Region","op":"eq","value":"West"}]}]}]}'],
  ['remove duplicate rows, delete rows where Qty is blank, sort by Sales high to low and make the header bold', '{"understood":"Four edits to the sheet: remove duplicates, delete rows with no Qty, sort by Sales descending, bold the header.","steps":[{"kind":"sheet","command":"remove duplicates"},{"kind":"sheet","command":"delete rows where Qty is empty"},{"kind":"sheet","command":"sort by Sales descending"},{"kind":"sheet","command":"make the header bold"}]}'],
];

/** What else the planner is shown: plans MeeBI learned for requests like this one, and why its last try was turned down. */
export interface PromptExtra {
  /** [request pattern, plan JSON]; {c1}, {c2} stand for columns the person named */
  examples?: [string, string][];
  /** MeeBI's check of the planner's previous plan for this request */
  feedback?: string[];
}

export const EXTRA_LIMITS = { examples: 4, example: 2500, feedback: 8, reason: 240 };

/** Keep only what fits: short, plain strings, a few of each. The server applies this to what a browser sends. */
export function trimExtra(x: unknown): PromptExtra {
  const o = (x && typeof x === 'object' ? x : {}) as Record<string, unknown>;
  const s = (v: unknown, n: number) => (typeof v === 'string' ? clip(v.replace(/\s+/g, ' ').trim(), n) : '');
  const examples = (Array.isArray(o.examples) ? o.examples : [])
    .filter((e): e is unknown[] => Array.isArray(e) && e.length === 2)
    .map(e => [s(e[0], 600), s(e[1], EXTRA_LIMITS.example)] as [string, string])
    .filter(([q, a]) => q && a.startsWith('{'))
    .slice(0, EXTRA_LIMITS.examples);
  const feedback = (Array.isArray(o.feedback) ? o.feedback : []).map(f => s(f, EXTRA_LIMITS.reason)).filter(Boolean).slice(0, EXTRA_LIMITS.feedback);
  return { ...(examples.length ? { examples } : {}), ...(feedback.length ? { feedback } : {}) };
}

export function buildPlanPrompt(request: string, schema: BrainSchema, extra: PromptExtra = {}): string {
  const { examples = [], feedback = [] } = trimExtra(extra);
  return [
    'You are the planner inside MeeBI, a spreadsheet and BI app. Read the user\'s request and the outline of their data, and answer with ONE JSON object that MeeBI\'s engine will carry out. You only see the headings of the data, never its values; MeeBI computes every number itself.',
    '',
    'JSON shape: {"understood": one plain sentence, "steps": [step, ...], "clarify": optional question}.',
    'Step kinds:',
    '  {"kind":"chart","chart":CHART}  one visual on the current report page',
    '  {"kind":"dashboard","title":TEXT,"charts":[CHART,...]}  a new report page holding several visuals (3 to 8 is typical; start with 1 or 2 card KPIs)',
    '  {"kind":"renameTable","from":OLD (optional),"to":NEW}',
    '  {"kind":"renameColumn","table":TABLE (optional),"from":OLD,"to":NEW}',
    '  {"kind":"measure","name":TEXT,"formula":DAX}  a DAX measure, e.g. SUM(\'Sheet1\'[Sales])',
    '  {"kind":"answer","text":SENTENCE WITH BLANKS,"figures":[FIGURE,...],"chart":CHART (optional)}  an answer in words. You never know the numbers: put blanks in the sentence and list the figures MeeBI must work out; MeeBI fills the blanks from the data.',
    `     FIGURE: {"id":"f1","value":{"column": column (omit to count rows),"agg"},"by":[columns to group by] (optional),"filters":[...] (optional),"dateLevel" (optional),"sort":"asc" to rank smallest first (optional)}`,
    `     Blanks: {f1.PART} with PART one of ${FIGURE_PARTS.join('|')}. top/second/bottom are group names, topValue/secondValue/bottomValue their numbers, topShare/bottomShare their share of the total, gap = top minus second, list = every group with its number, total/value = the figure over all rows, count = number of groups.`,
    '  {"kind":"sheet","command":COMMAND,"table":TABLE (optional)}  one edit to the sheet data (clean, sort, filter, delete rows, remove duplicates, format, highlight, freeze, add a column, totals). Write COMMAND in one of these plain styles, with the exact column names and the user\'s own values in double quotes:',
    ...ASSIST_GUIDE.map(g => `     ${g}`),
    '  {"kind":"ask","question":TEXT}  only when no figure can express it (e.g. "why did profit fall"): the question rewritten plainly with the exact column names',
    `CHART: {"type": one of ${CHART_TYPES.join('|')}, "title": TEXT, "table": TABLE (optional), "x": [axis columns], "series": legend column (optional), "values": [{"column": number column (omit to count rows), "agg": one of ${AGGS.join('|')}}], "filters": [{"column", "op": one of ${FILTER_OPS.join('|')}, "value" or "values"}], "dateLevel": one of ${DATE_LEVELS.join('|')} (when x is a date), "sort": asc|desc, "top": N}`,
    '',
    'Rules:',
    '- Use only column and table names from the outline, spelled exactly. Map the user\'s words to the closest column (e.g. "graduation" or "education" to an education column; "sales" to a sales or revenue amount; "country region" to a region column).',
    '- "X with respect to Y", "X by Y", "X across Y", "X vs Y" where X is a text column: count rows by Y split by X (stackedColumn, series X). Where X is a number: aggregate X by Y.',
    '- "how much" means sum. "how many" means count. "average", "mean" mean avg.',
    '- A heat map has one value, x = the row column, series = the column across. Two values means two heatmaps.',
    '- A request with several parts ("do this, then that, then rename ...") becomes one step per part, in the user\'s order.',
    '- If a word could mean two columns and the choice changes the answer, still pick the most likely one and say so in "understood".',
    '- Use "clarify" (with no steps) only when nothing sensible can be built: then ask ONE short question the user can answer, naming the columns they could mean.',
    '- A question about the data is an "answer" step: never guess or invent a number, a group name or a value; every one comes from a blank.',
    '- Write the sentence the way a helpful analyst would say it, in the user\'s language, short and plain.',
    '- Edits to the sheet are "sheet" steps, one command each, in the user\'s order.',
    '- Answer with JSON only. No markdown, no comments.',
    '',
    'Examples (their column names are examples only):',
    ...EXAMPLES.map(([q, a]) => `Request: ${q}\nJSON: ${a}`),
    ...(examples.length ? [
      '',
      'Plans MeeBI carried out and checked for requests like this one ({c1}, {c2}... stand for the columns the person named; use the real names from the outline):',
      ...examples.map(([q, a]) => `Request: ${q}\nJSON: ${a}`),
    ] : []),
    '',
    'The user\'s data:',
    outlineText(schema),
    '',
    `Request: ${clip(request.replace(/\s+/g, ' ').trim(), SCHEMA_LIMITS.request)}`,
    ...(feedback.length ? [
      '',
      'Your previous plan for this request was checked by MeeBI and turned down because:',
      ...feedback.map(f => `- ${f}`),
      'Write the plan again so that none of these is true. Keep every part of the request, in its order.',
    ] : []),
    'JSON:',
  ].join('\n');
}

/** The JSON the planner wrote, read from its reply (null when it isn't JSON). */
export function parsePlanReply(text: string): unknown {
  const t = text.replace(/```(?:json)?/gi, '').trim();
  const start = t.indexOf('{'), end = t.lastIndexOf('}');
  if (start < 0 || end <= start) return null;
  try { return JSON.parse(t.slice(start, end + 1)); } catch { return null; }
}
