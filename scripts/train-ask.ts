// Teach Ask's brain. Two jobs, both from plans MeeBI has checked:
//
//   npm run train:ask
//     Rebuilds the seed entries of src/learning/ask-corpus.json from the worked cases below. Every
//     case must pass MeeBI's plan check (src/engine/brain/verify.ts) and come back out of memory
//     unchanged, or the script stops. Entries learned from people (source "gemini" / "person") are kept.
//
//   npm run train:ask -- --jsonl training/meebi-planner.jsonl [--variants 6]
//     Also writes fine-tuning data for the offline model: one chat example per learned entry and
//     made-up outline, in the same prompt the app sends (system: MeeBI AI's persona, user: the
//     planner prompt, assistant: the checked JSON plan). Only examples that pass the check are written.
//     Train a LoRA adapter on it for Qwen3-4B, convert it to GGUF, and put it next to the model as
//     meebi-planner-lora.gguf; the desktop app loads it on its own (see docs/ask-brain.md).
//
// Nothing here holds data values: cases are column headings and requests only.

import { readFileSync, writeFileSync, mkdirSync } from 'node:fs';
import { dirname, resolve } from 'node:path';
import { normalizePlan, type BrainPlan, type BrainSchema, type SchemaColumn } from '../src/engine/brain/plan';
import { toEntry, lookup, mergeEntries, validEntry, type Corpus, type LearnedEntry } from '../src/engine/brain/learn';
import { verifyPlan } from '../src/engine/brain/verify';
import { buildPlanPrompt, PLANNER_PERSONA } from '../src/engine/brain/prompt';
import { loadLexicon } from '../src/engine/dictionary';
import { loadDictionary } from '../src/engine/english';
await Promise.all([loadLexicon(), loadDictionary()]); // word lookups need the lexicon (it loads as its own chunk)

const CORPUS = resolve(__dirname, '../src/learning/ask-corpus.json');

const col = (name: string, type: SchemaColumn['type'] = 'text'): SchemaColumn => ({ name, type });
const SALES: BrainSchema = { tables: [{ name: 'Sheet1', columns: [
  col('Region'), col('City'), col('Category'), col('Segment'), col('Product Name'), col('Customer ID'),
  col('Sales', 'number'), col('Profit', 'number'), col('Quantity', 'number'), col('Discount', 'number'), col('Order Date', 'date'),
] }] };
const MSME: BrainSchema = { tables: [{ name: 'Sheet1', columns: [
  col('enterprise_id'), col('region'), col('industry'), col('owner_education'), col('owner_gender'), col('registered_msme'),
  col('annual_sales', 'number'), col('employees', 'number'),
] }] };

type Case = [request: string, plan: Omit<BrainPlan, 'version'>, schema?: BrainSchema];
const chart = (type: string, x: string[], values: { column?: string; agg: string }[], more: Record<string, unknown> = {}) => ({ kind: 'chart' as const, chart: { type, x, values, ...more } });
const sum = (column: string) => ({ column, agg: 'sum' });

/** Requests and the plans that carry them out, written and checked by hand. */
const CASES: Case[] = [
  ['Make owner_education chart with respect to region', { understood: 'A stacked column chart counting rows in each region, split by owner_education.', steps: [chart('stackedColumn', ['region'], [{ agg: 'count' }], { series: 'owner_education', title: 'owner_education by region' })] }, MSME],
  ['make owner graduation chart by region', { understood: 'A stacked column chart counting rows in each region, split by owner education.', steps: [chart('stackedColumn', ['region'], [{ agg: 'count' }], { series: 'owner_education', title: 'Owner education by region' })] }, MSME],
  ['make a dashboard showing how much sales in which region of country and industry', { understood: 'A dashboard page of total sales by region, by industry, and by both.', steps: [{ kind: 'dashboard', title: 'Sales by region and industry', charts: [
    { type: 'card', title: 'Total sales', x: [], values: [sum('annual_sales')] },
    { type: 'column', title: 'Sales by region', x: ['region'], values: [sum('annual_sales')], sort: 'desc' },
    { type: 'bar', title: 'Sales by industry', x: ['industry'], values: [sum('annual_sales')], sort: 'desc' },
    { type: 'heatmap', title: 'Sales by region and industry', x: ['region'], series: 'industry', values: [sum('annual_sales')] },
  ] }] }, MSME],
  ['make a bar chart of Sales by Region', { understood: 'A bar chart of total Sales in each Region, largest first.', steps: [chart('bar', ['Region'], [sum('Sales')], { title: 'Sales by Region', sort: 'desc' })] }],
  ['make a column chart of Profit by Category', { understood: 'A column chart of total Profit in each Category.', steps: [chart('column', ['Category'], [sum('Profit')], { title: 'Profit by Category', sort: 'desc' })] }],
  ['make a pie chart of Sales by Segment', { understood: 'A pie chart of each Segment\'s share of total Sales.', steps: [chart('pie', ['Segment'], [sum('Sales')], { title: 'Sales by Segment' })] }],
  ['make a donut chart of Profit by Region', { understood: 'A donut chart of each Region\'s share of total Profit.', steps: [chart('donut', ['Region'], [sum('Profit')], { title: 'Profit by Region' })] }],
  ['make a line chart of Sales by month', { understood: 'A line chart of total Sales for each month of Order Date.', steps: [chart('line', ['Order Date'], [sum('Sales')], { title: 'Sales by month', dateLevel: 'yearMonth' })] }],
  ['show the Profit trend by year', { understood: 'A line chart of total Profit for each year of Order Date.', steps: [chart('line', ['Order Date'], [sum('Profit')], { title: 'Profit by year', dateLevel: 'year' })] }],
  ['make a stacked column chart of Sales by Region and Category', { understood: 'A stacked column chart of total Sales in each Region, split by Category.', steps: [chart('stackedColumn', ['Region'], [sum('Sales')], { series: 'Category', title: 'Sales by Region and Category' })] }],
  ['make a heat map of Profit by Region and Segment', { understood: 'A heat map of total Profit with Region down the side and Segment across.', steps: [chart('heatmap', ['Region'], [sum('Profit')], { series: 'Segment', title: 'Profit by Region and Segment' })] }],
  ['make a heat map of Sales and Profit by Region and Category', { understood: 'Heat maps of total Sales and total Profit with Region down the side and Category across.', steps: [chart('heatmap', ['Region'], [sum('Sales')], { series: 'Category', title: 'Sales by Region and Category' }), chart('heatmap', ['Region'], [sum('Profit')], { series: 'Category', title: 'Profit by Region and Category' })] }],
  ['make a scatter chart of Sales and Profit by Product Name', { understood: 'A scatter chart with one point per Product Name: total Sales across, total Profit up.', steps: [chart('scatter', ['Product Name'], [sum('Sales'), sum('Profit')], { title: 'Sales and Profit by Product Name' })] }],
  ['make a treemap of Sales by Category', { understood: 'A treemap of total Sales in each Category.', steps: [chart('treemap', ['Category'], [sum('Sales')], { title: 'Sales by Category' })] }],
  ['compare Sales and Profit by Region', { understood: 'A column chart of total Sales and total Profit side by side for each Region.', steps: [chart('column', ['Region'], [sum('Sales'), sum('Profit')], { title: 'Sales and Profit by Region', sort: 'desc' })] }],
  ['top 5 City by Sales', { understood: 'A bar chart of the 5 City with the highest total Sales.', steps: [chart('bar', ['City'], [sum('Sales')], { title: 'Top 5 City by Sales', sort: 'desc', top: 5 })] }],
  ['make a KPI card of total Sales', { understood: 'A card showing total Sales.', steps: [chart('card', [], [sum('Sales')], { title: 'Total Sales' })] }],
  ['make Sales chart by Region where Category is Furniture', { understood: 'A column chart of total Sales in each Region, for Category Furniture only.', steps: [chart('column', ['Region'], [sum('Sales')], { title: 'Sales by Region (Furniture)', sort: 'desc', filters: [{ column: 'Category', op: 'eq', value: 'Furniture' }] })] }],
  ['which Region has the highest Profit?', { understood: 'The Region with the highest total Profit.', steps: [{ kind: 'answer', text: '{f1.top} has the highest Profit, at {f1.topValue} ({f1.topShare} of the total). {f1.second} is next at {f1.secondValue}, and {f1.bottom} is lowest at {f1.bottomValue}.', figures: [{ id: 'f1', value: sum('Profit'), by: ['Region'] }], chart: { type: 'bar', title: 'Profit by Region', x: ['Region'], values: [sum('Profit')], sort: 'desc' } }] }],
  ['which Category has the highest average Discount?', { understood: 'The Category with the highest average Discount.', steps: [{ kind: 'answer', text: '{f1.top} has the highest average Discount, at {f1.topValue}, ahead of {f1.second} by {f1.gap}. All of them: {f1.list}.', figures: [{ id: 'f1', value: { column: 'Discount', agg: 'avg' }, by: ['Category'] }], chart: { type: 'bar', title: 'Average Discount by Category', x: ['Category'], values: [{ column: 'Discount', agg: 'avg' }], sort: 'desc' } }] }],
  ['which Segment has the lowest Sales?', { understood: 'The Segment with the lowest total Sales.', steps: [{ kind: 'answer', text: '{f1.bottom} has the lowest Sales, at {f1.bottomValue} ({f1.bottomShare} of the total). {f1.top} is highest at {f1.topValue}.', figures: [{ id: 'f1', value: sum('Sales'), by: ['Segment'] }], chart: { type: 'bar', title: 'Sales by Segment', x: ['Segment'], values: [sum('Sales')], sort: 'asc' } }] }],
  ['what is the total Sales?', { understood: 'Total Sales over all rows.', steps: [{ kind: 'answer', text: 'Total Sales come to {f1.total}.', figures: [{ id: 'f1', value: sum('Sales') }] }] }],
  ['what is the average Profit in each Segment?', { understood: 'Average Profit for each Segment.', steps: [{ kind: 'answer', text: 'Average Profit by Segment: {f1.list}. {f1.top} is highest.', figures: [{ id: 'f1', value: { column: 'Profit', agg: 'avg' }, by: ['Segment'] }] }] }],
  ['how many orders are there in each Region?', { understood: 'The number of rows for each Region.', steps: [{ kind: 'answer', text: 'Orders by Region: {f1.list}. {f1.top} has the most, with {f1.topValue}.', figures: [{ id: 'f1', value: { agg: 'count' }, by: ['Region'] }], chart: { type: 'column', title: 'Orders by Region', x: ['Region'], values: [{ agg: 'count' }], sort: 'desc' } }] }],
  ['how many City are there?', { understood: 'The number of different City values.', steps: [{ kind: 'answer', text: 'There are {f1.value} different City values.', figures: [{ id: 'f1', value: { column: 'City', agg: 'countDistinct' } }] }] }],
  ['what is the total Sales where Region is West?', { understood: 'Total Sales for Region West.', steps: [{ kind: 'answer', text: 'Sales where Region is West come to {f1.total}.', figures: [{ id: 'f1', value: sum('Sales'), filters: [{ column: 'Region', op: 'eq', value: 'West' }] }] }] }],
  ['remove duplicates then sort by Sales descending', { understood: 'Two edits to the sheet: remove duplicate rows, then sort by Sales, largest first.', steps: [{ kind: 'sheet', command: 'remove duplicates' }, { kind: 'sheet', command: 'sort by Sales descending' }] }],
  ['delete rows where Profit is empty', { understood: 'Delete the rows with no Profit.', steps: [{ kind: 'sheet', command: 'delete rows where Profit is empty' }] }],
  ['highlight rows where Region is "West" in yellow', { understood: 'Highlight the rows where Region is West in yellow.', steps: [{ kind: 'sheet', command: 'highlight rows where Region is "West" in yellow' }] }],
  ['make the header bold and freeze the top row', { understood: 'Two edits to the sheet: a bold header row, then freeze the top row.', steps: [{ kind: 'sheet', command: 'make the header bold' }, { kind: 'sheet', command: 'freeze the top row' }] }],
  ['rename the table to Orders', { understood: 'Rename the table to Orders.', steps: [{ kind: 'renameTable', to: 'Orders' }] }],
  ['rename Sales to Revenue', { understood: 'Rename the column Sales to Revenue.', steps: [{ kind: 'renameColumn', from: 'Sales', to: 'Revenue' }] }],
  ['rename Region to Area', { understood: 'Rename the column Region to Area.', steps: [{ kind: 'renameColumn', from: 'Region', to: 'Area' }] }],
  ['make a chart of Category by Region, then a bar chart of Sales by Segment, then rename the table to Orders', { understood: 'A stacked column chart of Category by Region, a bar chart of Sales by Segment, then the table renamed to Orders.', steps: [
    chart('stackedColumn', ['Region'], [{ agg: 'count' }], { series: 'Category', title: 'Category by Region' }),
    chart('bar', ['Segment'], [sum('Sales')], { title: 'Sales by Segment', sort: 'desc' }),
    { kind: 'renameTable', to: 'Orders' },
  ] }],
  ['make a dashboard of Sales and Profit by Region and Category', { understood: 'A dashboard page of Sales and Profit by Region and by Category.', steps: [{ kind: 'dashboard', title: 'Sales and Profit', charts: [
    { type: 'card', title: 'Total Sales', x: [], values: [sum('Sales')] },
    { type: 'card', title: 'Total Profit', x: [], values: [sum('Profit')] },
    { type: 'column', title: 'Sales and Profit by Region', x: ['Region'], values: [sum('Sales'), sum('Profit')], sort: 'desc' },
    { type: 'bar', title: 'Sales and Profit by Category', x: ['Category'], values: [sum('Sales'), sum('Profit')], sort: 'desc' },
    { type: 'heatmap', title: 'Sales by Region and Category', x: ['Region'], series: 'Category', values: [sum('Sales')] },
  ] }] }],
];

/** Each case as a checked entry. Stops on any case that fails, so the seed file never holds a wrong plan. */
function seedEntries(): LearnedEntry[] {
  const out: LearnedEntry[] = [];
  const fails: string[] = [];
  for (const [request, raw, schema = SALES] of CASES) {
    const { plan, problems } = normalizePlan({ version: 1, ...raw }, schema);
    if (!plan || problems.length) { fails.push(`${request}: ${problems.join('; ') || 'not a plan'}`); continue; }
    const check = verifyPlan(request, plan, schema);
    if (check.block.length || check.warn.length) { fails.push(`${request}: ${[...check.block, ...check.warn].join('; ')}`); continue; }
    const e = toEntry(request, plan, schema, 'seed', new Date('2026-11-03T00:00:00.000Z'));
    if (!validEntry(e)) { fails.push(`${request}: the entry did not validate`); continue; }
    // it must come back out of memory as the same plan
    const back = lookup([e], request, schema);
    if (!back || JSON.stringify(back.plan.steps) !== JSON.stringify(plan.steps)) { fails.push(`${request}: memory gave a different plan back`); continue; }
    out.push(e);
  }
  if (fails.length) { console.error(`Not trained, ${fails.length} case(s) failed:\n- ${fails.join('\n- ')}`); process.exit(1); }
  return out;
}

// made-up outlines a learned pattern is filled with, for training variety (headings only)
const POOL: Record<SchemaColumn['type'], string[]> = {
  text: ['Region', 'City', 'Category', 'Segment', 'Department', 'Channel', 'Product', 'Country', 'Brand', 'Status', 'Gender', 'Team'],
  number: ['Sales', 'Profit', 'Revenue', 'Cost', 'Quantity', 'Amount', 'Salary', 'Units', 'Margin', 'Score'],
  date: ['Order Date', 'Invoice Date', 'Date', 'Ship Date'],
  bool: ['Active', 'Returned', 'Paid'],
};
const WORDS = ['Orders', 'Summary', 'West', 'Online', 'Retail', 'Revenue', 'Area', 'North', 'Q1'];

function trainingRows(entries: LearnedEntry[], variants: number): string[] {
  const rows: string[] = [];
  let seed = 7;
  const pick = <T>(xs: T[]) => { seed = (seed * 1103515245 + 12345) % 2147483648; return xs[seed % xs.length]; };
  for (const e of entries) {
    for (let k = 0; k < variants; k++) {
      const used = new Set<string>();
      const name = (t: SchemaColumn['type']) => { let n = pick(POOL[t]); for (let i = 0; used.has(n) && i < 20; i++) n = pick(POOL[t]); used.add(n); return n; };
      const slots = e.slots.map(t => name(t));
      const fixed = (e.fixed ?? []).map(f => ({ name: f.name, type: f.type }));
      const words = new Map<string, string>();
      const request = e.pattern
        .replace(/\{c(\d+)\}/g, (_m, n) => slots[Number(n) - 1] ?? _m)
        .replace(/\{v(\d+)\}/g, (m) => { if (!words.has(m)) words.set(m, pick(WORDS)); return words.get(m)!; });
      const others = POOL.text.filter(n => !used.has(n)).slice(0, 2).map(n => col(n));
      const schema: BrainSchema = { tables: [{ name: 'Sheet1', columns: [...slots.map((n, i) => col(n, e.slots[i])), ...fixed.filter(f => !slots.includes(f.name)).map(f => col(f.name, f.type)), ...others] }] };
      const hit = lookup([e], request, schema);
      if (!hit) continue;
      if (verifyPlan(request, hit.plan, schema).block.length) continue;
      const { understood, steps } = hit.plan;
      rows.push(JSON.stringify({ messages: [
        { role: 'system', content: PLANNER_PERSONA },
        { role: 'user', content: buildPlanPrompt(request, schema) },
        { role: 'assistant', content: JSON.stringify({ understood, steps }) },
      ] }));
    }
  }
  return [...new Set(rows)];
}

const args = process.argv.slice(2);
const corpus = JSON.parse(readFileSync(CORPUS, 'utf8')) as Corpus;
const learned = corpus.entries.filter(e => e.source !== 'seed');
const seeds = seedEntries();
const entries = mergeEntries(seeds, learned);
writeFileSync(CORPUS, `${JSON.stringify({ version: 1, entries }, null, 1)}\n`);
console.log(`Ask's memory: ${seeds.length} checked seed entries, ${learned.length} learned from people.`);

const at = args.indexOf('--jsonl');
if (at >= 0) {
  const out = resolve(args[at + 1] ?? 'training/meebi-planner.jsonl');
  const v = args.indexOf('--variants');
  const rows = trainingRows(entries, v >= 0 ? Math.max(1, Number(args[v + 1]) || 6) : 6);
  mkdirSync(dirname(out), { recursive: true });
  writeFileSync(out, `${rows.join('\n')}\n`);
  console.log(`Training data: ${rows.length} checked examples written to ${out}.`);
}
