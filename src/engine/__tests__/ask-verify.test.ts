// MeeBI's check of every plan before it is carried out: a plan that leaves out a column the request
// names, makes another chart type, sums when an average was asked, skips a part, or states a number
// MeeBI did not work out is sent back with the reasons, and is never shown as a final answer.

import { describe, it, expect, vi, beforeEach, afterEach } from 'vitest';
import * as XLSX from 'xlsx';

const prompts: string[] = [];
let replies: (string | null)[] = [];
vi.mock('../../store/offlineAi', () => ({
  offlineReady: async () => true,
  offlinePlan: async (p: string) => { prompts.push(p); return replies.shift() ?? null; },
}));

import { useStore } from '../../store/store';
import { createWorkbook } from '../workbook';
import { importSpreadsheet, mergeImport } from '../../io/importer';
import { understand, runPlan, schemaFromWorkbook, changesData } from '../../store/brain';
import { verifyPlan, requestParts } from '../brain/verify';
import { normalizePlan, type BrainPlan } from '../brain/plan';
import { buildPlanPrompt, trimExtra } from '../brain/prompt';
import { similarEntries, validEntry, type LearnedEntry } from '../brain/learn';
import seed from '../../learning/ask-corpus.json';

const st = () => useStore.getState();
function open() {
  const rows: unknown[][] = [['region', 'industry', 'owner_education', 'registered_msme', 'annual_sales', 'Order Date']];
  for (let i = 0; i < 80; i++) rows.push([['North', 'South', 'East', 'West'][i % 4], ['Food', 'IT'][i % 2], ['Graduate', 'Below 10th'][(i * 3) % 2], i % 3 ? 'Yes' : 'No', 100 + i * 7, `202${3 + (i % 2)}-0${1 + (i % 9)}-15`]);
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(rows), 'Sheet1');
  st().openWorkbook(mergeImport(createWorkbook('Check'), importSpreadsheet(new Uint8Array(XLSX.write(wb, { type: 'array', bookType: 'xlsx' }))), true));
}
const plan = (raw: unknown): BrainPlan => normalizePlan(raw, schemaFromWorkbook()).plan!;
const chart = (type: string, x: string[], values: unknown[], series?: string) => ({ kind: 'chart', chart: { type, x, values, ...(series ? { series } : {}) } });
const check = (request: string, raw: unknown) => verifyPlan(request, plan(raw), schemaFromWorkbook());

const RIGHT = { understood: 'Businesses in each region by owner education.', steps: [chart('stackedColumn', ['region'], [{ agg: 'count' }], 'owner_education')] };
const WRONG = { understood: 'Registered businesses by region.', steps: [chart('stackedColumn', ['region'], [{ agg: 'count' }], 'registered_msme')] };

describe('the plan check', () => {
  beforeEach(open);

  it('turns down the misread that started this: owner education asked, registered_msme made', () => {
    const c = check('Make owner education chart with respect to region', WRONG);
    expect(c.block.join(' ')).toMatch(/owner_education/);
    expect(check('Make owner education chart with respect to region', RIGHT)).toEqual({ block: [], warn: [] });
  });

  it('checks the chart type, the kind of number and every part of the request', () => {
    expect(check('pie chart of annual sales by region', { understood: '', steps: [chart('column', ['region'], [{ column: 'annual_sales', agg: 'sum' }])] }).block.join(' ')).toMatch(/pie/);
    expect(check('pie chart of annual sales by region', { understood: '', steps: [chart('donut', ['region'], [{ column: 'annual_sales', agg: 'sum' }])] }).block).toEqual([]);
    expect(check('average annual sales by industry', { understood: '', steps: [chart('bar', ['industry'], [{ column: 'annual_sales', agg: 'sum' }])] }).block.join(' ')).toMatch(/average/);
    const twoParts = 'chart of annual sales by region, then rename the table to Orders';
    expect(requestParts(twoParts)).toHaveLength(2);
    const c = check(twoParts, { understood: '', steps: [chart('column', ['region'], [{ column: 'annual_sales', agg: 'sum' }])] });
    expect(c.block.join(' ')).toMatch(/2 parts/);
    expect(c.block.join(' ')).toMatch(/rename/);
    expect(check(twoParts, { understood: '', steps: [chart('column', ['region'], [{ column: 'annual_sales', agg: 'sum' }]), { kind: 'renameTable', to: 'Orders' }] }).block).toEqual([]);
  });

  it('never lets an answer state a number MeeBI did not work out', () => {
    const made = { understood: '', steps: [{ kind: 'answer', text: 'North leads with 4,210 in sales.', figures: [{ id: 'f1', value: { column: 'annual_sales', agg: 'sum' }, by: ['region'] }] }] };
    expect(check('which region has the most annual sales?', made).block.join(' ')).toMatch(/4210|no blanks/);
    const good = { understood: '', steps: [{ kind: 'answer', text: '{f1.top} leads the top 3 with {f1.topValue}.', figures: [{ id: 'f1', value: { column: 'annual_sales', agg: 'sum' }, by: ['region'] }] }] };
    expect(check('top 3 regions by annual sales?', good).block).toEqual([]);
    const badBlank = { understood: '', steps: [{ kind: 'answer', text: '{f2.top} leads.', figures: [{ id: 'f1', value: { column: 'annual_sales', agg: 'sum' }, by: ['region'] }] }] };
    expect(check('which region has the most annual sales?', badBlank).block.join(' ')).toMatch(/f2/);
  });

  it('wants a sheet edit for an edit, and an answer for a question', () => {
    expect(check('remove duplicates and sort by annual_sales', RIGHT).block.join(' ')).toMatch(/sheet/);
    expect(check('which region has the most annual sales?', { understood: '', steps: [{ kind: 'renameTable', to: 'X' }] }).block.join(' ')).toMatch(/question/);
  });
});

describe('checked before it runs', () => {
  beforeEach(() => { prompts.length = 0; replies = []; open(); });
  afterEach(() => vi.unstubAllGlobals());

  it('a plan that fails the check is written again with the reasons, and the corrected one is used', async () => {
    replies = [JSON.stringify(WRONG), JSON.stringify(RIGHT)];
    const stages: string[] = [];
    const u = await understand('Make an owner education graph wrt region please, as stacked bars', s => stages.push(s));
    expect(u && 'plan' in u).toBe(true);
    if (!u || !('plan' in u)) return;
    expect(prompts).toHaveLength(2);
    expect(prompts[1]).toMatch(/turned down because:\n- the request names the column "owner_education"/);
    expect(stages).toContain('retry');
    expect(u.source).toBe('offline');
    expect(u.check.block).toEqual([]);
    expect(JSON.stringify(u.plan)).toContain('owner_education');
  });

  it('a plan that still fails is flagged, never shown as a final answer, and not learned', async () => {
    replies = [JSON.stringify(WRONG), JSON.stringify(WRONG)];
    const u = await understand('Make an owner education graph wrt region please, as stacked bars');
    if (!u || !('plan' in u)) throw new Error('no plan');
    expect(u.check.block.length).toBeGreaterThan(0);
    expect(u.entry).toBeUndefined();
    const run = await runPlan(u.plan, 'q', undefined, u.check);
    expect(run.reply.text).toMatch(/^Please check this one/);
    expect(run.reply.confidence).toBeLessThan(0.5);
    expect(run.reply.verification!.failed.join(' ')).toMatch(/Plan check: .*owner_education/);
  });

  it('a passing plan says so in its checks', async () => {
    const run = await runPlan(plan(RIGHT), 'Make owner education chart by region');
    expect(run.reply.verification!.passed[0]).toMatch(/^Plan check:/);
  });

  it('knows which plans change the data (those wait for a passing check)', () => {
    expect(changesData(plan(RIGHT))).toBe(false);
    expect(changesData(plan({ understood: '', steps: [{ kind: 'sheet', command: 'remove duplicates' }] }))).toBe(true);
  });
});

describe('teaching the planner from what MeeBI learned', () => {
  beforeEach(open);

  it('shows the closest learned plans as examples, with headings only', () => {
    const entries = (seed as { entries: unknown[] }).entries.filter(validEntry) as LearnedEntry[];
    const ex = similarEntries(entries, 'make a heat map of annual sales with respect to region and industry', schemaFromWorkbook());
    expect(ex.length).toBeGreaterThan(0);
    expect(ex[0][0]).toMatch(/heatmap/);
    const p = buildPlanPrompt('make a heat map of annual sales by region and industry', schemaFromWorkbook(), { examples: ex });
    expect(p).toContain('Plans MeeBI carried out and checked');
    expect(p).not.toMatch(/Below 10th|Graduate/);
  });

  it('the server keeps only short, plain extras', () => {
    const t = trimExtra({ examples: [['q', '{"a":1}'], ['bad', 'not json'], 'junk'], feedback: ['x'.repeat(5000), 42, 'ok'] });
    expect(t.examples).toEqual([['q', '{"a":1}']]);
    expect(t.feedback![0].length).toBeLessThanOrEqual(240);
    expect(t.feedback).toHaveLength(2);
  });
});
