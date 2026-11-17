// Ask's brain: a request the built-in reader misreads ("owner education chart with respect to
// region" answered with registered_msme), a request of several steps, a dashboard and a heat map
// are read into a JSON plan (from memory, else by Gemini on the server seeing only the column
// headings) and carried out by MeeBI's engine, with every visual checked a second way. What was
// understood is learned and shared, so the next request of the same kind needs no Gemini call.

import { describe, it, expect, vi, beforeEach, afterEach } from 'vitest';
import * as XLSX from 'xlsx';
import { useStore } from '../../store/store';
import { createWorkbook } from '../workbook';
import { importSpreadsheet, mergeImport } from '../../io/importer';
import { converse } from '../assistant';
import { schemaFromWorkbook, runPlan, readerMissed, understand, toVisual, closestValue, MULTI_STEP, MAKE_ASK } from '../../store/brain';
import { fillAnswer } from '../brain/fill';
import { normalizePlan, trimSchema, type BrainPlan, type BrainSchema } from '../brain/plan';
import { buildPlanPrompt, parsePlanReply } from '../brain/prompt';
import { toEntry, lookup, fillEntry, validEntry, readRequest } from '../brain/learn';
import planHandler from '../../../api/plan';
import { contribute, setupOf } from '../../../api/learn';
import seed from '../../learning/ask-corpus.json';

const st = () => useStore.getState();
function msmeRows() {
  const regions = ['North', 'South', 'East', 'West', 'Central'], edu = ['Graduate', 'Post Graduate', 'Higher Secondary', 'Below 10th'], ind = ['Textiles', 'Food', 'IT', 'Retail'];
  const out: unknown[][] = [['enterprise_id', 'region', 'industry', 'owner_education', 'owner_gender', 'registered_msme', 'annual_sales', 'employees']];
  for (let i = 0; i < 400; i++) out.push([`E${i}`, regions[i % 5], ind[(i * 7) % 4], edu[(i * 3) % 4], i % 3 ? 'Male' : 'Female', (i * 13) % 10 < 7 ? 'Yes' : 'No', 1000 + ((i * 37) % 500) * 10, 1 + (i % 40)]);
  return out;
}
function open(rows: unknown[][], name = 'MSME') {
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(rows), 'Sheet1');
  st().openWorkbook(mergeImport(createWorkbook(name), importSpreadsheet(new Uint8Array(XLSX.write(wb, { type: 'array', bookType: 'xlsx' }))), true));
}
const pageVisuals = () => { const s = st(); const rep = s.wb.reports.find(r => r.id === s.activeReportId) ?? s.wb.reports[0]; return rep?.pages.flatMap(p => p.visuals) ?? []; };

// plans as Gemini wrote them for these requests (gemini-3.5-flash-lite, from the column headings only)
const EDUCATION_BY_REGION = { understood: 'A stacked column chart counting businesses in each region, split by owner education.', steps: [{ kind: 'chart', chart: { type: 'stackedColumn', title: 'Owner education by region', x: ['region'], series: 'owner_education', values: [{ agg: 'count' }] } }] };
const SEVERAL = { understood: 'A stacked column chart of owner education by region, a bar chart of sales by industry, followed by renaming the table to MSME and the owner_gender column to Gender.', steps: [{ kind: 'chart', chart: { type: 'stackedColumn', title: 'Owner education by region', x: ['region'], series: 'owner_education', values: [{ agg: 'count' }] } }, { kind: 'chart', chart: { type: 'bar', title: 'Sales by industry', x: ['industry'], values: [{ column: 'annual_sales', agg: 'sum' }], sort: 'desc' } }, { kind: 'renameTable', to: 'MSME' }, { kind: 'renameColumn', from: 'owner_gender', to: 'Gender' }] };
const HEAT = { understood: 'Heatmaps of total annual sales and total employees with region down the side and industry across.', steps: [{ kind: 'chart', chart: { type: 'heatmap', title: 'Annual sales by region and industry', table: 'Sheet1', x: ['region'], series: 'industry', values: [{ column: 'annual_sales', agg: 'sum' }] } }, { kind: 'chart', chart: { type: 'heatmap', title: 'Employees by region and industry', table: 'Sheet1', x: ['region'], series: 'industry', values: [{ column: 'employees', agg: 'sum' }] } }] };
const DASH = { understood: 'A dashboard page of total sales by region, by industry, and by both.', steps: [{ kind: 'dashboard', title: 'Sales by region and industry', charts: [{ type: 'card', title: 'Total sales', x: [], values: [{ column: 'annual_sales', agg: 'sum' }] }, { type: 'column', title: 'Sales by region', x: ['region'], values: [{ column: 'annual_sales', agg: 'sum' }], sort: 'desc' }, { type: 'bar', title: 'Sales by industry', x: ['industry'], values: [{ column: 'annual_sales', agg: 'sum' }], sort: 'desc' }, { type: 'heatmap', title: 'Sales by region and industry', x: ['region'], series: 'industry', values: [{ column: 'annual_sales', agg: 'sum' }] }] }] };

const plan = (raw: unknown) => { const p = normalizePlan(raw, schemaFromWorkbook()); expect(p.problems).toEqual([]); return p.plan!; };

describe('what leaves the device', () => {
  beforeEach(() => open(msmeRows()));

  it('is only the table and column headings with their types', () => {
    const schema = schemaFromWorkbook();
    expect(schema.tables[0].columns.map(c => c.name)).toEqual(['enterprise_id', 'region', 'industry', 'owner_education', 'owner_gender', 'registered_msme', 'annual_sales', 'employees']);
    const text = JSON.stringify(schema) + buildPlanPrompt('Make owner graduation chart with respect to region', schema);
    for (const value of ['Higher Secondary', 'Below 10th', 'Textiles', 'Female', 'E12', '1370']) expect(text).not.toContain(value);
  });

  it('drops values and counts a client tries to send, before the prompt is made', () => {
    const sneaky = { tables: [{ name: 'T', rows: 9, columns: [{ name: 'City', type: 'text', samples: ['Zanzibar', 'Timbuktu'], distinct: 2, values: ['Zanzibar'] }] }] } as unknown as BrainSchema;
    expect(trimSchema(sneaky)).toEqual({ tables: [{ name: 'T', columns: [{ name: 'City', type: 'text' }] }] });
    expect(buildPlanPrompt('chart of city', sneaky)).not.toMatch(/Zanzibar|Timbuktu/);
  });
});

describe('the misread request', () => {
  beforeEach(() => open(msmeRows()));

  it('is spotted: the built-in answer leaves out the column the request named', () => {
    for (const q of ['Make owner education chart with respect to region', 'Make owner graduation chart with respect to region']) {
      const local = converse(q, st().model, {});
      expect(readerMissed(q, local), q).toBe(true);
    }
    // an answer that uses what was asked is left alone
    const fine = converse('total annual_sales by region', st().model, {});
    expect(readerMissed('total annual_sales by region', fine)).toBe(false);
  });

  it('is built as owner education counted by region, and checked', async () => {
    const run = await runPlan(plan(EDUCATION_BY_REGION), 'Make owner education chart with respect to region');
    const v = pageVisuals().at(-1)!;
    expect(v.type).toBe('stackedColumn');
    expect(v.category[0].column).toBe('region');
    expect(v.series?.column).toBe('owner_education');
    expect(v.values[0].agg).toBe('count');
    expect(run.reply.verification!.failed).toEqual([]);
    expect(run.reply.verification!.passed.join(' ')).toMatch(/groups add up to the total of 400/);
    expect(run.reply.text).not.toMatch(/registered_msme/);
  });
});

describe('several steps at once', () => {
  beforeEach(() => open(msmeRows()));

  it('is seen as several steps', () => {
    const q = 'make a chart of owner education by region, then a bar chart of sales by industry, then rename the table to MSME and rename owner_gender to Gender';
    expect(MULTI_STEP.test(q) && MAKE_ASK.test(q)).toBe(true);
  });

  it('does every step in order, the renames too, and checks each', async () => {
    const run = await runPlan(plan(SEVERAL), 'several');
    const vs = pageVisuals();
    expect(vs.map(v => v.type)).toEqual(expect.arrayContaining(['stackedColumn', 'bar']));
    expect(vs.find(v => v.type === 'bar')!.values[0]).toMatchObject({ column: 'annual_sales', agg: 'sum' });
    const t = st().wb.tables.find(x => !x.dateTable)!;
    expect(t.name).toBe('MSME');
    expect(st().model.dataset(t.id)!.headers).toContain('Gender');
    const ver = run.reply.verification!;
    expect(ver.failed).toEqual([]);
    expect(ver.passed.length).toBeGreaterThanOrEqual(4);
    expect(run.reply.points.filter(p => /^Step \d/.test(p))).toHaveLength(4);
    expect(run.made).toMatch(/^Done: /);
  });
});

describe('heat maps and dashboards', () => {
  beforeEach(() => open(msmeRows()));

  it('makes a heat map as a coloured grid of region by industry, not a map', async () => {
    await runPlan(plan(HEAT), 'heat');
    const heat = pageVisuals().filter(v => v.type === 'heatmap');
    expect(heat).toHaveLength(2);
    expect(heat[0].category[0].column).toBe('region');
    expect(heat[0].series?.column).toBe('industry');
    expect(heat[0].format.colorScale).toBe(true);
  });

  it('turns a heat map of two numbers into a coloured matrix', () => {
    const v = toVisual({ type: 'heatmap', x: ['region'], series: 'industry', values: [{ column: 'annual_sales', agg: 'sum' }, { column: 'employees', agg: 'sum' }] }, schemaFromWorkbook())!;
    expect(v.type).toBe('matrix');
    expect(v.values).toHaveLength(2);
    expect(v.format.colorScale).toBe(true);
  });

  it('builds a dashboard on its own page with every visual checked', async () => {
    const run = await runPlan(plan(DASH), 'dash');
    const s = st();
    const page = s.wb.reports[0].pages.find(p => p.id === s.activePageId)!;
    expect(page.name).toBe('Sales by region and industry');
    expect(page.visuals.map(v => v.type)).toEqual(['card', 'column', 'bar', 'heatmap']);
    expect(run.reply.verification!.failed).toEqual([]);
    expect(run.reply.verification!.passed.length).toBe(4);
  });
});

describe('reading a plan', () => {
  beforeEach(() => open(msmeRows()));

  it('keeps only columns in the data and fixes what can be fixed', () => {
    const { plan: p, problems } = normalizePlan({ understood: 'x', steps: [
      { kind: 'chart', chart: { type: 'Clustered Column', x: ['Region'], values: [{ column: 'Annual Sales', agg: 'average' }] } },
      { kind: 'chart', chart: { type: 'bar', x: ['country'], values: [{ agg: 'count' }] } },
      { kind: 'chart', chart: { type: 'pie', x: ['industry'], values: [{ column: 'owner_gender', agg: 'sum' }] } },
      { kind: 'deleteEverything' },
    ] }, schemaFromWorkbook());
    expect(p!.steps).toHaveLength(2);
    expect(p!.steps[0]).toMatchObject({ kind: 'chart', chart: { type: 'column', x: ['region'], values: [{ column: 'annual_sales', agg: 'avg' }] } });
    // a sum of a text column is a count of it
    expect(p!.steps[1]).toMatchObject({ chart: { values: [{ column: 'owner_gender', agg: 'count' }] } });
    expect(problems.join(' ')).toMatch(/no column called country/);
    expect(problems.join(' ')).toMatch(/deleteEverything/);
  });

  it('reads JSON out of a reply wrapped in a code block', () => {
    expect(parsePlanReply('```json\n{"steps":[]}\n```')).toEqual({ steps: [] });
    expect(parsePlanReply('no idea')).toBeNull();
  });

  it('puts a question back when nothing can be built', () => {
    const { plan: p } = normalizePlan({ understood: '', steps: [], clarify: 'Do you mean owner_education or owner_gender?' }, schemaFromWorkbook());
    expect(p!.clarify).toMatch(/owner_education or owner_gender/);
  });
});

describe('learning', () => {
  beforeEach(() => open(msmeRows()));

  it('turns column names and chosen words into slots', () => {
    const schema = schemaFromWorkbook();
    expect(readRequest('Make owner education chart with respect to region', schema).text.toLowerCase()).toBe('make {c1} chart by {c2}');
    const e = toEntry('make a chart of owner education by region, then rename the table to MSME', plan({ understood: 'u', steps: [SEVERAL.steps[0], { kind: 'renameTable', to: 'MSME' }] }), schema);
    expect(e.pattern).toBe('make chart of {c1} by {c2} then rename table to {v1}');
    expect(JSON.stringify(e.plan)).toContain('{c1}');
    expect(JSON.stringify(e.plan)).not.toContain('owner_education');
    expect(validEntry(e)).toBe(true);
  });

  it('reuses what it learned on the same kind of request, even on other data', () => {
    const e = toEntry('Make owner education chart with respect to region', plan(EDUCATION_BY_REGION), schemaFromWorkbook());
    // same request, other words: "graph", "w.r.t.", "please"
    expect(lookup([e], 'please create owner education graph w.r.t. region', schemaFromWorkbook())?.plan.steps[0]).toMatchObject({ chart: { series: 'owner_education', x: ['region'] } });
    // other data
    const other: BrainSchema = { tables: [{ name: 'Orders', columns: [{ name: 'Segment', type: 'text' }, { name: 'City', type: 'text' }, { name: 'Sales', type: 'number' }] }] };
    expect(fillEntry(e, 'make segment chart with respect to city', other)?.steps[0]).toMatchObject({ chart: { type: 'stackedColumn', x: ['City'], series: 'Segment' } });
    // a number in a text slot is a different request
    expect(fillEntry(e, 'make sales chart with respect to city', other)).toBeNull();
  });

  it('fills a value slot with the new word', () => {
    const schema = schemaFromWorkbook();
    const e = toEntry('rename the table to MSME', plan({ understood: 'Rename the table to MSME.', steps: [{ kind: 'renameTable', to: 'MSME' }] }), schema);
    expect(fillEntry(e, 'rename the table to Enterprises', schema)?.steps[0]).toEqual({ kind: 'renameTable', to: 'Enterprises' });
  });

  it('a request worked out by the planner is not sent again: the second time it comes from memory', async () => {
    // online Ask switched on (Trust & security): without it nothing is sent, see the test below
    const store = new Map<string, string>([['meebi.assist.on', '1']]);
    vi.stubGlobal('localStorage', { getItem: (k: string) => store.get(k) ?? null, setItem: (k: string, v: string) => void store.set(k, v), removeItem: (k: string) => void store.delete(k) });
    vi.stubGlobal('location', { protocol: 'https:' });
    // shared learning is on for this build
    vi.stubEnv('VITE_SHARED_LEARNING', 'on');
    const calls: string[] = [];
    vi.stubGlobal('fetch', vi.fn(async (url: string, init?: RequestInit) => {
      calls.push(`${init?.method ?? 'GET'} ${url}`);
      if (url === '/api/plan') {
        const body = JSON.parse(String(init!.body));
        expect(JSON.stringify(body)).not.toMatch(/Higher Secondary|Below 10th|Textiles/);
        return new Response(JSON.stringify({ plan: EDUCATION_BY_REGION }), { headers: { 'content-type': 'application/json' } });
      }
      if (url === '/api/learn' && init?.method === 'POST') return new Response(JSON.stringify({ accepted: JSON.parse(String(init.body)).entries.map((e: { id: string }) => e.id) }), { headers: { 'content-type': 'application/json' } });
      return new Response(JSON.stringify({ version: 1, entries: [] }), { headers: { 'content-type': 'application/json' } });
    }));
    try {
      const stages: string[] = [];
      // a request no seed entry covers
      const a = await understand('show how owner education differs among the region', s => stages.push(s));
      expect(a && 'plan' in a && a.source).toBe('gemini');
      expect(stages).toEqual(['memory', 'gemini', 'verifying']);
      await new Promise(r => setTimeout(r, 0));
      // what was learned went to the shared learning file in the background
      expect(calls).toContain('POST /api/learn');
      const b = await understand('Show how owner education differs among the region');
      expect(b && 'plan' in b && b.source).toBe('learned');
      expect(calls.filter(c => c === 'POST /api/plan')).toHaveLength(1);
    } finally { vi.unstubAllGlobals(); vi.unstubAllEnvs(); }
  });

  it('ships with seed entries that are all valid and answer the examples asked for', () => {
    const entries = (seed as { entries: unknown[] }).entries;
    expect(entries.length).toBeGreaterThan(0);
    expect(entries.every(validEntry)).toBe(true);
    const schema = schemaFromWorkbook();
    expect(lookup(entries.filter(validEntry), 'Make owner education chart with respect to region', schema)?.plan.steps[0]).toMatchObject({ chart: { series: 'owner_education' } });
  });
});

describe('the planner on the server', () => {
  const env = (globalThis as unknown as { process: { env: Record<string, string | undefined> } }).process.env;
  const call = (body: unknown) => planHandler(new Request('https://meebi.test/api/plan', { method: 'POST', headers: { origin: 'https://meebi.test', 'x-forwarded-for': `10.0.0.${Math.floor(Math.random() * 250)}` }, body: JSON.stringify(body) }));
  const schema = { tables: [{ name: 'Sheet1', columns: [{ name: 'region', type: 'text', samples: ['Zanzibar'] }, { name: 'owner_education', type: 'text' }] }] };
  // a development server counts usage per instance; a deployed one needs the shared store (see online-ask-quota.test.ts)
  beforeEach(() => { env.ASSIST_LOCAL_QUOTA = '1'; });
  afterEach(() => { vi.unstubAllGlobals(); delete env.GEMINI_API_KEY; delete env.ASSIST_LOCAL_QUOTA; });

  it('says it is not set up without a key, and calls nothing', async () => {
    const f = vi.fn(); vi.stubGlobal('fetch', f);
    const j = await (await call({ request: 'x', schema })).json();
    expect(j.plan).toBeNull();
    expect(f).not.toHaveBeenCalled();
  });

  it('keeps the key on the server, sends headings only, and moves past a busy model', async () => {
    env.GEMINI_API_KEY = 'secret';
    const seen: { url: string; key: string | null; body: string }[] = [];
    vi.stubGlobal('fetch', vi.fn(async (url: string, init: RequestInit) => {
      seen.push({ url, key: new Headers(init.headers).get('x-goog-api-key'), body: String(init.body) });
      if (seen.length === 1) return new Response('{}', { status: 503 });
      return new Response(JSON.stringify({ candidates: [{ content: { parts: [{ text: JSON.stringify(EDUCATION_BY_REGION) }] } }] }), { headers: { 'content-type': 'application/json' } });
    }));
    const res = await call({ request: 'Make owner education chart with respect to region', schema });
    const j = await res.json();
    expect(JSON.stringify(j)).not.toContain('secret');
    expect(j.plan.steps[0].chart.series).toBe('owner_education');
    expect(seen).toHaveLength(2);
    expect(seen[1].key).toBe('secret');
    expect(seen[1].body).not.toContain('Zanzibar');
  });

  it('turns away other websites', async () => {
    env.GEMINI_API_KEY = 'k';
    const res = await planHandler(new Request('https://meebi.test/api/plan', { method: 'POST', headers: { origin: 'https://evil.test' }, body: '{}' }));
    expect(res.status).toBe(403);
  });
});

describe('sharing what was learned as a pull request', () => {
  beforeEach(() => open(msmeRows()));

  it('needs a token on the server', () => {
    expect(setupOf({})).toBeNull();
    // and shared learning switched on in so many words (QA: off until records are template-only)
    expect(setupOf({ LEARN_GITHUB_TOKEN: 't' })).toBeNull();
    expect(setupOf({ LEARN_GITHUB_TOKEN: 't', LEARN_SHARING: 'on' })).toMatchObject({ repo: 'Meeketank/MeeBI', branch: 'learning/ask-corpus', base: 'main' });
  });

  it('makes the learning branch, adds new entries and keeps one pull request open', async () => {
    const e = toEntry('Make owner education chart with respect to region', plan(EDUCATION_BY_REGION), schemaFromWorkbook());
    let file: string | null = null;
    let branch = false;
    const log: string[] = [];
    const gh = vi.fn(async (url: string, init: RequestInit = {}) => {
      const method = init.method ?? 'GET';
      const path = url.replace('https://api.github.com/repos/Meeketank/MeeBI', '');
      log.push(`${method} ${path.split('?')[0]}`);
      const ok = (b: unknown, status = 200) => new Response(JSON.stringify(b), { status, headers: { 'content-type': 'application/json' } });
      if (path === '/git/ref/heads/learning/ask-corpus') return branch ? ok({ object: { sha: 'b1' } }) : new Response('', { status: 404 });
      if (path === '/git/ref/heads/main') return ok({ object: { sha: 'm1' } });
      if (path === '/git/refs') { branch = true; return ok({}, 201); }
      if (path.startsWith('/contents/') && method === 'GET') return file ? ok({ content: btoa(file), sha: 's1' }) : new Response('', { status: 404 });
      if (path.startsWith('/contents/') && method === 'PUT') { file = atob(JSON.parse(String(init.body)).content); return ok({}, 201); }
      if (path.startsWith('/pulls') && method === 'GET') return ok(log.filter(l => l === 'POST /pulls').length ? [{ html_url: 'https://github.com/Meeketank/MeeBI/pull/9' }] : []);
      if (path === '/pulls' && method === 'POST') return ok({ html_url: 'https://github.com/Meeketank/MeeBI/pull/9' }, 201);
      return new Response('', { status: 500 });
    });
    const g = setupOf({ LEARN_GITHUB_TOKEN: 't', LEARN_SHARING: 'on' })!;
    const first = await contribute(g, [e], gh as unknown as typeof fetch);
    expect(first).toMatchObject({ accepted: [e.id], added: 1, pr: 'https://github.com/Meeketank/MeeBI/pull/9' });
    expect(JSON.parse(file!).entries[0].pattern).toBe('make {c1} chart by {c2}');
    // the same entry from another device: nothing written again, the same pull request
    const second = await contribute(g, [e], gh as unknown as typeof fetch);
    expect(second.added).toBe(0);
    expect(log.filter(l => l === 'PUT /contents/src/learning/ask-corpus.json')).toHaveLength(1);
    expect(log.filter(l => l === 'POST /pulls')).toHaveLength(1);
  });
});

describe('answers in words: the planner writes blanks, MeeBI fills them from the data', () => {
  beforeEach(() => open(msmeRows()));
  const ds = () => { const t = st().wb.tables.find(x => !x.dateTable)!; return st().model.dataset(t.id)!; };
  const col = (n: string) => ds().cols[ds().headers.indexOf(n)];

  it('fills the blanks with names and numbers worked out here', async () => {
    const run = await runPlan(plan({ understood: 'The industry with the most employees on average, and its lead.', steps: [{ kind: 'answer', text: '{f1.top} has the most employees on average, at {f1.topValue}, ahead of {f1.second} by {f1.gap}. Total sales: {f2.total}.', figures: [{ id: 'f1', value: { column: 'employees', agg: 'avg' }, by: ['industry'] }, { id: 'f2', value: { column: 'annual_sales', agg: 'sum' }, by: ['region'] }] }] }), 'q');
    // worked out independently
    const by = new Map<string, number[]>();
    col('industry').forEach((k, i) => { const a = by.get(String(k)) ?? []; a.push(col('employees')[i] as number); by.set(String(k), a); });
    const avgs = [...by].map(([k, xs]) => [k, xs.reduce((a, b) => a + b, 0) / xs.length] as const).sort((a, b) => b[1] - a[1]);
    const total = (col('annual_sales') as number[]).reduce((a, b) => a + b, 0);
    expect(run.reply.text).toContain(`${avgs[0][0]} has the most employees on average, at ${avgs[0][1].toLocaleString('en-US', { maximumFractionDigits: 1 })}`);
    expect(run.reply.text).toContain(`ahead of ${avgs[1][0]}`);
    expect(run.reply.text).toContain(`Total sales: ${total.toLocaleString('en-US')}`);
    expect(run.reply.text).not.toMatch(/\{f\d/);
    expect(run.reply.verification!.failed).toEqual([]);
    expect(run.reply.verification!.passed.join(' ')).toMatch(/add up to the total/);
  });

  it('reads a word the planner wrote as the value the data holds ("women" is Female)', async () => {
    const run = await runPlan(plan({ understood: 'u', steps: [{ kind: 'answer', text: '{f1.value} businesses are women owned.', figures: [{ id: 'f1', value: { agg: 'count' }, filters: [{ column: 'owner_gender', op: 'eq', value: 'women' }] }] }] }), 'q');
    const females = col('owner_gender').filter(x => x === 'Female').length;
    expect(run.reply.text).toBe(`${females} businesses are women owned.`);
    expect(closestValue(['Yes', 'No'], 'registered')).toBe('Yes');
    expect(closestValue(['North', 'South'], 'north')).toBe('North');
    expect(closestValue(['Graduate', 'Post Graduate'], 'graduates')).toBe('Graduate');
    expect(closestValue(['Pune'], 'Delhi')).toBe('Delhi');
  });

  it('says plainly when a blank cannot be filled', () => {
    const r = fillAnswer('{f1.top} leads; {f2.value} in all; {f1.nonsense}', [{ id: 'f1', total: 10, groups: [] }]);
    expect(r.text).toBe('(not available) leads; (not available) in all; (not available)');
    expect(r.missing).toHaveLength(3);
  });

  it('learns an answer as a pattern that works on other data', () => {
    const p = plan({ understood: 'u', steps: [{ kind: 'answer', text: '{f1.top} has the highest average annual_sales, at {f1.topValue}.', figures: [{ id: 'f1', value: { column: 'annual_sales', agg: 'avg' }, by: ['region'] }] }] });
    const e = toEntry('which region has the highest average annual sales', p, schemaFromWorkbook());
    expect(e.pattern).toBe('which {c1} has highest average {c2}');
    const other: BrainSchema = { tables: [{ name: 'Orders', columns: [{ name: 'Segment', type: 'text' }, { name: 'Profit', type: 'number' }] }] };
    const filled = fillEntry(e, 'Which segment has the highest average profit?', other)!;
    expect(filled.steps[0]).toMatchObject({ kind: 'answer', text: '{f1.top} has the highest average Profit, at {f1.topValue}.', figures: [{ value: { column: 'Profit', agg: 'avg' }, by: ['Segment'] }] });
  });
});

describe('edits to the sheet, done by MeeBI', () => {
  it('removes duplicates, deletes blank rows and sorts, in order, and reports each', async () => {
    const rows = msmeRows().slice(0, 21);
    rows.push([...rows[3]], [...rows[5]]);
    rows.push(['E99', 'North', 'IT', 'Graduate', 'Male', 'Yes', 5000, null]);
    open(rows);
    const run = await runPlan(plan({ understood: 'u', steps: [{ kind: 'sheet', command: 'remove duplicates' }, { kind: 'sheet', command: 'delete rows where employees is empty' }, { kind: 'sheet', command: 'sort by annual_sales descending' }] }), 'clean it');
    const t = st().wb.tables.find(x => !x.dateTable)!;
    const d = st().model.dataset(t.id)!;
    const sales = d.cols[d.headers.indexOf('annual_sales')] as number[];
    expect(d.rowCount).toBe(20);
    expect([...sales].sort((a, b) => b - a)).toEqual(sales);
    expect(d.cols[d.headers.indexOf('employees')].every(x => x !== null && x !== '')).toBe(true);
    expect(run.items.filter(i => i.kind === 'edit').map(i => i.status)).toEqual(['verified', 'verified', 'verified']);
    expect(run.reply.verification!.failed).toEqual([]);
  });

  it('tells the planner how to write edits, and still never sends values', () => {
    open(msmeRows());
    const p = buildPlanPrompt('clean this and sort by sales', schemaFromWorkbook());
    expect(p).toContain('sort by Amount descending, then by Name ascending');
    expect(p).toContain('{f1.top}');
    for (const v of ['Higher Secondary', 'Below 10th', 'Textiles']) expect(p).not.toContain(v);
  });
});

void (null as unknown as BrainPlan);

describe('the plans Gemini wrote pass MeeBI\'s check for the requests they answer', () => {
  beforeEach(() => open(msmeRows()));
  it('so a right plan is never sent back', async () => {
    const { verifyPlan } = await import('../brain/verify');
    const cases: [string, unknown][] = [
      ['Make owner education chart with respect to region', EDUCATION_BY_REGION],
      ['make a chart of owner education by region, then a bar chart of sales by industry, then rename the table to MSME and rename owner_gender to Gender', SEVERAL],
      ['make a heat map of annual sales and employees with respect to region and industry', HEAT],
      ['make a dashboard showing how much sales in which region and industry', DASH],
      ['remove duplicates, delete rows where employees is empty and sort by annual_sales high to low', { understood: 'u', steps: [{ kind: 'sheet', command: 'remove duplicates' }, { kind: 'sheet', command: 'delete rows where employees is empty' }, { kind: 'sheet', command: 'sort by annual_sales descending' }] }],
    ];
    for (const [q, raw] of cases) expect(verifyPlan(q, plan(raw), schemaFromWorkbook()), q).toEqual({ block: [], warn: [] });
  });
});
