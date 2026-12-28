// Ask keeps working when Gemini or Upstash fail. MeeBI's own reader answers the common questions on
// the device whatever the server is doing; the online helper (Gemini, with its usage counted in
// Upstash) is only an extra for requests the reader can't follow. When Gemini is down, busy or out
// of quota, or Upstash is down, slow or over its own monthly limit, Ask still answers, says in one
// friendly line that the answer came from the device, and stops asking the helper for a while. The
// shared Gemini key stays protected: with no working store, much lower per-instance limits apply,
// and limits the store did count are never bypassed. With online Ask off nothing is sent at all.

import { describe, it, expect, vi, beforeEach, afterEach } from 'vitest';
import * as XLSX from 'xlsx';
import { useStore } from '../../store/store';
import { createWorkbook } from '../workbook';
import { importSpreadsheet, mergeImport } from '../../io/importer';
import { converse, starters } from '../assistant';
import { understand, askPlanner, withPlannerAway, resetPlannerRest, answeredLocally, PLANNER_REST_MS } from '../../store/brain';
import { quotaCheck, sharedAllow, resetFallbackCounts, FALLBACK_RATE, STORE_TIMEOUT_MS } from '../../../api/understand';
import planHandler, { PLAN_MODELS } from '../../../api/plan';

const env = (globalThis as unknown as { process: { env: Record<string, string | undefined> } }).process.env;
const st = () => useStore.getState();
const STORE = { UPSTASH_REDIS_REST_URL: 'https://redis.test', UPSTASH_REDIS_REST_TOKEN: 't' };
const jsonRes = (b: unknown, status = 200) => new Response(JSON.stringify(b), { status, headers: { 'content-type': 'application/json' } });

function salesRows() {
  const regions = ['North', 'South', 'East', 'West'], products = ['Tea', 'Coffee', 'Juice'];
  const out: unknown[][] = [['Order ID', 'Region', 'Product', 'Revenue', 'Units']];
  for (let i = 0; i < 120; i++) out.push([`O${i}`, regions[i % 4], products[i % 3], 100 + (i % 10) * 25, 1 + (i % 6)]);
  return out;
}
function open() {
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(salesRows()), 'Sales');
  st().openWorkbook(mergeImport(createWorkbook('Shop'), importSpreadsheet(new Uint8Array(XLSX.write(wb, { type: 'array', bookType: 'xlsx' }))), true));
}
const ask = (q: string) => converse(q, st().model);

// the expected numbers, worked out from the rows above
const rows = salesRows().slice(1) as [string, string, string, number, number][];
const TOTAL = rows.reduce((a, r) => a + r[3], 0);
const NORTH = rows.filter(r => r[1] === 'North').reduce((a, r) => a + r[3], 0);
const fmt = (n: number) => n.toLocaleString('en-US');

/** The browser, with online Ask on or off, and a server that fails in the given way. */
function browser(on: boolean, server: (url: string, init?: RequestInit) => Promise<Response>) {
  const store = new Map<string, string>(on ? [['meebi.assist.on', '1']] : []);
  vi.stubGlobal('localStorage', { getItem: (k: string) => store.get(k) ?? null, setItem: (k: string, v: string) => void store.set(k, v), removeItem: (k: string) => void store.delete(k) });
  vi.stubGlobal('location', { protocol: 'https:', origin: 'https://meebi.test' });
  const f = vi.fn(async (url: string, init?: RequestInit) => (url === '/api/learn' ? jsonRes({ version: 1, entries: [] }) : server(url, init)));
  vi.stubGlobal('fetch', f);
  return { f, planCalls: () => f.mock.calls.filter(c => c[0] === '/api/plan').length };
}

/** Each way the server side can fail, as the app sees it. */
const FAILURES: [string, () => Promise<Response>][] = [
  ['Gemini down (every model failed)', async () => jsonRes({ plan: null, reason: 'gemini', error: 'Gemini could not be reached just now.' })],
  ['Gemini out of quota or the usage limit reached', async () => jsonRes({ plan: null, reason: 'quota', error: 'Too many requests for now.' }, 429)],
  ['Upstash down with the fallback turned off', async () => jsonRes({ plan: null, reason: 'paused', error: 'paused' }, 503)],
  ['the server itself broken (not JSON)', async () => new Response('<html>502</html>', { status: 502, headers: { 'content-type': 'text/html' } })],
  ['no network to the server', async () => { throw new TypeError('Failed to fetch'); }],
];

describe('common questions are answered on the device, whatever the server does', () => {
  beforeEach(() => { open(); resetPlannerRest(); });
  afterEach(() => { vi.unstubAllGlobals(); resetPlannerRest(); });

  for (const [name, fail] of FAILURES) {
    it(`${name}: totals, counts, averages and rankings still answer, with no call to the helper`, () => {
      const { f } = browser(true, fail);
      const total = ask('total Revenue');
      expect(total?.text).toContain(fmt(TOTAL));
      expect(answeredLocally('total Revenue', total!)).toBe(true);
      expect(ask('total Revenue for North')?.text).toContain(fmt(NORTH));
      expect(ask('how many orders are there')?.text).toMatch(/120/);
      expect(ask('average Revenue')?.text).toContain(fmt(TOTAL / 120));
      const byRegion = ask('Revenue by Region');
      expect(byRegion?.visual?.category[0]?.column).toBe('Region');
      expect(ask('which Product has the highest Revenue')?.text).toMatch(/Tea|Coffee|Juice/);
      // the reader works on the device: none of this asked the server anything
      expect(f).not.toHaveBeenCalled();
    });
  }
});

describe('a request that needs the planner, when the planner fails', () => {
  beforeEach(() => { open(); resetPlannerRest(); });
  afterEach(() => { vi.unstubAllGlobals(); resetPlannerRest(); });
  const HARD = 'whip up something showing how our juice business stacks up regionally and then tidy the table name';

  for (const [name, fail] of FAILURES) {
    it(`${name}: a friendly reason, questions that work here, and no waiting on the next question`, async () => {
      const b = browser(true, fail);
      const u = await understand(HARD);
      expect(u && 'error' in u).toBe(true);
      const got = u as { error: string; reason?: string };
      expect(got.reason).toBeTruthy();
      expect(got.error).toMatch(/still work on this device/);
      expect(got.error).not.toMatch(/undefined|\[object|<html>|ECONN|Failed to fetch/);
      expect(b.planCalls()).toBe(1);

      // with no answer of its own, Ask says why and offers questions it can answer here
      const none = withPlannerAway(null, got, starters(st().model));
      expect(none.text).toBe(got.error);
      expect(none.followUps.length).toBeGreaterThan(0);
      // with an answer of its own, the answer stays and one line says it came from the device
      const mine = ask('Revenue by Region')!;
      const kept = withPlannerAway(mine, got);
      expect(kept.text).toBe(mine.text);
      expect(kept.visual).toEqual(mine.visual);
      expect(kept.caveats?.at(-1)).toMatch(/^Answered with MeeBI's own understanding on your device, because /);

      // the next question does not wait for the same failure: the helper rests for a while
      const again = await understand(`${HARD} please`);
      expect(again && 'error' in again).toBe(true);
      expect(b.planCalls()).toBe(1);
    });
  }

  it('the helper is asked again once its rest is over', async () => {
    const b = browser(true, async () => jsonRes({ plan: null, reason: 'gemini', error: 'down' }));
    await askPlanner('x y z', { tables: [] });
    const t0 = Date.now(); // after the first call: the rest starts when it fails, so a slow machine must not put t0 before that
    expect(b.planCalls()).toBe(1);
    const clock = vi.spyOn(Date, 'now').mockReturnValue(t0 + PLANNER_REST_MS.down + 1);
    try { await askPlanner('x y z', { tables: [] }); } finally { clock.mockRestore(); }
    expect(b.planCalls()).toBe(2);
  });

  it('a slow helper: Ask stops waiting, says so, and the next one is not kept waiting', async () => {
    const b = browser(true, async (_u, init) => new Promise((_r, rej) => { init?.signal?.addEventListener('abort', () => rej(Object.assign(new Error('t'), { name: 'TimeoutError' }))); }));
    const first = await askPlanner('total revenue', { tables: [] }, 50);
    expect(first).toMatchObject({ error: expect.stringMatching(/didn't answer within/) });
    const t = Date.now();
    const second = await askPlanner('total revenue', { tables: [] }, 50);
    expect(Date.now() - t).toBeLessThan(40);
    expect(second).toMatchObject({ reason: expect.stringMatching(/slow/) });
    expect(b.planCalls()).toBe(1);
  });

  it('online Ask off: nothing is sent anywhere, even with every failure above', async () => {
    const b = browser(false, async () => { throw new Error('must not be called'); });
    const u = await understand(HARD);
    expect(u).toMatchObject({ error: expect.stringMatching(/online Ask is off/) });
    expect(ask('total Revenue')?.text).toContain(fmt(TOTAL));
    expect(b.f).not.toHaveBeenCalled();
  });
});

describe('the server when Upstash fails', () => {
  beforeEach(() => resetFallbackCounts());
  afterEach(() => { vi.unstubAllGlobals(); delete env.GEMINI_API_KEY; delete env.UPSTASH_REDIS_REST_URL; delete env.UPSTASH_REDIS_REST_TOKEN; delete env.ASSIST_FALLBACK_DAILY_CAP; });

  const overLimit400 = vi.fn(async () => jsonRes({ error: 'ERR max requests limit exceeded. Limit: 500000, Usage: 500000' }, 400)) as unknown as typeof fetch;
  const overLimitPerCommand = vi.fn(async () => jsonRes(Array(6).fill({ error: 'ERR max requests limit exceeded' }))) as unknown as typeof fetch;
  const down = vi.fn(async () => { throw new TypeError('getaddrinfo ENOTFOUND'); }) as unknown as typeof fetch;

  it('Upstash over its monthly limit (either way it says so) counts as no store, not as a verdict', async () => {
    expect(await sharedAllow('1.1.1.1', STORE, Date.now(), overLimit400)).toBeNull();
    expect(await sharedAllow('1.1.1.1', STORE, Date.now(), overLimitPerCommand)).toBeNull();
    expect(await quotaCheck('1.1.1.1', STORE, Date.now(), overLimit400)).toBe('ok');
    expect(await quotaCheck('1.1.1.2', STORE, Date.now(), overLimitPerCommand)).toBe('ok');
  });

  it('a hanging Upstash is given up on quickly', async () => {
    const hang = vi.fn((_u: string, init?: RequestInit) => new Promise<Response>((_r, rej) => init?.signal?.addEventListener('abort', () => rej(new Error('aborted'))))) as unknown as typeof fetch;
    const t = Date.now();
    expect(await quotaCheck('1.1.1.3', STORE, Date.now(), hang)).toBe('ok');
    expect(Date.now() - t).toBeLessThan(STORE_TIMEOUT_MS + 1000);
  });

  it('the fallback limits are much lower than the shared ones, per address and per instance', async () => {
    const now = Date.parse('2026-11-16T10:00:00Z');
    const one = [];
    for (let i = 0; i < 10; i++) one.push(await quotaCheck('2.2.2.2', STORE, now, down));
    expect(one.filter(v => v === 'ok')).toHaveLength(FALLBACK_RATE.perMinute);
    // across a day, one address gets at most its fallback day's worth
    let day = 0;
    for (let m = 0; m < 60; m++) for (let i = 0; i < 3; i++) if (await quotaCheck('3.3.3.3', STORE, now + m * 60_000, down) === 'ok') day++;
    expect(day).toBe(FALLBACK_RATE.perDay);
    // and many addresses together stop at the instance's cap
    resetFallbackCounts();
    let all = 0;
    for (let i = 0; i < 40; i++) if (await quotaCheck(`10.1.0.${i}`, { ...STORE, ASSIST_FALLBACK_DAILY_CAP: '25' }, now, down) === 'ok') all++;
    expect(all).toBe(25);
  });

  it('limits the store did count are never bypassed (no stale-quota way around them)', async () => {
    const counted = vi.fn(async () => jsonRes([{ result: 1 }, { result: 1 }, { result: 1 }, { result: 1 }, { result: 999_999 }, { result: 1 }])) as unknown as typeof fetch;
    expect(await quotaCheck('4.4.4.4', STORE, Date.now(), counted)).toBe('limited');
  });

  it('/api/plan with Upstash down still gets a plan from Gemini, under the lower limits', async () => {
    env.GEMINI_API_KEY = 'k'; Object.assign(env, STORE);
    const plan = { understood: 'Revenue by region.', steps: [{ kind: 'chart', chart: { type: 'column', title: 'Revenue by region', x: ['Region'], values: [{ column: 'Revenue', agg: 'sum' }] } }] };
    const f = vi.fn(async (url: string) => {
      if (url.startsWith('https://redis.test')) throw new TypeError('ECONNREFUSED');
      return jsonRes({ candidates: [{ content: { parts: [{ text: JSON.stringify(plan) }] } }] });
    });
    vi.stubGlobal('fetch', f);
    const schema = { tables: [{ name: 'Sales', columns: [{ name: 'Region', type: 'text' }, { name: 'Revenue', type: 'number' }] }] };
    const call = () => planHandler(new Request('https://meebi.test/api/plan', { method: 'POST', headers: { origin: 'https://meebi.test', 'x-forwarded-for': '7.7.7.7' }, body: JSON.stringify({ request: 'revenue by region chart', schema }) }));
    const res = await call();
    expect(res.status).toBe(200);
    expect((await res.json()).plan.steps[0].chart.x).toEqual(['Region']);
    // past the lower limit the helper says "too many requests", and the app answers on its own
    const after = [];
    for (let i = 0; i < FALLBACK_RATE.perMinute; i++) after.push((await call()).status);
    expect(after.at(-1)).toBe(429);
  });

  it('/api/plan with Gemini down on every model: a plain reason, after trying each model once', async () => {
    env.GEMINI_API_KEY = 'k'; env.ASSIST_FALLBACK_DAILY_CAP = '50';
    const gemini: string[] = [];
    const statuses = [503, 429, 500];
    vi.stubGlobal('fetch', vi.fn(async (url: string) => {
      gemini.push(url);
      if (gemini.length === PLAN_MODELS.length) throw new TypeError('socket hang up');
      return new Response('{}', { status: statuses[gemini.length % 3] });
    }));
    const res = await planHandler(new Request('https://meebi.test/api/plan', { method: 'POST', headers: { origin: 'https://meebi.test', 'x-forwarded-for': '8.8.8.8' }, body: JSON.stringify({ request: 'revenue by region', schema: { tables: [] } }) }));
    expect(res.status).toBe(200);
    expect(await res.json()).toMatchObject({ plan: null, reason: 'gemini' });
    expect(gemini).toHaveLength(PLAN_MODELS.length);
  });
});
