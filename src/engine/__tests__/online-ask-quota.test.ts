// QA release blocker (P1, privacy and online Ask): with online Ask off no request reaches the online
// helper; with it on only the disclosed fields are sent; the usage limit is shared across server
// instances, and when the counting service is down the helper keeps going under much lower limits
// each instance keeps (or pauses, if the owner sets that) while everything on the device keeps working.

import { describe, it, expect, vi, afterEach } from 'vitest';
import { quotaCheck, RATE, FALLBACK_RATE, resetFallbackCounts } from '../../../api/understand';
import planHandler from '../../../api/plan';
import { askPlanner, ONLINE_ASK_OFF, resetPlannerRest } from '../../store/brain';
import { askAssist } from '../../macros/assist';
import { stripQuery } from '../../App';

const env = (globalThis as unknown as { process: { env: Record<string, string | undefined> } }).process.env;

/** An Upstash-style REST pipeline shared by any number of "server instances". */
function sharedRedis() {
  const kv = new Map<string, number>();
  const fetcher = vi.fn(async (_url: string, init?: RequestInit) => {
    const cmds = JSON.parse(String(init!.body)) as [string, string, number?][];
    const out = cmds.map(([op, k]) => (op === 'INCR' ? { result: kv.set(k, (kv.get(k) ?? 0) + 1).get(k) } : { result: 1 }));
    return new Response(JSON.stringify(out), { headers: { 'content-type': 'application/json' } });
  });
  return { kv, fetcher: fetcher as unknown as typeof fetch };
}
const STORE = { UPSTASH_REDIS_REST_URL: 'https://redis.test', UPSTASH_REDIS_REST_TOKEN: 't' };

describe('shared quota across server instances', () => {
  it('the per-minute limit holds no matter which instance answers', async () => {
    const r = sharedRedis();
    const now = Date.parse('2026-11-16T10:00:00Z');
    const verdicts = [];
    // each call stands for a different instance: none keeps its own count
    for (let i = 0; i < RATE.perMinute + 3; i++) verdicts.push(await quotaCheck('1.2.3.4', STORE, now, r.fetcher));
    expect(verdicts.filter(v => v === 'ok')).toHaveLength(RATE.perMinute);
    expect(verdicts.slice(RATE.perMinute)).toEqual(['limited', 'limited', 'limited']);
  });

  it('the daily cap for everyone is shared too', async () => {
    const r = sharedRedis();
    const env2 = { ...STORE, ASSIST_DAILY_CAP: '5' };
    const out = [];
    for (let i = 0; i < 7; i++) out.push(await quotaCheck(`10.0.0.${i}`, env2, Date.now(), r.fetcher));
    expect(out.filter(v => v === 'ok')).toHaveLength(5);
  });

  it('the counting service down, or not set up: the helper keeps going under much lower per-instance limits', async () => {
    resetFallbackCounts();
    const down = vi.fn(async () => { throw new TypeError('connect ECONNREFUSED'); }) as unknown as typeof fetch;
    const out = [];
    for (let i = 0; i < FALLBACK_RATE.perMinute + 2; i++) out.push(await quotaCheck('1.2.3.4', STORE, Date.parse('2026-11-16T10:00:00Z'), down));
    expect(out.filter(v => v === 'ok')).toHaveLength(FALLBACK_RATE.perMinute);
    expect(FALLBACK_RATE.perMinute).toBeLessThan(RATE.perMinute);
    const err500 = vi.fn(async () => new Response('err', { status: 500 })) as unknown as typeof fetch;
    expect(await quotaCheck('5.6.7.8', STORE, Date.now(), err500)).toBe('ok');
    expect(await quotaCheck('9.9.9.9', {}, Date.now())).toBe('ok');
    // the owner can still choose to pause instead
    expect(await quotaCheck('1.2.3.5', { ...STORE, ASSIST_FALLBACK_DAILY_CAP: '0' }, Date.now(), down)).toBe('unavailable');
    // only a development server opts into the full per-instance limits
    expect(await quotaCheck('1.2.3.4', { ASSIST_LOCAL_QUOTA: '1' }, Date.now())).toBe('ok');
  });

  it('/api/plan answers 503 with a plain message and never calls Gemini when the quota cannot be checked and the fallback is off', async () => {
    env.GEMINI_API_KEY = 'k'; env.ASSIST_FALLBACK_DAILY_CAP = '0';
    const f = vi.fn(); vi.stubGlobal('fetch', f);
    try {
      const res = await planHandler(new Request('https://meebi.test/api/plan', { method: 'POST', headers: { origin: 'https://meebi.test' }, body: JSON.stringify({ request: 'total revenue', schema: { tables: [] } }) }));
      expect(res.status).toBe(503);
      expect((await res.json()).error).toMatch(/paused/);
      expect(f).not.toHaveBeenCalled();
    } finally { delete env.GEMINI_API_KEY; delete env.ASSIST_FALLBACK_DAILY_CAP; vi.unstubAllGlobals(); }
  });
});

describe('online Ask switched off', () => {
  afterEach(() => { vi.unstubAllGlobals(); resetPlannerRest(); });
  const browser = (on: boolean) => {
    const store = new Map<string, string>(on ? [['meebi.assist.on', '1']] : []);
    vi.stubGlobal('localStorage', { getItem: (k: string) => store.get(k) ?? null, setItem: (k: string, v: string) => void store.set(k, v), removeItem: (k: string) => void store.delete(k) });
    vi.stubGlobal('location', { protocol: 'https:', origin: 'https://meebi.test' });
    const f = vi.fn(async (url: string, init?: RequestInit) => new Response(JSON.stringify(url === '/api/plan' ? { plan: null, sent: init?.body } : { text: null }), { headers: { 'content-type': 'application/json' } }));
    vi.stubGlobal('fetch', f);
    return f;
  };

  it('makes no request to the online helper and says so', async () => {
    const f = browser(false);
    const out = await askPlanner('total revenue by region', { tables: [{ name: 'Sales', columns: [{ name: 'Revenue', type: 'number' }] }] });
    expect(out).toMatchObject({ error: ONLINE_ASK_OFF });
    expect(await askAssist('chuck every big order into a new tab please', [{ name: 'Sales', columns: ['Revenue'] }])).toBeNull();
    expect(f).not.toHaveBeenCalled();
  });

  it('when on, sends only the question and the outline (names and types), never values', async () => {
    const f = browser(true);
    await askPlanner('total revenue by region', { tables: [{ name: 'Sales', columns: [{ name: 'Revenue', type: 'number', samples: ['Pune', 'Mumbai'] } as never, { name: 'Region', type: 'text' }] }] });
    expect(f).toHaveBeenCalledTimes(1);
    const body = JSON.parse(String((f.mock.calls[0] as unknown as [string, RequestInit])[1].body));
    expect(Object.keys(body).sort()).toEqual(['request', 'schema']);
    expect(body.request).toBe('total revenue by region');
    expect(JSON.stringify(body.schema)).not.toMatch(/Pune|Mumbai/);
    expect(body.schema.tables[0].columns.map((c: { name: string }) => c.name)).toEqual(['Revenue', 'Region']);
  });

  it('a slow helper is a plain timeout message, not a silent miss', async () => {
    browser(true);
    vi.stubGlobal('fetch', vi.fn(async (_u: string, init?: RequestInit) => new Promise((_r, rej) => { init?.signal?.addEventListener('abort', () => rej(Object.assign(new Error('t'), { name: 'TimeoutError' }))); })));
    const out = await askPlanner('total revenue', { tables: [] }, 50);
    expect(out).toMatchObject({ error: expect.stringMatching(/didn't answer within/) });
  });
});

describe('usage analytics', () => {
  it('records the page address only, never the query (a Drive invite carries a file id there)', () => {
    expect(stripQuery('https://meebi.meeket.in/?drive=1AbCdEfGhIjKlMn#x')).toBe('https://meebi.meeket.in/');
  });
});
