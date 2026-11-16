// Server side of the English helper (a Vercel function). The Gemini key lives only here, read from
// the GEMINI_API_KEY environment variable; the browser never sees it. Only the sentence and the
// sheet/column names come in, and only rewritten command lines go out.

import { buildAssistPrompt, parseAssistReply, ASSIST_LIMITS, type AssistSheet } from '../src/macros/assist';

export const config = { runtime: 'edge' };

// free-tier text models, tried in order; each has its own daily quota, so a model that's used up
// (or retired) moves on to the next
const MODELS = ['gemini-flash-lite-latest', 'gemini-2.5-flash-lite', 'gemini-flash-latest'];

const json = (body: unknown, status = 200) => new Response(JSON.stringify(body), { status, headers: { 'content-type': 'application/json', 'cache-control': 'no-store' } });

/**
 * Requests per address per minute. Kept in this server instance's memory: it stops a loop from one
 * address, but a spread-out attack across many instances needs a shared store (a KV database).
 */
export const RATE = { perMinute: 12, perDay: 300 };
const seen = new Map<string, { minute: number; m: number; day: number; d: number }>();
export function allow(ip: string, now = Date.now()): boolean {
  const minute = Math.floor(now / 60_000), day = Math.floor(now / 86_400_000);
  const e = seen.get(ip) ?? { minute, m: 0, day, d: 0 };
  if (e.minute !== minute) { e.minute = minute; e.m = 0; }
  if (e.day !== day) { e.day = day; e.d = 0; }
  if (e.m >= RATE.perMinute || e.d >= RATE.perDay) { seen.set(ip, e); return false; }
  e.m++; e.d++;
  seen.set(ip, e);
  if (seen.size > 50_000) for (const k of [...seen.keys()].slice(0, 10_000)) seen.delete(k);
  return true;
}

/** Most helper requests a day across every address, so the shared key's quota can't be spent by one client. */
export const GLOBAL_PER_DAY = 5_000;

type Env = Record<string, string | undefined>;

/**
 * Counts kept in a shared store when one is set up (Upstash Redis REST: UPSTASH_REDIS_REST_URL and
 * UPSTASH_REDIS_REST_TOKEN, as Vercel's KV integration sets), so the limits hold across every server
 * instance. Null when there is no store, or it can't be reached (the per-instance limits then apply).
 */
export async function sharedAllow(ip: string, env: Env, now = Date.now(), fetcher: typeof fetch = fetch): Promise<boolean | null> {
  const url = env.UPSTASH_REDIS_REST_URL ?? env.KV_REST_API_URL, token = env.UPSTASH_REDIS_REST_TOKEN ?? env.KV_REST_API_TOKEN;
  if (!url || !token) return null;
  const minute = Math.floor(now / 60_000), day = Math.floor(now / 86_400_000);
  const keys = [`assist:m:${ip}:${minute}`, `assist:d:${ip}:${day}`, `assist:all:${day}`];
  try {
    const res = await fetcher(`${url.replace(/\/$/, '')}/pipeline`, {
      method: 'POST',
      headers: { authorization: `Bearer ${token}`, 'content-type': 'application/json' },
      body: JSON.stringify([['INCR', keys[0]], ['EXPIRE', keys[0], 120], ['INCR', keys[1]], ['EXPIRE', keys[1], 90_000], ['INCR', keys[2]], ['EXPIRE', keys[2], 90_000]]),
    });
    if (!res.ok) return null;
    const out = await res.json() as { result?: number }[];
    const [m, , d, , all] = out.map(x => Number(x.result));
    const cap = Number(env.ASSIST_DAILY_CAP) || GLOBAL_PER_DAY;
    return m <= RATE.perMinute && d <= RATE.perDay && all <= cap;
  } catch { return null; }
}

export type QuotaVerdict = 'ok' | 'limited' | 'unavailable';

/**
 * May this request use the online helper? The limits are kept in the shared store, so they hold
 * across every server instance. With no store set up, or one that can't be reached, the helper is
 * turned off ('unavailable': fail closed) rather than falling back to counts that each instance
 * keeps on its own, which a burst spread over many instances would get around. Only a development
 * server opts into per-instance counting, with ASSIST_LOCAL_QUOTA=1. Nothing on the person's
 * device depends on this: Ask answers what it can locally and says the helper is unavailable.
 */
export async function quotaCheck(key: string, env: Env, now = Date.now(), fetcher: typeof fetch = fetch): Promise<QuotaVerdict> {
  const shared = await sharedAllow(key, env, now, fetcher);
  if (shared !== null) return shared ? 'ok' : 'limited';
  if (env.ASSIST_LOCAL_QUOTA === '1') return allow(key, now) && allowGlobal(now, Number(env.ASSIST_DAILY_CAP) || GLOBAL_PER_DAY) ? 'ok' : 'limited';
  return 'unavailable';
}

export const QUOTA_UNAVAILABLE = "The online helper is paused: its shared usage limit can't be checked right now. Everything that works on your device keeps working.";

/** The same total cap kept per instance when there is no shared store. */
let instanceDay = 0, instanceCount = 0;
export function allowGlobal(now = Date.now(), cap = GLOBAL_PER_DAY): boolean {
  const day = Math.floor(now / 86_400_000);
  if (day !== instanceDay) { instanceDay = day; instanceCount = 0; }
  return ++instanceCount <= cap;
}

export default async function handler(req: Request): Promise<Response> {
  if (req.method !== 'POST') return json({ error: 'POST only' }, 405);
  const key = (globalThis as { process?: { env?: Record<string, string | undefined> } }).process?.env?.GEMINI_API_KEY;
  if (!key) return json({ text: null });
  // only answer the app's own pages: a browser always sends Origin with this POST, so a request
  // without one (a script, curl) is turned away as well as one from another site
  const origin = req.headers.get('origin') ?? req.headers.get('referer');
  let sameSite = false;
  try { sameSite = !!origin && new URL(origin).host === new URL(req.url).host; } catch { sameSite = false; }
  const site = req.headers.get('sec-fetch-site');
  if (!sameSite || (site && site !== 'same-origin')) return json({ error: 'forbidden' }, 403);
  // a few requests a minute from one address is plenty for a person; more uses up the shared quota
  const ip = (req.headers.get('x-forwarded-for') ?? '').split(',')[0].trim() || req.headers.get('x-real-ip') || 'unknown';
  // Origin and Referer can be made up by a script, so they only turn away other websites' pages;
  // the limits below are what protect the quota: shared across instances when a store is set up
  const envNow = (globalThis as { process?: { env?: Env } }).process?.env ?? {};
  const verdict = await quotaCheck(ip, envNow);
  if (verdict === 'unavailable') return json({ text: null, error: QUOTA_UNAVAILABLE }, 503);
  if (verdict === 'limited') return json({ text: null, error: 'slow down' }, 429);
  let body: { sentence?: unknown; sheets?: unknown };
  try { body = await req.json(); } catch { return json({ error: 'bad request' }, 400); }
  const sentence = typeof body.sentence === 'string' ? body.sentence.slice(0, ASSIST_LIMITS.sentence) : '';
  if (!sentence.trim()) return json({ text: null });
  const sheets: AssistSheet[] = Array.isArray(body.sheets)
    ? body.sheets.slice(0, ASSIST_LIMITS.sheets).flatMap((s: unknown) => {
      const o = s as { name?: unknown; columns?: unknown };
      return typeof o?.name === 'string' ? [{ name: o.name, columns: Array.isArray(o.columns) ? o.columns.filter((c): c is string => typeof c === 'string').slice(0, ASSIST_LIMITS.columns) : [] }] : [];
    })
    : [];
  const env = (globalThis as { process?: { env?: Record<string, string | undefined> } }).process?.env ?? {};
  const models = env.GEMINI_MODEL ? [env.GEMINI_MODEL, ...MODELS] : MODELS;
  const prompt = buildAssistPrompt(sentence, sheets);
  for (const model of models) {
    try {
      const res = await fetch(`https://generativelanguage.googleapis.com/v1beta/models/${encodeURIComponent(model)}:generateContent`, {
        method: 'POST',
        headers: { 'content-type': 'application/json', 'x-goog-api-key': key },
        body: JSON.stringify({ contents: [{ role: 'user', parts: [{ text: prompt }] }], generationConfig: { temperature: 0, maxOutputTokens: 400 } }),
      });
      if (res.status === 404 || res.status === 429) continue;   // retired or used up today: try the next one
      if (!res.ok) return json({ text: null });                 // bad key, outage: the app falls back
      const data = await res.json() as { candidates?: { content?: { parts?: { text?: string }[] } }[] };
      const text = data.candidates?.[0]?.content?.parts?.map(p => p.text ?? '').join('') ?? '';
      return json({ text: parseAssistReply(text) });
    } catch {
      return json({ text: null });
    }
  }
  return json({ text: null });
}
