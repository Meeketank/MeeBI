// Ask's planner on the server (a Vercel function). Gemini reads the request and an outline of the
// data (headings and types only) and writes a JSON plan; MeeBI's
// engine in the browser carries the plan out and works out every number itself. The key lives only
// here, in the GEMINI_API_KEY environment variable; the browser never sees it.

import { quotaCheck, QUOTA_UNAVAILABLE } from './understand';
import { buildPlanPrompt, parsePlanReply, trimExtra } from '../src/engine/brain/prompt';
import { normalizePlan, trimSchema, SCHEMA_LIMITS, type BrainSchema } from '../src/engine/brain/plan';

export const config = { runtime: 'edge' };

// newest first; each model has its own daily quota, so one that is used up (or retired) moves on
export const PLAN_MODELS = ['gemini-flash-latest', 'gemini-flash-lite-latest', 'gemini-2.5-flash', 'gemini-2.5-flash-lite'];

/** How long one model may take, and all of them together, so the app's own 20-second wait is never the one that runs out. */
export const GEMINI_TIMEOUT_MS = 9_000, PLAN_DEADLINE_MS = 16_000;

/**
 * Why there is no plan, for the app to put in plain words: 'quota' (the usage limit), 'paused'
 * (the limit can't be checked and the fallback is off), 'gemini' (Gemini down, busy, out of its
 * own quota or slow), 'setup' (no key, or the key is refused).
 */
export type PlanUnavailable = 'quota' | 'paused' | 'gemini' | 'setup';

type Env = Record<string, string | undefined>;
const json = (body: unknown, status = 200) => new Response(JSON.stringify(body), { status, headers: { 'content-type': 'application/json', 'cache-control': 'no-store' } });
const envOf = (): Env => (globalThis as { process?: { env?: Env } }).process?.env ?? {};

/** Only the app's own pages may ask (a browser sends Origin with every POST). */
export function sameSite(req: Request): boolean {
  const origin = req.headers.get('origin') ?? req.headers.get('referer');
  let ok = false;
  try { ok = !!origin && new URL(origin).host === new URL(req.url).host; } catch { ok = false; }
  const site = req.headers.get('sec-fetch-site');
  return ok && (!site || site === 'same-origin');
}

export const clientIp = (req: Request) => (req.headers.get('x-forwarded-for') ?? '').split(',')[0].trim() || req.headers.get('x-real-ip') || 'unknown';

export default async function handler(req: Request): Promise<Response> {
  if (req.method !== 'POST') return json({ error: 'POST only' }, 405);
  const env = envOf();
  const key = env.GEMINI_API_KEY;
  if (!key) return json({ plan: null, reason: 'setup', error: 'Gemini is not set up on this server (GEMINI_API_KEY is missing).' });
  if (!sameSite(req)) return json({ error: 'forbidden' }, 403);
  const ip = clientIp(req);
  const verdict = await quotaCheck(ip, env);
  if (verdict === 'unavailable') return json({ plan: null, reason: 'paused', error: QUOTA_UNAVAILABLE }, 503);
  if (verdict === 'limited') return json({ plan: null, reason: 'quota', error: 'Too many requests for now. Try again in a minute.' }, 429);
  let body: { request?: unknown; schema?: unknown; examples?: unknown; feedback?: unknown };
  try { body = await req.json(); } catch { return json({ error: 'bad request' }, 400); }
  const request = typeof body.request === 'string' ? body.request.slice(0, SCHEMA_LIMITS.request) : '';
  if (!request.trim()) return json({ plan: null });
  const schema = trimSchema((body.schema && typeof body.schema === 'object' ? body.schema : { tables: [] }) as BrainSchema);
  // learned examples (headings and request words only) and MeeBI's reasons for turning down the last plan
  const prompt = buildPlanPrompt(request, schema, trimExtra({ examples: body.examples, feedback: body.feedback }));
  const models = env.GEMINI_MODEL ? [env.GEMINI_MODEL, ...PLAN_MODELS.filter(m => m !== env.GEMINI_MODEL)] : PLAN_MODELS;
  const until = Date.now() + PLAN_DEADLINE_MS;
  for (const model of models) {
    const left = until - Date.now();
    if (left < 1000) break;   // out of time: the app answers on its own instead of waiting longer
    try {
      const res = await fetch(`https://generativelanguage.googleapis.com/v1beta/models/${encodeURIComponent(model)}:generateContent`, {
        method: 'POST',
        headers: { 'content-type': 'application/json', 'x-goog-api-key': key },
        body: JSON.stringify({
          contents: [{ role: 'user', parts: [{ text: prompt }] }],
          generationConfig: { temperature: 0, maxOutputTokens: 2048, responseMimeType: 'application/json' },
        }),
        signal: AbortSignal.timeout(Math.min(GEMINI_TIMEOUT_MS, left)),
      });
      if (res.status === 404 || res.status === 429 || res.status >= 500) continue;   // retired, used up or busy: the next model
      if (!res.ok) return json({ plan: null, reason: 'setup', error: 'Gemini turned the request down (check the API key).' });
      const data = await res.json() as { candidates?: { content?: { parts?: { text?: string }[] } }[] };
      const text = data.candidates?.[0]?.content?.parts?.map(p => p.text ?? '').join('') ?? '';
      const raw = parsePlanReply(text);
      const { plan, problems } = normalizePlan(raw, schema);
      if (!plan) continue;   // unreadable: another model may do better
      return json({ plan, problems, model });
    } catch {
      continue;
    }
  }
  return json({ plan: null, reason: 'gemini', error: 'Gemini could not be reached just now.' });
}
