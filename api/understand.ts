// Server side of the English helper (a Vercel function). The Gemini key lives only here, read from
// the GEMINI_API_KEY environment variable; the browser never sees it. Only the sentence and the
// sheet/column names come in, and only rewritten command lines go out.

import { buildAssistPrompt, parseAssistReply, ASSIST_LIMITS, type AssistSheet } from '../src/macros/assist';

export const config = { runtime: 'edge' };

// free-tier text models, tried in order; each has its own daily quota, so a model that's used up
// (or retired) moves on to the next
const MODELS = ['gemini-flash-lite-latest', 'gemini-2.5-flash-lite', 'gemini-flash-latest'];

const json = (body: unknown, status = 200) => new Response(JSON.stringify(body), { status, headers: { 'content-type': 'application/json', 'cache-control': 'no-store' } });

export default async function handler(req: Request): Promise<Response> {
  if (req.method !== 'POST') return json({ error: 'POST only' }, 405);
  const key = (globalThis as { process?: { env?: Record<string, string | undefined> } }).process?.env?.GEMINI_API_KEY;
  if (!key) return json({ text: null });
  // only answer the app's own pages
  const origin = req.headers.get('origin');
  if (origin && new URL(origin).host !== new URL(req.url).host) return json({ error: 'forbidden' }, 403);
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
