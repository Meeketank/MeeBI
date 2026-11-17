// The shared learning file (a Vercel function). Every MeeBI user, on any device, sends what Ask
// learned here; the server adds the new entries to src/learning/ask-corpus.json on one learning
// branch and keeps one pull request open for it, so the corpus grows in GitHub and is reviewed
// before it is merged. GET returns the entries on that branch, so a request one person taught is
// answered from memory for everyone, even before the pull request is merged.
//
// Set up: LEARN_GITHUB_TOKEN (a fine-grained token with Contents and Pull requests read and write
// on the repository). Optional: LEARN_GITHUB_REPO (default Meeketank/MeeBI), LEARN_BRANCH
// (default learning/ask-corpus), LEARN_BASE (default main). Without a token nothing is sent.
//
// Shared learning is OFF unless LEARN_SHARING=on is also set: until then GET serves nothing and POST
// stores nothing. When it is on, only records made of approved template fields are stored or served
// (see shareableEntry): a record that still holds a typed value (an email, a name, an account
// number) is dropped here even if a device sent it.

import { quotaCheck, QUOTA_UNAVAILABLE } from './understand';
import { sameSite, clientIp } from './plan';
import { mergeEntries, shareableEntry, type Corpus, type LearnedEntry } from '../src/engine/brain/learn';

export const config = { runtime: 'edge' };

export const CORPUS_PATH = 'src/learning/ask-corpus.json';
type Env = Record<string, string | undefined>;
const envOf = (): Env => (globalThis as { process?: { env?: Env } }).process?.env ?? {};
const json = (body: unknown, status = 200, cache = 'no-store') => new Response(JSON.stringify(body), { status, headers: { 'content-type': 'application/json', 'cache-control': cache } });

/** Shared learning must be switched on in so many words, on top of the GitHub token. */
export function sharingEnabled(env: Env): boolean { return (env.LEARN_SHARING ?? '').toLowerCase() === 'on'; }

/** The records that may be stored or served, cleaned to their approved fields. */
export function shareable(xs: unknown[]): LearnedEntry[] { return xs.map(shareableEntry).filter((e): e is LearnedEntry => !!e); }

export interface GitHubSetup { token: string; repo: string; branch: string; base: string }
export function setupOf(env: Env): GitHubSetup | null {
  const token = env.LEARN_GITHUB_TOKEN;
  if (!token || !sharingEnabled(env)) return null;
  return { token, repo: env.LEARN_GITHUB_REPO || 'Meeketank/MeeBI', branch: env.LEARN_BRANCH || 'learning/ask-corpus', base: env.LEARN_BASE || 'main' };
}

const b64 = {
  encode(s: string) { const bytes = new TextEncoder().encode(s); let bin = ''; for (let i = 0; i < bytes.length; i += 0x8000) bin += String.fromCharCode(...bytes.subarray(i, i + 0x8000)); return btoa(bin); },
  decode(s: string) { const bin = atob(s.replace(/\s+/g, '')); const bytes = new Uint8Array(bin.length); for (let i = 0; i < bin.length; i++) bytes[i] = bin.charCodeAt(i); return new TextDecoder().decode(bytes); },
};

/** A small GitHub REST client for the calls this needs. */
export function github(g: GitHubSetup, fetcher: typeof fetch = fetch) {
  const call = async (path: string, init: RequestInit = {}) => fetcher(`https://api.github.com/repos/${g.repo}${path}`, {
    ...init,
    headers: { authorization: `Bearer ${g.token}`, accept: 'application/vnd.github+json', 'x-github-api-version': '2022-11-28', 'user-agent': 'meebi-learning', ...(init.body ? { 'content-type': 'application/json' } : {}) },
  });
  return {
    async branchSha(name: string): Promise<string | null> {
      const r = await call(`/git/ref/heads/${encodeURIComponent(name).replace(/%2F/g, '/')}`);
      if (r.status === 404) return null;
      if (!r.ok) throw new Error(`GitHub ${r.status} reading ${name}`);
      return ((await r.json()) as { object: { sha: string } }).object.sha;
    },
    async createBranch(name: string, sha: string) {
      const r = await call('/git/refs', { method: 'POST', body: JSON.stringify({ ref: `refs/heads/${name}`, sha }) });
      if (!r.ok && r.status !== 422) throw new Error(`GitHub ${r.status} making ${name}`);
    },
    async readFile(ref: string): Promise<{ corpus: Corpus; sha?: string }> {
      const r = await call(`/contents/${CORPUS_PATH}?ref=${encodeURIComponent(ref)}`);
      if (r.status === 404) return { corpus: { version: 1, entries: [] } };
      if (!r.ok) throw new Error(`GitHub ${r.status} reading the learning file`);
      const j = await r.json() as { content?: string; sha: string };
      let corpus: Corpus = { version: 1, entries: [] };
      try { const c = JSON.parse(b64.decode(j.content ?? '')) as Corpus; if (Array.isArray(c.entries)) corpus = { version: 1, entries: c.entries }; } catch { /* a damaged file is rewritten */ }
      return { corpus, sha: j.sha };
    },
    async writeFile(branch: string, corpus: Corpus, sha: string | undefined, message: string): Promise<number> {
      const r = await call(`/contents/${CORPUS_PATH}`, { method: 'PUT', body: JSON.stringify({ message, branch, content: b64.encode(`${JSON.stringify(corpus, null, 1)}\n`), ...(sha ? { sha } : {}) }) });
      return r.status;
    },
    async openPull(branch: string, base: string): Promise<string | null> {
      const owner = g.repo.split('/')[0];
      const r = await call(`/pulls?state=open&head=${encodeURIComponent(`${owner}:${branch}`)}&base=${encodeURIComponent(base)}`);
      if (r.ok) { const xs = await r.json() as { html_url: string }[]; if (xs.length) return xs[0].html_url; }
      const made = await call('/pulls', {
        method: 'POST', body: JSON.stringify({
          title: 'Ask learning: new understood requests', head: branch, base,
          body: [
            'MeeBI users taught Ask these requests. Each entry is the request pattern (column names as slots) and the plan MeeBI carried out, with no data values.',
            '',
            `This pull request is kept up to date automatically by \`api/learn.ts\` as people use Ask. Review the new entries in \`${CORPUS_PATH}\` and merge to make them part of every build.`,
          ].join('\n'),
        }),
      });
      if (!made.ok) return null;
      return ((await made.json()) as { html_url: string }).html_url;
    },
  };
}

/** Add entries to the learning branch and make sure its pull request is open. Returns the ids now on the branch. */
export async function contribute(g: GitHubSetup, entries: LearnedEntry[], fetcher: typeof fetch = fetch): Promise<{ accepted: string[]; added: number; pr: string | null }> {
  const gh = github(g, fetcher);
  if (!(await gh.branchSha(g.branch))) {
    const base = await gh.branchSha(g.base);
    if (!base) throw new Error(`no ${g.base} branch`);
    await gh.createBranch(g.branch, base);
  }
  for (let attempt = 0; attempt < 4; attempt++) {
    const { corpus, sha } = await gh.readFile(g.branch);
    const have = new Set(corpus.entries.map(e => e.id));
    const fresh = entries.filter(e => !have.has(e.id));
    if (!fresh.length) return { accepted: entries.map(e => e.id), added: 0, pr: await gh.openPull(g.branch, g.base) };
    const next: Corpus = { version: 1, entries: mergeEntries(corpus.entries, fresh) };
    const status = await gh.writeFile(g.branch, next, sha, `Ask learned ${fresh.length} request${fresh.length === 1 ? '' : 's'}\n\n${fresh.map(e => `- ${e.pattern}`).join('\n').slice(0, 2000)}`);
    if (status === 200 || status === 201) return { accepted: entries.map(e => e.id), added: fresh.length, pr: await gh.openPull(g.branch, g.base) };
    // someone else wrote the file at the same moment: read it again and add ours on top
    if (status !== 409 && status !== 422) throw new Error(`GitHub ${status} writing the learning file`);
  }
  throw new Error('the learning file kept changing; try again later');
}

let cached: { at: number; entries: LearnedEntry[] } | null = null;

export default async function handler(req: Request): Promise<Response> {
  const env = envOf();
  const g = setupOf(env);
  if (req.method === 'GET') {
    if (!g) return json({ version: 1, entries: [] }, 200, 'public, max-age=60');
    if (cached && Date.now() - cached.at < 300_000) return json({ version: 1, entries: cached.entries }, 200, 'public, max-age=60, s-maxage=300');
    try {
      const gh = github(g);
      const ref = (await gh.branchSha(g.branch)) ? g.branch : g.base;
      const { corpus } = await gh.readFile(ref);
      cached = { at: Date.now(), entries: shareable(corpus.entries) };
      return json({ version: 1, entries: cached.entries }, 200, 'public, max-age=60, s-maxage=300');
    } catch { return json({ version: 1, entries: [] }, 200, 'no-store'); }
  }
  if (req.method !== 'POST') return json({ error: 'GET or POST only' }, 405);
  if (!sameSite(req)) return json({ error: 'forbidden' }, 403);
  const ip = clientIp(req);
  const verdict = await quotaCheck(`learn:${ip}`, env);
  if (verdict === 'unavailable') return json({ accepted: [], error: QUOTA_UNAVAILABLE }, 503);
  if (verdict === 'limited') return json({ accepted: [], error: 'slow down' }, 429);
  let body: { entries?: unknown };
  try { body = await req.json(); } catch { return json({ error: 'bad request' }, 400); }
  if (!g) return json({ accepted: [], error: 'shared learning is off on this server' });
  const entries = shareable((Array.isArray(body.entries) ? body.entries : []).slice(0, 20));
  if (!entries.length) return json({ accepted: [] });
  try {
    const out = await contribute(g, entries);
    cached = null;
    return json(out);
  } catch (e) {
    return json({ accepted: [], error: (e as Error).message }, 502);
  }
}
