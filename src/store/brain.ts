// Ask's brain, in the app: work out what a request means (from what MeeBI learned before, else by
// asking Gemini through the app's own server with only an outline of the data), then carry the
// plan out with MeeBI's own engine and check every visual it made against the data.

import { useStore } from './store';
import { applyBuild, applyRename, summariseItems, checkVisualData, type ExecItem } from './askBuild';
import { runQuery } from '../engine/query';
import { converse, type Reply } from '../engine/assistant';
import type { Build, BuildVisual } from '../engine/assistant/measureAsk';
import type { FieldRef, Value, VisualFilter } from '../engine/types';
import { isError } from '../engine/types';
import { dateToSerial } from '../engine/values';
import { normalizePlan, describeStep, trimSchema, columnFinder, type BrainPlan, type BrainSchema, type PlanChart, type SchemaColumn } from '../engine/brain/plan';
import { lookup, mergeEntries, similarEntries, toEntry, validEntry, shareableEntry, sharedLearningOn, type Corpus, type LearnedEntry } from '../engine/brain/learn';
import { fillAnswer, type FigureResult } from '../engine/brain/fill';
import type { PlanFigure } from '../engine/brain/plan';
import { offlineReady, offlinePlan } from './offlineAi';
import { buildPlanPrompt, parsePlanReply, trimExtra, type PromptExtra } from '../engine/brain/prompt';
import { verifyPlan, checkScore, feedbackFor, type PlanCheck } from '../engine/brain/verify';
import seed from '../learning/ask-corpus.json';
import { assistAllowed } from '../macros/assist';
import { toRephrase, recallRephrase, mergeRephrase, type Rephrase } from '../engine/brain/rephrase';

const st = () => useStore.getState();

// ── the outline of the open data ─────────────────────────────────────────────

const typeOf = (t: string): SchemaColumn['type'] => (t === 'number' ? 'number' : t === 'date' ? 'date' : t === 'bool' || t === 'boolean' ? 'bool' : 'text');
const bigType = (t: string): SchemaColumn['type'] => (/INT|DOUBLE|DECIMAL|FLOAT|REAL|NUMERIC|HUGEINT/i.test(t) ? 'number' : /DATE|TIME/i.test(t) ? 'date' : /BOOL/i.test(t) ? 'bool' : 'text');

/** The headings of the open data and each column's type. No values, no counts: nothing from the rows. */
export function schemaFromWorkbook(): BrainSchema {
  const s = st();
  const tables = s.wb.tables.filter(t => !t.dateTable).map(t => {
    if (t.big) return { name: t.name, columns: t.big.columns.map(c => ({ name: c.name, type: bigType(c.type) })) };
    const ds = s.model.dataset(t.id);
    return { name: t.name, columns: ds ? ds.headers.map((h, i) => ({ name: h, type: typeOf(ds.types[i]) })) : [] };
  });
  return trimSchema({ tables });
}

// ── what has been learned ────────────────────────────────────────────────────

const LOCAL = 'meebi.brain.learned';
const QUEUE = 'meebi.brain.queue';

const readJson = <T>(k: string, d: T): T => { try { const v = JSON.parse(localStorage.getItem(k) ?? 'null'); return v ?? d; } catch { return d; } };
const writeJson = (k: string, v: unknown) => { try { localStorage.setItem(k, JSON.stringify(v)); } catch { /* private window: this visit only */ } };

let remote: LearnedEntry[] = [];
let remoteAsked = false;
/** Entries everyone has taught (the open learning pull request), fetched once a visit. */
async function fetchShared(): Promise<void> {
  // nothing is asked of MeeBI's server while online Ask is off (Trust & security), or while shared
  // learning is off for this build (it is, until the release turns it on)
  if (remoteAsked || !online() || !assistAllowed() || !sharingOn()) return;
  remoteAsked = true;
  try {
    const res = await fetch('/api/learn', { signal: AbortSignal.timeout(4000) });
    if (!res.ok || !(res.headers.get('content-type') ?? '').includes('json')) return;
    const j = await res.json() as Partial<Corpus>;
    remote = (j.entries ?? []).map(shareableEntry).filter((e): e is LearnedEntry => !!e);
  } catch { /* offline or no server: the bundled file still answers */ }
}

export function learnedEntries(): LearnedEntry[] {
  const local = readJson<LearnedEntry[]>(LOCAL, []).filter(validEntry);
  return mergeEntries(mergeEntries((seed as Corpus).entries.filter(validEntry), remote), local);
}

/** Remember a plan on this device, and send it to be shared when that is allowed. */
export function remember(request: string, plan: BrainPlan, schema: BrainSchema, source: LearnedEntry['source'] = 'gemini'): LearnedEntry | null {
  let e: LearnedEntry;
  try { e = toEntry(request, plan, schema, source); } catch { return null; }
  if (!validEntry(e)) return null;
  writeJson(LOCAL, mergeEntries(readJson<LearnedEntry[]>(LOCAL, []), [e], 500));
  // only a record made of approved template fields (slots for every value typed) may be shared,
  // and only when shared learning is on for this build
  const shared = sharingOn() ? shareableEntry(e) : null;
  if (shared) {
    writeJson(QUEUE, mergeEntries(readJson<LearnedEntry[]>(QUEUE, []), [shared], 200));
    void flushQueue();
  }
  return e;
}

/** Shared learning: off unless this build was made with VITE_SHARED_LEARNING=on. */
export function sharingOn(): boolean {
  try { return sharedLearningOn(import.meta.env as Record<string, unknown>); } catch { return false; }
}

// ── reworded questions ──────────────────────────────────────────────────────

const REPHRASE = 'meebi.brain.rephrase';

/** Keep a question with the rewording Ask answered, so the same kind of question needs no helper next time. */
export function rememberRephrase(asked: string, reworded: string, schema: BrainSchema = schemaFromWorkbook()): void {
  const e = toRephrase(asked, reworded, schema);
  if (e) writeJson(REPHRASE, mergeRephrase(readJson<Rephrase[]>(REPHRASE, []), e));
}

/** The remembered rewording of a question on the open data, or null. */
export function recallRephrased(asked: string, schema: BrainSchema = schemaFromWorkbook()): string | null {
  const mem = readJson<Rephrase[]>(REPHRASE, []);
  if (!Array.isArray(mem) || !mem.length) return null;
  try { return recallRephrase(asked, schema, mem); } catch { return null; }
}

/** Forget a rewording that led to a wrong answer. */
export function forgetRephrase(asked: string, schema: BrainSchema = schemaFromWorkbook()): void {
  const e = toRephrase(asked, `${asked} x`, schema);
  if (!e) return;
  writeJson(REPHRASE, readJson<Rephrase[]>(REPHRASE, []).filter(m => !(m.pattern === e.pattern && m.slots.join() === e.slots.join())));
}

/** Forget a learned plan that turned out wrong (it is not used again on this device). */
export function forget(id: string) {
  writeJson(LOCAL, readJson<LearnedEntry[]>(LOCAL, []).filter(e => e.id !== id));
  writeJson(QUEUE, readJson<LearnedEntry[]>(QUEUE, []).filter(e => e.id !== id));
  writeJson(`${LOCAL}.bad`, [...new Set([...readJson<string[]>(`${LOCAL}.bad`, []), id])].slice(-500));
}

let flushing = false;
/** Send what was learned here to the shared learning pull request, in the background. Kept and tried again later on failure. */
export async function flushQueue(): Promise<number> {
  if (flushing || !online() || !assistAllowed() || !sharingOn()) return 0;
  // checked again as it leaves: a record queued by an older version is sent only if it is clean now
  const q = readJson<LearnedEntry[]>(QUEUE, []).map(shareableEntry).filter((e): e is LearnedEntry => !!e);
  writeJson(QUEUE, q);
  if (!q.length) return 0;
  flushing = true;
  try {
    const res = await fetch('/api/learn', { method: 'POST', headers: { 'content-type': 'application/json' }, body: JSON.stringify({ entries: q.slice(0, 20) }), signal: AbortSignal.timeout(15_000) });
    if (!res.ok) return 0;
    const j = await res.json() as { accepted?: string[] };
    const sent = new Set(j.accepted ?? []);
    // what the server took (or already had) leaves the queue
    writeJson(QUEUE, readJson<LearnedEntry[]>(QUEUE, []).filter(e => !sent.has(e.id)));
    return sent.size;
  } catch { return 0; } finally { flushing = false; }
}

const online = () => typeof fetch === 'function' && typeof location !== 'undefined' && /^https?:$/.test(location.protocol)
  && !(typeof window !== 'undefined' && '__TAURI_INTERNALS__' in window) && !(typeof navigator !== 'undefined' && navigator.onLine === false);

// ── understanding a request ──────────────────────────────────────────────────

export type BrainStage = 'memory' | 'local' | 'gemini' | 'verifying' | 'retry' | 'building' | 'checking';
export interface Understood {
  plan: BrainPlan;
  source: 'learned' | 'gemini' | 'offline';
  entry?: LearnedEntry;
  /** what had to be dropped to fit the data */
  problems: string[];
  /** MeeBI's check of the plan against the request (empty when it passed) */
  check: PlanCheck;
}

/** Said when online Ask is off and the built-in reader could not answer. Nothing was sent. */
export const ONLINE_ASK_OFF = "I couldn't work this out on this device, and online Ask is off, so nothing was sent anywhere. Try naming the column and what to do with it (for example \"total Revenue by Region\"), or turn on online Ask in Trust & security (only your question and column headings are sent, never cell values).";

/** Why the online helper couldn't help, as a clause ("Gemini isn't answering just now"), and the whole message for when nothing else answered. */
export type PlannerAway = { error: string; reason: string };

/** Said when the built-in reader had no answer and the helper couldn't be used either. */
export const awayText = (reason: string) => `I couldn't work this one out on my own, and ${reason}. Totals, counts, averages, rankings and charts by a column still work on this device: try naming the column and what to do with it, for example "total Revenue by Region".`;
const away = (reason: string): PlannerAway => ({ error: awayText(reason), reason });

/** The server's reasons (api/plan's PlanUnavailable), in plain words. */
const SERVER_REASON: Record<string, string> = {
  quota: 'the online helper has had too many requests for now (try again in a minute)',
  paused: 'the online helper is paused for now',
  gemini: "Gemini isn't answering just now",
  setup: "the online helper isn't set up on this server",
};

/**
 * After the helper fails, Ask stops asking it for a while, so the next questions are answered on
 * the device at once instead of each waiting for the same failure. Kept in memory: a reload asks again.
 */
export const PLANNER_REST_MS = { busy: 60_000, down: 120_000, setup: 600_000 };
let restUntil = 0, restReason = '';
/** For tests: ask the helper again on the next question. */
export function resetPlannerRest() { restUntil = 0; restReason = ''; }
const rest = (ms: number, reason: string, now = Date.now()) => { restUntil = now + ms; restReason = reason; };

/**
 * Ask Gemini (through /api/plan, which holds the key) for a plan. Never called while online Ask is
 * off. A timeout, a used-up quota, a paused or broken server, or Gemini down comes back as an error
 * in words (with the reason as a clause, for an answer the device made on its own), so the answer
 * says what happened instead of looking like a wrong answer, and Ask keeps answering on the device.
 */
export async function askPlanner(request: string, schema: BrainSchema, timeoutMs = 20_000, extra: PromptExtra = {}): Promise<{ plan: unknown } | { error: string; reason?: string } | null> {
  if (!assistAllowed()) return { error: ONLINE_ASK_OFF, reason: 'online Ask is off, so nothing was sent anywhere' };
  if (!online()) return away("you're offline, so the online helper can't be reached");
  if (Date.now() < restUntil) return away(restReason);
  try {
    const res = await fetch('/api/plan', { method: 'POST', headers: { 'content-type': 'application/json' }, body: JSON.stringify({ request: request.slice(0, 2000), schema: trimSchema(schema), ...trimExtra(extra) }), signal: AbortSignal.timeout(timeoutMs) });
    if (!(res.headers.get('content-type') ?? '').includes('json')) {
      if (res.status === 429) { rest(PLANNER_REST_MS.busy, SERVER_REASON.quota); return away(SERVER_REASON.quota); }
      rest(res.status >= 500 ? PLANNER_REST_MS.down : PLANNER_REST_MS.setup, "the online helper isn't available on this server");
      return away(restReason);
    }
    const j = await res.json() as { plan?: unknown; error?: string; reason?: string };
    if (j.plan) return { plan: j.plan };
    const code = j.reason ?? (res.status === 429 ? 'quota' : res.status === 503 ? 'paused' : j.error ? 'gemini' : '');
    if (!code) return null;
    const reason = SERVER_REASON[code] ?? "the online helper couldn't help just now";
    rest(code === 'quota' ? PLANNER_REST_MS.busy : code === 'setup' ? PLANNER_REST_MS.setup : PLANNER_REST_MS.down, reason);
    return away(reason);
  } catch (e) {
    const name = (e as Error)?.name;
    if (name === 'TimeoutError' || name === 'AbortError') {
      const reason = `the online helper didn't answer within ${Math.round(timeoutMs / 1000)} seconds, so I stopped waiting`;
      rest(PLANNER_REST_MS.busy, "the online helper was slow a moment ago, so I didn't wait for it");
      return away(reason);
    }
    rest(PLANNER_REST_MS.busy, "the online helper couldn't be reached");
    return away(restReason);
  }
}

/**
 * The answer when the helper couldn't be used. An answer MeeBI made on its own stays, with one line
 * saying it came from the device; with no answer, the reason and questions that work here.
 */
export function withPlannerAway(reply: Reply | null, got: { error: string; reason?: string }, suggestions: string[] = []): Reply {
  if (!reply) return { text: got.error, points: [], followUps: suggestions.slice(0, 4), confidence: 0 };
  const line = got.reason ? `Answered with MeeBI's own understanding on your device, because ${got.reason}.` : got.error;
  return { ...reply, caveats: [...(reply.caveats ?? []), line] };
}

/** Tries a planner gets for one request: the first, and one more with MeeBI's reasons when the check fails. */
export const PLAN_TRIES = 2;

type Planner = (extra: PromptExtra) => Promise<unknown | { error: string } | null>;

/**
 * Ask a planner, check its plan against the request, and when the check fails ask again with the
 * reasons. The best plan is returned with its check; the caller decides what a failed check means.
 */
async function planChecked(request: string, schema: BrainSchema, ask: Planner, examples: [string, string][], onStage: (s: BrainStage) => void, source: Understood['source']): Promise<Understood | { error: string; reason?: string } | null> {
  let best: Understood | null = null;
  let feedback: string[] = [];
  for (let i = 0; i < PLAN_TRIES; i++) {
    if (i) onStage('retry');
    const raw = await ask({ examples, ...(feedback.length ? { feedback } : {}) });
    if (raw && typeof raw === 'object' && 'error' in raw && typeof (raw as { error: unknown }).error === 'string') { if (!best) return raw as { error: string }; break; }
    const { plan, problems } = normalizePlan(raw, schema);
    if (!plan) { feedback = ['the reply was not a plan MeeBI could read: answer with one JSON object in the shape shown, using only columns from the outline']; continue; }
    onStage('verifying');
    const check = verifyPlan(request, plan, schema);
    const got: Understood = { plan, source, problems, check };
    const worse = (a: Understood) => checkScore(a.check) * 2 + a.problems.length;
    if (!best || worse(got) < worse(best)) best = got;
    if (!check.block.length && !check.warn.length && !problems.length) break;
    feedback = [...feedbackFor(check), ...problems.map(p => `MeeBI had to drop part of it: ${p}`)].slice(0, 8);
  }
  // only a plan that fits the data and passed every check is learned
  if (best && best.plan.steps.length && !best.problems.length && !best.check.block.length && !best.check.warn.length) {
    best.entry = remember(request, best.plan, schema, 'gemini') ?? undefined;
  }
  return best;
}

/** What the request means: from memory first, then the planner (on this computer, or Gemini through the server, headings only), checked by MeeBI. */
export async function understand(request: string, onStage: (s: BrainStage) => void = () => undefined, opts: { useGemini?: boolean } = {}): Promise<Understood | { error: string; reason?: string } | null> {
  const schema = schemaFromWorkbook();
  if (!schema.tables.some(t => t.columns.length)) return null;
  onStage('memory');
  await fetchShared();
  const bad = new Set(readJson<string[]>(`${LOCAL}.bad`, []));
  const known = learnedEntries().filter(e => !bad.has(e.id));
  const hit = lookup(known, request, schema);
  if (hit) {
    // a remembered plan is checked too: one that fails the check is not reused for this request
    const check = verifyPlan(request, hit.plan, schema);
    if (!check.block.length) return { plan: hit.plan, source: 'learned', entry: hit.entry, problems: [], check };
  }
  if (opts.useGemini === false) return null;
  const examples = similarEntries(known, request, schema, 3);
  // the desktop app reads it on this computer with its built-in model, from the same prompt
  if (await offlineReady()) {
    onStage('local');
    return planChecked(request, schema, async extra => {
      const text = await offlinePlan(buildPlanPrompt(request, schema, extra));
      return text ? parsePlanReply(text) : null;
    }, examples, onStage, 'offline');
  }
  onStage('gemini');
  return planChecked(request, schema, async extra => {
    const got = await askPlanner(request, schema, 20_000, extra);
    return got ? ('error' in got ? got : got.plan) : null;
  }, examples, onStage, 'gemini');
}

/** Does the plan change the data (not only add visuals or answer)? Such a plan runs only once it passed the check. */
export const changesData = (p: BrainPlan) => p.steps.some(s => s.kind === 'sheet' || s.kind === 'renameTable' || s.kind === 'renameColumn' || s.kind === 'measure');

// ── carrying a plan out ──────────────────────────────────────────────────────

/** Everyday words for values that are spelled another way in data. */
const SAME_VALUE: string[][] = [
  ['female', 'women', 'woman', 'f', 'ladies', 'girls'], ['male', 'men', 'man', 'm', 'gents', 'boys'],
  ['yes', 'y', 'true', 'registered', '1'], ['no', 'n', 'false', 'unregistered', 'not registered', '0'],
];
const vkey = (x: string) => x.toLowerCase().replace(/[^a-z0-9]+/g, ' ').trim();

/** The value in a column that a word most likely means, matched on this device (the word itself if none fits). */
export function closestValue(col: Value[], wanted: string): string {
  const seen = new Map<string, string>();
  for (const x of col) { if (x === null || x === '' || isError(x)) continue; const k = vkey(String(x)); if (!seen.has(k)) seen.set(k, String(x)); if (seen.size > 5000) break; }
  const w = vkey(wanted);
  if (seen.has(w)) return seen.get(w)!;
  const sing = (k: string) => k.replace(/ies$/, 'y').replace(/(?<=[^s])s$/, '');
  for (const [k, v] of seen) if (sing(k) === sing(w)) return v;
  const group = SAME_VALUE.find(g => g.includes(w));
  if (group) for (const k of group) if (seen.has(k)) return seen.get(k)!;
  const starts = [...seen].filter(([k]) => k.startsWith(w) || w.startsWith(k));
  if (starts.length === 1) return starts[0][1];
  const inside = [...seen].filter(([k]) => k.includes(w) || w.includes(k));
  if (inside.length === 1) return inside[0][1];
  return wanted;
}

/** A plan chart as a report visual of the open data. */
export function toVisual(c: PlanChart, schema: BrainSchema): BuildVisual | null {
  const s = st();
  const find = columnFinder(schema);
  const ref = (name: string): FieldRef | null => {
    const f = find(name, c.table);
    const t = f && s.wb.tables.find(x => x.name === f.table);
    return t ? { table: t.id, column: f!.col.name } : null;
  };
  const typeOfCol = (name: string) => find(name, c.table)?.col.type;
  const category = c.x.map(x => { const r = ref(x); return r && typeOfCol(x) === 'date' ? { ...r, dateLevel: c.dateLevel ?? 'year' } : r; }).filter((r): r is FieldRef => !!r);
  if (category.length !== c.x.length) return null;
  const series = c.series ? ref(c.series) ?? undefined : undefined;
  const anyCol = category[0] ?? (c.values.find(v => v.column) ? ref(c.values.find(v => v.column)!.column!) : null) ?? ref(schema.tables[0]?.columns[0]?.name ?? '');
  const values: FieldRef[] = [];
  for (const v of c.values) {
    if (!v.column) { if (anyCol) values.push({ table: anyCol.table, column: anyCol.column, agg: 'count', label: v.label ?? 'Count' }); continue; }
    const r = ref(v.column);
    if (r) values.push({ ...r, agg: v.agg, ...(v.label ? { label: v.label } : {}) });
  }
  if (!values.length) return null;
  const filters: VisualFilter[] = [];
  for (const f of c.filters ?? []) {
    const r = ref(f.column);
    if (!r) continue;
    const date = typeOfCol(f.column) === 'date';
    const val = (x: string | number | undefined) => {
      if (x === undefined) return '';
      const m = date && typeof x === 'string' ? /^(\d{4})-(\d{1,2})(?:-(\d{1,2}))?/.exec(x) : null;
      return m ? String(dateToSerial(+m[1], +m[2], +(m[3] ?? 1))) : String(x);
    };
    const ds = s.model.dataset(r.table!);
    const textCol = typeOfCol(f.column) === 'text' || typeOfCol(f.column) === 'bool';
    // the planner never sees the values, so a word it wrote ("women") is matched here, on this
    // device, to the value the data really holds ("Female")
    const spell = (x: string) => (textCol && ds ? closestValue(ds.cols[ds.headers.indexOf(r.column!)] ?? [], x) : x);
    if (f.op === 'in') filters.push({ field: r, values: (f.values ?? []).map(spell) });
    else if ((f.op === 'eq' || f.op === 'neq') && typeof f.value === 'string') filters.push({ field: r, op: f.op, value: spell(f.value) });
    else filters.push({ field: r, op: f.op, value: val(f.value) });
  }
  const heat = c.type === 'heatmap' || c.type === 'matrix';
  const two = heat && values.length > 1;
  return {
    type: two ? 'matrix' : c.type,
    title: c.title ?? `${values.map(v => v.label ?? `${v.agg === 'count' ? 'Count of' : v.agg === 'avg' ? 'Average' : 'Total'} ${v.agg === 'count' ? '' : v.column}`.trim()).join(' and ')}${category.length ? ` by ${category.map(x => x.column).join(' and ')}` : ''}${series ? ` and ${series.column}` : ''}`,
    category, values: c.type === 'heatmap' && !two ? values.slice(0, 1) : values, filters,
    ...(series ? { series } : {}),
    ...(c.sort ? { sort: { by: 'value' as const, dir: c.sort } } : {}),
    ...(c.top ? { topN: c.top } : {}),
    format: { showLegend: true, showLabels: false, ...(heat ? { colorScale: true, stepped: true } : {}) },
  } as BuildVisual;
}

const num = (v: Value) => (typeof v === 'number' ? v : 0);

/** Check a visual a second way: its parts must add up to the total worked out without the split. */
export function crossCheck(v: BuildVisual): { passed?: string; failed?: string; skipped?: string } {
  const name = v.title ?? v.type;
  const val = v.values[0];
  if (!val || !v.category.length) return { skipped: `${name}: a single number, checked by its query` };
  if (st().wb.tables.find(t => t.id === val.table)?.big) return { skipped: `${name}: a big table, worked out by DuckDB` };
  if (val.agg !== 'sum' && val.agg !== 'count') return { skipped: `${name}: an ${val.agg === 'avg' ? 'average' : val.agg} does not add up across groups` };
  const m = st().model;
  const res = runQuery(m, { category: v.category, series: v.series, values: [val], filters: v.filters, maxGroups: 100_000 });
  if (res.error) return { failed: `${name}: ${res.error}` };
  if (res.truncated) return { skipped: `${name}: too many groups to add up` };
  const parts = res.rows.reduce((a, r) => a + num(r.values[0]), 0);
  const whole = runQuery(m, { category: [], values: [val], filters: v.filters, maxGroups: 1 });
  const total = num(whole.totals[0] ?? whole.rows[0]?.values[0] ?? null);
  const ok = Math.abs(parts - total) <= Math.max(1e-6, Math.abs(total) * 1e-9);
  const say = (x: number) => x.toLocaleString('en-US', { maximumFractionDigits: 2 });
  // a split by a column with blanks leaves rows out of the parts, which is a real difference
  return ok ? { passed: `${name}: the ${res.rows.length} groups add up to the total of ${say(total)}` } : { failed: `${name}: the groups add up to ${say(parts)}, but the total is ${say(total)} (rows with a blank in a split column are left out of the groups)` };
}

/** Work a figure out from the data on this device (never sent anywhere). */
export function workOut(f: PlanFigure, schema: BrainSchema): FigureResult | { id: string; error: string } {
  const v = toVisual({ type: f.by?.length ? 'table' : 'card', x: f.by ?? [], values: [f.value], ...(f.filters ? { filters: f.filters } : {}), ...(f.dateLevel ? { dateLevel: f.dateLevel } : {}) }, schema);
  if (!v) return { id: f.id, error: 'a column it needs is not in the data' };
  const m = st().model;
  const whole = runQuery(m, { category: [], values: v.values, filters: v.filters, maxGroups: 1 });
  if (whole.error) return { id: f.id, error: whole.error };
  const t = whole.totals[0] ?? whole.rows[0]?.values[0] ?? null;
  const total = typeof t === 'number' ? t : null;
  if (!v.category.length) return { id: f.id, total, groups: [] };
  const res = runQuery(m, { category: v.category, values: v.values, filters: v.filters, maxGroups: 10_000 });
  if (res.error) return { id: f.id, error: res.error };
  const groups = res.rows
    .map(r => ({ label: r.keys.map(k => k.label).join(' / '), value: r.values[0] }))
    .filter((g): g is { label: string; value: number } => typeof g.value === 'number' && Number.isFinite(g.value));
  groups.sort((a, b) => (f.sort === 'asc' ? a.value - b.value : b.value - a.value));
  return { id: f.id, total, groups };
}

/** The sheet a command should run on: the named table's, else the first table's when the active sheet has none. */
function sheetFor(table?: string): string | null {
  const s = st();
  const t = (table ? s.wb.tables.find(x => x.name.toLowerCase() === table.toLowerCase()) : undefined)
    ?? (s.wb.tables.some(x => x.sheetId === s.activeSheetId) ? undefined : s.wb.tables.find(x => !x.dateTable));
  return t ? s.wb.sheets.find(x => x.id === t.sheetId)?.name ?? null : null;
}

/** Do one edit to the sheet with MeeBI's own English commands (the same reader as Macros). */
export async function runSheetCommand(command: string, table?: string): Promise<ExecItem> {
  const s = st();
  const model = s.model;
  const sheet = sheetFor(table);
  const text = sheet ? `go to sheet "${sheet}" then ${command}` : command;
  const tablesOn = (name: string | null) => {
    const sh = name ? s.wb.sheets.find(x => x.name.toLowerCase() === name.toLowerCase()) : undefined;
    const on = sh ? s.wb.tables.filter(t => t.sheetId === sh.id) : [];
    return on.length ? on : s.wb.tables;
  };
  const headersOf = (name: string | null) => [...new Set(tablesOn(name).flatMap(t => model.dataset(t.id)?.headers ?? []))];
  const valuesOf = (name: string | null) => {
    const res: Record<string, { numeric: boolean; values: string[] }> = {};
    for (const t of tablesOn(name)) {
      const ds = model.dataset(t.id);
      ds?.headers.forEach((h, c) => {
        if (res[h]) return;
        const seen = new Set<string>();
        for (const v of ds.cols[c] ?? []) { if (v === null || v === '') continue; seen.add(String(v).trim()); if (seen.size >= 400) break; }
        res[h] = { numeric: ds.types[c] === 'number', values: [...seen] };
      });
    }
    return res;
  };
  const { translateEnglish } = await import('../macros/english');
  const prog = translateEnglish(text, s.wb.sheets.map(x => x.name), headersOf, valuesOf);
  if (!prog.steps.length) return { kind: 'edit', name: command, status: 'failed', detail: `not done: ${prog.problems[0] ?? 'MeeBI could not read this edit'}` };
  const { runMacro } = await import('../macros/runtime');
  const before = st().wb;
  const r = await runMacro({ name: 'Ask', code: prog.code }, { typed: true });
  if (!r.ok) return { kind: 'edit', name: command, status: 'failed', detail: `not done: ${r.error ?? 'the edit failed'}` };
  const changed = st().wb !== before;
  const said = prog.steps.map(x => x.say).join('; ');
  return {
    kind: 'edit', name: command,
    status: prog.problems.length ? 'updated' : 'verified',
    detail: `${changed ? 'done' : 'ran, nothing needed changing'}: ${said}${r.output.length ? ` (${r.output.join(' ').slice(0, 200)})` : ''}${prog.problems.length ? `; not done: ${prog.problems.join('; ')}` : ''}`,
  };
}

export interface PlanRun { reply: Reply; made: string; items: ExecItem[] }
export type RunProgress = { done: number; total: number; label: string };

/** Carry out every step of a plan in order, checking each one. */
export async function runPlan(plan: BrainPlan, request: string, onProgress: (p: RunProgress) => void = () => undefined, check: PlanCheck = { block: [], warn: [] }): Promise<PlanRun> {
  const schema0 = schemaFromWorkbook();
  const items: ExecItem[] = [];
  const passed: string[] = [], failed: string[] = [], notChecked: string[] = [];
  const answers: string[] = [];
  const points: string[] = [];
  let shown: Reply['visual'];
  let lastAnswer: Reply | null = null;
  const tick = () => new Promise<void>(r => setTimeout(r, 0));
  const total = plan.steps.length;
  for (const [i, step] of plan.steps.entries()) {
    onProgress({ done: i, total, label: describeStep(step).replace(/\.$/, '') });
    await tick();
    // names may have changed in an earlier step (a rename), so the outline is read again
    const schema = i ? schemaFromWorkbook() : schema0;
    try {
      if (step.kind === 'chart' || step.kind === 'dashboard') {
        const charts = step.kind === 'chart' ? [step.chart] : step.charts;
        const visuals = charts.map(c => toVisual(c, schema)).filter((v): v is BuildVisual => !!v);
        if (visuals.length < charts.length) items.push({ kind: 'visual', name: `${charts.length - visuals.length} of ${charts.length}`, status: 'blocked', detail: 'not made: a column it needs is not in the data' });
        if (!visuals.length) continue;
        const tid = visuals[0].values[0]?.table ?? visuals[0].category[0]?.table ?? st().wb.tables[0]?.id ?? '';
        const build: Build = { tableId: tid, measures: [], columns: [], visuals, ...(step.kind === 'dashboard' ? { page: step.title } : {}) };
        const res = applyBuild(build, step.kind === 'dashboard' ? { pageName: step.title, newPage: true } : { newPage: false });
        items.push(...res.items);
        for (const v of visuals) {
          const q = checkVisualData(v);
          if (q.error) { failed.push(`${v.title}: ${q.error}`); continue; }
          const c = crossCheck(v);
          if (c.passed) passed.push(c.passed); else if (c.failed) failed.push(c.failed); else if (c.skipped) notChecked.push(c.skipped);
        }
        if (step.kind === 'chart' && !shown) shown = visuals[0];
      } else if (step.kind === 'renameTable') {
        const t = (step.from ? st().wb.tables.find(x => x.name.toLowerCase() === step.from!.toLowerCase()) : undefined) ?? st().wb.tables.find(x => !x.dateTable);
        if (!t) { items.push({ kind: 'rename', name: `table to ${step.to}`, status: 'failed', detail: 'there is no table to rename' }); continue; }
        const it = applyRename({ kind: 'table', tableId: t.id, from: t.name, to: step.to });
        items.push(it);
        (it.status === 'verified' ? passed : failed).push(`rename ${it.name}: ${it.detail}`);
      } else if (step.kind === 'renameColumn') {
        const f = columnFinder(schema)(step.from, step.table);
        const t = f && st().wb.tables.find(x => x.name === f.table);
        if (!f || !t) { items.push({ kind: 'rename', name: `${step.from} to ${step.to}`, status: 'failed', detail: 'that column is not in the data' }); continue; }
        const it = applyRename({ kind: 'column', tableId: t.id, from: f.col.name, to: step.to });
        items.push(it);
        (it.status === 'verified' ? passed : failed).push(`rename ${it.name}: ${it.detail}`);
      } else if (step.kind === 'measure') {
        const t = (step.table ? st().wb.tables.find(x => x.name.toLowerCase() === step.table!.toLowerCase()) : undefined) ?? st().wb.tables.find(x => !x.dateTable);
        if (!t) continue;
        const res = applyBuild({ tableId: t.id, measures: [{ name: step.name, formula: step.formula }], columns: [], visuals: [] });
        items.push(...res.items);
        for (const it of res.items) (it.status === 'verified' || it.status === 'updated' ? passed : it.status === 'existing' ? notChecked : failed).push(`measure ${it.name}: ${it.detail}`);
      } else if (step.kind === 'answer') {
        const { withBigAnswers } = await import('../io/bigTables');
        const results = await withBigAnswers(st().model, () => step.figures.map(f => workOut(f, schema)));
        const good = results.filter((r): r is FigureResult => !('error' in r));
        for (const r of results) if ('error' in r) failed.push(`${r.id}: ${r.error}`);
        const filled = fillAnswer(step.text, good);
        answers.push(filled.text);
        if (filled.missing.length) notChecked.push(`${filled.missing.length} part${filled.missing.length === 1 ? '' : 's'} of the answer could not be filled from the data`);
        // each grouped figure is checked a second way: its groups add up to the figure over all rows
        for (const f of step.figures) {
          const v = toVisual({ type: f.by?.length ? 'table' : 'card', x: f.by ?? [], values: [f.value], ...(f.filters ? { filters: f.filters } : {}), ...(f.dateLevel ? { dateLevel: f.dateLevel } : {}) }, schema);
          if (!v) continue;
          const c = crossCheck({ ...v, title: describeStep({ kind: 'answer', text: '', figures: [f] }).replace(/^Work out | from the data\.$/g, '') });
          if (c.passed) passed.push(c.passed); else if (c.failed) failed.push(c.failed); else if (c.skipped) notChecked.push(c.skipped);
        }
        if (step.chart && !shown) { const v = toVisual(step.chart, schema); if (v) shown = v; }
      } else if (step.kind === 'sheet') {
        const it = await runSheetCommand(step.command, step.table);
        items.push(it);
        (it.status === 'verified' ? passed : failed).push(`${it.name}: ${it.detail}`);
      } else if (step.kind === 'ask') {
        const { withBigAnswers } = await import('../io/bigTables');
        const r = await withBigAnswers(st().model, () => converse(step.question, st().model, {}));
        if (r) {
          lastAnswer = r;
          answers.push(r.text);
          points.push(...r.points.slice(0, 4));
          if (!shown && r.visual) shown = r.visual;
          if (r.verification) { passed.push(...r.verification.passed); failed.push(...r.verification.failed); }
        } else answers.push(`I could not work out "${step.question}" from the data.`);
      }
    } catch (e) {
      items.push({ kind: 'visual', name: describeStep(step), status: 'failed', detail: (e as Error).message });
    }
  }
  onProgress({ done: total, total, label: 'Done' });
  const ok = items.filter(i => i.status === 'verified' || i.status === 'updated' || i.status === 'existing').length;
  const bad = items.filter(i => i.status === 'failed' || i.status === 'blocked').length;
  const steps = plan.steps.map(describeStep);
  // a plain question is answered in its own words; a build says what was understood first
  const onlyAnswers = plan.steps.every(x => x.kind === 'answer' || x.kind === 'ask');
  // a plan that did not pass MeeBI's check is never shown as a final answer: it says so first
  const doubt = check.block.length ? `Please check this one: I'm not sure I read your request right (${check.block[0]}).` : '';
  const text = [doubt, ...(onlyAnswers && answers.length ? answers : [plan.understood || steps.join(' '), ...answers])].filter(Boolean).join('\n\n');
  failed.push(...check.block.map(x => `Plan check: ${x}`));
  notChecked.push(...check.warn.map(x => `Plan check: ${x}`));
  if (!check.block.length) passed.unshift('Plan check: the plan covers every part of the request, with the columns it names');
  const made = items.length ? [bad ? `Done in part: ${ok} item${ok === 1 ? '' : 's'} made and checked, ${bad} not made.` : `Done: ${ok} item${ok === 1 ? '' : 's'} made and checked.`, ...summariseItems(items)].join(' ') : '';
  const reply: Reply = {
    text,
    points: [...(plan.steps.length > 1 ? steps.map((s, i) => `Step ${i + 1}: ${s}`) : []), ...points],
    ...(shown ? { visual: shown } : {}),
    followUps: lastAnswer?.followUps ?? ['summarise this data', 'what drives the biggest number here?'],
    verification: { passed, failed, notChecked },
    confidence: check.block.length ? 0.4 : bad || check.warn.length ? 0.6 : 0.95,
    evidence: [...(plan.understood ? [`Read as: ${plan.understood}`] : []), `Plan: ${steps.join(' ')}`, `Request: ${request}`, 'Every number and name in this answer was worked out from your data on this device; only column names were used to plan it.'],
  };
  return { reply, made, items };
}

// ── when to use the brain ────────────────────────────────────────────────────

/** Several things asked at once: "do this, then that, then rename it". */
export const MULTI_STEP = /\b(?:and\s+)?then\b|\bafter\s+that\b|\bnext\b,|;\s*\S|\n\s*\S|\balso\s+(?:make|create|add|rename|build)\b|\band\s+(?:then\s+)?(?:rename|make|create|build|add)\b/i;
export const MAKE_ASK = /^\s*(?:please\s+|can\s+you\s+|could\s+you\s+|i\s+(?:want|need)\s+)?(?:make|create|build|add|draw|plot|design|generate|show\s+me|give\s+me|prepare|set\s+up)\b|\b(?:dashboard|heat\s*-?\s*map|chart|graph|visual)\b/i;

/**
 * Did the built-in reader's answer use the columns the request named? A request that names a column
 * the answer left out ("owner education chart by region" answered with registered_msme by region)
 * was misread, so the brain is asked instead.
 */
export function readerMissed(request: string, reply: Reply | null, schema: BrainSchema = schemaFromWorkbook()): boolean {
  if (!reply) return true;
  const key = (s: string) => s.toLowerCase().replace(/[^a-z0-9]+/g, ' ').trim();
  const said = ` ${key(request)} `;
  const used = new Set<string>();
  const add = (f?: FieldRef) => { if (f?.column) used.add(f.column.toLowerCase()); };
  const v = reply.visual;
  if (v) { v.category.forEach(add); v.values.forEach(add); add(v.series); v.secondary?.forEach(add); v.filters.forEach(f => add(f.field)); }
  for (const bv of reply.build?.visuals ?? []) { bv.category.forEach(add); bv.values.forEach(add); add(bv.series); bv.filters.forEach(f => add(f.field)); }
  for (const m of reply.build?.measures ?? []) for (const c of schema.tables.flatMap(t => t.columns)) if (m.formula.toLowerCase().includes(`[${c.name.toLowerCase()}]`)) used.add(c.name.toLowerCase());
  if (!v && !reply.build) return false; // a worded answer: nothing to compare
  const named = schema.tables.flatMap(t => t.columns).filter(c => {
    const k = key(c.name);
    return k.length >= 3 && said.includes(` ${k} `);
  });
  // words of a heading said on their own ("owner graduation" for owner_education): a part the answer didn't use
  const partly = schema.tables.flatMap(t => t.columns).filter(c => {
    const words = key(c.name).split(' ').filter(w => w.length >= 4);
    return words.length > 1 && words.some(w => said.includes(` ${w} `));
  });
  const missing = named.filter(c => !used.has(c.name.toLowerCase()));
  return missing.length > 0 || (partly.length > 0 && !partly.some(c => used.has(c.name.toLowerCase())));
}

/** A plain question about a number (a total, count, average, min, max or ranking) that the built-in reader answered and verified. */
export function answeredLocally(asked: string, r: Reply): boolean {
  if (r.macro || r.choices?.length || r.confidence < 0.6 || MULTI_STEP.test(asked) || MAKE_ASK.test(asked)) return false;
  if (!/\b(total|sum|count|how\s+many|how\s+much|average|avg|mean|median|highest|lowest|top|bottom|max(?:imum)?|min(?:imum)?|number\s+of)\b/i.test(asked)) return false;
  return !!r.verification?.passed.length && !r.verification.failed.length;
}

