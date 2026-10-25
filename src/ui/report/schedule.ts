// Heavy report work (grouping 50,000 rows for a chart, a written summary, a matrix) runs in small
// slices between frames instead of all at once while the page renders. Each visual shows a
// skeleton (or its last picture) until its own result is ready, so the browser never stops
// answering, however many visuals a page has. Results are kept per data version, so going back
// to a page, or the same chart on two pages, is instant.

import { useEffect, useReducer, useRef } from 'react';
import { useStore } from '../../store/store';
import type { Model } from '../../engine/model';

interface Job { key: string; run: () => void }

const queue: Job[] = [];
const queued = new Map<string, Job>();
let scheduled = false;
/** How long one slice may run before the page gets a chance to paint and handle clicks. */
const SLICE_MS = 12;

function pump() {
  scheduled = false;
  const start = performance.now();
  while (queue.length) {
    const job = queue.shift()!;
    queued.delete(job.key);
    try { job.run(); } catch (e) { console.error(e); }
    if (performance.now() - start > SLICE_MS) break;
  }
  if (queue.length) schedule();
  notifyIdle();
}

// a message channel runs sooner than setTimeout (no 4 ms clamp) but still lets the browser paint first
let channel: MessageChannel | null = null;
function schedule() {
  if (scheduled) return;
  scheduled = true;
  if (typeof MessageChannel !== 'undefined' && typeof requestAnimationFrame === 'function') {
    if (!channel) { channel = new MessageChannel(); channel.port1.onmessage = pump; }
    // one frame first, so the skeletons are on screen before the work starts
    requestAnimationFrame(() => channel!.port2.postMessage(0));
  } else setTimeout(pump, 0);
}

/** Queue work; a newer job with the same key replaces an older one still waiting. */
export function enqueue(key: string, run: () => void) {
  const old = queued.get(key);
  if (old) { old.run = run; return; }
  const job = { key, run };
  queued.set(key, job);
  queue.push(job);
  schedule();
}

/** Work still waiting (for loading indicators). */
export const pendingWork = () => queue.length;

const idleWaiters: (() => void)[] = [];
function notifyIdle() { if (!queue.length) while (idleWaiters.length) idleWaiters.shift()!(); }
/** Resolves when every queued visual has finished. */
export function whenIdle(): Promise<void> {
  if (!queue.length) return Promise.resolve();
  return new Promise(r => idleWaiters.push(r));
}

/** Cancel pending scheduled visual jobs and listeners to balance the load when deleting or switching reports. */
export function cancelScheduledWork(predicate?: (key: string) => boolean) {
  if (!predicate) {
    queue.length = 0;
    queued.clear();
    listeners.clear();
    bigRunning.clear();
    notifyIdle();
    return;
  }
  for (let i = queue.length - 1; i >= 0; i--) {
    if (predicate(queue[i].key)) {
      queued.delete(queue[i].key);
      queue.splice(i, 1);
    }
  }
  for (const k of listeners.keys()) {
    if (predicate(k)) listeners.delete(k);
  }
  for (const k of bigRunning.keys()) {
    if (predicate(k)) bigRunning.delete(k);
  }
  notifyIdle();
}

/** Clear cached scheduled results for a model. */
export function clearScheduledCache(model?: Model) {
  if (model) results.delete(model);
}

/** Visuals waiting on a job, so two visuals asking for the same thing both get it. */
const listeners = new Map<string, Set<() => void>>();

// results per model and data version: cell values (gen) plus the parts of the workbook a
// result depends on that do not change cell values (measures, relationships, calculation groups)
const results = new WeakMap<Model, { gen: number; deps: unknown[]; map: Map<string, unknown> }>();
function store(model: Model, gen: number) {
  const deps = [model.wb.measures, model.wb.relationships, model.wb.calcGroups, model.wb.tables, model.wb.settings];
  let s = results.get(model);
  if (!s || s.gen !== gen || s.deps.some((d, i) => d !== deps[i])) { s = { gen, deps, map: new Map() }; results.set(model, s); }
  return s.map;
}

/** A result already worked out for this data version, if any. */
export function cached<T>(model: Model, gen: number, key: string): T | undefined {
  return store(model, gen).get(key) as T | undefined;
}

/** Work something out now (or take it from the cache) and keep it for the scheduled hooks. */
export function computeNow<T>(model: Model, gen: number, key: string, compute: () => T): T {
  const map = store(model, gen);
  if (map.has(key)) return map.get(key) as T;
  const v = compute();
  if (map.size > 400) map.clear();
  map.set(key, v);
  return v;
}

/** Work running with the big-data engine, by job, so two visuals asking for the same thing share it. */
const bigRunning = new Map<string, Promise<void>>();

/**
 * A value worked out off the render path. Returns the result when it is ready; until then the
 * previous result for this visual (so filtering does not blank a chart) and `pending: true`.
 * With `big` (a number of rounds), a workbook with big tables works it out with every row of them:
 * the computation runs in passes (io/bigTables withBigAnswers) that DuckDB answers between.
 */
export function useScheduled<T>(key: string, compute: () => T, enabled = true, opts: { big?: number } = {}): { value: T | undefined; pending: boolean } {
  const model = useStore(s => s.model);
  const gen = useStore(s => s.gen);
  const [, bump] = useReducer((n: number) => n + 1, 0);
  const last = useRef<T | undefined>(undefined);
  const latest = useRef(compute);
  latest.current = compute;
  const map = store(model, gen);
  const ready = !enabled || map.has(key);
  useEffect(() => {
    if (ready) return;
    const jobKey = key + '\u0002' + gen;
    let set = listeners.get(jobKey);
    if (!set) { set = new Set(); listeners.set(jobKey, set); }
    set.add(bump);
    const done = () => { const ls = listeners.get(jobKey); listeners.delete(jobKey); ls?.forEach(f => f()); };
    if (opts.big && model.wb.tables.some(t => t.big)) {
      if (!bigRunning.has(jobKey)) {
        const run = () => latest.current();
        const job = import('../../io/bigTables')
          .then(({ withBigAnswers }) => withBigAnswers(model, run, opts.big))
          // the big-data engine could not answer: the preview's result, as before
          .catch(e => { console.error(e); return run(); })
          .then(v => { const m = store(model, gen); if (m.size > 400) m.clear(); m.set(key, v); })
          .finally(() => { bigRunning.delete(jobKey); done(); });
        bigRunning.set(jobKey, job);
      }
      return () => { listeners.get(jobKey)?.delete(bump); };
    }
    enqueue(jobKey, () => {
      const m = store(model, gen);
      if (!m.has(key)) { const v = latest.current(); if (m.size > 400) m.clear(); m.set(key, v); }
      done();
    });
    return () => { listeners.get(jobKey)?.delete(bump); };
  }, [key, gen, model, ready]); // eslint-disable-line react-hooks/exhaustive-deps
  if (!enabled) return { value: undefined, pending: false };
  if (ready) { const v = map.get(key) as T; last.current = v; return { value: v, pending: false }; }
  return { value: last.current, pending: true };
}
