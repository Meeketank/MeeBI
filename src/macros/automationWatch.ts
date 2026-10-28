// Watches for the moments automations wait for: the workbook opening, a cell or column changing
// (with its condition), the person refreshing a query, and timers while the app is open. When one
// happens, the automation runs (see automate.ts). Nothing here refreshes data on its own: only an
// automation the person made can have a refresh step.
//
// A workbook that came from a file holds automations someone else may have made, so they wait
// until the person allows them (once per workbook, remembered on this device). Automations made
// here are allowed straight away. A restricted workbook (security/trust.ts: from a file, its code
// not trusted yet) runs none of the automations it came with, whatever was allowed before.

import { useStore } from '../store/store';
import type { Automation, Value, Workbook } from '../engine/types';
import { isError } from '../engine/types';
import { firedRows, timerMs, watchedRange } from '../engine/automation';
import { dataBlock, matchHeaders } from './block';
import { automationBusy, runAutomation, useAutomationLog } from './automate';
import { isRestricted, trustWorkbook, onTrusted } from '../security/trust';
import { useViewAs, setViewAs } from '../store/viewAs';

const TRUST_KEY = 'meebi.automationsAllowed';
const st = () => useStore.getState();

// Allowing a workbook's automations

/** Automations made in this session (they are the person's own). */
const madeHere = new Set<string>();
/** Workbooks whose automations the person allowed, by workbook id. */
let allowed: Set<string> | null = null;
function allowedIds(): Set<string> {
  if (allowed) return allowed;
  try { allowed = new Set(JSON.parse(localStorage.getItem(TRUST_KEY) ?? '[]') as string[]); } catch { allowed = new Set(); }
  return allowed;
}

/** Note the automations of a workbook as they are when it opens; any added later are new. */
let knownAtOpen = new Set<string>();

/** True when this automation may run by itself. */
export function automationAllowed(a: Automation, wb: Workbook = st().wb): boolean {
  if (madeHere.has(a.id)) return true;
  // a workbook from a file whose code is not trusted yet: what it came with waits
  if (isRestricted()) return false;
  return !knownAtOpen.has(a.id) || allowedIds().has(wb.id);
}

/** Does this workbook have automations waiting for the person to allow them? */
export function automationsWaiting(wb: Workbook = st().wb): boolean {
  return !!wb.automations?.some(a => a.enabled && !automationAllowed(a, wb));
}

/** Let this workbook's automations run, now and whenever it opens on this device. */
export function allowAutomations(wb: Workbook = st().wb) {
  remember(wb.id);
  // allowing them is trusting the file, so its macros may run too
  if (isRestricted()) trustWorkbook(wb);
  resync();
}

// trusting the workbook from the trust bar allows its automations too
onTrusted(() => { if (st().started) { remember(st().wb.id); resync(); } });

function remember(id: string) {
  const ids = allowedIds();
  if (ids.has(id)) return;
  ids.add(id);
  try { localStorage.setItem(TRUST_KEY, JSON.stringify([...ids].slice(-500))); } catch { /* remembered until the app closes */ }
}

// What each change trigger saw last time

interface Snap { sheetId: string; first: number; values: string[] }
const snaps = new Map<string, Snap>();

const text = (v: Value) => (v === null || v === undefined ? '' : isError(v) ? v.code : String(v));

/** The values a change trigger watches, one per sheet row from `first` on (a whole row joined when it watches any column). */
function look(a: Automation): Snap | null {
  const t = a.trigger;
  if (t.kind !== 'change') return null;
  const s = st();
  const sh = s.wb.sheets.find(x => x.name.toLowerCase() === t.sheet.toLowerCase());
  if (!sh) return null;
  const get = (r: number, c: number) => s.engine.getValue(sh.id, r, c);
  const range = watchedRange(t);
  if (range) {
    const values: string[] = [];
    for (let r = range.r1; r <= range.r2; r++) { const row: string[] = []; for (let c = range.c1; c <= range.c2; c++) row.push(text(get(r, c))); values.push(row.join('\u0001')); }
    return { sheetId: sh.id, first: range.r1, values };
  }
  const b = dataBlock(sh, s.wb.tables);
  if (!b) return { sheetId: sh.id, first: 0, values: [] };
  let col = -1;
  if (t.column) {
    const heads: string[] = [];
    for (let c = b.c1; c <= b.c2; c++) heads.push(text(get(b.r1, c)));
    const m = matchHeaders(t.column, heads)[0];
    if (!m) return { sheetId: sh.id, first: b.r1 + 1, values: [] };
    col = b.c1 + heads.indexOf(m);
  }
  const values: string[] = [];
  const last = Math.min(b.r2, b.r1 + 200_000);
  for (let r = b.r1 + 1; r <= last; r++) {
    if (col >= 0) values.push(text(get(r, col)));
    else { const row: string[] = []; for (let c = b.c1; c <= b.c2; c++) row.push(text(get(r, c))); values.push(row.join('\u0001')); }
  }
  return { sheetId: sh.id, first: b.r1 + 1, values };
}

/** Rows (0-based sheet rows) where the trigger's condition newly holds. */
export function changedRows(a: Automation, before: Snap, after: Snap): number[] {
  const t = a.trigger;
  if (t.kind !== 'change') return [];
  if (before.sheetId !== after.sheetId || before.first !== after.first) return [];
  let prev = before.values;
  if (after.values.length !== prev.length) {
    // rows added at the bottom are new rows; rows put in or taken out above shift every row
    // under them, so those are not read as changes
    const keep = Math.min(prev.length, after.values.length);
    for (let i = 0; i < keep; i++) if (prev[i] !== after.values[i]) return [];
    if (after.values.length < prev.length) return [];
    prev = [...prev, ...Array(after.values.length - prev.length).fill('')];
  }
  // a whole-row or range watch fires on any change; a column with a condition when it newly holds
  const op = !watchedRange(t) && t.column ? t.op : undefined;
  const cast = (s: string): Value => (s !== '' && !isNaN(Number(s)) ? Number(s) : s === '' ? null : s);
  return firedRows(prev.map(cast), after.values.map(cast), op, t.value).map(i => i + after.first);
}

function snapAll() {
  snaps.clear();
  for (const a of st().wb.automations ?? []) if (a.enabled && a.trigger.kind === 'change') { const s = look(a); if (s) snaps.set(a.id, s); }
}

let queue: Promise<unknown> = Promise.resolve();
/** Automations waiting their turn that a second trigger would only repeat (timer, button, open, refresh). */
const waiting = new Set<string>();
/** Automations run one at a time, in the order they were set off. The same automation set off again
 *  while it is still waiting to start (a double click, a timer during a long run) runs once, and the
 *  log says so. A change trigger is never merged: each names its own rows. */
function fire(a: Automation, reason: string, extra: { sheet?: string; rows?: number[] } = {}) {
  const merge = a.trigger.kind !== 'change';
  if (merge && waiting.has(a.id)) {
    useAutomationLog.getState().add({ automation: a.id, name: a.name, at: Date.now(), ok: true, message: `${reason}: skipped, the same automation was already waiting to run.` });
    return queue;
  }
  if (merge) waiting.add(a.id);
  queue = queue.then(() => { waiting.delete(a.id); return runAutomation(a, { reason, ...extra }); }).finally(() => snapAll());
  return queue;
}

/** Look for changes since last time and run the automations whose condition now holds. */
export function checkChanges(): Promise<unknown> {
  if (automationBusy()) return queue;
  for (const a of st().wb.automations ?? []) {
    if (!a.enabled || a.trigger.kind !== 'change' || !automationAllowed(a)) continue;
    const before = snaps.get(a.id);
    const after = look(a);
    if (after) snaps.set(a.id, after);
    if (!before || !after) continue;
    const rows = changedRows(a, before, after);
    if (!rows.length) continue;
    const t = a.trigger;
    const what = t.range ? `${t.range} changed` : t.column ? `${t.column} ${t.op && t.value !== undefined ? `became ${t.value}` : 'changed'}` : 'a row changed';
    void fire(a, `${what} in row${rows.length === 1 ? '' : 's'} ${rows.map(r => r + 1).join(', ')}`, { sheet: t.sheet, rows });
  }
  return queue;
}

/** The person refreshed these queries (ids): run the automations waiting for that. */
export function refreshed(queries: string[]): Promise<unknown> {
  const s = st();
  for (const a of s.wb.automations ?? []) {
    const t = a.trigger;
    if (!a.enabled || t.kind !== 'refresh' || !automationAllowed(a)) continue;
    const want = t.queries ?? [];
    const names = queries.map(id => s.wb.queries?.find(q => q.id === id)?.name ?? id);
    if (want.length && !want.some(w => queries.includes(w) || names.some(n => n.toLowerCase() === w.toLowerCase()))) continue;
    void fire(a, `Refreshed ${names.join(', ')}`);
  }
  return queue;
}

/** The workbook just opened: run its "when the workbook opens" automations. */
export function opened(): Promise<unknown> {
  for (const a of st().wb.automations ?? []) if (a.enabled && a.trigger.kind === 'open' && automationAllowed(a)) void fire(a, 'Workbook opened');
  return queue;
}

/** A button on a sheet was clicked. A click is the person asking, so it runs even before they allowed the rest. */
export function pressed(automationId: string) {
  const a = st().wb.automations?.find(x => x.id === automationId);
  if (!a) { st().toast('This button has no automation any more.', 'error'); return; }
  if (!a.enabled) { st().toast(`The automation "${a.name}" is turned off. Turn it on in Automations.`, 'info'); return; }
  void fire(a, 'Button clicked').then(r => { const res = r as { ok: boolean; message: string } | undefined; if (res && !res.ok) st().toast(res.message, 'error'); });
}

// Timers

const timers = new Map<string, { ms: number; handle: ReturnType<typeof setInterval> }>();
function syncTimers() {
  const want = new Map<string, number>();
  for (const a of st().wb.automations ?? []) if (a.enabled && a.trigger.kind === 'timer' && automationAllowed(a)) want.set(a.id, timerMs(a.trigger));
  for (const [id, t] of timers) if (want.get(id) !== t.ms) { clearInterval(t.handle); timers.delete(id); }
  for (const [id, ms] of want) {
    if (timers.has(id)) continue;
    const handle = setInterval(() => {
      const a = st().wb.automations?.find(x => x.id === id);
      if (a?.enabled && !automationBusy()) void fire(a, `Every ${a.trigger.kind === 'timer' ? a.trigger.minutes : ''} minutes`);
    }, ms);
    timers.set(id, { ms, handle });
  }
}

function resync() { snapAll(); syncTimers(); }

// Starting and stopping

let stop: (() => void) | null = null;

/** Start watching (once, when the app starts). Returns a function that stops it. */
export function startAutomationWatch(): () => void {
  if (stop) return stop;
  let wbId = '';
  let lastWb: Workbook | null = null;
  let lastList: Automation[] | undefined;
  const onWb = () => {
    const s = st();
    if (!s.started) return;
    if (s.wb.id !== wbId) {
      wbId = s.wb.id;
      // View as belongs to one workbook; another starts by seeing everything
      if (useViewAs.getState().role) setViewAs();
      knownAtOpen = new Set((s.wb.automations ?? []).map(a => a.id));
      lastWb = s.wb; lastList = s.wb.automations;
      resync();
      void opened();
      return;
    }
    if (s.wb === lastWb) return;
    lastWb = s.wb;
    if (s.wb.automations !== lastList) {
      // automations added in this session are the person's own
      for (const a of s.wb.automations ?? []) if (!knownAtOpen.has(a.id)) { madeHere.add(a.id); remember(s.wb.id); }
      const before = new Set((lastList ?? []).map(a => `${a.id}:${a.enabled}:${JSON.stringify(a.trigger)}`));
      const changed = (s.wb.automations ?? []).some(a => !before.has(`${a.id}:${a.enabled}:${JSON.stringify(a.trigger)}`)) || (lastList?.length ?? 0) !== (s.wb.automations?.length ?? 0);
      lastList = s.wb.automations;
      if (changed) { resync(); return; }
    }
    void checkChanges();
  };
  const unsub = useStore.subscribe(onWb);
  const onRefresh = (e: Event) => { void refreshed(((e as CustomEvent).detail?.queries ?? []) as string[]); };
  if (typeof window !== 'undefined') window.addEventListener('meebi:refreshed', onRefresh);
  onWb();
  stop = () => {
    unsub();
    if (typeof window !== 'undefined') window.removeEventListener('meebi:refreshed', onRefresh);
    for (const t of timers.values()) clearInterval(t.handle);
    timers.clear(); snaps.clear();
    stop = null;
  };
  return stop;
}
