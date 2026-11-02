// Runs automations: the steps of an automation, a log of every run, and the wb.automate API
// that plain-English sentences and macros use to make them. Watching for triggers (open, a cell
// change, a refresh, a timer) is done by AutomationHost in the UI, which calls runAutomation.

import { create } from 'zustand';
import { useStore } from '../store/store';
import type { Automation, AutomationAction, AutomationTrigger, Raw, Value } from '../engine/types';
import { isError } from '../engine/types';
import { newId, colToLetters, lettersToCol } from '../engine/address';
import { describeAutomation, describeAction, type RunLogEntry } from '../engine/automation';
import { dataBlock, matchHeaders } from './block';
import { runMacro, workbookApi } from './runtime';
import { isRestricted } from '../security/trust';

// Run log (kept while the app is open; the last run is saved with the automation)

export const useAutomationLog = create<{ entries: RunLogEntry[]; add(e: Omit<RunLogEntry, 'id'>): void; clear(): void }>(set => ({
  entries: [],
  add: e => set(s => ({ entries: [{ ...e, id: newId('log') }, ...s.entries].slice(0, 200) })),
  clear: () => set({ entries: [] }),
}));

// Saving automations

const st = () => useStore.getState();

export function saveAutomation(a: Automation) {
  st().commit(`Automation ${a.name}`, wb => {
    const list = wb.automations ?? [];
    return { ...wb, automations: list.some(x => x.id === a.id) ? list.map(x => (x.id === a.id ? a : x)) : [...list, a] };
  });
}
export function setAutomationEnabled(id: string, enabled: boolean) {
  st().commit(enabled ? 'Turn automation on' : 'Turn automation off', wb => ({ ...wb, automations: (wb.automations ?? []).map(x => (x.id === id ? { ...x, enabled } : x)) }));
}
export function deleteAutomation(id: string) {
  st().commit('Delete automation', wb => ({
    ...wb,
    automations: (wb.automations ?? []).filter(x => x.id !== id),
    // a button that ran it goes too
    sheets: wb.sheets.map(s => (s.objects?.some(o => o.automation === id) ? { ...s, objects: s.objects.filter(o => o.automation !== id) } : s)),
  }));
}
/** Last run time and result, saved quietly (no undo step: it is not an edit). */
function markRun(id: string, ok: boolean, message: string) {
  const s = st();
  const wb = s.wb;
  if (!wb.automations?.some(a => a.id === id)) return;
  const next = { ...wb, automations: wb.automations.map(a => (a.id === id ? { ...a, lastRun: Date.now(), lastResult: (ok ? '' : 'Failed: ') + message } : a)) };
  s.model.setWorkbook(next);
  useStore.setState({ wb: next });
}

// Running

let running = 0;
/** True while an automation's steps run, so its own edits do not set off change triggers. */
export const automationBusy = () => running > 0;

export interface RunContext {
  /** what set it off, for the log ("Status became Done in row 7") */
  reason: string;
  /** the sheet and the rows (0-based sheet rows) a change trigger fired for */
  sheet?: string;
  rows?: number[];
}

const sheetByName = (name?: string) => (name ? st().wb.sheets.find(x => x.name.toLowerCase() === name.toLowerCase()) : undefined);
const plain = (v: Value) => (isError(v) ? v.code : v) as Raw;

/** Heading row and the values of some rows of a sheet's data block. */
function rowsOf(sheetName: string, rows: number[]) {
  const sh = sheetByName(sheetName);
  if (!sh) throw new Error(`No sheet named "${sheetName}"`);
  const b = dataBlock(sh, st().wb.tables);
  if (!b) throw new Error(`Sheet "${sheetName}" is empty`);
  const get = (r: number, c: number) => plain(st().engine.getValue(sh.id, r, c));
  const heads: string[] = [];
  for (let c = b.c1; c <= b.c2; c++) heads.push(String(get(b.r1, c) ?? ''));
  const data = rows.filter(r => r > b.r1 && r <= b.r2).map(r => { const x: Raw[] = []; for (let c = b.c1; c <= b.c2; c++) x.push(get(r, c)); return x; });
  return { sh, b, heads, data };
}

/** Add rows under the data of another sheet, matching columns by heading (made with the headings when new). */
function appendRows(target: string, heads: string[], data: Raw[][]) {
  const api = workbookApi();
  const out = api.sheetOrNew(target);
  const sh = sheetByName(out.name)!;
  const b = dataBlock(sh, st().wb.tables);
  if (!b) {
    out.setValues('A1', [heads, ...data]);
    out.format(`A1:${colToLetters(heads.length - 1)}1`, { bold: true });
    return;
  }
  const have: string[] = [];
  for (let c = b.c1; c <= b.c2; c++) have.push(String(plain(st().engine.getValue(sh.id, b.r1, c)) ?? ''));
  const pos = placeColumns(heads, have);
  // a source column with no matching heading gets a new heading of its own, never another column's place
  const added = pos.map((p, j) => (p >= have.length ? j : -1)).filter(j => j >= 0);
  if (added.length) {
    const names = added.map(j => heads[j]?.trim() || `Column${j + 1}`);
    out.setValues(`${colToLetters(b.c1 + have.length)}${b.r1 + 1}`, [names]);
    out.format(`${colToLetters(b.c1 + have.length)}${b.r1 + 1}:${colToLetters(b.c1 + have.length + names.length - 1)}${b.r1 + 1}`, { bold: true });
  }
  const width = Math.max(have.length, ...pos.map(p => p + 1));
  const grid = data.map(r => { const x: Raw[] = Array(width).fill(null); r.forEach((v, j) => { x[pos[j]] = v; }); return x; });
  out.setValues(`${colToLetters(b.c1)}${b.r2 + 2}`, grid);
}

/**
 * Where each source column goes in the destination (0-based from its first column): under the
 * heading that matches it, or, when none does, in a new column after the last one. Every source
 * column gets a place, so a move never drops values.
 */
export function placeColumns(heads: string[], have: string[]): number[] {
  const taken = new Set<number>();
  let next = have.length;
  return heads.map(h => {
    const m = h.trim() ? matchHeaders(h, have.filter((_, i) => !taken.has(i)))[0] : undefined;
    const at = m !== undefined ? have.findIndex((x, i) => x === m && !taken.has(i)) : -1;
    if (at >= 0) { taken.add(at); return at; }
    return next++;
  });
}

async function runAction(a: AutomationAction, ctx: RunContext): Promise<string> {
  const api = workbookApi();
  switch (a.kind) {
    case 'macro': {
      const m = st().wb.macros?.find(x => x.id === a.macro || x.name.toLowerCase() === a.macro.toLowerCase());
      if (!m) throw new Error(`No macro called "${a.macro}"`);
      const r = await runMacro(m);
      if (!r.ok) throw new Error(r.error ?? `Macro ${m.name} failed`);
      return `ran ${m.name}`;
    }
    case 'refresh': {
      // only ever here because a person put a refresh step in this automation
      const queries = st().wb.queries ?? [];
      const pick = a.queries.length ? queries.filter(q => a.queries.some(n => n === q.id || n.toLowerCase() === q.name.toLowerCase())) : queries;
      if (!pick.length) throw new Error(a.queries.length ? `No query called ${a.queries.join(', ')}` : 'There are no queries to refresh');
      const { refreshQuery } = await import('../ui/data/queryRuntime');
      const failed: string[] = [];
      for (const q of pick) if (!(await refreshQuery(q.id, true))) failed.push(q.name);
      // the steps after a refresh (export, copy, notify) would run on old data: stop here instead
      if (failed.length) throw new Error(`${failed.length} of ${pick.length} quer${pick.length === 1 ? 'y' : 'ies'} didn't refresh (${failed.join(', ')}), so the steps after this one were not run on old data`);
      return `refreshed ${pick.length} quer${pick.length === 1 ? 'y' : 'ies'}`;
    }
    case 'copyRow': {
      if (!ctx.sheet || !ctx.rows?.length) throw new Error('Copy the row works with a "when a cell changes" trigger');
      const { sh, heads, data } = rowsOf(ctx.sheet, ctx.rows);
      if (!data.length) return 'no rows to copy';
      if (sh.name.toLowerCase() === a.to.toLowerCase()) throw new Error('Pick a different sheet to copy the row to');
      appendRows(a.to, heads, data);
      if (a.move) { const s = api.sheet(sh.name); for (const r of [...ctx.rows].sort((x, y) => y - x)) s.deleteRows(r + 1, 1); }
      return `${a.move ? 'moved' : 'copied'} ${data.length} row${data.length === 1 ? '' : 's'} to ${a.to}`;
    }
    case 'copyRows': {
      const from = a.from ?? ctx.sheet ?? api.activeSheet.name;
      const n = api.sheet(from).copyRowsTo(a.to, a.where?.column, a.where?.op, a.where?.value);
      return `copied ${n} row${n === 1 ? '' : 's'} to ${a.to}`;
    }
    case 'setValue': {
      // "today" and "now" are written as the date and time of the run, so they do not change later
      const v = a.value.trim();
      const write = /^today$/i.test(v) ? todayText() : /^now$/i.test(v) ? nowText() : a.value;
      if (a.cell) { api.sheet(a.sheet ?? ctx.sheet ?? api.activeSheet.name).setValue(a.cell, write); return `set ${a.cell}`; }
      if (!a.column) throw new Error('Say which cell or column to set');
      if (!ctx.sheet || !ctx.rows?.length) throw new Error(`Setting ${a.column} in the row works with a "when a cell changes" trigger`);
      const s = api.sheet(ctx.sheet);
      const col = s.findColumn(a.column);
      for (const r of ctx.rows) s.setValue(`${col}${r + 1}`, write);
      return `set ${a.column} in ${ctx.rows.length} row${ctx.rows.length === 1 ? '' : 's'}`;
    }
    case 'notify': {
      notify(a.message || 'Automation ran');
      return 'sent a notification';
    }
    case 'export': {
      const { exportFor } = await import('../ui/insights/automationExport');
      return exportFor(a.format, a.folder);
    }
    case 'steps': {
      const { translateEnglish } = await import('./english');
      const p = translateEnglish(a.english, st().wb.sheets.map(x => x.name));
      if (!p.steps.length) throw new Error(`I could not follow "${a.english}"`);
      const r = await runMacro({ name: 'Automation steps', code: p.code }, { typed: true });
      if (!r.ok) throw new Error(r.error ?? 'The steps failed');
      return r.output.join(' ') || 'ran the steps';
    }
  }
}

const pad = (n: number) => String(n).padStart(2, '0');
const todayText = () => { const d = new Date(); return `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())}`; };
const nowText = () => { const d = new Date(); return `${todayText()} ${pad(d.getHours())}:${pad(d.getMinutes())}`; };

/** A desktop notification when the person allowed them, and always a message in the app. */
export function notify(message: string) {
  st().toast(message, 'info');
  try {
    const N = (globalThis as { Notification?: { permission: string; requestPermission(): Promise<string>; new (t: string, o?: { body?: string }): unknown } }).Notification;
    if (!N) return;
    if (N.permission === 'granted') new N('MeeBI', { body: message });
    else if (N.permission === 'default') void N.requestPermission().then(p => { if (p === 'granted') new N('MeeBI', { body: message }); });
  } catch { /* notifications are not available here */ }
}

/** Run an automation's steps now. Every run is written to the log. */
export async function runAutomation(a: Automation, ctx: RunContext): Promise<{ ok: boolean; message: string }> {
  const log = useAutomationLog.getState();
  if (isRestricted() && a.actions.some(x => x.kind === 'macro' || x.kind === 'refresh' || x.kind === 'steps' || x.kind === 'export')) {
    const message = 'Paused: this workbook came from a file. Trust it (the bar at the top, or Trust & security) to let its automations run.';
    log.add({ automation: a.id, name: a.name, at: Date.now(), ok: false, message });
    return { ok: false, message };
  }
  running++;
  const done: string[] = [];
  try {
    for (const action of a.actions) done.push(await runAction(action, ctx));
    const message = `${ctx.reason}: ${done.join(', ')}.`;
    log.add({ automation: a.id, name: a.name, at: Date.now(), ok: true, message });
    markRun(a.id, true, done.join(', '));
    return { ok: true, message };
  } catch (e) {
    // say which step stopped it, what had already happened (it is not undone) and what did not run
    const failed = a.actions[done.length];
    const left = a.actions.slice(done.length + 1).map(describeAction);
    const steps = a.actions.length > 1
      ? ` Step ${done.length + 1} of ${a.actions.length} (${failed ? describeAction(failed) : 'a step'}) failed.${done.length ? ` Already done: ${done.join(', ')}.` : ''}${left.length ? ` Not run: ${left.join(', ')}.` : ''}`
      : '';
    const why = (e as Error).message;
    const message = `${ctx.reason}: ${why}${steps && !/[.!?]$/.test(why) ? '.' : ''}${steps}`;
    log.add({ automation: a.id, name: a.name, at: Date.now(), ok: false, message });
    markRun(a.id, false, message.slice(ctx.reason.length + 2));
    return { ok: false, message };
  } finally {
    running--;
  }
}

// The API for macros and plain English: wb.automate

export interface AutomationSpec { name?: string; trigger: AutomationTrigger; actions: AutomationAction[]; english?: string }

export function automateApi() {
  return {
    /** Make an automation, e.g. wb.automate.add({ trigger: { kind: "open" }, actions: [{ kind: "notify", message: "Hello" }] }). Returns its name. */
    add(spec: AutomationSpec): string {
      const s = st();
      const trigger = { ...spec.trigger } as AutomationTrigger;
      // a change or a button with no sheet named: the sheet in use now
      if ((trigger.kind === 'change' || trigger.kind === 'button') && !trigger.sheet) trigger.sheet = s.wb.sheets.find(x => x.id === s.activeSheetId)?.name ?? s.wb.sheets[0].name;
      if (trigger.kind === 'change' && trigger.column) {
        // the column as the sheet writes it, so a typo is caught now rather than at run time
        const col = workbookApi().sheet(trigger.sheet).findColumn(trigger.column);
        const heads = workbookApi().sheet(trigger.sheet).headers();
        trigger.column = heads[lettersToCol(col) - (dataBlock(sheetByName(trigger.sheet)!, s.wb.tables)?.c1 ?? 0)] ?? trigger.column;
      }
      for (const x of spec.actions) {
        if (x.kind === 'macro' && !s.wb.macros?.some(m => m.id === x.macro || m.name.toLowerCase() === x.macro.toLowerCase())) throw new Error(`No macro called "${x.macro}". Save the macro first.`);
        if (x.kind === 'refresh' && x.queries.length) {
          const qs = s.wb.queries ?? [];
          const missing = x.queries.filter(n => !qs.some(q => q.id === n || q.name.toLowerCase() === n.toLowerCase()));
          if (missing.length) throw new Error(`No query called ${missing.join(', ')}. Queries are: ${qs.map(q => q.name).join(', ') || '(none yet)'}`);
        }
      }
      const a: Automation = { id: newId('au'), name: spec.name?.trim() || describeAutomation({ trigger, actions: spec.actions }).replace(/\.$/, ''), enabled: true, trigger, actions: spec.actions, english: spec.english };
      saveAutomation(a);
      if (trigger.kind === 'button') placeButton(a);
      s.toast(`Automation made: ${describeAutomation(a)} Manage it under Automate, Automations.`, 'success');
      return a.name;
    },
    /** Names of the automations in this workbook. */
    list(): string[] { return (st().wb.automations ?? []).map(a => `${a.enabled ? '' : '(off) '}${a.name}`); },
    /** Turn an automation on or off by name. */
    enable(name: string, on = true) { const a = find(name); setAutomationEnabled(a.id, on); },
    /** Run an automation now, whatever its trigger. */
    async run(name: string) { const a = find(name); const r = await runAutomation(a, { reason: 'Run by hand' }); if (!r.ok) throw new Error(r.message); return r.message; },
    remove(name: string) { deleteAutomation(find(name).id); },
  };
}

function find(name: string): Automation {
  const list = st().wb.automations ?? [];
  // names are matched without case or quotes: "set E1 to Opened" finds 'set E1 to "Opened"'
  const norm = (s: string) => s.toLowerCase().replace(/["'\u201c\u201d]/g, '').replace(/\s+/g, ' ').trim();
  const want = norm(name);
  const a = list.find(x => x.id === name || norm(x.name) === want) ?? list.find(x => norm(x.name).includes(want));
  if (!a) throw new Error(`No automation called "${name}". Automations are: ${list.map(x => x.name).join(', ') || '(none yet)'}`);
  return a;
}

/** A button for a button trigger, placed at the top right of the sheet's data. */
function placeButton(a: Automation) {
  if (a.trigger.kind !== 'button') return;
  const sh = sheetByName(a.trigger.sheet);
  if (!sh) return;
  const label = a.trigger.label;
  let x = 16;
  const b = dataBlock(sh, st().wb.tables);
  for (let c = 0; c <= (b?.c2 ?? 0); c++) x += sh.colWidths[c] ?? 100;
  const taken = (sh.objects ?? []).filter(o => o.kind === 'button').length;
  st().updateSheet(sh.id, s => ({ ...s, objects: [...(s.objects ?? []), { id: newId('ob'), kind: 'button', automation: a.id, text: label, x, y: 8 + taken * 44, w: Math.max(120, label.length * 8 + 32), h: 34, fill: '#2563eb', color: '#ffffff' }] }), 'Add button');
}
