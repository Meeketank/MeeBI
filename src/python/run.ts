// Running Python scripts from the page: a background worker holds Pyodide
// (started on first use and kept warm), the script reads a snapshot of the
// workbook, and its changes are applied here as one undo step.

import { create } from 'zustand';
import { version as PYODIDE_VERSION } from 'pyodide/package.json';
import { useStore } from '../store/store';
import { workbookApi, type MacroResult } from '../macros/runtime';
import { buildSnapshot, applyOps } from './bridge';
import type { PyOp, PyRunResult, PyVisualData, PyVisualResult } from './core';
import type { PyCellAnswer, PyCellJob } from '../engine/pyCells';

export type PythonState = 'off' | 'starting' | 'ready' | 'running';
export const usePython = create<{ state: PythonState }>(() => ({ state: 'off' }));

/** Where the bundled Pyodide lives, next to the app's own files. */
export const pyodideBase = () => new URL(`pyodide/v${PYODIDE_VERSION}/`, document.baseURI).href;

let worker: Worker | null = null;
let seq = 0;
const pending = new Map<number, (r: Partial<PyRunResult> & { warm?: boolean }) => void>();

function getWorker(): Worker {
  if (worker) return worker;
  worker = new Worker(new URL('./worker.ts', import.meta.url), { type: 'module' });
  worker.onmessage = e => { const cb = pending.get(e.data.id); pending.delete(e.data.id); cb?.(e.data); };
  worker.onerror = e => { e.preventDefault(); stopPython('Python stopped unexpectedly.'); };
  return worker;
}

function call(msg: Record<string, unknown>): Promise<Partial<PyRunResult> & { warm?: boolean }> {
  const id = ++seq;
  return new Promise(resolve => { pending.set(id, resolve); getWorker().postMessage({ id, base: pyodideBase(), ...msg }); });
}

/** Start Python in the background so the first run is quick. */
export async function warmPython() {
  if (usePython.getState().state !== 'off') return;
  usePython.setState({ state: 'starting' });
  const r = await call({ type: 'warm' });
  usePython.setState({ state: r.ok ? 'ready' : 'off' });
}

/** Stop a running script (and Python with it; it starts again on the next run). */
export function stopPython(reason = 'Stopped.') {
  worker?.terminate();
  worker = null;
  for (const cb of pending.values()) cb({ ok: false, error: reason, ops: [], output: [] });
  pending.clear();
  usePython.setState({ state: 'off' });
}

const canRun = () => typeof Worker !== 'undefined' && typeof document !== 'undefined';

/** One =PY() cell, run in the worker. */
export async function runPyCell(job: PyCellJob): Promise<PyCellAnswer> {
  if (!canRun()) return { ok: false, error: 'Python runs in the app only.' };
  const r = await call({ type: 'cell', code: job.code, inputs: job.inputs, returnType: job.returnType }) as unknown as PyCellAnswer & { ok: boolean; error?: string };
  if (!r.ok) return { ok: false, error: r.error ?? 'Python failed.', output: r.output };
  if (usePython.getState().state === 'off' && worker) usePython.setState({ state: 'ready' });
  return r;
}

/** A report's Python visual, run in the worker. */
export async function runPyVisual(script: string, data: PyVisualData, size: { width: number; height: number }): Promise<PyVisualResult> {
  if (!canRun()) return { ok: false, error: 'Python runs in the app only.', output: [] };
  const r = await call({ type: 'visual', code: script, data, ...size }) as unknown as PyVisualResult;
  if (usePython.getState().state === 'off' && worker) usePython.setState({ state: 'ready' });
  return { ok: !!r.ok, png: r.png, error: r.error, missing: r.missing, output: r.output ?? [] };
}

export async function runPython(m: { name: string; code: string }): Promise<MacroResult & { result?: string }> {
  const st = useStore.getState();
  const t0 = performance.now();
  const snapshot = buildSnapshot(st.wb, st.model, st.engine, st.activeSheetId, m.code);
  const was = usePython.getState().state;
  usePython.setState({ state: was === 'ready' ? 'running' : 'starting' });
  const res = await call({ type: 'run', code: m.code, snapshot });
  usePython.setState({ state: worker ? 'ready' : 'off' });
  const output = [...(res.output ?? [])];
  if (res.result) output.push(res.result);
  if (!res.ok) return { ok: false, output, error: res.error ?? 'The script failed.', ms: performance.now() - t0, result: res.result };
  // the script's changes were worked out on the workbook as it was when it started: applied to
  // another workbook, or over edits made while it ran, they would land in the wrong place
  const stale = scriptOutdated(st.wb, useStore.getState().wb);
  if (stale && res.ops?.length) return { ok: false, output, error: stale, ms: performance.now() - t0, result: res.result };
  const err = applyPythonOps(res.ops ?? [], m.name);
  return err ? { ok: false, output, error: err, ms: performance.now() - t0 } : { ok: true, output, ms: performance.now() - t0, result: res.result };
}

/** Why a script's changes can't be applied to the workbook as it is now, or null when they can. */
export function scriptOutdated<T extends { id: string }>(started: T, now: T): string | null {
  if (now.id !== started.id) return 'Another workbook was opened while the script ran, so its changes were not applied. Run it again in the workbook it is for.';
  if (now !== started) return 'The workbook changed while the script ran, so its changes were not applied (they would overwrite the newer edits). Run it again.';
  return null;
}

/** Apply what a script changed, as one undo step. Returns an error message when a change fails. */
export function applyPythonOps(ops: PyOp[], name: string): string | null {
  const startWb = useStore.getState().wb;
  const startUndo = useStore.getState().undoStack;
  const startSheet = useStore.getState().activeSheetId;
  try {
    const api = workbookApi();
    applyOps(ops, {
      sheet: n => api.sheet(n) as unknown as Record<string, (...a: unknown[]) => unknown>,
      addSheet: n => { api.sheetOrNew(n); },
      setTable: (n, grid, formats) => {
        const s = useStore.getState();
        const old = s.wb.sheets.find(x => x.scriptOutput && x.name.toLowerCase() === n.toLowerCase());
        const at = old ? s.wb.sheets.indexOf(old) : -1;
        if (old) s.deleteSheet(old.id);
        const t = useStore.getState().createTableFromGrid(n, grid, formats);
        if (!t) return;
        useStore.getState().updateSheet(t.sheetId, x => ({ ...x, scriptOutput: true }), 'Python result');
        if (at >= 0) useStore.getState().moveSheet(t.sheetId, at);
      },
      alert: msg => useStore.getState().toast(msg, 'info'),
    });
    return null;
  } catch (e) {
    return (e as Error).message;
  } finally {
    // everything the script did is one undo step
    const now = useStore.getState();
    if (now.wb !== startWb) useStore.setState({ undoStack: [...startUndo, { wb: startWb, label: `Python ${name}` }], redoStack: [] });
    if (!now.wb.sheets.some(s => s.id === now.activeSheetId)) useStore.setState({ activeSheetId: startSheet });
  }
}
