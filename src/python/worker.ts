// Python runs here, away from the page, so a long script never freezes the
// grid. Pyodide and its packages are loaded from the app's own files (bundled
// at build time), never from the internet.

import type { PyodideInterface } from 'pyodide';
import { runInPyodide, setupPyodide, type PySnapshot, type PyRunResult } from './core';

type Msg = { id: number; type: 'warm' | 'run'; base: string; code?: string; snapshot?: PySnapshot };

let ready: Promise<{ py: PyodideInterface; available: string[] }> | null = null;

async function load(base: string) {
  const mod = await import(/* @vite-ignore */ `${base}pyodide.mjs`) as typeof import('pyodide');
  const py = await mod.loadPyodide({ indexURL: base });
  setupPyodide(py);
  let available: string[] = [];
  try { available = ((await (await fetch(`${base}meebi-packages.json`)).json()) as { packages: string[] }).packages; } catch { /* no packages bundled */ }
  return { py, available };
}

const post = (m: { id: number } & Partial<PyRunResult> & { warm?: boolean }) => (self as unknown as Worker).postMessage(m);

self.onmessage = async (e: MessageEvent<Msg>) => {
  const { id, type, base, code, snapshot } = e.data;
  try {
    ready ??= load(base);
    const { py, available } = await ready;
    if (type === 'warm') { post({ id, ok: true, warm: true }); return; }
    post({ id, ...(await runInPyodide(py, code ?? '', snapshot!, { available })) });
  } catch (err) {
    if (type === 'warm' || !ready) ready = null;
    post({ id, ok: false, ops: [], output: [], ms: 0, error: `Python could not start: ${(err as Error).message}` });
  }
};
