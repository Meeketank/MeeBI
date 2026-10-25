// Python runs here, away from the page, so a long script never freezes the
// grid. Pyodide and its packages are loaded from the app's own files (bundled
// at build time), never from the internet. Scripts, =PY() cells and Python
// visuals take turns: one runs at a time.

import type { PyodideInterface } from 'pyodide';
import { runInPyodide, runPyCellIn, runPyVisualIn, setupPyodide, type PySnapshot, type PyVisualData } from './core';
import type { PyCellValue } from '../engine/pyCells';

type Msg = {
  id: number; type: 'warm' | 'run' | 'cell' | 'visual'; base: string;
  code?: string; snapshot?: PySnapshot;
  inputs?: Record<string, PyCellValue[][]>; returnType?: 0 | 1;
  data?: PyVisualData; width?: number; height?: number;
};

let ready: Promise<{ py: PyodideInterface; available: string[] }> | null = null;
let queue: Promise<unknown> = Promise.resolve();

async function load(base: string) {
  const mod = await import(/* @vite-ignore */ `${base}pyodide.mjs`) as typeof import('pyodide');
  const py = await mod.loadPyodide({ indexURL: base });
  setupPyodide(py);
  let available: string[] = [];
  try { available = ((await (await fetch(`${base}meebi-packages.json`)).json()) as { packages: string[] }).packages; } catch { /* no packages bundled */ }
  return { py, available };
}

const post = (m: { id: number; [k: string]: unknown }) => (self as unknown as Worker).postMessage(m);

async function handle({ id, type, base, code, snapshot, inputs, returnType, data, width, height }: Msg) {
  try {
    ready ??= load(base);
    const { py, available } = await ready;
    if (type === 'warm') { post({ id, ok: true, warm: true }); return; }
    if (type === 'cell') { post({ id, ...(await runPyCellIn(py, code ?? '', inputs ?? {}, { available, returnType })) }); return; }
    if (type === 'visual') { post({ id, ...(await runPyVisualIn(py, code ?? '', data!, { available, width, height })) }); return; }
    post({ id, ...(await runInPyodide(py, code ?? '', snapshot!, { available })) });
  } catch (err) {
    if (type === 'warm' || !ready) ready = null;
    post({ id, ok: false, ops: [], output: [], ms: 0, error: `Python could not start: ${(err as Error).message}` });
  }
}

self.onmessage = (e: MessageEvent<Msg>) => {
  queue = queue.then(() => handle(e.data));
};
