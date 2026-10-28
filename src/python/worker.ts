// Python runs here, away from the page, so a long script never freezes the
// grid. Pyodide and its packages are loaded from the app's own files (bundled
// at build time), never from the internet. Scripts, =PY() cells and Python
// visuals take turns: one runs at a time.
//
// A script comes from a workbook, which may come from anyone, so before any Python runs the
// worker gives up what it doesn't need: web addresses other than MeeBI's own files, sockets,
// browser storage (other workbooks are kept there) and starting more workers. The page's
// Content Security Policy is a second layer behind this.

import type { PyodideInterface } from 'pyodide';
import { runInPyodide, runPyCellIn, runPyVisualIn, setupPyodide, type PySnapshot, type PyVisualData } from './core';
import type { PyCellValue } from '../engine/pyCells';

type Msg = {
  id: number; type: 'warm' | 'run' | 'cell' | 'visual'; base: string;
  code?: string; snapshot?: PySnapshot;
  inputs?: Record<string, PyCellValue[][]>; returnType?: 0 | 1;
  data?: PyVisualData; width?: number; height?: number;
};

/** Take away network, storage and worker access the Python worker does not need. */
function lockDown() {
  const g = self as unknown as Record<string, unknown>;
  const here = new URL(self.location.href);
  const own = (u: unknown) => {
    try {
      const href = typeof u === 'string' ? u : u instanceof URL ? u.href : (u as { url?: string })?.url ?? '';
      const url = new URL(href, here);
      return url.protocol === 'blob:' || url.protocol === 'data:' || (url.protocol === here.protocol && url.host === here.host);
    } catch { return false; }
  };
  const refused = () => new TypeError('Python in MeeBI can read MeeBI\'s own files only, not web addresses.');
  const realFetch = (g.fetch as typeof fetch).bind(self);
  const fetchOwn = (input: RequestInfo | URL, init?: RequestInit) => (own(input) ? realFetch(input, init) : Promise.reject(refused()));
  const RealXhr = g.XMLHttpRequest as typeof XMLHttpRequest | undefined;
  const XhrOwn = RealXhr && class extends RealXhr {
    open(method: string, url: string | URL, ...rest: unknown[]) {
      if (!own(url)) throw refused();
      return (super.open as (...a: unknown[]) => void)(method, url, ...rest);
    }
  };
  const replace: Record<string, unknown> = { fetch: fetchOwn, XMLHttpRequest: XhrOwn };
  for (const name of ['WebSocket', 'WebTransport', 'EventSource', 'Worker', 'SharedWorker', 'indexedDB', 'caches', 'BroadcastChannel', 'importScripts']) replace[name] = undefined;
  // on the global and on every prototype it inherits from, so the originals can't be fetched back
  for (let o: object | null = self; o && o !== Object.prototype; o = Object.getPrototypeOf(o)) {
    for (const [name, value] of Object.entries(replace)) {
      const d = Object.getOwnPropertyDescriptor(o, name);
      if (!d && o !== self) continue;
      try { Object.defineProperty(o, name, { value, writable: false, configurable: false, enumerable: false }); } catch { /* not configurable here: the CSP still applies */ }
    }
  }
}
lockDown();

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
