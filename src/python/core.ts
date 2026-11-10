// Runs a Python script in Pyodide against a snapshot of the workbook. Shared by
// the background worker (in the app) and the tests (in Node). The script talks
// to the `meebi` module (meebi.py); everything it changes comes back as a list
// of operations that the page applies in one undo step.

import type { PyodideInterface } from 'pyodide';
import MEEBI_PY from './meebi.py?raw';
import type { PyCellAnswer, PyCellValue } from '../engine/pyCells';
import { NO_MATPLOTLIB } from './messages';

export type PyCell = string | number | boolean | null | { $date: number } | { $error: string };

export interface PySnapshot {
  tables: { name: string; headers: string[]; types: string[]; cols: PyCell[][] }[];
  sheets: { name: string; values: PyCell[][]; formulas: Record<string, string> }[];
  active: string;
  sheetNames: string[];
  tableNames: string[];
}

export type PyOp =
  | { t: 'sheet'; sheet: string; fn: string; args: unknown[] }
  | { t: 'wb'; fn: string; args: unknown[] }
  | { t: 'setTable'; name: string; rows: PyCell[][] }
  | { t: 'alert'; message: string };

export interface PyRunResult {
  ok: boolean;
  output: string[];
  error?: string;
  ops: PyOp[];
  /** what the last line of the script evaluated to, as text (like a notebook cell) */
  result?: string;
  ms: number;
}

/** Packages the scripts can import: Python name → Pyodide package. */
export const PY_PACKAGES: Record<string, string> = { pandas: 'pandas', numpy: 'numpy', scipy: 'scipy', matplotlib: 'matplotlib', dateutil: 'python-dateutil', pytz: 'pytz', six: 'six' };

/** What a build without a package says, when a script needs it. */
export const missingMessage = (missing: string[]) =>
  `${missing.join(', ')} ${missing.length > 1 ? 'are' : 'is'} not included in this copy of MeeBI. Rebuild it with internet access once so the Python packages are bundled.`;

/** Packages a script needs: its imports, plus pandas when it reads tables as DataFrames. */
export function packagesFor(code: string): string[] {
  const out = new Set<string>();
  for (const m of code.matchAll(/^\s*(?:from\s+([A-Za-z_][\w]*)|import\s+([A-Za-z_][\w]*(?:\s*,\s*[A-Za-z_][\w]*)*))/gm)) {
    const names = (m[1] ?? m[2]).split(',').map(s => s.trim());
    for (const n of names) if (PY_PACKAGES[n]) out.add(PY_PACKAGES[n]);
  }
  if (/\bmeebi\.table\s*\(|\.to_frame\s*\(/.test(code)) out.add('pandas');
  return [...out];
}

/** Install the meebi module into a freshly loaded Pyodide. */
export function setupPyodide(py: PyodideInterface) {
  py.FS.mkdirTree('/meebi');
  py.FS.writeFile('/meebi/meebi.py', MEEBI_PY);
  py.runPython(`
import sys
if '/meebi' not in sys.path:
    sys.path.insert(0, '/meebi')
import meebi

def _meebi_show(v):
    if v is None:
        return None
    t = type(v).__name__
    if t in ('DataFrame', 'Series'):
        return v.to_string(max_rows=30, max_cols=12)
    return repr(v)
`);
}

/** "line 4: NameError: name 'df' is not defined" from a Python traceback. */
export function shortError(message: string): string {
  const lines = message.trim().split('\n');
  const last = lines[lines.length - 1]?.trim() ?? message;
  let line: string | undefined;
  for (const l of lines) { const m = /File "<exec>", line (\d+)/.exec(l); if (m) line = m[1]; }
  return line ? `Line ${line}: ${last}` : last;
}

export async function runInPyodide(py: PyodideInterface, code: string, snapshot: PySnapshot, opts: { available?: string[] } = {}): Promise<PyRunResult> {
  const t0 = Date.now();
  const output: string[] = [];
  py.setStdout({ batched: s => output.push(s) });
  py.setStderr({ batched: s => output.push(s) });
  const need = packagesFor(code);
  const missing = opts.available ? need.filter(p => !opts.available!.includes(p)) : [];
  if (missing.length) {
    return { ok: false, output, ops: [], ms: Date.now() - t0, error: missingMessage(missing) };
  }
  // a package file the build could not bundle fails here, not at import: say which one in plain words
  try {
    if (need.length) await py.loadPackage(need, { messageCallback: () => undefined, errorCallback: s => output.push(s) });
  } catch {
    return { ok: false, output, ops: [], ms: Date.now() - t0, error: missingMessage(need) };
  }
  const meebi = py.pyimport('meebi');
  const ns = py.globals.get('dict')();
  try {
    meebi._reset(JSON.stringify(snapshot));
    ns.set('meebi', meebi);
    ns.set('__name__', '__main__');
    const ret = await py.runPythonAsync(code, { globals: ns });
    const show = py.globals.get('_meebi_show');
    const text = show(ret);
    show.destroy?.();
    if (ret && typeof ret === 'object' && 'destroy' in ret) (ret as { destroy(): void }).destroy();
    const ops = JSON.parse(meebi._take_ops()) as PyOp[];
    return { ok: true, output, ops, result: text ?? undefined, ms: Date.now() - t0 };
  } catch (e) {
    return { ok: false, output, ops: [], error: moduleMessage(shortError((e as Error).message ?? String(e))), ms: Date.now() - t0 };
  } finally {
    ns.destroy();
    meebi.destroy();
  }
}

/** Load what a script needs; a message when this build lacks some of it. */
async function loadNeeded(py: PyodideInterface, need: string[], available: string[] | undefined, output: string[]): Promise<string | null> {
  const missing = available ? need.filter(p => !available.includes(p)) : [];
  if (missing.length) return missingMessage(missing);
  try {
    if (need.length) await py.loadPackage(need, { messageCallback: () => undefined, errorCallback: s => output.push(s) });
  } catch {
    return missingMessage(need);
  }
  return null;
}

/** "No module named 'matplotlib'" as the message a build without that package gives. */
export function moduleMessage(err: string): string {
  const m = /No module named '([\w.]+)'/.exec(err);
  const pkg = m && PY_PACKAGES[m[1].split('.')[0]];
  if (pkg) return missingMessage([pkg]);
  // a package Python in the browser does not have at all (sklearn, requests …)
  return m ? `${err}. Python here runs inside the browser and can import ${Object.keys(PY_PACKAGES).join(', ')} and Python's own modules, not packages installed on your computer.` : err;
}

/**
 * One =PY() cell: the code reads its ranges with xl(), and its last line is the
 * result, as one value or rows to spill (see meebi._cell_result).
 */
export async function runPyCellIn(
  py: PyodideInterface, code: string, inputs: Record<string, PyCellValue[][]>,
  opts: { available?: string[]; returnType?: 0 | 1 } = {},
): Promise<PyCellAnswer> {
  const output: string[] = [];
  py.setStdout({ batched: s => output.push(s) });
  py.setStderr({ batched: s => output.push(s) });
  const need = packagesFor(code);
  // xl() gives DataFrames when pandas is bundled
  if (/\bxl\s*\(/.test(code) && opts.available?.includes('pandas') && !need.includes('pandas')) need.push('pandas');
  const missing = await loadNeeded(py, need, opts.available, output);
  if (missing) return { ok: false, error: missing, output };
  const meebi = py.pyimport('meebi');
  const ns = py.globals.get('dict')();
  try {
    meebi._set_xl(JSON.stringify(inputs));
    meebi._reset(JSON.stringify({ tables: [], sheets: [], active: '', sheetNames: [], tableNames: [] }));
    ns.set('meebi', meebi);
    ns.set('xl', meebi.xl);
    ns.set('__name__', '__main__');
    const ret = await py.runPythonAsync(code, { globals: ns });
    const out = JSON.parse(meebi._cell_result(ret ?? undefined, opts.returnType ?? 1)) as { rows?: PyCellValue[][]; value?: PyCellValue };
    if (ret && typeof ret === 'object' && 'destroy' in ret) (ret as { destroy(): void }).destroy();
    return { ok: true, ...out, output };
  } catch (e) {
    return { ok: false, error: moduleMessage(shortError((e as Error).message ?? String(e))), output };
  } finally {
    ns.destroy();
    meebi.destroy();
  }
}

/** A Python visual's fields, column by column, as `dataset` gets them. */
export interface PyVisualData { headers: string[]; types: string[]; cols: PyCell[][] }

export interface PyVisualResult {
  ok: boolean;
  /** the figure as a PNG data URL */
  png?: string;
  error?: string;
  /** a package this build lacks (the visual says so plainly) */
  missing?: string;
  output: string[];
}


/**
 * A report's Python visual, as in Power BI: the fields come in as `dataset` (a
 * pandas DataFrame, or a dict of columns without pandas) and whatever the
 * script draws with matplotlib is shown as a picture.
 */
export async function runPyVisualIn(
  py: PyodideInterface, script: string, data: PyVisualData,
  opts: { available?: string[]; width?: number; height?: number } = {},
): Promise<PyVisualResult> {
  const output: string[] = [];
  py.setStdout({ batched: s => output.push(s) });
  py.setStderr({ batched: s => output.push(s) });
  if (opts.available && !opts.available.includes('matplotlib')) return { ok: false, missing: 'matplotlib', error: NO_MATPLOTLIB, output };
  const need = [...new Set(['matplotlib', ...packagesFor(script), ...(opts.available?.includes('pandas') ? ['pandas'] : [])])];
  const missing = await loadNeeded(py, need, opts.available, output);
  // the download itself failed (offline build, CDN error): matplotlib is what a visual can't do without
  if (missing) return { ok: false, missing: 'matplotlib', error: NO_MATPLOTLIB, output };
  try {
    py.runPython(`import os\nos.environ["MPLBACKEND"] = "Agg"\nimport matplotlib\nmatplotlib.use("Agg")`);
  } catch {
    return { ok: false, missing: 'matplotlib', error: NO_MATPLOTLIB, output };
  }
  const meebi = py.pyimport('meebi');
  const ns = py.globals.get('dict')();
  try {
    py.runPython('import matplotlib.pyplot as _plt\n_plt.close("all")');
    const ds = meebi._dataset(JSON.stringify(data));
    ns.set('dataset', ds);
    ds.destroy?.();
    ns.set('meebi', meebi);
    ns.set('__name__', '__main__');
    await py.runPythonAsync(script, { globals: ns });
    const png = meebi._figure_png(opts.width ?? 640, opts.height ?? 400) as string | undefined;
    if (!png) return { ok: false, error: 'The script drew nothing. Draw with matplotlib, e.g. dataset.plot(...) or plt.bar(...).', output };
    return { ok: true, png: `data:image/png;base64,${png}`, output };
  } catch (e) {
    const msg = moduleMessage(shortError((e as Error).message ?? String(e)));
    return { ok: false, error: msg, output, ...(/matplotlib/.test(msg) && /not included/.test(msg) ? { missing: 'matplotlib' } : {}) };
  } finally {
    ns.destroy();
    meebi.destroy();
  }
}
