// Runs a Python script in Pyodide against a snapshot of the workbook. Shared by
// the background worker (in the app) and the tests (in Node). The script talks
// to the `meebi` module (meebi.py); everything it changes comes back as a list
// of operations that the page applies in one undo step.

import type { PyodideInterface } from 'pyodide';
import MEEBI_PY from './meebi.py?raw';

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
export const PY_PACKAGES: Record<string, string> = { pandas: 'pandas', numpy: 'numpy', scipy: 'scipy', dateutil: 'python-dateutil', pytz: 'pytz', six: 'six' };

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
    return { ok: false, output, ops: [], ms: Date.now() - t0, error: `${missing.join(', ')} ${missing.length > 1 ? 'are' : 'is'} not included in this copy of MeeBI. Rebuild it with internet access once so the Python packages are bundled.` };
  }
  if (need.length) await py.loadPackage(need, { messageCallback: () => undefined, errorCallback: s => output.push(s) });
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
    return { ok: false, output, ops: [], error: shortError((e as Error).message ?? String(e)), ms: Date.now() - t0 };
  } finally {
    ns.destroy();
    meebi.destroy();
  }
}
