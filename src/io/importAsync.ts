// Opening a file: parse in a background worker when the browser has one, on the
// page otherwise (or if the worker can't start, e.g. a locked-down desktop build).

import { importFile, type ImportResult } from './importer';

export async function importFileInBackground(file: File, dateOrder: 'dmy' | 'mdy' | 'ymd'): Promise<ImportResult> {
  if (typeof Worker === 'undefined' || file.size < 200_000) return importFile(file, dateOrder);
  let worker: Worker;
  try { worker = new Worker(new URL('./importWorker.ts', import.meta.url), { type: 'module' }); }
  catch { return importFile(file, dateOrder); }
  try {
    const out = await new Promise<{ ok: true; res: ImportResult } | { ok: false; error: string } | null>(resolve => {
      worker.onmessage = e => resolve(e.data);
      worker.onerror = e => { e.preventDefault(); resolve(null); };
      worker.postMessage({ file, dateOrder });
    });
    if (!out) return importFile(file, dateOrder);   // the worker failed to load: read it here instead
    if (!out.ok) throw new Error(out.error);
    return out.res;
  } finally { worker.terminate(); }
}
