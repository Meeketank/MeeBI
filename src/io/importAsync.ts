// Opening a file: parse in a background worker when the browser has one, on the
// page otherwise (or if the worker can't start, e.g. a locked-down desktop build).
// The worker reports how far it has got, so a big file shows real progress.

import { importFile, type ImportResult } from './importer';
import type { Progress } from './fastXlsx';

type Msg = { kind: 'progress'; done: number; stage: string } | { kind: 'done'; res: ImportResult } | { kind: 'error'; error: string };

export async function importFileInBackground(file: File, dateOrder: 'dmy' | 'mdy' | 'ymd', progress: Progress = () => undefined): Promise<ImportResult> {
  if (typeof Worker === 'undefined' || file.size < 200_000) return importFile(file, dateOrder, progress);
  let worker: Worker;
  try { worker = new Worker(new URL('./importWorker.ts', import.meta.url), { type: 'module' }); }
  catch { return importFile(file, dateOrder, progress); }
  let started = false;
  try {
    const out = await new Promise<{ ok: true; res: ImportResult } | { ok: false; error: string } | null>(resolve => {
      worker.onmessage = (e: MessageEvent<Msg>) => {
        const m = e.data;
        if (m.kind === 'progress') { started = true; progress(m.done, m.stage); }
        else if (m.kind === 'done') resolve({ ok: true, res: m.res });
        else resolve({ ok: false, error: m.error });
      };
      worker.onerror = e => { e.preventDefault(); resolve(null); };
      worker.postMessage({ file, dateOrder });
    });
    if (!out) {
      // the worker never started: read it here instead. A worker that died part way (usually out of
      // memory) would only freeze the page if tried again here, so that is reported instead.
      if (started) throw new Error('the browser ran out of memory while reading it. Close other tabs and try again, or open it in Big data (Data > Get data) to query it without loading every row');
      return importFile(file, dateOrder, progress);
    }
    if (!out.ok) throw new Error(out.error);
    return out.res;
  } finally { worker.terminate(); }
}
