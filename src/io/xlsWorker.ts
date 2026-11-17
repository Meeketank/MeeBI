// Writes an Excel 97-2003 (.xls) file off the page's thread: the .xls writer takes about a
// second per 2,000 rows, which held the whole tab ("Page unresponsive") on a big sheet.
/// <reference lib="webworker" />
// xlsx is imported up front, not with import(): a worker that splits into chunks can't be built
// in the worker format the website uses, and the Vercel build stops on it.
import * as XLSX from 'xlsx';

self.onmessage = async (e: MessageEvent<{ book: unknown }>) => {
  try {
    const out = new Uint8Array(XLSX.write(e.data.book as never, { type: 'array', bookType: 'biff8' }) as ArrayBuffer);
    (self as unknown as Worker).postMessage({ ok: true, out }, [out.buffer]);
  } catch (err) {
    (self as unknown as Worker).postMessage({ ok: false, error: (err as Error).message });
  }
};
