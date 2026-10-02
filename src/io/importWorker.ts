// Reads a spreadsheet or CSV file away from the page, so opening a big file
// doesn't freeze scrolling and typing while it is parsed.

import { importFile } from './importer';

self.onmessage = async (e: MessageEvent<{ file: File; dateOrder: 'dmy' | 'mdy' | 'ymd' }>) => {
  try {
    const res = await importFile(e.data.file, e.data.dateOrder);
    (self as unknown as Worker).postMessage({ ok: true, res });
  } catch (err) {
    (self as unknown as Worker).postMessage({ ok: false, error: (err as Error).message });
  }
};
