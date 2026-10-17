// Reads a spreadsheet or CSV file away from the page, so opening a big file
// doesn't freeze scrolling and typing while it is parsed. Progress is posted
// back as it goes (at most a few times a second).

import { importFile } from './importer';

self.onmessage = async (e: MessageEvent<{ file: File; dateOrder: 'dmy' | 'mdy' | 'ymd' }>) => {
  const post = (m: unknown) => (self as unknown as Worker).postMessage(m);
  let last = 0;
  try {
    const res = await importFile(e.data.file, e.data.dateOrder, (done, stage) => {
      const now = Date.now();
      if (now - last < 80 && done < 0.99) return;
      last = now;
      post({ kind: 'progress', done, stage });
    });
    post({ kind: 'done', res });
  } catch (err) {
    post({ kind: 'error', error: (err as Error).message });
  }
};
