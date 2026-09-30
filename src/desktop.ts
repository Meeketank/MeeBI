// Connects the web app to its surroundings: the Windows/macOS desktop shell
// (native menu, files opened from Explorer) and, in a browser, the installable
// web app (service worker for offline use, files opened via "Open with").

import { useStore, type View } from './store/store';
import { useUi } from './store/ui';
import { openFile, openAnyFile, openSample, saveWorkbookFile, exportXlsxFile, exportCsvFile, importIntoWorkbook } from './ui/shell/fileActions';

interface DesktopBridge {
  platform: string;
  onMenu(cb: (action: string) => void): () => void;
  onOpenFile(cb: (name: string, data: Uint8Array<ArrayBuffer>) => void): () => void;
}

declare global {
  interface Window {
    meebiDesktop?: DesktopBridge;
    launchQueue?: { setConsumer(cb: (p: { files: { getFile(): Promise<File> }[] }) => void): void };
  }
}

export const isDesktop = () => !!window.meebiDesktop;

function runMenu(action: string) {
  const s = useStore.getState();
  const ui = useUi.getState();
  if (action.startsWith('view:')) { if (s.started) s.setView(action.slice(5) as View); return; }
  switch (action) {
    case 'new': s.newWorkbook(); break;
    case 'open': openAnyFile(); break;
    case 'sample': openSample(); break;
    case 'save': if (s.started) saveWorkbookFile(); break;
    case 'export-xlsx': if (s.started) exportXlsxFile(); break;
    case 'export-csv': if (s.started) exportCsvFile(); break;
    case 'import': if (s.started) importIntoWorkbook(); else openAnyFile(); break;
    case 'print': if (s.started && s.view === 'sheet') ui.open('print'); else window.print(); break;
    case 'versions': if (s.started) ui.open('versions'); break;
    case 'home': s.closeWorkbook(); break;
    case 'undo': s.undo(); break;
    case 'redo': s.redo(); break;
    case 'find': if (s.started) { s.setView('sheet'); ui.open('find'); } break;
    case 'replace': if (s.started) { s.setView('sheet'); ui.open('replace'); } break;
    case 'shortcuts': ui.open('shortcuts'); break;
    case 'ask': if (s.started) ui.open('ask'); break;
  }
}

export function initPlatform() {
  const d = window.meebiDesktop;
  if (d) {
    document.documentElement.dataset.desktop = d.platform;
    d.onMenu(runMenu);
    d.onOpenFile((name, data) => openFile(new File([new Uint8Array(data)], name)));
    return;
  }
  // installed web app: offline cache + "Open with MeeBI"
  if ('serviceWorker' in navigator && import.meta.env.PROD && location.protocol === 'https:') {
    navigator.serviceWorker.register('./sw.js').catch(() => undefined);
  }
  window.launchQueue?.setConsumer(async p => { const f = await p.files[0]?.getFile(); if (f) openFile(f); });
}
