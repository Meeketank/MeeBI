// Connects the web app to its surroundings: the Windows desktop app (files opened from Explorer
// or the jump list, native Save As, silent updates, saving before the window closes) and, in a
// browser, the installable web app (service worker for offline use, files opened via "Open with").
//
// The desktop app is a native program (Tauri) that shows this same interface in Windows' built-in
// WebView2. Its code is in src-tauri/. Nothing here runs on the website: the desktop pieces are
// loaded only when the page is inside the app.

import { useStore, type View } from './store/store';
import { useUi } from './store/ui';
import { setNativeSave } from './io/exporter';
import { openFile, openAnyFile, openSample, saveWorkbookFile, exportXlsxFile, exportCsvFile, importIntoWorkbook } from './ui/shell/fileActions';
import type { NativeGoogle, TokenResponse } from './cloud/google/auth';

export interface DesktopBridge {
  platform: string;
  version: string;
  /** Native Save As; resolves to where the file went, or null when the user cancelled. */
  saveFile(blob: Blob, name: string): Promise<string | null>;
  /**
   * Calls a native command of the desktop app (see src-tauri/src/native.rs). This is how features
   * that need more than the page can do, such as database drivers, reach the app.
   */
  invoke<T>(command: string, args?: Record<string, unknown>): Promise<T>;
}

declare global {
  interface Window {
    __TAURI_INTERNALS__?: unknown;
    launchQueue?: { setConsumer(cb: (p: { files: { getFile(): Promise<File> }[] }) => void): void };
  }
}

let bridge: DesktopBridge | null = null;

/** True inside the desktop app (from the very first moment, before it has finished connecting). */
export const isDesktop = () => typeof window !== 'undefined' && Boolean(
  ('__TAURI__' in window) ||
  ('__TAURI_INTERNALS__' in window) ||
  ('__TAURI_METADATA__' in window) ||
  (typeof navigator !== 'undefined' && navigator.userAgent && navigator.userAgent.includes('Tauri'))
);
/** The desktop app's native features, or null on the website. */
export const desktop = () => bridge;

function runMenu(action: string) {
  const s = useStore.getState();
  const ui = useUi.getState();
  if (action.startsWith('view:')) { if (s.started) s.setView(action.slice(5) as View); return; }
  switch (action) {
    case 'new': s.newWorkbook(); break;
    case 'open': void openNative(); break;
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

const baseName = (path: string) => path.split(/[\\/]/).pop() || path;

async function openPath(path: string) {
  try {
    const data = await bridge!.invoke<ArrayBuffer>('read_file', { path });
    await openFile(new File([data], baseName(path)));
  } catch (e) {
    useStore.getState().toast(String((e as Error)?.message ?? e), 'error');
  }
}

/** The Windows Open dialog (used by the jump list, where a browser file picker can't open). */
async function openNative() {
  const path = await bridge?.invoke<string | null>('pick_file');
  if (path) await openPath(path);
}

async function connectDesktop() {
  const [{ invoke }, { listen }] = await Promise.all([import('@tauri-apps/api/core'), import('@tauri-apps/api/event')]);
  const version = await invoke<string>('app_version').catch(() => '');
  bridge = {
    platform: 'windows',
    version,
    invoke: (command, args) => invoke(command, args),
    saveFile: async (blob, name) => invoke<string | null>('save_file', new Uint8Array(await blob.arrayBuffer()), { headers: { 'x-file-name': encodeURIComponent(name) } }),
  };
  document.documentElement.dataset.desktop = bridge.platform;
  // features look for optional native helpers on window.meebiDesktop (for example `db` for the
  // database connectors, see docs/desktop-data-bridge.md); they appear here as the app gains them
  (window as unknown as Record<string, unknown>).meebiDesktop = bridge;
  // databases, plain HTTP and folders for Get data (src-tauri/src/data/)
  const { dataBridges } = await import('./io/desktopData');
  Object.assign(bridge, await dataBridges((command, args) => invoke(command, args)));

  // Google Drive: sign-in through the web browser, kept in Windows Credential Manager, so the Drive
  // workbooks saved on the website list and sync here too (src-tauri/src/google.rs)
  const info = await invoke<{ google?: string | null }>('native_info').catch(() => null);
  if (info?.google) {
    const google: NativeGoogle = {
      clientId: info.google,
      signIn: loginHint => invoke<TokenResponse>('google_sign_in', { loginHint: loginHint ?? null }),
      refresh: () => invoke<TokenResponse | null>('google_refresh'),
      signOut: () => invoke<void>('google_sign_out'),
    };
    Object.assign(bridge, { google });
    void import('./store/drive').then(m => m.desktopGoogleReady()).catch(() => undefined);
  }

  // exports (Excel, CSV, Power BI, images) open the native Save As dialog
  setNativeSave((blob, name) => {
    bridge!.saveFile(blob, name)
      .then(where => { if (where) useStore.getState().toast(`Saved ${baseName(where)}.`, 'success'); })
      .catch(e => useStore.getState().toast(`Couldn't save ${name}: ${(e as Error)?.message ?? e}`, 'error'));
  });

  // the browser's own right-click menu (Back, Refresh, Save page) has no place in an app; text
  // boxes keep theirs for cut, copy and paste, and MeeBI's own menus are unaffected
  window.addEventListener('contextmenu', e => {
    const t = e.target as HTMLElement | null;
    if (!t?.closest('input, textarea, [contenteditable="true"]')) e.preventDefault();
  });
  // files dropped on the window open like they do on the website; never navigate away
  window.addEventListener('dragover', e => e.preventDefault());
  window.addEventListener('drop', e => e.preventDefault());

  await listen<string>('meebi:menu', e => runMenu(e.payload));
  await listen<string>('meebi:open-path', e => { void openPath(e.payload); });
  await listen<{ version: string }>('meebi:update-ready', e => {
    useStore.getState().toast(`MeeBI ${e.payload.version} is ready. It installs by itself when you close MeeBI.`, 'info', {
      label: 'Restart now',
      run: () => { void useStore.getState().flushSave().then(() => invoke('install_update_now'), (e: Error) => useStore.getState().toast(`${e.message} Restarting now would lose them, so MeeBI stays open. Save a copy first.`, 'error')); },
    });
  });
  // closing: finish writing the autosave first, then let the window go
  await listen('meebi:closing', () => {
    // a failed save keeps the window open (with a way to close anyway), so unsaved work is not lost silently
    void useStore.getState().flushSave().then(() => invoke('close_now'), (e: Error) => useStore.getState().toast(`${e.message} Closing now would lose them.`, 'error', { label: 'Close anyway', run: () => { void invoke('close_now'); } }, 30_000));
  });

  const pending = await invoke<{ files: string[]; actions: string[] }>('page_ready');
  for (const a of pending.actions) runMenu(a);
  for (const f of pending.files) await openPath(f);
}

export function initPlatform() {
  if (isDesktop()) {
    connectDesktop().catch(e => console.error('MeeBI desktop:', e));
    return;
  }
  // installed web app: offline cache + "Open with MeeBI"
  if ('serviceWorker' in navigator && import.meta.env.PROD && location.protocol === 'https:') {
    navigator.serviceWorker.register('./sw.js').catch(() => undefined);
  }
  window.launchQueue?.setConsumer(async p => { const f = await p.files[0]?.getFile(); if (f) openFile(f); });
}
