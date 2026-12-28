import './handoff';
import React from 'react';
import ReactDOM from 'react-dom/client';
import App from './App';
import 'react-grid-layout/css/styles.css';
import 'react-resizable/css/styles.css';
import '@fontsource-variable/inter';
import '@fontsource/jetbrains-mono/400.css';
import '@fontsource/jetbrains-mono/500.css';
import './index.css';
import { useStore } from './store/store';
import { useUi } from './store/ui';
import { initPlatform } from './desktop';
import { loadDictionary } from './engine/english';
import { loadLexicon } from './engine/dictionary';
import { installLongPress, isTouchDevice } from './ui/longPress';
import { installCalmScroll } from './ui/touchPan';
import { initAppearance } from './ui/shell/appearance';

// test hook: lets automated browser checks inspect state (development builds only)
if (import.meta.env.DEV) Object.assign(window, { __meebi: { store: useStore, ui: useUi } });

// opened from MeeForms "Start a business": a blank sales book in the business colours
void Promise.all([import('./engine/kit'), import('./engine/kitWorkbook')]).then(([k, w]) => { const kit = k.kitFromHash(location.hash); if (kit) { useStore.getState().openWorkbook(w.kitWorkbook(kit)); history.replaceState(null, '', location.pathname + location.search); } }).catch(() => { /* never blocks start-up */ });

// light or dark, accent and density, painted before the first frame
initAppearance();
initPlatform();
// a Google Drive invite link (?drive=<file id>) waits on the start screen until the person signs in
void import('./store/drive').then(m => { m.readInviteFromUrl(); m.resumeDriveSession(); }).catch(() => { /* never blocks start-up */ });
// the MeeBuilds account (one sign-in for every MeeBuilds Application): picks up an earlier sign-in; loads nothing for someone who never signed in
void import('./cloud/account/account').then(m => m.account.start()).catch(() => { /* never blocks start-up */ });
// plug-ins installed in this browser: their functions, models and visuals
void import('./store/plugins').then(m => m.usePlugins.getState().boot()).catch(() => { /* a broken plug-in list never stops the app */ });
// department add-ons this person installed: only theirs are downloaded and run
void import('./store/addons').then(m => m.useAddons.getState().boot()).catch(() => { /* never blocks start-up */ });
// iPhone and iPad have no right click: a finger held on something opens its menu instead
installLongPress();
// phones and tablets: every scrolling area follows the finger with a short, calm glide (see touchPan.ts)
if (isTouchDevice()) installCalmScroll();

// background work that fails (a query, a file read, a lazy-loaded part) says so once instead of failing silently
let lastErr = '', lastAt = 0;
const report = (msg: string) => {
  if (!msg || /abort|ResizeObserver loop/i.test(msg)) return;
  // after a new version is published, an open tab asks for old file names: load the new version once
  if (/dynamically imported module|Importing a module script failed|Loading chunk/i.test(msg)) {
    try { if (!sessionStorage.getItem('meebi:reloaded')) { sessionStorage.setItem('meebi:reloaded', '1'); location.reload(); return; } } catch { /* storage blocked */ }
  }
  const now = Date.now();
  if (msg === lastErr && now - lastAt < 10_000) return;
  lastErr = msg; lastAt = now;
  if (useStore.getState().started) useStore.getState().toast(`Something went wrong: ${msg.slice(0, 160)}`, 'error');
};
window.addEventListener('unhandledrejection', e => { const r = e.reason as { message?: string } | string | undefined; report(typeof r === 'string' ? r : r?.message ?? ''); });
window.addEventListener('error', e => report(e.message ?? ''));
// iPhone and iPad: a pinch never zooms the whole app (it slid the screen up and down); the sheet
// zooms itself with two fingers and the report has its own fit and zoom buttons
document.addEventListener('gesturestart', e => e.preventDefault());
// Ctrl+wheel (also a trackpad pinch) never zooms the whole page: the sheet, the report and the model diagram zoom themselves; Ctrl and + / - still zoom the browser from the keyboard
document.addEventListener('wheel', e => { if (e.ctrlKey) e.preventDefault(); }, { passive: false });

// iPhone and iPad Safari zoom the page when a field under 16px is tapped: keep the zoom lock there only; everywhere else pinch zoom stays on (index.html has no inline script for this: the CSP allows exactly one)
if (/iP(hone|ad|od)/.test(navigator.userAgent) || (/Mac/.test(navigator.platform) && navigator.maxTouchPoints > 1)) {
  const vp = document.querySelector('meta[name=viewport]');
  if (vp && !vp.getAttribute('content')?.includes('maximum-scale')) vp.setAttribute('content', `${vp.getAttribute('content')}, maximum-scale=1.0`);
}

// the full English dictionary loads in the background once the first screen is up
setTimeout(() => { void loadDictionary(); void loadLexicon(); }, 1500);

ReactDOM.createRoot(document.getElementById('root')!).render(
  <React.StrictMode>
    <App />
  </React.StrictMode>
);
