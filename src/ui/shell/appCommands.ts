// What each of the app's own commands does, and the one key handler that runs them. The keys
// themselves live in shortcuts.ts, where people can change them.

import { useStore, type View } from '../../store/store';
import { useUi } from '../../store/ui';
import { hasReportContent, NO_REPORT_DATA } from '../../engine/workbook';
import { useEdit } from '../grid/edit';
import { isHighContrast, setHighContrast } from './a11y';
import { comboFromEvent, commandForCombo, keyCapture } from './shortcuts';
import { nextFrame } from './Loading';

const LOADING: Partial<Record<View, { title: string; stage: string }>> = {
  report: { title: 'Opening Analytics', stage: 'Initializing visual canvas, themes & analytical queries...' },
  consolidated: { title: 'Loading Consolidated Report', stage: 'Compiling schema, metrics, pivots & visual layouts...' },
  pivot: { title: 'Preparing Pivot Tables', stage: 'Calculating multi-dimensional row & column summaries...' },
  data: { title: 'Loading Data Model & Relationships', stage: 'Loading table schema, measures & relationships...' },
};

const VIEW_NAMES: Record<View, string> = { sheet: 'Sheets', data: 'Data model', pivot: 'Pivot tables', report: 'Analytics', consolidated: 'Consolidated report', code: 'Code studio' };

/** Say something to a screen reader without showing it. */
export function announce(text: string) {
  if (typeof document === 'undefined') return;
  let el = document.getElementById('meebi-announcer');
  if (!el) {
    el = document.createElement('div');
    el.id = 'meebi-announcer';
    el.setAttribute('role', 'status');
    el.setAttribute('aria-live', 'polite');
    el.className = 'sr-only';
    document.body.appendChild(el);
  }
  el.textContent = '';
  const box = el;
  window.setTimeout(() => { box.textContent = text; }, 30);
}

/** Switch views the way the views bar does: finish any cell edit, show progress for the heavy views, then say where you are. */
export async function switchView(target: View) {
  if (useEdit.getState().active) useEdit.getState().commit('none');
  useUi.getState().setPane(null);
  const s = useStore.getState();
  if (s.view === target) return;
  if (target === 'consolidated' && !hasReportContent(s.wb)) { s.toast(NO_REPORT_DATA, 'info'); return; }
  const load = LOADING[target];
  if (load) {
    useUi.getState().setLoading({ ...load, done: 0.35, note: 'Please wait while MeeBI prepares data and visual elements in the background.' });
    await nextFrame();
    await new Promise(r => setTimeout(r, 60));
    useStore.getState().setView(target);
    useUi.getState().setLoading({ title: load.title, stage: 'Rendering charts, filters & responsive layouts...', done: 0.9 });
    await nextFrame();
    await new Promise(r => setTimeout(r, 60));
    useUi.getState().setLoading(null);
  } else {
    useStore.getState().setView(target);
  }
  announce(`${VIEW_NAMES[target]} view`);
}

const shown = (el: HTMLElement | null): el is HTMLElement => !!el && (el.offsetParent !== null || el.getClientRects().length > 0);

/**
 * The areas F6 moves between, in screen order: the views bar, the top bar, the ribbon, the name box,
 * the sheet (or the view's main area) and the sheet tabs. Only the ones on screen count.
 */
export function areaStops(): HTMLElement[] {
  const q = <T extends HTMLElement>(sel: string) => document.querySelector<T>(sel);
  const grid = q('[data-big-grid="1"]') ?? q('[aria-label="Spreadsheet grid"]');
  const spots = [
    q('nav[aria-label="Views"] [aria-current="page"]') ?? q('nav[aria-label="Views"] button'),
    q('header[data-area="top"] button'),
    q('[role="tablist"][aria-label="Ribbon"] [aria-selected="true"]'),
    q('input[aria-label="Name box"]'),
    // the sheet's key catcher is a 1px box, so it is checked by being in the page rather than by size
    grid && document.contains(grid) ? grid : null,
    grid ? null : q('main#main'),
    q('[data-sheet-tab-active="1"]'),
  ];
  return spots.filter((x, i): x is HTMLElement => !!x && (i === 4 || shown(x)));
}

/** Excel's F6: move focus to the next (or previous) area of the screen. */
export function cycleAreas(back: boolean) {
  const spots = areaStops();
  if (!spots.length) return;
  const at = spots.findIndex(x => x === document.activeElement || x.contains(document.activeElement));
  const next = at < 0 ? (back ? spots.length - 1 : 0) : (at + (back ? -1 : 1) + spots.length) % spots.length;
  spots[next].focus();
}

/** What each command does. */
export const COMMAND_RUN: Record<string, () => void> = {
  palette: () => useUi.getState().open('palette'),
  ask: () => useUi.getState().open('ask'),
  'areas:next': () => cycleAreas(false),
  'areas:prev': () => cycleAreas(true),
  'view:sheet': () => void switchView('sheet'),
  'view:data': () => void switchView('data'),
  'view:pivot': () => void switchView('pivot'),
  'view:report': () => void switchView('report'),
  'view:consolidated': () => void switchView('consolidated'),
  'view:code': () => void switchView('code'),
  shortcuts: () => useUi.getState().open('shortcuts'),
  help: () => useUi.getState().open('help'),
  history: () => useUi.getState().open('history'),
  contrast: () => { const on = !isHighContrast(); setHighContrast(on); announce(`High contrast ${on ? 'on' : 'off'}`); },
};

/** Runs the command for a key press (capture phase, so it wins over the sheet). True when it ran one. */
export function handleAppKey(e: KeyboardEvent): boolean {
  if (keyCapture.active || e.repeat && !/^F\d/.test(e.key)) return false;
  const cmd = commandForCombo(comboFromEvent(e));
  if (!cmd) return false;
  const run = COMMAND_RUN[cmd.id];
  if (!run) return false;
  // the workbook commands need a workbook; a dialog keeps the keys unless the command is meant to work over it
  if (!useStore.getState().started && cmd.id !== 'shortcuts' && cmd.id !== 'contrast' && cmd.id !== 'help') return false;
  if (!cmd.overDialogs && document.querySelector('[aria-modal="true"]')) return false;
  e.preventDefault();
  e.stopPropagation();
  run();
  return true;
}
