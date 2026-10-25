// Excel's keys that act on the app rather than on the cells: the ribbon's Alt key tips, function keys
// that open dialogs, zoom, full screen and workbook statistics. A sheet, an imported file and a big
// table all call this first, so the same key does the same thing everywhere.

import { useStore } from '../../store/store';
import { useUi } from '../../store/ui';

/** Alt + letter opens the ribbon tab Excel opens with that key tip. */
const KEY_TIPS: Record<string, string> = { h: 'Home', n: 'Insert', p: 'Page Layout', m: 'Formulas', a: 'Data', r: 'Review', w: 'View', l: 'Developer', y: 'Auto' };

const ribbon = (detail: { tab?: string; toggle?: boolean; focus?: boolean }) => window.dispatchEvent(new CustomEvent('meebi:ribbon', { detail }));

/** Excel's F6: move between the sheet, the formula bar, the ribbon and the sheet tabs. */
function cyclePanes(back: boolean) {
  const spots = [
    document.querySelector<HTMLElement>('[aria-label="Spreadsheet grid"]') ?? document.querySelector<HTMLElement>('[data-big-grid="1"]'),
    document.querySelector<HTMLElement>('[aria-label="Formula bar"]'),
    document.querySelector<HTMLElement>('[role="tablist"][aria-label="Ribbon"] [aria-selected="true"]'),
    document.querySelector<HTMLElement>('[data-sheet-tab-active="1"]'),
  ].filter((x): x is HTMLElement => !!x);
  if (!spots.length) return;
  const at = spots.findIndex(x => x === document.activeElement || x.contains(document.activeElement));
  spots[(at + (back ? -1 : 1) + spots.length) % spots.length].focus();
}

function workbookStatistics() {
  const s = useStore.getState();
  const sh = s.wb.sheets.find(x => x.id === s.activeSheetId);
  let cells = 0, formulas = 0;
  for (const row of sh?.rows ?? []) for (const v of row ?? []) { if (v === null || v === undefined || v === '') continue; cells++; if (typeof v === 'string' && v.startsWith('=')) formulas++; }
  const big = s.wb.tables.find(t => t.sheetId === sh?.id && t.big);
  const tables = s.wb.tables.length, charts = s.wb.sheets.reduce((n, x) => n + (x.charts?.length ?? 0), 0);
  const parts = [
    `${s.wb.sheets.length} sheet${s.wb.sheets.length === 1 ? '' : 's'}`,
    big ? `this sheet: ${big.big!.rows.toLocaleString()} rows × ${big.big!.columns.length} columns` : `this sheet: ${cells.toLocaleString()} cells with data, ${formulas.toLocaleString()} formulas`,
    `${tables} table${tables === 1 ? '' : 's'}`, `${charts} chart${charts === 1 ? '' : 's'}`,
    `${(s.wb.names ?? []).length} names`, `${s.wb.measures?.length ?? 0} measures`,
  ];
  s.toast(`Workbook statistics: ${parts.join(', ')}.`, 'info');
}

/**
 * Where the pointer is over a sheet's cells. While it is, Ctrl+wheel, a touchpad pinch and Ctrl+= / Ctrl+-
 * zoom the sheet toward the cell under the pointer; anywhere else they zoom the whole page, as the browser does.
 */
export const sheetPointer: { over: boolean; x: number; y: number; zoomAt: ((z: number, x: number, y: number) => void) | null } = { over: false, x: 0, y: 0, zoomAt: null };

/** Ctrl+wheel or pinch over the cells: one notch of a mouse wheel is 10%, a pinch follows the fingers. */
export function wheelZoom(e: WheelEvent): boolean {
  if (!(e.ctrlKey || e.metaKey) || !sheetPointer.zoomAt) return false;
  e.preventDefault();
  const z = useUi.getState().zoom;
  const notch = e.deltaMode !== 0 || Math.abs(e.deltaY) >= 50;
  const next = notch ? z + (e.deltaY < 0 ? 0.1 : -0.1) : z * Math.exp(-e.deltaY * 0.01);
  sheetPointer.zoomAt(next, e.clientX, e.clientY);
  return true;
}

/** Handles the key when it is one of the app-wide shortcuts; true means it was used. */
export function appShortcut(e: { key: string; code?: string; ctrlKey: boolean; metaKey: boolean; shiftKey: boolean; altKey: boolean; preventDefault(): void }): boolean {
  const ctrl = e.ctrlKey || e.metaKey, k = e.key, lk = k.toLowerCase();
  const ui = useUi.getState(), st = useStore.getState();
  const done = (fn: () => void) => { e.preventDefault(); fn(); return true; };
  // the ribbon
  if (e.altKey && !ctrl && !e.shiftKey && KEY_TIPS[lk]) return done(() => ribbon({ tab: KEY_TIPS[lk], focus: true }));
  if (e.altKey && !ctrl && (lk === 'q' || lk === 'f' || k === '/')) return done(() => ui.open('palette'));
  if (k === 'F1' && ctrl && e.shiftKey) return done(() => { if (document.fullscreenElement) void document.exitFullscreen(); else void document.documentElement.requestFullscreen?.().catch(() => {}); });
  if (k === 'F1' && ctrl) return done(() => ribbon({ toggle: true }));
  if (k === 'F1' && e.altKey && e.shiftKey) return done(() => st.addSheet());
  if (k === 'F10' && !e.shiftKey && !ctrl) return done(() => ribbon({ focus: true }));
  if (k === 'F6' && !ctrl) return done(() => cyclePanes(e.shiftKey));
  // function keys that open dialogs
  if (k === 'F3' && e.shiftKey && !ctrl) return done(() => ui.open('insertFunction'));
  if (k === 'F3') return done(() => ui.open('nameManager'));
  if (k === 'F5' && !ctrl && !e.altKey && !e.shiftKey) return done(() => ui.open('goTo'));
  if (k === 'F5' && (e.altKey || ctrl)) return done(() => { void import('../data/queryRuntime').then(m => m.refreshAll()).then(() => st.toast('Refreshed every query and linked table.', 'success')); });
  if (k === 'F7' && !ctrl) return done(() => ui.open('doctor'));
  if (k === 'F12' && !ctrl && !e.altKey) return done(() => window.dispatchEvent(new CustomEvent('meebi:save')));
  if (k === 'F12' && ctrl) return done(() => window.dispatchEvent(new CustomEvent('meebi:open')));
  if (k === 'F12' && e.altKey) return done(() => ui.open('powerQuery'));
  if ((k === 'F8' || k === 'F11') && e.altKey) return done(() => ui.open('macros'));
  if (e.altKey && !ctrl && k === "'") return done(() => ui.open('formatCells'));
  if (ctrl && e.shiftKey && (lk === 'f' || lk === 'p')) return done(() => ui.open('formatCells'));
  if (ctrl && e.shiftKey && lk === 'g') return done(workbookStatistics);
  if (ctrl && !e.shiftKey && !e.altKey && lk === 'q') return done(() => ui.open('recommend'));
  // zoom the sheet toward the pointer: Ctrl+= and Ctrl+- while the pointer is over the cells (elsewhere the
  // browser zooms the page), and Ctrl+Alt+= / Ctrl+Alt+- anywhere. Ctrl++ inserts cells, Ctrl+numpad- deletes them.
  const zoomBy = (d: number) => done(() => {
    const p = sheetPointer;
    if (p.zoomAt && p.over) p.zoomAt(ui.zoom + d, p.x, p.y); else ui.setZoom(ui.zoom + d);
  });
  const numpad = !!e.code?.startsWith('Numpad');
  if (ctrl && e.altKey && (k === '=' || k === '+' || k === 'Add')) return zoomBy(0.1);
  if (ctrl && e.altKey && (k === '-' || k === '_' || k === 'Subtract')) return zoomBy(-0.1);
  if (ctrl && !e.altKey && !e.shiftKey && !numpad && sheetPointer.over && sheetPointer.zoomAt && (k === '=' || k === '-')) return zoomBy(k === '=' ? 0.1 : -0.1);
  if (ctrl && !e.shiftKey && (k === '0' || k === 'Numpad0')) return done(() => ui.setZoom(1));
  return false;
}
