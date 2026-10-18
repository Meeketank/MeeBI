// Phones and tablets have no keyboard shortcuts and no mouse drag, so the sheet gets a floating
// toolbar: jump to the first or last row, select a column or a block, edit, copy, paste and zoom.
// Each button sends the grid the same key a keyboard user would press, so it behaves exactly the same.

import { useEffect, useState, type ReactNode } from 'react';
import {
  ArrowDownToLine, ArrowLeftToLine, ArrowRightToLine, ArrowUpToLine, BoxSelect, ChevronDown, ChevronLeft, ChevronRight, ChevronUp,
  ChevronsDown, ChevronsUp, ClipboardPaste, Columns, Copy, CornerDownRight, Eraser, Hand, LocateFixed, Move, Pencil, Redo2, Rows,
  Scissors, Search, Sigma, Undo2, X, ZoomIn, ZoomOut, ArrowLeftRight, Table2,
} from 'lucide-react';
import { useStore } from '../../store/store';
import { useUi } from '../../store/ui';
import { useEdit } from './edit';
import { copyToSystem, pasteFromSystem } from './clipboard';
import { cx } from '../common';

// the grid that last had the keyboard (a split window has one per pane; a big table has its own)
let lastGrid: HTMLElement | null = null;
if (typeof document !== 'undefined') {
  document.addEventListener('focusin', e => {
    const t = e.target as HTMLElement;
    if (t?.matches?.('[data-grid-keys], [data-big-grid]')) lastGrid = t;
  });
}

function gridTarget(): HTMLElement | null {
  if (lastGrid?.isConnected) return lastGrid;
  return document.querySelector<HTMLElement>('[data-big-grid]') ?? document.querySelector<HTMLElement>('[data-grid-keys]');
}

/** Press a key on the sheet, as if typed on a keyboard. */
export function pressKey(key: string, mods: { ctrl?: boolean; shift?: boolean; alt?: boolean } = {}) {
  const el = gridTarget();
  if (!el) return;
  if (document.activeElement !== el) el.focus({ preventScroll: true });
  el.dispatchEvent(new KeyboardEvent('keydown', { key, ctrlKey: !!mods.ctrl, shiftKey: !!mods.shift, altKey: !!mods.alt, bubbles: true, cancelable: true }));
}

type Tab = 'move' | 'select' | 'edit';
interface Tool { label: string; icon: ReactNode; run: () => void; active?: boolean; wide?: boolean }

const SIDE_KEY = 'meebi.touchbar.side';

export function TouchToolbar() {
  const [open, setOpen] = useState(false);
  const [tab, setTab] = useState<Tab>('move');
  const [left, setLeft] = useState(() => { try { return localStorage.getItem(SIDE_KEY) === 'left'; } catch { return false; } });
  const editing = useEdit(s => s.active);
  const touchSelect = useUi(s => s.touchSelect);
  const zoom = useUi(s => s.zoom);
  // Select mode only makes sense while the toolbar is there to turn it off again
  useEffect(() => () => useUi.getState().setTouchSelect(false), []);
  if (editing) return null;

  const s = useStore.getState;
  const ui = useUi.getState;
  const flip = () => { const v = !left; setLeft(v); try { localStorage.setItem(SIDE_KEY, v ? 'left' : 'right'); } catch { /* not kept */ } };

  const tools: Record<Tab, { title: string; items: Tool[] }[]> = {
    move: [
      { title: 'Jump', items: [
        { label: 'First row', icon: <ArrowUpToLine />, run: () => pressKey('ArrowUp', { ctrl: true }) },
        { label: 'Last row', icon: <ArrowDownToLine />, run: () => pressKey('ArrowDown', { ctrl: true }) },
        { label: 'First column', icon: <ArrowLeftToLine />, run: () => pressKey('ArrowLeft', { ctrl: true }) },
        { label: 'Last column', icon: <ArrowRightToLine />, run: () => pressKey('ArrowRight', { ctrl: true }) },
        { label: 'Top (A1)', icon: <LocateFixed />, run: () => pressKey('Home', { ctrl: true }) },
        { label: 'Last cell', icon: <CornerDownRight />, run: () => pressKey('End', { ctrl: true }) },
        { label: 'Page up', icon: <ChevronsUp />, run: () => pressKey('PageUp') },
        { label: 'Page down', icon: <ChevronsDown />, run: () => pressKey('PageDown') },
      ] },
      { title: 'One cell', items: [
        { label: 'Left', icon: <ChevronLeft />, run: () => pressKey('ArrowLeft') },
        { label: 'Up', icon: <ChevronUp />, run: () => pressKey('ArrowUp') },
        { label: 'Down', icon: <ChevronDown />, run: () => pressKey('ArrowDown') },
        { label: 'Right', icon: <ChevronRight />, run: () => pressKey('ArrowRight') },
      ] },
    ],
    select: [
      { title: 'Finger drag', items: [
        { label: touchSelect ? 'Drag selects cells (on)' : 'Drag selects cells', icon: <Hand />, active: touchSelect, wide: true, run: () => ui().setTouchSelect(!touchSelect) },
      ] },
      { title: 'Select', items: [
        { label: 'Column', icon: <Columns />, run: () => pressKey(' ', { ctrl: true }) },
        { label: 'Row', icon: <Rows />, run: () => pressKey(' ', { shift: true }) },
        { label: 'Data block', icon: <Table2 />, run: () => pressKey('a', { ctrl: true }) },
        { label: 'To last row', icon: <ArrowDownToLine />, run: () => pressKey('ArrowDown', { ctrl: true, shift: true }) },
        { label: 'To last column', icon: <ArrowRightToLine />, run: () => pressKey('ArrowRight', { ctrl: true, shift: true }) },
        { label: 'One more down', icon: <ChevronDown />, run: () => pressKey('ArrowDown', { shift: true }) },
        { label: 'One more right', icon: <ChevronRight />, run: () => pressKey('ArrowRight', { shift: true }) },
        { label: 'Just this cell', icon: <BoxSelect />, run: () => pressKey('Backspace', { shift: true }) },
      ] },
    ],
    edit: [
      { title: 'Edit', items: [
        { label: 'Edit cell', icon: <Pencil />, run: () => pressKey('F2') },
        { label: 'Undo', icon: <Undo2 />, run: () => s().undo() },
        { label: 'Redo', icon: <Redo2 />, run: () => s().redo() },
        { label: 'Clear', icon: <Eraser />, run: () => pressKey('Delete') },
        { label: 'Copy', icon: <Copy />, run: () => { void copyToSystem(false); } },
        { label: 'Cut', icon: <Scissors />, run: () => { void copyToSystem(true); } },
        { label: 'Paste', icon: <ClipboardPaste />, run: () => { void pasteFromSystem('all'); } },
        { label: 'Fill down', icon: <ArrowDownToLine />, run: () => pressKey('d', { ctrl: true }) },
      ] },
      { title: 'More', items: [
        { label: 'AutoSum', icon: <Sigma />, run: () => window.dispatchEvent(new CustomEvent('meebi:autosum', { detail: 'SUM' })) },
        { label: 'Find', icon: <Search />, run: () => ui().open('find') },
        { label: 'Zoom out', icon: <ZoomOut />, run: () => ui().setZoom(zoom - 0.1) },
        { label: `Zoom in (${Math.round(zoom * 100)}%)`, icon: <ZoomIn />, run: () => ui().setZoom(zoom + 0.1) },
      ] },
    ],
  };

  const side = left ? 'left-3' : 'right-3';
  if (!open) {
    return (
      <button type="button" data-noselect="" aria-label="Touch tools: move, select and edit without a keyboard" title="Touch tools"
        onClick={() => setOpen(true)}
        className={cx('no-print absolute bottom-3 z-[30] flex h-12 items-center gap-1.5 rounded-full bg-blue-600 pl-3.5 pr-4 text-sm font-semibold text-white shadow-lg shadow-blue-900/25 active:scale-95', side)}>
        <Move className="h-5 w-5" />Tools
        {touchSelect && <span className="ml-1 rounded-full bg-white/25 px-1.5 text-[10px]">Select</span>}
      </button>
    );
  }
  return (
    <div data-noselect="" role="toolbar" aria-label="Touch tools"
      className={cx('no-print absolute bottom-3 z-[30] w-[min(360px,calc(100%-24px))] rounded-2xl border border-slate-200 bg-white/95 p-2 shadow-2xl shadow-slate-900/20 backdrop-blur', side)}
      onMouseDown={e => e.preventDefault()}>
      <div className="mb-1.5 flex items-center gap-1">
        {(['move', 'select', 'edit'] as Tab[]).map(t => (
          <button key={t} type="button" onClick={() => setTab(t)} aria-pressed={tab === t}
            className={cx('h-9 flex-1 rounded-lg text-sm font-semibold capitalize', tab === t ? 'bg-blue-600 text-white' : 'bg-slate-100 text-slate-700')}>{t}</button>
        ))}
        <button type="button" onClick={flip} aria-label="Move the toolbar to the other side" title="Other side" className="flex h-9 w-9 items-center justify-center rounded-lg text-slate-500 active:bg-slate-100"><ArrowLeftRight className="h-4 w-4" /></button>
        <button type="button" onClick={() => setOpen(false)} aria-label="Close touch tools" title="Close" className="flex h-9 w-9 items-center justify-center rounded-lg text-slate-500 active:bg-slate-100"><X className="h-5 w-5" /></button>
      </div>
      <div className="max-h-[42dvh] overflow-y-auto">
        {tools[tab].map(g => (
          <div key={g.title} className="mb-1">
            <div className="px-1 pb-0.5 pt-1 text-[10px] font-semibold uppercase tracking-wide text-slate-400">{g.title}</div>
            <div className="grid grid-cols-4 gap-1">
              {g.items.map(it => (
                <button key={it.label} type="button" onClick={it.run} aria-pressed={it.active}
                  className={cx('flex min-h-[52px] flex-col items-center justify-center gap-0.5 rounded-xl px-1 py-1.5 text-[11px] font-medium leading-tight [&>svg]:h-5 [&>svg]:w-5 active:scale-95',
                    it.wide && 'col-span-4 flex-row gap-2 text-sm',
                    it.active ? 'bg-blue-600 text-white' : 'bg-slate-50 text-slate-700 active:bg-blue-50')}>
                  {it.icon}<span className="text-center">{it.label}</span>
                </button>
              ))}
            </div>
          </div>
        ))}
      </div>
    </div>
  );
}
