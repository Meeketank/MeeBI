import { useEffect, useMemo, useRef, useState } from 'react';
import { askConfirm } from '../ask';
import { Plus, ZoomIn, ZoomOut, List, Eye, EyeOff, Calculator, Check, RotateCcw, LayoutGrid, FileText, Copy, Palette, ChevronLeft, ChevronRight, Trash2, Square, CheckSquare, ListChecks } from 'lucide-react';
import { useStore } from '../../store/store';
import { useUi } from '../../store/ui';
import { ContextMenu, cx, ColorGrid, Popover, useIsMobile, type AnchorRect, type MenuItem } from '../common';
import { isError } from '../../engine/types';
import { formatValue } from '../../engine/format';
import { getStyle } from '../../engine/workbook';
import { useEdit } from './edit';
import { sidewaysWheel, useEdgeFade } from '../edgeFade';
import { filterHiddenRows } from './geometry';
import {
  STATUS_BAR_WIDGETS,
  DEFAULT_WIDGET_IDS,
  getStoredWidgetIds,
  setStoredWidgetIds,
  computeSelectionStats,
  detectSelectionScope,
  type StatusBarWidgetDef,
  type SelectionScopeInfo,
  type ComputedStatValues
} from './statusBarStats';
import { SaveDynamicKpiModal } from './SaveDynamicKpiModal';
import { bigColumnTotals } from '../../engine/bigStats';


type Sheet_ = Parameters<typeof getStyle>[0];
type Getter = (r: number, c: number) => ReturnType<ReturnType<typeof useStore.getState>['engine']['getValue']>;
/** Selections up to this many cells are added up at once; bigger ones in the background. */
const SYNC_CELLS = 150_000;

/** The last column any row of the sheet holds a value in (worked out once per change of the rows). */
const usedColCache = new WeakMap<object, number>();
function lastUsedCol(sheet: Sheet_): number {
  const rows = sheet.rows as unknown as (unknown[] | undefined)[];
  const hit = usedColCache.get(rows);
  if (hit !== undefined) return hit;
  let last = 0;
  for (let r = 0; r < rows.length; r++) { const row = rows[r]; if (row && row.length - 1 > last) last = row.length - 1; }
  usedColCache.set(rows, last);
  return last;
}

function statsScanner(sheet: Sheet_, r1: number, r2: number, c1: number, c2: number, get: Getter) {
  const numArr: number[] = [];
  const valArr: (string | number | boolean)[] = [];
  const lastR = Math.min(r2, sheet.rows.length - 1);
  // "All" (the whole sheet) reaches column XFD: only the columns that hold anything are read
  c2 = Math.min(c2, Math.max(c1, lastUsedCol(sheet)));
  // with many columns, the time is checked on every row so one step never holds the screen
  const hidden = filterHiddenRows(sheet, get);
  let nf: string | undefined, nfLooked = 0, r = r1;
  const wide = c2 - c1 >= 64;
  return {
    get done() { return r > lastR; },
    /** scans rows until the deadline (or to the end) */
    run(deadline = Infinity) {
      for (; r <= lastR; r++) {
        if ((wide || (r & 255) === 0) && performance.now() > deadline) return;
        if (hidden.has(r) || sheet.hiddenRows[r]) continue;
        for (let c = c1; c <= c2; c++) {
          const v = get(r, c);
          if (v === null || v === '' || isError(v)) continue;
          valArr.push(v as string | number | boolean);
          if (typeof v === 'number') {
            numArr.push(v);
            // the number format comes from the first numbers; looking it up on every cell is slow
            if (nf === undefined && nfLooked < 64) { nfLooked++; nf = getStyle(sheet, r, c)?.nf; }
          }
        }
      }
    },
    result(need: ReadonlySet<string>): ComputedStatValues | null {
      if (!valArr.length) {
        if (need && need.has('countBlank')) {
          const totalCells = (lastR - r1 + 1) * (c2 - c1 + 1);
          return computeSelectionStats([], [], totalCells, undefined, need);
        }
        return null;
      }
      return computeSelectionStats(numArr, valArr, (lastR - r1 + 1) * (c2 - c1 + 1), nf, need);
    },
  };
}

function collectStats(sheet: Sheet_, r1: number, r2: number, c1: number, c2: number, get: Getter, need: ReadonlySet<string>) {
  const s = statsScanner(sheet, r1, r2, c1, c2, get);
  s.run();
  return s.result(need);
}

function collectStatsLater(sheet: Sheet_, r1: number, r2: number, c1: number, c2: number, get: Getter, need: ReadonlySet<string>, done: (s: ComputedStatValues | null) => void) {
  let timer: ReturnType<typeof setTimeout> | undefined;
  let s: ReturnType<typeof statsScanner> | null = null;
  const step = () => {
    s ??= statsScanner(sheet, r1, r2, c1, c2, get);
    s.run(performance.now() + 12);
    if (s.done) done(s.result(need));
    else timer = setTimeout(step, 0);
  };
  timer = setTimeout(step, 30);
  return { cancel: () => clearTimeout(timer) };
}

export function SheetTabs() {
  const tabsRow = useRef<HTMLDivElement>(null);
  const sheets = useStore(s => s.wb.sheets);
  useEdgeFade(tabsRow, [sheets.length]);
  const active = useStore(s => s.activeSheetId);
  const [menu, setMenu] = useState<{ x: number; y: number; id?: string } | null>(null);
  const [renaming, setRenaming] = useState<string | null>(null);
  const [colorFor, setColorFor] = useState<{ ids: string[]; rect: AnchorRect } | null>(null);
  const [listAt, setListAt] = useState<AnchorRect | null>(null);
  // tabs picked with Ctrl+click or Shift+click (the active sheet is always one of them)
  const [picked, setPicked] = useState<string[]>([]);
  // "Select multiple" mode: a tap ticks a tab instead of opening it (the way to pick several sheets on a phone)
  const [selecting, setSelecting] = useState(false);
  const phone = useIsMobile();
  // a tab being dragged: it follows the pointer and the others slide aside to show where it will land
  const [drag, setDrag] = useState<{ id: string; x0: number; dx: number; from: number; lefts: number[]; widths: number[]; moved: boolean } | null>(null);
  const tabRefs = useRef(new Map<string, HTMLDivElement>());
  const listBtn = useRef<HTMLButtonElement>(null);
  const s = useStore.getState;
  const visible = sheets.filter(x => !x.hidden);
  const hidden = sheets.filter(x => x.hidden);
  const indexOf = (id: string) => sheets.findIndex(x => x.id === id);
  const unhideItems: MenuItem[] = hidden.map(h => ({ label: h.name, icon: <Eye className="h-3.5 w-3.5" />, onClick: () => s().hideSheet(h.id, false) }));
  const unhideAll: MenuItem[] = hidden.length > 1 ? [{ divider: true }, { label: 'Unhide all sheets', onClick: () => hidden.forEach(h => s().hideSheet(h.id, false)) }] : [];
  const unhideItem: MenuItem = { label: hidden.length ? `Unhide (${hidden.length} hidden)` : 'Unhide', icon: <Eye className="h-3.5 w-3.5" />, disabled: !hidden.length, submenu: hidden.length ? [...unhideItems, ...unhideAll, { divider: true }, { label: 'Unhide sheets…', onClick: () => useUi.getState().open('unhideSheets') }] : undefined };
  /** picked sheets that still exist and are shown, in tab order */
  const pickedVisible = visible.filter(v => picked.includes(v.id)).map(v => v.id);
  const group = (id: string) => (selecting && pickedVisible.length ? pickedVisible : picked.includes(id) && picked.length > 1 ? pickedVisible : [id]);
  useEffect(() => { if (!selecting) setPicked(p => (p.length > 1 && p.includes(active) ? p : [])); }, [active]); // eslint-disable-line react-hooks/exhaustive-deps
  const startSelecting = (id: string) => { setSelecting(true); setPicked(picked.length > 1 && picked.includes(id) ? pickedVisible : [id]); };
  const stopSelecting = () => { setSelecting(false); setPicked([]); };
  useEffect(() => {
    if (!selecting) return;
    const k = (e: KeyboardEvent) => { if (e.key === 'Escape' && !menu && !colorFor) { e.stopPropagation(); stopSelecting(); } };
    document.addEventListener('keydown', k);
    return () => document.removeEventListener('keydown', k);
  }, [selecting, menu, colorFor]); // eslint-disable-line react-hooks/exhaustive-deps
  const nameList = (ids: string[]) => {
    const names = ids.map(id => sheets.find(x => x.id === id)?.name).filter(Boolean) as string[];
    return names.length > 6 ? `${names.slice(0, 5).join(', ')} and ${names.length - 5} more` : names.join(', ');
  };
  // actions on one or more sheets; several sheets are one undo step
  const deleteSheets = async (ids: string[]) => {
    if (!ids.length) return;
    if (ids.length >= sheets.length) { s().toast('A workbook keeps at least one sheet. Leave one sheet unticked.', 'info'); return; }
    if (visible.every(v => ids.includes(v.id))) { s().toast('A workbook must keep at least one visible sheet. Leave one sheet unticked, or unhide another sheet first.', 'info'); return; }
    const ok = await askConfirm(ids.length > 1 ? `Delete ${ids.length} sheets?` : `Delete sheet "${nameList(ids)}"?`,
      `${ids.length > 1 ? `${nameList(ids)} will be deleted. ` : ''}You can undo this with Ctrl+Z or the Undo button.`, { danger: true, okLabel: 'Delete' });
    if (!ok) return;
    const before = s().wb;
    s().undoGroup(ids.length > 1 ? 'Delete sheets' : 'Delete sheet', () => ids.forEach(id => s().deleteSheet(id)));
    setPicked([]); setSelecting(false);
    if (ids.length > 1 && s().wb !== before) s().toast(`Deleted ${ids.length} sheets.`, 'success', { label: 'Undo', run: () => s().undo() });
  };
  const hideSheets = (ids: string[]) => {
    if (visible.every(v => ids.includes(v.id))) { s().toast('A workbook must keep at least one visible sheet. Leave one sheet unticked.', 'info'); return; }
    s().undoGroup(ids.length > 1 ? 'Hide sheets' : 'Hide sheet', () => ids.forEach(id => s().hideSheet(id, true)));
    setPicked([]); setSelecting(false);
  };
  const duplicateSheets = (ids: string[]) => s().undoGroup(ids.length > 1 ? 'Duplicate sheets' : 'Duplicate sheet', () => ids.forEach(id => s().duplicateSheet(id)));
  const colourSheets = (ids: string[], c: string | undefined) => s().undoGroup('Tab colour', () => ids.forEach(id => s().setTabColor(id, c)));
  /** moves the picked sheets one place left or right together; a run of picked tabs moves as a block */
  const canMove = (ids: string[], dir: -1 | 1) => visible.some((v, i) => ids.includes(v.id) && visible[i + dir] && !ids.includes(visible[i + dir].id));
  const moveSheets = (ids: string[], dir: -1 | 1) => s().undoGroup(dir < 0 ? 'Move sheets left' : 'Move sheets right', () => {
    const order = dir < 0 ? ids : [...ids].reverse();
    for (const id of order) {
      const all = s().wb.sheets, vis = all.filter(x => !x.hidden);
      const j = vis.findIndex(x => x.id === id) + dir;
      if (j < 0 || j >= vis.length || ids.includes(vis[j].id)) continue;
      s().moveSheet(id, all.findIndex(x => x.id === vis[j].id));
    }
  });

  const dragRef = useRef(drag);
  dragRef.current = drag;
  // where the dragged tab would land (index among the visible tabs)
  const dropIndex = (d: NonNullable<typeof drag>) => {
    const centre = d.lefts[d.from] + d.widths[d.from] / 2 + d.dx;
    let to = d.from;
    for (let i = 0; i < d.lefts.length; i++) {
      const mid = d.lefts[i] + d.widths[i] / 2;
      if (i < d.from && centre < mid) { to = i; break; }
      if (i > d.from && centre > mid) to = i;
    }
    return to;
  };
  useEffect(() => {
    if (!drag) return;
    const move = (e: MouseEvent) => setDrag(d => (d ? { ...d, dx: e.clientX - d.x0, moved: d.moved || Math.abs(e.clientX - d.x0) > 5 } : d));
    const up = () => {
      // the move runs outside the state updater so the store never changes during a render
      const d = dragRef.current;
      setDrag(null);
      if (d?.moved) {
        const to = dropIndex(d);
        if (to !== d.from) s().moveSheet(d.id, indexOf(visible[to].id));
      }
    };
    window.addEventListener('mousemove', move);
    window.addEventListener('mouseup', up);
    return () => { window.removeEventListener('mousemove', move); window.removeEventListener('mouseup', up); };
  }, [drag !== null]); // eslint-disable-line react-hooks/exhaustive-deps
  const startDrag = (e: React.MouseEvent, id: string) => {
    if (e.button !== 0 || renaming === id) return;
    const rects = visible.map(v => tabRefs.current.get(v.id)?.getBoundingClientRect());
    if (rects.some(r => !r)) return;
    setDrag({ id, x0: e.clientX, dx: 0, from: visible.findIndex(v => v.id === id), lefts: rects.map(r => r!.left), widths: rects.map(r => r!.width), moved: false });
  };
  const target = drag?.moved ? dropIndex(drag) : -1;
  const shiftFor = (i: number) => {
    if (!drag?.moved || i === drag.from) return 0;
    const w = drag.widths[drag.from];
    if (drag.from < target && i > drag.from && i <= target) return -w;
    if (drag.from > target && i < drag.from && i >= target) return w;
    return 0;
  };
  const pick = (e: React.MouseEvent, id: string) => {
    if (selecting && !e.shiftKey) {
      setPicked(p => (p.includes(id) ? p.filter(x => x !== id) : [...p, id]));
      return true;
    }
    if (selecting) {
      const a = visible.findIndex(v => v.id === (pickedVisible[0] ?? active)), b = visible.findIndex(v => v.id === id);
      setPicked(visible.slice(Math.min(a, b), Math.max(a, b) + 1).map(v => v.id));
      return true;
    }
    if (e.ctrlKey || e.metaKey) {
      const cur = picked.length ? picked : [active];
      setPicked(cur.includes(id) ? cur.filter(x => x !== id || x === active) : [...cur, id]);
      return true;
    }
    if (e.shiftKey) {
      const a = visible.findIndex(v => v.id === active), b = visible.findIndex(v => v.id === id);
      setPicked(visible.slice(Math.min(a, b), Math.max(a, b) + 1).map(v => v.id));
      return true;
    }
    setPicked([]);
    return false;
  };

  return (
    <div className="relative flex h-9 shrink-0 items-stretch border-t border-slate-200 bg-slate-50">
      {selecting && <SelectBar count={pickedVisible.length} total={visible.length}
        onAll={() => setPicked(pickedVisible.length === visible.length ? [] : visible.map(v => v.id))}
        canLeft={canMove(pickedVisible, -1)} canRight={canMove(pickedVisible, 1)}
        onDuplicate={() => duplicateSheets(pickedVisible)}
        onColour={r => setColorFor({ ids: pickedVisible, rect: r })}
        onMove={d => moveSheets(pickedVisible, d)}
        onHide={() => hideSheets(pickedVisible)}
        onDelete={() => void deleteSheets(pickedVisible)}
        onDone={stopSelecting} />}
      <button type="button" title="New sheet" onClick={() => s().addSheet()} className="flex w-9 items-center justify-center text-slate-500 hover:bg-slate-200 hover:text-slate-800"><Plus className="h-4 w-4" /></button>
      <button ref={listBtn} type="button" title={hidden.length ? `All sheets (${hidden.length} hidden)` : 'All sheets'} aria-label="All sheets"
        onClick={e => { const r = e.currentTarget.getBoundingClientRect(); setListAt(listAt ? null : { left: r.left, right: r.right, top: r.top, bottom: r.bottom }); }}
        className="relative flex w-8 items-center justify-center text-slate-500 hover:bg-slate-200 hover:text-slate-800">
        <List className="h-4 w-4" />
        {hidden.length > 0 && <span className="absolute right-0.5 top-1 rounded-full bg-amber-500 px-1 text-[9px] font-bold leading-[13px] text-white">{hidden.length}</span>}
      </button>
      <div ref={tabsRow} onWheel={sidewaysWheel} className="mb-fade no-scrollbar flex min-w-0 flex-1 items-stretch overflow-x-auto"
        onContextMenu={e => { if (e.target === e.currentTarget) { e.preventDefault(); setMenu({ x: e.clientX, y: e.clientY }); } }}>
        {visible.map((sh, i) => {
          const isPicked = selecting ? picked.includes(sh.id) : picked.length > 1 && picked.includes(sh.id);
          const dragging = drag?.moved && drag.id === sh.id;
          return (
          <div key={sh.id} ref={el => { if (el) tabRefs.current.set(sh.id, el); else tabRefs.current.delete(sh.id); }}
            onMouseDown={e => { if (useEdit.getState().active) e.preventDefault(); if (!selecting) startDrag(e, sh.id); }}
            onClick={e => {
              if (drag?.moved) return;
              const ed = useEdit.getState();
              if (!selecting && ed.active && ed.text.startsWith('=')) {
                // pointing at another sheet: keep editing in the formula bar
                useEdit.setState({ origin: sh.id === ed.sheetId ? 'cell' : 'bar' });
                s().setActiveSheet(sh.id);
                return;
              }
              if (pick(e, sh.id)) { e.currentTarget.focus(); return; }   // focus the tab so Delete acts on the picked sheets
              if (ed.active) ed.commit('none');
              s().setActiveSheet(sh.id);
            }}
            onDoubleClick={() => { if (!selecting) setRenaming(sh.id); }}
            role={selecting ? 'checkbox' : undefined}
            aria-checked={selecting ? picked.includes(sh.id) : undefined}
            tabIndex={-1}
            data-sheet-tab-active={sh.id === active ? '1' : undefined}
            onKeyDown={async e => {
              if (e.key !== 'Delete' || renaming || (selecting ? !pickedVisible.length : picked.length < 2)) return;
              e.preventDefault(); e.stopPropagation();
              await deleteSheets(selecting ? pickedVisible : group(picked[0]));
            }}
            onContextMenu={e => { e.preventDefault(); setMenu({ x: e.clientX, y: e.clientY, id: sh.id }); }}
            className={cx('relative flex max-w-[160px] sm:max-w-[200px]', selecting ? 'min-w-[96px] px-2.5' : 'min-w-[64px] sm:min-w-[80px] px-3', 'cursor-pointer select-none items-center outline-none border-r border-slate-200 text-[13px]',
              sh.id === active ? 'bg-white font-semibold text-blue-700' : isPicked ? 'bg-blue-50 text-blue-800' : 'text-slate-600 hover:bg-slate-100',
              dragging && 'z-10 cursor-grabbing rounded-t bg-white shadow-lg ring-1 ring-blue-300')}
            style={{
              boxShadow: dragging ? undefined : [sh.id === active ? 'inset 0 -2px 0 #2563eb' : isPicked ? 'inset 0 -2px 0 #93c5fd' : '', sh.tabColor ? `inset 0 ${sh.id === active ? -5 : -3}px 0 ${sh.tabColor}` : ''].filter(Boolean).join(', ') || undefined,
              background: isPicked && sh.id !== active && !dragging ? '#dbeafe' : sh.tabColor && sh.id !== active && !dragging ? `color-mix(in srgb, ${sh.tabColor} 14%, transparent)` : undefined,
              transform: dragging ? `translateX(${drag!.dx}px)` : drag?.moved ? `translateX(${shiftFor(i)}px)` : undefined,
              transition: dragging || !drag?.moved ? 'none' : 'transform 150ms ease',
            }}>
            {renaming === sh.id ? (
              <input autoFocus defaultValue={sh.name} className="w-28 rounded border border-blue-500 px-1 text-sm outline-none"
                onMouseDown={e => e.stopPropagation()}
                onBlur={e => { s().renameSheet(sh.id, e.target.value); setRenaming(null); }}
                onKeyDown={e => { e.stopPropagation(); if (e.key === 'Enter') (e.target as HTMLInputElement).blur(); if (e.key === 'Escape') setRenaming(null); }} />
            ) : <>
              {selecting && (isPicked ? <CheckSquare aria-hidden className="mr-1.5 h-4 w-4 shrink-0 text-blue-600" /> : <Square aria-hidden className="mr-1.5 h-4 w-4 shrink-0 text-slate-400" />)}
              <span className="truncate">{sh.name}</span>
            </>}
          </div>
          );
        })}
      </div>
      <StatusBar />
      {menu && (
        <ContextMenu x={menu.x} y={menu.y} onClose={() => setMenu(null)} items={menu.id ? [
          ...(group(menu.id).length > 1 ? [{ header: `${group(menu.id).length} sheets selected` } as MenuItem] : [{ label: 'Rename', onClick: () => { stopSelecting(); setRenaming(menu.id!); } } as MenuItem]),
          { label: group(menu.id).length > 1 ? 'Duplicate sheets' : 'Duplicate', onClick: () => duplicateSheets(group(menu.id!)) },
          { label: 'Tab colour…', onClick: () => setColorFor({ ids: group(menu.id!), rect: { left: menu.x, right: menu.x, top: menu.y - 220, bottom: menu.y - 220 } }) },
          selecting
            ? { label: 'Done selecting', icon: <Check className="h-3.5 w-3.5" />, onClick: stopSelecting }
            : { label: 'Select multiple…', icon: <ListChecks className="h-3.5 w-3.5" />, onClick: () => startSelecting(menu.id!) },
          { label: 'Select all sheets', onClick: () => { if (phone) setSelecting(true); setPicked(visible.map(v => v.id)); } },
          { label: 'Move left', disabled: !canMove(group(menu.id), -1), onClick: () => moveSheets(group(menu.id!), -1) },
          { label: 'Move right', disabled: !canMove(group(menu.id), 1), onClick: () => moveSheets(group(menu.id!), 1) },
          { divider: true },
          { label: group(menu.id).length > 1 ? 'Hide sheets' : 'Hide', icon: <EyeOff className="h-3.5 w-3.5" />, disabled: visible.length <= group(menu.id).length, onClick: () => hideSheets(group(menu.id!)) },
          unhideItem,
          { divider: true },
          { label: group(menu.id).length > 1 ? `Delete ${group(menu.id).length} sheets` : 'Delete', danger: true, disabled: sheets.length <= group(menu.id).length || visible.length <= group(menu.id).length, onClick: () => deleteSheets(group(menu.id!)) },
        ] : [
          { label: 'New sheet', icon: <Plus className="h-3.5 w-3.5" />, onClick: () => s().addSheet() },
          unhideItem,
        ]} />
      )}
      {colorFor && <Popover anchor={colorFor.rect} onClose={() => setColorFor(null)}><ColorGrid noneLabel="No colour" onPick={c => { colourSheets(colorFor.ids, c); setColorFor(null); }} /></Popover>}
      {listAt && (
        <Popover anchor={listAt} ignore={listBtn} onClose={() => setListAt(null)} className="w-64 py-1">
          <div className="px-3 pb-1 pt-1.5 text-[11px] font-semibold uppercase tracking-wide text-slate-500">Sheets</div>
          <div className="max-h-72 overflow-auto">
            {sheets.map(sh => (
              <div key={sh.id} className={cx('group flex items-center gap-2 px-3 py-1 text-sm', sh.id === active && 'bg-blue-50')}>
                <button type="button" disabled={sh.hidden} onClick={() => { s().setActiveSheet(sh.id); setListAt(null); }}
                  className={cx('min-w-0 flex-1 truncate text-left', sh.hidden ? 'italic text-slate-400' : 'text-slate-700 hover:text-blue-700', sh.id === active && 'font-semibold text-blue-700')}>
                  {sh.name}{sh.hidden && <span className="ml-1.5 rounded bg-slate-100 px-1 text-[10px] not-italic text-slate-500">hidden</span>}
                </button>
                <button type="button" title={sh.hidden ? `Unhide ${sh.name}` : `Hide ${sh.name}`} aria-label={sh.hidden ? `Unhide ${sh.name}` : `Hide ${sh.name}`}
                  disabled={!sh.hidden && visible.length <= 1}
                  onClick={() => s().hideSheet(sh.id, !sh.hidden)}
                  className="rounded p-1 text-slate-400 hover:bg-slate-200 hover:text-slate-700 disabled:opacity-30">
                  {sh.hidden ? <Eye className="h-3.5 w-3.5" /> : <EyeOff className="h-3.5 w-3.5" />}
                </button>
              </div>
            ))}
          </div>
        </Popover>
      )}
    </div>
  );
}

/** The bar above the sheet tabs while several sheets are being picked. */
function SelectBar({ count, total, canLeft, canRight, onAll, onDuplicate, onColour, onMove, onHide, onDelete, onDone }: {
  count: number; total: number; canLeft: boolean; canRight: boolean;
  onAll: () => void; onDuplicate: () => void; onColour: (r: AnchorRect) => void; onMove: (dir: -1 | 1) => void;
  onHide: () => void; onDelete: () => void; onDone: () => void;
}) {
  const none = count === 0;
  const btn = 'flex shrink-0 items-center gap-1 rounded-md px-2 py-1.5 text-[13px] text-slate-700 hover:bg-slate-100 disabled:opacity-35 disabled:hover:bg-transparent';
  return (
    <div role="toolbar" aria-label="Selected sheets" data-sheet-select-bar=""
      className="no-scrollbar absolute bottom-full left-0 right-0 z-30 flex items-center gap-0.5 overflow-x-auto border-t border-blue-200 bg-white px-1.5 py-1 shadow-[0_-4px_12px_rgba(15,23,42,0.08)]">
      <span className="shrink-0 px-1.5 text-[13px] font-semibold text-blue-700" aria-live="polite">{count} selected</span>
      <button type="button" onClick={onAll} className={cx(btn, 'text-blue-700')}>{count === total ? 'None' : 'All'}</button>
      <span className="mx-1 h-5 w-px shrink-0 bg-slate-200" />
      <button type="button" title="Duplicate" disabled={none} onClick={onDuplicate} className={btn}><Copy className="h-4 w-4" /><span className="hidden sm:inline">Duplicate</span></button>
      <button type="button" title="Tab colour" disabled={none} onClick={e => { const r = e.currentTarget.getBoundingClientRect(); onColour({ left: r.left, right: r.right, top: r.top, bottom: r.bottom }); }} className={btn}><Palette className="h-4 w-4" /><span className="hidden sm:inline">Colour</span></button>
      <button type="button" title="Move left" aria-label="Move left" disabled={!canLeft} onClick={() => onMove(-1)} className={btn}><ChevronLeft className="h-4 w-4" /></button>
      <button type="button" title="Move right" aria-label="Move right" disabled={!canRight} onClick={() => onMove(1)} className={btn}><ChevronRight className="h-4 w-4" /></button>
      <button type="button" title="Hide" disabled={none || count >= total} onClick={onHide} className={btn}><EyeOff className="h-4 w-4" /><span className="hidden sm:inline">Hide</span></button>
      <button type="button" title="Delete" disabled={none || count >= total} onClick={onDelete} className={cx(btn, 'text-red-600 hover:bg-red-50')}><Trash2 className="h-4 w-4" /><span className="hidden sm:inline">Delete</span></button>
      <button type="button" aria-label="Done selecting" onClick={onDone} className="ml-auto shrink-0 rounded-md bg-blue-600 px-3 py-1.5 text-[13px] font-semibold text-white hover:bg-blue-700">Done</button>
    </div>
  );
}

function StatusBar() {
  const sheet = useStore(s => s.wb.sheets.find(x => x.id === s.activeSheetId) ?? s.wb.sheets[0]);
  const table = useStore(s => s.wb.tables.find(t => t.sheetId === s.activeSheetId));
  const sel = useStore(s => s.selections[s.activeSheetId]);
  const gen = useStore(s => s.gen);
  const engine = useStore(s => s.engine);
  const zoom = useUi(s => s.zoom);
  const pageBreakPreview = useUi(s => s.pageBreakPreview);
  const bigSel = useUi(s => s.bigSelStats);

  const [activeWidgetIds, setActiveWidgetIds] = useState<string[]>(() => getStoredWidgetIds());
  const [menu, setMenu] = useState<{
    x: number;
    y: number;
    clickedWidget?: StatusBarWidgetDef;
    val?: number | string | null;
  } | null>(null);
  const [kpiModal, setKpiModal] = useState<{
    widget: StatusBarWidgetDef;
    scope: SelectionScopeInfo;
    val: number | string | null;
  } | null>(null);

  const handleToggleWidget = (id: string) => {
    setActiveWidgetIds(prev => {
      const next = prev.includes(id) ? prev.filter(x => x !== id) : [...prev, id];
      setStoredWidgetIds(next);
      return next;
    });
  };

  const handleRemoveWidget = (id: string) => {
    setActiveWidgetIds(prev => {
      const next = prev.filter(x => x !== id);
      setStoredWidgetIds(next);
      return next;
    });
    const w = STATUS_BAR_WIDGETS.find(x => x.id === id);
    useStore.getState().toast(`Removed ${w?.label ?? id} from status bar. Right-click to re-add.`, 'info');
  };

  const handleResetDefaults = () => {
    setActiveWidgetIds([...DEFAULT_WIDGET_IDS]);
    setStoredWidgetIds([...DEFAULT_WIDGET_IDS]);
    useStore.getState().toast('Status bar reset to default widgets.', 'info');
  };

  const selectionScope = useMemo(() => {
    if (!sel) return null;
    return detectSelectionScope(sel, sheet, table);
  }, [sel, sheet, table]);

  const needSet = useMemo(() => new Set(activeWidgetIds), [activeWidgetIds]);
  const syncStats = useMemo((): ComputedStatValues | null | 'later' => {
    if (!sel) return null;
    const r1 = Math.min(sel.anchor.r, sel.focus.r), r2 = Math.max(sel.anchor.r, sel.focus.r);
    const c1 = Math.min(sel.anchor.c, sel.focus.c), c2 = Math.max(sel.anchor.c, sel.focus.c);
    if (r1 === r2 && c1 === c2) return null;

    // A big table's rows are in DuckDB, not in the sheet: its view works the block out over every row it shows
    if (table?.big) {
      if (!bigSel || bigSel.sheetId !== sheet.id || bigSel.count === 0) return null;
      const average = bigSel.nums > 0 ? bigSel.sum / bigSel.nums : null;
      return {
        count: bigSel.count, nums: bigSel.nums, sum: bigSel.sum, average,
        min: bigSel.min, max: bigSel.max, median: null, distinct: 0,
        countNumbers: bigSel.nums, countBlank: 0, stdev: null, variance: null,
        range: bigSel.min != null && bigSel.max != null ? bigSel.max - bigSel.min : null,
        first: null, last: null, nf: undefined,
      };
    }

    // Fast-path: If entire column in a DuckDB table, check pre-computed totals
    if (selectionScope?.isEntireColumn && table?.big && selectionScope.colName) {
      const bTotals = bigColumnTotals(table, selectionScope.colName);
      if (bTotals && bTotals.filled > 0) {
        const nums = bTotals.nums ?? bTotals.filled;
        const sum = bTotals.sum ?? 0;
        const average = nums > 0 ? sum / nums : null;
        return {
          count: bTotals.filled,
          nums,
          sum,
          average,
          min: bTotals.min ?? null,
          max: bTotals.max ?? null,
          median: null,
          distinct: bTotals.distinct,
          countNumbers: nums,
          countBlank: 0,
          stdev: null,
          variance: null,
          range: bTotals.min != null && bTotals.max != null ? bTotals.max - bTotals.min : null,
          first: null,
          last: null,
          nf: undefined,
        };
      }
    }

    const lastR = Math.min(r2, sheet.rows.length - 1);
    const lastC = Math.min(c2, Math.max(c1, lastUsedCol(sheet)));
    // a big selection (Ctrl+A on a long sheet) is added up in the background, so the keys stay quick
    if ((lastR - r1 + 1) * (lastC - c1 + 1) > SYNC_CELLS) return 'later';
    return collectStats(sheet, r1, r2, c1, c2, (r, c) => engine.getValue(sheet.id, r, c), needSet);
  }, [sel, sheet, table, engine, gen, selectionScope, bigSel, needSet]);
  const [lateStats, setLateStats] = useState<{ key: unknown; stats: ComputedStatValues | null } | null>(null);
  useEffect(() => {
    setLateStats(null);
    if (syncStats !== 'later' || !sel) return;
    const r1 = Math.min(sel.anchor.r, sel.focus.r), r2 = Math.max(sel.anchor.r, sel.focus.r);
    const c1 = Math.min(sel.anchor.c, sel.focus.c), c2 = Math.max(sel.anchor.c, sel.focus.c);
    const job = collectStatsLater(sheet, r1, r2, c1, c2, (r, c) => engine.getValue(sheet.id, r, c), needSet, st => setLateStats({ key: syncStats, stats: st }));
    return job.cancel;
  }, [syncStats, sel, sheet, engine, gen, needSet]); // eslint-disable-line react-hooks/exhaustive-deps
  const stats: ComputedStatValues | null = syncStats === 'later' ? (lateStats?.stats ?? null) : syncStats;
  const calculating = syncStats === 'later' && !lateStats?.stats;

  const f = (n: number | null | undefined) => {
    if (n === null || n === undefined) return '';
    return formatValue(parseFloat(n.toPrecision(15)), stats?.nf && !/%/.test(stats.nf) ? stats.nf : '#,##0.##').text;
  };

  const getWidgetValue = (w: StatusBarWidgetDef): { raw: number | string | null; formatted: string | null } => {
    if (!stats) return { raw: null, formatted: null };
    switch (w.id) {
      case 'average':
        return stats.average !== null ? { raw: stats.average, formatted: f(stats.average) } : { raw: null, formatted: null };
      case 'count':
        return stats.count > 0 ? { raw: stats.count, formatted: stats.count.toLocaleString() } : { raw: null, formatted: null };
      case 'countNumbers':
        return stats.countNumbers !== null && stats.countNumbers !== undefined
          ? { raw: stats.countNumbers, formatted: stats.countNumbers.toLocaleString() }
          : { raw: null, formatted: null };
      case 'countBlank':
        return stats.countBlank !== null && stats.countBlank !== undefined
          ? { raw: stats.countBlank, formatted: stats.countBlank.toLocaleString() }
          : { raw: null, formatted: null };
      case 'sum':
        return stats.nums > 0 ? { raw: stats.sum, formatted: f(stats.sum) } : { raw: null, formatted: null };
      case 'min':
        return stats.min !== null ? { raw: stats.min, formatted: f(stats.min) } : { raw: null, formatted: null };
      case 'max':
        return stats.max !== null ? { raw: stats.max, formatted: f(stats.max) } : { raw: null, formatted: null };
      case 'median':
        return stats.median !== null ? { raw: stats.median, formatted: f(stats.median) } : { raw: null, formatted: null };
      case 'distinct':
        return stats.distinct > 0 ? { raw: stats.distinct, formatted: stats.distinct.toLocaleString() } : { raw: null, formatted: null };
      case 'stdev':
        return stats.stdev !== null ? { raw: stats.stdev, formatted: f(stats.stdev) } : { raw: null, formatted: null };
      case 'variance':
        return stats.variance !== null ? { raw: stats.variance, formatted: f(stats.variance) } : { raw: null, formatted: null };
      case 'range':
        return stats.range !== null ? { raw: stats.range, formatted: f(stats.range) } : { raw: null, formatted: null };
      case 'first':
        return stats.first !== null ? { raw: typeof stats.first === 'boolean' ? String(stats.first) : stats.first, formatted: String(stats.first) } : { raw: null, formatted: null };
      case 'last':
        return stats.last !== null ? { raw: typeof stats.last === 'boolean' ? String(stats.last) : stats.last, formatted: String(stats.last) } : { raw: null, formatted: null };
      default:
        return { raw: null, formatted: null };
    }
  };

  const activeWidgets = activeWidgetIds
    .map(id => STATUS_BAR_WIDGETS.find(w => w.id === id))
    .filter((w): w is StatusBarWidgetDef => Boolean(w));

  const renderedPills = activeWidgets.map(w => {
    const { raw, formatted } = getWidgetValue(w);
    if (!formatted) return null;
    return (
      <div
        key={w.id}
        onContextMenu={e => {
          e.preventDefault();
          e.stopPropagation();
          setMenu({ x: e.clientX, y: e.clientY, clickedWidget: w, val: raw });
        }}
        title={`Click to copy ${w.label} (${formatted}) · Right-click to save as Dynamic KPI`}
        onClick={() => {
          if (raw !== null && raw !== undefined) {
            navigator.clipboard.writeText(String(raw));
            useStore.getState().toast(`Copied ${w.label} (${formatted}) to clipboard`, 'success');
          }
        }}
        className="group relative flex shrink-0 items-center gap-1 cursor-pointer select-none rounded px-1.5 py-0.5 hover:bg-slate-200/70 active:bg-slate-300 transition-colors whitespace-nowrap"
      >
        <span className="inline whitespace-nowrap">
          {w.label}: <b className="font-semibold text-slate-800">{formatted}</b>
        </span>
        <button
          type="button"
          title={`Remove ${w.label} from status bar`}
          onClick={e => {
            e.stopPropagation();
            handleRemoveWidget(w.id);
          }}
          className="absolute -top-1.5 -right-1 flex h-3.5 w-3.5 items-center justify-center rounded-full bg-slate-300 text-[10px] font-bold text-slate-700 opacity-0 shadow-2xs transition-all hover:bg-red-500 hover:text-white group-hover:opacity-100"
        >
          -
        </button>
      </div>
    );
  });

  const menuItems: MenuItem[] = [];

  if (menu?.clickedWidget && selectionScope) {
    const cw = menu.clickedWidget;
    menuItems.push({
      label: `Save "${cw.label}" as Dynamic KPI...`,
      icon: <Calculator className="h-4 w-4 text-violet-600" />,
      onClick: () => {
        setKpiModal({
          widget: cw,
          scope: selectionScope,
          val: menu.val ?? null,
        });
      },
    });
    menuItems.push({ divider: true });
  }

  // List of all widgets to add / remove
  menuItems.push({
    label: 'Status Bar Widgets (Click to toggle)',
    disabled: true,
  });

  for (const w of STATUS_BAR_WIDGETS) {
    const isAct = activeWidgetIds.includes(w.id);
    menuItems.push({
      label: w.label,
      icon: isAct ? <Check className="h-3.5 w-3.5 text-blue-600" /> : undefined,
      onClick: () => handleToggleWidget(w.id),
    });
  }

  menuItems.push({ divider: true });
  menuItems.push({
    label: 'Reset to Default Widgets',
    icon: <RotateCcw className="h-3.5 w-3.5 text-slate-500" />,
    onClick: handleResetDefaults,
  });

  return (
    <>
      <div
        onContextMenu={e => {
          e.preventDefault();
          setMenu({ x: e.clientX, y: e.clientY });
        }}
        className="flex shrink-0 max-w-full items-center gap-1.5 overflow-x-auto border-l border-slate-200 px-2 text-xs text-slate-600 sm:gap-2.5 sm:px-3 scrollbar-none"
      >
        {calculating && <span className="text-slate-400 italic" title="Adding up a large selection">Calculating…</span>}
        {renderedPills}

        <span className="hidden items-center gap-1.5 sm:flex ml-2 border-l border-slate-200 pl-2">
          {/* Excel View Mode shortcuts */}
          <button
            type="button"
            title="Normal view"
            className={cx('rounded p-1 transition-colors', !pageBreakPreview ? 'bg-slate-200 text-blue-700 font-semibold shadow-2xs' : 'text-slate-500 hover:bg-slate-100')}
            onClick={() => useUi.getState().setPageBreakPreview(false)}
          >
            <LayoutGrid className="h-3.5 w-3.5" />
          </button>
          <button
            type="button"
            title="Page Break Preview"
            className={cx('rounded p-1 transition-colors', pageBreakPreview ? 'bg-slate-200 text-blue-700 font-semibold shadow-2xs' : 'text-slate-500 hover:bg-slate-100')}
            onClick={() => useUi.getState().setPageBreakPreview(true)}
          >
            <FileText className="h-3.5 w-3.5" />
          </button>

          {/* Zoom controls */}
          <button
            type="button"
            title="Zoom out"
            className="rounded p-0.5 text-slate-500 hover:bg-slate-200 ml-1"
            onClick={() => useUi.getState().setZoom(Math.max(0.5, Math.round((zoom - 0.1) * 10) / 10))}
          >
            <ZoomOut className="h-3.5 w-3.5" />
          </button>
          <input
            type="range"
            min="0.5"
            max="2.0"
            step="0.05"
            value={zoom}
            aria-label="Grid zoom"
            onChange={e => useUi.getState().setZoom(+e.target.value)}
            className="h-1 w-16 cursor-pointer accent-blue-600"
          />
          <button
            type="button"
            title="Zoom in"
            className="rounded p-0.5 text-slate-500 hover:bg-slate-200"
            onClick={() => useUi.getState().setZoom(Math.min(2.0, Math.round((zoom + 0.1) * 10) / 10))}
          >
            <ZoomIn className="h-3.5 w-3.5" />
          </button>
          <button
            type="button"
            title="Reset zoom (100%)"
            className="w-10 text-center font-medium text-slate-700 hover:text-blue-600"
            onClick={() => useUi.getState().setZoom(1)}
          >
            {Math.round(zoom * 100)}%
          </button>
        </span>
      </div>

      {menu && (
        <ContextMenu
          x={menu.x}
          y={menu.y}
          items={menuItems}
          onClose={() => setMenu(null)}
        />
      )}

      {kpiModal && (
        <SaveDynamicKpiModal
          widget={kpiModal.widget}
          scope={kpiModal.scope}
          currentValue={kpiModal.val}
          onClose={() => setKpiModal(null)}
        />
      )}
    </>
  );
}

