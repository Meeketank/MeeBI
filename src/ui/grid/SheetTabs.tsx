import { useMemo, useRef, useState } from 'react';
import { askConfirm } from '../ask';
import { Plus, ZoomIn, ZoomOut, List, Eye, EyeOff } from 'lucide-react';
import { useStore } from '../../store/store';
import { useUi } from '../../store/ui';
import { ContextMenu, cx, ColorGrid, Popover, type AnchorRect, type MenuItem } from '../common';
import { isError } from '../../engine/types';
import { formatValue } from '../../engine/format';
import { getStyle } from '../../engine/workbook';
import { useEdit } from './edit';
import { filterHiddenRows } from './geometry';

export function SheetTabs() {
  const sheets = useStore(s => s.wb.sheets);
  const active = useStore(s => s.activeSheetId);
  const [menu, setMenu] = useState<{ x: number; y: number; id?: string } | null>(null);
  const [renaming, setRenaming] = useState<string | null>(null);
  const [colorFor, setColorFor] = useState<{ id: string; rect: AnchorRect } | null>(null);
  const [listAt, setListAt] = useState<AnchorRect | null>(null);
  const [dragId, setDragId] = useState<string | null>(null);
  const listBtn = useRef<HTMLButtonElement>(null);
  const s = useStore.getState;
  const visible = sheets.filter(x => !x.hidden);
  const hidden = sheets.filter(x => x.hidden);
  const indexOf = (id: string) => sheets.findIndex(x => x.id === id);
  /** absolute position of the visible neighbour, so moves skip hidden sheets */
  const neighbour = (id: string, dir: -1 | 1) => { const v = visible.findIndex(x => x.id === id) + dir; return v >= 0 && v < visible.length ? indexOf(visible[v].id) : -1; };
  const unhideItems: MenuItem[] = hidden.map(h => ({ label: h.name, icon: <Eye className="h-3.5 w-3.5" />, onClick: () => s().hideSheet(h.id, false) }));
  const unhideAll: MenuItem[] = hidden.length > 1 ? [{ divider: true }, { label: 'Unhide all sheets', onClick: () => hidden.forEach(h => s().hideSheet(h.id, false)) }] : [];
  const unhideItem: MenuItem = { label: hidden.length ? `Unhide… (${hidden.length} hidden)` : 'Unhide…', icon: <Eye className="h-3.5 w-3.5" />, disabled: !hidden.length, submenu: hidden.length ? [...unhideItems, ...unhideAll] : undefined };

  return (
    <div className="flex h-9 shrink-0 items-stretch border-t border-slate-200 bg-slate-50">
      <button type="button" title="New sheet" onClick={() => s().addSheet()} className="flex w-9 items-center justify-center text-slate-500 hover:bg-slate-200 hover:text-slate-800"><Plus className="h-4 w-4" /></button>
      <button ref={listBtn} type="button" title={hidden.length ? `All sheets (${hidden.length} hidden)` : 'All sheets'} aria-label="All sheets"
        onClick={e => { const r = e.currentTarget.getBoundingClientRect(); setListAt(listAt ? null : { left: r.left, right: r.right, top: r.top, bottom: r.bottom }); }}
        className="relative flex w-8 items-center justify-center text-slate-500 hover:bg-slate-200 hover:text-slate-800">
        <List className="h-4 w-4" />
        {hidden.length > 0 && <span className="absolute right-0.5 top-1 rounded-full bg-amber-500 px-1 text-[9px] font-bold leading-[13px] text-white">{hidden.length}</span>}
      </button>
      <div className="flex min-w-0 flex-1 items-stretch overflow-x-auto"
        onContextMenu={e => { if (e.target === e.currentTarget) { e.preventDefault(); setMenu({ x: e.clientX, y: e.clientY }); } }}>
        {visible.map(sh => (
          <div key={sh.id}
            draggable={renaming !== sh.id}
            onDragStart={() => setDragId(sh.id)}
            onDragOver={e => e.preventDefault()}
            onDrop={() => { if (dragId && dragId !== sh.id) s().moveSheet(dragId, indexOf(sh.id)); setDragId(null); }}
            onMouseDown={e => { if (useEdit.getState().active) e.preventDefault(); }}
            onClick={() => {
              const ed = useEdit.getState();
              if (ed.active && ed.text.startsWith('=')) {
                // pointing at another sheet: keep editing in the formula bar
                useEdit.setState({ origin: sh.id === ed.sheetId ? 'cell' : 'bar' });
                s().setActiveSheet(sh.id);
                return;
              }
              if (ed.active) ed.commit('none');
              s().setActiveSheet(sh.id);
            }}
            onDoubleClick={() => setRenaming(sh.id)}
            onContextMenu={e => { e.preventDefault(); setMenu({ x: e.clientX, y: e.clientY, id: sh.id }); }}
            className={cx('relative flex min-w-[64px] max-w-[160px] sm:min-w-[80px] sm:max-w-[200px] cursor-pointer items-center border-r border-slate-200 px-3 text-[13px]',
              sh.id === active ? 'bg-white font-semibold text-blue-700 shadow-[inset_0_-2px_0_#2563eb]' : 'text-slate-600 hover:bg-slate-100')}
            style={sh.tabColor ? { boxShadow: `inset 0 -3px 0 ${sh.tabColor}` } : undefined}>
            {renaming === sh.id ? (
              <input autoFocus defaultValue={sh.name} className="w-28 rounded border border-blue-500 px-1 text-sm outline-none"
                onBlur={e => { s().renameSheet(sh.id, e.target.value); setRenaming(null); }}
                onKeyDown={e => { e.stopPropagation(); if (e.key === 'Enter') (e.target as HTMLInputElement).blur(); if (e.key === 'Escape') setRenaming(null); }} />
            ) : <span className="truncate">{sh.name}</span>}
          </div>
        ))}
      </div>
      <StatusBar />
      {menu && (
        <ContextMenu x={menu.x} y={menu.y} onClose={() => setMenu(null)} items={menu.id ? [
          { label: 'Rename', onClick: () => setRenaming(menu.id!) },
          { label: 'Duplicate', onClick: () => s().duplicateSheet(menu.id!) },
          { label: 'Tab colour…', onClick: () => setColorFor({ id: menu.id!, rect: { left: menu.x, right: menu.x, top: menu.y - 200, bottom: menu.y - 200 } }) },
          { label: 'Move left', disabled: neighbour(menu.id, -1) < 0, onClick: () => s().moveSheet(menu.id!, neighbour(menu.id!, -1)) },
          { label: 'Move right', disabled: neighbour(menu.id, 1) < 0, onClick: () => s().moveSheet(menu.id!, neighbour(menu.id!, 1)) },
          { divider: true },
          { label: 'Hide', icon: <EyeOff className="h-3.5 w-3.5" />, disabled: visible.length <= 1, onClick: () => s().hideSheet(menu.id!, true) },
          unhideItem,
          { divider: true },
          { label: 'Delete', danger: true, disabled: sheets.length <= 1, onClick: async () => { const sh = sheets.find(x => x.id === menu.id); if (sh && await askConfirm(`Delete sheet "${sh.name}"? You can undo this with Ctrl+Z.`)) s().deleteSheet(menu.id!); } },
        ] : [
          { label: 'New sheet', icon: <Plus className="h-3.5 w-3.5" />, onClick: () => s().addSheet() },
          unhideItem,
        ]} />
      )}
      {colorFor && <Popover anchor={colorFor.rect} onClose={() => setColorFor(null)}><ColorGrid noneLabel="No colour" onPick={c => { s().setTabColor(colorFor.id, c); setColorFor(null); }} /></Popover>}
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

function StatusBar() {
  const sheet = useStore(s => s.wb.sheets.find(x => x.id === s.activeSheetId) ?? s.wb.sheets[0]);
  const sel = useStore(s => s.selections[s.activeSheetId]);
  const gen = useStore(s => s.gen);
  const engine = useStore(s => s.engine);
  const zoom = useUi(s => s.zoom);
  const stats = useMemo(() => {
    if (!sel) return null;
    const r1 = Math.min(sel.anchor.r, sel.focus.r), r2 = Math.max(sel.anchor.r, sel.focus.r);
    const c1 = Math.min(sel.anchor.c, sel.focus.c), c2 = Math.max(sel.anchor.c, sel.focus.c);
    if (r1 === r2 && c1 === c2) return null;
    let sum = 0, count = 0, nums = 0, min = Infinity, max = -Infinity;
    const lastR = Math.min(r2, sheet.rows.length - 1);
    let nf: string | undefined;
    const hidden = filterHiddenRows(sheet, (r, c) => engine.getValue(sheet.id, r, c));
    for (let r = r1; r <= lastR; r++) for (let c = c1; c <= c2; c++) {
      if (hidden.has(r) || sheet.hiddenRows[r]) continue;
      const v = engine.getValue(sheet.id, r, c);
      if (v === null || v === '' || isError(v)) continue;
      count++;
      if (typeof v === 'number') { nums++; sum += v; if (v < min) min = v; if (v > max) max = v; nf ??= getStyle(sheet, r, c)?.nf; }
    }
    return { sum, count, nums, min, max, nf };
  }, [sel, sheet, engine, gen]);
  const f = (n: number) => formatValue(parseFloat(n.toPrecision(15)), stats?.nf && !/%/.test(stats.nf) ? stats.nf : '#,##0.##').text;
  return (
    <div className="flex shrink-0 items-center gap-2 border-l border-slate-200 px-2 text-xs text-slate-600 sm:gap-4 sm:px-3">
      {stats && stats.count > 0 && (
        <>
          {stats.nums > 0 && <span className="hidden sm:inline">Average: <b className="font-semibold text-slate-800">{f(stats.sum / stats.nums)}</b></span>}
          <span className="hidden sm:inline">Count: <b className="font-semibold text-slate-800">{stats.count}</b></span>
          {stats.nums > 0 && <span>Sum: <b className="font-semibold text-slate-800">{f(stats.sum)}</b></span>}
          {stats.nums > 1 && <span className="hidden xl:inline">Min: <b className="font-semibold text-slate-800">{f(stats.min)}</b></span>}
          {stats.nums > 1 && <span className="hidden xl:inline">Max: <b className="font-semibold text-slate-800">{f(stats.max)}</b></span>}
        </>
      )}
      <span className="hidden items-center gap-1 sm:flex">
        <button type="button" title="Zoom out" className="rounded p-0.5 hover:bg-slate-200" onClick={() => useUi.getState().setZoom(zoom - 0.1)}><ZoomOut className="h-3.5 w-3.5" /></button>
        <button type="button" title="Reset zoom" className="w-10 text-center hover:underline" onClick={() => useUi.getState().setZoom(1)}>{Math.round(zoom * 100)}%</button>
        <button type="button" title="Zoom in" className="rounded p-0.5 hover:bg-slate-200" onClick={() => useUi.getState().setZoom(zoom + 0.1)}><ZoomIn className="h-3.5 w-3.5" /></button>
      </span>
    </div>
  );
}
