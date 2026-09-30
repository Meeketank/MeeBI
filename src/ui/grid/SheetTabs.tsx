import { useMemo, useState } from 'react';
import { askConfirm } from '../ask';
import { Plus, ZoomIn, ZoomOut } from 'lucide-react';
import { useStore } from '../../store/store';
import { useUi } from '../../store/ui';
import { ContextMenu, cx, ColorGrid, Popover, type AnchorRect } from '../common';
import { isError } from '../../engine/types';
import { formatValue } from '../../engine/format';
import { getStyle } from '../../engine/workbook';
import { useEdit } from './edit';
import { filterHiddenRows } from './geometry';

export function SheetTabs() {
  const sheets = useStore(s => s.wb.sheets);
  const active = useStore(s => s.activeSheetId);
  const [menu, setMenu] = useState<{ x: number; y: number; id: string } | null>(null);
  const [renaming, setRenaming] = useState<string | null>(null);
  const [colorFor, setColorFor] = useState<{ id: string; rect: AnchorRect } | null>(null);
  const [dragId, setDragId] = useState<string | null>(null);
  const s = useStore.getState;

  return (
    <div className="flex h-9 shrink-0 items-stretch border-t border-slate-200 bg-slate-50">
      <button type="button" title="New sheet" onClick={() => s().addSheet()} className="flex w-9 items-center justify-center text-slate-500 hover:bg-slate-200 hover:text-slate-800"><Plus className="h-4 w-4" /></button>
      <div className="flex min-w-0 flex-1 items-stretch overflow-x-auto">
        {sheets.map((sh, i) => (
          <div key={sh.id}
            draggable={renaming !== sh.id}
            onDragStart={() => setDragId(sh.id)}
            onDragOver={e => e.preventDefault()}
            onDrop={() => { if (dragId && dragId !== sh.id) s().moveSheet(dragId, i); setDragId(null); }}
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
        <ContextMenu x={menu.x} y={menu.y} onClose={() => setMenu(null)} items={[
          { label: 'Rename', onClick: () => setRenaming(menu.id) },
          { label: 'Duplicate', onClick: () => s().duplicateSheet(menu.id) },
          { label: 'Tab colour…', onClick: () => setColorFor({ id: menu.id, rect: { left: menu.x, right: menu.x, top: menu.y - 200, bottom: menu.y - 200 } }) },
          { label: 'Move left', onClick: () => s().moveSheet(menu.id, Math.max(0, sheets.findIndex(x => x.id === menu.id) - 1)) },
          { label: 'Move right', onClick: () => s().moveSheet(menu.id, sheets.findIndex(x => x.id === menu.id) + 1) },
          { divider: true },
          { label: 'Delete', danger: true, disabled: sheets.length <= 1, onClick: async () => { const sh = sheets.find(x => x.id === menu.id); if (sh && await askConfirm(`Delete sheet "${sh.name}"? You can undo this with Ctrl+Z.`)) s().deleteSheet(menu.id); } },
        ]} />
      )}
      {colorFor && <Popover anchor={colorFor.rect} onClose={() => setColorFor(null)}><ColorGrid noneLabel="No colour" onPick={c => { s().setTabColor(colorFor.id, c); setColorFor(null); }} /></Popover>}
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
