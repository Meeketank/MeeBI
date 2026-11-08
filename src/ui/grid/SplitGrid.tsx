// Split panes (View → Split): the window is divided into two or four parts that scroll on
// their own, so far-apart rows and columns (assumptions and results) can be seen together.
// Drag a divider to move it, drag it to the edge or double-click it to take it away.

import { useEffect, useRef, useState } from 'react';
import { useStore } from '../../store/store';
import { useUi } from '../../store/ui';
import { Grid } from './Grid';
import { gridViewport } from './objectPanes';
import { HEADER_H, rowHeaderWidth } from './geometry';
import { DEFAULT_COL_WIDTH, DEFAULT_ROW_HEIGHT } from '../../engine/workbook';
import type { Table } from '../../engine/types';
import { BigTableView } from '../data/BigTableView';
import { PageLayoutView } from './PageLayoutView';

const MIN = 60;    // a pane smaller than this closes when the divider is let go

export function SplitGrid() {
  const sid = useStore(s => s.activeSheetId);
  const split = useUi(s => s.splits[sid]);
  // a big table's rows stay in DuckDB: the grid pages through them a window at a time
  const big = useStore(s => s.wb.tables.find(t => t.big && t.sheetId === sid));
  const pageLayout = useUi(s => s.pageLayoutView);
  // Page Layout view lays a sheet out on paper; a big table's millions of rows keep Page Break Preview
  if (pageLayout && !big) return <PageLayoutView />;
  if (big && !split) return <BigTableView key={big.id} table={big} />;
  if (!split) return <Grid />;
  return <SplitView key={sid} sid={sid} split={split} big={big} />;
}

function SplitView({ sid, split, big }: { sid: string; split: { x: number | null; y: number | null }; big?: Table }) {
  const box = useRef<HTMLDivElement>(null);
  const [size, setSize] = useState({ w: 0, h: 0 });
  const [drag, setDrag] = useState<null | 'x' | 'y' | 'xy'>(null);
  const zoom = useUi(s => s.zoom);
  // each pane starts where that part of the unsplit window was
  const base = useRef({ x: gridViewport.x * zoom, y: gridViewport.y * zoom });

  useEffect(() => {
    const el = box.current;
    if (!el) return;
    const ro = new ResizeObserver(() => setSize({ w: el.clientWidth, h: el.clientHeight }));
    ro.observe(el);
    setSize({ w: el.clientWidth, h: el.clientHeight });
    return () => ro.disconnect();
  }, []);

  useEffect(() => {
    if (!drag) return;
    const move = (e: MouseEvent) => {
      const r = box.current!.getBoundingClientRect();
      const next = { ...split };
      if (drag.includes('x')) next.x = Math.max(0, Math.min(r.width, e.clientX - r.left));
      if (drag.includes('y')) next.y = Math.max(0, Math.min(r.height, e.clientY - r.top));
      useUi.getState().setSplit(sid, next);
    };
    const up = () => {
      setDrag(null);
      const s = useUi.getState().splits[sid];
      if (!s) return;
      const fix = (v: number | null, total: number) => (v === null || v < MIN || v > total - MIN ? null : v);
      useUi.getState().setSplit(sid, { x: fix(s.x, size.w), y: fix(s.y, size.h) });
    };
    window.addEventListener('mousemove', move);
    window.addEventListener('mouseup', up);
    return () => { window.removeEventListener('mousemove', move); window.removeEventListener('mouseup', up); };
  }, [drag, sid, split, size.w, size.h]);

  const x = split.x === null ? null : Math.min(split.x, size.w), y = split.y === null ? null : Math.min(split.y, size.h);
  const W = size.w, H = size.h, BAR = 6;
  const panes: { id: string; left: number; top: number; width: number; height: number; dx: number; dy: number }[] = [];
  const cols = x === null ? [{ l: 0, w: W, dx: 0 }] : [{ l: 0, w: x, dx: 0 }, { l: x + BAR, w: Math.max(0, W - x - BAR), dx: x }];
  const rows = y === null ? [{ t: 0, h: H, dy: 0 }] : [{ t: 0, h: y, dy: 0 }, { t: y + BAR, h: Math.max(0, H - y - BAR), dy: y }];
  rows.forEach((rw, i) => cols.forEach((cl, j) => panes.push({ id: `p${i}${j}`, left: cl.l, top: rw.t, width: cl.w, height: rw.h, dx: cl.dx, dy: rw.dy })));
  const remove = (axis: 'x' | 'y') => useUi.getState().setSplit(sid, { ...split, [axis]: null });

  return (
    <div ref={box} className="relative min-h-0 flex-1 overflow-hidden bg-slate-300">
      {W > 0 && panes.map(p => (
        <div key={p.id} className="absolute flex flex-col overflow-hidden bg-white" style={{ left: p.left, top: p.top, width: p.width, height: p.height }}>
          {big ? <BigTableView table={big} paneId={p.id} /> : <Grid paneId={p.id} noFreeze initialScroll={{ x: base.current.x + p.dx, y: base.current.y + p.dy }} />}
        </div>
      ))}
      {x !== null && (
        <div role="separator" aria-orientation="vertical" title="Drag to move the split, double-click to remove it"
          className="absolute top-0 z-[30] cursor-col-resize bg-slate-300 hover:bg-blue-400" style={{ left: x, width: BAR, height: H }}
          onMouseDown={e => { e.preventDefault(); setDrag('x'); }} onDoubleClick={() => remove('x')} />
      )}
      {y !== null && (
        <div role="separator" aria-orientation="horizontal" title="Drag to move the split, double-click to remove it"
          className="absolute left-0 z-[30] cursor-row-resize bg-slate-300 hover:bg-blue-400" style={{ top: y, height: BAR, width: W }}
          onMouseDown={e => { e.preventDefault(); setDrag('y'); }} onDoubleClick={() => remove('y')} />
      )}
      {x !== null && y !== null && (
        <div className="absolute z-[31] cursor-move bg-slate-400 hover:bg-blue-500" style={{ left: x, top: y, width: BAR, height: BAR }} onMouseDown={e => { e.preventDefault(); setDrag('xy'); }} />
      )}
    </div>
  );
}

/** View → Split: four panes at the active cell (two when it is in the first row or column), or back to one. */
export function toggleSplit() {
  const s = useStore.getState(), ui = useUi.getState();
  const sid = s.activeSheetId;
  if (ui.splits[sid]) { ui.setSplit(sid, null); return; }
  const box = document.querySelector('[aria-label="Spreadsheet grid"]')?.parentElement?.getBoundingClientRect();
  const w = box?.width ?? 800, h = box?.height ?? 500;
  // put the dividers at the active cell's position on screen, like Excel
  const a = s.selections[sid]?.anchor ?? { r: 0, c: 0 };
  const sheet = s.wb.sheets.find(x => x.id === sid)!;
  const z = ui.zoom;
  let px = rowHeaderWidth(sheet.rowCount, z), py = HEADER_H;
  for (let c = 0; c < a.c; c++) px += (sheet.hiddenCols[c] ? 0 : sheet.colWidths[c] ?? DEFAULT_COL_WIDTH) * z;
  for (let r = 0; r < a.r; r++) py += (sheet.hiddenRows[r] ? 0 : sheet.rowHeights[r] ?? DEFAULT_ROW_HEIGHT) * z;
  px -= gridViewport.x * z; py -= gridViewport.y * z;
  const sx = px > MIN && px < w - MIN ? px : a.c === 0 ? null : w / 2;
  const sy = py > MIN && py < h - MIN ? py : a.r === 0 ? null : h / 2;
  ui.setSplit(sid, { x: sx, y: sy ?? (sx === null ? h / 2 : null) });
  if (sheet.freeze.rows || sheet.freeze.cols) s.toast('Frozen panes are set aside while the window is split. Remove the split to see them again.', 'info');
}
