// The report's View panes: the Filters pane (on this visual, on this page, on all pages), the
// Performance analyzer, and the Mobile layout editor (a phone canvas with one column of visuals).

import { useMemo, useRef, useState, type ReactNode } from 'react';
import { X, Play, Square, RefreshCw, Trash2, Copy, ChevronDown, ChevronRight, ArrowUp, ArrowDown, Plus, Smartphone, RotateCcw, Download } from 'lucide-react';
import { useStore } from '../../store/store';
import type { Report, ReportPage, Visual } from '../../engine/types';
import { Btn, cx } from '../common';
import { FilterWell } from '../filters';
import { useReportUi } from './perf';
import { sortPerf, totalMs, perfReport, type PerfEntry } from '../../engine/perfAnalyzer';
import { mobileSlots, phoneRows, unplacedVisuals, placeVisual, moveVisual, removeFromMobile, resizeMobile, resetMobile, MOBILE_WIDTH, MOBILE_MIN_H, MOBILE_MAX_H } from '../../engine/mobileLayout';
import { VISUAL_LABEL } from './visualData';
import { downloadBlob } from '../../io/exporter';

function PaneHeader({ title, onClose, children }: { title: string; onClose: () => void; children?: ReactNode }) {
  return (
    <div className="flex items-center gap-1 border-b border-slate-200 px-3 py-2">
      <span className="flex-1 text-xs font-semibold uppercase tracking-wide text-slate-500">{title}</span>
      {children}
      <button type="button" className="rounded p-1 text-slate-400 hover:bg-slate-100" onClick={onClose} title="Close" aria-label={`Close ${title}`}><X className="h-4 w-4" /></button>
    </div>
  );
}

/** Power BI's Filters pane: three wells, from the narrowest to the widest. */
export function FiltersPane({ report, page, visual }: { report: Report; page: ReportPage; visual?: Visual }) {
  const s = useStore.getState;
  const close = () => useReportUi.getState().set({ filtersPane: false });
  return (
    <aside className="no-print hidden w-[260px] shrink-0 flex-col border-l border-slate-200 bg-white md:flex" aria-label="Filters">
      <PaneHeader title="Filters" onClose={close} />
      <div className="min-h-0 flex-1 overflow-auto p-3">
        {visual && visual.type !== 'slicer' && visual.type !== 'text' && (
          <FilterWell label="Filters on this visual" filters={visual.filters} hint="Drag columns here to filter only this visual" onChange={filters => s().updateVisual(visual.id, x => ({ ...x, filters }), 'Visual filter')} />
        )}
        <FilterWell label="Filters on this page" filters={page.filters} hint="Drag columns here to filter every visual on this page" onChange={filters => s().updatePage(p => ({ ...p, filters }), 'Page filter')} />
        <FilterWell label="Filters on all pages" filters={report.filters ?? []} hint="Drag columns here to filter the whole report" onChange={filters => s().updateReport(report.id, r => ({ ...r, filters: filters.length ? filters : undefined }), 'Report filter')} />
        <p className="text-[11px] leading-relaxed text-slate-500">Click a filter to choose Basic (pick values), Advanced (a condition) or Top N (the highest or lowest items by a value). Filters are saved with the report.</p>
      </div>
    </aside>
  );
}

const ms = (n: number | null) => (n === null ? '-' : n < 10 ? `${n.toFixed(1)} ms` : `${Math.round(n)} ms`);

async function copyText(text: string): Promise<boolean> {
  try { await navigator.clipboard.writeText(text); return true; } catch { /* clipboard blocked: fall back to a hidden text box */ }
  try {
    const ta = document.createElement('textarea');
    ta.value = text; ta.style.position = 'fixed'; ta.style.opacity = '0';
    document.body.appendChild(ta); ta.select();
    const ok = document.execCommand('copy');
    ta.remove();
    return ok;
  } catch { return false; }
}

/** Performance analyzer: per visual, the query time and the time to draw, with the query to copy. */
export function PerfPane({ page }: { page: ReportPage }) {
  const ui = useReportUi();
  const [open, setOpen] = useState<string | null>(null);
  const [by, setBy] = useState<'total' | 'query' | 'render'>('total');
  const onPage = new Set(page.visuals.map(v => v.id));
  const list = sortPerf(Object.values(ui.entries).filter(e => onPage.has(e.visualId)), by);
  const max = Math.max(1, ...list.map(totalMs));
  const toast = useStore.getState().toast;
  return (
    <aside className="no-print hidden w-[320px] shrink-0 flex-col border-l border-slate-200 bg-white md:flex" aria-label="Performance analyzer">
      <PaneHeader title="Performance analyzer" onClose={() => { ui.set({ perfPane: false }); ui.stopRecording(); }} />
      <div className="flex flex-wrap gap-1.5 border-b border-slate-200 p-2">
        {ui.recording
          ? <Btn size="sm" onClick={ui.stopRecording}><Square className="h-3.5 w-3.5 text-red-600" />Stop</Btn>
          : <Btn size="sm" variant="primary" onClick={ui.startRecording}><Play className="h-3.5 w-3.5" />Start recording</Btn>}
        <Btn size="sm" onClick={ui.refresh} title="Draw every visual on this page again and time it"><RefreshCw className="h-3.5 w-3.5" />Refresh visuals</Btn>
        <Btn size="sm" variant="ghost" onClick={ui.clear} disabled={!list.length} title="Clear the list"><Trash2 className="h-3.5 w-3.5" /></Btn>
        <Btn size="sm" variant="ghost" disabled={!list.length} title="Export the timings (JSON)" onClick={() => downloadBlob(new Blob([JSON.stringify(list, null, 2)], { type: 'application/json' }), `Performance - ${page.name}.json`)}><Download className="h-3.5 w-3.5" /></Btn>
      </div>
      <div className="flex items-center gap-2 border-b border-slate-200 px-3 py-1.5 text-[11px] text-slate-500">
        <span>Sort by</span>
        {(['total', 'query', 'render'] as const).map(k => <button type="button" key={k} onClick={() => setBy(k)} className={cx('rounded px-1.5 py-0.5', by === k ? 'bg-blue-50 font-medium text-blue-700' : 'hover:bg-slate-100')}>{k === 'total' ? 'Total' : k === 'query' ? 'Query' : 'Visual display'}</button>)}
        <div className="flex-1" />
        {list.length > 0 && <button type="button" className="hover:text-blue-700" title="Copy the list as text" onClick={async () => toast((await copyText(perfReport(list))) ? 'Timings copied.' : 'The clipboard is not available here.', 'info')}>Copy all</button>}
      </div>
      <div className="min-h-0 flex-1 overflow-auto">
        {!list.length && (
          <p className="p-4 text-xs leading-relaxed text-slate-500">
            {ui.recording ? 'Recording. Click Refresh visuals to time every visual on this page, or use the page (click slicers and bars) to time what changes.' : 'Click Start recording, then Refresh visuals. Each visual shows how long its query took and how long it took to draw, with the query to copy.'}
          </p>
        )}
        {list.map(e => <PerfRow key={e.visualId} e={e} max={max} open={open === e.visualId} onToggle={() => setOpen(o => (o === e.visualId ? null : e.visualId))} />)}
      </div>
    </aside>
  );
}

function PerfRow({ e, max, open, onToggle }: { e: PerfEntry; max: number; open: boolean; onToggle: () => void }) {
  const s = useStore.getState;
  const q = e.queryMs ?? 0, r = e.renderMs ?? 0;
  return (
    <div className="border-b border-slate-100 px-3 py-2 text-xs">
      <button type="button" className="flex w-full items-center gap-1 text-left" onClick={() => { onToggle(); s().selectVisual(e.visualId); }} aria-expanded={open}>
        {open ? <ChevronDown className="h-3.5 w-3.5 shrink-0 text-slate-400" /> : <ChevronRight className="h-3.5 w-3.5 shrink-0 text-slate-400" />}
        <span className="flex-1 truncate font-medium text-slate-800">{e.title}</span>
        <span className="tabular-nums text-slate-600">{ms(totalMs(e))}</span>
      </button>
      <div className="ml-5 mt-1 flex h-1.5 overflow-hidden rounded bg-slate-100" title={`Query ${ms(e.queryMs)}, visual display ${ms(e.renderMs)}`}>
        <span className="bg-blue-500" style={{ width: `${(q / max) * 100}%` }} />
        <span className="bg-amber-400" style={{ width: `${(r / max) * 100}%` }} />
      </div>
      {open && (
        <div className="ml-5 mt-2 space-y-1 text-slate-600">
          <div className="flex justify-between"><span><span className="mr-1 inline-block h-2 w-2 rounded-sm bg-blue-500" />DAX query</span><span className="tabular-nums">{ms(e.queryMs)}</span></div>
          <div className="flex justify-between"><span><span className="mr-1 inline-block h-2 w-2 rounded-sm bg-amber-400" />Visual display</span><span className="tabular-nums">{ms(e.renderMs)}</span></div>
          {e.rows !== undefined && <div className="flex justify-between"><span>Rows returned</span><span className="tabular-nums">{e.rows.toLocaleString()}</span></div>}
          <div className="text-[10px] text-slate-400">{e.type}</div>
          {e.query
            ? <button type="button" className="mt-1 flex items-center gap-1 font-medium text-blue-700 hover:underline" onClick={async () => s().toast((await copyText(e.query)) ? 'Query copied. Paste it into DAX query view.' : 'The clipboard is not available here.', 'info')}><Copy className="h-3 w-3" />Copy query</button>
            : <div className="text-[11px] text-slate-400">This visual has no query.</div>}
        </div>
      )}
    </div>
  );
}

const DND = 'application/x-meebi-mobile';

/**
 * The phone canvas: visuals placed top to bottom in one column. Drag a visual from the list onto
 * the phone (or click Add), drag placed visuals to reorder them, and drag the bottom edge to
 * change a visual's height. What is placed here is shown when the report is opened on a phone.
 */
export function MobileCanvas({ report, page, renderVisual }: { report: Report; page: ReportPage; renderVisual: (v: Visual) => ReactNode }) {
  const s = useStore.getState;
  const slots = mobileSlots(page);
  const unplaced = page.mobile ? unplacedVisuals(page) : [];
  const [dropAt, setDropAt] = useState<number | null>(null);
  const edit = (fn: (p: ReportPage) => ReportPage, label: string) => s().updatePage(fn, label);
  const drop = (at: number, e: React.DragEvent) => {
    const id = e.dataTransfer.getData(DND);
    setDropAt(null);
    if (id) { e.preventDefault(); edit(p => placeVisual(p, id, at), 'Mobile layout'); }
  };
  const theme = report.theme;
  return (
    <div className="flex min-h-0 flex-1 overflow-hidden bg-slate-100">
      <div className="w-56 shrink-0 overflow-auto border-r border-slate-200 bg-white p-3">
        <div className="mb-2 flex items-center gap-1.5 text-xs font-semibold text-slate-700"><Smartphone className="h-4 w-4" />Mobile layout</div>
        <p className="mb-3 text-[11px] leading-relaxed text-slate-500">Drag visuals onto the phone. Phones show only these, in this order. Filters and slicers work the same.</p>
        <div className="mb-1 text-[11px] font-semibold uppercase tracking-wide text-slate-500">Visuals</div>
        {!page.mobile && <p className="mb-2 rounded bg-blue-50 p-2 text-[11px] text-blue-800">Every visual is on the phone in reading order. Remove or move one to start your own layout.</p>}
        {unplaced.length === 0 && page.mobile && <p className="text-[11px] text-slate-400">Every visual is on the phone.</p>}
        {unplaced.map(v => (
          <div key={v.id} draggable onDragStart={e => { e.dataTransfer.setData(DND, v.id); e.dataTransfer.effectAllowed = 'move'; }}
            className="mb-1 flex cursor-grab items-center gap-1 rounded border border-slate-200 bg-white px-2 py-1.5 text-xs shadow-sm hover:border-blue-300">
            <span className="flex-1 truncate">{v.title || VISUAL_LABEL[v.type]}</span>
            <button type="button" className="rounded p-0.5 text-slate-400 hover:text-blue-600" title="Add to the phone" aria-label={`Add ${v.title || VISUAL_LABEL[v.type]} to the phone`} onClick={() => edit(p => placeVisual(p, v.id), 'Mobile layout')}><Plus className="h-3.5 w-3.5" /></button>
          </div>
        ))}
        {page.mobile && <Btn size="sm" variant="ghost" className="mt-3" onClick={() => edit(resetMobile, 'Reset mobile layout')}><RotateCcw className="h-3.5 w-3.5" />Automatic layout</Btn>}
        <Btn size="sm" className="mt-2 w-full justify-center" onClick={() => useReportUi.getState().set({ mobileEdit: false })}>Back to the desktop layout</Btn>
      </div>
      <div className="min-w-0 flex-1 overflow-auto py-6">
        <div className="mx-auto rounded-[36px] border-[10px] border-slate-800 bg-slate-800 shadow-xl" style={{ width: MOBILE_WIDTH + 20 }}>
          <div className="mx-auto mb-1 h-1.5 w-16 rounded-full bg-slate-600" />
          <div className={cx('rv-themed min-h-[560px] overflow-hidden rounded-[24px] p-2', theme?.dark && 'rv-dark')} style={{ background: theme?.background ?? '#f8fafc' }}
            onDragOver={e => { if (e.dataTransfer.types.includes(DND)) { e.preventDefault(); if (e.target === e.currentTarget) setDropAt(slots.length); } }}
            onDragLeave={e => { if (e.target === e.currentTarget) setDropAt(null); }}
            onDrop={e => drop(slots.length, e)}>
            {slots.length === 0 && <div className="flex h-40 items-center justify-center rounded-lg border-2 border-dashed border-slate-300 text-xs text-slate-400">Drop visuals here</div>}
            {slots.map(({ visual, h }, i) => (
              <MobileSlot key={visual.id} v={visual} h={h} index={i} count={slots.length} dropBefore={dropAt === i}
                onDragOverSlot={() => setDropAt(i)} onDrop={e => drop(i, e)}
                onMove={dir => edit(p => moveVisual(p, visual.id, dir), 'Mobile layout')}
                onRemove={() => edit(p => removeFromMobile(p, visual.id), 'Mobile layout')}
                onResize={nh => edit(p => resizeMobile(p, visual.id, nh), 'Mobile layout')}>
                {renderVisual(visual)}
              </MobileSlot>
            ))}
            {dropAt === slots.length && slots.length > 0 && <div className="h-1 rounded bg-blue-500" />}
          </div>
        </div>
      </div>
    </div>
  );
}

function MobileSlot({ v, h, index, count, dropBefore, onDragOverSlot, onDrop, onMove, onRemove, onResize, children }: {
  v: Visual; h: number; index: number; count: number; dropBefore: boolean;
  onDragOverSlot: () => void; onDrop: (e: React.DragEvent) => void; onMove: (dir: -1 | 1) => void; onRemove: () => void; onResize: (h: number) => void; children: ReactNode;
}) {
  const [live, setLive] = useState<number | null>(null);
  const start = useRef<{ y: number; h: number } | null>(null);
  const height = live ?? h;
  const label = v.title || VISUAL_LABEL[v.type];
  return (
    <div className="mb-2" onDragOver={e => { if (e.dataTransfer.types.includes(DND)) { e.preventDefault(); e.stopPropagation(); onDragOverSlot(); } }} onDrop={e => { e.stopPropagation(); onDrop(e); }}>
      {dropBefore && <div className="mb-1 h-1 rounded bg-blue-500" />}
      <div className="group relative" draggable onDragStart={e => { e.dataTransfer.setData(DND, v.id); e.dataTransfer.effectAllowed = 'move'; }}>
        <div className="absolute right-1 top-1 z-10 flex gap-0.5 rounded bg-white/90 opacity-0 shadow-sm transition-opacity group-hover:opacity-100 focus-within:opacity-100">
          <button type="button" className="rounded p-1 text-slate-500 hover:bg-slate-100 disabled:opacity-30" disabled={index === 0} onClick={() => onMove(-1)} aria-label={`Move ${label} up`}><ArrowUp className="h-3.5 w-3.5" /></button>
          <button type="button" className="rounded p-1 text-slate-500 hover:bg-slate-100 disabled:opacity-30" disabled={index === count - 1} onClick={() => onMove(1)} aria-label={`Move ${label} down`}><ArrowDown className="h-3.5 w-3.5" /></button>
          <button type="button" className="rounded p-1 text-slate-500 hover:bg-red-50 hover:text-red-600" onClick={onRemove} aria-label={`Remove ${label} from the phone`}><X className="h-3.5 w-3.5" /></button>
        </div>
        <div style={{ height }} className="pointer-events-none">{children}</div>
        <div role="separator" aria-orientation="horizontal" aria-label={`Height of ${label}`} aria-valuenow={height} aria-valuemin={MOBILE_MIN_H} aria-valuemax={MOBILE_MAX_H} tabIndex={0}
          className="absolute bottom-0 left-1/2 h-2 w-16 -translate-x-1/2 cursor-ns-resize rounded-full bg-slate-400/0 group-hover:bg-slate-400/60"
          onKeyDown={e => { if (e.key === 'ArrowUp' || e.key === 'ArrowDown') { e.preventDefault(); onResize(h + (e.key === 'ArrowDown' ? 20 : -20)); } }}
          onPointerDown={e => { e.preventDefault(); e.stopPropagation(); (e.target as HTMLElement).setPointerCapture(e.pointerId); start.current = { y: e.clientY, h }; setLive(h); }}
          onPointerMove={e => { if (start.current) setLive(Math.max(MOBILE_MIN_H, Math.min(MOBILE_MAX_H, start.current.h + e.clientY - start.current.y))); }}
          onPointerUp={() => { if (start.current && live !== null && live !== h) onResize(live); start.current = null; setLive(null); }} />
      </div>
    </div>
  );
}

/** The phone layout of a page, presented (used on narrow screens). */
export function PhonePage({ page, renderVisual }: { page: ReportPage; renderVisual: (v: Visual) => ReactNode }) {
  const rows = useMemo(() => phoneRows(page), [page]);
  return (
    <div className="mx-auto flex w-full min-w-0 max-w-[560px] flex-col gap-2.5 md:max-w-[880px]">
      {rows.map(row => (
        <div key={row.items[0].visual.id} className={row.items.length > 1 ? 'grid min-w-0 grid-cols-2 gap-2.5' : 'min-w-0'}>
          {row.items.map(({ visual, h }) => <div key={visual.id} className="min-w-0" style={{ height: Math.max(...row.items.map(x => x.h)) || h }}>{renderVisual(visual)}</div>)}
        </div>
      ))}
    </div>
  );
}
