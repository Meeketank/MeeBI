import { useEffect, useMemo, useState, type ReactNode } from 'react';
import { askConfirm, askText } from '../ask';
import GridLayout, { WidthProvider, type Layout } from 'react-grid-layout';
import {
  BarChart3, BarChartHorizontal, LineChart, AreaChart, PieChart, Donut, ScatterChart, Gauge, Table2, LayoutGrid, SlidersHorizontal, Type, Hash,
  Plus, Trash2, Copy, MoreHorizontal, Printer, Sparkles, Filter, FilterX, TableProperties, Maximize2, X, Layers, Rows, Download, ArrowUp, ArrowDownToLine, MessageSquare, PanelRight, LayoutDashboard, Wand2, ScrollText, Lightbulb,
} from 'lucide-react';
import { useStore, type CrossFilter } from '../../store/store';
import { useUi } from '../../store/ui';
import type { Visual, VisualType, ReportPage, DateLevel } from '../../engine/types';

const DRILL: DateLevel[] = ['year', 'quarter', 'yearMonth', 'day'];
import { newId } from '../../engine/address';
import { Btn, EditableText, EmptyState, Menu, Select, Checkbox, Field, TextInput, cx, ContextMenu, SidePane, useIsMobile } from '../common';
import { FieldList, FieldWell } from '../fields';
import { FilterWell } from '../filters';
import { VisualBody } from './VisualBody';
import { effectiveFilters, wellsFor, VISUAL_LABEL, PALETTE } from './visualData';
import { packLayout } from '../../engine/recommend';
import { runQuery } from '../../engine/query';
import { formatValue } from '../../engine/format';
import { toCsv } from '../../io/csv';
import { downloadBlob } from '../../io/exporter';
import { exportPowerBiFile } from '../shell/fileActions';

const Grid = WidthProvider(GridLayout);

const TYPES: { type: VisualType; icon: ReactNode }[] = [
  { type: 'card', icon: <Hash className="h-4 w-4" /> },
  { type: 'multiCard', icon: <Rows className="h-4 w-4" /> },
  { type: 'column', icon: <BarChart3 className="h-4 w-4" /> },
  { type: 'bar', icon: <BarChartHorizontal className="h-4 w-4" /> },
  { type: 'stackedColumn', icon: <Layers className="h-4 w-4" /> },
  { type: 'line', icon: <LineChart className="h-4 w-4" /> },
  { type: 'area', icon: <AreaChart className="h-4 w-4" /> },
  { type: 'combo', icon: <BarChart3 className="h-4 w-4 text-orange-500" /> },
  { type: 'pie', icon: <PieChart className="h-4 w-4" /> },
  { type: 'donut', icon: <Donut className="h-4 w-4" /> },
  { type: 'treemap', icon: <LayoutDashboard className="h-4 w-4" /> },
  { type: 'scatter', icon: <ScatterChart className="h-4 w-4" /> },
  { type: 'waterfall', icon: <BarChart3 className="h-4 w-4 text-emerald-600" /> },
  { type: 'funnel', icon: <BarChartHorizontal className="h-4 w-4 text-violet-600" /> },
  { type: 'gauge', icon: <Gauge className="h-4 w-4" /> },
  { type: 'table', icon: <Table2 className="h-4 w-4" /> },
  { type: 'matrix', icon: <LayoutGrid className="h-4 w-4" /> },
  { type: 'slicer', icon: <SlidersHorizontal className="h-4 w-4" /> },
  { type: 'text', icon: <Type className="h-4 w-4" /> },
  { type: 'narrative', icon: <ScrollText className="h-4 w-4" /> },
];
const CONVERTIBLE: VisualType[] = ['column', 'bar', 'stackedColumn', 'stackedBar', 'percentColumn', 'line', 'area', 'combo', 'pie', 'donut', 'treemap', 'funnel', 'waterfall', 'table', 'matrix'];

export function ReportView() {
  const reports = useStore(s => s.wb.reports);
  const tables = useStore(s => s.wb.tables);
  const activeReportId = useStore(s => s.activeReportId);
  const activePageId = useStore(s => s.activePageId);
  const selectedId = useStore(s => s.selectedVisualId);
  const cross = useStore(s => s.crossFilter);
  const [presenting, setPresentingState] = useState(false);
  // presentation mode fills the screen; Esc (or leaving full screen) ends it
  const setPresenting = (fn: (p: boolean) => boolean) => setPresentingState(p => {
    const next = fn(p);
    try {
      if (next && !document.fullscreenElement) document.documentElement.requestFullscreen?.().catch(() => undefined);
      if (!next && document.fullscreenElement) document.exitFullscreen?.().catch(() => undefined);
    } catch { /* full screen not allowed */ }
    return next;
  });
  useEffect(() => {
    if (!presenting) return;
    const key = (e: KeyboardEvent) => { if (e.key === 'Escape' && !document.querySelector('[role=dialog]')) { e.preventDefault(); setPresenting(() => false); } };
    const fs = () => { if (!document.fullscreenElement) setPresentingState(false); };
    window.addEventListener('keydown', key);
    document.addEventListener('fullscreenchange', fs);
    return () => { window.removeEventListener('keydown', key); document.removeEventListener('fullscreenchange', fs); };
  }, [presenting]); // eslint-disable-line react-hooks/exhaustive-deps
  const [pageMenu, setPageMenu] = useState<{ x: number; y: number; id: string } | null>(null);
  const mobile = useIsMobile();
  const pane = useUi(u => u.pane);
  const report = reports.find(r => r.id === activeReportId) ?? reports[0];
  const page = report?.pages.find(p => p.id === activePageId) ?? report?.pages[0];
  const selected = page?.visuals.find(v => v.id === selectedId);
  const s = useStore.getState;

  if (!report || !page) {
    return (
      <EmptyState icon={<BarChart3 className="h-6 w-6" />} title="Build an interactive report"
        action={<div className="flex gap-2">
          <Btn variant="primary" onClick={() => s().addReport()}><Plus className="h-4 w-4" />New blank report</Btn>
          {tables[0] && <Btn onClick={() => useUi.getState().open('recommend')}><Wand2 className="h-4 w-4" />Recommended dashboards</Btn>}
        </div>}>
        Reports are dashboards of cards, charts, tables and slicers built on your tables and measures. Everything cross-filters: click a bar to filter the rest of the page.
        {!tables.length && <><br /><br />First create a table from your data (Sheets, select data, then Ctrl+T).</>}
      </EmptyState>
    );
  }

  const setPage = (fn: (p: ReportPage) => ReportPage, label?: string) => s().updatePage(fn, label);
  const onLayout = (layout: Layout[]) => {
    const changed = layout.some(l => { const v = page.visuals.find(x => x.id === l.i); return v && (v.layout.x !== l.x || v.layout.y !== l.y || v.layout.w !== l.w || v.layout.h !== l.h); });
    if (!changed) return;
    setPage(p => ({ ...p, visuals: p.visuals.map(v => { const l = layout.find(x => x.i === v.id); return l ? { ...v, layout: { x: l.x, y: l.y, w: l.w, h: l.h } } : v; }) }), 'Move visual');
  };
  const add = (type: VisualType) => s().addVisual({ type, title: type === 'narrative' ? 'Summary' : undefined, format: { showLegend: true, slicerStyle: type === 'slicer' ? 'list' : undefined } });
  const activeFilters = page.visuals.filter(v => v.type === 'slicer' && v.filters.some(f => f.values?.length)).length + (cross ? 1 : 0);

  return (
    <div className={cx('flex min-h-0 flex-1', presenting && 'fixed inset-0 z-[500] bg-slate-100')}>
      <div className="flex min-w-0 flex-1 flex-col">
        {/* toolbar */}
        <div className="no-print flex items-center gap-1 border-b border-slate-200 bg-white px-2 py-1.5 sm:gap-2 sm:px-3">
          <Menu trigger={() => <button type="button" className="flex max-w-[180px] items-center gap-1 whitespace-nowrap rounded px-1.5 py-1 text-sm font-semibold text-slate-900 hover:bg-slate-100"><span className="truncate">{report.name}</span><MoreHorizontal className="h-4 w-4 text-slate-400" /></button>} items={[
            ...reports.map(r => ({ label: r.name, checked: r.id === report.id, onClick: () => s().setActiveReport(r.id) })),
            { divider: true },
            { label: 'New report', icon: <Plus className="h-4 w-4" />, onClick: () => s().addReport() },
            { label: 'Rename report…', onClick: async () => { const n = await askText('Report name', report.name); if (n?.trim()) s().updateReport(report.id, r => ({ ...r, name: n.trim() }), 'Rename report'); } },
            { label: 'Duplicate report', onClick: () => { const copy = { ...report, id: newId('rp'), name: report.name + ' (copy)', pages: report.pages.map(p => ({ ...p, id: newId('pg'), visuals: p.visuals.map(v => ({ ...v, id: newId('vz') })) })) }; s().commit('Duplicate report', wb => ({ ...wb, reports: [...wb.reports, copy] })); s().setActiveReport(copy.id); } },
            { label: 'Delete report', danger: true, onClick: async () => { if (await askConfirm(`Delete report "${report.name}"?`)) s().deleteReport(report.id); } },
          ]} />
          <div className="mx-1 hidden h-5 w-px bg-slate-200 sm:block" />
          <div className="no-scrollbar flex min-w-0 flex-1 items-center gap-0.5 overflow-x-auto">
            {TYPES.map(t => (
              <button type="button" key={t.type} title={`Add ${VISUAL_LABEL[t.type]}`} onClick={() => add(t.type)} className="flex h-8 w-8 shrink-0 items-center justify-center rounded text-slate-600 hover:bg-blue-50 hover:text-blue-700">{t.icon}</button>
            ))}
          </div>
          {activeFilters > 0 && <Btn size="sm" variant="ghost" title="Clear selections" onClick={() => { s().setCrossFilter(undefined); page.visuals.filter(v => v.type === 'slicer').forEach(v => s().setVisualFiltersSilently(v.id, [])); }}><FilterX className="h-3.5 w-3.5" /><span className="hidden lg:inline">Clear selections</span></Btn>}
          {tables.length > 0 && <Btn size="sm" onClick={() => useUi.getState().open('ask')} title="Ask a question"><MessageSquare className="h-3.5 w-3.5" /><span className="hidden sm:inline">Ask</span></Btn>}
          {tables.length > 0 && <Btn size="sm" onClick={() => useUi.getState().open('insights')} title="Insights found in your data"><Lightbulb className="h-3.5 w-3.5 text-amber-500" /><span className="hidden lg:inline">Insights</span></Btn>}
          {tables.length > 0 && <Btn size="sm" variant="primary" onClick={() => useUi.getState().open('recommend')} title="Auto-generate: pick from dashboards designed for your data, or describe your own"><Wand2 className="h-3.5 w-3.5" /><span className="hidden sm:inline">Auto-generate</span></Btn>}
          {page.visuals.length > 1 && <Btn size="sm" onClick={() => setPage(p => ({ ...p, visuals: packLayout(p.visuals) }), 'Auto-arrange')} title="Auto-arrange: fill the page with no gaps"><LayoutDashboard className="h-3.5 w-3.5" /><span className="hidden lg:inline">Arrange</span></Btn>}
          <Btn size="sm" onClick={() => setPresenting(p => !p)} title={presenting ? 'Exit presentation (Esc)' : 'Presentation mode (full screen)'}><Maximize2 className="h-3.5 w-3.5" /><span className="hidden sm:inline">{presenting ? 'Exit' : 'Present'}</span></Btn>
          <Btn size="sm" className="hidden sm:inline-flex" onClick={() => window.print()} title="Print or save as PDF"><Printer className="h-3.5 w-3.5" />PDF</Btn>
          {tables.length > 0 && <Btn size="sm" onClick={() => exportPowerBiFile(report.id)} title="Export this dashboard and its data model as a Power BI project (.pbip) that opens in Power BI Desktop"><Download className="h-3.5 w-3.5" /><span className="hidden sm:inline">Power BI</span></Btn>}
          {!presenting && <Btn size="sm" variant="primary" className="md:hidden" title={selected ? 'Edit visual' : 'Page filters'} onClick={() => useUi.getState().setPane('right')}><PanelRight className="h-3.5 w-3.5" />{selected ? 'Edit' : 'Filters'}</Btn>}
        </div>

        {/* canvas */}
        <div className="print-area min-h-0 flex-1 overflow-auto bg-slate-100 p-2 sm:p-3" onMouseDown={e => { if (e.target === e.currentTarget) { s().selectVisual(undefined); } }}>
          {page.visuals.length === 0 ? (
            <EmptyState icon={<Plus className="h-6 w-6" />} title="This page is empty"
              action={<div className="flex flex-wrap justify-center gap-2">
                {(['card', 'column', 'line', 'table', 'slicer'] as VisualType[]).map(t => <Btn key={t} onClick={() => add(t)}>{TYPES.find(x => x.type === t)?.icon}{VISUAL_LABEL[t]}</Btn>)}
                {tables[0] && <Btn variant="primary" onClick={() => useUi.getState().open('recommend')}><Sparkles className="h-4 w-4" />Auto-generate</Btn>}
              </div>}>
              Add a visual from the toolbar, then drag fields onto it from the pane on the right.
            </EmptyState>
          ) : mobile ? (
            <div className="flex flex-col gap-3">
              {[...page.visuals].sort((a, b) => a.layout.y - b.layout.y || a.layout.x - b.layout.x).map(v => (
                <div key={v.id} style={{ height: v.type === 'card' ? 110 : Math.max(160, Math.min(420, v.layout.h * 44)) }}>
                  <VisualFrame v={v} page={page} selected={v.id === selectedId && !presenting} cross={cross} presenting={presenting} />
                </div>
              ))}
            </div>
          ) : (
            <Grid className="layout" cols={12} rowHeight={36} margin={[12, 12]} containerPadding={[0, 0]} compactType="vertical"
              layout={page.visuals.map(v => ({ i: v.id, ...v.layout, minW: 2, minH: 2 }))}
              draggableHandle=".visual-drag" onDragStop={onLayout} onResizeStop={onLayout} isDraggable={!presenting} isResizable={!presenting}>
              {page.visuals.map(v => (
                <div key={v.id}>
                  <VisualFrame v={v} page={page} selected={v.id === selectedId && !presenting} cross={cross} presenting={presenting} />
                </div>
              ))}
            </Grid>
          )}
        </div>

        {/* page tabs */}
        <div className="no-print no-scrollbar flex h-9 shrink-0 items-stretch overflow-x-auto border-t border-slate-200 bg-slate-50">
          {report.pages.map(p => (
            <button type="button" key={p.id} onClick={() => s().setActiveReport(report.id, p.id)} onContextMenu={e => { e.preventDefault(); setPageMenu({ x: e.clientX, y: e.clientY, id: p.id }); }}
              onDoubleClick={async () => { const n = await askText('Page name', p.name); if (n?.trim()) s().updateReport(report.id, r => ({ ...r, pages: r.pages.map(x => (x.id === p.id ? { ...x, name: n.trim() } : x)) }), 'Rename page'); }}
              className={cx('shrink-0 whitespace-nowrap border-r border-slate-200 px-4 text-[13px]', p.id === page.id ? 'bg-white font-semibold text-blue-700 shadow-[inset_0_-2px_0_#2563eb]' : 'text-slate-600 hover:bg-slate-100')}>{p.name}</button>
          ))}
          <button type="button" title="New page" onClick={() => s().addPage()} className="flex w-9 items-center justify-center text-slate-500 hover:bg-slate-200"><Plus className="h-4 w-4" /></button>
          {pageMenu && <ContextMenu x={pageMenu.x} y={pageMenu.y} onClose={() => setPageMenu(null)} items={[
            { label: 'Rename', onClick: async () => { const pg = report.pages.find(x => x.id === pageMenu.id)!; const n = await askText('Page name', pg.name); if (n?.trim()) s().updateReport(report.id, r => ({ ...r, pages: r.pages.map(x => (x.id === pg.id ? { ...x, name: n.trim() } : x)) }), 'Rename page'); } },
            { label: 'Duplicate', onClick: () => { const pg = report.pages.find(x => x.id === pageMenu.id)!; const copy = { ...pg, id: newId('pg'), name: pg.name + ' (copy)', visuals: pg.visuals.map(v => ({ ...v, id: newId('vz') })) }; s().updateReport(report.id, r => ({ ...r, pages: [...r.pages, copy] }), 'Duplicate page'); s().setActiveReport(report.id, copy.id); } },
            { label: 'Delete', danger: true, disabled: report.pages.length <= 1, onClick: async () => { if (await askConfirm('Delete this page?')) { s().updateReport(report.id, r => ({ ...r, pages: r.pages.filter(x => x.id !== pageMenu.id) }), 'Delete page'); s().setActiveReport(report.id); } } },
          ]} />}
        </div>
      </div>

      {!presenting && (
        <SidePane side="right" width={320} open={pane === 'right'} onClose={() => useUi.getState().setPane(null)} title={selected ? 'Visual' : 'Page'} className="flex flex-col bg-white">
          {selected ? <VisualPane key={selected.id} v={selected} /> : <PagePane page={page} />}
        </SidePane>
      )}
    </div>
  );
}

function VisualFrame({ v, page, selected, cross, presenting }: { v: Visual; page: ReportPage; selected: boolean; cross?: CrossFilter; presenting: boolean }) {
  const [tableView, setTableView] = useState(false);
  const model0 = useStore(st => st.model);
  // date drill-down: year → quarter → month → day
  const cat = v.category[0];
  const canDrill = !!cat && !!cat.dateLevel && DRILL.includes(cat.dateLevel) && cat.dateLevel !== 'day' && model0.columnType(cat) === 'date' && !['slicer', 'card', 'multiCard', 'gauge', 'text', 'matrix'].includes(v.type);
  const [drillMode, setDrillMode] = useState(false);
  const [drill, setDrill] = useState<{ level: DateLevel; key: string; label: string }[]>([]);
  const shown: Visual = useMemo(() => {
    if (!drill.length || !cat) return v;
    const last = drill[drill.length - 1];
    return { ...v, category: [{ ...cat, dateLevel: DRILL[DRILL.indexOf(last.level) + 1] }, ...v.category.slice(1)] };
  }, [v, drill, cat]);
  const filters = useMemo(() => [...effectiveFilters(page, v, cross), ...drill.map(d => ({ field: { ...cat!, dateLevel: d.level }, values: [d.key] }))], [page, v, cross, drill, cat]);
  const onCross = (cf?: CrossFilter) => {
    const level = shown.category[0]?.dateLevel;
    if (drillMode && canDrill && cf && level && level !== 'day') {
      const key = cf.filters[0]?.values[0];
      if (key) { setDrill(d => [...d, { level, key, label: key }]); return; }
    }
    useStore.getState().setCrossFilter(cf);
  };
  const s = useStore.getState;
  const model = useStore(st => st.model);
  const title = v.title ?? (v.type === 'text' ? '' : autoTitle(v, model));
  const exportData = () => {
    const res = runQuery(model, { category: v.category, series: v.series, values: [...v.values, ...(v.secondary ?? [])], filters });
    const head = [...v.category.map(c => model.fieldLabel(c)), ...(v.series ? [model.fieldLabel(v.series)] : []), ...[...v.values, ...(v.secondary ?? [])].map(f => model.fieldLabel(f))];
    const rows = res.rows.map(r => [...r.keys.map(k => k.label), ...(v.series ? [r.series?.label ?? ''] : []), ...r.values.map(x => (x === null ? '' : typeof x === 'number' ? String(x) : formatValue(x).text))]);
    downloadBlob(new Blob(['﻿' + toCsv([head, ...rows])], { type: 'text/csv' }), `${title || 'visual'}.csv`);
  };
  const hasFilters = v.filters.some(f => f.values || f.op) && v.type !== 'slicer';
  return (
    <div onMouseDown={() => { if (!presenting) s().selectVisual(v.id); }}
      className={cx('group flex h-full flex-col overflow-hidden rounded-xl border bg-white shadow-sm', selected ? 'border-blue-500 ring-2 ring-blue-500/30' : 'border-slate-200 hover:border-slate-300')}>
      <div className={cx('visual-drag flex shrink-0 items-center gap-1 px-3 pt-2', !presenting && 'cursor-move')} style={{ minHeight: title || !presenting ? 28 : 8 }}>
        <span className="flex-1 truncate text-[13px] font-semibold text-slate-800">{title}</span>
        {hasFilters && <span title="This visual has its own filters"><Filter className="h-3 w-3 text-blue-600" /></span>}
        {canDrill && (
          <span className="no-print flex items-center" onMouseDown={e => e.stopPropagation()}>
            {drill.length > 0 && <button type="button" title="Drill up" onClick={() => setDrill(d => d.slice(0, -1))} className="rounded p-1 text-blue-700 hover:bg-blue-50"><ArrowUp className="h-3.5 w-3.5" /></button>}
            <button type="button" title={drillMode ? 'Drill mode on: click a bar to drill into it' : 'Turn on drill down'} onClick={() => setDrillMode(m => !m)} className={cx('rounded p-1', drillMode ? 'bg-blue-100 text-blue-700' : 'text-slate-400 hover:bg-slate-100')}><ArrowDownToLine className="h-3.5 w-3.5" /></button>
          </span>
        )}
        {cross?.visualId === v.id && <button type="button" title="Clear the selection" onMouseDown={e => e.stopPropagation()} onClick={() => s().setCrossFilter(undefined)} className="rounded px-1.5 text-[10px] font-medium text-blue-700 hover:bg-blue-50">Clear</button>}
        {!presenting && (
          <span className={cx('no-print flex transition-opacity md:opacity-0 md:group-hover:opacity-100', selected && 'md:opacity-100')} onMouseDown={e => e.stopPropagation()}>
            {v.type !== 'text' && v.type !== 'slicer' && v.type !== 'table' && v.type !== 'matrix' && <button type="button" title={tableView ? 'Show chart' : 'Show as table'} onClick={() => setTableView(t => !t)} className="rounded p-1 text-slate-400 hover:bg-slate-100 hover:text-slate-700"><TableProperties className="h-3.5 w-3.5" /></button>}
            <Menu align="end" trigger={() => <span className="flex rounded p-1 text-slate-400 hover:bg-slate-100 hover:text-slate-700"><MoreHorizontal className="h-3.5 w-3.5" /></span>} items={[
              ...(v.type !== 'text' && v.type !== 'slicer' ? [{ label: 'Export data (CSV)', icon: <Download className="h-4 w-4" />, onClick: exportData }] : []),
              { label: 'Duplicate', icon: <Copy className="h-4 w-4" />, onClick: () => s().addVisual({ ...v, id: undefined as unknown as string, layout: { ...v.layout, y: v.layout.y + v.layout.h } }) },
              ...(CONVERTIBLE.includes(v.type) ? [{ label: 'Change type', submenu: CONVERTIBLE.filter(t => t !== v.type).map(t => ({ label: VISUAL_LABEL[t], onClick: () => s().updateVisual(v.id, x => ({ ...x, type: t }), 'Change visual type') })) }] : []),
              { divider: true as const },
              { label: 'Delete', icon: <Trash2 className="h-4 w-4" />, danger: true, onClick: () => s().deleteVisual(v.id) },
            ]} />
          </span>
        )}
      </div>
      <div className="min-h-0 flex-1 pb-1" onMouseDown={e => { if (presenting) e.stopPropagation(); }}>
        <VisualBody visual={shown} filters={filters} cross={cross} onCross={onCross} showTable={tableView} />
      </div>
    </div>
  );
}

function autoTitle(v: Visual, model: ReturnType<typeof useStore.getState>['model']): string {
  const vals = v.values.map(f => model.fieldLabel(f));
  if (v.type === 'slicer') return v.category[0] ? model.fieldLabel(v.category[0]) : '';
  if (v.type === 'card' || v.type === 'gauge') return vals[0] ?? '';
  if (!vals.length) return v.category.map(c => model.fieldLabel(c)).join(', ');
  const by = v.category.map(c => model.fieldLabel(c)).concat(v.series ? [model.fieldLabel(v.series)] : []);
  return `${vals.join(', ')}${by.length ? ' by ' + by.join(' and ') : ''}`;
}

function VisualPane({ v }: { v: Visual }) {
  const [tab, setTab] = useState<'data' | 'format' | 'filters'>('data');
  const s = useStore.getState;
  const upd = (fn: (x: Visual) => Visual, label?: string) => s().updateVisual(v.id, fn, label);
  const wells = wellsFor(v.type);
  const fmt = v.format;
  return (
    <>
      <div className="flex items-center gap-2 border-b border-slate-200 px-3 py-2">
        <span className="text-xs font-semibold uppercase tracking-wide text-slate-500">{VISUAL_LABEL[v.type]}</span>
        <div className="flex-1" />
        {CONVERTIBLE.includes(v.type) && (
          <select value={v.type} onChange={e => upd(x => ({ ...x, type: e.target.value as VisualType }), 'Change visual type')} className="rounded border border-slate-200 px-1 py-0.5 text-xs" aria-label="Visual type">
            {CONVERTIBLE.map(t => <option key={t} value={t}>{VISUAL_LABEL[t]}</option>)}
          </select>
        )}
        <button type="button" className="rounded p-1 text-slate-400 hover:bg-slate-100" onClick={() => s().selectVisual(undefined)} title="Close"><X className="h-4 w-4" /></button>
      </div>
      <div className="flex border-b border-slate-200 px-3">
        {(['data', 'format', 'filters'] as const).map(t => <button type="button" key={t} onClick={() => setTab(t)} className={cx('-mb-px border-b-2 px-3 py-2 text-xs font-medium capitalize', tab === t ? 'border-blue-600 text-blue-700' : 'border-transparent text-slate-500 hover:text-slate-800')}>{t}</button>)}
      </div>
      {tab === 'data' && (
        <div className="flex min-h-0 flex-1 flex-col">
          <div className="max-h-[55%] overflow-auto border-b border-slate-200 p-3">
            {v.type === 'text' && <p className="text-xs text-slate-500">Text boxes have no data. Edit the text in the Format tab.</p>}
            {wells.category && <FieldWell label={wells.category} role="category" fields={v.category} max={wells.maxCategory} onChange={category => upd(x => ({ ...x, category }))} />}
            {wells.series && <FieldWell label={wells.series} role="category" fields={v.series ? [v.series] : []} max={1} onChange={f => upd(x => ({ ...x, series: f[0] }))} />}
            {wells.values && <FieldWell label={wells.values} role="value" fields={v.values} max={wells.maxValues} onChange={values => upd(x => ({ ...x, values }))} />}
            {wells.secondary && <FieldWell label={wells.secondary} role="value" fields={v.secondary ?? []} max={wells.maxSecondary} onChange={secondary => upd(x => ({ ...x, secondary }))} />}
          </div>
          <div className="min-h-0 flex-1 p-3">
            <div className="mb-2 text-[11px] font-semibold uppercase tracking-wide text-slate-500">Fields: drag into the wells</div>
            <div className="h-[calc(100%-22px)]"><FieldList /></div>
          </div>
        </div>
      )}
      {tab === 'format' && (
        <div className="flex-1 space-y-3 overflow-auto p-3">
          <Field label="Title"><TextInput value={v.title ?? ''} placeholder="Automatic" onChange={e => upd(x => ({ ...x, title: e.target.value || undefined }), 'Title')} /></Field>
          {v.type === 'text' && (
            <Field label="Text" hint="Use # for headings and **bold**.">
              <textarea value={fmt.text ?? ''} rows={6} onChange={e => upd(x => ({ ...x, format: { ...x.format, text: e.target.value } }), 'Text')} className="w-full rounded-md border border-slate-300 p-2 text-sm focus:border-blue-500 focus:outline-none" />
            </Field>
          )}
          {(v.type === 'text' || v.type === 'card') && <Field label="Font size"><TextInput type="number" min={10} max={96} value={fmt.fontSize ?? (v.type === 'card' ? 32 : 14)} onChange={e => upd(x => ({ ...x, format: { ...x.format, fontSize: +e.target.value || undefined } }))} /></Field>}
          {v.type === 'slicer' && <Field label="Style"><Select value={fmt.slicerStyle ?? 'list'} onChange={val => upd(x => ({ ...x, format: { ...x.format, slicerStyle: val as 'list' } }))} options={[{ value: 'list', label: 'List' }, { value: 'buttons', label: 'Buttons' }, { value: 'dropdown', label: 'Dropdown' }, { value: 'between', label: 'Between (range of numbers or dates)' }]} /></Field>}
          {v.type === 'gauge' && <Field label="Maximum (when no target field)"><TextInput type="number" value={fmt.target ?? ''} onChange={e => upd(x => ({ ...x, format: { ...x.format, target: e.target.value ? +e.target.value : undefined } }))} /></Field>}
          {!['text', 'slicer'].includes(v.type) && (
            <Field label="Number format" hint="Excel format code, e.g. #,##0 or 0.0%. Leave empty to use the field's format.">
              <TextInput className="font-mono" value={fmt.numberFormat ?? ''} placeholder="Automatic" onChange={e => upd(x => ({ ...x, format: { ...x.format, numberFormat: e.target.value || undefined } }))} />
            </Field>
          )}
          {!['text', 'slicer', 'card', 'multiCard', 'gauge'].includes(v.type) && (
            <>
              <Checkbox checked={!!fmt.showLabels} onChange={b => upd(x => ({ ...x, format: { ...x.format, showLabels: b } }))} label="Data labels" className="flex" />
              <Checkbox checked={fmt.showLegend !== false} onChange={b => upd(x => ({ ...x, format: { ...x.format, showLegend: b } }))} label="Legend" className="flex" />
              {['line', 'area', 'column', 'bar', 'combo'].includes(v.type) && !v.series && (
                <>
                  <Checkbox checked={!!fmt.trend} onChange={b => upd(x => ({ ...x, format: { ...x.format, trend: b } }))} label="Trend line" className="flex" />
                  <Field label="Forecast periods"><TextInput type="number" min={0} max={36} placeholder="0" value={fmt.forecast ?? ''} onChange={e => upd(x => ({ ...x, format: { ...x.format, forecast: +e.target.value || undefined } }))} /></Field>
                </>
              )}
              {v.type === 'table' && <Checkbox checked={!!fmt.colorScale} onChange={b => upd(x => ({ ...x, format: { ...x.format, colorScale: b } }))} label="Colour scale on values" className="flex" />}
              <Field label="Sort by">
                <Select value={v.sort ? `${v.sort.by}:${v.sort.dir}` : ''} onChange={val => upd(x => ({ ...x, sort: val ? { by: val.split(':')[0] as 'value', dir: val.split(':')[1] as 'asc' } : undefined }))}
                  options={[{ value: '', label: 'Automatic' }, { value: 'value:desc', label: 'Value, largest first' }, { value: 'value:asc', label: 'Value, smallest first' }, { value: 'category:asc', label: 'Category, A to Z' }, { value: 'category:desc', label: 'Category, Z to A' }]} />
              </Field>
              <Field label="Show top N categories"><TextInput type="number" min={0} placeholder="All" value={v.topN ?? ''} onChange={e => upd(x => ({ ...x, topN: +e.target.value || undefined }))} /></Field>
              <Field group label="Colour (single series)">
                <div className="flex flex-wrap gap-1">
                  {PALETTE.map(c => <button type="button" key={c} onClick={() => upd(x => ({ ...x, format: { ...x.format, color: c } }))} className={cx('h-6 w-6 rounded border-2', fmt.color === c ? 'border-slate-900' : 'border-transparent')} style={{ background: c }} title={c} />)}
                  <button type="button" onClick={() => upd(x => ({ ...x, format: { ...x.format, color: undefined } }))} className="h-6 rounded border border-slate-200 px-2 text-[10px] text-slate-500">Auto</button>
                </div>
              </Field>
            </>
          )}
        </div>
      )}
      {tab === 'filters' && (
        <div className="flex-1 overflow-auto p-3">
          <p className="mb-3 text-xs text-slate-500">Filters here apply only to this visual. Page filters and slicers apply to every visual on the page.</p>
          <FilterWell label="Visual filters" filters={v.type === 'slicer' ? [] : v.filters} onChange={filters => upd(x => ({ ...x, filters }), 'Visual filter')} />
        </div>
      )}
    </>
  );
}

function PagePane({ page }: { page: ReportPage }) {
  const s = useStore.getState;
  return (
    <div className="flex min-h-0 flex-1 flex-col">
      <div className="border-b border-slate-200 p-3">
        <div className="mb-1 text-[11px] font-semibold uppercase tracking-wide text-slate-500">Page</div>
        <EditableText value={page.name} onChange={n => s().updatePage(p => ({ ...p, name: n }), 'Rename page')} className="text-sm font-medium text-slate-800" />
      </div>
      <div className="border-b border-slate-200 p-3">
        <FilterWell label="Filters on this page" filters={page.filters} onChange={filters => s().updatePage(p => ({ ...p, filters }), 'Page filter')} />
        <p className="text-[11px] text-slate-500">Tip: click a visual to edit it. Click a bar, slice or table row to cross-filter the page; click it again to clear.</p>
      </div>
      <div className="min-h-0 flex-1 p-3">
        <div className="mb-2 text-[11px] font-semibold uppercase tracking-wide text-slate-500">Fields</div>
        <div className="h-[calc(100%-22px)]"><FieldList /></div>
      </div>
    </div>
  );
}
