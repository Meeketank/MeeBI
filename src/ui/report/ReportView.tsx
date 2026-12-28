import { useEffect, useLayoutEffect, useMemo, useRef, useState, type CSSProperties, type ReactNode } from 'react';
import { OnScreen } from './onScreen';
import { createPortal } from 'react-dom';
import { guardCsvRows, csvMode } from '../../security/csvSafety';
import { openExternal } from '../../security/links';
import { askConfirm, askText } from '../ask';
import GridLayout, { WidthProvider, type Layout } from 'react-grid-layout';
import { CanvasLayers, PageFrame } from './pageDesign';
import {
  BarChart3,
  Plus, Minus, Trash2, Copy, MoreHorizontal, Printer, Sparkles, Filter, FilterX, TableProperties, Maximize2, Download, ArrowUp, ArrowDownToLine, MessageSquare, PanelRight, LayoutDashboard, Wand2, Lightbulb,
  Palette, MonitorPlay, ImageDown, FileDown, ArrowLeft, MessageCircle, EyeOff, Timer, Check, X,
  Bookmark, Eye, Gauge as PerfIcon, Smartphone, ChevronDown, Calculator, FileText, GripVertical, MoveRight, Lock, Unlock,
  Hash, Binary, ExternalLink, Workflow, Sheet as SheetIcon, Code2,
} from 'lucide-react';
import { useStore, type CrossFilter } from '../../store/store';
import { useUi } from '../../store/ui';
import type { Visual, VisualType, ReportPage, DateLevel, Report, ReportTheme, VisualFilter } from '../../engine/types';
import { newId } from '../../engine/address';
import { Btn, EmptyState, Menu, cx, ContextMenu, SidePane, useIsMobile, VisualErrorBoundary, type MenuItem } from '../common';
import { VisualBody, type PointEvent } from './VisualBody';
import { effectiveFilters, VISUAL_LABEL, ThemeContext, highlights } from './visualData';
import { VisualPane, PagePane, CONVERTIBLE } from './ReportPanes';
import { packLayout } from '../../engine/recommend';
import { runQuery, resolveTopNFilters, distinctValues } from '../../engine/query';
import { keepOnly, excludeItem, excludeField, pointUrl } from '../../engine/pointActions';
import { formatValue } from '../../engine/format';
import { DEFAULT_THEME, THEMES } from '../../engine/reportTheme';
import { drillTargets, addSlicerToAllPages, copyVisualToAllPages, syncGroupFor } from '../../engine/reportOps';
import { toCsv } from '../../io/csv';
import { downloadBlob } from '../../io/exporter';
import { exportPowerBiFile } from '../shell/fileActions';
import { withLoading } from '../shell/Loading';
import { addSheet } from '../../engine/workbook';
import { openCodeStudio } from '../code/nav';
import { showLineage } from '../data/lineageNav';
import { NO_DRILL, extraCsv } from './MoreVisuals';
import { PY_VISUAL_SAMPLE, R_VISUAL_SAMPLE } from './ScriptVisual';
import { ShowMeDialog } from './Recommend';
import { ViewAsButton, useVisualExtras, DataPointTable } from './reportExtras';
import { GALLERY, VISUAL_ICON, VISUAL_DND, FIELD_DND, VISUAL_MOVE_DND, ADD_VISUAL_EVENT, fieldVisual, addFieldTo, type AddVisualDetail } from './visualGallery';
import { usePlayAxis } from './PlayAxis';
import { ButtonFrame, ButtonFormat, SelectionPane, BookmarksPane, bookmarkItems, buttonText, BUTTON_PRESETS } from './ReportNav';
import { useReportUi, usePerfProbe } from './perf';
import { FiltersPane, PerfPane, MobileCanvas, PhonePage } from './ViewPanes';
// picture and PDF making loads only when someone exports
const capture = () => import('./capture');

/** Visuals whose data points offer Keep only, Exclude and a web link (the ones drawn from grouped rows). */
const POINT_ACTION_TYPES: VisualType[] = ['bar', 'column', 'stackedBar', 'stackedColumn', 'percentColumn', 'percentBar', 'line', 'area', 'stackedArea', 'percentArea', 'combo', 'comboStacked', 'pie', 'donut', 'treemap', 'funnel', 'waterfall', 'table', 'heatmap', 'scatter', 'filledMap', 'map', 'ribbon', 'bullet'];

const DRILL: DateLevel[] = ['year', 'quarter', 'yearMonth', 'day'];
const Grid = WidthProvider(GridLayout);

const TYPES: { type: VisualType; icon: ReactNode }[] = GALLERY.flatMap(g => g.types).map(type => ({ type, icon: VISUAL_ICON[type] }));

/** Starting sizes (grid columns and rows) for visuals that need more room than the default. */
const START_SIZE: Partial<Record<VisualType, [number, number]>> = { filledMap: [6, 9], map: [6, 9], sankey: [8, 9], gantt: [12, 8], keyInfluencers: [8, 9], qa: [6, 9], heatmap: [6, 8], button: [2, 2], python: [6, 9], rScript: [6, 9] };

type Mode = 'edit' | 'present' | 'kiosk';

/** CSS variables and classes that carry the report theme into the canvas. */
function themeStyle(t: ReportTheme): CSSProperties {
  return { background: t.background, '--rv-fg': t.foreground, '--rv-muted': t.muted, '--rv-card': t.card, '--rv-border': t.border, '--rv-accent': t.accent, '--rv-grid': t.grid } as CSSProperties;
}

/**
 * The report view starts again when the first page appears or the last one goes: the empty state
 * returns before the canvas's hooks run, and React needs the same hooks on every render.
 */
export function ReportView() {
  const hasPage = useStore(s => { const r = s.wb.reports.find(x => x.id === s.activeReportId) ?? s.wb.reports[0]; return !!r?.pages?.length; });
  return <ReportViewBody key={hasPage ? 'page' : 'empty'} />;
}

function ReportViewBody() {
  const reports = useStore(s => s.wb.reports);
  const tables = useStore(s => s.wb.tables);
  const activeReportId = useStore(s => s.activeReportId);
  const activePageId = useStore(s => s.activePageId);
  const selectedId = useStore(s => s.selectedVisualId);
  const cross = useStore(s => s.crossFilter);
  const drill = useStore(s => s.drill);
  const [mode, setModeState] = useState<Mode>('edit');
  const presenting = mode !== 'edit';
  const [canvasZoom, setCanvasZoom] = useState(1);
  // Ctrl+wheel and a trackpad pinch over the canvas zoom the canvas only. Native listener: React's onWheel is passive, so it could not stop the browser zooming the whole page too
  const canvasBox = useRef<HTMLDivElement>(null);
  useEffect(() => {
    const el = canvasBox.current;
    if (!el) return;
    const wheel = (e: WheelEvent) => {
      if (!e.ctrlKey && !e.metaKey) return;
      e.preventDefault();
      setCanvasZoom(z => Math.max(0.5, Math.min(2.0, Math.round((z + (e.deltaY < 0 ? 0.05 : -0.05)) * 100) / 100)));
    };
    el.addEventListener('wheel', wheel, { passive: false });
    return () => el.removeEventListener('wheel', wheel);
  });
  const [exporting, setExporting] = useState(false);
  const exportRef = useRef<HTMLDivElement>(null);
  // presentation and kiosk modes fill the screen; Esc (or leaving full screen) ends them
  const setMode = (next: Mode) => setModeState(() => {
    try {
      if (next !== 'edit' && !document.fullscreenElement) document.documentElement.requestFullscreen?.().catch(() => undefined);
      if (next === 'edit' && document.fullscreenElement) document.exitFullscreen?.().catch(() => undefined);
    } catch { /* full screen not allowed */ }
    if (next !== 'edit') useStore.getState().selectVisual(undefined);
    return next;
  });
  useEffect(() => {
    if (!presenting) return;
    const key = (e: KeyboardEvent) => { if (e.key === 'Escape' && !document.querySelector('[role=dialog]')) { e.preventDefault(); setMode('edit'); } };
    const fs = () => { if (!document.fullscreenElement) setModeState('edit'); };
    window.addEventListener('keydown', key);
    document.addEventListener('fullscreenchange', fs);
    return () => { window.removeEventListener('keydown', key); document.removeEventListener('fullscreenchange', fs); };
  }, [presenting]); // eslint-disable-line react-hooks/exhaustive-deps
  const [pageMenu, setPageMenu] = useState<{ x: number; y: number; id: string } | null>(null);
  // the page tab a visual is being dragged over (to move it there), or 'new' for the New page button
  const [dropTab, setDropTab] = useState<string | null>(null);
  // pages picked with Shift-click (a run) or Ctrl-click (one at a time), besides the open page
  const [pickedPages, setPickedPages] = useState<string[]>([]);
  const [showMe, setShowMe] = useState(false);
  // the right-hand pane shows the visual or page settings, or the Bookmarks or Selection pane
  const [sidePane, setSidePane] = useState<'props' | 'bookmarks' | 'selection'>('props');
  const togglePane = (which: 'bookmarks' | 'selection') => { setSidePane(cur => (cur === which ? 'props' : which)); useUi.getState().setPane('right'); };
  const mobile = useIsMobile();
  const pane = useUi(u => u.pane);
  const viewUi = { ...useReportUi.getState(), filtersPane: useReportUi(u => u.filtersPane), perfPane: useReportUi(u => u.perfPane), mobileEdit: useReportUi(u => u.mobileEdit) };
  const report = reports.find(r => r.id === activeReportId) ?? reports[0];
  const page = report?.pages?.find(p => p.id === activePageId) ?? report?.pages?.[0];
  const selected = page?.visuals?.find(v => v.id === selectedId);
  const theme = report?.theme ?? DEFAULT_THEME;
  const s = useStore.getState;
  const [pageLoading, setPageLoading] = useState(true);
  const [focusedVisualId, setFocusedVisualId] = useState<string | null>(null);
  const [spotlightVisualId, setSpotlightVisualId] = useState<string | null>(null);
  const [marquee, setMarquee] = useState<{ x1: number; y1: number; x2: number; y2: number } | null>(null);
  const marqueeStart = useRef<{ x: number; y: number } | null>(null);

  useEffect(() => {
    const key = (e: KeyboardEvent) => {
      if (e.key === 'Escape') {
        if (focusedVisualId) { setFocusedVisualId(null); e.preventDefault(); }
        else if (spotlightVisualId) { setSpotlightVisualId(null); e.preventDefault(); }
        else if (s().crossFilter) { s().setCrossFilter(undefined); e.preventDefault(); }
      }
    };
    window.addEventListener('keydown', key);
    return () => window.removeEventListener('keydown', key);
  }, [focusedVisualId, spotlightVisualId]);

  useEffect(() => {
    setFocusedVisualId(null);
    setSpotlightVisualId(null);
  }, [activePageId]);

  useEffect(() => {
    const onMove = (e: MouseEvent) => {
      if (!marqueeStart.current || !exportRef.current) return;
      // text is being selected (to copy): no selection box
      const sel = window.getSelection();
      if (sel && !sel.isCollapsed && sel.toString().trim()) { marqueeStart.current = null; setMarquee(null); return; }
      const host = exportRef.current.getBoundingClientRect();
      const localX = (e.clientX - host.left) / canvasZoom;
      const localY = (e.clientY - host.top) / canvasZoom;
      setMarquee(m => (m ? { ...m, x2: localX, y2: localY } : null));
    };
    const onUp = () => {
      if (marqueeStart.current && marquee && exportRef.current) {
        const mx1 = Math.min(marquee.x1, marquee.x2);
        const mx2 = Math.max(marquee.x1, marquee.x2);
        const my1 = Math.min(marquee.y1, marquee.y2);
        const my2 = Math.max(marquee.y1, marquee.y2);
        if (mx2 - mx1 > 8 || my2 - my1 > 8) {
          const visualEls = exportRef.current.querySelectorAll<HTMLElement>('[data-visual-id]');
          const host = exportRef.current.getBoundingClientRect();
          let hitId: string | undefined;
          visualEls.forEach(el => {
            if (hitId) return;
            const r = el.getBoundingClientRect();
            const vx1 = (r.left - host.left) / canvasZoom;
            const vx2 = (r.right - host.left) / canvasZoom;
            const vy1 = (r.top - host.top) / canvasZoom;
            const vy2 = (r.bottom - host.top) / canvasZoom;
            if (mx1 < vx2 && mx2 > vx1 && my1 < vy2 && my2 > vy1) {
              hitId = el.dataset.visualId;
            }
          });
          if (hitId) s().selectVisual(hitId);
        }
      }
      marqueeStart.current = null;
      setMarquee(null);
    };
    window.addEventListener('mousemove', onMove);
    window.addEventListener('mouseup', onUp);
    return () => {
      window.removeEventListener('mousemove', onMove);
      window.removeEventListener('mouseup', onUp);
    };
  }, [canvasZoom, marquee]);

  useEffect(() => {
    setPageLoading(true);
    const t = setTimeout(() => {
      setPageLoading(false);
    }, 120);
    return () => clearTimeout(t);
  }, [activeReportId, activePageId]);

  const shownPages = report?.pages ? report.pages.filter(p => !presenting || (!p.hidden && !p.tooltip && !p.drillThrough) || p.id === page?.id) : [];
  const picked = report?.pages ? pickedPages.filter(id => report.pages.some(p => p.id === id)) : [];
  const pickPage = (e: React.MouseEvent, id: string) => {
    if (!report || !page) return;
    if (e.shiftKey) {
      const a = shownPages.findIndex(p => p.id === page.id), b = shownPages.findIndex(p => p.id === id);
      setPickedPages(shownPages.slice(Math.min(a, b), Math.max(a, b) + 1).map(p => p.id));
      return;
    }
    if (e.ctrlKey || e.metaKey) {
      const cur = picked.length ? picked : [page.id];
      setPickedPages(cur.includes(id) ? cur.filter(x => x !== id) : [...cur, id]);
      return;
    }
    setPickedPages([]);
    s().setActiveReport(report.id, id);
  };
  /** Delete pages; one page always stays. Undo brings them back. */
  const deletePages = async (ids: string[]) => {
    if (!report) return;
    if (report.pages.length <= 1) {
      s().toast('A report keeps at least one page, so the last page cannot be deleted.', 'info');
      return;
    }
    let toDelete = ids;
    if (toDelete.length >= report.pages.length) {
      // Keep at least one page (preserve currently active page, or first page)
      const keepPage = report.pages.find(p => !toDelete.includes(p.id)) ?? (page ? page : report.pages[0]);
      toDelete = toDelete.filter(id => id !== keepPage.id);
      if (!toDelete.length) {
        s().toast('A report keeps at least one page.', 'info');
        return;
      }
    }
    const gone = new Set(toDelete);
    const keep = report.pages.filter(p => !gone.has(p.id));
    const openId = page && !gone.has(page.id) ? page.id : (keep[0]?.id ?? report.pages[0].id);

    const hasBigOrHeavy = tables.some(t => t.big || (t.endRow - t.headerRow > 50_000));
    const ui = useUi.getState();
    const nextFrame = () =>
      typeof requestAnimationFrame === 'function'
        ? new Promise<void>(r => requestAnimationFrame(() => setTimeout(r, 0)))
        : new Promise<void>(r => setTimeout(r, 0));

    if (hasBigOrHeavy || toDelete.length > 1) {
      ui.setLoading({
        title: toDelete.length > 1 ? `Deleting ${toDelete.length} pages` : 'Deleting page',
        stage: 'Balancing model and clearing visual queries...',
        done: 0.25,
      });
      await nextFrame();
    }

    try {
      const { cancelScheduledWork } = await import('./schedule');
      cancelScheduledWork();
      const { clearBigFrames } = await import('../../io/bigTables');
      clearBigFrames();
    } catch {}

    s().updateReport(report.id, r => ({ ...r, pages: r.pages.filter(p => !gone.has(p.id)) }), toDelete.length > 1 ? 'Delete pages' : 'Delete page');
    s().setActiveReport(report.id, openId);
    setPickedPages([]);

    if (hasBigOrHeavy || toDelete.length > 1) {
      ui.setLoading({
        title: toDelete.length > 1 ? `Deleting ${toDelete.length} pages` : 'Deleting page',
        stage: 'Completed',
        done: 1.0,
      });
      await nextFrame();
      ui.setLoading(null);
    }
    s().toast(`Deleted ${toDelete.length > 1 ? `${toDelete.length} pages` : 'the page'}. Press Ctrl+Z to bring ${toDelete.length > 1 ? 'them' : 'it'} back.`, 'success');
  };
  const kiosk = useKiosk(mode === 'kiosk', report, page);

  if (!report || !page) {
    return (
      <EmptyState icon={<BarChart3 className="h-6 w-6" />} title="Build an interactive report"
        action={<div className="flex flex-wrap justify-center gap-2">
          <Btn variant="primary" onClick={() => s().addReport()}><Plus className="h-4 w-4" />New blank report</Btn>
          {tables[0] && <Btn onClick={() => useUi.getState().open('recommend')}><Wand2 className="h-4 w-4" />Recommended dashboards</Btn>}
        </div>}>
        Analytics pages are dashboards of cards, charts, tables and slicers built on your tables and measures. Everything cross-filters: click a bar to filter the rest of the page.
        {!tables.length && <><br /><br />First create a table from your data (Sheets, select data, then Ctrl+T).</>}
      </EmptyState>
    );
  }

  const drillHere = drill?.pageId === page.id ? drill : undefined;
  const setPage = (fn: (p: ReportPage) => ReportPage, label?: string) => s().updatePage(fn, label);
  const onLayout = (layout: Layout[]) => {
    const changed = layout.some(l => { const v = page.visuals.find(x => x.id === l.i); return v && (v.layout.x !== l.x || v.layout.y !== l.y || v.layout.w !== l.w || v.layout.h !== l.h); });
    if (!changed) return;
    setPage(p => ({ ...p, visuals: p.visuals.map(v => { const l = layout.find(x => x.i === v.id); return l ? { ...v, layout: { x: l.x, y: l.y, w: l.w, h: l.h } } : v; }) }), 'Move visual');
  };
  const add = (type: VisualType, at?: { x: number; y: number }, patch?: Partial<Visual>) => (type === 'button' ? addButton(BUTTON_PRESETS[0].format, at) : s().addVisual({
    type, title: type === 'narrative' ? 'Summary' : undefined,
    format: { showLegend: true, slicerStyle: type === 'slicer' ? 'list' : undefined },
    ...(type === 'kpi' ? { layout: { x: 0, y: page.visuals.reduce((m, x) => Math.max(m, x.layout.y + x.layout.h), 0), w: 3, h: 3 } } : {}),
    ...(type === 'decomposition' ? { layout: { x: 0, y: page.visuals.reduce((m, x) => Math.max(m, x.layout.y + x.layout.h), 0), w: 12, h: 10 } } : {}),
    ...(START_SIZE[type] ? { layout: { x: 0, y: page.visuals.reduce((m, x) => Math.max(m, x.layout.y + x.layout.h), 0), w: START_SIZE[type]![0], h: START_SIZE[type]![1] } } : {}),
    ...(type === 'qa' ? { title: 'Q&A' } : {}),
    ...(type === 'python' || type === 'rScript' ? { format: { showLegend: true, script: type === 'python' ? PY_VISUAL_SAMPLE : R_VISUAL_SAMPLE } } : {}),
    ...patch,
    // dropped on the canvas: where it was dropped
    ...(at ? { layout: { x: Math.min(at.x, 12 - (START_SIZE[type]?.[0] ?? 6)), y: at.y, w: START_SIZE[type]?.[0] ?? (type === 'card' || type === 'kpi' || type === 'slicer' ? 3 : 6), h: START_SIZE[type]?.[1] ?? (type === 'card' || type === 'kpi' ? 3 : 7) } } : {}),
  }));
  const addButton = (format: Partial<Visual['format']>, at?: { x: number; y: number }) => s().addVisual({
    type: 'button', format,
    layout: { x: at ? Math.min(at.x, 10) : 0, y: at?.y ?? page.visuals.reduce((m, x) => Math.max(m, x.layout.y + x.layout.h), 0), w: format.navigator ? 12 : 2, h: format.navigator ? 1 : 2 },
  });
  // the Visualizations pane asks for a visual (a click, or a tile dropped on the page)
  const addRef = useRef(add);
  addRef.current = add;
  useEffect(() => {
    const on = (e: Event) => { const d = (e as CustomEvent<AddVisualDetail>).detail; addRef.current(d.type, d.at, d.patch); };
    window.addEventListener(ADD_VISUAL_EVENT, on);
    return () => window.removeEventListener(ADD_VISUAL_EVENT, on);
  }, []);
  /** Grid cell under a point of the canvas (12 columns, 36px rows with 12px gaps). */
  const cellAt = (el: HTMLElement, clientX: number, clientY: number) => {
    const r = el.getBoundingClientRect();
    return { x: Math.max(0, Math.min(11, Math.floor(((clientX - r.left) / Math.max(1, r.width)) * 12))), y: Math.max(0, Math.floor((clientY - r.top) / 48)) };
  };
  const [dropOver, setDropOver] = useState(false);
  const canvasDrop = {
    onDragOver: (e: React.DragEvent) => { if (presenting) return; if (e.dataTransfer.types.includes(VISUAL_DND) || e.dataTransfer.types.includes(FIELD_DND)) { e.preventDefault(); e.dataTransfer.dropEffect = 'copy'; setDropOver(true); } },
    onDragLeave: (e: React.DragEvent) => { if (e.currentTarget === e.target) setDropOver(false); },
    onDrop: (e: React.DragEvent) => {
      setDropOver(false);
      const at = cellAt(e.currentTarget as HTMLElement, e.clientX, e.clientY);
      const t = e.dataTransfer.getData(VISUAL_DND);
      if (t) { e.preventDefault(); add(t as VisualType, at); return; }
      const raw = e.dataTransfer.getData(FIELD_DND);
      if (raw) { e.preventDefault(); const { field, type } = JSON.parse(raw); const made = fieldVisual(field, type); add(made.type, at, made.patch); }
    },
  };
  const nameOf = (v: Visual) => v.title || (v.type === 'button' ? `${buttonText(v, report)} (button)` : autoTitle(v, s().model) || VISUAL_LABEL[v.type]);
  /** A visual on the canvas: hidden ones leave their space empty when presenting and show faded while editing. */
  const frame = (v: Visual) => {
    if (v.hidden && presenting) return null;
    const isFocused = focusedVisualId === v.id;
    const body = v.type === 'button'
      ? <ButtonFrame v={v} report={report} page={page} selected={v.id === selectedId && !presenting} presenting={presenting} />
      : (
        <VisualFrame
          v={v}
          page={page}
          report={report}
          selected={v.id === selectedId && !presenting}
          cross={cross}
          presenting={presenting}
          drillFilters={drillHere?.filters}
          onToggleFocus={() => setFocusedVisualId(cur => (cur === v.id ? null : v.id))}
          isFocused={isFocused}
          spotlightVisualId={spotlightVisualId}
          onToggleSpotlight={() => setSpotlightVisualId(cur => (cur === v.id ? null : v.id))}
        />
      );
    return (
      <VisualErrorBoundary visualTitle={nameOf(v)} key={v.id}>
        {v.hidden ? (
          <div className="no-print relative h-full opacity-40" title="Hidden: not shown when presenting. Show it again in the Selection pane.">
            {body}
            <span className="pointer-events-none absolute left-2 top-2 flex items-center gap-1 rounded bg-slate-800/80 px-1.5 py-0.5 text-[10px] text-white"><EyeOff className="h-3 w-3" />Hidden</span>
          </div>
        ) : body}
      </VisualErrorBoundary>
    );
  };
  const activeFilters = (page?.visuals ?? []).filter(v => v.type === 'slicer' && v.filters.some(f => f.values?.length || f.op)).length + (cross ? 1 : 0);

  const runExport = async (what: 'pdfPage' | 'pdfAll' | 'png' | 'svg') => {
    if (exporting) return;
    setExporting(true);
    const startPage = page.id;
    const name = what === 'pdfAll' ? report.name : `${report.name} - ${page.name}`;
    try {
      const list = what === 'pdfAll' ? report.pages.filter(p => !p.tooltip && !p.hidden) : [page];
      const title = what === 'png' ? 'Saving the page as a picture (PNG)' : what === 'svg' ? 'Saving the page as a picture (SVG)' : list.length > 1 ? `Saving ${list.length} pages as a PDF` : 'Saving the page as a PDF';
      await withLoading(title, list.length > 1 ? `Page 1 of ${list.length}: ${list[0].name}` : `Drawing "${page.name}"`, async step => {
        if (what === 'png' || what === 'svg') {
          if (!exportRef.current) return;
          const c = await capture();
          await (what === 'png' ? c.exportPng : c.exportSvg)(exportRef.current, name);
        } else {
          const c = await capture();
          await c.exportPdf(list.length, async i => {
            if (list[i].id !== useStore.getState().activePageId) { s().setActiveReport(report.id, list[i].id); await c.settle(400); }
            return exportRef.current;
          }, name, i => { if (list.length > 1) void step(i / list.length, `Page ${i + 1} of ${list.length}: ${list[i].name}`); });
          if (useStore.getState().activePageId !== startPage) s().setActiveReport(report.id, startPage);
        }
      });
      s().toast(what === 'png' ? 'Picture saved (PNG).' : what === 'svg' ? 'Picture saved (SVG).' : 'PDF saved.', 'success');
    } catch (e) {
      s().toast(`The export did not finish: ${(e as Error).message || 'unknown problem'}`, 'error');
    } finally {
      setExporting(false);
    }
  };

  const exportItems: MenuItem[] = [
    { header: 'Save as' },
    { label: 'PDF, this page', icon: <FileDown className="h-4 w-4" />, onClick: () => runExport('pdfPage') },
    { label: 'PDF, all pages', icon: <FileDown className="h-4 w-4" />, onClick: () => runExport('pdfAll'), disabled: report.pages.filter(p => !p.tooltip && !p.hidden).length < 2 },
    { label: 'Consolidated Report (Full Visuals & Analysis)…', icon: <FileText className="h-4 w-4 text-violet-600" />, onClick: () => useStore.getState().setView('consolidated') },
    { label: 'Picture, PNG', icon: <ImageDown className="h-4 w-4" />, onClick: () => runExport('png') },
    { label: 'Picture, SVG', icon: <ImageDown className="h-4 w-4" />, onClick: () => runExport('svg') },
    { divider: true },
    { label: 'Print', icon: <Printer className="h-4 w-4" />, onClick: () => window.print() },
    ...(tables.length ? [{ label: 'Power BI Desktop (.pbit)', icon: <Download className="h-4 w-4" />, onClick: () => exportPowerBiFile(report.id) }] : []),
  ];
  const presentItems: MenuItem[] = [
    { label: 'Present (full screen)', icon: <Maximize2 className="h-4 w-4" />, onClick: () => setMode('present') },
    { label: `Kiosk mode (next page every ${report.kioskSeconds ?? 20} seconds)`, icon: <MonitorPlay className="h-4 w-4" />, onClick: () => setMode('kiosk') },
    { label: 'Kiosk timing…', icon: <Timer className="h-4 w-4" />, onClick: async () => {
      const n = await askText('Seconds on each page in kiosk mode', String(report.kioskSeconds ?? 20));
      const v = Math.round(Number(n));
      if (n !== null && v >= 5 && v <= 3600) s().updateReport(report.id, r => ({ ...r, kioskSeconds: v }), 'Kiosk timing');
      else if (n !== null) s().toast('Use a number of seconds from 5 to 3600.', 'error');
    } },
  ];
  const viewItems: MenuItem[] = [
    { header: 'Show panes' },
    { label: 'Filters', icon: <Filter className="h-4 w-4" />, checked: viewUi.filtersPane, onClick: () => viewUi.toggle('filtersPane') },
    { label: 'Performance analyzer', icon: <PerfIcon className="h-4 w-4" />, checked: viewUi.perfPane, onClick: () => { if (viewUi.perfPane) { viewUi.set({ perfPane: false }); viewUi.stopRecording(); } else viewUi.set({ perfPane: true }); } },
    { divider: true },
    { header: 'Layout' },
    { label: 'Desktop layout', checked: !viewUi.mobileEdit, onClick: () => viewUi.set({ mobileEdit: false }) },
    { label: 'Mobile layout', icon: <Smartphone className="h-4 w-4" />, checked: viewUi.mobileEdit, onClick: () => viewUi.set({ mobileEdit: true }) },
  ];
  const renderFrame = frame;
  const [canvasMenu, setCanvasMenu] = useState<{ x: number; y: number } | null>(null);

  // every visual the report can draw, grouped the way Power BI's gallery is
  const iconOf = (t: VisualType) => TYPES.find(x => x.type === t)?.icon;
  const group = (header: string, types: VisualType[]): MenuItem[] => [{ header }, ...types.map(t => (t === 'button'
    ? { label: VISUAL_LABEL[t], icon: iconOf(t), submenu: BUTTON_PRESETS.map(b => ({ label: b.label, onClick: () => addButton(b.format) })) }
    : { label: VISUAL_LABEL[t], icon: iconOf(t), onClick: () => add(t) }))];
  const visualAddItems: MenuItem[] = GALLERY.flatMap(g => group(g.name, g.types));

  const canvasMenuItems: MenuItem[] = [
    { header: 'Report Canvas' },
    { label: 'Add visual', icon: <Plus className="h-4 w-4" />, submenu: visualAddItems },
    { label: 'Create Derived KPI (cells & formulas)…', icon: <Calculator className="h-4 w-4 text-violet-600" />, onClick: () => useUi.getState().open('derivedKpi') },
    ...(tables.length ? [{ label: 'Auto-generate dashboards…', icon: <Wand2 className="h-4 w-4" />, onClick: () => useUi.getState().open('recommend') }] : []),
    { label: 'Add new page', icon: <Plus className="h-4 w-4" />, onClick: () => s().addPage() },
    ...(page.visuals.length > 1 ? [{ label: 'Auto-arrange visuals', icon: <LayoutDashboard className="h-4 w-4" />, onClick: () => setPage(p => ({ ...p, visuals: packLayout(p.visuals) }), 'Auto-arrange') }] : []),
    ...(activeFilters > 0 ? [{ label: 'Clear selections', icon: <FilterX className="h-4 w-4" />, onClick: () => s().clearAllSlicers() }] : []),
    { divider: true as const },
    { label: 'Report theme…', icon: <Palette className="h-4 w-4" />, onClick: () => { s().selectVisual(undefined); useUi.getState().setPane('right'); window.dispatchEvent(new CustomEvent('meebi:theme-tab')); } },
  ];

  const themeItems: MenuItem[] = [
    ...THEMES.map(t => ({
      label: t.name,
      icon: (
        <span className="flex items-center gap-0.5">
          {t.dataColors.slice(0, 4).map((c, i) => (
            <span key={i} className="inline-block h-2.5 w-2.5 rounded-full border border-black/10 shadow-2xs" style={{ backgroundColor: c }} />
          ))}
        </span>
      ),
      checked: theme.name === t.name,
      onClick: () => s().updateReport(report.id, r => ({ ...r, theme: t.name === DEFAULT_THEME.name ? undefined : t }), 'Report theme'),
    })),
    { divider: true },
    { label: 'Customise or import…', icon: <Palette className="h-4 w-4" />, onClick: () => { s().selectVisual(undefined); useUi.getState().setPane('right'); window.dispatchEvent(new CustomEvent('meebi:theme-tab')); } },
  ];

  return (
    <ThemeContext.Provider value={theme}>
      <div className={cx('flex min-h-0 flex-1', presenting && 'fixed inset-0 z-[500]', kiosk.idle && 'cursor-none')} style={presenting ? { background: theme.background } : undefined}>
        <div className="flex min-w-0 flex-1 flex-col">
          {/* toolbar */}
          {!presenting && (
            <div className="no-print flex items-center gap-1 border-b border-slate-200 bg-white px-2 py-1.5 sm:gap-2 sm:px-3 overflow-x-auto scrollbar-none whitespace-nowrap min-w-0">
              <Menu trigger={() => <button type="button" className="flex shrink-0 max-w-[180px] items-center gap-1 whitespace-nowrap rounded px-1.5 py-1 text-sm font-semibold text-slate-900 hover:bg-slate-100"><span className="truncate">{report.name}</span><MoreHorizontal className="h-4 w-4 text-slate-400 shrink-0" /></button>} items={[
                ...reports.map(r => ({ label: r.name, checked: r.id === report.id, onClick: () => s().setActiveReport(r.id) })),
                { divider: true },
                { label: 'New report', icon: <Plus className="h-4 w-4" />, onClick: () => s().addReport() },
                { label: 'Rename report…', onClick: async () => { const n = await askText('Report name', report.name); if (n?.trim()) s().updateReport(report.id, r => ({ ...r, name: n.trim() }), 'Rename report'); } },
                { label: 'Duplicate report', onClick: () => { const copy = { ...report, bookmarks: undefined, id: newId('rp'), name: report.name + ' (copy)', pages: report.pages.map(p => ({ ...p, id: newId('pg'), visuals: p.visuals.map(v => ({ ...v, id: newId('vz') })) })) }; s().commit('Duplicate report', wb => ({ ...wb, reports: [...wb.reports, copy] })); s().setActiveReport(copy.id); } },
                { label: 'Delete report', danger: true, onClick: async () => { if (await askConfirm(`Delete report "${report.name}"?`)) await s().deleteReport(report.id); } },
              ]} />
              <div className="mx-1 hidden h-5 w-px bg-slate-200 sm:block" />
              <Menu align="start" trigger={() => <button type="button" aria-label="Add visual" className="flex shrink-0 items-center gap-1.5 rounded-md bg-blue-50 px-2 py-1 text-xs font-semibold text-blue-700 hover:bg-blue-100"><Plus className="h-3.5 w-3.5" /><span className="hidden sm:inline">Add visual</span><ChevronDown className="h-3 w-3 opacity-70" /></button>} items={visualAddItems} />
              <button
                type="button"
                onClick={() => useUi.getState().open('derivedKpi')}
                className="flex shrink-0 items-center gap-1.5 rounded-md border border-violet-200 bg-violet-50 px-2.5 py-1 text-xs font-semibold text-violet-700 hover:bg-violet-100 shadow-sm"
                title="Create Derived KPI from sheet cells (e.g. A1*B2, SUM(A1:A20)) or columns"
              >
                <Calculator className="h-3.5 w-3.5 text-violet-600" />
                <span className="hidden sm:inline">Derived KPI</span>
              </button>
              <div className="flex-1" />
              {activeFilters > 0 && <Btn size="sm" variant="ghost" title="Clear selections" onClick={() => s().clearAllSlicers()}><FilterX className="h-3.5 w-3.5" /><span className="hidden lg:inline">Clear selections</span></Btn>}
              {tables.length > 0 && <Btn size="sm" onClick={() => useUi.getState().open('ask')} title="Ask a question"><MessageSquare className="h-3.5 w-3.5" /><span className="hidden sm:inline">Ask</span></Btn>}
              {tables.length > 0 && <Btn size="sm" onClick={() => setShowMe(true)} title="Show me: pick fields and get the visuals that suit them, best first"><Sparkles className="h-3.5 w-3.5 text-blue-600" /><span className="hidden lg:inline">Show me</span></Btn>}
              {tables.length > 0 && <Btn size="sm" onClick={() => useUi.getState().open('insights')} title="Insights found in your data"><Lightbulb className="h-3.5 w-3.5 text-amber-500" /><span className="hidden lg:inline">Insights</span></Btn>}
              {tables.length > 0 && <Btn size="sm" variant="primary" onClick={() => useUi.getState().open('recommend')} title="Auto-generate: pick from dashboards designed for your data, or describe your own"><Wand2 className="h-3.5 w-3.5" /><span className="hidden sm:inline">Auto-generate</span></Btn>}
              {page.visuals.length > 1 && (
                <Menu
                  align="end"
                  trigger={() => (
                    <Btn size="sm" title="Arrange & align visuals on canvas">
                      <LayoutDashboard className="h-3.5 w-3.5" />
                      <span className="hidden lg:inline">Arrange</span>
                      <ChevronDown className="h-3 w-3 opacity-60" />
                    </Btn>
                  )}
                  items={[
                    { label: 'Auto-pack (fill gaps)', icon: <LayoutDashboard className="h-4 w-4" />, onClick: () => setPage(p => ({ ...p, visuals: packLayout(p.visuals) }), 'Auto-pack visuals') },
                    { divider: true },
                    { label: 'Tile 2-Column Grid (6 cols each)', onClick: () => {
                      setPage(p => ({
                        ...p,
                        visuals: p.visuals.map((v, i) => {
                          const col = (i % 2) * 6;
                          const row = Math.floor(i / 2) * Math.max(v.layout.h, 6);
                          return { ...v, layout: { ...v.layout, x: col, y: row, w: 6 } };
                        }),
                      }), 'Tile 2 columns');
                    } },
                    { label: 'Tile 3-Column Grid (4 cols each)', onClick: () => {
                      setPage(p => ({
                        ...p,
                        visuals: p.visuals.map((v, i) => {
                          const col = (i % 3) * 4;
                          const row = Math.floor(i / 3) * Math.max(v.layout.h, 5);
                          return { ...v, layout: { ...v.layout, x: col, y: row, w: 4 } };
                        }),
                      }), 'Tile 3 columns');
                    } },
                    { divider: true },
                    { label: 'Align Left (x = 0)', onClick: () => {
                      setPage(p => ({
                        ...p,
                        visuals: p.visuals.map(v => ({ ...v, layout: { ...v.layout, x: 0 } })),
                      }), 'Align left');
                    } },
                    { label: 'Align Top (y = 0)', onClick: () => {
                      setPage(p => ({
                        ...p,
                        visuals: p.visuals.map(v => ({ ...v, layout: { ...v.layout, y: 0 } })),
                      }), 'Align top');
                    } },
                  ]}
                />
              )}
              <Btn size="sm" variant={sidePane === 'bookmarks' ? 'primary' : 'secondary'} onClick={() => togglePane('bookmarks')} title="Bookmarks: save this view of the page and come back to it"><Bookmark className="h-3.5 w-3.5" /><span className="hidden xl:inline">Bookmarks</span></Btn>
              <Btn size="sm" variant={sidePane === 'selection' ? 'primary' : 'secondary'} onClick={() => togglePane('selection')} title="Selection: show, hide, rename and layer the visuals on this page"><Eye className="h-3.5 w-3.5" /><span className="hidden xl:inline">Selection</span></Btn>
              <ViewAsButton />
              <Menu align="end" trigger={() => <Btn size="sm" title="View: Filters pane, Performance analyzer, Mobile layout"><Eye className="h-3.5 w-3.5" /><span className="hidden xl:inline">View</span></Btn>} items={viewItems} />
              <Menu align="end" trigger={() => <Btn size="sm" title="Report theme: colours for every page"><Palette className="h-3.5 w-3.5" /><span className="hidden xl:inline">Theme</span></Btn>} items={themeItems} />
              <Menu align="end" trigger={() => <Btn size="sm" title="Present full screen, or run as a kiosk that moves through the pages"><Maximize2 className="h-3.5 w-3.5" /><span className="hidden sm:inline">Present</span></Btn>} items={presentItems} />
              <Menu align="end" className="hidden sm:inline-flex" trigger={() => <Btn size="sm" disabled={exporting} title="Save the report as a PDF or a picture"><FileDown className="h-3.5 w-3.5" />{exporting ? 'Saving…' : 'Export'}</Btn>} items={exportItems} />
              <Btn size="sm" variant="primary" className={mobile ? undefined : 'hidden'} title={selected ? 'Edit visual' : 'Page filters'} onClick={() => useUi.getState().setPane('right')}><PanelRight className="h-3.5 w-3.5" />{selected ? 'Edit' : 'Filters'}</Btn>
            </div>
          )}

          {drillHere && (
            <div className="no-print flex items-center gap-2 border-b px-3 py-1.5 text-xs" style={{ background: theme.card, borderColor: theme.border, color: theme.foreground }}>
              <button type="button" onClick={() => s().drillBack()} className="flex items-center gap-1 rounded px-2 py-1 font-medium hover:bg-black/5" style={{ color: theme.accent }}><ArrowLeft className="h-3.5 w-3.5" />Back</button>
              <span>Showing <b>{drillHere.label}</b> only</span>
            </div>
          )}

          {/* canvas */}
          {viewUi.mobileEdit && !presenting && !mobile ? <MobileCanvas report={report} page={page} renderVisual={v => <VisualFrame v={v} page={page} report={report} selected={false} cross={cross} presenting drillFilters={drillHere?.filters} />} /> : (
          <div ref={canvasBox} className={cx('print-area rv-themed min-h-0 flex-1 overflow-auto', theme.dark && 'rv-dark')} style={themeStyle(theme)}
            onMouseDown={e => {
              if (e.target === e.currentTarget || (e.target as HTMLElement).classList.contains('react-grid-layout')) {
                s().selectVisual(undefined);
                setSpotlightVisualId(null);
              }
            }}
            onContextMenu={e => {
              if (presenting) return;
              const target = e.target as HTMLElement;
              if (target === e.currentTarget || target.classList.contains('print-area') || target.classList.contains('react-grid-layout')) {
                e.preventDefault();
                setCanvasMenu({ x: e.clientX, y: e.clientY });
              }
            }}>
            <div ref={exportRef} className={cx('relative isolate flex min-h-full flex-col p-2 sm:p-3', dropOver && 'outline-dashed outline-2 -outline-offset-4 outline-blue-400')} style={{ background: theme.background, transform: canvasZoom !== 1 ? `scale(${canvasZoom})` : undefined, transformOrigin: 'top center', transition: 'transform 0.1s ease-out' }} {...canvasDrop}
              onMouseDown={e => {
                const target = e.target as HTMLElement;
                if (target === e.currentTarget || target.classList.contains('react-grid-layout') || !target.closest('.visual-drag')) {
                  s().selectVisual(undefined);
                  setSpotlightVisualId(null);
                  // the selection box starts only on empty canvas: pressing on a visual or on words
                  // is the start of selecting text to copy, which must work as usual
                  const onText = [...target.childNodes].some(n => n.nodeType === Node.TEXT_NODE && n.textContent?.trim());
                  if (!presenting && e.button === 0 && !target.closest('[data-visual-id]') && !onText) {
                    const host = exportRef.current?.getBoundingClientRect();
                    if (host) {
                      marqueeStart.current = { x: e.clientX, y: e.clientY };
                      const localX = (e.clientX - host.left) / canvasZoom;
                      const localY = (e.clientY - host.top) / canvasZoom;
                      setMarquee({ x1: localX, y1: localY, x2: localX, y2: localY });
                    }
                  }
                }
              }}
              onContextMenu={e => {
                if (presenting) return;
                const target = e.target as HTMLElement;
                if (target === e.currentTarget || target.classList.contains('react-grid-layout') || !target.closest('.visual-drag')) {
                  e.preventDefault();
                  setCanvasMenu({ x: e.clientX, y: e.clientY });
                }
              }}>
              <CanvasLayers canvas={page.canvas} />
              {pageLoading ? (
                <div className="flex flex-col items-center justify-center min-h-[460px] p-6 space-y-4">
                  <div className="flex h-14 w-14 items-center justify-center rounded-2xl bg-blue-600 text-white shadow-xl shadow-blue-500/25 animate-pulse">
                    <BarChart3 className="h-7 w-7" />
                  </div>
                  <div className="text-center space-y-1">
                    <div className="text-base font-bold text-slate-800">
                      Loading {page.name || 'Dashboard'}…
                    </div>
                    <div className="text-xs text-slate-500 flex items-center justify-center gap-1.5">
                      <span className="inline-block h-2 w-2 rounded-full bg-blue-600 animate-ping" />
                      <span>Evaluating visuals, queries and cross-filters…</span>
                    </div>
                  </div>
                  <div className="w-full max-w-4xl grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-3 pt-3">
                    {[1, 2, 3, 4].map(k => (
                      <div key={k} className="h-24 rounded-xl border border-slate-200 bg-white/70 p-3 shadow-2xs animate-pulse flex flex-col justify-between">
                        <div className="h-3 w-2/3 rounded bg-slate-200" />
                        <div className="h-6 w-1/2 rounded bg-blue-100" />
                        <div className="h-2 w-1/3 rounded bg-slate-100" />
                      </div>
                    ))}
                  </div>
                  <div className="w-full max-w-4xl grid grid-cols-1 md:grid-cols-2 gap-3 pt-2">
                    <div className="h-52 rounded-xl border border-slate-200 bg-white/70 p-4 shadow-2xs animate-pulse space-y-3">
                      <div className="h-4 w-1/3 rounded bg-slate-200" />
                      <div className="h-36 rounded-lg bg-slate-100 flex items-end justify-between p-3 gap-2">
                        <div className="w-1/6 h-1/3 bg-blue-200 rounded-t" />
                        <div className="w-1/6 h-2/3 bg-blue-300 rounded-t" />
                        <div className="w-1/6 h-1/2 bg-blue-200 rounded-t" />
                        <div className="w-1/6 h-3/4 bg-blue-400 rounded-t" />
                        <div className="w-1/6 h-2/5 bg-blue-200 rounded-t" />
                      </div>
                    </div>
                    <div className="h-52 rounded-xl border border-slate-200 bg-white/70 p-4 shadow-2xs animate-pulse space-y-3">
                      <div className="h-4 w-1/3 rounded bg-slate-200" />
                      <div className="h-36 rounded-lg bg-slate-100 flex items-center justify-center">
                        <div className="h-20 w-20 rounded-full border-4 border-violet-200 border-t-violet-500 animate-spin" />
                      </div>
                    </div>
                  </div>
                </div>
              ) : page.visuals.length === 0 ? (
                <PageFrame canvas={page.canvas} theme={theme}><EmptyState icon={<Plus className="h-6 w-6" />} title={page.tooltip ? 'This is a tooltip page' : 'This page is empty'}
                  action={<div className="flex flex-wrap justify-center gap-2">
                    {(['card', 'kpi', 'column', 'line', 'table', 'slicer'] as VisualType[]).map(t => <Btn key={t} onClick={() => add(t)}>{TYPES.find(x => x.type === t)?.icon}{VISUAL_LABEL[t]}</Btn>)}
                    {tables[0] && <Btn variant="primary" onClick={() => useUi.getState().open('recommend')}><Sparkles className="h-4 w-4" />Auto-generate</Btn>}
                  </div>}>
                  {page.tooltip ? 'Add a few small visuals. They appear when hovering a visual that uses this page as its tooltip.' : 'Add a visual from the toolbar, then drag fields onto it from the pane on the right.'}
                </EmptyState></PageFrame>
              ) : focusedVisualId && page.visuals.find(v => v.id === focusedVisualId) ? (
                <div className="flex flex-col flex-1 h-[calc(100dvh-140px)] w-full rounded-2xl overflow-hidden border border-slate-200 bg-white/95 shadow-xl">
                  <div className="no-print flex shrink-0 items-center justify-between px-4 py-2.5 border-b border-slate-200 bg-slate-50">
                    <div className="flex items-center gap-3">
                      <button
                        type="button"
                        onClick={() => setFocusedVisualId(null)}
                        className="flex items-center gap-1.5 rounded-lg border border-blue-300 bg-blue-50 px-3 py-1.5 text-xs font-semibold text-blue-700 shadow-2xs hover:bg-blue-100 transition-colors"
                      >
                        <ArrowLeft className="h-4 w-4" />
                        <span>Back to report</span>
                      </button>
                      <span className="text-sm font-bold text-slate-800">
                        {page.visuals.find(v => v.id === focusedVisualId)!.title || VISUAL_LABEL[page.visuals.find(v => v.id === focusedVisualId)!.type]}
                      </span>
                    </div>
                    <div className="flex items-center gap-2">
                      <span className="text-xs text-slate-400">Press Esc to exit focus mode</span>
                      <button
                        type="button"
                        title="Close focus mode"
                        onClick={() => setFocusedVisualId(null)}
                        className="rounded-lg p-1.5 text-slate-500 hover:bg-slate-200"
                      >
                        <X className="h-4 w-4" />
                      </button>
                    </div>
                  </div>
                  <div className="flex-1 p-4 min-h-0 overflow-auto">
                    {frame(page.visuals.find(v => v.id === focusedVisualId)!)}
                  </div>
                </div>
              ) : mobile ? (
                <PhonePage page={presenting ? { ...page, visuals: (page?.visuals ?? []).filter(v => !v.hidden) } : page} renderVisual={renderFrame} />
              ) : (
                <PageFrame canvas={page.canvas} theme={theme}>
                <Grid className="layout" cols={12} rowHeight={36} margin={[12, 12]} containerPadding={[0, 0]} compactType="vertical"
                  layout={(page?.visuals ?? []).map(v => ({ i: v.id, ...v.layout, minW: v.type === 'button' ? 1 : 2, minH: v.type === 'button' ? 1 : 2, static: !!v.locked }))}
                  draggableHandle=".visual-drag" transformScale={canvasZoom} onDragStop={onLayout} onResizeStop={onLayout} isDraggable={!presenting} isResizable={!presenting}>
                  {(page?.visuals ?? []).map(v => (
                    <div key={v.id} data-visual-id={v.id}>
                      {frame(v)}
                    </div>
                  ))}
                </Grid>
                </PageFrame>
              )}
              {/* the selection box sits on the canvas itself, whose top-left its coordinates are measured from */}
              {marquee && (
                <div
                  className="pointer-events-none absolute z-40 rounded border border-blue-500 bg-blue-500/15"
                  style={{
                    left: Math.min(marquee.x1, marquee.x2),
                    top: Math.min(marquee.y1, marquee.y2),
                    width: Math.abs(marquee.x2 - marquee.x1),
                    height: Math.abs(marquee.y2 - marquee.y1),
                  }}
                />
              )}
            </div>
          </div>
          )}

          {/* page tabs */}
          <div className="no-print no-scrollbar relative flex h-9 shrink-0 items-stretch overflow-x-auto border-t"
            onKeyDown={e => {
              // Delete on a page tab deletes it, or every picked page
              if (presenting || e.key !== 'Delete' || !page || !(e.target as HTMLElement).dataset.pageId) return;
              e.preventDefault();
              deletePages(picked.length ? picked : [(e.target as HTMLElement).dataset.pageId!]);
            }}
            style={presenting ? { background: theme.card, borderColor: theme.border } : { background: '#f8fafc', borderColor: '#e2e8f0' }}>
            {shownPages.map(p => (
              <button type="button" key={p.id} data-page-id={p.id} aria-pressed={p.id === page.id || picked.includes(p.id)}
                onDragOver={e => { if (presenting || !e.dataTransfer.types.includes(VISUAL_MOVE_DND)) return; e.preventDefault(); e.dataTransfer.dropEffect = e.ctrlKey || e.altKey ? 'copy' : 'move'; if (dropTab !== p.id) setDropTab(p.id); }}
                onDragLeave={() => setDropTab(t => (t === p.id ? null : t))}
                onDrop={e => { const id = e.dataTransfer.getData(VISUAL_MOVE_DND); setDropTab(null); if (!id || presenting) return; e.preventDefault(); if (e.ctrlKey || e.altKey) s().copyVisualToPage(id, p.id); else if (p.id !== page.id) s().moveVisualToPage(id, p.id); }}
                onClick={e => {
                  // on a touch screen there is no double-click (it zooms) and iPhones send no long-press menu:
                  // tapping the page already open shows its menu (Rename, Duplicate, Delete …)
                  if (!presenting && p.id === page.id && !e.shiftKey && !e.ctrlKey && window.matchMedia?.('(pointer: coarse)').matches) {
                    const r = e.currentTarget.getBoundingClientRect(); setPageMenu({ x: r.left, y: r.bottom, id: p.id }); return;
                  }
                  pickPage(e, p.id);
                }} onContextMenu={e => { if (presenting) return; e.preventDefault(); if (!e.shiftKey && !e.ctrlKey && (!picked.includes(p.id) || picked.length >= report.pages.length)) setPickedPages([]); setPageMenu({ x: e.clientX, y: e.clientY, id: p.id }); }}
                onDoubleClick={async () => { if (presenting) return; const n = await askText('Page name', p.name); if (n?.trim()) s().updateReport(report.id, r => ({ ...r, pages: r.pages.map(x => (x.id === p.id ? { ...x, name: n.trim() } : x)) }), 'Rename page'); }}
                title={p.tooltip ? 'Tooltip page' : p.drillThrough ? 'Drill-through page' : p.hidden ? 'Hidden when presenting' : presenting ? undefined : 'Shift-click or Ctrl-click to pick several pages; Delete removes the picked pages'}
                className={cx('flex shrink-0 items-center gap-1.5 whitespace-nowrap border-r px-4 text-[13px]', p.id === page.id ? 'font-semibold' : 'opacity-80 hover:opacity-100')}
                style={{ borderColor: presenting ? theme.border : '#e2e8f0', color: p.id === page.id ? (presenting ? theme.accent : '#1d4ed8') : (presenting ? theme.muted : '#475569'), outline: dropTab === p.id ? '2px dashed #2563eb' : undefined, outlineOffset: -3, background: dropTab === p.id ? '#dbeafe' : p.id === page.id ? (presenting ? theme.background : '#ffffff') : !presenting && picked.length > 1 && picked.includes(p.id) ? '#dbeafe' : undefined, boxShadow: p.id === page.id ? `inset 0 -2px 0 ${presenting ? theme.accent : '#2563eb'}` : undefined }}>
                {p.tooltip && <MessageCircle className="h-3.5 w-3.5" />}
                {p.drillThrough && <ArrowDownToLine className="h-3.5 w-3.5" />}
                {p.hidden && <EyeOff className="h-3.5 w-3.5" />}
                {p.name}
              </button>
            ))}
            {!presenting && <button type="button" title="New page (drop a visual here to move it to a new page)" onClick={() => s().addPage()}
              onDragOver={e => { if (!e.dataTransfer.types.includes(VISUAL_MOVE_DND)) return; e.preventDefault(); e.dataTransfer.dropEffect = e.ctrlKey || e.altKey ? 'copy' : 'move'; if (dropTab !== 'new') setDropTab('new'); }}
              onDragLeave={() => setDropTab(t => (t === 'new' ? null : t))}
              onDrop={e => { const id = e.dataTransfer.getData(VISUAL_MOVE_DND); setDropTab(null); if (!id) return; e.preventDefault(); if (e.ctrlKey || e.altKey) s().copyVisualToPage(id, 'new'); else s().moveVisualToPage(id, 'new'); }}
              className={cx('flex w-9 items-center justify-center text-slate-500 hover:bg-slate-200', dropTab === 'new' && 'bg-blue-100 text-blue-700')}><Plus className="h-4 w-4" /></button>}
            {presenting && <div className="flex-1" />}
            {presenting && !!report.bookmarks?.length && <Menu align="end" trigger={() => <span className="flex h-full items-center gap-1 px-3 text-xs" style={{ color: theme.muted }}><Bookmark className="h-3.5 w-3.5" />Bookmarks</span>} items={bookmarkItems(report)} />}
            {presenting && <button type="button" onClick={() => setMode('edit')} className="px-3 text-xs" style={{ color: theme.muted }}>{mode === 'kiosk' ? 'Kiosk mode' : 'Presenting'}: press Esc to exit</button>}
            {mode === 'kiosk' && kiosk.seconds > 0 && <div key={`${page.id}-${kiosk.cycle}`} className="kiosk-progress absolute bottom-0 left-0 h-0.5" style={{ background: theme.accent, animationDuration: `${kiosk.seconds}s` }} />}
            {/* Canvas Zoom controls (Power BI style) */}
            <div className="no-print ml-auto flex items-center gap-1 border-l border-slate-200 px-2 text-xs">
              <button
                type="button"
                title="Zoom out"
                onClick={() => setCanvasZoom(z => Math.max(0.5, Math.round((z - 0.1) * 10) / 10))}
                className="rounded p-1 text-slate-500 hover:bg-slate-100"
              >
                <Minus className="h-3.5 w-3.5" />
              </button>
              <button
                type="button"
                title="Reset zoom"
                onClick={() => setCanvasZoom(1)}
                className="w-11 text-center font-medium text-slate-600 hover:text-blue-600"
              >
                {Math.round(canvasZoom * 100)}%
              </button>
              <button
                type="button"
                title="Zoom in"
                onClick={() => setCanvasZoom(z => Math.min(2.0, Math.round((z + 0.1) * 10) / 10))}
                className="rounded p-1 text-slate-500 hover:bg-slate-100"
              >
                <Plus className="h-3.5 w-3.5" />
              </button>
              <button
                type="button"
                title="Fit to Page"
                onClick={() => setCanvasZoom(1)}
                className={cx('rounded p-1 hover:bg-slate-100', canvasZoom === 1 ? 'text-blue-600' : 'text-slate-500')}
              >
                <Maximize2 className="h-3.5 w-3.5" />
              </button>
            </div>
            {pageMenu && (() => {
              const multi = picked.length > 1 && picked.includes(pageMenu.id) && picked.length < report.pages.length;
              const targets = multi ? picked : [pageMenu.id];
              return (
                <ContextMenu x={pageMenu.x} y={pageMenu.y} onClose={() => setPageMenu(null)} items={[
                  { label: 'Rename', onClick: async () => { const pg = report.pages.find(x => x.id === pageMenu.id)!; const n = await askText('Page name', pg.name); if (n?.trim()) s().updateReport(report.id, r => ({ ...r, pages: r.pages.map(x => (x.id === pg.id ? { ...x, name: n.trim() } : x)) }), 'Rename page'); } },
                  { label: 'Duplicate', onClick: () => { const pg = report.pages.find(x => x.id === pageMenu.id)!; const copy = { ...pg, id: newId('pg'), name: pg.name + ' (copy)', visuals: pg.visuals.map(v => ({ ...v, id: newId('vz') })) }; s().updateReport(report.id, r => ({ ...r, pages: [...r.pages, copy] }), 'Duplicate page'); s().setActiveReport(report.id, copy.id); } },
                  { label: 'Hide when presenting', checked: !!report.pages.find(x => x.id === pageMenu.id)?.hidden, onClick: () => s().updateReport(report.id, r => ({ ...r, pages: r.pages.map(x => (x.id === pageMenu.id ? { ...x, hidden: !x.hidden || undefined } : x)) }), 'Hide page') },
                  {
                    label: multi ? `Delete ${targets.length} pages` : 'Delete page',
                    shortcut: 'Del',
                    danger: true,
                    disabled: report.pages.length <= 1,
                    onClick: () => deletePages(targets),
                  },
                ]} />
              );
            })()}
          </div>
        </div>

        {!presenting && viewUi.filtersPane && <FiltersPane report={report} page={page} visual={selected} />}
        {!presenting && viewUi.perfPane && <PerfPane page={page} />}
        {!presenting && (
          <SidePane side="right" width={320} open={pane === 'right'} onClose={() => useUi.getState().setPane(null)} title={sidePane === 'bookmarks' ? 'Bookmarks' : sidePane === 'selection' ? 'Selection' : selected ? 'Visual' : 'Page'} className="flex flex-col bg-white" foldKey="report-right">
            {sidePane === 'bookmarks' ? <BookmarksPane report={report} onClose={() => setSidePane('props')} />
              : sidePane === 'selection' ? <SelectionPane page={page} selectedId={selectedId} nameOf={nameOf} onClose={() => setSidePane('props')} />
              : selected ? <VisualPane key={selected.id} v={selected} report={report} buttonFormat={selected.type === 'button' ? <ButtonFormat v={selected} report={report} fmtUpd={(f, label) => s().updateVisual(selected.id, x => ({ ...x, format: { ...x.format, ...f } }), label)} /> : undefined} />
              : <PagePane key={page.id} page={page} report={report} />}
          </SidePane>
        )}
      </div>
      {showMe && <ShowMeDialog onClose={() => setShowMe(false)} />}
      {canvasMenu && <ContextMenu x={canvasMenu.x} y={canvasMenu.y} onClose={() => setCanvasMenu(null)} items={canvasMenuItems} />}
    </ThemeContext.Provider>
  );
}

/**
 * Kiosk mode: move to the next page every few seconds, start again after the last, clear
 * selections between pages, and hide the pointer when nobody is using it. Any use of the mouse
 * or keyboard restarts the countdown, so a person reading a page is not interrupted.
 */
function useKiosk(on: boolean, report: Report | undefined, page: ReportPage | undefined) {
  const [idle, setIdle] = useState(false);
  const [cycle, setCycle] = useState(0);
  const seconds = report?.kioskSeconds ?? 20;
  useEffect(() => {
    if (!on || !report || !page) { setIdle(false); return; }
    const pages = report.pages.filter(p => !p.tooltip && !p.hidden && !p.drillThrough);
    let advance = 0, hide = 0;
    const arm = () => {
      clearTimeout(advance); clearTimeout(hide);
      setIdle(false);
      hide = window.setTimeout(() => setIdle(true), 3000);
      advance = window.setTimeout(() => {
        if (pages.length < 2) { setCycle(c => c + 1); arm(); return; }
        const i = pages.findIndex(p => p.id === page.id);
        useStore.getState().setActiveReport(report.id, pages[(i + 1) % pages.length].id);
      }, seconds * 1000);
    };
    let last = 0;
    const activity = () => { const now = Date.now(); if (now - last < 800) return; last = now; setCycle(c => c + 1); arm(); };
    arm();
    window.addEventListener('mousemove', activity);
    window.addEventListener('mousedown', activity);
    window.addEventListener('keydown', activity);
    window.addEventListener('wheel', activity);
    return () => {
      clearTimeout(advance); clearTimeout(hide);
      window.removeEventListener('mousemove', activity);
      window.removeEventListener('mousedown', activity);
      window.removeEventListener('keydown', activity);
      window.removeEventListener('wheel', activity);
    };
  }, [on, report?.id, page?.id, seconds]); // eslint-disable-line react-hooks/exhaustive-deps
  return { idle: on && idle, cycle, seconds: on ? seconds : 0 };
}

function VisualFrame({
  v,
  page,
  report,
  selected,
  cross,
  presenting,
  drillFilters,
  onToggleFocus,
  isFocused,
  spotlightVisualId,
  onToggleSpotlight,
}: {
  v: Visual;
  page: ReportPage;
  report: Report;
  selected: boolean;
  cross?: CrossFilter;
  presenting: boolean;
  drillFilters?: VisualFilter[];
  onToggleFocus?: () => void;
  isFocused?: boolean;
  spotlightVisualId?: string | null;
  onToggleSpotlight?: () => void;
}) {
  const theme = useMemo(() => report.theme ?? DEFAULT_THEME, [report.theme]);
  const [tableView, setTableView] = useState(false);
  const frameRef = useRef<HTMLDivElement>(null);
  const model0 = useStore(st => st.model);
  const gen0 = useStore(st => st.gen);
  // field parameters and hierarchy drill (reportExtras.tsx)
  const ext = useVisualExtras(v, theme.accent, theme.muted);
  // date drill-down: year → quarter → month → day
  const cat = ext.visual.category[0];
  const canDrill = !!cat && !!cat.dateLevel && DRILL.includes(cat.dateLevel) && cat.dateLevel !== 'day' && model0.columnType(cat) === 'date' && !['slicer', 'card', 'multiCard', 'gauge', 'text', 'matrix', 'kpi', 'decomposition', ...NO_DRILL].includes(v.type);
  const [drillMode, setDrillMode] = useState(false);
  const [drill, setDrill] = useState<{ level: DateLevel; key: string; label: string }[]>([]);
  const shown: Visual = useMemo(() => {
    if (!drill.length || !cat) return ext.visual;
    const last = drill[drill.length - 1];
    return { ...ext.visual, category: [{ ...cat, dateLevel: DRILL[DRILL.indexOf(last.level) + 1] }, ...ext.visual.category.slice(1)] };
  }, [ext.visual, drill, cat]);
  const baseFilters = useMemo(() => resolveTopNFilters(model0, [...effectiveFilters(page, v, cross, drillFilters, report), ...ext.filters, ...drill.map(d => ({ field: { ...cat!, dateLevel: d.level }, values: [d.key] }))]), [page, v, cross, drill, cat, drillFilters, report, ext.filters, model0, gen0]);
  // play axis: one frame at a time (PlayAxis.tsx)
  const play = usePlayAxis(v, baseFilters, theme.accent, theme.muted);
  const filters = useMemo(() => (play.filter ? [...baseFilters, play.filter] : baseFilters), [baseFilters, play.filter?.values?.[0]]); // eslint-disable-line react-hooks/exhaustive-deps
  const onCross = (cf?: CrossFilter) => {
    if (ext.onCross(cf)) return;
    const level = shown.category[0]?.dateLevel;
    if (drillMode && canDrill && cf && level && level !== 'day') {
      const key = cf.filters[cf.filters.length - 1]?.values[0];
      if (key) { setDrill(d => [...d, { level, key, label: key }]); return; }
    }
    useStore.getState().setCrossFilter(cf);
  };
  const s = useStore.getState;
  const model = useStore(st => st.model);
  const title = v.title ?? (v.type === 'text' || v.type === 'image' || v.type === 'shape' ? '' : autoTitle(v, model));
  // shapes and images sit on the page without a card behind them, as in Power BI
  const bare = v.type === 'shape' || v.type === 'image';
  // performance analyzer: time the query and the drawing while it records
  const drawKey = usePerfProbe(v, shown, filters, title);

  // drill-through: right-click a data point
  const [pointMenu, setPointMenu] = useState<PointEvent | null>(null);
  const onPointMenu = (p: PointEvent) => setPointMenu(p);
  const [pointTable, setPointTable] = useState<PointEvent | null>(null);
  const targets = pointMenu ? [...new Map(pointMenu.filters.flatMap(f => drillTargets(model, report, page.id, f.field)).map(p => [p.id, p])).values()] : [];

  // Tableau-style point actions: keep only this item, exclude it, open a web address built from it
  const pointActionItems = (p: PointEvent): MenuItem[] => {
    if (!POINT_ACTION_TYPES.includes(v.type) || !p.filters.some(f => f.values?.length)) return [];
    const labelOf = (f: VisualFilter) => { const k = f.values?.[0] ?? ''; return distinctValues(model, f.field).find(x => x.key === k)?.label ?? k; };
    const named = Object.fromEntries(p.filters.filter(f => f.values?.length).map(f => [model.fieldLabel({ ...f.field, label: undefined }), labelOf(f)]));
    const url = v.format.pointUrl ? pointUrl(v.format.pointUrl, p.label, named) : null;
    const ex = excludeField(v, p.filters);
    return [
      { label: 'Keep only', icon: <Filter className="h-4 w-4" />, onClick: () => { s().updateVisual(v.id, x => keepOnly(x, p.filters), 'Keep only'); s().setCrossFilter(undefined); } },
      ...(ex ? [{ label: `Exclude${ex.values?.[0] ? ` ${labelOf(ex)}` : ''}`, icon: <FilterX className="h-4 w-4" />, onClick: () => {
        const all = distinctValues(model, ex.field, effectiveFilters(page, v, undefined, drillFilters, report)).map(k => k.key);
        s().updateVisual(v.id, x => excludeItem(x, p.filters, all), 'Exclude');
        s().setCrossFilter(undefined);
      } }] : []),
      ...(hasFilters ? [{ label: 'Remove this visual\'s filters', icon: <FilterX className="h-4 w-4" />, onClick: () => s().updateVisual(v.id, x => ({ ...x, filters: x.filters.filter(f => f.group || f.slicer || f.axis) }), 'Remove visual filters') }] : []),
      ...(url ? [{ label: 'Open web address', icon: <ExternalLink className="h-4 w-4" />, onClick: () => { if (!openExternal(url)) s().toast('That address was not opened: only web (http/https), email and phone links open from a report.', 'error'); } }] : []),
    ];
  };

  // tooltip pages: hover a data point
  const tipPage = v.format.tooltipPage ? report.pages.find(p => p.id === v.format.tooltipPage && p.tooltip) : undefined;
  const [tip, setTip] = useState<{ filters: VisualFilter[]; label: string; x: number; y: number } | null>(null);
  const tipKey = useRef('');
  const onHoverPoint = (p: PointEvent | null) => {
    if (!p) { tipKey.current = ''; setTip(null); return; }
    const k = JSON.stringify(p.filters);
    if (k !== tipKey.current) { tipKey.current = k; setTip(p); return; }
    setTip(t => (t && (Math.abs(t.x - p.x) > 2 || Math.abs(t.y - p.y) > 2) ? { ...t, x: p.x, y: p.y } : t));
  };

  // a tooltip never outlives the pointer: scrolling or leaving the visual hides it
  useEffect(() => {
    if (!tip) return;
    const hide = () => { tipKey.current = ''; setTip(null); };
    window.addEventListener('scroll', hide, true);
    window.addEventListener('blur', hide);
    return () => { window.removeEventListener('scroll', hide, true); window.removeEventListener('blur', hide); };
  }, [!!tip]); // eslint-disable-line react-hooks/exhaustive-deps

  /** The visual's figures as rows, with the filters on it now: numbers stay numbers. */
  const dataRows = (): (string | number)[][] => {
    const extra = extraCsv(model, shown, filters);
    if (extra) return extra;
    const res = runQuery(model, { category: [...(v.multiples ? [v.multiples] : []), ...v.category], series: v.series, values: [...v.values, ...(v.secondary ?? [])], filters });
    const head = [...(v.multiples ? [model.fieldLabel(v.multiples)] : []), ...v.category.map(c => model.fieldLabel(c)), ...(v.series ? [model.fieldLabel(v.series)] : []), ...[...v.values, ...(v.secondary ?? [])].map(f => model.fieldLabel(f))];
    const rows = res.rows.map(r => [...r.keys.map(k => k.label), ...(v.series ? [r.series?.label ?? ''] : []), ...r.values.map(x => (x === null ? '' : typeof x === 'number' ? x : formatValue(x).text))]);
    return [head, ...rows];
  };
  const exportData = () => {
    const rows = dataRows().map(r => r.map(x => (typeof x === 'number' ? String(x) : x)));
    downloadBlob(new Blob(['\ufeff' + toCsv(guardCsvRows(rows, csvMode()).rows)], { type: 'text/csv' }), `${title || 'visual'}.csv`);
  };
  // one-click handoffs to the rest of the app
  const toSheet = () => {
    const rows = dataRows();
    let id = '';
    s().commit('Visual data to a sheet', w => { const made = addSheet(w, (title || VISUAL_LABEL[v.type] || 'Visual').replace(/[\\/?*[\]:]/g, ' ').slice(0, 28), rows); id = made.sheet.id; return made.wb; });
    s().setActiveSheet(id); s().setView('sheet');
    s().toast(`${(rows.length - 1).toLocaleString()} row${rows.length === 2 ? '' : 's'} of "${title || VISUAL_LABEL[v.type]}" put on a new sheet, with the filters it had.`, 'success');
  };
  const describe = () => {
    const vals = [...v.values, ...(v.secondary ?? [])].map(f => model.fieldLabel(f));
    const cats = [...v.category, ...(v.series ? [v.series] : [])].map(f => model.fieldLabel(f));
    return `${vals.join(' and ') || title || 'the data'}${cats.length ? ` by ${cats.join(' and ')}` : ''}`;
  };
  const picture = async (kind: 'png' | 'svg') => {
    if (!frameRef.current) return;
    try { const c = await capture(); await (kind === 'png' ? c.exportPng : c.exportSvg)(frameRef.current, title || VISUAL_LABEL[v.type]); s().toast(`Picture saved (${kind.toUpperCase()}).`, 'success'); }
    catch (e) { s().toast(`The picture could not be made: ${(e as Error).message}`, 'error'); }
  };
  const hasFilters = v.filters.some(f => f.values || f.op || f.topN) && v.type !== 'slicer';
  // cross-highlighting: a click elsewhere picks out part of each bar instead of filtering
  const highlight = cross && cross.visualId !== v.id && highlights(v) ? cross.filters : undefined;
  const [visualMenu, setVisualMenu] = useState<{ x: number; y: number } | null>(null);

  const addSubKpi = async () => {
    const title = await askText('Sub-KPI Title (e.g. Profit, Cash)', 'Sub-metric');
    if (!title?.trim()) return;
    const id = newId('skpi');
    const existing = v.format.subKpis ?? [];
    const targetH = Math.max(v.layout.h, 4);
    const targetW = Math.max(v.layout.w, 4);
    s().updateVisual(v.id, x => ({
      ...x,
      type: 'kpi',
      layout: { ...x.layout, h: targetH, w: targetW },
      format: { ...x.format, subKpis: [...existing, { id, title: title.trim() }] }
    }), 'Add sub-KPI');
    s().toast(`Added ${title.trim()} sub-KPI. Select it in the Format pane to link a field.`, 'success');
  };

  const visualMenuItems: MenuItem[] = [
    { header: title || VISUAL_LABEL[v.type] },
    ...((v.type === 'kpi' || v.type === 'card' || v.type === 'multiCard') ? [
      {
        label: v.format.displayUnits === 'none' ? 'Show compact units (Mln / Bln)' : 'Show expanded form (Full number)',
        icon: <Hash className="h-4 w-4 text-blue-600" />,
        onClick: () => s().updateVisual(v.id, x => ({
          ...x,
          format: {
            ...x.format,
            displayUnits: x.format.displayUnits === 'none' ? 'auto' : 'none',
          }
        }), 'Toggle expanded / compact format')
      },
      {
        label: 'Display units',
        icon: <Binary className="h-4 w-4 text-slate-500" />,
        submenu: [
          { label: 'Auto (e.g. 3.4 Mln, 643.23 Bln)', checked: !v.format.displayUnits || v.format.displayUnits === 'auto', onClick: () => s().updateVisual(v.id, x => ({ ...x, format: { ...x.format, displayUnits: 'auto' } }), 'Display units auto') },
          { label: 'Expanded (Full value, e.g. 913,819,038,193)', checked: v.format.displayUnits === 'none', onClick: () => s().updateVisual(v.id, x => ({ ...x, format: { ...x.format, displayUnits: 'none' } }), 'Display units expanded') },
          { label: 'Thousands (K)', checked: v.format.displayUnits === 'thousands', onClick: () => s().updateVisual(v.id, x => ({ ...x, format: { ...x.format, displayUnits: 'thousands' } }), 'Display units thousands') },
          { label: 'Millions (Mln)', checked: v.format.displayUnits === 'millions', onClick: () => s().updateVisual(v.id, x => ({ ...x, format: { ...x.format, displayUnits: 'millions' } }), 'Display units millions') },
          { label: 'Billions (Bln)', checked: v.format.displayUnits === 'billions', onClick: () => s().updateVisual(v.id, x => ({ ...x, format: { ...x.format, displayUnits: 'billions' } }), 'Display units billions') },
          { label: 'Trillions (Trn)', checked: v.format.displayUnits === 'trillions', onClick: () => s().updateVisual(v.id, x => ({ ...x, format: { ...x.format, displayUnits: 'trillions' } }), 'Display units trillions') },
        ]
      },
      { label: 'Add subsection (Sub-KPI)...', icon: <Plus className="h-4 w-4" />, onClick: () => void addSubKpi() },
      { label: 'Create & Link Derived KPI...', icon: <Calculator className="h-4 w-4 text-violet-600" />, onClick: () => useUi.getState().open('derivedKpi', { visualId: v.id, target: 'value' }) },
    ] : []),
    ...(v.type !== 'text' && v.type !== 'image' && v.type !== 'shape' && v.type !== 'slicer' && v.type !== 'decomposition' && v.type !== 'qa' ? [
      { label: 'Ask about this visual', icon: <MessageSquare className="h-4 w-4 text-blue-600" />, onClick: () => useUi.getState().open('ask', { q: `explain ${describe()}` }) },
      { label: 'Where this comes from', icon: <Workflow className="h-4 w-4 text-indigo-600" />, onClick: () => showLineage(`v:${v.id}`) },
      { label: 'Open data in a new sheet', icon: <SheetIcon className="h-4 w-4 text-emerald-600" />, onClick: toSheet },
      { label: 'Write it as code (DAX, SQL, Python)', icon: <Code2 className="h-4 w-4 text-violet-600" />, onClick: () => openCodeStudio({ prompt: describe(), lang: 'dax' }) },
      { label: 'Export data (CSV)', icon: <Download className="h-4 w-4" />, onClick: exportData },
    ] : []),
    { label: 'Save as picture (PNG)', icon: <ImageDown className="h-4 w-4" />, onClick: () => picture('png') },
    { label: 'Save as picture (SVG)', icon: <ImageDown className="h-4 w-4" />, onClick: () => picture('svg') },
    { label: 'Duplicate', icon: <Copy className="h-4 w-4" />, onClick: () => s().addVisual({ ...v, id: undefined as unknown as string, layout: { ...v.layout, y: v.layout.y + v.layout.h } }) },
    { label: 'Move to page', icon: <MoveRight className="h-4 w-4" />, submenu: [
      ...report.pages.filter(p => p.id !== page.id).map(p => ({ label: p.name, onClick: () => { s().moveVisualToPage(v.id, p.id); } })),
      ...(report.pages.length > 1 ? [{ divider: true as const }] : []),
      { label: 'New page', icon: <Plus className="h-4 w-4" />, onClick: () => { s().moveVisualToPage(v.id, 'new'); } },
    ] },
    { label: 'Copy to page', icon: <Copy className="h-4 w-4" />, submenu: [
      ...report.pages.filter(p => p.id !== page.id).map(p => ({ label: p.name, onClick: () => { s().copyVisualToPage(v.id, p.id); } })),
      ...(report.pages.length > 1 ? [{ divider: true as const }] : []),
      { label: 'New page', icon: <Plus className="h-4 w-4" />, onClick: () => { s().copyVisualToPage(v.id, 'new'); } },
    ] },
    ...(v.type === 'slicer' ? slicerMenu(v, report) : [{ label: 'Put on all pages', icon: <Copy className="h-4 w-4" />, onClick: () => {
      const out = copyVisualToAllPages(report, v.id, () => newId('vz'));
      s().updateReport(report.id, () => out.report, 'Put visual on all pages');
      s().toast(out.added ? `Copied to ${out.added} more page${out.added === 1 ? '' : 's'}. Each copy follows its own page's filters.` : 'Every page already has this visual.', 'success');
    } }]),
    { label: v.hidden ? 'Show' : 'Hide', icon: v.hidden ? <Eye className="h-4 w-4" /> : <EyeOff className="h-4 w-4" />, onClick: () => s().setVisualHidden(v.id, !v.hidden) },
    { label: v.locked ? 'Unlock position' : 'Lock position', icon: v.locked ? <Unlock className="h-4 w-4" /> : <Lock className="h-4 w-4" />, onClick: () => s().updateVisual(v.id, x => ({ ...x, locked: !x.locked }), v.locked ? 'Unlock visual' : 'Lock visual') },
    ...(POINT_ACTION_TYPES.includes(v.type) ? [{ label: v.format.pointUrl ? 'Data point web link (on)…' : 'Data point web link…', icon: <ExternalLink className="h-4 w-4" />, onClick: async () => {
      const t = await askText('Web address opened from a data point. {value} is the item clicked; {Field name} is that field\'s item. Leave empty to turn it off.', v.format.pointUrl ?? 'https://www.google.com/search?q={value}');
      if (t === null) return;
      const next = t.trim() || undefined;
      if (next && !pointUrl(next, 'x', {})) { s().toast('The web address must start with http://, https:// or mailto:.', 'error'); return; }
      s().updateVisual(v.id, x => ({ ...x, format: { ...x.format, pointUrl: next } }), 'Data point web link');
      s().toast(next ? 'Right-click a data point and pick Open web address.' : 'Data point web link turned off.', 'success');
    } }] : []),
    { label: 'Interactions', submenu: [
      { label: 'Filter (default)', checked: !v.format.interactions || v.format.interactions === 'filter', onClick: () => s().updateVisual(v.id, x => ({ ...x, format: { ...x.format, interactions: undefined } }), 'Set interaction') },
      { label: 'Highlight', checked: v.format.interactions === 'highlight', onClick: () => s().updateVisual(v.id, x => ({ ...x, format: { ...x.format, interactions: 'highlight' } }), 'Set interaction') },
      { label: 'Ignore clicks (None)', checked: v.format.interactions === 'none', onClick: () => s().updateVisual(v.id, x => ({ ...x, format: { ...x.format, interactions: 'none' } }), 'Set interaction') },
    ] },
    ...(onToggleFocus ? [{ label: isFocused ? 'Exit focus mode' : 'Focus mode', icon: <Maximize2 className="h-4 w-4" />, onClick: onToggleFocus }] : []),
    ...(onToggleSpotlight ? [{ label: spotlightVisualId === v.id ? 'Spotlight (turn off)' : 'Spotlight', icon: <Sparkles className="h-4 w-4" />, onClick: onToggleSpotlight }] : []),
    ...(CONVERTIBLE.includes(v.type) ? [{ label: 'Change type', submenu: CONVERTIBLE.filter(t => t !== v.type).map(t => ({ label: VISUAL_LABEL[t], onClick: () => s().updateVisual(v.id, x => ({ ...x, type: t }), 'Change visual type') })) }] : []),
    { divider: true as const },
    { label: 'Delete', icon: <Trash2 className="h-4 w-4" />, danger: true, onClick: () => s().deleteVisual(v.id) },
  ];

  return (
    <div ref={frameRef} onMouseDown={() => { if (!presenting) s().selectVisual(v.id); }} onMouseLeave={() => { if (tip) { tipKey.current = ''; setTip(null); } }}
      // a field dropped on a visual goes into the well it fits (values, axis, legend)
      onDragOver={e => { if (!presenting && e.dataTransfer.types.includes(FIELD_DND)) { e.preventDefault(); e.stopPropagation(); e.dataTransfer.dropEffect = 'copy'; } }}
      onDrop={e => {
        const raw = e.dataTransfer.getData(FIELD_DND);
        if (!raw || presenting) return;
        e.preventDefault(); e.stopPropagation();
        const { field, type } = JSON.parse(raw);
        const next = addFieldTo(v, field, type);
        if (next) { s().updateVisual(v.id, () => next, 'Add field'); s().selectVisual(v.id); }
        else s().toast(`${VISUAL_LABEL[v.type]} has no room for that field. Drop it on the page to make a new visual.`, 'error');
      }}
      onContextMenu={e => {
        if (presenting) return;
        // a data point's own menu opened: no visual or canvas menu on top of it
        if (e.defaultPrevented) { e.stopPropagation(); return; }
        const target = e.target as HTMLElement;
        if (target.closest('button') || target.closest('select') || target.closest('input')) return;
        e.preventDefault();
        e.stopPropagation();
        setVisualMenu({ x: e.clientX, y: e.clientY });
      }}
      className={cx(
        'group flex h-full flex-col overflow-hidden border transition-all duration-200',
        selected && 'ring-2 ring-blue-500/30',
        spotlightVisualId === v.id && 'ring-4 ring-blue-500/60 shadow-2xl',
      )}
      style={{
        background: bare ? 'transparent' : theme.card,
        borderColor: selected ? '#3b82f6' : bare ? 'transparent' : theme.border,
        opacity: spotlightVisualId && spotlightVisualId !== v.id ? 0.2 : 1,
        pointerEvents: spotlightVisualId && spotlightVisualId !== v.id ? 'none' : undefined,
        borderRadius: v.format.borderRadius !== undefined ? `${v.format.borderRadius}px` : '0.75rem',
        boxShadow: spotlightVisualId === v.id
          ? '0 0 0 3px #3b82f6, 0 20px 25px -5px rgba(59, 130, 246, 0.35)'
          : v.format.shadow === 'none' ? 'none'
          : v.format.shadow === 'medium' ? '0 10px 15px -3px rgb(0 0 0 / 0.1), 0 4px 6px -4px rgb(0 0 0 / 0.1)'
          : v.format.shadow === 'strong' ? '0 20px 25px -5px rgb(0 0 0 / 0.1), 0 8px 10px -6px rgb(0 0 0 / 0.1)'
          : bare && !selected ? 'none' : '0 1px 3px 0 rgb(0 0 0 / 0.1), 0 1px 2px -1px rgb(0 0 0 / 0.1)',
      }}>
      <div className={cx('flex shrink-0 items-center gap-1 px-3 pt-2', !presenting && !v.locked && 'cursor-move visual-drag')} style={{ minHeight: title || !presenting ? 28 : 8 }}>
        <span title={typeof title === 'string' ? title : undefined} className={cx('min-w-0 flex-1 text-[13px] font-semibold', (v.type === 'kpi' || v.type === 'card') ? 'line-clamp-2 break-words text-center leading-tight md:pl-6' : 'truncate')} style={{ color: theme.foreground }}>{title}</span>
        {v.locked && <span title="Position locked on canvas"><Lock className="h-3 w-3 text-slate-400" /></span>}
        {hasFilters && <span title="This visual has its own filters"><Filter className="h-3 w-3" style={{ color: theme.accent }} /></span>}
        {v.type === 'slicer' && v.format.allPages && <span title="This slicer filters every page" className="no-print text-[10px]" style={{ color: theme.accent }}>All pages</span>}
        {v.format.interactions === 'none' && !presenting && <span title="Ignores clicks in other visuals" className="no-print text-[10px]" style={{ color: theme.muted }}>Ignores clicks</span>}
        {ext.controls}
        {canDrill && (
          <span className="no-print flex items-center" onMouseDown={e => e.stopPropagation()}>
            {drill.length > 0 && <button type="button" title="Drill up" onClick={() => setDrill(d => d.slice(0, -1))} className="rounded p-1 hover:bg-black/5" style={{ color: theme.accent }}><ArrowUp className="h-3.5 w-3.5" /></button>}
            <button type="button" title={drillMode ? 'Drill mode on: click a bar to drill into it' : 'Turn on drill down'} onClick={() => setDrillMode(m => !m)} className={cx('rounded p-1', drillMode ? 'bg-blue-500/15' : 'hover:bg-black/5')} style={{ color: drillMode ? theme.accent : theme.muted }}><ArrowDownToLine className="h-3.5 w-3.5" /></button>
          </span>
        )}
        {cross?.visualId === v.id && <button type="button" title="Clear the selection" onMouseDown={e => e.stopPropagation()} onClick={() => s().setCrossFilter(undefined)} className="no-print rounded px-1.5 text-[10px] font-medium hover:bg-black/5" style={{ color: theme.accent }}>Clear</button>}
        {!presenting && (
          <span className={cx('no-print flex transition-opacity md:opacity-0 md:group-hover:opacity-100', selected && 'md:opacity-100')} onMouseDown={e => e.stopPropagation()}>
            {/* drag this to a page tab at the bottom to move the visual there (hold Ctrl to copy it) */}
            {!v.locked && (
              <span draggable role="button" aria-label="Drag to a page tab to move this visual" title="Drag to a page tab to move this visual there (hold Ctrl to copy)"
                onDragStart={e => { e.stopPropagation(); e.dataTransfer.setData(VISUAL_MOVE_DND, v.id); e.dataTransfer.setData('text/plain', title || VISUAL_LABEL[v.type]); e.dataTransfer.effectAllowed = 'copyMove'; }}
                className="hidden cursor-grab rounded p-1 hover:bg-black/5 active:cursor-grabbing md:flex" style={{ color: theme.muted }}><GripVertical className="h-3.5 w-3.5" /></span>
            )}
            {!['text', 'image', 'shape', 'slicer', 'table', 'matrix', 'decomposition', 'kpi', 'card', 'multiCard', 'gauge', 'qa'].includes(v.type) && <button type="button" title={tableView ? 'Show chart' : 'Show as table'} onClick={() => setTableView(t => !t)} className="rounded p-1 hover:bg-black/5" style={{ color: theme.muted }}><TableProperties className="h-3.5 w-3.5" /></button>}
            {onToggleFocus && (
              <button
                type="button"
                title={isFocused ? 'Exit focus mode' : 'Focus mode'}
                onClick={onToggleFocus}
                className="rounded p-1 hover:bg-black/5"
                style={{ color: isFocused ? theme.accent : theme.muted }}
              >
                <Maximize2 className="h-3.5 w-3.5" />
              </button>
            )}
            <Menu align="end" trigger={() => <span className="flex rounded p-1 hover:bg-black/5" style={{ color: theme.muted }}><MoreHorizontal className="h-3.5 w-3.5" /></span>} items={visualMenuItems.slice(1)} />
          </span>
        )}
      </div>
      <div className="min-h-0 flex-1 pb-1" onMouseDown={e => { if (presenting) e.stopPropagation(); }}>
        <OnScreen><VisualBody key={drawKey} visual={shown} filters={filters} cross={cross} onCross={onCross} showTable={tableView} onPointMenu={onPointMenu} onHoverPoint={tipPage ? onHoverPoint : undefined} highlight={highlight} /></OnScreen>
      </div>
      {play.bar}
      {visualMenu && <ContextMenu x={visualMenu.x} y={visualMenu.y} onClose={() => setVisualMenu(null)} items={visualMenuItems} />}
      {pointMenu && <ContextMenu x={pointMenu.x} y={pointMenu.y} onClose={() => setPointMenu(null)} items={[
        { header: pointMenu.label || 'This item' },
        ...(targets.length
          ? targets.map(t => ({ label: `Drill through to ${t.name}`, icon: <ArrowDownToLine className="h-4 w-4" />, onClick: () => s().drillThrough({ pageId: t.id, fromPageId: page.id, filters: [...filters, ...pointMenu.filters], label: pointMenu.label }) }))
          : [{ label: 'Drill through: no page set up for this field', disabled: true }]),
        { label: 'Select this item', icon: <Check className="h-4 w-4" />, onClick: () => onCross({ visualId: v.id, filters: pointMenu.filters.map(f => ({ field: f.field, values: f.values ?? [] })) }) },
        ...pointActionItems(pointMenu),
        { label: 'Show as a table (data point)', icon: <TableProperties className="h-4 w-4" />, onClick: () => setPointTable(pointMenu) },
        ...(cross?.visualId === v.id ? [{ label: 'Clear the selection', icon: <FilterX className="h-4 w-4" />, onClick: () => s().setCrossFilter(undefined) }] : []),
      ]} />}
      {pointTable && <DataPointTable v={shown} filters={[...filters, ...pointTable.filters]} label={pointTable.label} onClose={() => setPointTable(null)} />}
      {tip && tipPage && <TooltipPage page={tipPage} report={report} filters={[...filters, ...tip.filters]} label={tip.label} x={tip.x} y={tip.y} />}
    </div>
  );
}

const TIP_W = 340, TIP_ROW = 24;

/** A tooltip page drawn next to the pointer, filtered to the data point under it. */
const SLICER_VIEWS: { style: NonNullable<Visual['format']['slicerStyle']>; label: string }[] = [
  { style: 'list', label: 'Vertical list' }, { style: 'dropdown', label: 'Dropdown' }, { style: 'buttons', label: 'Tiles' },
  { style: 'horizontal', label: 'Horizontal tiles' }, { style: 'between', label: 'Between (number or date range)' },
  { style: 'relative', label: 'Relative date (last N days, months, years)' },
];

/** The slicer's own menu items: how it looks, one or several picks, and every page. */
function slicerMenu(v: Visual, report: Report): MenuItem[] {
  const s = useStore.getState;
  const fmt = (patch: Partial<Visual['format']>, label: string) => s().updateVisual(v.id, x => ({ ...x, format: { ...x.format, ...patch } }), label);
  const style = v.format.slicerStyle ?? 'list';
  return [
    { label: 'Change view', submenu: [
      ...SLICER_VIEWS.map(o => ({ label: o.label, checked: style === o.style, onClick: () => fmt({ slicerStyle: o.style }, 'Change slicer view') })),
      { divider: true as const },
      { label: 'Single select', checked: !!v.format.singleSelect, onClick: () => fmt({ singleSelect: !v.format.singleSelect }, 'Slicer selection') },
    ] },
    { label: 'Put on all pages', icon: <Copy className="h-4 w-4" />, onClick: () => {
      const out = addSlicerToAllPages(report, v.id, () => newId('vz'));
      s().updateReport(report.id, () => out.report, 'Put slicer on all pages');
      s().toast(out.added ? `Slicer put on ${out.added} more page${out.added === 1 ? '' : 's'}. Picking a value on any page filters every page.` : 'Every page already has this slicer. They now share one selection.', 'success');
    } },
    { label: 'Filter every page', checked: !!v.format.allPages, onClick: () => fmt({ allPages: !v.format.allPages || undefined }, 'Slicer filters every page') },
    { label: 'Sync with same slicers on other pages', checked: !!v.format.syncGroup, onClick: () => fmt({ syncGroup: v.format.syncGroup ? undefined : syncGroupFor(v) }, 'Sync slicer') },
  ];
}

function TooltipPage({ page, report, filters, label, x, y }: { page: ReportPage; report: Report; filters: VisualFilter[]; label: string; x: number; y: number }) {
  const theme = report.theme ?? DEFAULT_THEME;
  const ref = useRef<HTMLDivElement>(null);
  const rows = Math.max(4, ...page.visuals.map(v => v.layout.y + v.layout.h));
  const h = Math.min(420, rows * TIP_ROW);
  const scaleY = h / (rows * TIP_ROW);
  const [pos, setPos] = useState({ left: x + 16, top: y + 16 });
  useLayoutEffect(() => {
    const w = TIP_W + 2, hh = h + 30;
    const left = x + 16 + w > window.innerWidth ? Math.max(4, x - 16 - w) : x + 16;
    const top = y + 16 + hh > window.innerHeight ? Math.max(4, y - 16 - hh) : y + 16;
    setPos({ left, top });
  }, [x, y, h]);
  const noop = () => undefined;
  return createPortal(
    <div ref={ref} className={cx('rv-themed pointer-events-none fixed z-[900] overflow-hidden rounded-lg border shadow-xl', theme.dark && 'rv-dark')}
      style={{ ...themeStyle(theme), left: pos.left, top: pos.top, width: TIP_W, background: theme.background, borderColor: theme.border }}>
      <div className="truncate px-2 pt-1.5 text-xs font-semibold" style={{ color: theme.foreground }}>{label}</div>
      <div className="relative" style={{ height: h }}>
        {page.visuals.length === 0 && <div className="p-3 text-xs" style={{ color: theme.muted }}>The tooltip page "{page.name}" has no visuals yet.</div>}
        {page.visuals.map(v => (
          <div key={v.id} className="absolute flex flex-col overflow-hidden rounded-md border" style={{ left: `${(v.layout.x / 12) * 100}%`, width: `${(v.layout.w / 12) * 100}%`, top: v.layout.y * TIP_ROW * scaleY, height: v.layout.h * TIP_ROW * scaleY, background: theme.card, borderColor: theme.border, padding: 2 }}>
            {v.title && <div className="truncate px-1.5 text-[10px] font-semibold" style={{ color: theme.foreground }}>{v.title}</div>}
            <div className="min-h-0 flex-1">
              <VisualBody visual={v.type === 'card' || v.type === 'kpi' ? { ...v, format: { ...v.format, fontSize: Math.min(v.format.fontSize ?? 32, 22) } } : v} filters={effectiveFilters(page, v, undefined, filters, report)} onCross={noop} />
            </div>
          </div>
        ))}
      </div>
    </div>,
    document.body,
  );
}

function autoTitle(v: Visual, model: ReturnType<typeof useStore.getState>['model']): string {
  const vals = v.values.map(f => model.fieldLabel(f));
  if (v.type === 'slicer') return v.category[0] ? model.fieldLabel(v.category[0]) : '';
  if (v.type === 'card' || v.type === 'gauge' || v.type === 'kpi') return vals[0] ?? '';
  if (v.type === 'decomposition') return vals[0] ? `${vals[0]} breakdown` : '';
  const col = v.values[0] ? model.fieldLabel({ ...v.values[0], agg: undefined, label: undefined }) : '';
  if (v.type === 'histogram' || v.type === 'boxPlot') return col ? `Spread of ${col}${v.type === 'boxPlot' && v.category[0] ? ` by ${model.fieldLabel(v.category[0])}` : ''}` : '';
  if (v.type === 'keyInfluencers') return col ? `What influences ${col}` : 'Key influencers';
  if (v.type === 'gantt') return v.category[0] ? `${model.fieldLabel(v.category[0])} timeline` : '';
  if (v.type === 'qa') return 'Q&A';
  if (v.type === 'python' || v.type === 'rScript') return VISUAL_LABEL[v.type];
  if (v.type === 'scatter' && vals[0] && v.secondary?.[0]) return `${vals[0]} and ${model.fieldLabel(v.secondary[0])}${v.category[0] ? ` by ${model.fieldLabel(v.category[0])}` : ''}`;
  if (v.type === 'combo' || v.type === 'comboStacked') vals.push(...(v.secondary ?? []).map(f => model.fieldLabel(f)));
  if (!vals.length) return v.category.map(c => model.fieldLabel(c)).join(', ');
  const by = v.category.map(c => model.fieldLabel(c)).concat(v.series ? [model.fieldLabel(v.series)] : []);
  return `${vals.join(', ')}${by.length ? ' by ' + by.join(' and ') : ''}${v.multiples ? `, for each ${model.fieldLabel(v.multiples)}` : ''}`;
}
