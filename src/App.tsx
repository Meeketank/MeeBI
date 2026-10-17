import { useEffect } from 'react';
import { SpeedInsights } from '@vercel/speed-insights/react';
import { useStore } from './store/store';
import { useUi } from './store/ui';
import { TopBar } from './ui/shell/TopBar';
import { NavRail, Toasts, DropZone, StartScreen } from './ui/shell/Shell';
import { Ribbon } from './ui/grid/Ribbon';
import { FormulaBar } from './ui/grid/FormulaBar';
import { SplitGrid } from './ui/grid/SplitGrid';
import { ValidationAlertHost } from './ui/grid/GridTools';
import { SheetTabs } from './ui/grid/SheetTabs';
import { GridDialogs } from './ui/grid/Dialogs';
import { FinanceDialogs } from './ui/finance/FinanceDialogs';
import { ObjectDialogs } from './ui/grid/SheetObjects';
import { ExtraDialogs } from './ui/grid/ExtraDialogs';
import { SheetPrintHost } from './ui/grid/SheetPrint';
import { AlertWatcher } from './ui/insights/Automation';
import { runMacro } from './macros/runtime';
import { DataView } from './ui/data/DataView';
import { PivotView } from './ui/pivot/PivotView';
import { PivotFieldsPane, CreatePivotHost, useActivePivotId } from './ui/pivot/SheetPivot';
import { ReportView } from './ui/report/ReportView';
import { ConsolidatedReportView } from './ui/report/ConsolidatedReportView';
import { DashboardErrorBoundary } from './ui/report/ReportErrorBoundary';
import { AskHost } from './ui/ask';
import { LoadingScreen } from './ui/shell/Loading';
import { HelpDialogs, AppHelpers } from './ui/shell/HelpCentre';

function SheetView() {
  // a cell inside a PivotTable brings up its PivotTable Fields pane, as in Excel
  const pivotId = useActivePivotId();
  return (
    <div className="flex min-h-0 flex-1 flex-col">
      <Ribbon />
      <FormulaBar />
      <div className="flex min-h-0 flex-1">
        <div className="flex min-h-0 min-w-0 flex-1 flex-col"><SplitGrid /></div>
        {pivotId && <PivotFieldsPane pivotId={pivotId} />}
      </div>
      <SheetTabs />
      <CreatePivotHost />
    </div>
  );
}

function Workspace() {
  const view = useStore(s => s.view);
  useEffect(() => {
    // app-wide shortcuts when focus isn't in a text field (the grid handles its own)
    const h = (e: KeyboardEvent) => {
      const t = e.target as HTMLElement;
      if (t.closest('input, textarea, select, [contenteditable="true"]') || document.querySelector('[role="dialog"]')) return;
      if (!(e.ctrlKey || e.metaKey)) return;
      const k = e.key.toLowerCase();
      const s = useStore.getState();
      if (e.altKey && (k === 'h' || k === 'd')) {
        e.preventDefault();
        if (k === 'h') s.applyCellStyleBulk('headers', e.shiftKey);
        else s.applyCellStyleBulk('data', e.shiftKey);
        return;
      }
      if (k === 'z') { e.preventDefault(); if (e.shiftKey) s.redo(); else s.undo(); }
      else if (k === 'y') { e.preventDefault(); s.redo(); }
      else if (k === 's') { e.preventDefault(); window.dispatchEvent(new CustomEvent('meebi:save')); }
      else if (k === 'o') { e.preventDefault(); window.dispatchEvent(new CustomEvent('meebi:open')); }
      else if (k === 'p') { e.preventDefault(); if (s.view === 'sheet') useUi.getState().open('print'); else window.print(); }
      else if (k === 'r') {
        e.preventDefault();
        if (e.shiftKey) {
          s.recalc();
          s.model.setWorkbook(s.wb);
          s.toast('Recalculated & refreshed workbook', 'success');
        } else {
          useUi.getState().open('replace');
        }
      }
    };
    // macro shortcuts and the command palette take priority (capture phase)
    const m = (e: KeyboardEvent) => {
      if ((e.ctrlKey || e.metaKey) && e.shiftKey && e.key.toLowerCase() === 'p') { e.preventDefault(); e.stopPropagation(); useUi.getState().open('palette'); return; }
      if (!(e.ctrlKey || e.metaKey || e.altKey) || ['Control', 'Shift', 'Alt', 'Meta'].includes(e.key)) return;
      const combo = [e.ctrlKey || e.metaKey ? 'Ctrl' : '', e.altKey ? 'Alt' : '', e.shiftKey ? 'Shift' : '', e.key.length === 1 ? e.key.toUpperCase() : e.key].filter(Boolean).join('+');
      const macro = useStore.getState().wb.macros?.find(x => x.shortcut === combo);
      if (!macro) return;
      e.preventDefault(); e.stopPropagation();
      runMacro(macro).then(r => { if (!r.ok) useStore.getState().toast(`Macro "${macro.name}" failed: ${r.error}`, 'error'); });
    };
    window.addEventListener('keydown', h);
    window.addEventListener('keydown', m, true);
    return () => { window.removeEventListener('keydown', h); window.removeEventListener('keydown', m, true); };
  }, []);
  return (
    <div className="flex h-full flex-col">
      <TopBar />
      <div className="flex min-h-0 flex-1 flex-col-reverse md:flex-row">
        <NavRail />
        <main className="flex min-h-0 min-w-0 flex-1 flex-col">
          {view === 'sheet' && <SheetView />}
          {view === 'data' && <DataView />}
          {view === 'pivot' && <PivotView />}
          {view === 'report' && (
            <DashboardErrorBoundary>
              <ReportView />
            </DashboardErrorBoundary>
          )}
          {view === 'consolidated' && <ConsolidatedReportView />}
        </main>
      </div>
      <GridDialogs />
      <FinanceDialogs />
      <ValidationAlertHost />
      <ObjectDialogs />
      <ExtraDialogs />
      <SheetPrintHost />
      <AlertWatcher />
      <HelpDialogs />
      <AppHelpers />
    </div>
  );
}

// the page's own title (set in index.html for search engines) is kept on the start screen
const HOME_TITLE = typeof document !== 'undefined' ? document.title : 'MeeBI';

export default function App() {
  const started = useStore(s => s.started);
  useEffect(() => {
    const name = useStore.getState().wb.name;
    document.title = started ? `${name} | MeeBI` : HOME_TITLE;
  });
  // Enable Speed Insights only for production website (not desktop app or local dev)
  const enableInsights = import.meta.env.PROD 
    && typeof window !== 'undefined' 
    && !window.__TAURI_INTERNALS__ 
    && location.protocol === 'https:' 
    && !/(^|\.)localhost$|^127\./.test(location.hostname);
  return (
    <DropZone>
      {started ? <Workspace /> : <StartScreen />}
      <Toasts />
      <AskHost />
      <LoadingScreen />
      {enableInsights && <SpeedInsights />}
    </DropZone>
  );
}
