import { useEffect, type MouseEvent as ReactMouseEvent } from 'react';
import { SpeedInsights } from '@vercel/speed-insights/react';
import { TrustBar } from './ui/shell/SecurityCentre';
import { OfflineAiSetup } from './ui/shell/OfflineAiSetup';
import { Analytics } from '@vercel/analytics/react';
import { useStore } from './store/store';
import { useUi } from './store/ui';
import { TopBar } from './ui/shell/TopBar';
import { NavRail, Toasts, DropZone, StartScreen } from './ui/shell/Shell';
import { AppContextMenu } from './ui/shell/AppContextMenu';
import { AccountWelcome } from './ui/account/AccountButton';
import { MeeGroupPage } from './ui/account/MeeGroupPage';
import { BannedWall } from './ui/account/BannedWall';
import { DriveRevokedNotice } from './ui/drive/DrivePanel';
import { Ribbon } from './ui/grid/Ribbon';
import { FormulaBar } from './ui/grid/FormulaBar';
import { SplitGrid } from './ui/grid/SplitGrid';
import { TouchToolbar } from './ui/grid/TouchToolbar';
import { useTouchUi } from './ui/common';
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
import { CodeStudio } from './ui/code/CodeStudio';
import { DashboardErrorBoundary } from './ui/report/ReportErrorBoundary';
import { ViewErrorBoundary } from './ui/ViewErrorBoundary';
import { AskHost } from './ui/ask';
import { LoadingScreen, nextFrame } from './ui/shell/Loading';
import { HelpDialogs, AppHelpers } from './ui/shell/HelpCentre';
import { isRecentsRoute, lastOpenedId, listRecent, loadLocal } from './io/persist';
import { OfflineSafety } from './ui/shell/OfflineSafety';
import { VaultGuard } from './ui/shell/DeviceEncryption';

function SheetView() {
  // a cell inside a PivotTable brings up its PivotTable Fields pane, as in Excel
  const pivotId = useActivePivotId();
  const touch = useTouchUi();
  return (
    <div className="flex min-h-0 flex-1 flex-col">
      <Ribbon />
      <FormulaBar />
      <div className="flex min-h-0 flex-1">
        <div className="relative flex min-h-0 min-w-0 flex-1 flex-col"><SplitGrid />{touch && <TouchToolbar />}</div>
        {pivotId && <PivotFieldsPane pivotId={pivotId} />}
      </div>
      <SheetTabs />
      <CreatePivotHost />
    </div>
  );
}

const VIEW_LABEL: Record<string, string> = { sheet: 'Sheets', data: 'Data model', pivot: 'Pivot tables', report: 'Analytics', consolidated: 'Consolidated report', code: 'Code studio' };

/** Links that only show when tabbed to, so a keyboard user can jump past the bars to the work. */
function SkipLinks() {
  const go = (e: ReactMouseEvent, sel: string) => {
    e.preventDefault();
    const el = document.querySelector<HTMLElement>(sel);
    el?.focus();
  };
  const cls = 'sr-only focus:not-sr-only focus:fixed focus:left-2 focus:top-2 focus:z-[5000] focus:rounded-md focus:bg-blue-600 focus:px-3 focus:py-2 focus:text-sm focus:font-medium focus:text-white focus:shadow-lg';
  return (
    <>
      <a href="#main" className={cls} onClick={e => go(e, '[aria-label="Spreadsheet grid"], [data-big-grid="1"], main#main')}>Skip to main content</a>
      <a href="#views" className={cls} onClick={e => go(e, 'nav[aria-label="Views"] [aria-current="page"]')}>Skip to the views bar</a>
    </>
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
    // macro shortcuts take priority over the sheet (capture phase); the app's own commands are in shell/appCommands
    const m = (e: KeyboardEvent) => {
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
      <SkipLinks />
      <TopBar />
      <TrustBar />
      <div className="flex min-h-0 flex-1 flex-col-reverse md:flex-row">
        <NavRail />
        <main id="main" tabIndex={-1} aria-label={VIEW_LABEL[view]} className="flex min-h-0 min-w-0 flex-1 flex-col focus:outline-none">
          {view === 'sheet' && <ViewErrorBoundary name="sheet"><SheetView /></ViewErrorBoundary>}
          {view === 'data' && <ViewErrorBoundary name="data"><DataView /></ViewErrorBoundary>}
          {view === 'pivot' && <ViewErrorBoundary name="pivot"><PivotView /></ViewErrorBoundary>}
          {view === 'report' && (
            <DashboardErrorBoundary>
              <ReportView />
            </DashboardErrorBoundary>
          )}
          {view === 'consolidated' && <ViewErrorBoundary name="report"><ConsolidatedReportView /></ViewErrorBoundary>}
          {view === 'code' && <ViewErrorBoundary name="code"><CodeStudio /></ViewErrorBoundary>}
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

  // Direct /recents shortcut detection across ANY domain (e.g. meebi.meeket.in/recents, meebi.in/recents, meebi.vercel.app/recents)
  useEffect(() => {
    if (!isRecentsRoute() || useStore.getState().started) return;
    let cancelled = false;

    async function handleRecentsRoute() {
      const ui = useUi.getState();
      ui.setLoading({
        title: 'Opening Last Workbook (/recents)',
        stage: 'Checking recent workbooks in local browser storage...',
        done: 0.15,
        note: 'Direct /recents shortcut detected. Restoring your last active workbook...'
      });
      await nextFrame();

      try {
        const lastId = await lastOpenedId();
        const recents = await listRecent();
        const target = recents.find(r => r.id === lastId) ?? recents[0];

        if (!target) {
          ui.setLoading(null);
          useStore.getState().toast('No recent workbook found in this browser. Showing start screen.', 'info');
          return;
        }

        ui.setLoading({
          title: `Reopening ${target.name} (/recents)`,
          stage: 'Restoring sheets, tables, data models & visual reports...',
          done: 0.45,
          note: 'Direct /recents shortcut: Reading saved records from browser storage...'
        });
        await nextFrame();

        const wb = await loadLocal(target.id, done => {
          if (!cancelled) {
            ui.setLoading({
              title: `Reopening ${target.name} (/recents)`,
              stage: 'Reading saved records...',
              done: 0.45 + done * 0.45
            });
          }
        });

        if (cancelled) return;

        if (wb) {
          ui.setLoading({ title: `Opening ${target.name}`, stage: 'Setting up views...', done: 0.95 });
          await nextFrame();
          useStore.getState().openWorkbook(wb);
          ui.setLoading({ title: 'Ready', stage: 'Workspace restored', done: 1 });
          await nextFrame();
          useStore.getState().toast(`Restored recent workbook "${wb.name}" via /recents`, 'success');
        } else {
          useStore.getState().toast('The recent workbook could not be loaded or was cleared.', 'error');
        }
      } catch (err) {
        console.error('Failed to auto-open /recents:', err);
        useStore.getState().toast(err instanceof Error && err.name === 'DamagedWorkbookError' ? err.message : 'Failed to restore recent workbook.', 'error');
      } finally {
        ui.setLoading(null);
      }
    }

    void handleRecentsRoute();
    return () => { cancelled = true; };
  }, []);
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
      <AppContextMenu />
      <AccountWelcome />
      <MeeGroupPage />
      <BannedWall />
      <DriveRevokedNotice />
      <OfflineAiSetup />
      <OfflineSafety />
      <AskHost />
      <LoadingScreen />
      <VaultGuard />
      {enableInsights && (
        <>
          {/* the address only, never its ?query or #part (a Drive invite carries a file id there) */}
          <Analytics beforeSend={e => ({ ...e, url: stripQuery(e.url) })} />
          <SpeedInsights beforeSend={e => ({ ...e, url: stripQuery(e.url) })} />
        </>
      )}
    </DropZone>
  );
}

/** A page address without its query string or fragment, for usage statistics. */
export const stripQuery = (url: string) => url.split(/[?#]/)[0];
