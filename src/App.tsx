import { useEffect, useState } from 'react';
import { useStore } from './store/store';
import { useUi } from './store/ui';
import { TopBar } from './ui/shell/TopBar';
import { NavRail, Toasts, DropZone, StartScreen } from './ui/shell/Shell';
import { Ribbon } from './ui/grid/Ribbon';
import { FormulaBar } from './ui/grid/FormulaBar';
import { Grid } from './ui/grid/Grid';
import { SheetTabs } from './ui/grid/SheetTabs';
import { GridDialogs } from './ui/grid/Dialogs';
import { ObjectDialogs } from './ui/grid/SheetObjects';
import { ExtraDialogs } from './ui/grid/ExtraDialogs';
import { SheetPrintHost } from './ui/grid/SheetPrint';
import { AlertWatcher } from './ui/insights/Automation';
import { runMacro } from './macros/runtime';
import { DataView } from './ui/data/DataView';
import { PivotView } from './ui/pivot/PivotView';
import { ReportView } from './ui/report/ReportView';
import { lastOpenedId, loadLocal } from './io/persist';
import { AskHost } from './ui/ask';

function SheetView() {
  return (
    <div className="flex min-h-0 flex-1 flex-col">
      <Ribbon />
      <FormulaBar />
      <Grid />
      <SheetTabs />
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
      if (k === 'z') { e.preventDefault(); if (e.shiftKey) s.redo(); else s.undo(); }
      else if (k === 'y') { e.preventDefault(); s.redo(); }
      else if (k === 's') { e.preventDefault(); window.dispatchEvent(new CustomEvent('meebi:save')); }
      else if (k === 'o') { e.preventDefault(); window.dispatchEvent(new CustomEvent('meebi:open')); }
      else if (k === 'p') { e.preventDefault(); if (s.view === 'sheet') useUi.getState().open('print'); else window.print(); }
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
          {view === 'report' && <ReportView />}
        </main>
      </div>
      <GridDialogs />
      <ObjectDialogs />
      <ExtraDialogs />
      <SheetPrintHost />
      <AlertWatcher />
    </div>
  );
}

export default function App() {
  const started = useStore(s => s.started);
  const [booting, setBooting] = useState(true);
  useEffect(() => {
    // reopen the workbook that was open last time
    lastOpenedId()
      .then(id => (id ? loadLocal(id) : null))
      .then(wb => { if (wb) useStore.getState().openWorkbook(wb); })
      .catch(() => undefined)
      .finally(() => setBooting(false));
  }, []);
  useEffect(() => {
    const name = useStore.getState().wb.name;
    document.title = started ? `${name} | MeeBI` : 'MeeBI';
  });
  if (booting) return <div className="flex h-full items-center justify-center text-sm text-slate-400">Loading…</div>;
  return (
    <DropZone>
      {started ? <Workspace /> : <StartScreen />}
      <Toasts />
      <AskHost />
    </DropZone>
  );
}
