import { useEffect, useState, type ReactNode, type KeyboardEvent as ReactKeyboardEvent } from 'react';
import { AppearanceButton } from './AppearanceButton';
import { SampleGallery, ToolkitGallery, openSampleKind } from './gallery';
import { askConfirm } from '../ask';
import { PrivacyLink } from './SecurityCentre';
import { FlaskConical } from 'lucide-react';
import { Sheet as SheetIcon, Database, LayoutGrid, BarChart3, FileSpreadsheet, FolderOpen, Plus, Trash2, X, Info, AlertCircle, CheckCircle2, Upload, Keyboard, GitCompareArrows, ScanText, Wrench, Globe, Download, ClipboardPaste, FileText, Code2, Search, Archive, Pin, PinOff } from 'lucide-react';
import { useStore, type View } from '../../store/store';
import { hasReportContent } from '../../engine/workbook';
import { useUi } from '../../store/ui';
import { cx, Btn, dateStamp } from '../common';
import { listRecent, loadLocal, forgetLocal, lastOpenedId, setPinned, filterRecent, type RecentEntry } from '../../io/persist';
import { CrashNotice, BackupDialog, restoreFromFile } from './OfflineSafety';
import { openAnyFile, openFile, ALL_ACCEPT, importIntoWorkbook, droppedFolderFiles, openDroppedFolder } from './fileActions';
import { nextFrame } from './Loading';
import { switchView } from './appCommands';
import { shortcutLabel, ariaKeys, useShortcutVersion } from './shortcuts';
import { PasteDataDialog } from '../data/PasteDataDialog';
import { ToolsHub, type ToolId } from '../tools/ToolsHub';
import { LabsHub } from '../labs/LabsHub';
import { DriveHomeCard } from '../drive/DrivePanel';
import { AccountButton } from '../account/AccountButton';
import { FeedbackButton } from './Feedback';
import { isDesktop } from '../../desktop';

export function NavRail() {
  const view = useStore(s => s.view);
  const canReport = useStore(s => hasReportContent(s.wb));
  const counts = {
    tables: useStore(s => s.wb.tables.length),
    pivots: useStore(s => s.wb.pivots.length),
    reports: useStore(s => s.wb.reports.length),
  };
  const items: { id: View; label: string; icon: ReactNode; badge?: number; hint: string }[] = [
    { id: 'sheet', label: 'Sheets', icon: <SheetIcon className="h-5 w-5" />, hint: 'Spreadsheet: cells, formulas, formatting' },
    { id: 'data', label: 'Data', icon: <Database className="h-5 w-5" />, badge: counts.tables, hint: 'Data model: tables, column types, relationships, measures' },
    { id: 'pivot', label: 'Pivots', icon: <LayoutGrid className="h-5 w-5" />, badge: counts.pivots, hint: 'Pivot tables' },
    { id: 'report', label: 'Analytics', icon: <BarChart3 className="h-5 w-5" />, badge: counts.reports, hint: 'Interactive dashboards (like Power BI)' },
    { id: 'consolidated', label: 'Report', icon: <FileText className="h-5 w-5" />, hint: 'Consolidated Report: Schema, relationships, formulas, pivots, landscape visuals & conclusion' },
    { id: 'code', label: 'Code', icon: <Code2 className="h-5 w-5" />, hint: 'Code studio: write, run and save DAX, Power Query (M), SQL and Python; English to code and back' },
  ];
  useShortcutVersion();
  // Up and Down (Left and Right on a phone's bottom bar), Home and End move between the views
  const navKeys = (e: ReactKeyboardEvent<HTMLElement>) => {
    if (!['ArrowDown', 'ArrowUp', 'ArrowLeft', 'ArrowRight', 'Home', 'End'].includes(e.key)) return;
    const btns = [...e.currentTarget.querySelectorAll<HTMLButtonElement>('button[data-view]')];
    const i = btns.indexOf(document.activeElement as HTMLButtonElement);
    if (i < 0) return;
    e.preventDefault();
    const n = e.key === 'Home' ? 0 : e.key === 'End' ? btns.length - 1 : (i + (e.key === 'ArrowDown' || e.key === 'ArrowRight' ? 1 : -1) + btns.length) % btns.length;
    btns[n].focus();
  };
  return (
    <nav id="views" onKeyDown={navKeys} className="no-print flex h-[calc(3.5rem+env(safe-area-inset-bottom))] w-full shrink-0 flex-row items-center justify-around gap-1 border-t border-slate-200 bg-slate-50 px-[max(0.25rem,env(safe-area-inset-left))] pb-[env(safe-area-inset-bottom)] md:h-auto md:w-[68px] md:flex-col md:justify-start md:border-r md:border-t-0 md:px-0 md:py-2" aria-label="Views">
      {items.map(it => (
        <button type="button" key={it.id} data-view={it.id}
          title={`${it.id === 'consolidated' && !canReport ? 'Report: add some data first' : it.hint}${shortcutLabel(`view:${it.id}`) ? ` (${shortcutLabel(`view:${it.id}`)})` : ''}`}
          onClick={() => void switchView(it.id)} aria-disabled={it.id === 'consolidated' && !canReport}
          aria-current={view === it.id ? 'page' : undefined} aria-keyshortcuts={ariaKeys(`view:${it.id}`)}
          aria-label={`${it.label}${it.badge ? `, ${it.badge} ${({ data: 'table', pivot: 'pivot', report: 'dashboard' } as Record<string, string>)[it.id] ?? 'item'}${it.badge === 1 ? '' : 's'}` : ''}`}
          className={cx('relative flex w-16 flex-col items-center gap-0.5 rounded-lg py-1.5 text-[11px] md:w-14 md:py-2 font-medium transition-colors focus:outline-none focus-visible:ring-2 focus-visible:ring-blue-500 focus-visible:ring-offset-1', view === it.id ? 'bg-gradient-to-b from-blue-600 to-indigo-600 text-white shadow-md shadow-blue-600/25' : 'text-slate-600 hover:bg-slate-200/70 hover:text-slate-900', it.id === 'consolidated' && !canReport && view !== it.id && 'opacity-40')}>
          <span aria-hidden className="contents">{it.icon}</span>
          {it.label}
          {!!it.badge && <span aria-hidden className={cx('absolute right-1 top-1 min-w-4 rounded-full px-1 text-[10px] leading-4', view === it.id ? 'bg-white/25 text-white' : 'bg-slate-200 text-slate-600')}>{it.badge}</span>}
        </button>
      ))}
      <button type="button" title={`Keyboard shortcuts${shortcutLabel('shortcuts') ? ` (${shortcutLabel('shortcuts')})` : ''}`} aria-label="Keyboard shortcuts" aria-keyshortcuts={ariaKeys('shortcuts')} onClick={() => useUi.getState().open('shortcuts')} className="hidden rounded-lg p-2 md:block text-slate-400 hover:bg-slate-200/70 hover:text-slate-700 focus:outline-none focus-visible:ring-2 focus-visible:ring-blue-500"><Keyboard className="h-4 w-4" aria-hidden /></button>
    </nav>
  );
}

export function Toasts() {
  const toasts = useStore(s => s.toasts);
  const touring = useUi(s => s.dialog?.kind === 'tour'); // the tour card sits mid-screen: toasts wait until it closes
  const hold = (id: number, held: boolean) => useStore.getState().holdToast(id, held);
  return (
    <div className={cx('no-print pointer-events-none fixed bottom-[calc(4rem+env(safe-area-inset-bottom))] left-3 right-3 z-[2000] flex flex-col gap-2 sm:left-auto sm:right-4 sm:w-[400px] sm:max-w-[calc(100vw-2rem)] md:bottom-12', touring && 'invisible')} role="status" aria-live="polite">
      {toasts.map((t, ti) => {
        const actions = t.actions ?? (t.action ? [t.action] : []);
        return (
          <div key={t.id} role={t.kind === 'error' ? 'alert' : undefined}
            onMouseEnter={() => hold(t.id, true)} onMouseLeave={() => hold(t.id, false)}
            onFocus={() => hold(t.id, true)} onBlur={e => { if (!e.currentTarget.contains(e.relatedTarget as Node)) hold(t.id, false); }}
            className={cx(ti < toasts.length - 1 && 'max-sm:hidden', 'anim-toast pointer-events-auto flex min-w-0 items-start gap-2 rounded-lg border px-3 py-2.5 text-sm shadow-lg',
              t.kind === 'error' ? 'border-red-200 bg-red-50 text-red-800' : t.kind === 'success' ? 'border-emerald-200 bg-white text-slate-800' : 'border-slate-200 bg-white text-slate-800')}>
            {t.kind === 'error' ? <AlertCircle className="mt-0.5 h-4 w-4 shrink-0" /> : t.kind === 'success' ? <CheckCircle2 className="mt-0.5 h-4 w-4 shrink-0 text-emerald-600" /> : <Info className="mt-0.5 h-4 w-4 shrink-0 text-blue-600" />}
            <div className="min-w-0 flex-1">
              {/* long file names break anywhere instead of running off the edge */}
              <p className="break-words [overflow-wrap:anywhere]">{t.msg}</p>
              {!!actions.length && (
                <div className="mt-1.5 flex flex-wrap gap-x-3 gap-y-1">
                  {actions.map((a, i) => (
                    <button key={i} type="button" onClick={() => { a.run(); useStore.getState().dismissToast(t.id); }}
                      className={cx('rounded font-semibold hover:underline focus:outline-none focus-visible:ring-2 focus-visible:ring-blue-500', i === 0 ? 'text-blue-700' : 'text-slate-600 hover:text-slate-900')}>{a.label}</button>
                  ))}
                </div>
              )}
            </div>
            <button type="button" onClick={() => useStore.getState().dismissToast(t.id)} className="-m-1.5 shrink-0 rounded p-1.5 text-slate-400 hover:text-slate-700" aria-label="Dismiss message"><X className="h-3.5 w-3.5" /></button>
          </div>
        );
      })}
    </div>
  );
}

/** Whole-window drop zone for files. */
export function DropZone({ children }: { children: ReactNode }) {
  const [over, setOver] = useState(false);
  const started = useStore(s => s.started);
  return (
    <div className="relative h-full"
      onDragOver={e => { if (e.dataTransfer.types.includes('Files')) { e.preventDefault(); setOver(true); } }}
      onDragLeave={e => { if (e.currentTarget === e.target || !e.currentTarget.contains(e.relatedTarget as Node)) setOver(false); }}
      onDrop={e => {
        const f = e.dataTransfer.files?.[0];
        setOver(false);
        if (!f) return;
        e.preventDefault();
        // a folder (a Power BI project, say): read its files before the drop event ends
        const folder = droppedFolderFiles(e.dataTransfer.items);
        void folder.then(files => {
          if (files) { void openDroppedFolder(files); return; }
          if (started && !/\.(meebi|tank|json)$/i.test(f.name)) importIntoWorkbook(f);
          else openFile(f);
        }, () => { if (started && !/\.(meebi|tank|json)$/i.test(f.name)) importIntoWorkbook(f); else openFile(f); });
      }}>
      {children}
      {over && (
        <div className="pointer-events-none absolute inset-0 z-[3000] flex items-center justify-center bg-blue-600/10 backdrop-blur-[1px]">
          <div className="rounded-2xl border-2 border-dashed border-blue-500 bg-white px-10 py-8 text-center shadow-xl">
            <Upload className="mx-auto mb-2 h-8 w-8 text-blue-600" />
            <p className="font-semibold text-slate-800">{started ? 'Drop to add the data to this workbook' : 'Drop to open'}</p>
            <p className="text-sm text-slate-500">Excel (.xlsx, .xls), CSV, or a MeeBI workbook</p>
          </div>
        </div>
      )}
    </div>
  );
}

export function StartScreen() {
  const [recent, setRecent] = useState<RecentEntry[]>([]);
  const [lastId, setLastId] = useState<string | null>(null);
  const [pasteOpen, setPasteOpen] = useState(false);
  const [pastedText, setPastedText] = useState('');
  const [pastedHtml, setPastedHtml] = useState('');
  const [tool, setTool] = useState<ToolId | null>(null);
  const [labs, setLabs] = useState(false);

  const [query, setQuery] = useState('');
  const [backups, setBackups] = useState(false);
  useEffect(() => {
    const load = () => { listRecent().then(setRecent); lastOpenedId().then(setLastId); };
    load();
    // a restored backup adds workbooks to the list
    window.addEventListener('meebi:recent-changed', load);
    return () => window.removeEventListener('meebi:recent-changed', load);
  }, []);
  const shown = filterRecent(recent, query);

  // Global paste handler: pressing Ctrl+V anywhere on the home screen opens Paste Data directly
  useEffect(() => {
    const onPaste = (e: ClipboardEvent) => {
      const active = document.activeElement;
      if (active && (active.tagName === 'INPUT' || active.tagName === 'TEXTAREA' || (active as HTMLElement).isContentEditable)) return;
      const t = e.clipboardData?.getData('text/plain');
      if (t && t.trim()) {
        e.preventDefault();
        setPastedText(t);
        setPastedHtml(e.clipboardData?.getData('text/html') ?? '');
        setPasteOpen(true);
      }
    };
    window.addEventListener('paste', onPaste);
    return () => window.removeEventListener('paste', onPaste);
  }, []);

  // the app always opens here; the workbook used last is one click away instead of reopening by itself
  const last = recent.find(r => r.id === lastId) ?? recent[0];
  const open = async (id: string) => {
    // a big workbook is put back together from its saved pieces, with progress shown
    const ui = useUi.getState();
    const name = recent.find(r => r.id === id)?.name ?? 'workbook';
    ui.setLoading({ title: `Reopening ${name}`, done: 0, stage: 'Reading the saved rows from this browser' });
    await nextFrame();
    try {
      let wb;
      try { wb = await loadLocal(id, done => ui.setLoading({ done: done * 0.85, stage: 'Reading the saved rows from this browser' })); }
      catch (e) { useStore.getState().toast((e as Error).message, 'error', undefined, 15_000); return; }
      if (!wb) { useStore.getState().toast('That workbook is no longer stored in this browser.', 'error'); return; }
      ui.setLoading({ done: 0.9, stage: 'Setting up the sheets' });
      await nextFrame();
      useStore.getState().openWorkbook(wb);
      ui.setLoading({ done: 1, stage: 'Ready' });
      await nextFrame();
    } finally { ui.setLoading(null); }
  };
  return (
    <div className="h-full overflow-auto bg-slate-50">
      {/* hero: the same navy, grid and glow as the loading splash, so the app opens without a jump */}
      <section className="relative overflow-hidden bg-[#0b1220] text-slate-300">
        <div aria-hidden className="mb-drift pointer-events-none absolute -inset-[10%] bg-[radial-gradient(55%_90%_at_10%_0%,rgba(59,130,246,.30),transparent_70%),radial-gradient(40%_80%_at_100%_100%,rgba(139,92,246,.22),transparent_70%)]" />
        <div aria-hidden className="pointer-events-none absolute inset-0 bg-[linear-gradient(rgba(148,163,184,.09)_1px,transparent_1px),linear-gradient(90deg,rgba(148,163,184,.09)_1px,transparent_1px)] bg-[size:44px_44px] [mask-image:linear-gradient(180deg,#000,transparent_95%)]" />
        <div className="mb-enter relative mx-auto grid max-w-5xl items-center gap-8 px-4 pb-20 pt-8 sm:px-6 sm:pb-24 sm:pt-12 lg:grid-cols-[1fr_340px]">
          <div className="min-w-0">
            <div className="flex flex-wrap items-center gap-3">
              <span className="flex h-12 w-12 shrink-0 items-center justify-center rounded-2xl bg-gradient-to-br from-blue-500 to-violet-600 text-white shadow-[0_0_0_1px_rgba(255,255,255,.12)_inset,0_14px_30px_-10px_rgba(59,130,246,.75)]"><FileSpreadsheet className="h-6 w-6" /></span>
              <div className="min-w-0 flex-1">
                <h1 className="text-[26px] font-bold leading-tight tracking-tight text-white">MeeBI</h1>
                <p className="whitespace-nowrap text-[10px] font-medium uppercase tracking-[.1em] max-[359px]:tracking-[.04em] text-slate-400">by Meeket Tank</p>
              </div>
              {/* phone and tablet: Sign in (or the account menu) sits top right, beside the logo, like MeeForms */}
              <AccountButton tone="dark" className="ml-auto lg:hidden" />
              <FeedbackButton className="w-full justify-center sm:w-auto lg:hidden" />
            </div>
            <p className="mt-6 max-w-xl text-[28px] font-semibold leading-[1.15] tracking-tight text-white sm:text-[34px]">
              Your data, <span className="bg-gradient-to-r from-cyan-300 via-blue-400 to-violet-400 bg-clip-text text-transparent">answered</span>.
            </p>
            <p className="mt-3 max-w-xl text-sm leading-relaxed text-slate-400">Spreadsheets, data models, pivots and interactive reports in one private, offline app.</p>
            <ul aria-label="What MeeBI keeps true" className="mt-5 flex flex-wrap gap-2 text-xs font-medium text-slate-300">
              {['Runs on this device', 'Works offline', 'Opens Excel, CSV and Power BI files', 'Ask in plain English'].map(t => (
                <li key={t} className="flex items-center gap-1.5 rounded-full border border-white/10 bg-white/5 px-2.5 py-1"><span aria-hidden className="h-1.5 w-1.5 rounded-full bg-cyan-400 shadow-[0_0_8px_rgba(34,211,238,.9)]" />{t}</li>
              ))}
            </ul>
            {!last && (
              <div className="mt-6 flex max-w-xl flex-wrap items-center gap-3">
                <button type="button" onClick={() => { void openSampleKind('sales'); }}
                  className="rounded-xl bg-gradient-to-r from-cyan-400 to-blue-500 px-5 py-2.5 text-sm font-semibold text-slate-950 shadow-[0_10px_30px_-10px_rgba(34,211,238,.8)] transition hover:brightness-110 focus:outline-none focus-visible:ring-2 focus-visible:ring-white">
                  Try it with sample data
                </button>
                <span className="text-xs text-slate-400">No sign-up, no upload. See a live dashboard in one click.</span>
              </div>
            )}
            {last && (
              <div className="mt-6 flex max-w-xl flex-wrap items-center gap-3 rounded-2xl border border-white/10 bg-white/[.06] px-4 py-3 backdrop-blur">
                <span className="flex h-9 w-9 shrink-0 items-center justify-center rounded-xl bg-emerald-400/15 text-emerald-300"><FileSpreadsheet className="h-5 w-5" /></span>
                <div className="min-w-0 flex-1">
                  <div className="text-[11px] font-semibold uppercase tracking-[.12em] text-cyan-300">Pick up where you left off</div>
                  <div className="truncate text-sm font-semibold text-white">{last.name}</div>
                </div>
                <button type="button" className="rounded-lg bg-white px-4 py-1.5 text-sm font-semibold text-slate-900 shadow-sm transition hover:bg-blue-50 focus:outline-none focus-visible:ring-2 focus-visible:ring-cyan-300" onClick={() => open(last.id)}>Continue</button>
              </div>
            )}
          </div>
          <div className="hidden lg:block">
            <div className="mb-2 flex items-center justify-end gap-2"><AppearanceButton className="!text-slate-200 hover:!bg-white/10 hover:!text-white" /><AccountButton tone="dark" /><FeedbackButton /></div>
            <HeroPreview />
          </div>
        </div>
      </section>
      <div className="relative mx-auto -mt-12 max-w-5xl px-4 pb-8 sm:px-6 sm:pb-12">
        <CrashNotice onRecover={id => { void open(id); }} />
        <div className="mb-stagger grid gap-3 sm:grid-cols-2 sm:gap-4 lg:grid-cols-3">
          <StartCard icon={<Plus className="h-5 w-5" />} title="Blank workbook" desc="Start typing, add formulas, build from scratch." onClick={() => useStore.getState().newWorkbook()} />
          <StartCard icon={<FolderOpen className="h-5 w-5" />} title="Open a file" desc="Excel, Power BI, Tableau, CSV, or a saved .meebi workbook." onClick={() => openAnyFile()} primary />
          <StartCard icon={<ClipboardPaste className="h-5 w-5" />} title="Paste data" desc="Paste CSV, a table from a web page or email, or a plain list into a clean sheet." onClick={() => setPasteOpen(true)} />
          <StartCard icon={<GitCompareArrows className="h-5 w-5" />} title="Reconciliation" desc="Upload files and find missing, duplicate and mismatched items across columns, rows or whole sheets, with or without order." onClick={() => setTool('reconcile')} accent />
          <StartCard icon={<ScanText className="h-5 w-5" />} title="Image to Excel" desc="Photo or screenshot of a table to an editable sheet. Offline text reading, camera supported." onClick={() => setTool('image')} />
          <StartCard icon={<Wrench className="h-5 w-5" />} title="Excel tools" desc="Data fixer, formula debugger, English to formula, analyzer, version compare, format translator." onClick={() => setTool('fixer')} />
          <StartCard icon={<FlaskConical className="h-5 w-5" />} title="MeeLabs add-ins" desc="Free QM models (queues, transport, CPM/PERT, inventory), statistics tests, QR codes and mail merge." onClick={() => setLabs(true)} />
          <StartCard icon={<Globe className="h-5 w-5" />} title="Get data" desc="Databases, APIs, web links, whole folders and big files with millions of rows." onClick={() => { useStore.getState().newWorkbook(); useUi.getState().open('getData'); }} />
          <label className="flex cursor-pointer flex-col justify-center rounded-2xl border-2 border-dashed border-slate-300 bg-white/70 p-4 text-center text-sm text-slate-500 transition hover:border-blue-400 hover:bg-blue-50/50 focus-within:border-blue-500">
            <Upload className="mx-auto mb-1 h-5 w-5 text-slate-400" />
            Drag & drop a file anywhere
            <input type="file" accept={ALL_ACCEPT} className="sr-only" onChange={e => { const f = e.target.files?.[0]; if (f) openFile(f); e.target.value = ''; }} />
          </label>
        </div>
        <DriveHomeCard />
        <SampleGallery />
        <ToolkitGallery />
        {labs && <LabsHub onClose={() => setLabs(false)} />}
        {tool && <ToolsHub initial={tool} onClose={() => setTool(null)} onOpenPaste={() => { setTool(null); setPasteOpen(true); }} />}
        {pasteOpen && <PasteDataDialog onClose={() => { setPasteOpen(false); setPastedText(''); }} initialText={pastedText} initialHtml={pastedHtml} onImage={() => { setPasteOpen(false); setTool('image'); }} />}
        <InstallHint />
        <div className="mb-3 mt-12 flex flex-wrap items-center justify-between gap-2">
          <h2 className="text-xs font-semibold uppercase tracking-[.12em] text-slate-500">Recent workbooks</h2>
          <div className="flex flex-wrap items-center gap-2">
            {recent.length > 5 && (
              <label className="flex items-center gap-1.5 rounded-md border border-slate-200 bg-white px-2 py-1 text-sm focus-within:border-blue-400">
                <Search className="h-3.5 w-3.5 text-slate-400" />
                <input aria-label="Search recent workbooks" className="w-40 bg-transparent outline-none" placeholder="Search workbooks" value={query} onChange={e => setQuery(e.target.value)} />
              </label>
            )}
            <button type="button" className="flex items-center gap-1 rounded-md px-2 py-1 text-sm text-slate-600 hover:bg-slate-100" onClick={() => { void restoreFromFile(); }}><Upload className="h-3.5 w-3.5" />Restore a backup</button>
            <button type="button" className="flex items-center gap-1 rounded-md px-2 py-1 text-sm text-slate-600 hover:bg-slate-100" onClick={() => setBackups(true)}><Archive className="h-3.5 w-3.5" />Backups</button>
          </div>
        </div>
        {backups && <BackupDialog onClose={() => setBackups(false)} />}
        {recent.length === 0 ? (
          <p className="rounded-2xl border border-slate-200 bg-white px-4 py-6 text-center text-sm text-slate-500">Workbooks you open are saved automatically in this browser and will appear here.</p>
        ) : shown.length === 0 ? (
          <p className="rounded-2xl border border-slate-200 bg-white px-4 py-6 text-center text-sm text-slate-500">No recent workbook matches &ldquo;{query}&rdquo;.</p>
        ) : (
          <div className="overflow-hidden rounded-2xl border border-slate-200 bg-white shadow-soft">
            {shown.map(r => (
              <div key={r.id} className="group flex items-center gap-3 border-b border-slate-100 px-4 py-3 last:border-0 hover:bg-slate-50">
                <FileSpreadsheet className="h-5 w-5 text-emerald-600" />
                <button type="button" className="flex-1 text-left" onClick={() => open(r.id)}>
                  <div className="flex items-center gap-1.5 text-sm font-medium text-slate-800">{r.pinned && <Pin className="h-3 w-3 text-blue-600" aria-label="Pinned" />}{r.name}</div>
                  <div className="text-xs text-slate-500">{r.sheets} sheet{r.sheets === 1 ? '' : 's'} · {r.tables} table{r.tables === 1 ? '' : 's'} · {r.reports} report{r.reports === 1 ? '' : 's'} · {dateStamp(r.savedAt)}</div>
                </button>
                <button type="button" title={r.pinned ? 'Unpin' : 'Pin to the top'} aria-label={r.pinned ? `Unpin ${r.name}` : `Pin ${r.name}`} aria-pressed={!!r.pinned}
                  className={cx('rounded p-1.5 hover:bg-blue-50 hover:text-blue-600 group-hover:opacity-100 focus:opacity-100', r.pinned ? 'text-blue-600' : 'text-slate-400 md:opacity-0')}
                  onClick={async () => setRecent(await setPinned(r.id, !r.pinned))}>
                  {r.pinned ? <PinOff className="h-4 w-4" /> : <Pin className="h-4 w-4" />}
                </button>
                <button type="button" title="Remove from this browser" aria-label={`Remove ${r.name} from this browser`} className="rounded p-1.5 text-slate-400 hover:bg-red-50 hover:text-red-600 group-hover:opacity-100 focus:opacity-100 focus-within:opacity-100 md:opacity-0"
                  onClick={async () => { if (await askConfirm(`Remove "${r.name}" from this browser? Files you saved are not affected.`)) { await forgetLocal(r.id); setRecent(await listRecent()); } }}>
                  <Trash2 className="h-4 w-4" />
                </button>
              </div>
            ))}
          </div>
        )}
        <div className="mt-12 grid gap-4 text-sm text-slate-600 sm:grid-cols-3">
          <Feature title="Excel-compatible sheets" text="505 of Excel's 520 functions (the rest say why they can't run here), GROUPBY and PIVOTBY, dynamic arrays, structured references, conditional formatting, filters, sorting, freeze panes, .xlsx import & export." />
          <Feature title="A real data model" text="Turn ranges into tables, relate them, and write measures like SUM(Sales[Revenue]) / [Orders] that respond to filters." />
          <Feature title="Interactive reports" text="Drag-and-resize dashboards with cards, charts, tables, matrices and slicers. Click a bar to cross-filter the page." />
        </div>
        <footer className="mt-12 flex flex-col gap-2 border-t border-slate-200 pt-4 text-xs text-slate-400 sm:flex-row sm:items-center sm:justify-between">
          <p>
            Developed by <a className="font-medium text-slate-500 hover:underline" href="https://linkedin.com/in/meeketank" target="_blank" rel="noopener noreferrer">Meeket Tank</a> · Your data stays on this device. <PrivacyLink className="font-medium text-slate-500 hover:underline" />
          </p>
          <LegalLinks />
        </footer>
      </div>
    </div>
  );
}

/** About, privacy and terms pages. In the desktop app they open on the website in the browser. */
function LegalLinks() {
  const desktop = isDesktop();
  const href = (path: string) => (desktop ? `https://meebi.meeket.in${path}` : path);
  const ext = desktop ? { target: '_blank', rel: 'noopener noreferrer' } : {};
  return (
    <nav aria-label="About and legal" className="flex flex-wrap gap-x-4 gap-y-1">
      <a className="font-medium text-slate-500 hover:text-slate-700 hover:underline" href={href('/about')} {...ext}>About MeeBI</a>
      <a className="font-medium text-slate-500 hover:text-slate-700 hover:underline" href={href('/privacy')} {...ext}>Privacy Policy</a>
      <a className="font-medium text-slate-500 hover:text-slate-700 hover:underline" href={href('/terms')} {...ext}>Terms and Conditions</a>
    </nav>
  );
}

function StartCard({ icon, title, desc, onClick, primary, accent }: { icon: ReactNode; title: string; desc: string; onClick: () => void; primary?: boolean; accent?: boolean }) {
  const dark = primary || accent;
  return (
    <button type="button" onClick={onClick} className={cx('mb-shine group relative flex flex-col items-start overflow-hidden rounded-2xl border p-4 text-left shadow-soft transition duration-150 hover:-translate-y-0.5 hover:shadow-card-hover focus:outline-none focus-visible:ring-2 focus-visible:ring-blue-500 focus-visible:ring-offset-2 motion-reduce:transition-none motion-reduce:hover:translate-y-0',
      primary ? 'border-blue-500 bg-gradient-to-br from-blue-600 to-blue-700 text-white' : accent ? 'border-violet-500/60 bg-gradient-to-br from-blue-600 via-indigo-600 to-violet-600 text-white' : 'border-slate-200 bg-white hover:border-blue-300')}>
      <span className={cx('mb-3 flex h-10 w-10 items-center justify-center rounded-xl ring-1', dark ? 'bg-white/15 ring-white/20' : 'bg-gradient-to-br from-blue-50 to-violet-50 text-blue-600 ring-blue-100 group-hover:from-blue-100 group-hover:to-violet-100')}>{icon}</span>
      <span className={cx('font-semibold', dark ? 'text-white' : 'text-slate-900')}>{title}</span>
      <span className={cx('mt-0.5 text-xs leading-relaxed', dark ? 'text-blue-100' : 'text-slate-500')}>{desc}</span>
    </button>
  );
}

/** A small, decorative dashboard drawn in SVG: what MeeBI makes, shown without loading a chart library. */
function HeroPreview() {
  const bars = [38, 54, 46, 70, 62, 84, 76];
  return (
    <div aria-hidden className="mb-float rounded-2xl border border-white/10 bg-white/[.04] p-4 shadow-[0_30px_60px_-30px_rgba(0,0,0,.8)] backdrop-blur">
      <div className="mb-3 flex items-center gap-1.5">
        <span className="h-2 w-2 rounded-full bg-rose-400/70" /><span className="h-2 w-2 rounded-full bg-amber-400/70" /><span className="h-2 w-2 rounded-full bg-emerald-400/70" />
        <span className="ml-2 h-2 w-24 rounded-full bg-white/10" />
      </div>
      <div className="mb-3 grid grid-cols-3 gap-2">
        {[['Revenue', '₹4.2M', '+12%'], ['Orders', '18.9K', '+8%'], ['Margin', '23.4%', '+1.6']].map(([k, v, d]) => (
          <div key={k} className="rounded-lg border border-white/10 bg-white/[.05] px-2 py-1.5">
            <div className="text-[9px] uppercase tracking-wider text-slate-400">{k}</div>
            <div className="text-sm font-semibold tabular-nums text-white">{v}</div>
            <div className="text-[9px] font-medium text-emerald-300">{d}</div>
          </div>
        ))}
      </div>
      <svg viewBox="0 0 300 120" className="h-auto w-full">
        <defs>
          <linearGradient id="mb-bar-g" x1="0" y1="0" x2="0" y2="1"><stop offset="0" stopColor="#60a5fa" /><stop offset="1" stopColor="#6366f1" stopOpacity=".5" /></linearGradient>
          <linearGradient id="mb-line-g" x1="0" y1="0" x2="1" y2="0"><stop offset="0" stopColor="#22d3ee" /><stop offset="1" stopColor="#a78bfa" /></linearGradient>
        </defs>
        {[30, 60, 90].map(y => <line key={y} x1="0" x2="300" y1={y} y2={y} stroke="rgba(148,163,184,.12)" />)}
        {bars.map((h, i) => <rect key={i} className="mb-bar" style={{ animationDelay: `${i * 70}ms` }} x={12 + i * 41} y={115 - h} width="24" height={h} rx="4" fill="url(#mb-bar-g)" />)}
        <path className="mb-line" d="M10 92 C 50 80, 70 88, 100 70 S 160 52, 190 50 S 250 26, 292 18" fill="none" stroke="url(#mb-line-g)" strokeWidth="2.5" strokeLinecap="round" />
        <circle cx="292" cy="18" r="4" fill="#22d3ee" />
      </svg>
      <div className="mt-2 flex items-center gap-2 rounded-lg border border-white/10 bg-[#0b1220]/60 px-2.5 py-1.5 text-[11px] text-slate-300">
        <span className="h-1.5 w-1.5 rounded-full bg-cyan-400" />Which region grew fastest this year?
      </div>
    </div>
  );
}

function Feature({ title, text }: { title: string; text: string }) {
  return (
    <div className="rounded-2xl border border-slate-200 bg-white p-4">
      <span aria-hidden className="mb-3 block h-[3px] w-8 rounded-full bg-gradient-to-r from-cyan-400 via-blue-600 to-violet-600" />
      <h3 className="mb-1 font-semibold text-slate-800">{title}</h3><p className="leading-relaxed">{text}</p>
    </div>
  );
}

export { Btn };

/**
 * How to get MeeBI as an app: on iPhone and iPad, Add to Home Screen (it then opens full screen
 * and works offline). Hidden inside the desktop app and once installed. The Windows installer is
 * not offered until a current desktop build is published (launch QA, 26 Nov 2026, B1).
 */
function InstallHint() {
  const [hidden, setHidden] = useState(() => { try { return localStorage.getItem('meebi.installHint') === 'off'; } catch { return false; } });
  const standalone = typeof window !== 'undefined' && (window.matchMedia?.('(display-mode: standalone)').matches || (navigator as { standalone?: boolean }).standalone === true);
  if (hidden || standalone || window.__TAURI_INTERNALS__) return null;
  const ua = navigator.userAgent;
  const ios = /iPhone|iPad|iPod/.test(ua) || (/Macintosh/.test(ua) && navigator.maxTouchPoints > 1);
  if (!ios) return null;
  const close = () => { setHidden(true); try { localStorage.setItem('meebi.installHint', 'off'); } catch { /* private window */ } };
  return (
    <div className="mt-6 flex items-start gap-3 rounded-xl border border-slate-200 bg-white px-4 py-3 text-sm text-slate-600">
      <Download className="mt-0.5 h-5 w-5 shrink-0 text-blue-600" />
      <div className="flex-1">
        <div className="font-semibold text-slate-800">Use MeeBI as an app on this {/iPad/.test(ua) ? 'iPad' : 'iPhone'}</div>
        In Safari, tap Share, then <b>Add to Home Screen</b>. MeeBI then opens full screen from its icon and works without a connection; your workbooks stay on this device.
      </div>
      <button type="button" onClick={close} className="rounded p-1 text-slate-400 hover:bg-slate-100 hover:text-slate-700" aria-label="Hide this tip"><X className="h-4 w-4" /></button>
    </div>
  );
}
