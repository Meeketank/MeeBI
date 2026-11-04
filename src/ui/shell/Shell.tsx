import { useEffect, useState, type ReactNode, type KeyboardEvent as ReactKeyboardEvent } from 'react';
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
import { openAnyFile, openFile, ALL_ACCEPT, importIntoWorkbook } from './fileActions';
import { nextFrame } from './Loading';
import { switchView } from './appCommands';
import { shortcutLabel, ariaKeys, useShortcutVersion } from './shortcuts';
import { PasteDataDialog } from '../data/PasteDataDialog';
import { ToolsHub, type ToolId } from '../tools/ToolsHub';
import { LabsHub } from '../labs/LabsHub';
import { DriveHomeCard } from '../drive/DrivePanel';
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
          className={cx('relative flex w-16 flex-col items-center gap-0.5 rounded-lg py-1.5 text-[11px] md:w-14 md:py-2 font-medium transition-colors focus:outline-none focus-visible:ring-2 focus-visible:ring-blue-500 focus-visible:ring-offset-1', view === it.id ? 'bg-blue-600 text-white shadow-sm' : 'text-slate-600 hover:bg-slate-200/70', it.id === 'consolidated' && !canReport && view !== it.id && 'opacity-40')}>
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
  return (
    <div className="no-print pointer-events-none fixed bottom-[calc(4rem+env(safe-area-inset-bottom))] left-4 right-4 z-[2000] flex flex-col gap-2 sm:left-auto sm:w-[380px] md:bottom-12" role="status" aria-live="polite">
      {toasts.map(t => (
        <div key={t.id} role={t.kind === 'error' ? 'alert' : undefined} className={cx('anim-toast pointer-events-auto flex items-start gap-2 rounded-lg border px-3 py-2.5 text-sm shadow-lg',
          t.kind === 'error' ? 'border-red-200 bg-red-50 text-red-800' : t.kind === 'success' ? 'border-emerald-200 bg-white text-slate-800' : 'border-slate-200 bg-white text-slate-800')}>
          {t.kind === 'error' ? <AlertCircle className="mt-0.5 h-4 w-4 shrink-0" /> : t.kind === 'success' ? <CheckCircle2 className="mt-0.5 h-4 w-4 shrink-0 text-emerald-600" /> : <Info className="mt-0.5 h-4 w-4 shrink-0 text-blue-600" />}
          <span className="flex-1">{t.msg}{t.action && <button type="button" onClick={() => { t.action!.run(); useStore.getState().dismissToast(t.id); }} className="ml-2 font-semibold text-blue-700 hover:underline">{t.action.label}</button>}</span>
          <button type="button" onClick={() => useStore.getState().dismissToast(t.id)} className="-m-1.5 rounded p-1.5 text-slate-400 hover:text-slate-700" aria-label="Dismiss message"><X className="h-3.5 w-3.5" /></button>
        </div>
      ))}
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
        if (started && !/\.(meebi|tank|json)$/i.test(f.name)) importIntoWorkbook(f);
        else openFile(f);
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
    <div className="h-full overflow-auto bg-gradient-to-b from-slate-50 to-white">
      <div className="mx-auto max-w-5xl px-4 py-8 sm:px-6 sm:py-12">
        <div className="mb-10 flex flex-wrap items-center gap-3">
          <span className="flex h-11 w-11 shrink-0 items-center justify-center rounded-xl bg-blue-600 text-white shadow-lg shadow-blue-600/20"><FileSpreadsheet className="h-6 w-6" /></span>
          <div className="min-w-0 flex-1 basis-[calc(100%-3.5rem)] sm:basis-0">
            <h1 className="text-2xl font-bold tracking-tight text-slate-900">MeeBI</h1>
            <p className="text-sm text-slate-500">Spreadsheets, data models, pivots and interactive reports in one private, offline app.</p>
          </div>
          <FeedbackButton className="w-full justify-center sm:ml-auto sm:w-auto" />
        </div>
        <CrashNotice onRecover={id => { void open(id); }} />
        {last && (
          <div className="mb-6 flex flex-wrap items-center gap-3 rounded-xl border border-blue-200 bg-blue-50/60 px-4 py-3">
            <FileSpreadsheet className="h-5 w-5 shrink-0 text-blue-600" />
            <div className="min-w-0 flex-1">
              <div className="text-xs font-medium uppercase tracking-wide text-blue-700">Pick up where you left off</div>
              <div className="truncate text-sm font-semibold text-slate-800">{last.name}</div>
            </div>
            <div className="flex items-center gap-2">
              <button type="button" className="rounded-md bg-blue-600 px-3 py-1.5 text-sm font-medium text-white shadow-sm hover:bg-blue-700" onClick={() => open(last.id)}>Continue</button>
            </div>
          </div>
        )}
        <div className="grid gap-4 sm:grid-cols-2 lg:grid-cols-3">
          <StartCard icon={<Plus className="h-5 w-5" />} title="Blank workbook" desc="Start typing, add formulas, build from scratch." onClick={() => useStore.getState().newWorkbook()} />
          <StartCard icon={<FolderOpen className="h-5 w-5" />} title="Open a file" desc="Excel, Power BI, Tableau, CSV, or a saved .meebi workbook." onClick={() => openAnyFile()} primary />
          <StartCard icon={<ClipboardPaste className="h-5 w-5" />} title="Paste data" desc="Paste CSV, a table from a web page or email, or a plain list into a clean sheet." onClick={() => setPasteOpen(true)} />
          <StartCard icon={<GitCompareArrows className="h-5 w-5" />} title="Reconciliation" desc="Upload files and find missing, duplicate and mismatched items across columns, rows or whole sheets, with or without order." onClick={() => setTool('reconcile')} accent />
          <StartCard icon={<ScanText className="h-5 w-5" />} title="Image to Excel" desc="Photo or screenshot of a table to an editable sheet. Offline text reading, camera supported." onClick={() => setTool('image')} />
          <StartCard icon={<Wrench className="h-5 w-5" />} title="Excel tools" desc="Data fixer, formula debugger, English to formula, analyzer, version compare, format translator." onClick={() => setTool('fixer')} />
          <StartCard icon={<FlaskConical className="h-5 w-5" />} title="MeeLabs add-ins" desc="Free QM models (queues, transport, CPM/PERT, inventory), statistics tests, QR codes and mail merge." onClick={() => setLabs(true)} />
          <StartCard icon={<Globe className="h-5 w-5" />} title="Get data" desc="Databases, APIs, web links, whole folders and big files with millions of rows." onClick={() => { useStore.getState().newWorkbook(); useUi.getState().open('getData'); }} />
          <label className="flex cursor-pointer flex-col justify-center rounded-xl border-2 border-dashed border-slate-300 bg-white p-4 text-center text-sm text-slate-500 hover:border-blue-400 hover:bg-blue-50/40">
            <Upload className="mx-auto mb-1 h-5 w-5 text-slate-400" />
            Drag & drop a file anywhere
            <input type="file" accept={ALL_ACCEPT} className="hidden" onChange={e => { const f = e.target.files?.[0]; if (f) openFile(f); e.target.value = ''; }} />
          </label>
        </div>
        <DriveHomeCard />
        {labs && <LabsHub onClose={() => setLabs(false)} />}
        {tool && <ToolsHub initial={tool} onClose={() => setTool(null)} onOpenPaste={() => { setTool(null); setPasteOpen(true); }} />}
        {pasteOpen && <PasteDataDialog onClose={() => { setPasteOpen(false); setPastedText(''); }} initialText={pastedText} initialHtml={pastedHtml} onImage={() => { setPasteOpen(false); setTool('image'); }} />}
        <InstallHint />
        <div className="mb-3 mt-12 flex flex-wrap items-center justify-between gap-2">
          <h2 className="text-sm font-semibold uppercase tracking-wide text-slate-500">Recent workbooks</h2>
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
          <p className="rounded-lg border border-slate-200 bg-white px-4 py-6 text-center text-sm text-slate-500">Workbooks you open are saved automatically in this browser and will appear here.</p>
        ) : shown.length === 0 ? (
          <p className="rounded-lg border border-slate-200 bg-white px-4 py-6 text-center text-sm text-slate-500">No recent workbook matches &ldquo;{query}&rdquo;.</p>
        ) : (
          <div className="overflow-hidden rounded-lg border border-slate-200 bg-white">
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
        <div className="mt-12 grid gap-6 text-sm text-slate-600 sm:grid-cols-3">
          <Feature title="Excel-compatible sheets" text="Every Excel function (500+), GROUPBY and PIVOTBY, dynamic arrays, structured references, conditional formatting, filters, sorting, freeze panes, .xlsx import & export." />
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
    <button type="button" onClick={onClick} className={cx('flex flex-col items-start rounded-xl border p-4 text-left transition-all hover:-translate-y-0.5 hover:shadow-md', primary ? 'border-blue-600 bg-blue-600 text-white' : accent ? 'border-transparent bg-gradient-to-br from-blue-600 to-violet-600 text-white' : 'border-slate-200 bg-white')}>
      <span className={cx('mb-3 flex h-9 w-9 items-center justify-center rounded-lg', dark ? 'bg-white/20' : 'bg-blue-50 text-blue-600')}>{icon}</span>
      <span className="font-semibold">{title}</span>
      <span className={cx('mt-0.5 text-xs', dark ? 'text-blue-100' : 'text-slate-500')}>{desc}</span>
    </button>
  );
}

function Feature({ title, text }: { title: string; text: string }) {
  return <div><h3 className="mb-1 font-semibold text-slate-800">{title}</h3><p>{text}</p></div>;
}

export { Btn };

/**
 * How to get MeeBI as an app: on iPhone and iPad, Add to Home Screen (it then opens full screen
 * and works offline); on Windows, the installer. Hidden inside the desktop app and once installed.
 */
function InstallHint() {
  const [hidden, setHidden] = useState(() => { try { return localStorage.getItem('meebi.installHint') === 'off'; } catch { return false; } });
  const standalone = typeof window !== 'undefined' && (window.matchMedia?.('(display-mode: standalone)').matches || (navigator as { standalone?: boolean }).standalone === true);
  if (hidden || standalone || window.__TAURI_INTERNALS__) return null;
  const ua = navigator.userAgent;
  const ios = /iPhone|iPad|iPod/.test(ua) || (/Macintosh/.test(ua) && navigator.maxTouchPoints > 1);
  const windows = /Windows/.test(ua);
  if (!ios && !windows) return null;
  const close = () => { setHidden(true); try { localStorage.setItem('meebi.installHint', 'off'); } catch { /* private window */ } };
  return (
    <div className="mt-6 flex items-start gap-3 rounded-xl border border-slate-200 bg-white px-4 py-3 text-sm text-slate-600">
      <Download className="mt-0.5 h-5 w-5 shrink-0 text-blue-600" />
      <div className="flex-1">
        {ios ? (
          <><div className="font-semibold text-slate-800">Use MeeBI as an app on this {/iPad/.test(ua) ? 'iPad' : 'iPhone'}</div>
          In Safari, tap Share, then <b>Add to Home Screen</b>. MeeBI then opens full screen from its icon and works without a connection; your workbooks stay on this device.</>
        ) : (
          <><div className="font-semibold text-slate-800">MeeBI for Windows</div>
          Get the desktop app: it opens Excel files from Explorer, saves with the normal Save As window, works offline and updates itself. <a className="font-medium text-blue-700 hover:underline" href="https://github.com/Meeketank/MeeBI-desktop/releases/latest/download/MeeBI-Setup.exe" rel="noopener noreferrer">Download MeeBI-Setup.exe</a></>
        )}
      </div>
      <button type="button" onClick={close} className="rounded p-1 text-slate-400 hover:bg-slate-100 hover:text-slate-700" aria-label="Hide this tip"><X className="h-4 w-4" /></button>
    </div>
  );
}
