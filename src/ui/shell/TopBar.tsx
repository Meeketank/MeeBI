import { useEffect, useState } from 'react';
import { Palette, LayoutGrid, FileSpreadsheet, FolderOpen, Save, Download, Upload, Undo2, Redo2, Plus, Settings, Keyboard, Home, CheckCircle2, Sparkles, FileDown, Printer, History, Search, Wand2, ClipboardPaste, LifeBuoy, Compass, Zap, Network, Contrast, ChevronDown, FileText, HardDrive, Wrench, ShieldCheck, Link, AlertTriangle, Lock, MessageSquare, Loader2 } from 'lucide-react';
import { getRecentsUrl } from '../../io/persist';
import { defaultCurrencyCode } from '../../engine/currency';
import { CurrencySelect } from '../grid/CurrencyPicker';
import { useStore, saveStatus } from '../../store/store';
import { useUi } from '../../store/ui';
import { Menu, MenuTrigger, EditableText, IconBtn, Modal, Btn, Field, Select, cx, useIsMobile } from '../common';
import { AlertBell } from '../insights/Automation';
import { openAnyFile, openPowerBiFolder, saveWorkbookFile, exportXlsxFile, exportXlsFile, exportOdsFile, exportCsvFile, exportPowerBiFile, importIntoWorkbook, openSample } from './fileActions';
import { finishRecording } from './recording';
import { isDesktop } from '../../desktop';
import { DriveStatusChip } from '../drive/DrivePanel';
import { AppearancePanel } from './AppearanceButton';
import { AccountButton } from '../account/AccountButton';
import { meeApps } from '../../cloud/account/config';
import { cloudMenuItems } from '../../cloud/services';
import { FeedbackDialog } from './Feedback';
import { isHighContrast, setHighContrast } from './a11y';
import { hasUnseenNews } from './whatsNew';
import { AppearanceButton } from './AppearanceButton';
import { formatCombo, shortcutLabel, ariaKeys, useShortcutVersion } from './shortcuts';

export function TopBar() {
  const [news, setNews] = useState(hasUnseenNews);
  const name = useStore(s => s.wb.name);
  const canUndo = useStore(s => s.undoStack.length > 0);
  const canRedo = useStore(s => s.redoStack.length > 0);
  const undoLabel = useStore(s => s.undoStack[s.undoStack.length - 1]?.label);
  const redoLabel = useStore(s => s.redoStack[s.redoStack.length - 1]?.label);
  const saveError = useStore(s => s.saveError);
  const status = useStore(saveStatus);
  const [settings, setSettings] = useState(false);
  const [feedback, setFeedback] = useState(false);
  const [look, setLook] = useState(false);
  const s = useStore.getState;
  useShortcutVersion();
  const palKeys = shortcutLabel('palette');

  useEffect(() => {
    const save = () => saveWorkbookFile();
    const open = () => openAnyFile();
    window.addEventListener('meebi:save', save);
    window.addEventListener('meebi:open', open);
    return () => { window.removeEventListener('meebi:save', save); window.removeEventListener('meebi:open', open); };
  }, []);

  // on a phone, Help shrinks to its icon so the workbook name keeps room to be read
  const phone = useIsMobile();
  return (
    <header data-area="top" aria-label="Workbook bar" className="mb-titlebar flex h-12 shrink-0 items-center gap-0.5 px-1.5 sm:gap-1.5 sm:px-3 lg:gap-2">
      <button type="button" onClick={() => s().closeWorkbook()} className="flex items-center gap-2 rounded-lg px-1.5 py-1 hover:bg-slate-100" title="Home" aria-label="Home: recent workbooks">
        <span className="flex h-7 w-7 items-center justify-center rounded-lg bg-gradient-to-br from-blue-500 to-violet-600 text-white shadow-sm shadow-blue-600/30"><FileSpreadsheet className="h-4 w-4" /></span>
        <span className="hidden text-[15px] font-bold tracking-tight text-slate-900 sm:inline">MeeBI</span>
      </button>
      <Menu trigger={o => <MenuTrigger open={o} label="File" className="h-8 px-2 text-sm" />} items={() => [
        { label: 'New workbook', icon: <Plus className="h-4 w-4" />, onClick: () => s().newWorkbook() },
        { label: 'Open…', icon: <FolderOpen className="h-4 w-4" />, shortcut: formatCombo('Ctrl+O'), onClick: () => openAnyFile() },
        { label: 'Open a Power BI project folder (.pbip)…', icon: <FolderOpen className="h-4 w-4" />, onClick: () => { void openPowerBiFolder(); } },
        { label: 'Open sample workbook', icon: <Sparkles className="h-4 w-4" />, onClick: () => openSample() },
        { label: 'Home (recent workbooks)', icon: <Home className="h-4 w-4" />, onClick: () => s().closeWorkbook() },
        ...(!isDesktop() ? [{
          label: 'Copy /recents Direct Link…',
          icon: <Link className="h-4 w-4 text-blue-600" />,
          onClick: () => {
            const url = getRecentsUrl();
            navigator.clipboard.writeText(url);
            useStore.getState().toast(`Copied direct /recents link: ${url}`, 'success');
          }
        }] : []),
        { divider: true },
        { label: 'Save as .meebi file…', icon: <Save className="h-4 w-4" />, shortcut: formatCombo('Ctrl+S'), onClick: () => saveWorkbookFile() },
        { divider: true },
        ...cloudMenuItems(),
        { divider: true },
        { label: 'Import data into this workbook…', icon: <Upload className="h-4 w-4" />, onClick: () => importIntoWorkbook() },
        { label: 'Paste data into sheet…', icon: <ClipboardPaste className="h-4 w-4" />, onClick: () => useUi.getState().open('pasteData') },
        { label: 'Image or screenshot to Excel…', icon: <ClipboardPaste className="h-4 w-4" />, onClick: () => useUi.getState().open('excelTools', { tool: 'image' }) },
        { label: 'Reconcile files…', icon: <ClipboardPaste className="h-4 w-4" />, onClick: () => useUi.getState().open('excelTools', { tool: 'reconcile' }) },
        { label: 'Excel tools…', icon: <ClipboardPaste className="h-4 w-4" />, onClick: () => useUi.getState().open('excelTools', { tool: 'fixer' }) },
        { label: 'MeeLabs free add-ins…', icon: <Sparkles className="h-4 w-4" />, onClick: () => useUi.getState().open('meeLabs') },
        { divider: true },
        { label: useStore.getState().wb.vbaProject ? 'Export to Excel with macros (.xlsm)' : 'Export to Excel (.xlsx)', icon: <Download className="h-4 w-4" />, onClick: () => exportXlsxFile() },
        { label: 'Export to Excel 97-2003 (.xls)', icon: <Download className="h-4 w-4" />, onClick: () => exportXlsFile() },
        { label: 'Export to OpenDocument (.ods)', icon: <Download className="h-4 w-4" />, onClick: () => exportOdsFile() },
        { label: 'Export sheet as CSV', icon: <FileDown className="h-4 w-4" />, onClick: () => exportCsvFile() },
        { label: 'Export dashboard to Power BI Desktop (.pbit)', icon: <Download className="h-4 w-4" />, onClick: () => exportPowerBiFile() },
        { label: 'Export Power BI project folder (.pbip)', icon: <Download className="h-4 w-4" />, onClick: () => exportPowerBiFile(undefined, 'project') },
        { label: 'Workbook documentation (all formulas in plain English)…', icon: <FileDown className="h-4 w-4" />, onClick: () => useUi.getState().open('workbookDoc') },
        { label: 'Print active sheet data (Excel cells)…', icon: <Printer className="h-4 w-4" />, shortcut: formatCombo('Ctrl+P'), onClick: () => useUi.getState().open('print') },
        { label: 'Consolidated Report (Full Visuals & Analysis)…', icon: <FileText className="h-4 w-4 text-blue-600" />, onClick: () => s().setView('consolidated') },
        { divider: true },
        { label: 'Version history…', icon: <History className="h-4 w-4" />, onClick: () => useUi.getState().open('versions') },
        { label: 'Local Data Storage & Maintenance…', icon: <HardDrive className="h-4 w-4 text-violet-600" />, onClick: () => useUi.getState().open('maintenance') },
        { label: 'Workbook settings…', icon: <Settings className="h-4 w-4" />, onClick: () => setSettings(true) },
        { label: 'Keyboard shortcuts', icon: <Keyboard className="h-4 w-4" />, shortcut: shortcutLabel('shortcuts'), onClick: () => useUi.getState().open('shortcuts') },
      ]} />
      <div className="mx-1 hidden h-5 w-px bg-slate-200 sm:block" />
      <IconBtn label={canUndo ? `Undo ${undoLabel} (${formatCombo('Ctrl+Z')})` : 'Undo'} disabled={!canUndo} onClick={() => s().undo()}><Undo2 className="h-4 w-4" /></IconBtn>
      <IconBtn className="max-[439px]:hidden" label={canRedo ? `Redo ${redoLabel} (${formatCombo('Ctrl+Y')})` : 'Redo'} disabled={!canRedo} onClick={() => s().redo()}><Redo2 className="h-4 w-4" /></IconBtn>
      <div className="mx-1 hidden h-5 w-px bg-slate-200 sm:block" />
      <EditableText value={name} onChange={v => s().setWorkbookName(v)} className="min-w-[3rem] max-[399px]:min-w-[1.25rem] lg:min-w-[5rem] shrink max-w-[40vw] truncate text-sm font-medium text-slate-800" inputClassName="text-sm w-64" />
      <div className="flex-1" />
      <DriveStatusChip />
      {feedback && <FeedbackDialog onClose={() => setFeedback(false)} />}
      {look && <Modal title="Appearance" onClose={() => setLook(false)} width={320}><AppearancePanel /></Modal>}
      <RecordingBadge />
      <AlertBell />
      <Menu align="end" trigger={o => <MenuTrigger open={o} label="Help" compact={phone} className={cx("h-8 px-2 text-sm", phone && "[&>svg:last-child]:hidden")} icon={phone ? <span className="relative"><LifeBuoy className="h-4 w-4" />{news && <span className="absolute -right-0.5 -top-0.5 h-1.5 w-1.5 rounded-full bg-blue-500" />}</span> : news ? <span className="h-1.5 w-1.5 rounded-full bg-blue-600" title="Something new: see What's new" /> : undefined} />} items={() => [
        { label: "What's new", icon: <Sparkles className="h-4 w-4" />, onClick: () => { setNews(false); useUi.getState().open('whatsNew'); } },
        { label: 'Help centre', icon: <LifeBuoy className="h-4 w-4" />, shortcut: shortcutLabel('help'), onClick: () => useUi.getState().open('help') },
        { label: 'Give feedback…', icon: <MessageSquare className="h-4 w-4 text-blue-600" />, onClick: () => setFeedback(true) },
        { label: 'Storage, Updates & Maintenance', icon: <Wrench className="h-4 w-4 text-blue-600" />, onClick: () => useUi.getState().open('maintenance') },
        { label: 'Trust & security…', icon: <ShieldCheck className="h-4 w-4 text-emerald-600" />, onClick: () => useUi.getState().open('security') },
        { label: 'Publisher & Windows install info', icon: <ShieldCheck className="h-4 w-4 text-slate-500" />, onClick: () => useUi.getState().open('about') },
        { label: 'Appearance: mode, accent, density', icon: <Palette className="h-4 w-4" />, onClick: () => setLook(true) },
        { label: 'MeeBuilds Applications', icon: <LayoutGrid className="h-4 w-4" />, submenu: meeApps().map(app => app.id === 'meebi' ? { label: 'MeeBI (you are here)', disabled: true } : { label: app.soon ? `${app.name} (coming soon)` : `${app.name}: ${app.blurb}`, disabled: !!app.soon, onClick: () => window.open(app.url, '_blank', 'noopener') }) },
        { label: 'Guided tour', icon: <Compass className="h-4 w-4" />, onClick: () => useUi.getState().open('tour') },
        { label: 'Keyboard shortcuts', icon: <Keyboard className="h-4 w-4" />, shortcut: shortcutLabel('shortcuts'), onClick: () => useUi.getState().open('shortcuts') },
        { label: 'Undo history', icon: <History className="h-4 w-4" />, shortcut: shortcutLabel('history'), onClick: () => useUi.getState().open('history') },
        { divider: true },
        { label: 'Automations', icon: <Zap className="h-4 w-4" />, onClick: () => useUi.getState().open('automations') },
        { label: 'Model extras (hierarchies, roles, parameters)', icon: <Network className="h-4 w-4" />, onClick: () => useUi.getState().open('modelExtras') },
        { divider: true },
        { label: 'High contrast', icon: <Contrast className="h-4 w-4" />, shortcut: shortcutLabel('contrast'), checked: isHighContrast(), onClick: () => setHighContrast(!isHighContrast()) },
      ]} />
      <AppearanceButton className="max-[479px]:hidden" paletteClass="max-xl:hidden" />
      <AccountButton />
      <button type="button" onClick={() => useUi.getState().open('palette')} title={`Search anything, run any command, or ask about your data${palKeys ? ` (${palKeys})` : ''}`} aria-label="Search or ask" aria-keyshortcuts={ariaKeys('palette')}
        className="flex shrink-0 items-center gap-2 rounded-full border border-slate-200 bg-slate-50 p-1.5 max-[359px]:hidden text-xs text-slate-500 transition-colors hover:border-blue-300 hover:bg-blue-50 hover:text-blue-700 xl:min-w-[220px] xl:px-3 xl:py-1">
        <Search className="h-3.5 w-3.5 text-blue-600" /><span className="hidden flex-1 text-left xl:inline">Search or ask…</span>{palKeys && <kbd aria-hidden className="hidden rounded border border-slate-200 bg-white px-1 font-sans text-[10px] text-slate-500 xl:inline">{palKeys}</kbd>}
      </button>
      <button type="button" onClick={() => useUi.getState().open('recommend')} title="Recommended dashboards" aria-label="Auto-build dashboards" className="hidden shrink-0 items-center gap-1.5 whitespace-nowrap rounded-full bg-gradient-to-r from-blue-600 to-violet-600 px-3 py-1 text-xs font-medium text-white shadow-sm transition-transform hover:scale-[1.03] md:flex">
        <Wand2 className="h-3.5 w-3.5" /><span className="hidden xl:inline">Auto-build dashboards</span>
      </button>
      {status === 'conflict' ? (
        // a newer copy was saved from another tab: said ahead of any earlier "Saved", at every width,
        // and a click offers the two choices again
        <button type="button" onClick={() => useStore.getState().offerCopyChoice()} title="Another tab saved a newer copy of this workbook, so this tab is not saving. Click to load the newer copy or keep this tab's copy."
          className="flex shrink-0 items-center gap-1 whitespace-nowrap rounded px-1 text-xs font-medium text-red-600 hover:bg-red-50">
          <AlertTriangle className="h-3.5 w-3.5" />Not saved: newer copy in another tab
        </button>
      ) : (
        <span className={cx('shrink-0 items-center gap-1 whitespace-nowrap text-xs text-slate-500', status === 'error' ? 'flex' : 'hidden xl:flex')} title={saveError ? `Autosave failed: ${saveError}. Use File > Save to keep a copy as a file.` : isDesktop() ? "Changes are saved automatically on this computer. Use File > Save to keep a copy as a file." : "Changes are saved automatically in this browser. Use File > Save to keep a copy as a file."}>
          {status === 'error' ? <span className="flex items-center gap-1 text-red-600"><AlertTriangle className="h-3.5 w-3.5" />Not saved</span>
            : status === 'unsaved' ? 'Saving…'
            : status === 'saved' ? <><CheckCircle2 className="h-3.5 w-3.5 text-emerald-500" />{isDesktop() ? 'Saved' : 'Saved in browser'}</> : 'Autosave on'}
        </span>
      )}
      {(status === 'saved' || status === 'unsaved') && (
        // below xl the words above are hidden: a small icon still says whether the work is saved
        <span role="status" data-testid="save-compact" aria-label={status === 'saved' ? 'Saved' : 'Saving'} title={status === 'saved' ? (isDesktop() ? 'Saved on this computer' : 'Saved in this browser') : 'Saving…'}
          className="flex shrink-0 items-center gap-0.5 whitespace-nowrap text-[11px] text-slate-500 xl:hidden">
          {status === 'saved' ? <CheckCircle2 className="h-3.5 w-3.5 text-emerald-500" /> : <Loader2 className="h-3.5 w-3.5 animate-spin text-slate-400" />}
          <span className="max-[399px]:hidden">{status === 'saved' ? 'Saved' : 'Saving'}</span>
        </span>
      )}
      <div className="flex items-center -space-x-px">
        <button
          type="button"
          onClick={() => saveWorkbookFile()}
          title={`Export as .meebi: stores all dashboards, data, models and formulas (${formatCombo('Ctrl+S')})`}
          aria-label="Export .meebi"
          className="inline-flex h-8 items-center gap-1.5 rounded-l-md bg-blue-600 px-2.5 text-xs font-semibold text-white shadow-sm hover:bg-blue-700 focus:outline-none focus-visible:ring-2 focus-visible:ring-blue-500 whitespace-nowrap"
        >
          <Download className="h-3.5 w-3.5" />
          <span className="hidden min-[1500px]:inline">Export .meebi</span>
        </button>
        <Menu
          align="end"
          trigger={open => (
            <button
              type="button"
              title="More export options (Excel, CSV, Power BI...)"
              aria-label="More export options"
              className={cx(
                "inline-flex h-8 items-center justify-center rounded-r-md border-l border-blue-500 bg-blue-600 px-1.5 text-white shadow-sm hover:bg-blue-700 focus:outline-none focus-visible:ring-2 focus-visible:ring-blue-500",
                open && "bg-blue-700"
              )}
            >
              <ChevronDown className="h-3.5 w-3.5" />
            </button>
          )}
          items={[
            { label: 'Consolidated Report (PDF / Word / Full Visuals)', icon: <FileText className="h-4 w-4 text-blue-600" />, onClick: () => s().setView('consolidated') },
            { divider: true },
            { label: 'Download as Excel (.xlsx)', icon: <Download className="h-4 w-4 text-emerald-600" />, onClick: () => exportXlsxFile() },
            { label: 'Download sheet as CSV (.csv)', icon: <FileDown className="h-4 w-4" />, onClick: () => exportCsvFile() },
            { label: 'Download for Power BI Desktop (.pbit, opens as .pbix)', icon: <Download className="h-4 w-4 text-amber-500" />, onClick: () => exportPowerBiFile() },
            { label: 'Download Power BI project folder (.pbip)', icon: <Download className="h-4 w-4" />, onClick: () => exportPowerBiFile(undefined, 'project') },
            { label: 'Download OpenDocument (.ods)', icon: <Download className="h-4 w-4" />, onClick: () => exportOdsFile() },
            { label: 'Download Excel 97-2003 (.xls)', icon: <Download className="h-4 w-4" />, onClick: () => exportXlsFile() },
            { divider: true },
            { label: 'Save copy as .meebi', icon: <Save className="h-4 w-4 text-blue-600" />, onClick: () => saveWorkbookFile() },
            { label: 'Save copy with a password…', icon: <Lock className="h-4 w-4 text-blue-600" />, onClick: () => { void saveWorkbookFile({ encrypt: true }); } },
          ]}
        />
      </div>
      {settings && <SettingsDialog onClose={() => setSettings(false)} />}
    </header>
  );
}

function SettingsDialog({ onClose }: { onClose: () => void }) {
  const settings = useStore(s => s.wb.settings);
  const [order, setOrder] = useState(settings.dateOrder);
  const [cur, setCur] = useState(defaultCurrencyCode(settings));
  const [lists, setLists] = useState((settings.customLists ?? []).map(l => l.join(', ')).join('\n'));
  const save = () => {
    if (order !== settings.dateOrder) useStore.getState().setSettings({ dateOrder: order });
    const parsed = lists.split('\n').map(l => l.split(',').map(x => x.trim()).filter(Boolean)).filter(l => l.length > 1);
    if (JSON.stringify(parsed) !== JSON.stringify(settings.customLists ?? [])) useStore.getState().setSettings({ customLists: parsed.length ? parsed : undefined });
    if (cur !== defaultCurrencyCode(settings)) useStore.getState().setCurrency(cur);
    onClose();
  };
  return (
    <Modal title="Workbook settings" onClose={onClose} width={460} footer={<><Btn onClick={onClose}>Cancel</Btn><Btn variant="primary" onClick={save}>Save</Btn></>}>
      <div className="space-y-3">
        <Field label="Date entry order" hint="How ambiguous dates like 03/04/2025 are read when you type or import them.">
          <Select value={order} onChange={v => setOrder(v as 'dmy')} options={[{ value: 'dmy', label: 'Day / Month / Year (03/04 = 3 April)' }, { value: 'mdy', label: 'Month / Day / Year (03/04 = March 4)' }, { value: 'ymd', label: 'Year-Month-Day' }]} />
        </Field>
        <Field label="Default currency" hint="Every currency format in the workbook (columns, cells, measures and visuals) switches to this currency.">
          <CurrencySelect value={cur} onChange={setCur} />
        </Field>
        <Field label="Custom lists" hint="One list a line, items split by commas. Type one item and drag the fill handle to continue the list, as Excel's Custom Lists. Days, months, Q1 to Q4 and 1st, 2nd, 3rd are built in.">
          <textarea value={lists} onChange={e => setLists(e.target.value)} rows={3} placeholder={'North, South, East, West\nSmall, Medium, Large'} className="w-full rounded-md border border-slate-300 px-2 py-1.5 text-sm focus:border-blue-500 focus:outline-none focus:ring-2 focus:ring-blue-500/30" />
        </Field>
      </div>
    </Modal>
  );
}

function RecordingBadge() {
  const rec = useStore(s => s.recording);
  if (!rec) return null;
  return (
    <button type="button" onClick={finishRecording}
      className="flex items-center gap-1.5 rounded-full bg-red-50 px-3 py-1 text-xs font-medium text-red-700 ring-1 ring-red-200 hover:bg-red-100">
      <span className="h-2 w-2 animate-pulse rounded-full bg-red-600" />Recording · {rec.steps.length} step{rec.steps.length === 1 ? '' : 's'} · Stop
    </button>
  );
}
