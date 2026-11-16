// Command palette (Ctrl+Shift+P, or the search box in the top bar): one place to
// go anywhere or do anything by typing — and if nothing matches, it asks the data.

import { useEffect, useMemo, useRef, useState, type ReactNode } from 'react';
import { createPortal } from 'react-dom';
import {
  Search, Sheet as SheetIcon, Database, LayoutGrid, BarChart3, Wand2, Lightbulb, Stethoscope, Bell, MessageSquare, History, Printer, Download, Save,
  FolderOpen, Upload, Plus, Sparkles, Keyboard, Code2, Play, Layers, Table2, FunctionSquare, RefreshCw, Filter, Snowflake, Eye, ArrowRight, Calculator,
  Globe, ClipboardPaste, SigmaSquare, Combine, TrendingUp, Lock, FileText, BookOpenText, Network, Camera, Link,
  FileCheck2, FlaskConical, Gauge,
} from 'lucide-react';
import { LAB_MODULES, LAB_GROUPS } from '../../engine/labs';
import { MEE_VISUALS } from '../report/meeVisualInfo';
import { ADD_VISUAL_EVENT, type AddVisualDetail } from '../report/visualGallery';
import { getRecentsUrl } from '../../io/persist';
import { isDesktop } from '../../desktop';
import { useStore } from '../../store/store';
import { useUi } from '../../store/ui';
import { cx } from '../common';
import { FUNCTION_HELP } from '../../engine/formula/help';
import { openAnyFile, openPowerBiFolder, openSample, saveWorkbookFile, exportXlsxFile, exportOdsFile, exportPowerBiFile, importIntoWorkbook } from './fileActions';
import { runMacro } from '../../macros/runtime';
import { insertChart } from '../grid/SheetCharts';
import { refreshTableFromFile, autopilot } from '../insights/Automation';
import { useEdit } from '../grid/edit';
import { COMMON_CURRENCIES, currencyByCode, currencyFormat } from '../../engine/currency';
import { portalShield, dateStamp } from '../common';
import { finishRecording } from './recording';
import { translateMore } from '../../macros/more-english';
import { isPrepBrief } from '../../store/prepBrief';
import { SAMPLES } from '../../io/samples';
import { insertSmartArt, openObjectDialog } from '../grid/SheetObjects';
import { SMARTART_LAYOUTS } from '../../engine/smartart';
import { LANGS, langAskedFor, type CodeLang } from '../../engine/code/common';
import { looksLikeSpec } from '../../engine/code/spec';
import { findRecipe } from '../../engine/code/recipes';
import { openCodeStudio } from '../code/nav';
import { useFocusTrap } from './a11y';
import { pluginCommandList, runCommand } from '../labs/pluginCommands';
import { formatCombo, shortcutLabel } from './shortcuts';

/** The keys that run a command, from the one shared list. */
const keyHint = (c: { id: string }) => shortcutLabel(c.id);


interface Command { id: string; group: string; label: string; hint?: string; icon: ReactNode; keywords?: string; run: () => void }

const RECENT_KEY = 'meebi:palette-recent';
const recent = (): string[] => { try { return JSON.parse(localStorage.getItem(RECENT_KEY) ?? '[]'); } catch { return []; } };
const remember = (id: string) => { try { localStorage.setItem(RECENT_KEY, JSON.stringify([id, ...recent().filter(x => x !== id)].slice(0, 8))); } catch { /* storage unavailable */ } };

/** Fuzzy score: every query word must appear (as a prefix or substring) in the text. */
function score(q: string, text: string): number {
  const t = text.toLowerCase();
  let s = 0;
  for (const w of q.toLowerCase().split(/\s+/).filter(Boolean)) {
    const i = t.indexOf(w);
    if (i < 0) return -1;
    s += (i === 0 || t[i - 1] === ' ' ? 10 : 3) + w.length;
  }
  return s;
}

/** Run one of the app's commands by its id (Ask's buttons use this to open the right part of the app). */
export function runAppCommand(id: string): boolean {
  const c = buildCommands().find(x => x.id === id);
  if (!c) return false;
  c.run();
  return true;
}

function buildCommands(): Command[] {
  const s = useStore.getState(), ui = useUi.getState();
  const ic = 'h-4 w-4';
  const go = (v: 'sheet' | 'data' | 'pivot' | 'report' | 'consolidated') => () => s.setView(v);
  const activeSheet = s.wb.sheets.find(x => x.id === s.activeSheetId);
  const cmds: Command[] = [
    { id: 'autopilot', group: 'Automate', label: 'Autopilot: clean data, build dashboards, show insights', icon: <Sparkles className={ic} />, keywords: 'auto everything magic one click auto-build autobuild build dashboards automatically', run: () => autopilot() },
    { id: 'recommend', group: 'Automate', label: 'Recommend dashboards', hint: 'Complete dashboards designed from your data', icon: <Wand2 className={ic} />, keywords: 'auto build report dashboard suggest', run: () => ui.open('recommend') },
    { id: 'insights', group: 'Automate', label: 'Show insights', hint: 'Trends, spikes, top contributors, changes', icon: <Lightbulb className={ic} />, keywords: 'analyze findings anomalies', run: () => ui.open('insights') },
    { id: 'web', group: 'Automate', label: 'Get data from the web (link, Google Sheet, API)', icon: <Globe className={ic} />, keywords: 'url import connector csv json api google sheets live refresh', run: () => ui.open('web') },
    { id: 'anomalies', group: 'Automate', label: 'Scan for anomalies and trends', hint: 'Outliers, shifts, correlations, seasonality', icon: <Lightbulb className={ic} />, keywords: 'outlier anomaly spike dip trend shift correlation seasonality seasonal', run: () => ui.open('anomalies') },
    { id: 'autoSheet', group: 'Automate', label: 'Auto sheet: read this sheet and build its report, pivots and dashboard', icon: <Stethoscope className={ic} />, keywords: 'auto sheet report plan actual budget variance mis', run: () => ui.open('autoSheet') },
    { id: 'doctor', group: 'Automate', label: 'Data Doctor: find and fix data problems', icon: <Stethoscope className={ic} />, keywords: 'clean trim duplicates spaces', run: () => ui.open('doctor') },
    { id: 'alerts', group: 'Automate', label: 'Data alerts', hint: 'Get notified when a number crosses a line', icon: <Bell className={ic} />, keywords: 'notify threshold watch', run: () => ui.open('alerts') },
    { id: 'ask', group: 'Automate', label: 'Ask a question about the data', icon: <MessageSquare className={ic} />, keywords: 'natural language chart question business analysis why drivers forecast attrition churn', run: () => ui.open('ask') },
    { id: 'lineage', group: 'Go to', label: 'Lineage & impact: where every number comes from', hint: 'Sources, tables, measures, visuals; what a change breaks', icon: <Database className={ic} />, keywords: 'lineage dependency dependencies impact analysis trace upstream downstream unused broken dag flow where used', run: () => { void import('../data/lineageNav').then(m => m.showLineage()); } },
    { id: 'view:sheet', group: 'Go to', label: 'Sheets', icon: <SheetIcon className={ic} />, run: go('sheet') },
    { id: 'view:data', group: 'Go to', label: 'Data model', icon: <Database className={ic} />, keywords: 'tables relationships measures', run: go('data') },
    { id: 'view:pivot', group: 'Go to', label: 'Pivot tables', icon: <LayoutGrid className={ic} />, run: go('pivot') },
    { id: 'view:report', group: 'Go to', label: 'Analytics', icon: <BarChart3 className={ic} />, keywords: 'dashboard reports analytics', run: go('report') },
    { id: 'view:code', group: 'Go to', label: 'Code studio', icon: <Code2 className={ic} />, keywords: 'code script query editor dax sql python power query m', run: () => s.setView('code') },
    ...LANGS.map(l => ({ id: `view:code:${l.id}`, group: 'Go to', label: `Code studio: ${l.label}`, hint: 'write, run and save code', icon: <Code2 className={ic} />, keywords: `code script query editor run save ${l.id === 'm' ? 'power query m mcode' : l.id === 'python' ? 'pandas python' : l.id} english translate improve`, run: () => openCodeStudio({ lang: l.id }) })),
    { id: 'view:consolidated', group: 'Go to', label: 'Consolidated Report', hint: 'Schema, relationships, formulas, pivots, landscape visuals & conclusion', icon: <FileText className={ic} />, keywords: 'consolidated dossier full report landscape visuals', run: go('consolidated') },
    { id: 'open', group: 'File', label: 'Open a file…', hint: formatCombo('Ctrl+O'), icon: <FolderOpen className={ic} />, run: () => openAnyFile() },
    { id: 'openPbip', group: 'File', label: 'Open a Power BI project folder (.pbip)…', icon: <FolderOpen className={ic} />, keywords: 'power bi pbip project folder tmdl pbir semantic model', run: () => { void openPowerBiFolder(); } },
    { id: 'import', group: 'File', label: 'Import data into this workbook…', icon: <Upload className={ic} />, run: () => importIntoWorkbook() },
    { id: 'save', group: 'File', label: 'Save as .meebi', hint: formatCombo('Ctrl+S'), icon: <Save className={ic} />, run: () => saveWorkbookFile() },
    { id: 'lock-device', group: 'File', label: 'Lock MeeBI now', hint: 'device encryption', icon: <Lock className={ic} />, keywords: 'lock encrypt passcode device vault secure away', run: () => { void import('./DeviceEncryption').then(m => { if (m.isVaultOn()) void m.lockNow(true); else ui.open('security'); }); } },
    { id: 'security', group: 'File', label: 'Trust & security', hint: 'macros, connections, encryption, privacy', icon: <Lock className={ic} />, keywords: 'trust security privacy macros enable disable restricted protected view network csv injection encryption analytics', run: () => ui.open('security') },
    { id: 'save-encrypted', group: 'File', label: 'Save copy with a password', hint: 'encrypted .meebi file', icon: <Lock className={ic} />, keywords: 'encrypt encrypted password protect secure confidential aes save', run: () => { void saveWorkbookFile({ encrypt: true }); } },
    { id: 'export', group: 'File', label: 'Export to Excel (.xlsx)', icon: <Download className={ic} />, run: () => exportXlsxFile() },
    { id: 'export:ods', group: 'File', label: 'Export to OpenDocument spreadsheet (.ods)', icon: <Download className={ic} />, keywords: 'libreoffice openoffice calc opendocument ods save', run: () => exportOdsFile() },
    { id: 'importReport', group: 'File', label: 'Import report: what the opened file kept, changed or left out', icon: <FileCheck2 className={ic} />, keywords: 'compatibility report import excel xlsx preserved changed unsupported skipped lost formulas formatting pivots charts relationships what was kept', run: () => ui.open('importReport') },
    { id: 'export:doc', group: 'File', label: 'Workbook documentation: download all formulas in plain English', icon: <Download className={ic} />, keywords: 'document this workbook download all formulas documentation explain formulas measures dax queries english list every formula', run: () => useUi.getState().open('workbookDoc') },
    { id: 'export:pbi', group: 'File', label: 'Export dashboard to Power BI Desktop (.pbit)', icon: <Download className={ic} />, keywords: 'powerbi pbix pbit pbip dashboard report template', run: () => exportPowerBiFile() },
    { id: 'print:sheet', group: 'File', label: 'Print active sheet data (Excel cells)…', hint: 'Ctrl+P', icon: <Printer className={ic} />, keywords: 'print sheet cells excel table grid pdf', run: () => (s.view === 'sheet' ? ui.open('print') : window.print()) },
    { id: 'print:consolidated', group: 'File', label: 'Consolidated Report (Full Visuals & Analysis)…', icon: <FileText className={ic} />, keywords: 'consolidated report full dossier landscape visuals export pdf', run: () => s.setView('consolidated') },
    { id: 'backup:all', group: 'File', label: 'Back up every workbook', hint: 'one file with everything saved on this device', icon: <Save className={ic} />, keywords: 'backup back up export all workbooks archive safe copy offline', run: () => { void import('./OfflineSafety').then(m => m.downloadBackup()); } },
    { id: 'backup:restore', group: 'File', label: 'Restore a backup…', icon: <Upload className={ic} />, keywords: 'restore backup recover import meebibackup', run: () => { void import('./OfflineSafety').then(m => m.restoreFromFile()); } },
    { id: 'backup:settings', group: 'File', label: 'Automatic backups and storage', hint: 'daily backups to a folder, storage used', icon: <Save className={ic} />, keywords: 'automatic backup daily folder usb onedrive storage space quota offline settings', run: () => ui.open('settings') },
    { id: 'versions', group: 'File', label: 'Version history', icon: <History className={ic} />, keywords: 'restore snapshot backup', run: () => ui.open('versions') },
    ...(!isDesktop() ? [{ id: 'recents:copy', group: 'File', label: 'Copy /recents Direct Link…', hint: 'Direct URL to open last workbook', icon: <Link className={ic} />, keywords: 'recents last workbook shortcut url link bookmark open', run: () => { const u = getRecentsUrl(); navigator.clipboard.writeText(u); useStore.getState().toast(`Copied direct /recents link: ${u}`, 'success'); } }] : []),
    { id: 'compare', group: 'File', label: 'Compare with another workbook', hint: 'values, formulas, formats, added and removed sheets', icon: <Combine className={ic} />, keywords: 'spreadsheet compare diff differences changes review xlsx meebi file version', run: () => { s.setView('sheet'); ui.open('compare'); } },
    { id: 'comments', group: 'Sheet', label: 'Show comments', hint: 'assigned to you, @mentions, resolve and reopen', icon: <MessageSquare className={ic} />, keywords: 'threaded comments mention assign assigned task resolve reopen review', run: () => { s.setView('sheet'); ui.open('comments'); } },
    { id: 'new', group: 'File', label: 'New workbook', icon: <Plus className={ic} />, run: () => s.newWorkbook() },
    { id: 'sample', group: 'File', label: 'Open the sample workbook', icon: <Sparkles className={ic} />, run: () => openSample() },
    { id: 'meeLabs', group: 'MeeLabs', label: 'MeeLabs: free add-ins', hint: 'QM models, statistics tests, QR codes, mail merge, custom visuals', icon: <FlaskConical className={ic} />, keywords: 'add-ins addins plugins plug-ins extensions qm quantitative methods operations research toolpak analysis custom visuals free', run: () => ui.open('meeLabs') },
    { id: 'plugins', group: 'MeeLabs', label: 'Plug-ins: install, switch on or off', hint: 'Your own worksheet functions, MeeLabs models and report visuals from a JavaScript file', icon: <FlaskConical className={ic} />, keywords: 'plugin plug-in addin add-in extension custom function udf custom visual sdk api install', run: () => ui.open('plugins') },
    ...pluginCommandList().map(c => ({ id: `pluginCmd:${c.id}`, group: 'Plug-ins', label: c.name, hint: `${c.plugin}${c.description ? ` · ${c.description}` : ''}`, icon: <Play className={ic} />, keywords: `${c.words ?? ''} ${c.plugin} plugin plug-in command run`, run: () => { runCommand(c.id); } })),
    ...LAB_MODULES.map(m => ({ id: `lab:${m.id}`, group: 'MeeLabs', label: `${m.name}: ${m.classic}`, hint: `${LAB_GROUPS.find(g => g.id === m.group)!.name} · ${m.blurb}`, icon: <FlaskConical className={ic} />, keywords: `${m.words} add-in plugin`, run: () => ui.open('meeLabs', { lab: m.id }) })),
    ...MEE_VISUALS.map(v => ({ id: `meeVisual:${v.type}`, group: 'MeeLabs', label: `Add ${v.name}: ${v.classic}`, hint: v.text, icon: <Gauge className={ic} />, keywords: `${v.words} visual chart custom visual report dashboard`, run: () => { s.setView('report'); setTimeout(() => window.dispatchEvent(new CustomEvent<AddVisualDetail>(ADD_VISUAL_EVENT, { detail: { type: v.type } })), 120); } })),
    { id: 'daxEnglish', group: 'Data', label: 'Write DAX from English', hint: 'measures, new columns and pivots from your own words, typos and all', keywords: 'dax measure formula english plain words calculated column pivot query generate write auto', icon: <Sparkles className={ic} />, run: () => ui.open('daxEnglish') },
    { id: 'pdfData', group: 'Data', label: 'Get data from PDF', hint: 'find the tables in a PDF and load one', icon: <FileText className={ic} />, keywords: 'pdf import extract table statement invoice text layer', run: () => ui.open('getData', { view: 'pdf' }) },
    { id: 'paginated', group: 'File', label: 'Paginated report: print a table or matrix as pages', hint: 'groups, subtotals, page numbers', icon: <BookOpenText className={ic} />, keywords: 'report builder print pdf pages subtotal group header footer matrix', run: () => ui.open('paginated') },
    ...(s.wb.paginatedReports ?? []).map(r => ({ id: `paginated:${r.id}`, group: 'File', label: `Open paginated report: ${r.name}`, icon: <BookOpenText className={ic} />, keywords: 'print report pages', run: () => ui.open('paginated', { id: r.id }) })),
    ...SMARTART_LAYOUTS.map(l => ({ id: `smartart:${l.layout}`, group: 'Sheet', label: `Insert SmartArt: ${l.label.toLowerCase()}`, hint: l.note, icon: <Network className={ic} />, keywords: 'diagram smartart org chart process cycle list flow', run: () => { s.setView('sheet'); insertSmartArt(l.layout); } })),
    { id: 'camera', group: 'Sheet', label: 'Camera: insert a linked picture of a range', hint: 'updates when the cells change', icon: <Camera className={ic} />, keywords: 'camera linked picture snapshot live image range', run: () => { s.setView('sheet'); openObjectDialog({ kind: 'camera' }); } },
    { id: 'imageToExcel', group: 'Data', label: 'Image or screenshot to Excel', hint: 'read a table from a picture or the camera', icon: <Camera className={ic} />, keywords: 'ocr image screenshot photo picture camera scan table extract text', run: () => ui.open('excelTools', { tool: 'image' }) },
    { id: 'reconcile', group: 'Data', label: 'Reconcile files, columns or sheets', hint: 'missing, duplicate and mismatched items', icon: <Combine className={ic} />, keywords: 'reconciliation compare match missing duplicate vlookup lists names', run: () => ui.open('excelTools', { tool: 'reconcile' }) },
    { id: 'dataFixer', group: 'Data', label: 'Data Fixer: clean messy data', hint: 'spaces, duplicates, text numbers, dates, spelling', icon: <Sparkles className={ic} />, keywords: 'clean fix dedupe duplicates trim errors messy', run: () => ui.open('excelTools', { tool: 'fixer' }) },
    { id: 'formulaDebug', group: 'Data', label: 'Formula Debugger', hint: 'find and fix formula errors', icon: <SigmaSquare className={ic} />, keywords: 'formula error debug fix #REF #N/A #VALUE', run: () => ui.open('excelTools', { tool: 'debug' }) },
    { id: 'englishFormula', group: 'Data', label: 'English to Excel formula', hint: 'describe it in words', icon: <SigmaSquare className={ic} />, keywords: 'english words formula convert natural language', run: () => ui.open('excelTools', { tool: 'english' }) },
    { id: 'dataAnalyzer', group: 'Data', label: 'Data Analyzer: summarise a spreadsheet', hint: 'plain-English summary', icon: <TrendingUp className={ic} />, keywords: 'summary analyze analyse describe insights spreadsheet', run: () => ui.open('excelTools', { tool: 'analyze' }) },
    { id: 'formatTranslate', group: 'Data', label: 'Format Translator: CSV, JSON, XML …', hint: 'convert between data formats', icon: <FileText className={ic} />, keywords: 'convert csv json xml tsv html markdown sql yaml translate format', run: () => ui.open('excelTools', { tool: 'translate' }) },
    { id: 'pasteData', group: 'Data', label: 'Paste data into sheet', hint: 'turn unformatted text, emails or tables into a clean sheet', icon: <ClipboardPaste className={ic} />, run: () => ui.open('pasteData') },
    { id: 'subtotal', group: 'Data', label: 'Subtotal: total each group of rows', hint: 'Data > Outline', icon: <SigmaSquare className={ic} />, keywords: 'subtotals group outline levels grand total at each change in sum count average', run: () => { s.setView('sheet'); ui.open('subtotal'); } },
    { id: 'consolidate', group: 'Data', label: 'Consolidate ranges from several sheets', hint: 'Data > Data Tools', icon: <Combine className={ic} />, keywords: 'combine merge sheets sum by label top row left column', run: () => { s.setView('sheet'); ui.open('consolidate'); } },
    { id: 'forecastSheet', group: 'Data', label: 'Forecast sheet', hint: 'predict a timeline with confidence bounds and a chart', icon: <TrendingUp className={ic} />, keywords: 'forecast predict future trend ets exponential smoothing seasonality projection', run: () => { s.setView('sheet'); ui.open('forecastSheet'); } },
    { id: 'autoformat', group: 'Sheet', label: 'Auto-format this sheet', hint: 'tidy layout, formats, widths', icon: <Sparkles className={ic} />, keywords: 'format tidy clean layout blank rows widths', run: () => { s.setView('sheet'); const ch = useStore.getState().autoFormat(); useStore.getState().toast(ch.length ? `Auto-format: ${ch.join(', ')}.` : 'This sheet is already tidy.', 'success'); } },
    { id: 'chart', group: 'Sheet', label: 'Insert recommended chart from selection', hint: 'Alt+F1', icon: <BarChart3 className={ic} />, run: () => { s.setView('sheet'); insertChart('recommended'); } },
    { id: 'table', group: 'Sheet', label: 'Create table from selection', hint: 'Ctrl+T', icon: <Table2 className={ic} />, run: () => { s.setView('sheet'); ui.open('createTable'); } },
    { id: 'transform', group: 'Sheet', label: 'Transform data (group, unpivot, merge, append)', icon: <Layers className={ic} />, run: () => ui.open('powerQuery') },
    { id: 'filter', group: 'Sheet', label: 'Toggle filter', hint: 'Ctrl+Shift+L', icon: <Filter className={ic} />, run: () => { s.setView('sheet'); s.toggleFilter(); } },
    { id: 'filter-view-new', group: 'Sheet', label: 'New filter view from the current filter', icon: <Filter className={ic} />, keywords: 'save filter sort view google sheets named', run: () => { s.setView('sheet'); s.createFilterView(); } },
    { id: 'filter-views', group: 'Sheet', label: 'Manage filter views', icon: <Filter className={ic} />, keywords: 'rename delete switch saved filter sort view', run: () => { s.setView('sheet'); ui.open('filterViews'); } },
    { id: 'protect-sheet', group: 'Sheet', label: activeSheet?.protected ? 'Unprotect sheet' : 'Protect sheet', hint: 'password, allowed actions', icon: <Lock className={ic} />, keywords: 'lock locked cells password protection review', run: () => { s.setView('sheet'); ui.open('protect'); } },
    { id: 'protect-workbook', group: 'Sheet', label: s.wb.protection?.structure ? 'Unprotect workbook' : 'Protect workbook structure', icon: <Lock className={ic} />, keywords: 'lock sheets structure password protection review add delete rename move hide', run: () => ui.open('protectWorkbook') },
    { id: 'allow-edit-ranges', group: 'Sheet', label: 'Allow edit ranges', hint: 'cells editable on a protected sheet', icon: <Lock className={ic} />, keywords: 'protection unlock range password review', run: () => { s.setView('sheet'); ui.open('allowEditRanges'); } },
    { id: 'page-break-preview', group: 'Sheet', label: ui.pageBreakPreview ? 'Back to Normal view' : 'Page Break Preview', icon: <Printer className={ic} />, keywords: 'pages print breaks view layout', run: () => { s.setView('sheet'); ui.setPageBreakPreview(!ui.pageBreakPreview); } },
    { id: 'page-layout-view', group: 'Sheet', label: ui.pageLayoutView ? 'Back to Normal view' : 'Page Layout view', icon: <Printer className={ic} />, keywords: 'page layout pages print margins header footer view', run: () => { s.setView('sheet'); ui.setPageLayoutView(!ui.pageLayoutView); } },
    { id: 'insert-page-break', group: 'Sheet', label: 'Insert page break', hint: 'above and left of the active cell', icon: <Printer className={ic} />, keywords: 'print manual break page layout', run: () => { s.setView('sheet'); s.insertPageBreak(); } },
    { id: 'remove-page-break', group: 'Sheet', label: 'Remove page break', icon: <Printer className={ic} />, keywords: 'print manual break page layout delete', run: () => { s.setView('sheet'); s.removePageBreak(); } },
    { id: 'reset-page-breaks', group: 'Sheet', label: 'Reset all page breaks', icon: <Printer className={ic} />, keywords: 'print manual break page layout clear', run: () => { s.setView('sheet'); s.resetPageBreaks(); } },
    ...(activeSheet?.filterViews ?? []).map(v => ({ id: `filter-view:${v.id}`, group: 'Sheet', label: `Show filter view: ${v.name}`, hint: v.id === activeSheet?.activeFilterView ? 'shown' : undefined, icon: <Filter className={ic} />, keywords: 'filter view switch', run: () => { s.setView('sheet'); s.showFilterView(v.id); } })),
    ...(activeSheet?.activeFilterView ? [{ id: 'filter-view-close', group: 'Sheet', label: 'Close filter view', icon: <Filter className={ic} />, keywords: 'filter view exit default', run: () => s.showFilterView(null) }] : []),
    { id: 'freeze', group: 'Sheet', label: 'Freeze top row', icon: <Snowflake className={ic} />, run: () => { s.setView('sheet'); s.setFreeze(1, 0); } },
    { id: 'custom-views', group: 'Sheet', label: 'Custom views', hint: 'save and show named views', icon: <Eye className={ic} />, keywords: 'view hidden rows columns filter zoom selection save show', run: () => { s.setView('sheet'); ui.open('customViews'); } },
    { id: 'accessibility', group: 'Sheet', label: 'Check accessibility', hint: 'alt text, merged cells, contrast, headers', icon: <Eye className={ic} />, keywords: 'a11y screen reader alt text alternative contrast merged cells sheet names table headers review', run: () => { s.setView('sheet'); ui.open('accessibility'); } },
    { id: 'report:filters', group: 'Report', label: 'Filters pane', hint: 'this visual, this page, all pages', icon: <Filter className={ic} />, keywords: 'report filter top n advanced basic all pages dashboard', run: () => { s.setView('report'); void import('../report/perf').then(m => m.useReportUi.getState().set({ filtersPane: true })); } },
    { id: 'report:perf', group: 'Report', label: 'Performance analyzer', hint: 'query and render time per visual', icon: <BarChart3 className={ic} />, keywords: 'report slow speed timing dax query copy performance', run: () => { s.setView('report'); void import('../report/perf').then(m => m.useReportUi.getState().set({ perfPane: true })); } },
    { id: 'report:mobile', group: 'Report', label: 'Mobile layout', hint: 'arrange visuals for phones', icon: <BarChart3 className={ic} />, keywords: 'phone mobile layout report dashboard narrow screen', run: () => { s.setView('report'); void import('../report/perf').then(m => m.useReportUi.getState().set({ mobileEdit: true })); } },
    { id: 'formulas', group: 'Sheet', label: 'Show / hide formulas', hint: 'Ctrl+`', icon: <Eye className={ic} />, run: () => ui.setShowFormulas(!ui.showFormulas) },
    { id: 'explain', group: 'Sheet', label: 'Explain the formula in the active cell', icon: <Sparkles className={ic} />, run: () => { s.setView('sheet'); ui.open('explain'); } },
    { id: 'recalc', group: 'Sheet', label: 'Recalculate everything', hint: 'F9', icon: <Calculator className={ic} />, run: () => { s.engine.fullRecalc(s.wb); useStore.setState({ gen: s.engine.generation }); } },
    { id: 'macros', group: 'Automate', label: 'Macros', icon: <Code2 className={ic} />, keywords: 'script vba automate record', run: () => ui.open('macros') },
    { id: 'english-macro', group: 'Automate', label: 'Automate steps in plain English', hint: 'filter, copy to a new sheet, sort, highlight…', icon: <Code2 className={ic} />, keywords: 'macro english natural language words filter copy sheet automate', run: () => ui.open('macros', { english: '' }) },
    { id: 'python', group: 'Automate', label: 'New Python script', keywords: 'pandas numpy scipy code script vba', icon: <Code2 className={ic} />, run: () => ui.open('macros', { lang: 'python' }) },
    { id: 'record', group: 'Automate', label: s.recording ? 'Stop recording macro' : 'Record a macro', icon: <Code2 className={ic} />, run: () => { if (s.recording) finishRecording(); else { s.setView('sheet'); s.startRecording(); } } },
    { id: 'fx', group: 'Sheet', label: 'Exchange rates & currency converter', icon: <RefreshCw className={ic} />, keywords: 'currency forex fx convert dollar rupee euro rate', run: () => ui.open('fx') },
    { id: 'fx-refresh', group: 'Sheet', label: 'Refresh exchange rates now', hint: s.wb.fx ? `as of ${dateStamp(s.wb.fx.at, false)}` : 'not downloaded yet', icon: <RefreshCw className={ic} />, keywords: 'currency forex fx live update download', run: () => { void s.refreshFxRates(); } },
    ...COMMON_CURRENCIES.map(code => ({ id: `fmt:${code}`, group: 'Format', label: `Format as ${currencyByCode(code)!.name} (${code})`, icon: <Calculator className={ic} />, keywords: `currency money ${currencyByCode(code)!.symbol} ${code}`, run: () => { s.setView('sheet'); s.styleSelection({ nf: currencyFormat({ code }) }); } })),
    { id: 'shortcuts', group: 'Help', label: 'Keyboard shortcuts', icon: <Keyboard className={ic} />, run: () => ui.open('shortcuts') },
    { id: 'help', group: 'Help', label: 'Help centre', hint: 'how to do anything, with the English for it', icon: <Lightbulb className={ic} />, keywords: 'how do i guide docs documentation', run: () => ui.open('help') },
    { id: 'whats-new', group: 'Help', label: "What's new", icon: <Lightbulb className={ic} />, keywords: 'changelog release notes updates latest features', run: () => ui.open('whatsNew') },
    { id: 'tour', group: 'Help', label: 'Guided tour', icon: <Eye className={ic} />, keywords: 'intro walkthrough tutorial', run: () => ui.open('tour') },
    { id: 'history', group: 'Help', label: 'Undo history', icon: <History className={ic} />, keywords: 'undo redo steps back', run: () => ui.open('history') },
    { id: 'dark', group: 'Help', label: 'Switch between light and dark mode', icon: <Eye className={ic} />, keywords: 'dark mode night theme appearance light black', run: () => { void import('./appearance').then(m => m.toggleDark()); } },
    ...(['blue', 'indigo', 'violet', 'rose', 'orange', 'emerald', 'teal'] as const).map(accent => ({ id: `accent-${accent}`, group: 'Help', label: `Accent colour: ${accent[0].toUpperCase()}${accent.slice(1)}`, icon: <Eye className={ic} />, keywords: 'theme appearance colour color accent brand', run: () => { void import('./appearance').then(m => m.useAppearance.getState().set({ accent })); } })),
    ...(['compact', 'comfortable', 'spacious'] as const).map(density => ({ id: `density-${density}`, group: 'Help', label: `Density: ${density[0].toUpperCase()}${density.slice(1)}`, icon: <Eye className={ic} />, keywords: 'theme appearance size spacing zoom smaller bigger density', run: () => { void import('./appearance').then(m => m.useAppearance.getState().set({ density })); } })),
    { id: 'contrast', group: 'Help', label: 'Turn high contrast on or off', icon: <Eye className={ic} />, keywords: 'accessibility theme colours colors vision', run: () => { void import('./a11y').then(m => m.setHighContrast(!m.isHighContrast())); } },
    { id: 'automations', group: 'Automate', label: 'Automations', hint: 'when something happens, do steps', icon: <Bell className={ic} />, keywords: 'trigger when open change timer button schedule workflow rule', run: () => ui.open('automations') },
    { id: 'definitions', group: 'Data model', label: 'Business definitions: grain, keys, units, dates, blanks, metrics and words', icon: <Database className={ic} />, keywords: 'define meaning grain key metric churn definition vocabulary glossary currency direction', run: () => ui.open('definitions') },
    { id: 'model-extras', group: 'Data model', label: 'Model extras: hierarchies, roles, field parameters, perspectives, calculated tables', icon: <Database className={ic} />, keywords: 'rls security drill hierarchy parameter perspective calculated table view as', run: () => ui.open('modelExtras') },
    ...(s.wb.roles ?? []).map(r => ({ id: `viewas:${r.id}`, group: 'Data model', label: `View as ${r.name}`, icon: <Eye className={ic} />, keywords: 'role rls security', run: () => { void import('../../store/viewAs').then(m => m.setViewAs(r.id)); } })),
    ...SAMPLES.map(x => ({ id: `sample:${x.kind}`, group: 'File', label: `Open the ${x.title} sample`, icon: <Sparkles className={ic} />, keywords: `example demo ${x.words}`, run: () => { void import('./gallery').then(m => m.openSampleKind(x.kind)); } })),
  ];
  for (const sh of s.wb.sheets) {
    if (sh.hidden) cmds.push({ id: `unhide:${sh.id}`, group: 'Sheets', label: `Unhide sheet: ${sh.name}`, hint: 'hidden', icon: <SheetIcon className={ic} />, run: () => s.hideSheet(sh.id, false) });
    else cmds.push({ id: `sheet:${sh.id}`, group: 'Sheets', label: sh.name, hint: 'sheet', icon: <SheetIcon className={ic} />, run: () => { s.setView('sheet'); s.setActiveSheet(sh.id); } });
  }
  if (s.wb.sheets.filter(x => !x.hidden).length > 1) cmds.push({ id: 'hide-sheet', group: 'Sheets', label: 'Hide this sheet', icon: <SheetIcon className={ic} />, run: () => s.hideSheet(s.activeSheetId, true) });
  for (const t of s.wb.tables) {
    cmds.push({ id: `table:${t.id}`, group: 'Tables', label: t.name, hint: 'table', icon: <Table2 className={ic} />, run: () => { s.setView('sheet'); s.setActiveSheet(t.sheetId); s.select(t.sheetId, { r: t.headerRow, c: t.c1 }, { r: t.endRow, c: t.c2 }); } });
    cmds.push({ id: `refresh:${t.id}`, group: 'Automate', label: `Refresh ${t.name} from a new file`, hint: 'replays saved steps', icon: <RefreshCw className={ic} />, keywords: 'update monthly reload', run: () => refreshTableFromFile(t.id) });
  }
  for (const r of s.wb.reports) for (const p of r.pages) cmds.push({ id: `page:${p.id}`, group: 'Dashboards', label: p.name, hint: r.name, icon: <BarChart3 className={ic} />, run: () => { s.setActiveReport(r.id, p.id); s.setView('report'); } });
  for (const p of s.wb.pivots) cmds.push({ id: `pivot:${p.id}`, group: 'Pivots', label: p.name, icon: <LayoutGrid className={ic} />, run: () => { s.setActivePivot(p.id); s.setView('pivot'); } });
  for (const m of s.wb.measures) cmds.push({ id: `measure:${m.id}`, group: 'Measures', label: m.name, hint: m.formula, icon: <Calculator className={ic} />, run: () => s.setView('data') });
  for (const m of s.wb.macros ?? []) cmds.push({ id: `macro:${m.id}`, group: 'Automate', label: `Run macro: ${m.name}`, hint: m.shortcut ? formatCombo(m.shortcut) : undefined, icon: <Play className={ic} />, run: () => { runMacro(m).then(res => { if (!res.ok) s.toast(res.error ?? 'Macro failed', 'error'); }); } });
  return cmds;
}

export function CommandPalette({ onClose }: { onClose: () => void }) {
  const [q, setQ] = useState('');
  const [sel, setSel] = useState(0);
  const listRef = useRef<HTMLDivElement>(null);
  const boxRef = useRef<HTMLTextAreaElement>(null);
  const dialogRef = useRef<HTMLDivElement>(null);
  useFocusTrap(dialogRef);
  // the box grows with what is typed or pasted, up to a third of the screen
  useEffect(() => { const b = boxRef.current; if (!b) return; b.style.height = 'auto'; b.style.height = `${b.scrollHeight}px`; }, [q]);
  const all = useMemo(buildCommands, []);
  const items = useMemo(() => {
    const query = q.trim();
    // "=XLOOKUP" or "fn xlookup": insert a function into the active cell
    const fnQ = /^(=|fn\s+)(\w[\w.]*)$/i.exec(query)?.[2]?.toUpperCase();
    const out: Command[] = [];
    if (fnQ) {
      for (const f of Object.values(FUNCTION_HELP).filter(h => h.name.startsWith(fnQ)).slice(0, 8)) out.push({
        id: `fn:${f.name}`, group: 'Insert function', label: f.sig, hint: f.desc, icon: <FunctionSquare className="h-4 w-4" />,
        run: () => { const s = useStore.getState(); s.setView('sheet'); const a = s.selections[s.activeSheetId]?.anchor ?? { r: 0, c: 0 }; useEdit.getState().start(s.activeSheetId, a.r, a.c, `=${f.name}(`, 'edit'); },
      });
      return out;
    }
    if (!query) {
      const rec = recent().map(id => all.find(c => c.id === id)).filter((c): c is Command => !!c).map(c => ({ ...c, group: 'Recent' }));
      return [...rec, ...all.filter(c => !rec.some(r => r.id === c.id)).slice(0, 24)];
    }
    const scored = all.map(c => ({ c, s: Math.max(score(query, c.label), score(query, `${c.label} ${c.keywords ?? ''} ${c.group}`) - 2) })).filter(x => x.s >= 0).sort((a, b) => b.s - a.s).map(x => x.c).slice(0, 30);
    // automations, roles, hierarchies, help and samples said in plain English run straight away
    const more = query.length > 6 ? translateMore(query) : null;
    // a data preparation brief: Ask does every step and shows the report
    const brief = query.length > 20 ? isPrepBrief(query) : null;
    if (brief) scored.unshift({ id: 'do:prep', group: 'Do it', label: `Prepare the data: ${brief.steps.filter(x => x.action.kind !== 'note').length} steps in Power Query and the Data view`, hint: 'with a report', icon: <Play className="h-4 w-4" />, run: () => useUi.getState().open('ask', { q: query }) });
    else if (more?.steps.length) scored.unshift({ id: 'do:more', group: 'Do it', label: more.steps.map(x => x.say).join('. '), hint: 'plain English', icon: <Play className="h-4 w-4" />, run: () => { void runMacro({ name: query, code: more.code }, { typed: true }).then(r => { if (!r.ok) useStore.getState().toast(r.error ?? 'That did not work', 'error'); }); } });
    // a long or multi-line prompt, or one that names a language: write it as code
    const named = langAskedFor(query);
    const longPrompt = /\n/.test(query) || query.length > 90;
    const task = query.length > 8 ? findRecipe(query, null) : null;
    if (named || longPrompt || task || /\b(code|script|query|measure|formula)\b/i.test(query) && query.length > 30) {
      const order: CodeLang[] = [...(named ? [named] : []), ...LANGS.map(l => l.id).filter(l => l !== named)];
      const spec = longPrompt && looksLikeSpec(query);
      const code: Command[] = order.map((l, i) => ({
        id: `code:${l}`, group: 'Write code', label: `Write ${LANGS.find(x => x.id === l)!.label} for this`,
        hint: i === 0 && named ? 'the language you asked for' : spec ? 'set-up, code and a worked example' : task ? task.name.toLowerCase() : 'opens in the Code studio',
        icon: <Code2 className="h-4 w-4" />, run: () => openCodeStudio({ prompt: query, lang: l }),
      }));
      // a named language, or a long set-up prompt, puts code first; a prep brief keeps its place on top
      if (named || (spec && !brief)) scored.unshift(...code);
      else if (task && !longPrompt) scored.push(...code);
      else scored.splice(brief || more?.steps.length ? 1 : 0, 0, ...code);
    }
    // anything that reads like a question goes to "Ask your data"
    scored.push({ id: 'ask:q', group: 'Ask your data', label: `“${query}”`, hint: 'Answer it', icon: <MessageSquare className="h-4 w-4" />, run: () => useUi.getState().open('ask', { q: query }) });
    if (!named && !longPrompt && /^(show|what|which|how|top|total|average|sum|compare|trend|who|by\b)|\bby\b/i.test(query)) scored.unshift(scored.pop()!);
    return scored;
  }, [q, all]);
  useEffect(() => setSel(0), [q]);
  useEffect(() => { listRef.current?.querySelector(`[data-i="${sel}"]`)?.scrollIntoView({ block: 'nearest' }); }, [sel]);
  const run = (c: Command | undefined) => { if (!c) return; remember(c.id); onClose(); setTimeout(c.run, 0); };
  let lastGroup = '';
  return createPortal(
    <div className="anim-fade fixed inset-0 z-[950] flex items-start justify-center bg-slate-900/30 px-3 pt-[12vh] backdrop-blur-[1px]" {...portalShield} onMouseDown={e => { e.stopPropagation(); if (e.target === e.currentTarget) onClose(); }}>
      <div ref={dialogRef} role="dialog" aria-modal="true" aria-label="Command palette" className="anim-rise w-full max-w-[640px] overflow-hidden rounded-2xl border border-slate-200 bg-white shadow-2xl">
        <div className="flex items-start gap-3 border-b border-slate-200 px-4">
          <Search className="mt-4 h-4 w-4 shrink-0 text-slate-400" />
          <textarea autoFocus value={q} onChange={e => setQ(e.target.value)} ref={boxRef} rows={1}
            // a pasted brief keeps its lines and Ask does it; anything else multi-line stays in the box as typed
            onPaste={e => { const text = e.clipboardData.getData('text'); if (/\n/.test(text) && !langAskedFor(text) && !looksLikeSpec(text) && isPrepBrief(text)) { e.preventDefault(); onClose(); setTimeout(() => useUi.getState().open('ask', { q: text }), 0); } }}
            placeholder="Search, run a command, ask a question, or paste a long prompt to write DAX, Power Query, SQL or Python…"
            aria-label="Search or ask" role="combobox" aria-expanded={items.length > 0} aria-controls="palette-list" aria-autocomplete="list"
            aria-activedescendant={items[sel] ? `palette-opt-${sel}` : undefined}
            className="max-h-[38vh] min-h-[48px] flex-1 resize-none bg-transparent py-3 text-[15px] leading-6 text-slate-900 placeholder:text-slate-400 focus:outline-none"
            onKeyDown={e => {
              if (e.key === 'ArrowDown' && !q.includes('\n')) { e.preventDefault(); setSel(i => Math.min(items.length - 1, i + 1)); }
              else if (e.key === 'ArrowUp' && !q.includes('\n')) { e.preventDefault(); setSel(i => Math.max(0, i - 1)); }
              else if (e.key === 'Enter' && !e.shiftKey) { e.preventDefault(); run(items[sel]); }
              else if (e.key === 'Escape') { e.preventDefault(); e.stopPropagation(); onClose(); }
            }} />
          <kbd className="mt-3.5 hidden rounded border border-slate-200 bg-slate-50 px-1.5 text-[11px] text-slate-500 sm:block">Esc</kbd>
        </div>
        <p className="sr-only" role="status" aria-live="polite">{q.trim() ? `${items.length} result${items.length === 1 ? '' : 's'}` : ''}</p>
        <div ref={listRef} id="palette-list" aria-label="Commands" className="max-h-[56vh] overflow-auto py-1" role="listbox">
          {items.map((c, i) => {
            const header = c.group !== lastGroup ? (lastGroup = c.group) : null;
            return (
              <div key={c.id + i}>
                {header && <div role="presentation" className="px-4 pb-1 pt-2 text-[11px] font-semibold uppercase tracking-wide text-slate-500">{header}</div>}
                <button type="button" role="option" id={`palette-opt-${i}`} tabIndex={-1} aria-selected={i === sel} data-i={i}
                  aria-label={`${c.label}${keyHint(c) ? `, ${keyHint(c)}` : ''}, ${c.group}`} onMouseMove={() => setSel(i)} onClick={() => run(c)}
                  className={cx('flex w-full items-center gap-3 px-4 py-2 text-left text-sm transition-colors', i === sel ? 'bg-blue-50 text-blue-900' : 'text-slate-700')}>
                  <span aria-hidden className={cx('flex h-7 w-7 shrink-0 items-center justify-center rounded-lg', i === sel ? 'bg-blue-600 text-white' : 'bg-slate-100 text-slate-500')}>{c.icon}</span>
                  <span className="min-w-0 flex-1 truncate">{c.label}</span>
                  {c.hint && <span className="max-w-[45%] truncate text-xs text-slate-500">{c.hint}</span>}
                  {keyHint(c) && <kbd className="shrink-0 rounded border border-slate-200 bg-white px-1 font-sans text-[10px] text-slate-500">{keyHint(c)}</kbd>}
                  {i === sel && <ArrowRight className="h-3.5 w-3.5 text-blue-600" />}
                </button>
              </div>
            );
          })}
        </div>
        <div className="flex items-center gap-3 border-t border-slate-100 bg-slate-50 px-4 py-2 text-[11px] text-slate-500">
          <span><kbd className="font-sans">↑↓</kbd> move</span><span><kbd className="font-sans">Enter</kbd> run</span><span><kbd className="font-sans">Shift+Enter</kbd> new line</span>{shortcutLabel('palette') && <span className="ml-auto">{shortcutLabel('palette')} from anywhere</span>}
        </div>
      </div>
    </div>,
    document.body,
  );
}
