import { applyImplicitIntersection } from '../../io/legacyFormulas';
import { chartToPng, readerFor } from '../grid/SheetCharts';
import { CHART_PALETTES } from '../grid/chartConfig';
import { dataForChart } from '../../engine/sheetChart';
import { checkDataQuietly, autopilot } from '../insights/Automation';
import { useStore } from '../../store/store';
import { useUi } from '../../store/ui';
import { createWorkbook } from '../../engine/workbook';
import { relationshipsToAdd, autoRelateSkipped } from '../../engine/autoRelate';
import { newId } from '../../engine/address';
import { mergeImport, type ImportResult } from '../../io/importer';
import { checkFormulas, withFormulaCheck, type CompatReport } from '../../io/compat';
import { openMessage, shortName, type OpenSummary } from './openSummary';
import { importFileInBackground, ImportCancelled } from '../../io/importAsync';
import { workbookFromFile, workbookToBlob, PasswordNeeded, loadLocal } from '../../io/persist';
import { externalData } from '../../io/backup';
import { exportXlsx, exportCsvReportAsync, downloadBlob, structToA1 } from '../../io/exporter';
import { exportXls } from '../../io/xlsxExtras';
import { desktop } from '../../desktop';
import { sampleWorkbook } from '../../io/sample';
import { markFromFile, activeContent, useTrust, syncTrust, contentFingerprint, importedActiveContent } from '../../security/trust';
import { askPassword, askConfirm } from '../ask';
import { rememberFilePassword } from '../../security/fileKeys';
import { useVault } from '../../security/vault';
import { buildPowerBiProjectAsync } from '../../io/powerbi';
import { makeZipAsync } from '../../io/zip';
import { PALETTE } from '../report/visualData';
import { objectSvg, slicerValues, timelinePeriods } from '../../engine/objects';
import { distinctValues } from '../../engine/query';
import { smartArtSvgParts } from '../../engine/smartart';
import { cameraPicture, cameraSvgParts } from '../../engine/camera';
import { displayText } from '../grid/geometry';
import { nextFrame, withLoading } from './Loading';
import type { SheetObject, Sheet, Workbook } from '../../engine/types';
import { isError } from '../../engine/types';

import { isBiFile, importBiFile, importBiFolder, zipIsPowerBi, NeedsProjectFolder } from '../../io/biImport';
import JSZip from 'jszip';
import { swapCurrency, defaultCurrencyCode } from '../../engine/currency';

export const BI_ACCEPT = '.pbix,.pbit,.pbip,.bim,.twb,.twbx';
/** Every spreadsheet and data file MeeBI reads: Excel (all versions, templates and add-ins), OpenDocument,
 *  Apple Numbers, Excel 2003 XML, text (CSV, TSV, space-padded PRN), SYLK, DIF, dBASE, Lotus and Quattro, HTML tables, Parquet. */
export const SHEET_EXTS = ['.xlsx', '.xlsm', '.xlsb', '.xls', '.xltx', '.xltm', '.xlt', '.xlam', '.xla', '.ods', '.ots', '.fods', '.numbers', '.xml', '.csv', '.tsv', '.txt', '.prn', '.dif', '.slk', '.sylk', '.dbf', '.wk1', '.wk2', '.wk3', '.wk4', '.wks', '.wq1', '.wq2', '.wb1', '.wb2', '.wb3', '.qpw', '.123', '.eth', '.htm', '.html', '.parquet'];
export const SPREADSHEET_ACCEPT = `${SHEET_EXTS.join(',')},${BI_ACCEPT},.zip`;
export const ALL_ACCEPT = `.meebi,.tank,.json,${SPREADSHEET_ACCEPT}`;

export function pickFile(accept: string): Promise<File | null> {
  return new Promise(resolve => {
    const input = document.createElement('input');
    input.type = 'file';
    input.accept = accept;
    input.onchange = () => resolve(input.files?.[0] ?? null);
    input.addEventListener('cancel', () => resolve(null));
    input.click();
  });
}

const isWorkbookFile = (name: string) => /\.(meebi|tank|json)$/i.test(name);

/** Parquet files and very large text files open as big tables: their rows stay in DuckDB. */
// about a million rows of a typical CSV
const BIG_FILE_BYTES = 80_000_000;
/** `asNew`: opened (a workbook of its own, named after the file), not added to the open workbook. */
function openInBigData(file: File, asNew: boolean): boolean {
  const parquet = /\.(parquet|pq)$/i.test(file.name);
  if (!parquet && !(file.size > BIG_FILE_BYTES && /\.(csv|tsv|txt)$/i.test(file.name))) return false;
  void import('../data/BigTableView').then(m => m.openBigTable(file, asNew || !useStore.getState().started)).then(t => { if (!t) useUi.getState().open('bigData', { files: [file] }); });
  return true;
}

/**
 * Read a .meebi file, asking for the password when it is encrypted (three tries).
 * Null when the person cancels.
 */
export async function readWorkbookFile(file: Blob & { name?: string }, known?: string): Promise<{ wb: Workbook; note?: string; encrypted?: boolean; password?: string } | null> {
  let password: string | undefined = known;
  for (let attempt = 0; ; attempt++) {
    try { const r = await workbookFromFile(file, password); return r.encrypted ? { ...r, password } : r; }
    catch (e) {
      if (!(e instanceof PasswordNeeded) || attempt >= 3) throw e;
      useUi.getState().setLoading(null);
      const wrong = e.wrong && !(attempt === 0 && known);
      const p = await askPassword(wrong ? 'Wrong password' : 'Encrypted workbook',
        wrong ? 'That password did not open the file (or the file was changed after it was saved). Try again.' : `${file.name ?? 'This workbook'} is encrypted. Enter its password to open it.`,
        { okLabel: 'Open' });
      if (p === null) return null;
      password = p;
    }
  }
}

/**
 * A spreadsheet file is unpacked whole into memory (an .xlsx is about ten times bigger unpacked).
 * When that is more than this device can comfortably give a tab, say so before trying: a CSV of the
 * same data opens as a big table, which never loads every row.
 */
export async function roomForWorkbook(file: File): Promise<boolean> {
  if (!/\.(xlsx|xlsm|xls|ods)$/i.test(file.name)) return true;
  const gb = (navigator as unknown as { deviceMemory?: number }).deviceMemory ?? (/Mobi|Android|iPhone|iPad/i.test(navigator.userAgent) ? 2 : 8);
  const unpacked = file.size * (/\.xls$/i.test(file.name) ? 3 : 10);
  if (unpacked < gb * 1e9 * 0.25) return true;
  return askConfirm('This file may be too big for this device', `${file.name} is ${(file.size / 1e6).toFixed(0)} MB, about ${(unpacked / 1e9).toFixed(1)} GB once unpacked. The browser may run out of memory and close the tab. For data this size, save the sheet as CSV in Excel and open the CSV: MeeBI then keeps it as a big table and queries it without loading every row.`, { okLabel: 'Try anyway' });
}

/** After another workbook replaced the open one: say where the previous one is, with a way back. */
const goBackTo = (previous: { id: string; name: string }) => () => { void loadLocal(previous.id).then(w => { if (w) useStore.getState().openWorkbook(w); }, (e: Error) => useStore.getState().toast(e.message, 'error')); };

/**
 * Say in one message what opening (or importing) a file did, with its buttons together, then check
 * the data quietly and add what that finds to the same message instead of raising another.
 */
function announceOpen(sum: OpenSummary, prev?: { id: string; name: string } | null, linkIds: string[] = []) {
  const act = {
    dashboards: () => { void autopilot(); },
    report: sum.report ? () => useUi.getState().open('importReport', { id: sum.report!.id }) : undefined,
    undoLinks: linkIds.length ? () => {
      const gone = new Set(linkIds);
      useStore.getState().commit('Remove guessed links', w => ({ ...w, relationships: w.relationships.filter(r => !gone.has(r.id)) }));
    } : undefined,
    tidy: () => useUi.getState().open('doctor'),
    goBack: prev ? goBackTo(prev) : undefined,
  };
  const m = openMessage({ ...sum, previous: prev?.name }, act);
  const id = useStore.getState().toast(m.msg, m.kind, m.actions);
  setTimeout(() => checkDataQuietly(n => {
    const more = openMessage({ ...sum, previous: prev?.name, dataIssues: n }, act);
    return useStore.getState().updateToast(id, more);
  }), 400);
}

/**
 * Opens a .meebi workbook (from this device or Google Drive). Resolves with what was opened, or
 * null when the person cancelled (a password prompt) or the open workbook could not be kept first.
 */
export async function openWorkbookFile(file: File, opts: { password?: string } = {}): Promise<{ wb: Workbook; encrypted?: boolean } | null> {
  const s = useStore.getState();
  const big = file.size > 1_000_000;
  if (big) { useUi.getState().setLoading({ title: `Opening ${file.name}`, done: 0.1, stage: 'Unpacking the workbook' }); await nextFrame(); }
  const opened = await readWorkbookFile(file, opts.password).finally(() => { if (big) useUi.getState().setLoading(null); });
  if (!opened) return null;
  const { wb, note } = opened;
  // code and connections that came with the file stay off until the person trusts it
  markFromFile(wb);
  const previous = s.started && s.wb.id !== wb.id ? { id: s.wb.id, name: s.wb.name } : null;
  if (previous && !(await savedFirst(previous.name, wb.name))) return null;
  s.openWorkbook(wb, note);
  const locked = !!activeContent(wb).length && useTrust.getState().restricted;
  if (previous) s.toast(`${locked ? 'Macros, code and web content in this workbook stay off until you trust it (see the bar at the top). ' : ''}"${previous.name}" is saved in Recents.`, 'info', { label: 'Go back', run: goBackTo(previous) }, 9000);
  else if (locked) s.toast('Macros, code and web content in this workbook stay off until you trust it (see the bar at the top).', 'info', undefined, 9000);
  // kept in this tab's memory so saving it again (to Drive, say) doesn't ask for the password each time
  if (opened.password) rememberFilePassword(useStore.getState().wb.id, opened.password);
  return { wb: useStore.getState().wb, encrypted: opened.encrypted };
}

/** Open a Power BI or Tableau workbook that was read already: save the open one first, then say what came across. */
async function openBiWorkbook(raw: Workbook, label: string) {
  const s = useStore.getState();
  const ui = useUi.getState();
  const wb = swapCurrency(raw, defaultCurrencyCode(raw.settings));
  markFromFile(wb);
  const previous = s.started ? { id: s.wb.id, name: s.wb.name } : null;
  if (previous && !(await savedFirst(previous.name, wb.name))) { ui.setLoading(null); return; }
  ui.setLoading({ title: `Opening ${label}`, done: 0.97, stage: 'Drawing the report' });
  await nextFrame();
  s.openWorkbook(wb);
  ui.setLoading(null);
  const pages = wb.reports[0]?.pages.length ?? 0;
  const report = wb.importReports?.[0];
  const missing = report?.items.filter(i => i.area === 'sources' && i.status === 'unsupported').flatMap(i => i.where ?? []) ?? [];
  const what = `${wb.tables.length} table${wb.tables.length === 1 ? '' : 's'}, ${wb.measures.length} measure${wb.measures.length === 1 ? '' : 's'}, ${wb.relationships.length} relationship${wb.relationships.length === 1 ? '' : 's'} and ${pages} report page${pages === 1 ? '' : 's'}`;
  const note = missing.length ? ` ${missing.length === wb.tables.length ? 'The data itself' : `The rows of ${missing.slice(0, 3).join(', ')}${missing.length > 3 ? ` and ${missing.length - 3} more` : ''}`} ${missing.length === 1 ? 'is' : 'are'} not stored in the file (see what was kept).` : '';
  const actions = [
    ...(report ? [{ label: 'See what was kept', run: () => useUi.getState().open('importReport', { id: report.id }) }] : []),
    ...(previous ? [{ label: 'Go back', run: goBackTo(previous) }] : []),
  ];
  s.toast(`Opened ${shortName(label)}: ${what}.${note}${previous ? ` "${shortName(previous.name, 28)}" is saved in Recents.` : ''}`, missing.length ? 'info' : 'success', actions);
  // the report opens on its first page, where the charts are
  const rep = useStore.getState().wb.reports[0];
  if (rep?.pages[0]?.visuals.length) useStore.setState({ view: 'report', activeReportId: rep.id, activePageId: rep.pages[0].id, selectedVisualId: undefined, crossFilter: undefined });
}

/** Pick a Power BI project folder (the one with the .pbip file and its .Report and .SemanticModel folders) and open it. */
export function openPowerBiFolder(): Promise<void> {
  return new Promise(resolve => {
    const input = document.createElement('input');
    input.type = 'file';
    (input as HTMLInputElement & { webkitdirectory: boolean }).webkitdirectory = true;
    input.multiple = true;
    input.onchange = () => {
      const list = [...(input.files ?? [])];
      if (!list.length) { resolve(); return; }
      void openFolderFiles(list.map(f => ({ path: (f as File & { webkitRelativePath?: string }).webkitRelativePath || f.name, file: f }))).then(resolve);
    };
    input.addEventListener('cancel', () => resolve());
    input.click();
  });
}

async function openFolderFiles(files: { path: string; file: File }[]) {
  const s = useStore.getState();
  const ui = useUi.getState();
  const label = files[0]?.path.split('/')[0] || 'the project folder';
  // a folder of plain spreadsheets (no Power BI project in it): open the first and add the rest
  if (!files.some(f => /(\.pbip|\.tmdl|model\.bim|DataModelSchema|report\.json|visual\.json)$/i.test(f.path))) {
    const sheets = files.filter(f => SHEET_EXTS.some(e => f.path.toLowerCase().endsWith(e)) || isBiFile(f.path));
    if (!sheets.length) { s.toast(`${label} has no Power BI project or spreadsheet in it.`, 'error'); return; }
    await openFile(sheets[0].file);
    for (const f of sheets.slice(1)) await importIntoWorkbook(f.file);
    return;
  }
  try {
    ui.setLoading({ title: `Opening ${label}`, done: 0.05, stage: `Reading ${files.length} files` });
    await nextFrame();
    const raw = await importBiFolder(files, (done, stage) => ui.setLoading({ title: `Opening ${label}`, done: done * 0.95, stage }));
    await openBiWorkbook(raw, label);
  } catch (e) {
    console.error(e);
    ui.setLoading(null);
    s.toast(`Couldn't open ${label}: ${(e as Error).message}`, 'error');
  }
}

/** Files of a folder dropped on the window (each with its path inside the folder). */
export async function droppedFolderFiles(items: DataTransferItemList): Promise<{ path: string; file: File }[] | null> {
  type Entry = { isFile: boolean; isDirectory: boolean; name: string; fullPath: string; file?: (ok: (f: File) => void, err: (e: unknown) => void) => void; createReader?: () => { readEntries: (ok: (e: Entry[]) => void, err: (e: unknown) => void) => void } };
  const roots: Entry[] = [];
  for (const it of [...items]) { const e = (it as DataTransferItem & { webkitGetAsEntry?: () => Entry | null }).webkitGetAsEntry?.(); if (e) roots.push(e); }
  if (!roots.some(r => r.isDirectory)) return null;
  const out: { path: string; file: File }[] = [];
  const walk = async (e: Entry): Promise<void> => {
    if (out.length > 5000) return;
    if (e.isFile && e.file) { const f = await new Promise<File>((ok, err) => e.file!(ok, err)); out.push({ path: e.fullPath.replace(/^\//, ''), file: f }); return; }
    if (e.isDirectory && e.createReader) {
      const reader = e.createReader();
      for (;;) {
        const batch = await new Promise<Entry[]>((ok, err) => reader.readEntries(ok, err));
        if (!batch.length) break;
        for (const c of batch) await walk(c);
      }
    }
  };
  for (const r of roots) await walk(r);
  return out;
}

/** Open a folder that was dropped on the window. */
export function openDroppedFolder(files: { path: string; file: File }[]) { return openFolderFiles(files); }

/** The one spreadsheet inside a zip file, if it holds exactly one (or the first of several). */
async function spreadsheetInZip(file: File): Promise<File | null> {
  try {
    const zip = await JSZip.loadAsync(await file.arrayBuffer());
    const inner = Object.values(zip.files).find(f => !f.dir && !/(^|\/)(__MACOSX|\.)/.test(f.name) && (SHEET_EXTS.some(e => f.name.toLowerCase().endsWith(e)) || /\.(pbix|pbit|meebi)$/i.test(f.name)));
    if (!inner) return null;
    return new File([await inner.async('uint8array') as BlobPart], inner.name.split('/').pop()!);
  } catch { return null; }
}

export async function openFile(file: File) {
  const s = useStore.getState();
  try {
    if (isWorkbookFile(file.name)) { await openWorkbookFile(file); return; }
    if (/\.zip$/i.test(file.name)) {
      // a Power BI project folder sent as a zip, or a spreadsheet zipped up
      if (await zipIsPowerBi(file)) {
        const ui = useUi.getState();
        ui.setLoading({ title: `Opening ${file.name}`, done: 0.1, stage: 'Reading the Power BI project' });
        await nextFrame();
        const raw = await importBiFile(new File([file], file.name.replace(/\.zip$/i, '.pbix')), (done, stage) => ui.setLoading({ title: `Opening ${file.name}`, done: done * 0.95, stage }));
        await openBiWorkbook({ ...raw, name: file.name.replace(/\.zip$/i, '') }, file.name);
        return;
      }
      const inner = await spreadsheetInZip(file);
      if (!inner) { s.toast(`${file.name} has no Power BI project or spreadsheet in it.`, 'error'); return; }
      await openFile(inner);
      return;
    }
    if (isBiFile(file.name)) {
      const ui = useUi.getState();
      ui.setLoading({ title: `Opening ${file.name}`, done: 0.05, stage: `Reading ${(file.size / 1e6).toFixed(1)} MB` });
      await nextFrame();
      let raw: Workbook;
      try { raw = await importBiFile(file, (done, stage) => ui.setLoading({ title: `Opening ${file.name}`, done: done * 0.95, stage })); }
      catch (e) {
        if (!(e instanceof NeedsProjectFolder)) throw e;
        ui.setLoading(null);
        s.toast(e.message, 'info', { label: 'Choose the project folder', run: () => { void openPowerBiFolder(); } }, 20_000);
        return;
      }
      await openBiWorkbook(raw, file.name);
      return;
    }
    if (openInBigData(file, true)) return;
    if (!(await roomForWorkbook(file))) return;
    // a file that takes more than a moment gets the loading screen, with how far along it is
    const ui = useUi.getState();
    const big = file.size > 300_000;
    // reading can be cancelled; once the sheets are being set up it finishes (that part is quick)
    const stop = new AbortController();
    if (big) { ui.setLoading({ title: `Opening ${file.name}`, done: 0, stage: `Reading ${(file.size / 1e6).toFixed(1)} MB`, cancel: () => stop.abort() }); await nextFrame(); }
    let res: ImportResult;
    try { res = await importFileInBackground(file, s.wb.settings.dateOrder, (done, stage) => { if (big) ui.setLoading({ done: done * 0.9, stage }); }, stop.signal); }
    catch (e) {
      if (!(e instanceof ImportCancelled)) throw e;
      ui.setLoading(null);
      s.toast(`Stopped opening ${file.name}. Nothing was changed.`, 'info');
      return;
    }
    if (big) useUi.setState(st => (st.loading ? { loading: { ...st.loading, cancel: undefined } } : {}));
    if (big) { ui.setLoading({ done: 0.92, stage: `Setting up ${res.sheets.length > 1 ? `${res.sheets.length} sheets` : 'the sheet'}` }); await nextFrame(); }
    const base = createWorkbook(file.name.replace(/\.[^.]+$/, ''));
    const wb = mergeImport(base, res, true);
    // an Excel or CSV file can carry web pictures (=IMAGE) and links too: they wait until it is trusted
    markFromFile(wb);
    const previous = s.started ? { id: s.wb.id, name: s.wb.name } : null;
    // the open workbook is written to this device first, so opening a file never loses it
    if (previous && !(await savedFirst(previous.name, wb.name))) return;
    s.openWorkbook(wb);
    if (big) { ui.setLoading({ done: 0.97, stage: 'Tidying headings, formats and widths' }); await nextFrame(); }
    // self-formatting: tidy each imported sheet (empty rows on top, header, formats, widths)
    const tidied = wb.sheets.filter(sh => !sh.protected && !wb.pivots.some(p => p.place?.sheetId === sh.id)).map(sh => useStore.getState().autoFormat(sh.id)).filter(c => c.length);
    // tables on different sheets that share a key (a bank list and the loans that name the bank) are linked
    const links = relationshipsToAdd(useStore.getState().model);
    if (tidied.length) useStore.setState({ undoStack: [] });   // a fresh import starts with a clean history
    // the links are a guess from the data, so they stay one Undo away
    const linked = links.map(r => ({ ...r, id: newId('rel') }));
    if (linked.length) useStore.getState().commit('Link tables', w => ({ ...w, relationships: [...w.relationships, ...linked] }));
    if (big) { ui.setLoading({ done: 1, stage: 'Ready' }); await nextFrame(); ui.setLoading(null); }
    const done = finishReport(res);
    // the tables are read for Ask in the background, a table at a time, so the first question is quick
    void warmAsk();
    announceOpen({
      file: file.name, sheets: wb.sheets.length, tables: wb.tables.length, links: linked.length,
      linksSkipped: !linked.length && !!autoRelateSkipped(useStore.getState().model), ...done,
    }, previous, linked.map(r => r.id));
  } catch (e) {
    console.error(e);
    useUi.getState().setLoading(null);
    s.toast(`Couldn't open ${file.name}: ${(e as Error).message}`, 'error');
  }
}

/** Read the open workbook for Ask while the page is idle (a big file's first question no longer waits for it). */
async function warmAsk(): Promise<void> {
  try {
    const [{ warmUp }, { phrasesFor }] = await Promise.all([import('../../engine/understand'), import('../../engine/assistant/read')]);
    const model = useStore.getState().model;
    await warmUp(model, () => { try { phrasesFor(model); } catch { /* worked out when asked */ } });
  } catch { /* Ask reads the tables when asked */ }
}

/**
 * Check the imported formulas against the values Excel saved and store the finished report on the
 * workbook. Returns the report (or the notes from reading a file that has none) for the one
 * message that says what opened.
 */
function finishReport(res: ImportResult): { report?: CompatReport; notes?: string[] } {
  if (res.plainRangeFormulas?.length) {
    try {
      const st = useStore.getState();
      const { wb, changed } = applyImplicitIntersection(st.wb, st.engine, res.plainRangeFormulas);
      if (changed) st.commitSystem('Older Excel formulas', () => wb);
    } catch (e) { console.error(e); }
  }
  const s = useStore.getState();
  let report = s.wb.importReports?.find(r => r.id === res.report?.id);
  if (!report) return { notes: res.warnings };
  if (res.savedResults?.length) {
    try {
      report = withFormulaCheck(report, checkFormulas(s.wb, s.engine, res.savedResults, res.savedResultCount));
      const done = report;
      s.commitQuiet('Import report', w => ({ ...w, importReports: (w.importReports ?? []).map(r => (r.id === done.id ? done : r)) }));
    } catch (e) { console.error(e); }
  }
  return { report };
}

export async function openAnyFile() {
  const f = await pickFile(ALL_ACCEPT);
  if (f) await openFile(f);
}

/** Add the sheets of a spreadsheet file to the current workbook. */
export async function importIntoWorkbook(file?: File) {
  const f = file ?? (await pickFile(SPREADSHEET_ACCEPT));
  if (!f) return;
  // a Power BI or Tableau file is a whole model with its report: it opens as a workbook of its own
  if (isBiFile(f.name) || /\.zip$/i.test(f.name)) { await openFile(f); return; }
  if (openInBigData(f, false)) return;
  if (!(await roomForWorkbook(f))) return;
  const s = useStore.getState();
  const ui = useUi.getState();
  const big = f.size > 300_000;
  try {
    if (big) { ui.setLoading({ title: `Importing ${f.name}`, done: 0, stage: `Reading ${(f.size / 1e6).toFixed(1)} MB` }); await nextFrame(); }
    const res = await importFileInBackground(f, s.wb.settings.dateOrder, (done, stage) => { if (big) ui.setLoading({ done: done * 0.95, stage }); });
    if (big) { ui.setLoading({ done: 0.97, stage: 'Adding the sheets' }); await nextFrame(); }
    const before = s.wb.sheets.length;
    const fpBefore = contentFingerprint(s.wb);
    s.commit(`Import ${f.name}`, wb => mergeImport(wb, res, false));
    const added = useStore.getState().wb.sheets.slice(before);
    // anything active the file brought (Python cells, code studio scripts, web pictures) waits for
    // trust, as it would when the file is opened by itself: the workbook's earlier trust doesn't cover it
    const needsTrust = importedActiveContent(fpBefore, useStore.getState().wb);
    if (needsTrust) {
      const now = useStore.getState().wb;
      markFromFile(now);
      syncTrust(now);
    }
    if (added[0]) s.setActiveSheet(added[0].id);
    ui.setLoading(null);
    announceOpen({ file: f.name, how: 'import', sheets: added.length, needsTrust, ...finishReport(res) });
  } catch (e) {
    ui.setLoading(null);
    s.toast(`Couldn't import ${f.name}: ${(e as Error).message}`, 'error');
  }
}

/** Save the open workbook before another replaces it; false (with the reason shown) when that save failed. */
async function savedFirst(open: string, next: string): Promise<boolean> {
  try { await useStore.getState().flushSave(); return true; }
  catch (e) {
    useStore.getState().toast(`${next} was not opened: ${(e as Error).message} Opening it now would replace ${open} and lose them. Export ${open} (File > Save a copy) or free some storage, then try again.`, 'error');
    return false;
  }
}

const safeName = (n: string) => n.replace(/[\\/:*?"<>|]+/g, '_').trim() || 'workbook';

/** Save the workbook as a .meebi file. `encrypt`: ask for a password and encrypt the file with it. */
export async function saveWorkbookFile(opts: { encrypt?: boolean } = {}) {
  const { wb, toast } = useStore.getState();
  let password: string | undefined;
  if (opts.encrypt) {
    const p = await askPassword('Save with a password', `The file is encrypted with AES-256. Anyone opening it needs this password, and MeeBI cannot recover the file if the password is lost. ${useVault.getState().status === 'off' || useVault.getState().status === 'unknown' ? 'The copy autosaved on this device is not encrypted (turn on device encryption in Trust & security).' : 'The copy autosaved on this device is encrypted by device encryption.'}`, { confirm: true, okLabel: 'Save' });
    if (p === null) return;
    password = p;
    rememberFilePassword(wb.id, p);
  }
  const blob = await withLoading('Saving a copy', password ? 'Encrypting the workbook' : 'Packing the workbook', () => workbookToBlob(wb, password));
  const name = `${safeName(wb.name)}.meebi`;
  // the file holds a big table's preview and edits, not its full rows: say so before it is moved elsewhere
  const outside = externalData(wb);
  if (outside.length) toast(`This .meebi file keeps the preview and edits of ${outside.length} big table${outside.length === 1 ? '' : 's'}, not their full rows (${outside.slice(0, 2).join('; ')}${outside.length > 2 ? '; …' : ''}). On another device, open those files again from their sheets.`, 'info', undefined, 15_000);
  const app = desktop();
  if (app) {
    try {
      const where = await app.saveFile(blob, name);
      if (where) toast(`Saved ${where.split(/[\\/]/).pop()}.`, 'success');
    } catch (e) { toast(`Couldn't save: ${(e as Error).message ?? e}`, 'error'); }
    return;
  }
  const picker = (window as unknown as { showSaveFilePicker?: (o: unknown) => Promise<{ createWritable(): Promise<{ write(b: Blob): Promise<void>; close(): Promise<void> }> }> }).showSaveFilePicker;
  if (picker) {
    try {
      const handle = await picker({ suggestedName: name, types: [{ description: 'MeeBI workbook', accept: { 'application/octet-stream': ['.meebi'] } }] });
      const w = await handle.createWritable();
      await w.write(blob);
      await w.close();
      toast(`Saved ${name}.`, 'success');
      return;
    } catch (e) {
      if ((e as Error).name === 'AbortError') return;
    }
  }
  downloadBlob(blob, name);
  toast(`Downloaded ${name}. Open it later with File > Open.`, 'success');
}

/** What a big table (held in the query engine) keeps out of a file made from the sheets. */
export function bigTableGaps(wb: { tables: { name: string; big?: { rows: number } }[]; sheets: unknown[] }, rowsOnSheet: (name: string) => number): string[] {
  return wb.tables.filter(t => t.big && t.big.rows > rowsOnSheet(t.name)).map(t => `${t.name} has ${t.big!.rows.toLocaleString('en-US')} rows; the file gets the ${rowsOnSheet(t.name).toLocaleString('en-US')} on its sheet${t.big!.rows > 1_048_575 ? ' (Excel holds at most 1,048,576 rows a sheet)' : ''}. Export the table itself as CSV or Parquet for every row.`);
}

/** Before saving to a format that keeps less (.xls, .ods): say what will be lost and ask. */
async function confirmLosses(format: string): Promise<boolean> {
  const { wb } = useStore.getState();
  const charts = wb.sheets.reduce((n, sh) => n + (sh.charts?.length ?? 0), 0);
  const conds = wb.sheets.reduce((n, sh) => n + (sh.condFormats?.length ?? 0), 0);
  const lost = [
    charts && `${charts} chart${charts === 1 ? '' : 's'}`,
    wb.pivots.length && `${wb.pivots.length} pivot table${wb.pivots.length === 1 ? '' : 's'} (kept as values)`,
    conds && `${conds} conditional format${conds === 1 ? '' : 's'}`,
    wb.reports.length && `${wb.reports.length} report page${wb.reports.length === 1 ? '' : 's'}`,
  ].filter(Boolean) as string[];
  if (!lost.length) return true;
  const { askConfirm } = await import('../ask');
  return askConfirm(`Save as ${format}?`, `${format} cannot hold ${lost.join(', ')}. The file gets values and simple formulas only. Save as .xlsx to keep everything.`, { okLabel: `Save as ${format}` });
}

export async function exportXlsxFile() {
  const { wb, engine, toast } = useStore.getState();
  // a big table puts only its preview rows in the file: ask before, not after
  const preRows = (name: string) => { const t = wb.tables.find(x => x.name === name); return t ? Math.max(0, t.endRow - t.headerRow) : 0; };
  const gaps = bigTableGaps(wb, preRows);
  if (gaps.length) {
    const { askConfirm } = await import('../ask');
    if (!(await askConfirm('Export only part of the big tables?', `${gaps.join(' ')} The rest of the workbook is exported in full.`, { okLabel: 'Export anyway' }))) return;
  }
  const ext = wb.vbaProject ? 'xlsm' : 'xlsx';
  try {
    const report: { cutCells: number; pastExcel?: number } = { cutCells: 0 };
    const blob = await withLoading(`Exporting to Excel (.${ext})`, `Writing ${wb.sheets.length} sheet${wb.sheets.length === 1 ? '' : 's'}, charts and formats`, () => exportXlsx(wb, engine, {
      report,
      pause: yieldToPage,
      chartImage: ch => {
        try { return chartToPng(ch, dataForChart(readerFor(wb, engine, ch.source.sheetId), ch), ch.w, ch.h); } catch { return null; }
      },
      chartColors: ch => (CHART_PALETTES[ch.palette ?? 0] ?? CHART_PALETTES[0]).colors,
      objectImage: (o, sheet) => objectToPng(o, sheet),
    }));
    downloadBlob(blob, `${safeName(wb.name)}.${ext}`);
    toast(`Downloaded ${safeName(wb.name)}.${ext}.`, 'success');
    const notes = [
      report.pastExcel ? `${report.pastExcel.toLocaleString('en-US')} cell${report.pastExcel === 1 ? ' is' : 's are'} past Excel's last row (1,048,576) or column (XFD) and ${report.pastExcel === 1 ? 'was' : 'were'} left out. Save as .meebi to keep them.` : '',
      report.cutCells ? `${report.cutCells} cell${report.cutCells === 1 ? ' was' : 's were'} longer than Excel's 32,767 characters and ${report.cutCells === 1 ? 'was' : 'were'} cut to fit.` : '',
    ].filter(Boolean);
    if (notes.length) toast(notes.join(' '), 'info', undefined, 12_000);
    await tellExportNotes(wb, 'xlsx');
  } catch (e) {
    exportFailed('Excel', e);
  }
}

/** What the exported file can't hold, said once the download started (see io/exportCheck.ts). */
async function tellExportNotes(wb: Workbook, target: import('../../io/exportCheck').ExportTarget) {
  const { exportNotes, exportNotesSummary } = await import('../../io/exportCheck');
  const notes = exportNotes(wb, target);
  if (!notes.length) return;
  useStore.getState().toast(exportNotesSummary(notes, target), 'info', {
    label: 'Details',
    run: () => { void import('../ask').then(m => m.askConfirm('What this file does not carry', notes.map(n => `${n.label}${n.count ? ` (${n.count.toLocaleString('en-US')})` : ''}: ${n.detail}${n.where?.length ? ` For example ${n.where.join(', ')}.` : ''}`).join('\n\n'), { okLabel: 'OK' })); },
  }, 15_000);
}

/** An export that failed: what happened, that nothing was downloaded, and that the work is safe. */
function exportFailed(what: string, e: unknown) {
  console.error(e);
  const msg = (e as Error)?.message ?? String(e);
  const space = (e as Error)?.name === 'QuotaExceededError' || /out of memory|allocation failed|array buffer allocation/i.test(msg);
  useStore.getState().toast(`${what} export failed: ${msg}. No file was downloaded; your workbook is unchanged.${space ? ' The workbook may be too large to export in this browser: close other tabs, or save as .meebi instead.' : ' Try again, or save as .meebi to keep everything.'}`, 'error', { label: 'Save as .meebi', run: () => { void saveWorkbookFile(); } }, 15_000);
}

/** Excel 97-2003 (.xls): values, formulas, number formats, merges and widths. */
export async function exportXlsFile() {
  if (!(await confirmLosses('.xls'))) return;
  const { wb, engine, toast } = useStore.getState();
  // the .xls writer is slow (about a second per 20,000 cells): say so on a big workbook, and point to .xlsx
  const cells = wb.sheets.reduce((n, sh) => n + Math.min(sh.rows.length, 65_536) * Math.min(256, sh.rows.reduce((m, r) => Math.max(m, r?.length ?? 0), 0)), 0);
  if (cells > 400_000) {
    const mins = Math.max(1, Math.round(cells / 20_000 / 60));
    const { askConfirm } = await import('../ask');
    if (!(await askConfirm('This will take a while', `This workbook has about ${cells.toLocaleString('en-US')} cells. The old Excel 97-2003 format is slow to write: expect about ${mins} minute${mins === 1 ? '' : 's'}. You can keep using MeeBI while it works. Excel (.xlsx) is much faster and keeps more.`, { okLabel: 'Write .xls anyway' }))) return;
  }
  try {
    const bytes = await withLoading('Exporting to Excel 97-2003 (.xls)', `Writing ${wb.sheets.length} sheet${wb.sheets.length === 1 ? '' : 's'}`, () => exportXls(wb, (sh, r, c) => { const v = engine.getValue(sh.id, r, c); return isError(v) ? v.code : v; }, (sh, r, c, raw) => structToA1(raw, wb, engine, sh, r, c), yieldToPage));
    downloadBlob(new Blob([bytes as Uint8Array<ArrayBuffer>], { type: 'application/vnd.ms-excel' }), `${safeName(wb.name)}.xls`);
    toast('Saved as .xls. Charts, colours and other formatting need .xlsx.', 'info');
  } catch (e) {
    exportFailed('.xls', e);
  }
}

/** OpenDocument spreadsheet (.ods) for LibreOffice and others: values, simple formulas, basic styles, every sheet. */
export async function exportOdsFile() {
  if (!(await confirmLosses('.ods'))) return;
  const { wb, engine, toast } = useStore.getState();
  try {
    const stats: import('../../io/ods').OdsStats = { sheets: 0, cells: 0, formulas: 0, valuesOnly: 0 };
    const bytes = await withLoading('Exporting to OpenDocument (.ods)', `Writing ${wb.sheets.length} sheet${wb.sheets.length === 1 ? '' : 's'}`, async () => {
      const { exportOdsAsync } = await import('../../io/ods');
      return exportOdsAsync(wb, {
        valueOf: (sh, r, c) => { const v = engine.getValue(sh.id, r, c); return isError(v) ? v.code : v; },
        formulaOf: (sh, r, c, raw) => structToA1(raw, wb, engine, sh, r, c),
      }, stats, yieldToPage);
    });
    downloadBlob(new Blob([bytes], { type: 'application/vnd.oasis.opendocument.spreadsheet' }), `${safeName(wb.name)}.ods`);
    toast(stats.valuesOnly
      ? `Saved as .ods. ${stats.valuesOnly} formula${stats.valuesOnly === 1 ? '' : 's'} that only MeeBI or Excel understand went in as their values; charts and pivots need .xlsx.`
      : 'Saved as .ods (OpenDocument). Charts, pivots and conditional formats need .xlsx.', 'success');
    if (stats.pastEnd) toast(`${stats.pastEnd.toLocaleString('en-US')} cell${stats.pastEnd === 1 ? ' is' : 's are'} past row 1,048,576 or column XFD, which .ods files can't hold, and ${stats.pastEnd === 1 ? 'was' : 'were'} left out. Save as .meebi to keep them.`, 'info', undefined, 12_000);
    await tellExportNotes(wb, 'ods');
  } catch (e) {
    exportFailed('.ods', e);
  }
}

/** Draw a shape, text box, WordArt, slicer or timeline as a PNG (2x for sharpness), for the .xlsx file. */
async function objectToPng(o: SheetObject, sheet: Sheet): Promise<string | null> {
  if (o.kind === 'picture') return pictureToPng(o);
  const { engine } = useStore.getState();
  const value = (r: number, c: number) => engine.getValue(sheet.id, r, c);
  const text = (r: number, c: number) => displayText(sheet, r, c, value(r, c));
  const pv = o.pivot ? useStore.getState().wb.pivots.find(p => p.id === o.pivot) : undefined;
  const items = pv && o.field
    ? distinctValues(useStore.getState().model, { table: pv.tableId, column: o.field }).map(k => k.label)
    : o.range && o.col !== undefined
    ? o.kind === 'slicer' ? slicerValues(o.range, o.col, text) : o.kind === 'timeline' ? timelinePeriods(o.range, o.col, value, text, 'months').map(p => p.label) : []
    : [];
  let body = '';
  if (o.kind === 'smartart') body = smartArtSvgParts(o.layout ?? 'list', o.text ?? '', o.w, o.h, o);
  if (o.kind === 'camera' && o.range) {
    const src = useStore.getState().wb.sheets.find(x => x.id === o.source) ?? sheet;
    const v = (r: number, c: number) => engine.getValue(src.id, r, c);
    body = cameraSvgParts(cameraPicture(src, o.range, v, (r, c) => displayText(src, r, c, v(r, c))), o.w, o.h, src.showGridlines !== false);
  }
  const svg = objectSvg(o, items, body);
  return drawToPng('data:image/svg+xml;charset=utf-8,' + encodeURIComponent(svg), o.w, o.h);
}

/** Pictures Excel cannot hold as they are (SVG, WebP, BMP) are redrawn as PNG. */
function pictureToPng(o: SheetObject): Promise<string | null> {
  return o.src ? drawToPng(o.src, o.w, o.h) : Promise.resolve(null);
}

function drawToPng(src: string, w: number, h: number): Promise<string | null> {
  return new Promise(resolve => {
    const img = new Image();
    img.onload = () => {
      try {
        const canvas = document.createElement('canvas');
        canvas.width = Math.max(1, Math.round(w * 2)); canvas.height = Math.max(1, Math.round(h * 2));
        const ctx = canvas.getContext('2d');
        if (!ctx) return resolve(null);
        ctx.scale(2, 2);
        ctx.drawImage(img, 0, 0, w, h);
        resolve(canvas.toDataURL('image/png'));
      } catch { resolve(null); }
    };
    img.onerror = () => resolve(null);
    img.src = src;
  });
}

/** Give the page a turn: a message-channel tick, which (unlike a timer) a background tab doesn't slow down. */
export function yieldToPage(): Promise<void> {
  if (typeof MessageChannel === 'undefined') return new Promise(r => setTimeout(r, 0));
  return new Promise(r => { const ch = new MessageChannel(); ch.port1.onmessage = () => { ch.port1.close(); r(); }; ch.port2.postMessage(0); });
}

/** Raw deflate in a worker (fflate), falling back to the page's thread where workers aren't allowed. */
async function deflateOffThread(bytes: Uint8Array): Promise<Uint8Array> {
  const { deflate, deflateSync } = await import('fflate');
  if (typeof Worker === 'undefined') return deflateSync(bytes, { level: 6 });
  try {
    return await new Promise<Uint8Array>((resolve, reject) => deflate(bytes, { level: 6 }, (err, out) => (err ? reject(err) : resolve(out))));
  } catch {
    return deflateSync(bytes, { level: 6 });
  }
}

/** The parts of a Power BI export that make the one-file template (.pbit), and the rest: the project folder (.pbip). */
const TEMPLATE_PARTS = new Set(['[Content_Types].xml', 'Version', 'Settings', 'Metadata', 'DiagramLayout', 'DataModelSchema', 'Report/Layout']);
const TEMPLATE_TYPES = `<?xml version="1.0" encoding="utf-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="json" ContentType="" /><Override PartName="/Version" ContentType="" /><Override PartName="/DataModelSchema" ContentType="" /><Override PartName="/DiagramLayout" ContentType="" /><Override PartName="/Report/Layout" ContentType="" /><Override PartName="/Settings" ContentType="" /><Override PartName="/Metadata" ContentType="" /></Types>`;

/**
 * Download the active dashboard and its data model for Power BI Desktop.
 * `template` (the default): one .pbit file. Desktop opens it with a double-click and loads the data
 * from the Power Query steps inside it; File > Save then keeps it as a .pbix.
 * `project`: the documented Power BI project folder (.pbip, TMDL and PBIR), zipped, for Git and Fabric.
 */
export async function exportPowerBiFile(reportId?: string, kind: 'template' | 'project' = 'template'): Promise<void> {
  const { wb, model, toast, activeReportId } = useStore.getState();
  // with no dashboard yet, the model, measures and saved code still go over, with one empty page
  const report = wb.reports.find(r => r.id === (reportId ?? activeReportId)) ?? wb.reports[0] ?? { id: 'export', name: 'Report', pages: [{ id: 'page1', name: 'Page 1', visuals: [], filters: [] }] };
  if (!wb.tables.length) { toast('Make a table first (Insert > Table). Power BI needs at least one table of data.', 'error'); return; }
  // a table kept in big-data mode carries only the rows on its sheet: say so before, as for Excel
  const gaps = bigTableGaps(wb, name => { const t = wb.tables.find(x => x.name === name); return t ? Math.max(0, t.endRow - t.headerRow) : 0; });
  if (gaps.length) {
    const { askConfirm } = await import('../ask');
    if (!(await askConfirm('Export only part of the big tables?', `${gaps.map(g => g.replace(/ \(Excel holds[^)]*\)/, '')).join(' ')} The rest goes to Power BI in full.`, { okLabel: 'Export anyway' }))) return;
  }
  const label = kind === 'project' ? 'Exporting the Power BI project (.pbip)' : 'Exporting to Power BI Desktop (.pbit)';
  const pageCount = report.pages.length;
  try {
    const { out, zip } = await withLoading(label, `Building the data model: ${wb.tables.length} table${wb.tables.length === 1 ? '' : 's'}, ${wb.measures.length} measure${wb.measures.length === 1 ? '' : 's'}`, async step => {
      // the rows are packed a block at a time, the compression runs in a worker, and the page gets a
      // turn between blocks: a big model no longer freezes the tab ("Page unresponsive")
      const rows = wb.tables.reduce((n, t) => n + Math.max(0, t.endRow - t.headerRow), 0);
      await step(0.1, `Packing ${rows.toLocaleString('en-US')} row${rows === 1 ? '' : 's'} of data`);
      let shown = 0;
      const pause = async (done?: number) => {
        // the bar moves with the rows packed (10% to 70%), a few times a second at most
        if (done !== undefined && done - shown > 0.02) { shown = done; useUi.getState().setLoading({ done: 0.1 + 0.6 * done, stage: `Packing ${rows.toLocaleString('en-US')} row${rows === 1 ? '' : 's'} of data (${Math.round(done * 100)}%)` }); }
        await yieldToPage();
      };
      const out = await buildPowerBiProjectAsync(wb, model, report, report.theme?.dataColors ?? PALETTE, kind, pause, deflateOffThread);
      await step(0.7, `Packing ${pageCount} page${pageCount === 1 ? '' : 's'} and ${out.visuals} visual${out.visuals === 1 ? '' : 's'} into the file`);
      const parts = kind === 'project'
        ? out.entries.filter(e => !TEMPLATE_PARTS.has(e.path))
        : out.entries.filter(e => TEMPLATE_PARTS.has(e.path)).map(e => (e.path === '[Content_Types].xml' ? { ...e, data: TEMPLATE_TYPES } : e));
      const zip = await makeZipAsync(parts);
      await step(0.95, 'Starting the download');
      return { out, zip };
    });
    const name = safeName(out.name);
    const what = `${out.tables} table${out.tables === 1 ? '' : 's'}, ${out.measures} measure${out.measures === 1 ? '' : 's'}, ${out.pages} page${out.pages === 1 ? '' : 's'}, ${out.visuals} visual${out.visuals === 1 ? '' : 's'}`;
    if (kind === 'project') {
      downloadBlob(new Blob([zip], { type: 'application/zip' }), `${name} (Power BI project).zip`);
      const code = wb.codeScripts?.length ?? 0;
      toast(`Downloaded the Power BI project: ${what}${code ? `, ${code} saved script${code === 1 ? '' : 's'}` : ''}. Unzip it and open ${name}.pbip in Power BI Desktop.`, 'success', undefined, 9000);
      return;
    }
    downloadBlob(new Blob([zip], { type: 'application/octet-stream' }), `${name}.pbit`);
    const csv = out.csvTables.length ? ` ${out.csvTables.join(', ')} ${out.csvTables.length === 1 ? 'is' : 'are'} too big to fit inside: use the project folder for ${out.csvTables.length === 1 ? 'it' : 'them'}.` : '';
    toast(`Downloaded ${name}.pbit: ${what}. Double-click it to open in Power BI Desktop; the data loads on open, and File > Save keeps it as a .pbix.${csv}`, 'success', { label: 'Project folder (.pbip)', run: () => exportPowerBiFile(reportId, 'project') }, 12_000);
    await tellExportNotes(wb, 'pbit');
  } catch (e) {
    exportFailed('Power BI', e);
  }
}

export async function exportCsvFile() {
  const { wb, engine, activeSheetId } = useStore.getState();
  const sheet = wb.sheets.find(s => s.id === activeSheetId)!;
  let out: Awaited<ReturnType<typeof exportCsvReportAsync>>;
  try { out = await withLoading('Exporting sheet as CSV', `Writing "${sheet.name}"`, () => exportCsvReportAsync(sheet, engine, yieldToPage)); } catch (e) { useStore.getState().toast(`CSV export failed: ${(e as Error).message}`, 'error', undefined, 12_000); return; }
  const { parts, guarded, skipped } = out;
  if (skipped) useStore.getState().toast(`${skipped.toLocaleString()} hidden or filtered-out row${skipped === 1 ? ' was' : 's were'} left out of the CSV, as on screen. Show all rows first to export everything.`, 'info', undefined, 9000);
  downloadBlob(new Blob(['﻿', ...parts.flatMap((p, i) => (i ? ['\r\n', p] : [p]))], { type: 'text/csv;charset=utf-8' }), `${safeName(wb.name)} - ${safeName(sheet.name)}.csv`);
  if (guarded) useStore.getState().toast(`${guarded.toLocaleString()} cell${guarded === 1 ? '' : 's'} starting with = + - or @ got a leading ' so Excel and other apps show ${guarded === 1 ? 'it' : 'them'} as text instead of running ${guarded === 1 ? 'it' : 'them'} as a formula.`, 'info', { label: 'Change', run: () => useUi.getState().open('security') }, 9000);
}

export function openSample() {
  useStore.getState().openWorkbook(sampleWorkbook(), 'Sample workbook loaded. Explore the Sales sheet, the Data model, the pivot and the report.');
}
