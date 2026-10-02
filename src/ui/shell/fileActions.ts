import { chartToPng, readerFor } from '../grid/SheetCharts';
import { dataForChart } from '../../engine/sheetChart';
import { checkDataQuietly, autopilot } from '../insights/Automation';
import { useStore } from '../../store/store';
import { createWorkbook } from '../../engine/workbook';
import { mergeImport } from '../../io/importer';
import { importFileInBackground } from '../../io/importAsync';
import { workbookFromFile, workbookToBlob } from '../../io/persist';
import { exportXlsx, exportCsv, downloadBlob } from '../../io/exporter';
import { sampleWorkbook } from '../../io/sample';
import { setMacrosEnabled } from '../../macros/runtime';
import { buildPowerBiProject } from '../../io/powerbi';
import { makeZip } from '../../io/zip';
import { PALETTE } from '../report/visualData';

export const SPREADSHEET_ACCEPT = '.xlsx,.xlsm,.xls,.ods,.csv,.tsv,.txt';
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

export async function openFile(file: File) {
  const s = useStore.getState();
  try {
    if (isWorkbookFile(file.name)) {
      const { wb, note } = await workbookFromFile(file);
      setMacrosEnabled(!wb.macros?.length);
      s.openWorkbook(wb, note);
      if (wb.macros?.length) s.toast('This workbook contains macros. They stay disabled until you choose to run one.', 'info');
      return;
    }
    if (/\.xlsm$/i.test(file.name)) s.toast('VBA macros in .xlsm files cannot run in a browser, but the data was imported. Recreate macros under Developer > Macros.', 'info');
    if (file.size > 2_000_000) s.toast(`Opening ${file.name}...`, 'info');
    const res = await importFileInBackground(file, s.wb.settings.dateOrder);
    const base = createWorkbook(file.name.replace(/\.[^.]+$/, ''));
    const wb = mergeImport(base, res, true);
    s.openWorkbook(wb);
    // self-formatting: tidy each imported sheet (empty rows on top, header, formats, widths)
    const tidied = wb.sheets.map(sh => useStore.getState().autoFormat(sh.id)).filter(c => c.length);
    if (tidied.length) useStore.setState({ undoStack: [] });   // a fresh import starts with a clean history
    const n = wb.tables.length;
    s.toast(`Opened ${file.name}: ${wb.sheets.length} sheet${wb.sheets.length > 1 ? 's' : ''}${n ? `, ${n} table${n > 1 ? 's' : ''} detected` : ''}.`, 'success', n ? { label: 'Autopilot: build dashboards', run: () => autopilot() } : undefined);
    res.warnings.forEach(w => s.toast(w, 'info'));
    setTimeout(checkDataQuietly, 400);
  } catch (e) {
    console.error(e);
    s.toast(`Couldn't open ${file.name}: ${(e as Error).message}`, 'error');
  }
}

export async function openAnyFile() {
  const f = await pickFile(ALL_ACCEPT);
  if (f) await openFile(f);
}

/** Add the sheets of a spreadsheet file to the current workbook. */
export async function importIntoWorkbook(file?: File) {
  const f = file ?? (await pickFile(SPREADSHEET_ACCEPT));
  if (!f) return;
  const s = useStore.getState();
  try {
    const res = await importFileInBackground(f, s.wb.settings.dateOrder);
    const before = s.wb.sheets.length;
    s.commit(`Import ${f.name}`, wb => mergeImport(wb, res, false));
    const added = useStore.getState().wb.sheets.slice(before);
    if (added[0]) s.setActiveSheet(added[0].id);
    s.toast(`Imported ${added.length} sheet${added.length > 1 ? 's' : ''} from ${f.name}.`, 'success');
  } catch (e) {
    s.toast(`Couldn't import ${f.name}: ${(e as Error).message}`, 'error');
  }
}

const safeName = (n: string) => n.replace(/[\\/:*?"<>|]+/g, '_').trim() || 'workbook';

export async function saveWorkbookFile() {
  const { wb, toast } = useStore.getState();
  const blob = await workbookToBlob(wb);
  const name = `${safeName(wb.name)}.meebi`;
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

export async function exportXlsxFile() {
  const { wb, engine, toast } = useStore.getState();
  try {
    toast('Preparing Excel file…', 'info');
    const blob = await exportXlsx(wb, engine, {
      chartImage: ch => {
        try { return chartToPng(ch, dataForChart(readerFor(wb, engine, ch.source.sheetId), ch), ch.w, ch.h); } catch { return null; }
      },
    });
    downloadBlob(blob, `${safeName(wb.name)}.xlsx`);
  } catch (e) {
    console.error(e);
    toast(`Excel export failed: ${(e as Error).message}`, 'error');
  }
}

/** Download the active dashboard and its data model as a Power BI project (.zip with a .pbip inside). */
export function exportPowerBiFile(reportId?: string) {
  const { wb, model, toast, activeReportId } = useStore.getState();
  const report = wb.reports.find(r => r.id === (reportId ?? activeReportId)) ?? wb.reports[0];
  if (!wb.tables.length) { toast('Make a table first (Insert → Table). Power BI needs at least one table of data.', 'error'); return; }
  if (!report) { toast('Build a dashboard first, then export it to Power BI.', 'error'); return; }
  try {
    const out = buildPowerBiProject(wb, model, report, PALETTE);
    downloadBlob(new Blob([makeZip(out.entries)], { type: 'application/zip' }), `${safeName(out.name)} (Power BI).zip`);
    toast(`Downloaded the Power BI project: ${out.tables} table${out.tables === 1 ? '' : 's'}, ${out.measures} measure${out.measures === 1 ? '' : 's'}, ${out.pages} page${out.pages === 1 ? '' : 's'}, ${out.visuals} visual${out.visuals === 1 ? '' : 's'}. Unzip it and open the .pbip file in Power BI Desktop (README.txt has the steps).`, 'success');
  } catch (e) {
    console.error(e);
    toast(`Power BI export failed: ${(e as Error).message}`, 'error');
  }
}

export function exportCsvFile() {
  const { wb, engine, activeSheetId } = useStore.getState();
  const sheet = wb.sheets.find(s => s.id === activeSheetId)!;
  const csv = exportCsv(sheet, engine);
  downloadBlob(new Blob(['﻿' + csv], { type: 'text/csv;charset=utf-8' }), `${safeName(wb.name)} - ${safeName(sheet.name)}.csv`);
}

export function openSample() {
  useStore.getState().openWorkbook(sampleWorkbook(), 'Sample workbook loaded. Explore the Sales sheet, the Data model, the pivot and the report.');
}
