// Exports an automation makes: the workbook as Excel, the active sheet as CSV, or the active
// sheet as a PDF table. In the desktop app they go straight into the folder the automation names;
// on the website (or with no folder) they download like any other export.

import { useStore } from '../../store/store';
import { exportXlsx, exportCsv, downloadBlob } from '../../io/exporter';
import { buildPdf, type PdfImage } from '../../io/pdf';
import { usedExtent } from '../../engine/workbook';
import { displayText } from '../grid/geometry';
import { desktop } from '../../desktop';
import type { Sheet } from '../../engine/types';

const safe = (n: string) => n.replace(/[\\/:*?"<>|]+/g, '_').trim() || 'workbook';
const pad = (n: number) => String(n).padStart(2, '0');
/** Today as dd-mm-yyyy, so a folder of exports sorts by name and never overwrites yesterday's. */
const stamp = () => { const d = new Date(); return `${pad(d.getDate())}-${pad(d.getMonth() + 1)}-${d.getFullYear()}`; };

/** The active sheet's used range drawn as a plain table, a page picture per 40 rows. */
async function sheetPages(sheet: Sheet): Promise<PdfImage[]> {
  const { engine } = useStore.getState();
  const ext = usedExtent(sheet);
  const cols = Math.min(ext.cols, 30);
  const text = (r: number, c: number) => displayText(sheet, r, c, engine.getValue(sheet.id, r, c));
  const font = '13px "Segoe UI", Arial, sans-serif';
  const probe = document.createElement('canvas').getContext('2d')!;
  probe.font = font;
  const widths = Array.from({ length: cols }, (_, c) => {
    let w = 40;
    for (let r = 0; r < Math.min(ext.rows, 400); r++) w = Math.max(w, probe.measureText(text(r, c)).width + 16);
    return Math.min(w, 260);
  });
  const total = widths.reduce((a, b) => a + b, 0) + 2;
  const rowH = 22, perPage = 40;
  const pages: PdfImage[] = [];
  for (let start = 0; start < Math.max(1, ext.rows); start += perPage) {
    const n = Math.min(perPage, ext.rows - start);
    const canvas = document.createElement('canvas');
    canvas.width = Math.ceil(total * 2); canvas.height = Math.ceil((n * rowH + 2) * 2);
    const ctx = canvas.getContext('2d')!;
    ctx.scale(2, 2);
    ctx.fillStyle = '#ffffff'; ctx.fillRect(0, 0, total, n * rowH + 2);
    ctx.font = font; ctx.textBaseline = 'middle';
    for (let i = 0; i < n; i++) {
      const r = start + i;
      let x = 1;
      if (r === 0) { ctx.fillStyle = '#eef2f7'; ctx.fillRect(1, 1, total - 2, rowH); }
      for (let c = 0; c < cols; c++) {
        ctx.strokeStyle = '#d0d7de'; ctx.strokeRect(x, 1 + i * rowH, widths[c], rowH);
        const v = engine.getValue(sheet.id, r, c);
        const t = text(r, c);
        ctx.fillStyle = '#111111';
        ctx.save(); ctx.beginPath(); ctx.rect(x, 1 + i * rowH, widths[c], rowH); ctx.clip();
        if (typeof v === 'number') { ctx.textAlign = 'right'; ctx.fillText(t, x + widths[c] - 8, 1 + i * rowH + rowH / 2); }
        else { ctx.textAlign = 'left'; ctx.fillText(t, x + 8, 1 + i * rowH + rowH / 2); }
        ctx.restore();
        x += widths[c];
      }
    }
    const blob = await new Promise<Blob | null>(res => canvas.toBlob(res, 'image/jpeg', 0.92));
    if (!blob) throw new Error('The page picture could not be made');
    pages.push({ jpeg: new Uint8Array(await blob.arrayBuffer()), width: canvas.width, height: canvas.height });
  }
  return pages;
}

async function deliver(blob: Blob, name: string, folder?: string): Promise<string> {
  if (desktop() && folder) {
    // straight into the folder, no dialog (src-tauri/src/files.rs save_to_folder)
    const { invoke } = await import('@tauri-apps/api/core');
    const where = await invoke<string>('save_to_folder', new Uint8Array(await blob.arrayBuffer()), { headers: { 'x-folder': encodeURIComponent(folder), 'x-file-name': encodeURIComponent(name) } });
    return `saved ${where}`;
  }
  downloadBlob(blob, name);
  return `exported ${name}`;
}

/** Make the export and put it in the folder (desktop) or download it. Returns what happened. */
export async function exportFor(format: 'pdf' | 'xlsx' | 'csv', folder?: string): Promise<string> {
  const { wb, engine, activeSheetId } = useStore.getState();
  const sheet = wb.sheets.find(s => s.id === activeSheetId) ?? wb.sheets[0];
  const base = format === 'xlsx' ? `${safe(wb.name)} ${stamp()}` : `${safe(wb.name)} - ${safe(sheet.name)} ${stamp()}`;
  const name = `${base}.${format}`;
  const blob = format === 'xlsx' ? await exportXlsx(wb, engine)
    : format === 'csv' ? new Blob(['﻿' + exportCsv(sheet, engine)], { type: 'text/csv;charset=utf-8' })
    : new Blob([buildPdf(await sheetPages(sheet), `${wb.name} - ${sheet.name}`) as BlobPart], { type: 'application/pdf' });
  return deliver(blob, name, folder);
}
