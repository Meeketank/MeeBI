// The camera tool (a linked picture): a picture of a range that is redrawn from
// the cells every time they change. This file works out what the picture holds:
// each visible cell's box (merged cells as one box), its text and its style, from
// the source sheet as it is now. The sheet layer draws it live; the .xlsx export
// draws the same thing as a picture.

import type { CellStyle, Range, Sheet, Value } from './types';
import { isError } from './types';
import { cellKey, parseRange, quoteSheetName, colToLetters } from './address';
import { getStyle, DEFAULT_COL_WIDTH, DEFAULT_ROW_HEIGHT } from './workbook';

export interface CameraCell { r: number; c: number; x: number; y: number; w: number; h: number; text: string; num: boolean; style?: CellStyle }
export interface CameraPicture { width: number; height: number; cells: CameraCell[]; clipped: boolean }

/** Most cells a linked picture draws (the rest of a bigger range is cut off). */
export const CAMERA_MAX_CELLS = 4000;

/** What a picture of `range` on `sheet` shows right now. `text` is the cell's displayed text. */
export function cameraPicture(sheet: Sheet, range: Range, value: (r: number, c: number) => Value, text: (r: number, c: number) => string): CameraPicture {
  const cols: number[] = [], rows: number[] = [];
  for (let c = range.c1; c <= range.c2 && cols.length < 200; c++) if (!sheet.hiddenCols[c]) cols.push(c);
  const maxRows = Math.max(1, Math.floor(CAMERA_MAX_CELLS / Math.max(1, cols.length)));
  for (let r = range.r1; r <= range.r2 && rows.length < maxRows; r++) if (!sheet.hiddenRows[r]) rows.push(r);
  const clipped = cols.length < range.c2 - range.c1 + 1 - countHidden(sheet.hiddenCols, range.c1, range.c2) || rows.length < range.r2 - range.r1 + 1 - countHidden(sheet.hiddenRows, range.r1, range.r2);
  const xs = new Map<number, number>(), ys = new Map<number, number>();
  let width = 0, height = 0;
  for (const c of cols) { xs.set(c, width); width += sheet.colWidths[c] ?? DEFAULT_COL_WIDTH; }
  for (const r of rows) { ys.set(r, height); height += sheet.rowHeights[r] ?? DEFAULT_ROW_HEIGHT; }
  const cw = (c: number) => sheet.colWidths[c] ?? DEFAULT_COL_WIDTH, rh = (r: number) => sheet.rowHeights[r] ?? DEFAULT_ROW_HEIGHT;
  // merged areas inside the picture: drawn once from their top-left cell, clipped to the range
  const covered = new Set<string>();
  const spans = new Map<string, { w: number; h: number }>();
  for (const m of sheet.merges) {
    if (m.r2 < range.r1 || m.r1 > range.r2 || m.c2 < range.c1 || m.c1 > range.c2) continue;
    const r1 = Math.max(m.r1, range.r1), c1 = Math.max(m.c1, range.c1), r2 = Math.min(m.r2, range.r2), c2 = Math.min(m.c2, range.c2);
    let w = 0, h = 0;
    for (const c of cols) if (c >= c1 && c <= c2) w += cw(c);
    for (const r of rows) if (r >= r1 && r <= r2) h += rh(r);
    spans.set(cellKey(r1, c1), { w, h });
    for (let r = r1; r <= r2; r++) for (let c = c1; c <= c2; c++) if (r !== r1 || c !== c1) covered.add(cellKey(r, c));
  }
  const cells: CameraCell[] = [];
  for (const r of rows) for (const c of cols) {
    const k = cellKey(r, c);
    if (covered.has(k)) continue;
    const v = value(r, c);
    const span = spans.get(k);
    cells.push({
      r, c, x: xs.get(c)!, y: ys.get(r)!, w: span?.w ?? cw(c), h: span?.h ?? rh(r),
      text: isError(v) ? v.code : v === null || v === undefined ? '' : text(r, c),
      num: typeof v === 'number', style: getStyle(sheet, r, c),
    });
  }
  return { width: Math.max(1, width), height: Math.max(1, height), cells, clipped };
}

function countHidden(h: Record<number, boolean>, a: number, b: number): number {
  let n = 0;
  for (const k of Object.keys(h)) { const i = +k; if (h[i] && i >= a && i <= b) n++; }
  return n;
}

/** The reference a linked picture shows in its formula: ='Sales 2025'!$A$1:$D$9 */
export function cameraRef(sheetName: string, r: Range): string {
  const a = (row: number, col: number) => `$${colToLetters(col)}$${row + 1}`;
  return `=${quoteSheetName(sheetName)}!${a(r.r1, r.c1)}${r.r1 === r.r2 && r.c1 === r.c2 ? '' : `:${a(r.r2, r.c2)}`}`;
}

/** "Sheet2!B2:D9", "'My sheet'!A1:C3" or "B2:D9" (on `current`) into a sheet and range. */
export function parseSheetRange(input: string, sheets: { id: string; name: string }[], current: string): { sheetId: string; range: Range } | string {
  const t = input.trim().replace(/^=/, '');
  const m = /^(?:'((?:[^']|'')+)'|([^'!]+))!(.+)$/.exec(t);
  const name = m ? (m[1] ?? m[2]).replace(/''/g, "'") : null;
  const sheet = name === null ? sheets.find(s => s.id === current) : sheets.find(s => s.name.toLowerCase() === name.trim().toLowerCase());
  if (!sheet) return `There is no sheet called ${name}.`;
  const range = parseRange(m ? m[3] : t);
  if (!range) return 'Type a range like A1:D10 or Sheet2!A1:D10.';
  if ((range.r2 - range.r1 + 1) * (range.c2 - range.c1 + 1) > 1_000_000) return 'Pick a smaller range: whole rows and columns are too big for a picture.';
  return { sheetId: sheet.id, range };
}

const esc = (s: string) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');

/** SVG body of a linked picture drawn into a w × h box (the picture stretches to fill it, like Excel's). */
export function cameraSvgParts(pic: CameraPicture, w: number, h: number, gridlines = true): string {
  const sx = w / pic.width, sy = h / pic.height;
  const parts: string[] = [`<g transform="scale(${+sx.toFixed(4)},${+sy.toFixed(4)})"><rect width="${pic.width}" height="${pic.height}" fill="#ffffff"/>`];
  for (const c of pic.cells) {
    const st = c.style ?? {};
    if (st.bg) parts.push(`<rect x="${c.x}" y="${c.y}" width="${c.w}" height="${c.h}" fill="${st.bg}"/>`);
    if (gridlines) parts.push(`<rect x="${c.x + 0.25}" y="${c.y + 0.25}" width="${c.w - 0.5}" height="${c.h - 0.5}" fill="none" stroke="#e2e8f0" stroke-width="0.5"/>`);
    const bd = st.bd ?? {};
    if (bd.t) parts.push(`<line x1="${c.x}" y1="${c.y}" x2="${c.x + c.w}" y2="${c.y}" stroke="${bd.t}"/>`);
    if (bd.b) parts.push(`<line x1="${c.x}" y1="${c.y + c.h}" x2="${c.x + c.w}" y2="${c.y + c.h}" stroke="${bd.b}"/>`);
    if (bd.l) parts.push(`<line x1="${c.x}" y1="${c.y}" x2="${c.x}" y2="${c.y + c.h}" stroke="${bd.l}"/>`);
    if (bd.r) parts.push(`<line x1="${c.x + c.w}" y1="${c.y}" x2="${c.x + c.w}" y2="${c.y + c.h}" stroke="${bd.r}"/>`);
    if (!c.text) continue;
    const align = st.ha === 'center' || st.ha === 'centerAcross' ? 'middle' : st.ha === 'right' || (!st.ha && c.num) ? 'end' : 'start';
    const x = align === 'middle' ? c.x + c.w / 2 : align === 'end' ? c.x + c.w - 3 : c.x + 3;
    const fs = (st.fs ?? 11) * 1.2;
    parts.push(`<text x="${x}" y="${c.y + c.h / 2}" dominant-baseline="central" text-anchor="${align}" font-family="${esc(st.ff ?? 'Calibri, Arial, sans-serif')}" font-size="${fs}" fill="${st.fc ?? '#111827'}"${st.b ? ' font-weight="700"' : ''}${st.i ? ' font-style="italic"' : ''}>${esc(c.text)}</text>`);
  }
  parts.push('</g>');
  return parts.join('');
}
