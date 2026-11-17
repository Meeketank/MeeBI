// Export to .xlsx (ExcelJS, with styles, formulas and cached results) and CSV.

import { excelSafeFormat } from '../engine/finance/formats';
import type { Workbook, Sheet, CellStyle, SheetChart, SheetObject } from '../engine/types';
import { isError } from '../engine/types';
import type { CalcEngine } from '../engine/calc';
import { mapRefs, isFormula, type StructInfo } from '../engine/formula/parser';
import { colToLetters, quoteSheetName, rangeToA1 } from '../engine/address';
import { formatValue, isDateFormat } from '../engine/format';
import { getStyle, usedExtent, eachIndex, DEFAULT_COL_WIDTH, DEFAULT_ROW_HEIGHT } from '../engine/workbook';

/** The most an Excel sheet holds: cells past these are left out of an .xlsx file (and counted). */
export const XL_ROWS = 1_048_576, XL_COLS = 16_384;
const inExcel = (r: number, c: number) => r < XL_ROWS && c < XL_COLS;
/** A CSV file is a full grid, so a sheet spread over more cells than this would not fit in memory. */
export const CSV_MAX_CELLS = 50_000_000;
import { toCsv } from './csv';
import { pxToChars, pxToPt } from './xlsxUnits';
import { csvMode, guardCsvText, type CsvMode } from '../security/csvSafety';
import { sparklineExtXml, addExtToWorksheetXml } from '../engine/objects';

/** Rewrite structured references (Sales[Units], [@Price]) to A1 ranges. */
import { writeSheetExtras, addVbaProject, protectionAndBreaksXml, needsProtectionXml, workbookXmlWithProtection } from './xlsxExtras';
import { planCharts, helperSheetName, addNativeCharts } from './xlsxCharts';
import { planPivots, addNativePivots } from './xlsxPivots';
import { Model } from '../engine/model';
import { toFileFormula, markDynamicArrays, addDefinedNames, usesNonExcel, placeholderFormula, computedPlaceholder } from './xlsxFormulas';
import { planTables, addTableParts } from './xlsxTables';
import { outlineXml } from './xlsxOutline';
import { addThreadedComments } from './xlsxThreaded';
import { CODE_SHEET, codeSheetRows } from './codeExport';

/** A column name inside a structured reference, as Excel writes it (' escapes [ ] # ' and @). */
const structCol = (n: string) => '[' + n.replace(/['[\]#@]/g, "'$&") + ']';

/**
 * A structured reference as Excel stores it in a file (Sales[[#This Row],[Units]]), for a table that
 * is written into the file; null when a column is not in the table.
 */
function excelStruct(st: StructInfo, name: string, headers: string[]): string | null {
  const real = (n: string) => headers.find(h => h.toLowerCase() === n.toLowerCase());
  const cols = st.cols ? st.cols.filter((x): x is string => !!x).map(real) : [];
  if (cols.some(c => c === undefined)) return null;
  const colPart = cols.length === 2 ? `${structCol(cols[0]!)}:${structCol(cols[1]!)}` : cols.length === 1 ? structCol(cols[0]!) : '';
  const spec = st.thisRow ? '[#This Row]' : st.spec === 'headers' ? '[#Headers]' : st.spec === 'totals' ? '[#Totals]' : st.spec === 'all' ? '[#All]' : '';
  if (!spec) return cols.length === 1 ? `${name}${colPart}` : cols.length ? `${name}[${colPart}]` : `${name}[#Data]`;
  return colPart ? `${name}[${spec},${colPart}]` : `${name}${spec}`;
}

export function structToA1(formula: string, wb: Workbook, engine: CalcEngine, host: Sheet, row: number, col: number, keep?: Set<string>): string {
  return mapRefs(formula, r => r, (st: StructInfo, text: string) => {
    const t = st.table
      ? wb.tables.find(x => x.name.toLowerCase() === st.table!.toLowerCase())
      : wb.tables.find(x => x.sheetId === host.id && col >= x.c1 && col <= x.c2 && row >= x.headerRow && row <= x.endRow);
    if (!t) return text;
    const info = engine.tableInfo(t);
    if (!info) return text;
    // a table that goes into the file as an Excel table keeps its structured reference, so formulas
    // still follow the table when rows are added to it in Excel
    if (keep?.has(t.id)) { const s = excelStruct(st, t.name, info.headers); if (s) return s; }
    const colIdx = (n: string) => t.c1 + Math.max(0, info.headers.findIndex(h => h.toLowerCase() === n.toLowerCase()));
    let c1 = t.c1, c2 = t.c2;
    if (st.cols) { c1 = colIdx(st.cols[0]); c2 = st.cols[1] ? colIdx(st.cols[1]) : c1; }
    const prefix = t.sheetId === host.id ? '' : quoteSheetName(info.sheet.name) + '!';
    if (st.thisRow) {
      return c1 === c2 ? `${prefix}${colToLetters(c1)}${row + 1}` : `${prefix}${colToLetters(c1)}${row + 1}:${colToLetters(c2)}${row + 1}`;
    }
    const r1 = st.spec === 'headers' || st.spec === 'all' ? t.headerRow : st.spec === 'totals' ? t.endRow + 1 : t.headerRow + 1;
    const r2 = st.spec === 'headers' ? t.headerRow : st.spec === 'totals' || (st.spec === 'all' && t.totals) ? t.endRow + 1 : t.endRow;
    return `${prefix}$${colToLetters(c1)}$${r1 + 1}:$${colToLetters(c2)}$${r2 + 1}`;
  });
}

const hex = (c?: string) => (c ? 'FF' + c.replace('#', '').toUpperCase().padStart(6, '0') : undefined);

function excelStyle(st: CellStyle | undefined) {
  if (!st) return null;
  const out: Record<string, unknown> = {};
  const font: Record<string, unknown> = {};
  if (st.b) font.bold = true;
  if (st.i) font.italic = true;
  if (st.u2) font.underline = 'double'; else if (st.u) font.underline = true;
  if (st.s) font.strike = true;
  if (st.sup) font.vertAlign = 'superscript'; else if (st.sub) font.vertAlign = 'subscript';
  if (st.fs) font.size = st.fs;
  if (st.ff) font.name = st.ff;
  if (st.fc) font.color = { argb: hex(st.fc) };
  if (Object.keys(font).length) out.font = font;
  if (st.grad) {
    const deg = st.grad.dir === 'v' ? 90 : st.grad.dir === 'up' ? 315 : st.grad.dir === 'down' ? 45 : 0;
    out.fill = st.grad.dir === 'center'
      ? { type: 'gradient', gradient: 'path', center: { left: 0.5, top: 0.5 }, stops: [{ position: 0, color: { argb: hex(st.grad.c1) } }, { position: 1, color: { argb: hex(st.grad.c2) } }] }
      : { type: 'gradient', gradient: 'angle', degree: deg, stops: [{ position: 0, color: { argb: hex(st.grad.c1) } }, { position: 1, color: { argb: hex(st.grad.c2) } }] };
  } else if (st.pat) out.fill = { type: 'pattern', pattern: st.pat, fgColor: { argb: hex(st.pc ?? '#000000') }, ...(st.bg ? { bgColor: { argb: hex(st.bg) } } : {}) };
  else if (st.bg) out.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: hex(st.bg) } };
  const al: Record<string, unknown> = {};
  if (st.ha) al.horizontal = st.ha === 'centerAcross' ? 'centerContinuous' : st.ha;
  if (st.va) al.vertical = st.va === 'middle' ? 'middle' : st.va;
  if (st.wrap) al.wrapText = true;
  if (st.shrink) al.shrinkToFit = true;
  if (st.indent) al.indent = st.indent;
  if (st.vert) al.textRotation = 'vertical'; else if (st.rot) al.textRotation = st.rot;
  if (Object.keys(al).length) out.alignment = al;
  if (st.bd || st.dg) {
    const b: Record<string, unknown> = {};
    const side = (c: string | undefined, k: 't' | 'b' | 'l' | 'r') => (c ? { style: st.bds?.[k] ?? 'thin', color: { argb: hex(c) } } : undefined);
    if (st.bd?.t) b.top = side(st.bd.t, 't');
    if (st.bd?.b) b.bottom = side(st.bd.b, 'b');
    if (st.bd?.l) b.left = side(st.bd.l, 'l');
    if (st.bd?.r) b.right = side(st.bd.r, 'r');
    if (st.dg && (st.dg.up || st.dg.down)) b.diagonal = { up: !!st.dg.up, down: !!st.dg.down, style: st.dg.style ?? 'thin', color: { argb: hex(st.dg.up ?? st.dg.down) } };
    out.border = b;
  }
  if (st.hideFx) out.protection = { hidden: true };
  if (st.nf && st.nf !== 'General') out.numFmt = excelSafeFormat(st.nf);
  return out;
}

const DV_OPS_OUT: Record<string, string> = { between: 'between', notBetween: 'notBetween', eq: 'equal', neq: 'notEqual', gt: 'greaterThan', lt: 'lessThan', gte: 'greaterThanOrEqual', lte: 'lessThanOrEqual' };

export interface ExportOptions {
  /** gives the page a turn between slices of a big sheet */
  pause?: () => Promise<void>;
  /** PNG data URL for a sheet chart, used only with chartsAsPictures */
  chartImage?: (chart: SheetChart) => string | null;
  /** charts go in as pictures instead of real Excel charts */
  chartsAsPictures?: boolean;
  /** series colours of a chart's palette (real Excel charts) */
  chartColors?: (chart: SheetChart) => string[];
  /** PNG data URL for a shape, text box, WordArt, slicer or timeline (they are exported as pictures) */
  objectImage?: (obj: SheetObject, sheet: Sheet) => string | null | Promise<string | null>;
  /** filled in: how many cells were longer than Excel allows and were cut */
  report?: { cutCells: number; pastExcel?: number };
}

/** Excel refuses a cell with more than 32,767 characters, so longer text is cut to fit. */
export const EXCEL_CELL_MAX = 32_767;
const fitCell = <T,>(v: T, report?: { cutCells: number }): T => {
  if (typeof v === 'string' && v.length > EXCEL_CELL_MAX) { if (report) report.cutCells++; return v.slice(0, EXCEL_CELL_MAX) as T; }
  return v;
};

/** A picture's data URL in a form Excel stores as is (PNG, JPEG or GIF), with its file extension. */
function excelPicture(src?: string): { base64: string; extension: 'png' | 'jpeg' | 'gif' } | null {
  const m = src && /^data:image\/(png|jpe?g|gif);base64,/i.exec(src);
  if (!m) return null;
  const ext = m[1].toLowerCase();
  return { base64: src!, extension: ext === 'jpg' ? 'jpeg' : ext as 'png' | 'jpeg' | 'gif' };
}

export async function exportXlsx(wb: Workbook, engine: CalcEngine, opts: ExportOptions = {}): Promise<Blob> {
  const mod = await import('exceljs');
  const ExcelJS = (mod as unknown as { default?: typeof mod }).default ?? mod;
  const book = new ExcelJS.Workbook();
  book.creator = 'MeeBI';
  book.created = new Date();
  // Excel works every formula out again when the file opens (its results can differ in the last digit)
  book.calcProperties.fullCalcOnLoad = true;
  const dynamic = new Map<number, Set<string>>();
  const tables = planTables(wb, engine);
  const keptTables = new Set(tables.map(p => p.table.id));
  // calculated columns: every data row holds the same formula, so Excel fills it into new rows too
  for (const p of tables) {
    const t = p.table, sheet = wb.sheets[p.sheetIndex];
    if (t.endRow <= t.headerRow) continue;
    p.calc = p.headers.map((_, i) => {
      const c = t.c1 + i;
      let first: string | undefined;
      for (let r = t.headerRow + 1; r <= t.endRow; r++) {
        const raw = sheet.rows[r]?.[c];
        if (!isFormula(raw)) return undefined;
        const f = toFileFormula(structToA1(raw as string, wb, engine, sheet, r, c, keptTables).slice(1));
        if (first === undefined) first = f; else if (f !== first) return undefined;
      }
      return first && /\[/.test(first) ? first : undefined;
    });
  }
  for (const sheet of wb.sheets) {
    const spillCells = new Set<string>();
    dynamic.set(wb.sheets.indexOf(sheet), spillCells);
    const ws = book.addWorksheet(sheet.name, {
      state: sheet.hidden ? 'hidden' : 'visible',
      views: sheet.freeze.rows || sheet.freeze.cols
        ? [{ state: 'frozen', xSplit: sheet.freeze.cols, ySplit: sheet.freeze.rows, showGridLines: sheet.showGridlines !== false }]
        : [{ showGridLines: sheet.showGridlines !== false }],
    });
    const ext = usedExtent(sheet);
    // columns and rows hidden past the last filled cell are written too, or they would come back shown
    const keys = (o: Record<number, unknown> | undefined) => Object.keys(o ?? {}).map(k => +k + 1);
    const maxCol = Math.min(XL_COLS, Math.max(ext.cols, ...keys(sheet.colWidths), ...keys(sheet.colLevels), ...keys(sheet.hiddenCols), 0));
    if (ext.rows > XL_ROWS || ext.cols > XL_COLS) {
      let n = 0;
      eachIndex(sheet.rows, (row, r) => eachIndex(row, (v, c) => { if (!inExcel(r, c) && v !== null && v !== '') n++; }));
      if (opts.report) opts.report.pastExcel = (opts.report.pastExcel ?? 0) + n;
    }
    for (let c = 0; c < maxCol; c++) {
      const col = ws.getColumn(c + 1);
      const w = sheet.colWidths[c];
      if (w !== undefined) col.width = pxToChars(w);
      else if (sheet.hiddenCols[c]) col.width = pxToChars(DEFAULT_COL_WIDTH);
      if (sheet.hiddenCols[c]) col.hidden = true;
      if (sheet.colLevels?.[c]) col.outlineLevel = sheet.colLevels[c];
      const cs = excelStyle(sheet.colStyles[c]);
      if (cs) col.style = cs as never;
    }
    const lastRow = Math.min(XL_ROWS, Math.max(ext.rows, ...keys(sheet.rowLevels), ...keys(sheet.hiddenRows), ...keys(sheet.rowHeights)));
    for (let r = 0; r < lastRow; r++) {
      // a turn for the page every couple of thousand rows, so a big sheet doesn't freeze the tab
      if (opts.pause && r % 2000 === 1999) await opts.pause();
      const src = sheet.rows[r];
      const hasHeight = sheet.rowHeights[r] !== undefined;
      const level = sheet.rowLevels?.[r];
      if (!src && !hasHeight && !level && !sheet.hiddenRows[r]) continue;
      const row = ws.getRow(r + 1);
      // the file writer leaves out rows with nothing in them, unless they have a height
      if (hasHeight || (!src && sheet.hiddenRows[r])) row.height = pxToPt(sheet.rowHeights[r] ?? DEFAULT_ROW_HEIGHT);
      if (sheet.hiddenRows[r]) row.hidden = true;
      if (level) row.outlineLevel = level;
      eachIndex(src, (raw, c) => {
        if (c >= XL_COLS) return false;
        const cell = row.getCell(c + 1);
        if (isFormula(raw)) {
          const v = engine.getValue(sheet.id, r, c);
          const body = structToA1(raw as string, wb, engine, sheet, r, c, keptTables).slice(1);
          const result = isError(v) ? { error: v.code } : v === null ? undefined : fitCell(v, opts.report);
          const spill = engine.spillRangeAt(sheet.id, r, c);
          if (usesNonExcel(body)) {
            // a function Excel lacks: Excel shows MeeBI's values, MeeBI reads the live formula back
            cell.value = { formula: placeholderFormula(body, v), result } as never;
            if (spill && spill.r1 === r && spill.c1 === c) for (let rr = spill.r1; rr <= spill.r2; rr++) for (let cc = spill.c1; cc <= spill.c2; cc++) {
              if (rr === r && cc === c) continue;
              const sv = engine.getValue(sheet.id, rr, cc);
              ws.getCell(rr + 1, cc + 1).value = { formula: computedPlaceholder(sv), result: isError(sv) ? { error: sv.code } : sv ?? undefined } as never;
            }
            return;
          }
          const formula = toFileFormula(body);
          if (spill && spill.r1 === r && spill.c1 === c && (spill.r2 > r || spill.c2 > c)) {
            // a dynamic array: the formula with the range it spills into, and the spilled values
            cell.value = { formula, result, shareType: 'array', ref: rangeToA1(spill) } as never;
            spillCells.add(colToLetters(c) + (r + 1));
            for (let rr = spill.r1; rr <= spill.r2; rr++) for (let cc = spill.c1; cc <= spill.c2; cc++) {
              if (rr === r && cc === c) continue;
              const sv = engine.getValue(sheet.id, rr, cc);
              if (sv !== null && sv !== undefined && !isError(sv)) ws.getCell(rr + 1, cc + 1).value = sv as never;
            }
          } else if (engine.usesArrayMath(sheet.id, r, c) && !/^@\(/.test(body)) {
            // array math with one answer (=SUM(A1:A3*B1:B3)): written as a one-cell array formula,
            // since Excel reads a plain formula with implicit intersection and would get another answer
            cell.value = { formula, result, shareType: 'array', ref: colToLetters(c) + (r + 1) } as never;
            spillCells.add(colToLetters(c) + (r + 1));
          } else cell.value = { formula, result } as never;
        } else if (raw !== null && raw !== undefined) {
          cell.value = fitCell(raw, opts.report) as never;
        }
      });
    }
    for (const [k, st] of Object.entries(sheet.styles)) {
      const i = k.indexOf(':');
      const r = +k.slice(0, i), c = +k.slice(i + 1);
      if (!inExcel(r, c)) continue;
      const es = excelStyle(getStyle(sheet, r, c) ?? st);
      if (es) ws.getCell(r + 1, c + 1).style = es as never;
    }
    // ExcelJS checks each new merge against every earlier one (50,000 merges took minutes), so the
    // overlap check is done here with a set of covered cells and ExcelJS sees one merge at a time
    {
      const wsx = ws as unknown as { _merges: Record<string, unknown> };
      const all = wsx._merges;
      const taken = new Set<number>();
      const big: { r1: number; c1: number; r2: number; c2: number }[] = [];
      const overlaps = (m: { r1: number; c1: number; r2: number; c2: number }) => {
        if (big.some(b => b.r1 <= m.r2 && m.r1 <= b.r2 && b.c1 <= m.c2 && m.c1 <= b.c2)) return true;
        if ((m.r2 - m.r1 + 1) * (m.c2 - m.c1 + 1) > 10_000) return false;
        for (let r = m.r1; r <= m.r2; r++) for (let c = m.c1; c <= m.c2; c++) if (taken.has(r * 16_384 + c)) return true;
        return false;
      };
      for (const m of sheet.merges) {
        if (!inExcel(m.r2, m.c2) || overlaps(m)) continue;
        if ((m.r2 - m.r1 + 1) * (m.c2 - m.c1 + 1) > 10_000) {
          if ([...taken].some(k => { const r = Math.floor(k / 16_384), c = k % 16_384; return r >= m.r1 && r <= m.r2 && c >= m.c1 && c <= m.c2; })) continue;
          big.push(m);
        } else for (let r = m.r1; r <= m.r2; r++) for (let c = m.c1; c <= m.c2; c++) taken.add(r * 16_384 + c);
        wsx._merges = {};
        try { ws.mergeCells(m.r1 + 1, m.c1 + 1, m.r2 + 1, m.c2 + 1); Object.assign(all, wsx._merges); } catch { /* skipped */ } finally { wsx._merges = all; }
      }
    }
    // notes and hyperlinks
    for (const [k, text] of Object.entries(sheet.notes ?? {})) { const [r, c] = k.split(':').map(Number); if (!inExcel(r, c)) continue; ws.getCell(r + 1, c + 1).note = text; }
    // threaded comments travel as notes (author: message, one line each) where the cell has no note of its own
    for (const [k, th] of Object.entries(sheet.comments ?? {})) {
      if (sheet.notes?.[k] !== undefined || !th.replies.length) continue;
      const [r, c] = k.split(':').map(Number);
      if (!inExcel(r, c)) continue;
      ws.getCell(r + 1, c + 1).note = (th.resolved ? '[Resolved]\n' : '') + th.replies.map(x => `${x.author}: ${x.text}`).join('\n');
    }
    for (const [k, url] of Object.entries(sheet.links ?? {})) {
      const [r, c] = k.split(':').map(Number);
      if (!inExcel(r, c)) continue;
      const cell = ws.getCell(r + 1, c + 1);
      if (isFormula(sheet.rows[r]?.[c])) continue;
      const text = cell.value === null || cell.value === undefined ? url : String(cell.value);
      cell.value = { text, hyperlink: /^[a-z]+:/i.test(url) ? url : 'https://' + url } as never;
      cell.font = { ...(cell.font ?? {}), color: { argb: 'FF0563C1' }, underline: true };
    }
    // data validation (cell by cell, capped for huge ranges)
    for (const dv of sheet.validations ?? []) {
      const rule = dv.rule;
      const spec: Record<string, unknown> = {
        allowBlank: dv.allowBlank, showErrorMessage: true, errorStyle: dv.errorStyle ?? (dv.strict ? 'stop' : 'warning'),
        ...(dv.errorMessage ? { error: dv.errorMessage } : {}), ...(dv.errorTitle ? { errorTitle: dv.errorTitle } : {}),
        ...(dv.inputMessage ? { showInputMessage: dv.showInput !== false, prompt: dv.inputMessage } : {}), ...(dv.inputTitle ? { promptTitle: dv.inputTitle } : {}),
      };
      if (rule.kind === 'list') Object.assign(spec, { type: 'list', formulae: [rule.source.startsWith('=') ? structToA1(rule.source, wb, engine, sheet, dv.range.r1, dv.range.c1).slice(1) : `"${rule.source}"`] });
      else if (rule.kind === 'custom') Object.assign(spec, { type: 'custom', formulae: [toFileFormula(rule.formula.replace(/^=/, ''))] });
      else Object.assign(spec, { type: rule.kind, operator: DV_OPS_OUT[rule.op], formulae: rule.v2 !== undefined && (rule.op === 'between' || rule.op === 'notBetween') ? [rule.v1, rule.v2] : [rule.v1] });
      let n = 0;
      for (let r = dv.range.r1; r <= Math.min(dv.range.r2, dv.range.r1 + 20000) && n < 20000; r++) for (let c = dv.range.c1; c <= dv.range.c2; c++, n++) ws.getCell(r + 1, c + 1).dataValidation = spec as never;
    }
    // charts as pictures at the same place (when asked; otherwise they go in as real Excel charts below)
    if (opts.chartsAsPictures && opts.chartImage) for (const ch of sheet.charts ?? []) {
      const url = opts.chartImage(ch);
      if (!url) continue;
      const id = book.addImage({ base64: url, extension: 'png' });
      const at = pixelToAnchor(sheet, ch.x, ch.y);
      ws.addImage(id, { tl: at, ext: { width: ch.w, height: ch.h }, editAs: 'oneCell' } as never);
    }
    // pictures go in as they are; shapes, text boxes, WordArt, slicers and timelines as pictures of themselves
    for (const o of sheet.objects ?? []) {
      let pic = o.kind === 'picture' ? excelPicture(o.src) : null;
      if (!pic && opts.objectImage) {
        try { pic = excelPicture((await opts.objectImage(o, sheet)) ?? undefined); } catch { pic = null; }
      }
      if (!pic) continue;
      const id = book.addImage(pic);
      ws.addImage(id, { tl: pixelToAnchor(sheet, o.x, o.y), ext: { width: o.w, height: o.h }, editAs: 'oneCell' } as never);
    }
    await writeSheetExtras(ws as never, sheet);
    // real tables carry their own filter; the others keep a sheet filter
    const t = wb.tables.find(x => x.sheetId === sheet.id && !tables.some(p => p.table.id === x.id));
    if (t) ws.autoFilter = { from: { row: t.headerRow + 1, column: t.c1 + 1 }, to: { row: t.endRow + 1, column: t.c2 + 1 } };
  }
  // range names go through ExcelJS; constants, formulas and named LAMBDAs are added to the file afterwards
  const otherNames: { name: string; body: string; comment?: string }[] = [];
  for (const n of wb.names ?? []) {
    let ok = false;
    if (/^'?[^!]+'?!\$?[A-Z]+\$?\d+(:\$?[A-Z]+\$?\d+)?$/i.test(n.ref.trim())) { try { book.definedNames.add(n.ref, n.name); ok = true; } catch { /* written below */ } }
    if (!ok) otherNames.push({ name: n.name, body: n.ref.replace(/^=/, ''), comment: n.comment });
  }
  // pivots: a sheet each with the numbers, plus a real Excel PivotTable over the source table
  const pivots = wb.pivots?.length ? planPivots(wb, new Model(wb, engine), wb.sheets.map(s => s.name)) : [];
  for (const p of pivots) {
    if (p.onSheet) continue; // drawn on its own sheet already
    const ws = book.addWorksheet(p.sheetName);
    p.rows.forEach((row, r) => row.forEach((v, c) => {
      if (v === null || v === undefined || v === '') return;
      const cell = ws.getCell(r + 1, c + 1);
      cell.value = v as never;
      const nf = r > p.top && r < p.top + p.height ? p.formats[c] : undefined;
      if (nf && typeof v === 'number') cell.numFmt = excelSafeFormat(nf);
      if (r === p.top || (r < p.top && c === 0) || (r === p.top + p.height - 1 && p.rows[r][0] === 'Grand Total')) cell.font = { bold: true };
    }));
    ws.getColumn(1).width = Math.min(50, Math.max(14, ...p.rows.map(r => String(r[0] ?? '').length + 2)));
    for (let c = 2; c <= p.width; c++) ws.getColumn(c).width = 16;
  }
  // real Excel charts; charts built from fields read their numbers from a hidden sheet
  const helperName = helperSheetName(wb, pivots.filter(p => !p.onSheet).map(p => p.sheetName));
  const charts = opts.chartsAsPictures ? { plans: [], helperRows: [] } : planCharts(wb, engine, helperName);
  if (charts.helperRows.length) {
    const ws = book.addWorksheet(helperName, { state: 'hidden' });
    charts.helperRows.forEach((row, r) => row.forEach((v, c) => { if (v !== null && v !== undefined && v !== '') ws.getCell(r + 1, c + 1).value = v as never; }));
  }
  // saved Code studio scripts: one row each on their own sheet, read back in when the file is opened in MeeBI
  if (wb.codeScripts?.length && !wb.sheets.some(sh => sh.name === CODE_SHEET)) {
    const ws = book.addWorksheet(CODE_SHEET, { views: [{ state: 'frozen', ySplit: 1 }] });
    codeSheetRows(wb.codeScripts).forEach((row, r) => row.forEach((v, c) => {
      const cell = ws.getCell(r + 1, c + 1);
      cell.value = v as never;
      if (r === 0) cell.font = { bold: true };
      else cell.alignment = { vertical: 'top', wrapText: c === 2 || c === 3 };
      if (r > 0 && c === 2) cell.font = { name: 'Consolas', size: 10 };
    }));
    [28, 18, 90, 40, 18].forEach((w, i) => { ws.getColumn(i + 1).width = w; });
  }
  let buf: BlobPart = await book.xlsx.writeBuffer() as ArrayBuffer;
  if (wb.sheets.some(sh => sh.sparklines?.length) || charts.plans.length || pivots.some(p => p.native) || [...dynamic.values()].some(x => x.size) || otherNames.length || tables.length || wb.sheets.some(sh => sh.rowLevels || sh.colLevels || needsProtectionXml(sh)) || wb.protection?.structure || wb.sheets.some(sh => Object.keys(sh.comments ?? {}).length)) {
    const JSZip = ((await import('jszip')) as unknown as { default: typeof import('jszip') }).default;
    const zip = await JSZip.loadAsync(buf as ArrayBuffer);
    await addSparklines(zip, wb);
    await addNativeCharts(zip, wb.sheets, charts.plans, ch => opts.chartColors?.(ch) ?? []);
    let extra = 0;
    await addNativePivots(zip, pivots.map(plan => ({ plan, sheetIndex: plan.onSheet ? wb.sheets.findIndex(x => x.id === plan.onSheet) : wb.sheets.length + extra++ })));
    await markDynamicArrays(zip, dynamic);
    await addDefinedNames(zip, otherNames);
    await addTableParts(zip, tables);
    await addThreadedComments(zip, wb.sheets);
    for (const [i, sh] of wb.sheets.entries()) {
      const f = zip.file(`xl/worksheets/sheet${i + 1}.xml`);
      if (f && (sh.rowLevels || sh.colLevels)) zip.file(`xl/worksheets/sheet${i + 1}.xml`, outlineXml(await f.async('string'), sh));
    }
    // sheet protection (password hash and options), edit ranges, manual page breaks, and workbook structure protection
    for (const [i, sh] of wb.sheets.entries()) {
      const f = zip.file(`xl/worksheets/sheet${i + 1}.xml`);
      if (f && needsProtectionXml(sh)) zip.file(`xl/worksheets/sheet${i + 1}.xml`, protectionAndBreaksXml(await f.async('string'), sh));
    }
    if (wb.protection?.structure) {
      const f = zip.file('xl/workbook.xml');
      if (f) zip.file('xl/workbook.xml', workbookXmlWithProtection(await f.async('string'), wb.protection));
    }
    buf = await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' }) as Uint8Array<ArrayBuffer>;
  }
  // a workbook opened from an .xlsm gets its VBA project back
  if (wb.vbaProject) return new Blob([await addVbaProject(buf as ArrayBuffer, wb.vbaProject) as Uint8Array<ArrayBuffer>], { type: 'application/vnd.ms-excel.sheet.macroEnabled.12' });
  return new Blob([buf], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
}

/**
 * ExcelJS cannot write sparklines, so they are added to the finished file:
 * each worksheet with sparklines gets Excel's own sparkline extension, so
 * they stay live in Excel (they redraw when the numbers change).
 */
async function addSparklines(zip: import('jszip'), wb: Workbook) {
  const a1 = (r: number, c: number) => `$${colToLetters(c)}$${r + 1}`;
  for (let i = 0; i < wb.sheets.length; i++) {
    const sheet = wb.sheets[i];
    if (!sheet.sparklines?.length) continue;
    const path = `xl/worksheets/sheet${i + 1}.xml`;
    const file = zip.file(path);
    if (!file) continue;
    const xml = await file.async('string');
    zip.file(path, addExtToWorksheetXml(xml, sparklineExtXml(sheet.sparklines, quoteSheetName(sheet.name), a1)));
  }
}

/** Pixel offset from A1 → fractional col/row anchor for images. */
function pixelToAnchor(sheet: Sheet, x: number, y: number): { col: number; row: number } {
  let c = 0, px = 0;
  while (c < 16000) { const w = sheet.hiddenCols[c] ? 0 : sheet.colWidths[c] ?? DEFAULT_COL_WIDTH; if (px + w > x) break; px += w; c++; }
  const col = c + (x - px) / (sheet.colWidths[c] ?? DEFAULT_COL_WIDTH);
  let r = 0, py = 0;
  while (r < 1_000_000) { const h = sheet.hiddenRows[r] ? 0 : sheet.rowHeights[r] ?? DEFAULT_ROW_HEIGHT; if (py + h > y) break; py += h; r++; }
  const row = r + (y - py) / (sheet.rowHeights[r] ?? DEFAULT_ROW_HEIGHT);
  return { col, row };
}

/**
 * CSV of the used range with displayed values (dates as ISO, numbers raw), and how many text
 * cells were guarded against formula injection (see security/csvSafety.ts).
 */
export function exportCsvReport(sheet: Sheet, engine: CalcEngine, mode: CsvMode = csvMode(), opts: { includeHidden?: boolean } = {}): { csv: string; guarded: number; skipped: number } {
  const job = csvJob(sheet, engine, mode, opts);
  let r = job.next();
  while (!r.done) r = job.next();
  return { ...r.value, csv: r.value.parts.join('\r\n') };
}

/**
 * The same CSV a slice of rows at a time, with a pause for the page between slices (a 500,000-row
 * sheet took the tab for 8 seconds in one go). The text comes back in pieces, ready for a Blob.
 */
export async function exportCsvReportAsync(sheet: Sheet, engine: CalcEngine, pause: () => Promise<void>, mode: CsvMode = csvMode(), opts: { includeHidden?: boolean } = {}): Promise<{ parts: string[]; guarded: number; skipped: number }> {
  const job = csvJob(sheet, engine, mode, opts);
  let r = job.next();
  while (!r.done) { await pause(); r = job.next(); }
  return r.value;
}

function* csvJob(sheet: Sheet, engine: CalcEngine, mode: CsvMode, opts: { includeHidden?: boolean }): Generator<void, { parts: string[]; guarded: number; skipped: number }> {
  const ext = usedExtent(sheet);
  if (ext.rows * ext.cols > CSV_MAX_CELLS) {
    throw new Error(`${sheet.name} spreads over ${ext.rows.toLocaleString('en-US')} rows by ${ext.cols.toLocaleString('en-US')} columns, too many for one CSV grid. Move the far cells closer, or save as .meebi to keep them all.`);
  }
  const parts: string[] = [];
  let rows: string[][] = [];
  let guarded = 0, skipped = 0, cells = 0;
  // what the sheet shows: rows hidden by hand or by a filter stay out, as Excel's "visible cells only"
  const filtered = opts.includeHidden ? new Set<number>() : engine.filteredRows(sheet);
  for (let r = 0; r < ext.rows; r++) {
    if (!opts.includeHidden && (sheet.hiddenRows?.[r] || filtered.has(r))) { skipped++; continue; }
    const row: string[] = [];
    for (let c = 0; c < ext.cols; c++) {
      const v = engine.getValue(sheet.id, r, c);
      const nf = getStyle(sheet, r, c)?.nf;
      if (typeof v === 'number') row.push(isDateFormat(nf) ? formatValue(v, /[hs]/i.test(nf!) ? 'yyyy-mm-dd hh:mm:ss' : 'yyyy-mm-dd').text : String(v));
      else {
        const t = formatValue(v).text;
        const g = guardCsvText(t, mode);
        if (g !== t) guarded++;
        row.push(g);
      }
    }
    rows.push(row);
    cells += ext.cols;
    if (cells >= 200_000) { parts.push(toCsv(rows)); rows = []; cells = 0; yield; }
  }
  if (rows.length || !parts.length) parts.push(toCsv(rows));
  return { parts, guarded, skipped };
}

/** CSV of the used range with displayed values (dates as ISO, numbers raw), guarded as set. */
export function exportCsv(sheet: Sheet, engine: CalcEngine, mode: CsvMode = csvMode()): string {
  return exportCsvReport(sheet, engine, mode).csv;
}

/** In the desktop app, files go through the native Save As dialog instead of a browser download. */
let nativeSave: ((blob: Blob, filename: string) => void) | null = null;
export function setNativeSave(fn: typeof nativeSave) { nativeSave = fn; }

export function downloadBlob(blob: Blob, filename: string) {
  if (nativeSave) { nativeSave(blob, filename); return; }
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = filename;
  document.body.appendChild(a);
  a.click();
  a.remove();
  setTimeout(() => URL.revokeObjectURL(url), 2000);
}
