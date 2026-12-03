// File import: .xlsx/.xlsm/.xls/.ods via SheetJS (plus our own reading of the
// xlsx XML for fonts, borders, alignment, frozen panes and table
// definitions), and .csv/.tsv/.txt via the CSV parser.

import { charsToPx, ptToPx } from './xlsxUnits';
import { readCsvFast, typeKernelGrid, kernelCell, loadCsvKernel } from './csvKernel';
import * as XLSX from 'xlsx';
import { checkArchive } from '../security/limits';
import type { TotalFn, Raw, Sheet, CellStyle, Range, Table, Workbook, BorderSpec, DataValidation, ValidationRule, NamedRange, FillPattern, LineStyle } from '../engine/types';

const PATTERN_NAMES = new Set(['gray125', 'gray0625', 'lightGray', 'mediumGray', 'darkGray', 'lightHorizontal', 'lightVertical', 'lightDown', 'lightUp', 'lightGrid', 'lightTrellis', 'darkHorizontal', 'darkVertical', 'darkDown', 'darkUp', 'darkGrid', 'darkTrellis']);
const LINE_NAMES = new Set(['hair', 'thin', 'dotted', 'dashed', 'dashDot', 'medium', 'mediumDashed', 'thick', 'double']);
import { createSheet, createTable, shownHeading, sanitizeSheetName, uniqueName, remapSheetRefs, DEFAULT_ROWS, DEFAULT_COLS } from '../engine/workbook';
import { cellKey, parseRange, parseA1, newId, lettersToCol } from '../engine/address';
import { parseSparklines } from '../engine/objects';
import { parseCsvText, parseCsvTextReport, typeGrid, decodeBytes, sepHint, detectDelimiter, detectColumnDateOrders, detectDecimalComma, fromDecimalComma, fixTwoDigitCenturies, tidyHeadings, type TextEncodingName } from './csv';
import { formatValue, isDateFormat } from '../engine/format';
import { detectTables } from './detect';
import { fixColumnTypes, serialDates } from './typefix';
import { parseDxfs, parseSheetExtras, applyPrintNames, bytesToBase64, parseWorkbookProtection, type SheetExtras } from './xlsxExtras';
import type { WorkbookProtection } from '../engine/protection';
import { parseInput } from '../engine/values';
import { readBigXlsx, type Progress } from './fastXlsx';
import { parseChartXml, drawingCharts, toSheetChart } from './xlsxCharts';
import { readTotals } from './xlsxTables';
import { readLevels } from './xlsxOutline';
import { readThreadedComments, readPersons } from './xlsxThreaded';
import { readSheetPivots, pivotAreas, placeImportedPivots, type ImportedPivot } from './xlsxPivotImport';
import { unwrapGoogleFormulas } from './xlsxFormulas';
import { registry } from '../engine/formula/functions';
import { formatCurrencyCode, defaultCurrencyCode } from '../engine/currency';
import { GOOGLE_ONLINE } from '../engine/formula/functions-google';
import { takeCodeSheet, mergeScripts } from './codeExport';
import { ReportBuilder, cellName, addReport, type CompatReport, type SavedResult } from './compat';
import { drawingContents, pictureUrl, parseChartExXml, CHARTEX_NAME, readSparklines, readDataModel, inventory, condFormatKinds, READ_CF, CF_NAME, type ModelRelationship } from './xlsxDrawings';
import { UNAVAILABLE } from '../engine/formula/unavailable';

export interface ImportedTable { sheetName: string; range: Range; name?: string; /** found in a plain range, not defined by the file */ detected?: boolean; totals?: Record<string, TotalFn>; /** column names to write into the heading row (two-row report headings) */ headers?: string[]; /** the heading cells are dates or formulas other formulas read: they stay as they are */ keepHeadings?: boolean }
export interface ImportResult {
  sheets: Sheet[]; tables: ImportedTable[]; warnings: string[]; names?: NamedRange[];
  /** VBA project of an .xlsm (base64), kept to write back */ vbaProject?: string;
  /** Protect Workbook (structure) */ workbookProtection?: WorkbookProtection;
  /** Excel PivotTables, placed when the workbook is put together */ pivots?: ImportedPivot[];
  /** relationships of the file's data model (by table name), added when the workbook is put together */ modelRelationships?: ModelRelationship[];
  /** what the file kept: finished when the workbook is put together, and once formulas are worked out */ report?: CompatReport;
  /** formula cells with the value Excel saved for them, to check MeeBI's results against */ savedResults?: SavedResult[];
  /** formula cells with a saved value (savedResults holds the first of them) */ savedResultCount?: number;
  /**
   * plain (not array) formulas that read a range: Excel works these out with implicit intersection,
   * so the ones that would spill here are marked once the workbook is calculated (applyImplicitIntersection)
   */ plainRangeFormulas?: { sheet: string; r: number; c: number }[];
}

/** Sheet protection (with its password hash and options) and Allow Edit Ranges read from the file. */
function applyProtection(sheet: Sheet, ex: SheetExtras) {
  if (ex.protected) { sheet.protected = true; if (ex.protection) sheet.protection = ex.protection; }
  if (ex.allowRanges) sheet.allowRanges = ex.allowRanges;
}

/** Big .xlsx files are read by the quick reader; above this size it is worth it. */
export const FAST_XLSX_BYTES = 1_500_000;

export async function importFile(file: File, dateOrder: 'dmy' | 'mdy' | 'ymd', progress: Progress = () => undefined): Promise<ImportResult> {
  const name = file.name;
  const ext = name.split('.').pop()?.toLowerCase() ?? '';
  progress(0.01, 'Reading the file');
  const buf = new Uint8Array(await file.arrayBuffer());
  if (['csv', 'tsv', 'txt'].includes(ext)) {
    progress(0.2, 'Reading rows');
    const { text, encoding } = decodeBytes(buf);
    if (text.length > 100_000) await loadCsvKernel();
    const res = importCsv(text, name.replace(/\.[^.]+$/, ''), dateOrder, ext === 'tsv' ? '\t' : undefined, encoding);
    progress(0.95, 'Finishing');
    return named(res, name);
  }
  if (ext === 'prn') {
    // Excel's "Formatted Text (Space delimited)": columns padded with spaces to a fixed width
    progress(0.2, 'Reading rows');
    const { text, encoding } = decodeBytes(buf);
    const res = importCsv(/[\t,;|]/.test(text.slice(0, 2000)) ? text : fixedWidthToTsv(text), name.replace(/\.[^.]+$/, ''), dateOrder, /[\t,;|]/.test(text.slice(0, 2000)) ? undefined : '\t', encoding);
    progress(0.95, 'Finishing');
    return named(res, name);
  }
  if ((ext === 'xlsx' || ext === 'xlsm') && buf.length >= FAST_XLSX_BYTES) {
    try {
      const fast = await importBigSpreadsheet(buf, dateOrder === 'mdy' ? 'mdy' : 'dmy', progress);
      if (fast) return named(fast, name);
    } catch { /* the general reader below handles anything unusual */ }
  }
  progress(0.1, 'Reading the workbook');
  const res = importSpreadsheet(buf, dateOrder === 'mdy' ? 'mdy' : 'dmy');
  progress(0.95, 'Finishing');
  return named(res, name);
}

/** Fixed-width text (columns padded with spaces) as tab-separated text: a column ends where every line has a space. */
export function fixedWidthToTsv(text: string): string {
  const lines = text.replace(/\r\n?/g, '\n').split('\n');
  const real = lines.filter(l => l.trim());
  if (!real.length) return text;
  const width = Math.max(...real.map(l => l.length));
  const blank = new Array<boolean>(width).fill(true);
  for (const l of real) for (let i = 0; i < l.length; i++) if (l[i] !== ' ') blank[i] = false;
  // a cut after each run of all-blank positions that follows text
  const cuts: number[] = [];
  for (let i = 1; i < width; i++) if (blank[i - 1] && !blank[i]) cuts.push(i);
  return lines.map(l => {
    if (!l.trim()) return '';
    const parts: string[] = [];
    let at = 0;
    for (const c of [...cuts, width]) { parts.push(l.slice(at, c).trim()); at = c; }
    return parts.join('\t');
  }).join('\n');
}

/** The report carries the file's name. */
function named(res: ImportResult, file: string): ImportResult {
  return res.report ? { ...res, report: { ...res.report, file } } : res;
}

/** The quick path for big data workbooks; null when the file needs the general reader. */
export async function importBigSpreadsheet(buf: Uint8Array, dateOrder: 'dmy' | 'mdy' = 'dmy', progress: Progress = () => undefined): Promise<ImportResult | null> {
  // the in-cell checkbox is the only cell control Excel has, so its mark on a format is enough here
  const fast = await readBigXlsx(buf, xml => parseStyles(xml, true), progress);
  if (!fast) return null;
  progress(0.91, 'Finding tables and column types');
  const warnings: string[] = [];
  for (const sheet of fast.sheets) {
    const outside = fast.sheetXml.get(sheet.name);
    if (outside) {
      const ex = parseSheetExtras(outside, []);
      if (ex.tabColor) sheet.tabColor = ex.tabColor;
      if (ex.pageSetup) sheet.pageSetup = ex.pageSetup;
      applyProtection(sheet, ex);
      const dvs = parseValidations(outside);
      if (dvs.length) sheet.validations = dvs;
      const sparks = readSparklines(outside, sheet.name).sparklines;
      if (sparks.length) sheet.sparklines = sparks;
    }
    applyPrintNames(sheet, fast.printNames, fast.sheets.indexOf(sheet));
    if (!Object.keys(sheet.colWidths).length) autoWidths(sheet);
  }
  const rb = new ReportBuilder();
  const fileTables = fast.tables.length;
  if (/<workbookPr\b[^>]*\bdate1904="(1|true)"/.test(fast.workbookXml ?? '')) {
    const n = shiftDates1904(fast.sheets);
    if (n) warnings.push(`This workbook uses the 1904 date system (from Excel for Mac): ${n.toLocaleString()} date${n === 1 ? ' was' : 's were'} moved to the usual 1900 system, so they show the same days as in Excel.`);
  }
  const out = finishImport(fast.sheets, fast.tables, warnings, dateOrder, [], rb);
  progress(0.97, 'Finishing');
  // the quick reader only takes workbooks of plain data: anything more goes through the general reader
  let cells = 0;
  for (const sh of fast.sheets) for (const row of sh.rows) if (row) for (const v of row) if (v !== null && v !== undefined && v !== '') cells++;
  rb.add('data', 'preserved', 'Filled cells', { count: cells, detail: 'A large data workbook with no formulas, charts or PivotTables, read with the quick reader.' });
  rb.add('formatting', 'preserved', 'Number formats, fonts, fills and alignment', { count: fast.sheets.filter(sh => Object.keys(sh.colStyles).length || Object.keys(sh.styles).length).length, detail: 'Kept once per column, as most cells of each column have them.' });
  rb.add('formatting', 'changed', 'Formatting of single cells in large sheets', { detail: 'Each column takes the look most of its cells have; a cell styled differently from its column shows the column\'s style.' });
  rb.add('tables', 'preserved', 'Excel tables', { count: fileTables, where: fast.tables.slice(0, fileTables).map(t => `${t.name ?? 'Table'} on ${t.sheetName}`) });
  rb.add('names', 'preserved', 'Named ranges', { count: fast.names.length });
  rb.add('validation', 'preserved', 'Data validation rules', { count: fast.sheets.reduce((n, sh) => n + (sh.validations?.length ?? 0), 0) });
  rb.add('layout', 'preserved', 'Sheets', { count: fast.sheets.length });
  rb.add('protection', 'preserved', 'Protected sheets', { count: fast.sheets.filter(sh => sh.protected).length });
  const workbookProtection = parseWorkbookProtection(fast.workbookXml);
  if (workbookProtection?.structure) rb.add('protection', 'preserved', 'Workbook structure protection');
  return { ...out, names: fast.names, workbookProtection, report: rb.build('', 'xlsx', fast.sheets.length) };
}

const DELIM_NAMES: Record<string, string> = { ',': 'comma', ';': 'semicolon', '\t': 'tab', '|': 'pipe', ':': 'colon' };
const ENC_NAMES: Record<string, string> = { 'utf-8': 'UTF-8', 'utf-16le': 'UTF-16', 'utf-16be': 'UTF-16 (big-endian)', 'windows-1252': 'Windows-1252' };

export function importCsv(text: string, baseName: string, fallbackOrder: 'dmy' | 'mdy' | 'ymd', delimiter?: string, encoding: TextEncodingName = 'utf-8'): ImportResult {
  if (text.charCodeAt(0) === 0xfeff) text = text.slice(1);
  const d = delimiter ?? sepHint(text) ?? detectDelimiter(text);
  const body = sepHint(text) ? text.slice(text.indexOf('\n') + 1) : text;
  // the Rust reader (when loaded) for anything sizeable; the same rows either way
  let fast = text.length > 100_000 ? readCsvFast(body, d) : null;
  let strayQuotes: number[] = [];
  // far fewer rows than lines: a stray quote may have swallowed lines, which the TypeScript reader recovers
  if (fast && fast.rows < countLines(body) * 0.9 - 5) {
    const rep = parseCsvTextReport(text, d);
    if (rep.strayQuotes.length) fast = null;
  }
  let grid: string[][] | null = null;
  if (!fast) { const rep = parseCsvTextReport(text, d); grid = rep.rows; strayQuotes = rep.strayQuotes; }
  const head = fast ? fast.head : grid!;
  const orders = detectColumnDateOrders(head, fallbackOrder === 'mdy' ? 'mdy' : 'dmy');
  const decimalComma = detectDecimalComma(head, d);
  // decimal commas rewrite every cell first, which the TypeScript reader does
  if (fast && decimalComma) { grid = parseCsvText(text, d); fast = null; }
  const typed = fast && !decimalComma ? typeKernelGrid(fast, orders) : typeGrid(grid!, orders, 1, { decimalComma });
  let rows = typed.rows;
  const colFormats = typed.colFormats;
  const cellAt = (r: number, c: number) => (grid ? grid[r]?.[c] ?? '' : kernelCell(fast!, r, c));
  // say how the file was read when it wasn't the plain default, so a wrong guess is easy to spot
  const facts: string[] = [];
  if (encoding !== 'utf-8') facts.push(`${ENC_NAMES[encoding]} text`);
  if (d !== ',') facts.push(`${DELIM_NAMES[d] ?? `"${d}"`}-separated`);
  const dateCols = new Set<number>();
  for (const [c, f] of Object.entries(colFormats)) if (/d|y/.test(f) && /m/.test(f) && !/[#0]/.test(f)) dateCols.add(+c);
  if (dateCols.size) facts.push(`${[...dateCols].some(c => orders[c] === 'mdy') ? 'month-first' : 'day-first'} dates (shown as dd-mm-yyyy)`);
  if (decimalComma) facts.push('commas as the decimal mark');
  const warnings = facts.length ? [`Read ${baseName || 'the file'} as ${facts.join(', ')}.`] : [];
  // two-digit years that straddle 2030 in one column stay one run of dates
  const moved = fixTwoDigitCenturies(rows, cellAt);
  if (moved) warnings.push(`${moved.toLocaleString()} date${moved === 1 ? '' : 's'} with a two-digit year were put in the same century as the rest of ${moved === 1 ? 'its' : 'their'} column.`);
  if (strayQuotes.length) warnings.push(`A quote mark that was never closed was read as plain text (line${strayQuotes.length === 1 ? '' : 's'} ${listRows(strayQuotes)}), so it could not swallow the lines after it. Check ${strayQuotes.length === 1 ? 'that line' : 'those lines'}.`);
  // headings: a blank or repeated one would make a column impossible to name in Ask, DAX and formulas
  if (rows[0]?.length) {
    const fixed = tidyHeadings(rows[0]);
    if (fixed) warnings.push(`${fixed} heading${fixed === 1 ? ' was' : 's were'} blank or repeated, so ${fixed === 1 ? 'it was' : 'they were'} named (for example "Column 3" or "Sales (2)").`);
  }
  // rows with more values than headings: usually a comma inside a value that was not quoted
  const width = rows[0]?.length ?? 0;
  const ragged: number[] = [];
  for (let r = 1; r < rows.length; r++) if ((rows[r]?.length ?? 0) > width && width > 0) ragged.push(r + 1);
  if (ragged.length) warnings.push(`${ragged.length.toLocaleString()} row${ragged.length === 1 ? ' has' : 's have'} more values than there are headings (row${ragged.length === 1 ? '' : 's'} ${listRows(ragged)}). A comma inside a value that was not quoted shifts the rest of that row to the right: check ${ragged.length === 1 ? 'it' : 'them'} before trusting totals.`);
  // blank lines inside one list are not a second table: the blocks are joined when they read alike
  let blankLines = 0;
  if (rows.length < 200_000 && sameTableAcrossBlankLines(rows)) {
    const headKey = (r: Raw[] | undefined) => (r ?? []).map(v => String(v ?? '').trim().toLowerCase()).join('\u0001');
    const first = headKey(rows[0]);
    const keep = rows.map((r, i) => i === 0 || ((r?.some(v => v !== null && v !== '') ?? false) && headKey(r) !== first));
    const kept = rows.filter((_, i) => keep[i]);
    blankLines = rows.length - kept.length;
    if (blankLines && grid) grid = grid.filter((_, i) => keep[i]);
    if (blankLines) { rows = kept; warnings.push(`${blankLines} blank line${blankLines === 1 ? ' was' : 's were'} left out between rows of the same table.`); }
  }
  const sheet = createSheet(sanitizeSheetName(baseName || 'Data'), rows);
  const rb = new ReportBuilder();
  rb.add('data', 'preserved', 'Rows', { count: Math.max(0, rows.length - 1), detail: 'Every row of the file, under one heading row.' });
  rb.add('data', 'preserved', 'Columns', { count: rows[0]?.length ?? 0 });
  rb.add('data', 'changed', 'How the text was read', { detail: `As ${[facts.length ? facts.join(', ') : 'UTF-8, comma-separated'].join('')}. If a column looks wrong, open it again with Data > Get data > Text/CSV to choose.` });
  rb.add('data', 'changed', 'Numbers, dates and percents typed from text', { count: Object.keys(colFormats).length, detail: 'Columns that held numbers or dates as text are real numbers and dates here.' });
  if (ragged.length) rb.add('data', 'changed', 'Rows with more values than headings', { count: ragged.length, where: ragged.slice(0, 20).map(r => `Row ${r}`), detail: 'Probably a comma inside a value that was not quoted. The values from that point on sit one column to the right.' });
  if (strayQuotes.length) rb.add('data', 'changed', 'Quote marks read as text', { count: strayQuotes.length, where: strayQuotes.slice(0, 20).map(r => `Line ${r}`) });
  const csvReport = () => rb.build(baseName, d === '\t' ? 'tsv' : 'csv', 1);
  // a CSV can hold more than one table (blank rows between, or a second heading row);
  // then each table gets its own formats instead of one per column for the whole sheet
  const found = rows.length < 200_000 && !blankLines ? detectTables(sheet) : [];
  if (found.length > 1) {
    const tables: ImportedTable[] = [];
    for (const { range: rg } of found) {
      for (let c = rg.c1; c <= rg.c2; c++) {
        const votes = new Map<string, number>();
        for (let r = rg.r1 + 1; r <= rg.r2; r++) { const cell = cellAt(r, c); const f = typeof rows[r]?.[c] === 'number' ? parseInput(decimalComma ? fromDecimalComma(cell) : cell, orders[c] ?? 'dmy').format : undefined; if (f) votes.set(f, (votes.get(f) ?? 0) + 1); }
        const nf = [...votes].sort((a, b) => b[1] - a[1])[0]?.[0];
        if (nf) for (let r = rg.r1 + 1; r <= rg.r2; r++) if (typeof rows[r]?.[c] === 'number') sheet.styles[cellKey(r, c)] = { nf };
      }
      styleHeaderRow(sheet, rg.r1, rg.c1, rg.c2);
      if ((rg.r2 - rg.r1 + 1) * (rg.c2 - rg.c1 + 1) >= 4) tables.push({ sheetName: sheet.name, range: rg });
    }
    autoWidths(sheet);
    rb.add('tables', 'changed', 'Tables found in the file', { count: tables.length, detail: 'Blank rows or a second heading row split the file into tables of their own.' });
    return { sheets: [sheet], tables, warnings, report: csvReport() };
  }
  for (const [c, f] of Object.entries(colFormats)) sheet.colStyles[+c] = { nf: f };
  autoWidths(sheet);
  const header = rows[0] ?? [];
  const tables: ImportedTable[] = [];
  if (rows.length > 1 && header.length) tables.push({ sheetName: sheet.name, range: { r1: 0, c1: 0, r2: rows.length - 1, c2: Math.max(0, header.length - 1) } });
  styleHeaderRow(sheet, 0, 0, Math.max(0, header.length - 1));
  return { sheets: [sheet], tables, warnings, report: csvReport() };
}

/** "3, 7, 12 and 40 more" */
function listRows(rows: number[]): string {
  const shown = rows.slice(0, 8).join(', ');
  return rows.length > 8 ? `${shown} and ${rows.length - 8} more` : shown;
}

function countLines(text: string): number {
  let n = 0;
  for (let i = text.indexOf('\n'); i >= 0; i = text.indexOf('\n', i + 1)) n++;
  return n;
}

const filledCell = (v: Raw | undefined) => v !== null && v !== undefined && v !== '';

/**
 * Is a CSV whose rows are broken by blank lines still one table? Yes when every block is as wide as
 * the heading row and each later block's first line reads like the data above it, not like a
 * heading: a cell is text where the first block's column is mostly numbers only in a heading row.
 * A block that starts by repeating the heading row is the same table too.
 */
export function sameTableAcrossBlankLines(rows: Raw[][]): boolean {
  const blank = (r: Raw[] | undefined) => !r || !r.some(filledCell);
  if (!rows.some((r, i) => i > 0 && blank(r))) return false;
  const width = rows[0]?.length ?? 0;
  if (!width) return false;
  // the first block's kind of value per column
  const numeric: boolean[] = [];
  let firstEnd = 1;
  while (firstEnd < rows.length && !blank(rows[firstEnd])) firstEnd++;
  for (let c = 0; c < width; c++) {
    let n = 0, all = 0;
    for (let r = 1; r < firstEnd; r++) { const v = rows[r]?.[c]; if (!filledCell(v)) continue; all++; if (typeof v === 'number') n++; }
    numeric[c] = all > 0 && n >= all * 0.8;
  }
  const head = rows[0].map(v => String(v ?? '').trim().toLowerCase()).join('\u0001');
  for (let r = firstEnd; r < rows.length; r++) {
    if (blank(rows[r]) || !blank(rows[r - 1])) continue;
    const row = rows[r];
    // a block of a different width is a different table
    let end = r;
    while (end < rows.length && !blank(rows[end])) { if ((rows[end]?.length ?? 0) > width) return false; end++; }
    if (row.map(v => String(v ?? '').trim().toLowerCase()).join('\u0001') === head) continue;
    for (let c = 0; c < width; c++) if (numeric[c] && typeof row[c] === 'string' && row[c] !== '') return false;
  }
  return true;
}

function styleHeaderRow(sheet: Sheet, r: number, c1: number, c2: number) {
  for (let c = c1; c <= c2; c++) sheet.styles[cellKey(r, c)] = { ...(sheet.styles[cellKey(r, c)] || {}), b: true };
}

/** Estimate column widths from displayed content (like Excel's AutoFit on import). */
export function autoWidths(sheet: Sheet, maxRows = 500) {
  const widths: Record<number, number> = {};
  for (let r = 0; r < Math.min(sheet.rows.length, maxRows); r++) {
    const row = sheet.rows[r]; if (!row) continue;
    row.forEach((v, c) => {
      if (v === null || v === undefined) return;
      let len: number;
      if (typeof v === 'number') {
        const nf = sheet.styles[cellKey(r, c)]?.nf ?? sheet.colStyles[c]?.nf;
        len = formatValue(v, nf).text.length + 1;
      } else if (typeof v === 'string' && v.startsWith('=')) len = 10;
      else len = String(v).length;
      widths[c] = Math.max(widths[c] ?? 0, len);
    });
  }
  for (const [c, len] of Object.entries(widths)) {
    if (sheet.colWidths[+c] !== undefined) continue;
    const px = Math.round(Math.min(320, Math.max(64, len * 7.5 + 20)));
    if (px !== 100) sheet.colWidths[+c] = px;
  }
}

// ── Spreadsheets via SheetJS ───────────────────────────────────────────────

interface XlsxFiles { [path: string]: { content?: Uint8Array | ArrayBuffer | string } }

function fileText(files: XlsxFiles | undefined, path: string): string | null {
  if (!files) return null;
  const f = files[path] ?? files['/' + path] ?? files[path.replace(/^\//, '')];
  if (!f || f.content === undefined) return null;
  const c = f.content;
  if (typeof c === 'string') return c;
  return new TextDecoder('utf-8').decode(c instanceof Uint8Array ? c : new Uint8Array(c));
}

function resolvePath(base: string, target: string) {
  if (target.startsWith('/')) return target.slice(1);
  const parts = base.split('/'); parts.pop();
  for (const seg of target.split('/')) { if (seg === '..') parts.pop(); else if (seg !== '.') parts.push(seg); }
  return parts.join('/');
}

function relsMap(xml: string | null): Record<string, string> {
  const out: Record<string, string> = {};
  if (!xml) return out;
  const re = /<Relationship\b[^>]*>/g;
  let m: RegExpExecArray | null;
  while ((m = re.exec(xml))) {
    const id = /\bId="([^"]+)"/.exec(m[0])?.[1];
    const target = /\bTarget="([^"]+)"/.exec(m[0])?.[1];
    if (id && target) out[id] = target;
  }
  return out;
}

const attr = (tag: string, name: string) => new RegExp(`\\b${name}="([^"]*)"`).exec(tag)?.[1];

function argb(tag: string | undefined): string | undefined {
  if (!tag) return undefined;
  const rgb = attr(tag, 'rgb');
  if (rgb && rgb.length >= 6) return '#' + rgb.slice(-6).toUpperCase();
  const idx = attr(tag, 'indexed');
  if (idx !== undefined) {
    const map: Record<string, string> = { '2': '#FF0000', '3': '#00FF00', '4': '#0000FF', '5': '#FFFF00', '8': '#000000', '9': '#FFFFFF', '10': '#FF0000', '12': '#0000FF' };
    return map[idx];
  }
  const theme = attr(tag, 'theme');
  if (theme !== undefined) {
    const tmap: Record<string, string> = { '0': '#FFFFFF', '1': '#000000', '2': '#E7E6E6', '3': '#44546A', '4': '#4472C4', '5': '#ED7D31', '6': '#A5A5A5', '7': '#FFC000', '8': '#5B9BD5', '9': '#70AD47' };
    return tmap[theme];
  }
  return undefined;
}

/** Parse styles.xml into a CellStyle per cellXfs index (fonts, fills, borders, alignment). */
/** Cell formats by xf index; `checkboxes` when the file has Excel's in-cell checkboxes (a cell control on the xf). */
function parseStyles(xml: string | null, checkboxes = false): (CellStyle | null)[] {
  if (!xml) return [];
  const section = (name: string) => new RegExp(`<${name}\\b[^>]*>([\\s\\S]*?)</${name}>`).exec(xml)?.[1] ?? '';
  const items = (body: string, tag: string) => {
    const out: string[] = [];
    const re = new RegExp(`<${tag}\\b[^>]*/>|<${tag}\\b[^>]*>[\\s\\S]*?</${tag}>`, 'g');
    let m: RegExpExecArray | null;
    while ((m = re.exec(body))) out.push(m[0]);
    return out;
  };
  const fonts = items(section('fonts'), 'font').map(f => {
    const s: CellStyle = {};
    if (/<b\s*\/>|<b\s+val="(1|true)"/.test(f)) s.b = true;
    if (/<i\s*\/>|<i\s+val="(1|true)"/.test(f)) s.i = true;
    if (/<u\b(?![^>]*val="none")/.test(f)) { if (/<u\b[^>]*val="double/.test(f)) s.u2 = true; else s.u = true; }
    const va = /<vertAlign\s+val="(\w+)"/.exec(f)?.[1];
    if (va === 'superscript') s.sup = true; else if (va === 'subscript') s.sub = true;
    if (/<strike\s*\/>|<strike\s+val="(1|true)"/.test(f)) s.s = true;
    const sz = /<sz\s+val="([\d.]+)"/.exec(f)?.[1];
    if (sz && +sz !== 11) s.fs = +sz;
    const color = argb(/<color\b[^>]*\/?>/.exec(f)?.[0]);
    if (color && color !== '#000000') s.fc = color;
    const name = /<name\s+val="([^"]+)"/.exec(f)?.[1];
    if (name && !/^calibri$/i.test(name)) s.ff = name;
    return s;
  });
  const fills = items(section('fills'), 'fill').map((f): Partial<CellStyle> | undefined => {
    const pt = /patternType="(\w+)"/.exec(f)?.[1];
    if (pt === 'solid') { const bg = argb(/<fgColor\b[^>]*\/?>/.exec(f)?.[0]); return bg ? { bg } : undefined; }
    if (pt && pt !== 'none' && PATTERN_NAMES.has(pt)) return { pat: pt as FillPattern, pc: argb(/<fgColor\b[^>]*\/?>/.exec(f)?.[0]) ?? '#000000', bg: argb(/<bgColor\b[^>]*\/?>/.exec(f)?.[0]) };
    return undefined;
  });
  const borders = items(section('borders'), 'border').map(b => {
    const spec: BorderSpec = {};
    const styles: CellStyle['bds'] = {};
    const side = (name: string, key: keyof BorderSpec) => {
      const m = new RegExp(`<${name}\\b([^>]*)(/>|>([\\s\\S]*?)</${name}>)`).exec(b);
      if (!m || !/style="/.test(m[1])) return;
      spec[key] = argb(/<color\b[^>]*\/?>/.exec(m[3] ?? '')?.[0]) ?? '#000000';
      const ls = attr(m[1], 'style');
      if (ls && ls !== 'thin' && LINE_NAMES.has(ls)) styles[key] = ls as LineStyle;
    };
    side('left', 'l'); side('right', 'r'); side('top', 't'); side('bottom', 'b');
    return Object.keys(spec).length ? { bd: spec, ...(Object.keys(styles).length ? { bds: styles } : {}) } : undefined;
  });
  return items(section('cellXfs'), 'xf').map(xf => {
    const s: CellStyle = {};
    const fontId = attr(xf, 'fontId'), fillId = attr(xf, 'fillId'), borderId = attr(xf, 'borderId');
    if (fontId !== undefined && fonts[+fontId]) Object.assign(s, fonts[+fontId]);
    if (fillId !== undefined && fills[+fillId]) Object.assign(s, fills[+fillId]);
    if (borderId !== undefined && borders[+borderId]) Object.assign(s, borders[+borderId]);
    const al = /<alignment\b[^>]*>/.exec(xf)?.[0];
    if (al) {
      const h = attr(al, 'horizontal');
      if (h === 'center' || h === 'centerContinuous') s.ha = 'center'; else if (h === 'right') s.ha = 'right'; else if (h === 'left') s.ha = 'left';
      const v = attr(al, 'vertical');
      if (v === 'center') s.va = 'middle'; else if (v === 'top') s.va = 'top';
      if (attr(al, 'wrapText') === '1' || attr(al, 'wrapText') === 'true') s.wrap = true;
      const ind = attr(al, 'indent'); if (ind && +ind > 0) s.indent = +ind;
      if (h === 'justify' || h === 'fill' || h === 'distributed') s.ha = h; else if (h === 'centerContinuous') s.ha = 'centerAcross';
      const rot = attr(al, 'textRotation');
      if (rot === '255') s.vert = true; else if (rot && +rot > 0) s.rot = +rot > 90 ? 90 - +rot : +rot;
      if (attr(al, 'shrinkToFit') === '1' || attr(al, 'shrinkToFit') === 'true') s.shrink = true;
    }
    if (checkboxes && /<xfpb:xfComplement\b/.test(xf)) s.cb = true;
    // Format Cells > Protection > Hidden: the formula stays out of sight on a protected sheet
    const pr = /<protection\b[^>]*>/.exec(xf)?.[0];
    if (pr && /\bhidden="(1|true)"/.test(pr)) s.hideFx = true;
    return Object.keys(s).length ? s : null;
  });
}

/** cellXfs indexes whose cells are unlocked (Format Cells > Protection > Locked off). */
function unlockedXfIndexes(xml: string | null): Set<number> {
  const out = new Set<number>();
  const sec = xml ? /<cellXfs\b[^>]*>([\s\S]*?)<\/cellXfs>/.exec(xml)?.[1] : undefined;
  if (!sec) return out;
  [...sec.matchAll(/<xf\b[^>]*\/>|<xf\b[^>]*>[\s\S]*?<\/xf>/g)].forEach((m, i) => { if (/<protection\b[^>]*\blocked="(0|false)"/.test(m[0])) out.add(i); });
  return out;
}

function applyXmlStyles(sheet: Sheet, sheetXml: string, xfStyles: (CellStyle | null)[], unlockedXfs: Set<number> = new Set()) {
  if (!xfStyles.length || sheetXml.length > 40_000_000) return;
  const re = /<c\b[^>]*\br="([A-Z]+\d+)"[^>]*\bs="(\d+)"|<c\b[^>]*\bs="(\d+)"[^>]*\br="([A-Z]+\d+)"/g;
  let m: RegExpExecArray | null;
  let n = 0;
  while ((m = re.exec(sheetXml))) {
    const ref = m[1] ?? m[4];
    const idx = +(m[2] ?? m[3]);
    const st = xfStyles[idx];
    const unlocked = unlockedXfs.has(idx);
    if (!st && !unlocked) continue;
    const a = parseA1(ref);
    if (!a) continue;
    const k = cellKey(a.r, a.c);
    if (unlocked) (sheet.unlocked ??= {})[k] = true;
    if (!st) continue;
    sheet.styles[k] = { ...st, ...(sheet.styles[k] || {}) };
    if (++n > 1_500_000) break;
  }
  // frozen panes
  const pane = /<pane\b[^>]*>/.exec(sheetXml)?.[0];
  if (pane && /state="frozen(Split)?"/.test(pane)) {
    sheet.freeze = { rows: +(attr(pane, 'ySplit') ?? 0) || 0, cols: +(attr(pane, 'xSplit') ?? 0) || 0 };
  }
  // a sheet saved with gridlines hidden still shows its cell boxes here (View > Gridlines turns them off)
}

/** Move styles shared by (nearly) a whole column into column styles. */
const DV_OPS: Record<string, 'between' | 'notBetween' | 'eq' | 'neq' | 'gt' | 'lt' | 'gte' | 'lte'> = {
  between: 'between', notBetween: 'notBetween', equal: 'eq', notEqual: 'neq', greaterThan: 'gt', lessThan: 'lt', greaterThanOrEqual: 'gte', lessThanOrEqual: 'lte',
};
const unxml = (t: string) => t.replace(/&quot;/g, '"').replace(/&apos;/g, "'").replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&amp;/g, '&');

/** <dataValidation> elements of a worksheet → MeeBI validations. */
export function parseValidations(sheetXml: string): DataValidation[] {
  const out: DataValidation[] = [];
  for (const m of sheetXml.matchAll(/<(?:x14:)?dataValidation\b([^>]*)>([\s\S]*?)<\/(?:x14:)?dataValidation>/g)) {
    const head = m[1], body = m[2];
    const type = /\btype="([^"]+)"/.exec(head)?.[1];
    const sqref = /\bsqref="([^"]+)"/.exec(head)?.[1] ?? /<xm:sqref>([^<]+)<\/xm:sqref>/.exec(body)?.[1];
    if (!type || !sqref || type === 'none') continue;
    const f1raw = /<(?:x14:)?formula1>(?:<xm:f>)?([\s\S]*?)(?:<\/xm:f>)?<\/(?:x14:)?formula1>/.exec(body)?.[1];
    const f2raw = /<(?:x14:)?formula2>(?:<xm:f>)?([\s\S]*?)(?:<\/xm:f>)?<\/(?:x14:)?formula2>/.exec(body)?.[1];
    const f1 = f1raw !== undefined ? unxml(f1raw) : undefined, f2 = f2raw !== undefined ? unxml(f2raw) : undefined;
    if (f1 === undefined) continue;
    let rule: ValidationRule;
    if (type === 'list') rule = { kind: 'list', source: /^".*"$/.test(f1) ? f1.slice(1, -1) : '=' + f1 };
    else if (type === 'custom') rule = { kind: 'custom', formula: '=' + f1 };
    else if (type === 'whole' || type === 'decimal' || type === 'date' || type === 'time' || type === 'textLength') rule = { kind: type, op: DV_OPS[/\boperator="([^"]+)"/.exec(head)?.[1] ?? 'between'] ?? 'between', v1: f1, v2: f2 };
    else continue;
    const style = /\berrorStyle="(warning|information)"/.exec(head)?.[1] as 'warning' | 'information' | undefined;
    const strict = !style;
    const prompt = /\bprompt="([^"]*)"/.exec(head)?.[1], error = /\berror="([^"]*)"/.exec(head)?.[1];
    const promptTitle = /\bpromptTitle="([^"]*)"/.exec(head)?.[1], errorTitle = /\berrorTitle="([^"]*)"/.exec(head)?.[1];
    const extra: Partial<DataValidation> = {};
    if (style) extra.errorStyle = style;
    if (promptTitle) extra.inputTitle = unxml(promptTitle);
    if (errorTitle) extra.errorTitle = unxml(errorTitle);
    if (/\bshowDropDown="(1|true)"/.test(head)) extra.dropdown = false; // the attribute name is backwards in the file format
    for (const part of sqref.trim().split(/\s+/)) {
      const range = parseRange(part);
      if (!range) continue;
      out.push({ id: newId('dv'), range, rule, allowBlank: /\ballowBlank="(1|true)"/.test(head), strict, inputMessage: prompt ? unxml(prompt) : undefined, errorMessage: error ? unxml(error) : undefined, ...extra });
    }
  }
  return mergeValidations(out);
}

/** Files often store one validation per cell; join identical rules back into rectangles. */
function mergeValidations(list: DataValidation[]): DataValidation[] {
  const groups = new Map<string, DataValidation[]>();
  for (const v of list) {
    const key = JSON.stringify([v.rule, v.allowBlank, v.strict, v.inputMessage, v.errorMessage, v.errorStyle, v.inputTitle, v.errorTitle, v.dropdown]);
    (groups.get(key) ?? groups.set(key, []).get(key)!).push(v);
  }
  const out: DataValidation[] = [];
  for (const vs of groups.values()) {
    const size = vs.reduce((n, v) => n + (v.range.r2 - v.range.r1 + 1) * (v.range.c2 - v.range.c1 + 1), 0);
    if (vs.length === 1 || size > 200_000) { for (const v of vs) out.push(v); continue; }
    // vertical runs per column, then join neighbouring columns with the same run
    const byCol = new Map<number, Set<number>>();
    for (const v of vs) for (let c = v.range.c1; c <= v.range.c2; c++) { const set = byCol.get(c) ?? byCol.set(c, new Set()).get(c)!; for (let r = v.range.r1; r <= v.range.r2; r++) set.add(r); }
    const runs: Range[] = [];
    for (const c of [...byCol.keys()].sort((a, b) => a - b)) {
      const rows = [...byCol.get(c)!].sort((a, b) => a - b);
      for (let i = 0; i < rows.length;) {
        let j = i; while (j + 1 < rows.length && rows[j + 1] === rows[j] + 1) j++;
        const prev = runs.find(x => x.c2 === c - 1 && x.r1 === rows[i] && x.r2 === rows[j]);
        if (prev) prev.c2 = c; else runs.push({ r1: rows[i], r2: rows[j], c1: c, c2: c });
        i = j + 1;
      }
    }
    for (const range of runs) out.push({ ...vs[0], id: newId('dv'), range });
  }
  return out;
}

function collapseColumnStyles(sheet: Sheet) {
  const byCol = new Map<number, Map<string, number>>();
  const dataRows = sheet.rows.length;
  if (dataRows < 20) return;
  for (const [k, st] of Object.entries(sheet.styles)) {
    const i = k.indexOf(':'); const r = +k.slice(0, i), c = +k.slice(i + 1);
    if (r === 0) continue;
    const j = JSON.stringify(st);
    let m = byCol.get(c); if (!m) { m = new Map(); byCol.set(c, m); }
    m.set(j, (m.get(j) || 0) + 1);
  }
  for (const [c, m] of byCol) {
    let best = '', cnt = 0;
    for (const [j, n] of m) if (n > cnt) { best = j; cnt = n; }
    if (cnt < dataRows * 0.6) continue;
    const colStyle = JSON.parse(best) as CellStyle;
    sheet.colStyles[c] = colStyle;
    for (let r = 1; r < sheet.rows.length + 5; r++) {
      const k = cellKey(r, c);
      const st = sheet.styles[k];
      if (st && JSON.stringify(st) === best) delete sheet.styles[k];
    }
  }
}

/** Whether a cell inside an array formula's range belongs to that formula (its top-left cell holds the formula). */
function spillOwner(ws: XLSX.WorkSheet, range: string, at: { r: number; c: number }): boolean {
  let rg: XLSX.Range;
  try { rg = XLSX.utils.decode_range(range); } catch { return false; }
  if (rg.s.r === at.r && rg.s.c === at.c) return false;
  if (at.r < rg.s.r || at.r > rg.e.r || at.c < rg.s.c || at.c > rg.e.c) return false;
  const top = ws[XLSX.utils.encode_cell(rg.s)] as { f?: string } | undefined;
  return !!top?.f;
}

export function importSpreadsheet(buf: Uint8Array, dateOrder: 'dmy' | 'mdy' = 'dmy'): ImportResult {
  // a crafted archive (a "zip bomb") is refused before anything is unpacked
  checkArchive(buf);
  const warnings: string[] = [];
  const wb = XLSX.read(buf, { type: 'array', cellFormula: true, cellNF: true, cellStyles: true, cellDates: false, bookFiles: true, dense: false });
  const files = (wb as unknown as { files?: XlsxFiles }).files;
  const wbRels = relsMap(fileText(files, 'xl/_rels/workbook.xml.rels'));
  const xfStyles = parseStyles(fileText(files, 'xl/styles.xml'), /type="Checkbox"/.test(fileText(files, 'xl/featurePropertyBag/featurePropertyBag.xml') ?? ''));
  const unlockedXfs = unlockedXfIndexes(fileText(files, 'xl/styles.xml'));
  const dxfs = parseDxfs(fileText(files, 'xl/styles.xml'));
  const wbNames = (wb.Workbook?.Names ?? []) as { Name: string; Ref: string; Sheet?: number }[];
  const sheets: Sheet[] = [];
  const tables: ImportedTable[] = [];
  const taken: string[] = [];
  const byOrigName = new Map<string, Sheet>();
  const drawings: { sheet: Sheet; path: string }[] = [];
  const pivotParts: { sheetPath: string; sheetXml: string; rels: Record<string, string>; name: string }[] = [];
  const personsTarget = Object.values(wbRels).find(t => /persons?\/person\d*\.xml$/i.test(t));
  const persons = readPersons(personsTarget ? fileText(files, resolvePath('xl/workbook.xml', personsTarget)) : null);
  // what the import keeps, changes and leaves out, for the report
  const rb = new ReportBuilder();
  const saved: SavedResult[] = [];
  let savedCount = 0;
  const plainRange: { sheet: string; r: number; c: number }[] = [];
  const unknownFns = new Map<string, { cells: number; where: string[] }>();
  // functions MeeBI knows but can't work out here (they need an online service): #N/A with the reason
  const unavailableFns = new Map<string, { cells: number; where: string[] }>();
  const arrayCells = { n: 0 };
  const facts = { formulas: 0, cells: 0, internalLinks: 0, styled: 0, numFormats: 0, notes: 0, links: 0 };
  const known = (fn: string) => registry.has(fn) || SPECIAL_FORMS.has(fn) || wbNames.some(n => n.Name.toUpperCase() === fn);

  wb.SheetNames.forEach((sname, si) => {
    const ws = wb.Sheets[sname];
    const name = uniqueName(sanitizeSheetName(sname), taken);
    taken.push(name);
    const sheet = createSheet(name, []);
    byOrigName.set(sname.toLowerCase(), sheet);
    if (!ws || !ws['!ref']) {
      // a sheet with no cells can still hold charts and pictures (a dashboard sheet): read its drawing
      if ((wb.Workbook?.Sheets?.[si] as { Hidden?: number } | undefined)?.Hidden) sheet.hidden = true;
      const erid = (wb.Workbook?.Sheets?.[si] as { id?: string } | undefined)?.id;
      const etarget = erid ? wbRels[erid] : undefined;
      const epath = etarget ? resolvePath('xl/workbook.xml', etarget) : `xl/worksheets/sheet${si + 1}.xml`;
      const exml = fileText(files, epath);
      if (exml) {
        const erels = relsMap(fileText(files, epath.replace(/([^/]+)$/, '_rels/$1.rels')));
        for (const m of exml.matchAll(/<drawing\b[^>]*r:id="([^"]+)"/g)) if (erels[m[1]]) drawings.push({ sheet, path: resolvePath(epath, erels[m[1]]) });
        const ex = parseSheetExtras(exml, dxfs);
        if (ex.tabColor) sheet.tabColor = ex.tabColor;
        if (/<sheetView\b[^>]*showGridLines="(0|false)"/.test(exml)) sheet.showGridlines = false;
      }
      sheets.push(sheet);
      return;
    }
    const range = XLSX.utils.decode_range(ws['!ref']);
    const rows: Raw[][] = [];
    const shownRows: Raw[][] = [];
    let externalLinks = 0;
    const styles: Record<string, CellStyle> = {};
    for (const addr of Object.keys(ws)) {
      if (addr[0] === '!') continue;
      const cell = ws[addr] as XLSX.CellObject & { F?: string };
      const a = XLSX.utils.decode_cell(addr);
      // comments/notes and hyperlinks
      const cm = (cell as { c?: { t?: string }[] }).c;
      if (cm?.length) { const t = cm.map(x => x.t ?? '').join('\n').trim(); if (t) (sheet.notes ??= {})[cellKey(a.r, a.c)] = t; }
      const ln = (cell as { l?: { Target?: string } }).l;
      if (ln?.Target && !ln.Target.startsWith('#')) (sheet.links ??= {})[cellKey(a.r, a.c)] = ln.Target;
      else if (ln?.Target) facts.internalLinks++;
      let v: Raw = null;
      // a cell an array formula spilled into: Excel saves the spilled value there as a plain cell,
      // but here the formula fills it again, so a value left in the cell would block the spill (#SPILL!)
      const arrayRange = (cell as { F?: string }).F;
      if ((cell.f === undefined || cell.f === '') && arrayRange && spillOwner(ws, arrayRange, a)) {
        const shown = cell.t === 'n' || cell.t === 's' || (cell.t as string) === 'str' || cell.t === 'b' ? cell.v : undefined;
        if (shown !== undefined && shown !== '') (shownRows[a.r] ||= [])[a.c] = shown as Raw;
        if (cell.z && cell.z !== 'General' && typeof cell.z === 'string') styles[cellKey(a.r, a.c)] = { nf: /^m{1,2}\/d{1,2}\/y{2,4}$/i.test(cell.z) ? 'dd-mm-yyyy' : cell.z };
        continue;
      }
      if (cell.f !== undefined && cell.f !== '') {
        const fx = String(cell.f).replace(/_xlfn\.|_xlws\.|_xlpm\.|_xleta\./gi, '');
        v = '=' + fx;
        facts.formulas++;
        if ((cell as { F?: string }).F) arrayCells.n++;
        else if (plainRange.length < 50_000) plainRange.push({ sheet: name, r: a.r, c: a.c });
        // the value Excel last showed, so headings and data made by formulas are read as what they say
        const shown = cell.t === 'n' || cell.t === 's' || (cell.t as string) === 'str' || cell.t === 'b' ? cell.v : undefined;
        if (shown !== undefined && shown !== '') (shownRows[a.r] ||= [])[a.c] = shown as Raw;
        // and to check MeeBI's result against
        const excel: Raw | undefined = shown !== undefined ? (shown as Raw) : cell.t === 'e' && cell.w ? '=' + cell.w : undefined;
        if (excel !== undefined && !EXTERNAL_REF.test(fx)) { savedCount++; if (saved.length < SAVED_LIMIT) saved.push({ sheet: name, r: a.r, c: a.c, excel }); }
        // a formula reading another workbook ([1]Sheet!A1) can't be worked out here: keep the value Excel last
        // showed, as Excel does for a link it can't update, so the figures and everything built on them stay right
        if (EXTERNAL_REF.test(fx)) { v = shown !== undefined && shown !== '' ? (shown as Raw) : cell.t === 'e' ? '=' + (cell.w ?? '#REF!') : null; externalLinks++; }
      } else if (cell.t === 'n') v = typeof cell.v === 'number' ? cell.v : Number(cell.v);
      else if (cell.t === 's' || (cell.t as string) === 'str') {
        v = cell.v === undefined || cell.v === '' ? null : String(cell.v);
        // a link's text is always saved as text; a link on a plain number ("2", not "0012") was a number
        if (ln?.Target && typeof v === 'string' && /^-?\d+(\.\d+)?$/.test(v) && String(Number(v)) === v) v = Number(v);
      } else if (cell.t === 'b') v = !!cell.v;
      else if (cell.t === 'e') v = '=' + (cell.w ?? '#N/A');
      else if (cell.t === 'd') v = cell.v instanceof Date ? (cell.v.getTime() - Date.UTC(1899, 11, 30)) / 86400000 : null;
      if (v === null && !cell.z) continue;
      (rows[a.r] ||= [])[a.c] = v;
      // a US-style short date from the file is shown day first, with two digits (dd-mm-yyyy)
      if (cell.z && cell.z !== 'General' && typeof cell.z === 'string') styles[cellKey(a.r, a.c)] = { nf: /^m{1,2}\/d{1,2}\/y{2,4}$/i.test(cell.z) ? 'dd-mm-yyyy' : cell.z };
      const fill = (cell as unknown as { s?: { patternType?: string; fgColor?: { rgb?: string } } }).s;
      if (fill?.patternType === 'solid' && fill.fgColor?.rgb) styles[cellKey(a.r, a.c)] = { ...(styles[cellKey(a.r, a.c)] || {}), bg: '#' + fill.fgColor.rgb.slice(-6) };
    }
    unwrapGoogleFormulas(rows, fn => registry.has(fn) && !GOOGLE_ONLINE.includes(fn));
    // functions MeeBI doesn't have (and VBA functions, which Excel marks _xludf.)
    for (let r = 0; r < rows.length; r++) {
      const row = rows[r];
      if (!row) continue;
      for (let c = 0; c < row.length; c++) {
        const f = row[c];
        if (typeof f !== 'string' || f[0] !== '=' || f[1] === '#') continue;
        for (const fn of functionNames(f)) {
          if (UNAVAILABLE.has(fn.toUpperCase())) {
            const u = unavailableFns.get(fn) ?? { cells: 0, where: [] };
            u.cells++;
            if (u.where.length < 5) u.where.push(cellName(name, r, c));
            unavailableFns.set(fn, u);
            continue;
          }
          if (known(fn)) continue;
          const u = unknownFns.get(fn) ?? { cells: 0, where: [] };
          u.cells++;
          if (u.where.length < 5) u.where.push(cellName(name, r, c));
          unknownFns.set(fn, u);
        }
      }
    }
    for (let r = 0; r < rows.length; r++) {
      if (!rows[r]) { rows[r] = []; continue; }
      const row = rows[r];
      for (let c = 0; c < row.length; c++) if (row[c] === undefined) row[c] = null;
    }
    if (externalLinks) rb.add('sources', 'changed', 'Formulas reading other workbooks', { count: externalLinks, detail: 'They show the values Excel last saved; the link to the other file is not kept.', where: [name] });
    if (externalLinks) warnings.push(`${sheet.name}: ${externalLinks.toLocaleString()} cell${externalLinks > 1 ? 's' : ''} read figures from another workbook; ${externalLinks > 1 ? 'their' : 'its'} last values were kept.`);
    sheet.rows = rows;
    sheet.styles = styles;
    if (shownRows.length) shownValues.set(sheet, shownRows);
    sheet.rowCount = Math.max(DEFAULT_ROWS, range.e.r + 50);
    sheet.colCount = Math.max(DEFAULT_COLS, range.e.c + 5);
    // merges
    sheet.merges = (ws['!merges'] || []).map(m => ({ r1: m.s.r, c1: m.s.c, r2: m.e.r, c2: m.e.c }));
    // column widths / hidden
    (ws['!cols'] || []).forEach((col, c) => {
      if (!col) return;
      // the width as the file wrote it (characters); SheetJS's wpx assumes a wider font than Excel's
      const chars = col.width ?? col.wch ?? (col.wpx !== undefined ? (col.wpx - 5) / 7 : undefined);
      if (chars !== undefined) sheet.colWidths[c] = charsToPx(chars);
      if (col.hidden) sheet.hiddenCols[c] = true;
    });
    (ws['!rows'] || []).forEach((row, r) => {
      if (!row) return;
      // hpt is the height in points as the file wrote it (SheetJS's hpx is the same number, not pixels)
      const pt = row.hpt ?? row.hpx;
      if (pt) sheet.rowHeights[r] = ptToPx(pt);
      if (row.hidden) sheet.hiddenRows[r] = true;
    });
    // Group/outline levels
    const rowLevels = readLevels(ws['!rows'] as never), colLevels = readLevels(ws['!cols'] as never);
    if (rowLevels) sheet.rowLevels = rowLevels;
    if (colLevels) sheet.colLevels = colLevels;
    // hidden sheets (Hidden: 1 hidden, 2 very hidden)
    if ((wb.Workbook?.Sheets?.[si] as { Hidden?: number } | undefined)?.Hidden) sheet.hidden = true;
    // XML-level extras: fonts/borders/alignment, freeze panes, tables
    const rid = (wb.Workbook?.Sheets?.[si] as { id?: string } | undefined)?.id;
    const target = rid ? wbRels[rid] : undefined;
    const sheetPath = target ? resolvePath('xl/workbook.xml', target) : `xl/worksheets/sheet${si + 1}.xml`;
    const sheetXml = fileText(files, sheetPath);
    if (sheetXml) {
      applyXmlStyles(sheet, sheetXml, xfStyles, unlockedXfs);
      if (sheetXml.length > 40_000_000) rb.add('formatting', 'skipped', 'Cell formatting on very large sheets', { detail: 'Fonts, fills, borders and alignment are not read from a sheet this size; number formats are.', where: [name] });
      for (const st of Object.values(sheet.styles)) { if (Object.keys(st).some(k => k !== 'nf')) facts.styled++; if (st.nf) facts.numFormats++; }
      if (/<sheetView\b[^>]*showGridLines="(0|false)"/.test(sheetXml)) sheet.showGridlines = false;
      const sparks = readSparklines(sheetXml, sname);
      // the richer reader keeps each group's options (colours, markers, axes); the other only counts for the report
      const withOptions = parseSparklines(sheetXml, sheet.name, () => newId('sp'));
      if (withOptions.length || sparks.sparklines.length) sheet.sparklines = withOptions.length ? withOptions : sparks.sparklines;
      rb.add('objects', 'preserved', 'Sparklines', { count: sparks.sparklines.length, where: [name] });
      rb.add('objects', 'skipped', 'Sparklines drawn from another sheet', { count: sparks.elsewhere, detail: 'A sparkline here reads numbers on its own sheet.', where: [name] });
      for (const k of condFormatKinds(sheetXml)) if (!READ_CF.has(k.kind)) rb.add('formatting', 'skipped', `Conditional formatting: ${CF_NAME[k.kind] ?? k.kind}`, { count: k.count, detail: 'MeeBI has no rule of this kind, so these rules were left out.', where: [name] });
      const ex = parseSheetExtras(sheetXml, dxfs);
      if (ex.tabColor) sheet.tabColor = ex.tabColor;
      if (ex.pageSetup) sheet.pageSetup = ex.pageSetup;
      applyProtection(sheet, ex);
      if (ex.condFormats.length) sheet.condFormats = ex.condFormats;
      const dvs = parseValidations(sheetXml);
      if (dvs.length) sheet.validations = dvs;
      const sheetRels = relsMap(fileText(files, sheetPath.replace(/([^/]+)$/, '_rels/$1.rels')));
      // threaded comments (Excel 365) replace the plain notes Excel writes for them
      for (const t of Object.values(sheetRels).filter(t => /threadedComment\d*\.xml$/i.test(t))) {
        const tx = fileText(files, resolvePath(sheetPath, t));
        const threads = tx ? readThreadedComments(tx, persons) : {};
        for (const k of Object.keys(threads)) if (sheet.notes) delete sheet.notes[k];
        if (Object.keys(threads).length) sheet.comments = { ...(sheet.comments ?? {}), ...threads };
      }
      if (sheet.notes && !Object.keys(sheet.notes).length) delete sheet.notes;
      if (Object.values(sheetRels).some(t => /pivotTable\d*\.xml$/i.test(t))) pivotParts.push({ sheetPath, sheetXml, rels: sheetRels, name });
      for (const m of sheetXml.matchAll(/<drawing\b[^>]*r:id="([^"]+)"/g)) if (sheetRels[m[1]]) drawings.push({ sheet, path: resolvePath(sheetPath, sheetRels[m[1]]) });
      for (const m of sheetXml.matchAll(/<tablePart\b[^>]*r:id="([^"]+)"/g)) {
        const t = sheetRels[m[1]];
        if (!t) continue;
        const txml = fileText(files, resolvePath(sheetPath, t));
        const head = txml ? /<table\b[^>]*>/.exec(txml)?.[0] : undefined;
        if (!head) continue;
        const ref = attr(head, 'ref');
        const rg = ref ? parseRange(ref) : null;
        if (!rg || attr(head, 'headerRowCount') === '0') { rb.add('tables', 'skipped', 'Excel tables with no heading row', { count: 1, detail: 'Their cells are kept as a plain range.', where: [`${attr(head, 'displayName') ?? attr(head, 'name') ?? 'a table'} on ${name}`] }); continue; }
        const totals = +(attr(head, 'totalsRowCount') ?? 0);
        const tt = totals ? readTotals(txml!, i => sheet.rows[rg.r2]?.[rg.c1 + i]) : undefined;
        tables.push({ sheetName: name, range: { ...rg, r2: rg.r2 - totals }, name: attr(head, 'displayName') ?? attr(head, 'name'), ...(tt ? { totals: tt } : {}) });
      }
    }
    applyPrintNames(sheet, wbNames, si);
    collapseColumnStyles(sheet);
    if (!Object.keys(sheet.colWidths).length) autoWidths(sheet);
    sheets.push(sheet);
  });

  // charts: each chart part in a sheet's drawing becomes a sheet chart over the same cells;
  // pictures, shapes and text boxes become sheet objects at the same place
  for (const d of drawings) {
    const xml = fileText(files, d.path);
    if (!xml) continue;
    const rels = relsMap(fileText(files, d.path.replace(/([^/]+)$/, '_rels/$1.rels')));
    const on = [d.sheet.name];
    for (const at of drawingCharts(xml, d.sheet)) {
      const target = rels[at.rid];
      const cx = target ? fileText(files, resolvePath(d.path, target)) : null;
      if (!cx) continue;
      if (/chartEx/i.test(target)) {
        // Excel 2016 kinds: waterfall, treemap, sunburst, funnel, histogram, Pareto, box and whisker
        const ex = parseChartExXml(cx);
        const ch = ex.chart ? toSheetChart(ex.chart, at, d.sheet, n => byOrigName.get(n.toLowerCase())) : null;
        if (ch) { (d.sheet.charts ??= []).push(ch); rb.add('charts', 'preserved', `${CHARTEX_NAME[ex.kind] ?? ex.kind} charts`, { count: 1, where: on }); }
        else rb.add('charts', 'skipped', `${CHARTEX_NAME[ex.kind] ?? 'Excel 2016'} charts`, { count: 1, detail: ex.kind === 'regionMap' ? 'Filled maps need Bing data that is not in the file; make one with Insert > Map.' : 'Its data could not be read from the file.', where: on });
        continue;
      }
      const rc = parseChartXml(cx);
      const ch = rc ? toSheetChart(rc, at, d.sheet, n => byOrigName.get(n.toLowerCase())) : null;
      if (ch) {
        (d.sheet.charts ??= []).push(ch);
        rb.add('charts', 'preserved', 'Charts', { count: 1, where: on });
        const kinds = [...cx.matchAll(/<(?:c:)?(bar3DChart|line3DChart|area3DChart|pie3DChart|ofPieChart|stockChart|surface3?D?Chart)\b/g)].map(m => m[1]);
        if (kinds.some(k => /3D/.test(k))) rb.add('charts', 'changed', '3D charts', { count: 1, detail: 'Drawn flat, with the same data and type.', where: on });
        if (kinds.includes('ofPieChart')) rb.add('charts', 'changed', 'Pie of pie and bar of pie charts', { count: 1, detail: 'Drawn as one pie.', where: on });
        if (kinds.includes('stockChart')) rb.add('charts', 'changed', 'Stock charts', { count: 1, detail: 'Drawn as a line chart with markers.', where: on });
        if (/<(?:c:)?pivotSource\b/.test(cx)) rb.add('charts', 'changed', 'PivotCharts', { count: 1, detail: 'Drawn from the PivotTable\'s cells as an ordinary chart; its field buttons are not shown.', where: on });
      } else if (/<(?:c:)?surface(?:3D)?Chart\b/.test(cx)) rb.add('charts', 'skipped', 'Surface charts', { count: 1, detail: 'MeeBI has no surface chart; try a heat map over the same cells.', where: on });
      else { rb.add('charts', 'skipped', 'Charts with no cell references', { count: 1, detail: 'The chart holds typed-in numbers only, so there is nothing on the sheet to draw it from.', where: on }); warnings.push(`A chart on ${d.sheet.name} has no cell references, so it was left out.`); }
    }
    const got = drawingContents(xml, d.sheet);
    for (const p of got.pictures) {
      const target = rels[p.rid];
      const path = target ? resolvePath(d.path, target) : '';
      const raw = path ? files?.[path]?.content : undefined;
      const bytes = raw === undefined || typeof raw === 'string' ? null : raw instanceof Uint8Array ? raw : new Uint8Array(raw);
      const src = bytes ? pictureUrl(path, bytes) : null;
      if (!src) { rb.add('objects', 'skipped', 'Pictures in Windows formats (EMF, WMF, TIFF)', { count: 1, detail: 'A browser can\'t draw these; save the picture as PNG or JPEG and insert it again.', where: on }); continue; }
      (d.sheet.objects ??= []).push({ id: newId('obj'), kind: 'picture', x: p.x, y: p.y, w: p.w, h: p.h, src, ...(p.alt ? { alt: p.alt } : {}) });
      rb.add('objects', 'preserved', 'Pictures', { count: 1, where: on });
    }
    if (got.objects.length) d.sheet.objects = [...(d.sheet.objects ?? []), ...got.objects];
    rb.add('objects', 'preserved', 'Shapes', { count: got.objects.filter(o => o.kind === 'shape').length, where: on });
    rb.add('objects', 'preserved', 'Text boxes', { count: got.objects.filter(o => o.kind === 'textbox').length, where: on });
    if (got.reshaped.length) rb.add('objects', 'changed', 'Shapes MeeBI doesn\'t have', { count: got.reshaped.length, detail: `Drawn as rectangles with their text (${[...new Set(got.reshaped)].join(', ')}).`, where: on });
    rb.add('objects', 'skipped', 'Grouped shapes', { count: got.groups, detail: 'Ungroup them in Excel before saving to bring the pieces in.', where: on });
    rb.add('objects', 'skipped', 'Other drawn objects (ink, embedded frames)', { count: got.other, where: on });
    rb.add('objects', 'skipped', 'Shapes that run a macro', { count: got.controls, detail: 'Macros can\'t run here; add a button under Insert > Button that runs an automation instead.', where: on });
  }

  // PivotTables: read now, placed over their source when the workbook is put together
  const pivots = pivotParts.flatMap(p => readSheetPivots(path => fileText(files, path), p.sheetPath, p.sheetXml, p.rels, p.name, n => byOrigName.get(n.toLowerCase())?.name, resolvePath));

  const fileTables = tables.length;
  // a workbook saved with the 1904 date system (old Mac Excel) counts days from 1904
  if ((wb.Workbook?.WBProps as { date1904?: boolean } | undefined)?.date1904) {
    const n = shiftDates1904(sheets);
    if (n) { warnings.push(`This workbook uses the 1904 date system (from Excel for Mac): ${n.toLocaleString()} date${n === 1 ? ' was' : 's were'} moved to the usual 1900 system, so they show the same days as in Excel.`); rb.add('data', 'changed', 'Dates from the 1904 date system', { count: n }); }
  }
  const done = finishImport(sheets, tables, warnings, dateOrder, pivots, rb);
  const names = workbookNames(wb);
  const vbaProject = vbaOf(files, warnings);
  const workbookXml = fileText(files, 'xl/workbook.xml');
  const workbookProtection = parseWorkbookProtection(workbookXml);
  const model = readDataModel(workbookXml);

  // ── the report ──
  const paths = files ? Object.keys(files).map(p => p.replace(/^\//, '')) : [];
  const zipped = paths.some(p => /^xl\//.test(p));
  const format = paths.includes('xl/vbaProject.bin') ? 'xlsm' : zipped ? 'xlsx' : paths.some(p => /^content\.xml$/.test(p)) || (wb as { bookType?: string }).bookType === 'ods' ? 'ods' : 'xls';
  for (const sh of sheets) for (const row of sh.rows) if (row) for (const v of row) if (v !== null && v !== undefined && v !== '') facts.cells++;
  rb.add('data', 'preserved', 'Filled cells', { count: facts.cells, detail: 'Values, text, dates and formulas.' });
  // formulas
  rb.add('formulas', 'preserved', 'Formula cells', { count: facts.formulas, detail: 'Kept as formulas that recalculate here.' });
  rb.add('formulas', 'preserved', 'Array and spilled formulas', { count: arrayCells.n });
  for (const [fn, u] of [...unknownFns].sort((x, y) => y[1].cells - x[1].cells)) {
    const udf = /^_XLUDF\./i.test(fn);
    rb.add('formulas', 'unsupported', udf ? `VBA function ${fn.replace(/^_xludf\./i, '')}` : `Function ${fn}`, { count: u.cells, detail: udf ? 'A function written in the file\'s VBA; it shows #NAME? here. Write it as a custom formula or a LAMBDA name instead.' : 'MeeBI doesn\'t have this function yet, so these cells show #NAME?.', where: u.where });
  }
  for (const [fn, u] of [...unavailableFns].sort((x, y) => y[1].cells - x[1].cells)) {
    rb.add('formulas', 'unsupported', `Function ${fn.toUpperCase()}`, { count: u.cells, detail: `These cells show #N/A in MeeBI: ${UNAVAILABLE.get(fn.toUpperCase())}`, where: u.where });
  }
  // formatting
  rb.add('formatting', 'preserved', 'Number formats', { count: facts.numFormats, detail: 'Cells with a number, date, currency or percent format.' });
  rb.add('formatting', 'preserved', 'Fonts, fills, borders and alignment', { count: facts.styled, detail: 'Cells with their own look.' });
  if (!zipped && facts.cells) rb.add('formatting', 'skipped', `Fonts, borders and alignment of .${format} files`, { detail: `Only number formats and solid fills are read from this kind of file. Save it as .xlsx in Excel to bring the rest.` });
  const cfs = sheets.reduce((n, sh) => n + sh.condFormats.length, 0);
  rb.add('formatting', 'preserved', 'Conditional formatting rules', { count: cfs, where: sheets.filter(sh => sh.condFormats.length).map(sh => sh.name) });
  const noGrid = sheets.filter(sh => sh.showGridlines === false);
  rb.add('formatting', 'preserved', 'Sheets with gridlines hidden', { count: noGrid.length, where: noGrid.map(sh => sh.name) });
  if (/<gradientFill\b/.test(fileText(files, 'xl/styles.xml') ?? '')) rb.add('formatting', 'changed', 'Gradient fills', { detail: 'Cells filled with a gradient show without it.' });
  // tables and names
  rb.add('tables', 'preserved', 'Excel tables', { count: fileTables, detail: 'With their names, so structured references keep working.', where: tables.slice(0, fileTables).map(t => `${t.name ?? 'Table'} on ${t.sheetName}`) });
  const totalsTables = tables.slice(0, fileTables).filter(t => t.totals).length;
  rb.add('tables', 'preserved', 'Total rows', { count: totalsTables });
  rb.add('names', 'preserved', 'Named ranges and formulas', { count: names.length, where: names.slice(0, 10).map(n => n.name) });
  const allNames = (wb.Workbook?.Names ?? []) as { Name: string; Ref: string; Sheet?: number; Hidden?: boolean }[];
  const spelled = new Map<string, number>();
  for (const n of allNames) if (n.Name && !n.Name.startsWith('_xlnm')) spelled.set(n.Name.toLowerCase(), (spelled.get(n.Name.toLowerCase()) ?? 0) + 1);
  const scoped = allNames.filter(n => n.Name && !n.Name.startsWith('_xlnm') && n.Sheet !== undefined);
  const keptScoped = scoped.filter(n => spelled.get(n.Name.toLowerCase()) === 1 && !n.Hidden && !/#REF!/.test(n.Ref));
  const lostScoped = scoped.filter(n => !keptScoped.includes(n));
  rb.add('names', 'changed', 'Names that belong to one sheet, kept for the whole workbook', { count: keptScoped.length, detail: 'No other name has the same spelling, so formulas that use them work as before.', where: keptScoped.slice(0, 10).map(n => `${n.Name} (${wb.SheetNames[n.Sheet!] ?? 'a sheet'})`) });
  rb.add('names', 'skipped', 'Names that belong to one sheet', { count: lostScoped.length, detail: 'The same name means different cells on different sheets, which MeeBI names (one per workbook) cannot hold; formulas that use them show #NAME?. Add them under Formulas > Name Manager with distinct names.', where: lostScoped.slice(0, 10).map(n => `${n.Name} (${wb.SheetNames[n.Sheet!] ?? 'a sheet'})`) });
  const broken = allNames.filter(n => n.Name && !n.Name.startsWith('_xlnm') && n.Sheet === undefined && !n.Hidden && /#REF!/.test(n.Ref));
  rb.add('names', 'skipped', 'Names that point at deleted cells (#REF!)', { count: broken.length, where: broken.slice(0, 10).map(n => n.Name) });
  rb.add('names', 'skipped', 'Hidden names', { count: allNames.filter(n => n.Name && !n.Name.startsWith('_xlnm') && n.Hidden && n.Sheet === undefined).length, detail: 'Names Excel or an add-in hid; they are usually internal.' });
  const printAreas = sheets.filter(sh => sh.pageSetup?.area || sh.pageSetup?.repeatRows);
  // validation, notes, links
  const dvs = sheets.reduce((n, sh) => n + (sh.validations?.length ?? 0), 0);
  rb.add('validation', 'preserved', 'Data validation rules', { count: dvs, where: sheets.filter(sh => sh.validations?.length).map(sh => sh.name) });
  const notes = sheets.reduce((n, sh) => n + Object.keys(sh.notes ?? {}).length, 0);
  const threads = sheets.reduce((n, sh) => n + Object.keys(sh.comments ?? {}).length, 0);
  const links = sheets.reduce((n, sh) => n + Object.keys(sh.links ?? {}).length, 0);
  rb.add('notes', 'preserved', 'Notes', { count: notes });
  rb.add('notes', 'preserved', 'Threaded comments', { count: threads, detail: 'With their replies, authors and resolved state.' });
  rb.add('notes', 'preserved', 'Hyperlinks to web pages and files', { count: links });
  rb.add('notes', 'skipped', 'Links to a place in the workbook', { count: facts.internalLinks, detail: 'Links that jump to another sheet or cell are left out; their text stays.' });
  // pictures, controls and the rest of the file
  const inv = inventory(paths, path => fileText(files, path), path => { const c = files?.[path]?.content; return c === undefined || typeof c === 'string' ? null : c instanceof Uint8Array ? c : new Uint8Array(c); });
  rb.add('objects', 'skipped', 'Slicers', { count: inv.slicers, detail: 'Add slicers again under Insert > Slicer; they filter tables and PivotTables here.' });
  rb.add('objects', 'skipped', 'Timelines', { count: inv.timelines, detail: 'Add them again under Insert > Timeline.' });
  rb.add('objects', 'skipped', 'Form controls (check boxes, buttons, lists)', { count: inv.formControls, detail: 'In-cell check boxes are kept; for buttons use Insert > Button with an automation.' });
  rb.add('objects', 'skipped', 'ActiveX controls', { count: inv.activeX });
  rb.add('objects', 'skipped', 'Embedded documents (OLE objects)', { count: inv.embeddings, detail: 'Files placed inside the workbook, such as Word or PDF documents.' });
  rb.add('charts', 'skipped', 'Chart sheets', { count: inv.chartsheets, detail: 'A chart on a sheet of its own; move it onto a worksheet in Excel to bring it in.' });
  // macros
  if (vbaProject) {
    rb.add('macros', 'preserved', 'VBA project', { detail: 'Kept in the workbook and written back when you export as .xlsm.' });
    rb.add('macros', 'unsupported', 'Running VBA macros', { detail: 'VBA can\'t run here: write new macros in Python or JavaScript under Developer > Macros.' });
  }
  rb.add('macros', 'unsupported', 'Excel 4 macro sheets', { count: inv.macroSheets, detail: 'Their cells are read as a sheet; the macros don\'t run.' });
  rb.add('macros', 'skipped', 'Dialog sheets', { count: inv.dialogSheets });
  // sources: other files, queries and connections
  rb.add('sources', 'changed', 'Links to other workbooks', { count: inv.externalLinks, detail: 'The values from the other files are kept as they were last saved.' });
  if (inv.powerQuery) rb.add('sources', 'unsupported', 'Power Query queries', { detail: 'The query steps are not read; the tables they loaded onto sheets are. Rebuild a refreshable query under Data > Get data.' });
  rb.add('sources', 'skipped', 'Data connections', { count: inv.connections, detail: 'Connections to databases, files or the web are not refreshed from here.' });
  rb.add('sources', 'changed', 'Query tables', { count: inv.queryTables, detail: 'Their last loaded rows are kept as cells.' });
  // relationships and the data model
  if (inv.dataModel) rb.add('relationships', 'unsupported', 'Power Pivot data model', { detail: 'Its measures (DAX), calculated columns and tables that are only in the model can\'t be read from the file. Tables on sheets come in, and measures can be written again under Model > New measure.' });
  if (model.tables.length) rb.add('relationships', 'preserved', 'Data model tables found on sheets', { count: model.tables.filter(t => tables.some(x => x.name?.toLowerCase() === t.toLowerCase())).length });
  // layout
  const hidden = sheets.filter(sh => sh.hidden);
  rb.add('layout', 'preserved', 'Sheets', { count: sheets.length });
  rb.add('layout', 'preserved', 'Hidden sheets', { count: hidden.length, where: hidden.map(sh => sh.name) });
  rb.add('layout', 'preserved', 'Merged cells', { count: sheets.reduce((n, sh) => n + sh.merges.length, 0) });
  rb.add('layout', 'preserved', 'Frozen panes', { count: sheets.filter(sh => sh.freeze.rows || sh.freeze.cols).length });
  rb.add('layout', 'preserved', 'Grouped rows and columns', { count: sheets.filter(sh => sh.rowLevels || sh.colLevels).length });
  rb.add('layout', 'preserved', 'Column widths and row heights', { count: sheets.filter(sh => Object.keys(sh.colWidths).length || Object.keys(sh.rowHeights).length).length });
  rb.add('layout', 'preserved', 'Print setup (areas, repeated rows, page breaks)', { count: printAreas.length + sheets.filter(sh => !printAreas.includes(sh) && (sh.pageSetup?.rowBreaks?.length || sh.pageSetup?.colBreaks?.length)).length });
  rb.add('layout', 'preserved', 'Tab colours', { count: sheets.filter(sh => sh.tabColor).length });
  // protection
  rb.add('protection', 'preserved', 'Protected sheets', { count: sheets.filter(sh => sh.protected).length, detail: 'With their password and what stays allowed.' });
  rb.add('protection', 'preserved', 'Allow Edit Ranges', { count: sheets.reduce((n, sh) => n + (sh.allowRanges?.length ?? 0), 0) });
  if (workbookProtection?.structure) rb.add('protection', 'preserved', 'Workbook structure protection');

  return {
    ...done, ...(pivots.length ? { pivots } : {}), names, vbaProject, workbookProtection,
    ...(model.relationships.length ? { modelRelationships: model.relationships } : {}),
    report: rb.build('', format, sheets.length), savedResults: saved, savedResultCount: savedCount, plainRangeFormulas: plainRange,
  };
}

/** How many saved formula results are kept to check against (the check itself stops at FORMULA_CHECK_LIMIT). */
const SAVED_LIMIT = 50_000;

/** Excel words that look like functions but are part of the formula language. */
const SPECIAL_FORMS = new Set(['LET', 'LAMBDA', 'IF', 'IFS', 'IFERROR', 'IFNA', 'CHOOSE', 'SWITCH', 'AND', 'OR', 'NOT', 'TRUE', 'FALSE']);

/** Function names a formula calls (uppercase), skipping text in quotes and sheet names. */
export function functionNames(formula: string): string[] {
  const body = formula.replace(/"(?:[^"]|"")*"/g, '""').replace(/'(?:[^']|'')*'!/g, 'S!');
  const out = new Set<string>();
  for (const m of body.matchAll(/(?<![A-Za-z0-9_.!\]$])([A-Za-z_][A-Za-z0-9_.]*)(?=\s*\()/g)) out.add(m[1].toUpperCase());
  return [...out];
}

/**
 * A found block is data worth a table, not a note: it has two records or more,
 * some filled cells under its headings, and is more than a list of remarks
 * ("A | check the LC opened", a one-column list of sentences).
 */
export function worthATable(sheet: Sheet, rg: Range): boolean {
  const rows = rg.r2 - rg.r1;
  if (rows < 2) return false;
  const kinds: ('num' | 'text' | 'empty')[] = [];
  let words = 0, texts = 0;
  for (let c = rg.c1; c <= rg.c2; c++) {
    let n = 0, t = 0;
    for (let r = rg.r1 + 1; r <= rg.r2; r++) {
      const v = sheet.rows[r]?.[c];
      if (v === null || v === undefined || v === '') continue;
      if (typeof v === 'number') n++;
      else if (typeof v === 'string' && !v.startsWith('=')) { t++; texts++; if (v.trim().split(/\s+/).length >= 3) words++; }
      else n++;
    }
    kinds.push(n + t === 0 ? 'empty' : n >= t ? 'num' : 'text');
  }
  const filledCols = kinds.filter(k => k !== 'empty').length;
  if (!filledCols) return false;
  // remarks: only text, mostly sentences, in one column (beside an empty outline column at most)
  if (!kinds.includes('num') && filledCols === 1 && texts && words >= texts * 0.5) return false;
  // a few rows of text with no numbers and most columns empty is a note block, not data
  if (!kinds.includes('num') && rows < 3 && filledCols < kinds.length) return false;
  return true;
}

/** A reference to another workbook inside a formula: [1]Sheet!A1, '[Book.xlsx]Sheet'!A1, 'C:\\path\\[Book.xlsx]Sheet'!A1. */
const EXTERNAL_REF = /'[^']*\[[^\]]+\][^']*'!|(?:^|[=(,+\-*/&<>:;\s])\[[^\]]+\][A-Za-z0-9_.]+!/;

/** Cached results of formula cells, per imported sheet (row → column → value). */
const shownValues = new WeakMap<Sheet, Raw[][]>();

/** The sheet as Excel last showed it: formulas replaced by the value they had, for finding tables. */
function asShown(sheet: Sheet): Sheet {
  const shown = shownValues.get(sheet);
  if (!shown) return sheet;
  const rows = sheet.rows.slice();
  shown.forEach((vals, r) => {
    if (!vals) return;
    const row = (rows[r] ?? []).slice();
    vals.forEach((v, c) => { if (v !== undefined && typeof row[c] === 'string' && (row[c] as string).startsWith('=')) row[c] = v; });
    rows[r] = row;
  });
  return { ...sheet, rows };
}

const REF_RE = /(?<![\w.$])(?:'((?:[^']|'')+)'|([A-Za-z_][\w.]*))?(!)?\$?([A-Z]{1,3})\$?(\d+)(?::\$?([A-Z]{1,3})\$?(\d+))?(?![\w(])/g;

/** Whether a found block's heading row holds a formula, or a date or number that some formula in the workbook reads. */
export function headingFeedsFormulas(sheets: Sheet[], sheet: Sheet, rg: Range): boolean {
  const head = sheet.rows[rg.r1] ?? [];
  let figures = false;
  for (let c = rg.c1; c <= rg.c2; c++) {
    const v = head[c];
    if (typeof v === 'string' && v.startsWith('=')) return true;
    if (typeof v === 'number' || typeof v === 'boolean') figures = true;
  }
  if (!figures) return false;
  const row = rg.r1 + 1;
  for (const s of sheets) {
    for (const r of s.rows) {
      if (!r) continue;
      for (const v of r) {
        if (typeof v !== 'string' || v.charCodeAt(0) !== 61) continue;
        // strings in the formula are not references ("<="&B$1 keeps its B$1)
        const f = v.replace(/"(?:[^"]|"")*"/g, '""');
        REF_RE.lastIndex = 0;
        let m: RegExpExecArray | null;
        while ((m = REF_RE.exec(f))) {
          const named = m[1] !== undefined ? m[1].replace(/''/g, "'") : m[2];
          if (named !== undefined && !m[3]) continue; // a function or name, not a sheet prefix
          const target = named !== undefined ? named : s.name;
          if (target.toLowerCase() !== sheet.name.toLowerCase()) continue;
          const c1 = lettersToCol(m[4]), r1 = +m[5];
          const c2 = m[6] ? lettersToCol(m[6]) : c1, r2 = m[7] ? +m[7] : r1;
          if (Math.min(r1, r2) <= row && Math.max(r1, r2) >= row && Math.min(c1, c2) <= rg.c2 && Math.max(c1, c2) >= rg.c1) return true;
        }
      }
    }
  }
  return false;
}

/** Whether a heading row, as it shows, names every column once. */
function distinctHeadings(sheet: Sheet, rg: Range): boolean {
  const seen = new Set<string>();
  for (let c = rg.c1; c <= rg.c2; c++) {
    const v = sheet.rows[rg.r1]?.[c];
    if (v === null || v === undefined || v === '' || (typeof v === 'string' && v.startsWith('='))) return false;
    const nf = typeof v === 'number' ? sheet.styles[`${rg.r1}:${c}`]?.nf ?? sheet.colStyles[c]?.nf : undefined;
    const h = (nf && isDateFormat(nf) ? shownHeading(v as number, nf) : String(v)).trim().toLowerCase();
    if (!h || seen.has(h)) return false;
    seen.add(h);
  }
  return true;
}

/** Tables the file doesn't define are found, and numbers or dates stored as text become real ones. */
function finishImport(sheets: Sheet[], tables: ImportedTable[], warnings: string[], dateOrder: 'dmy' | 'mdy', pivots: ImportedPivot[] = [], rb?: ReportBuilder): { sheets: Sheet[]; tables: ImportedTable[]; warnings: string[] } {
  // auto-detect tables where the file defines none (the cells a PivotTable fills are not a table)
  for (const s of sheets) {
    // a hidden sheet is the workbook's own working: it stays for formulas but is not data to analyse
    if (s.hidden) continue;
    const existing = [...tables.filter(t => t.sheetName === s.name).map(t => t.range), ...pivotAreas(pivots, s.name)];
    const shown = asShown(s);
    for (const d of detectTables(shown, existing)) {
      const cells = (d.range.r2 - d.range.r1 + 1) * (d.range.c2 - d.range.c1 + 1);
      if (cells < 4 || !worthATable(shown, d.range)) continue;
      // a model's heading row of months or years that formulas read (SUMIFS by month, EDATE chains) keeps its cells:
      // turning them into text headings would break every formula that reads them
      const keepHeadings = headingFeedsFormulas(sheets, s, d.range);
      // its heading cells stay as they are (formulas keep reading them); a heading shown twice or as an error is
      // named by its place in the table (Column93), so the block can still be analysed like any other table
      if (keepHeadings && !distinctHeadings(shown, d.range)) {
        rb?.add('tables', 'preserved', 'Calculated headings kept as they are', { count: 1, detail: 'Their heading row holds dates, numbers or formulas that other formulas read, so those cells are not changed. Headings that repeat or show an error are named by their place.', where: [`${d.title ?? 'Block'} on ${s.name}`] });
      }
      tables.push({ sheetName: s.name, range: d.range, name: d.title, detected: true, ...(d.headers && !keepHeadings ? { headers: d.headers } : {}), ...(keepHeadings ? { keepHeadings } : {}) });
      rb?.add('tables', 'changed', 'Tables found in plain ranges', { count: 1, detail: 'Blocks of data with headings that the file doesn\'t mark as tables are made into tables, so they can be analysed and linked.', where: [`${d.title ?? 'Table'} on ${s.name}`] });
      if (d.headers) rb?.add('tables', 'changed', 'Two-row headings joined into one', { count: 1, where: [`${d.title ?? 'Table'} on ${s.name}`] });
    }
  }
  // numbers and dates that were exported as text become real numbers and dates
  const shownCache = new Map<Sheet, Sheet>();
  const shownOf = (s: Sheet) => { let x = shownCache.get(s); if (!x) { x = asShown(s); shownCache.set(s, x); } return x; };
  for (const t of tables) {
    const s = sheets.find(x => x.name === t.sheetName);
    if (!s) continue;
    const fixes = fixColumnTypes(s, t.range, dateOrder);
    fixes.push(...serialDates(s, shownOf(s), t.range));
    if (fixes.length) rb?.add('data', 'changed', 'Numbers and dates stored as text', { count: fixes.length, detail: 'Columns read as real numbers or dates so they add up and sort.', where: fixes.map(f => `${f.column} as ${f.to === 'date' ? 'dates' : 'numbers'} (${s.name})`) });
    if (fixes.length) warnings.push(`Read ${fixes.map(f => `${f.column} as ${f.to === 'date' ? 'dates' : 'numbers'}`).join(', ')} (they were stored as text).`);
  }
  // a label merged down several rows of a table belongs to each of them, not just the first
  const filled = fillMergedLabels(sheets, tables);
  if (filled) { warnings.push(`${filled.toLocaleString()} cell${filled === 1 ? '' : 's'} under merged labels took the label, so totals by that column count every row.`); rb?.add('data', 'changed', 'Merged labels filled down', { count: filled, detail: 'A label merged over several rows of a table now sits in each row (the cells still show merged).' }); }
  if (!sheets.length) warnings.push('The file contains no sheets.');
  return { sheets, tables, warnings };
}

/** Days between Excel's 1900 and 1904 date systems. */
export const DAYS_1904 = 1462;

/** Move every date typed into a cell (a number shown with a date format) from the 1904 system to the 1900 one. */
export function shiftDates1904(sheets: Sheet[]): number {
  let n = 0;
  for (const sh of sheets) sh.rows.forEach((row, r) => row?.forEach((v, c) => {
    if (typeof v !== 'number') return;
    const nf = sh.styles[cellKey(r, c)]?.nf ?? sh.colStyles[c]?.nf;
    if (nf && isDateFormat(nf) && v >= 1) { row[c] = v + DAYS_1904; n++; }
  }));
  return n;
}

/** Fill the data cells under a merge inside a table with the merge's value. Returns how many were filled. */
export function fillMergedLabels(sheets: Sheet[], tables: ImportedTable[]): number {
  let n = 0;
  for (const t of tables) {
    const sh = sheets.find(x => x.name === t.sheetName);
    if (!sh?.merges?.length) continue;
    const rg = t.range;
    for (const m of sh.merges) {
      // only merges inside the data rows; a heading band above the data stays as it is
      if (m.r1 <= rg.r1 || m.r2 > rg.r2 || m.c1 < rg.c1 || m.c2 > rg.c2 || m.r2 === m.r1) continue;
      const v = sh.rows[m.r1]?.[m.c1];
      if (v === null || v === undefined || v === '' || (typeof v === 'string' && v.startsWith('='))) continue;
      // an amount merged over several rows is one amount, not one per row: copying it would multiply totals.
      // Only labels (text, dates, yes/no) are filled down; a number shown as a date is a label too.
      if (typeof v === 'number') {
        const nf = sh.styles[cellKey(m.r1, m.c1)]?.nf ?? sh.colStyles[m.c1]?.nf;
        if (!nf || !isDateFormat(nf)) continue;
      }
      for (let r = m.r1; r <= m.r2; r++) for (let c = m.c1; c <= m.c2; c++) {
        if (r === m.r1 && c === m.c1) continue;
        const row = (sh.rows[r] ??= []);
        if (row[c] === null || row[c] === undefined || row[c] === '') { row[c] = v; n++; }
      }
    }
  }
  return n;
}

const quoteSheet = (n: string) => (/^[A-Za-z_][A-Za-z0-9_.]*$/.test(n) ? n : `'${n.replace(/'/g, "''")}'`);

function workbookNames(wb: XLSX.WorkBook): NamedRange[] {
  // workbook-level defined names (skip Excel's internal _xlnm.* names and sheet-scoped ones)
  const names: NamedRange[] = [];
  const all = (wb.Workbook?.Names ?? []) as { Name: string; Ref: string; Sheet?: number; Hidden?: boolean }[];
  // a name that belongs to one sheet, and is the only name with that spelling, means the same
  // wherever it is used, so it is kept as a workbook name and formulas that use it keep working
  const count = new Map<string, number>();
  for (const n of all) if (n.Name && !n.Name.startsWith('_xlnm')) count.set(n.Name.toLowerCase(), (count.get(n.Name.toLowerCase()) ?? 0) + 1);
  for (const n of all) {
    if (!n.Name || n.Name.startsWith('_xlnm') || n.Hidden || /#REF!/.test(n.Ref)) continue;
    if (n.Sheet !== undefined && count.get(n.Name.toLowerCase()) !== 1) continue;
    let ref = n.Ref.replace(/^=/, '').replace(/_xlfn\.|_xlws\.|_xlpm\.|_xleta\./gi, '');
    // a sheet name's own refs (=$A$1 with no sheet) point at its sheet
    if (n.Sheet !== undefined && /^\$?[A-Z]{1,3}\$?\d+(:\$?[A-Z]{1,3}\$?\d+)?$/i.test(ref)) ref = `${quoteSheet(wb.SheetNames[n.Sheet] ?? '')}!${ref}`;
    names.push({ name: n.Name, ref });
  }
  return names;
}

function vbaOf(files: XlsxFiles | undefined, warnings: string[]): string | undefined {
  // an .xlsm's macros can't run here, but they are kept and written back on export
  const vba = files?.['xl/vbaProject.bin']?.content;
  const vbaProject = vba && typeof vba !== 'string' ? bytesToBase64(vba instanceof Uint8Array ? vba : new Uint8Array(vba)) : undefined;
  if (vbaProject) warnings.push('This file has VBA macros. They are kept and go back into the file when you export it (as .xlsm), but they can\'t run here: write new ones in Python or JavaScript under Developer > Macros.');
  return vbaProject;
}

/** Add imported sheets/tables to a workbook (replacing it when `replace`). */
export function mergeImport(base: Workbook, res: ImportResult, replace: boolean): Workbook {
  let wb: Workbook = replace ? { ...base, sheets: [], tables: [], relationships: [], measures: [], reports: [], pivots: [] } : base;
  if (res.vbaProject && (replace || !wb.vbaProject)) wb = { ...wb, vbaProject: res.vbaProject };
  if (replace) wb = { ...wb, protection: res.workbookProtection };
  // a "MeeBI Code" sheet (from an Excel export) goes back into the Code studio
  const code = takeCodeSheet(res.sheets);
  if (code.scripts.length) {
    res = { ...res, sheets: code.sheets, tables: res.tables.filter(t => code.sheets.some(s => s.name === t.sheetName)) };
    wb = mergeScripts(replace ? { ...wb, codeScripts: [] } : wb, code.scripts);
  }
  const nameMap = new Map<string, string>();
  const own = defaultCurrencyCode(wb.settings);
  const otherCurrencies = new Map<string, number>();
  // names already taken: the workbook's own, plus every incoming name that will keep its name,
  // so a renamed "Sales" can't become "Sales3" when another incoming sheet is "Sales3"
  const existingLow = new Set(wb.sheets.map(x => x.name.toLowerCase()));
  const taken = [...wb.sheets.map(x => x.name), ...res.sheets.filter(s => !existingLow.has(s.name.toLowerCase())).map(s => s.name)];
  const kept = new Set<string>();
  let newSheets = res.sheets.map(s => {
    const low = s.name.toLowerCase();
    const keeps = !existingLow.has(low) && !kept.has(low);
    const name = keeps ? s.name : uniqueName(s.name, taken);
    if (keeps) kept.add(low); else taken.push(name);
    nameMap.set(s.name, name);
    // currency formats keep the file's own currency: putting another symbol on the same numbers
    // would show euros as rupees. Workbook settings can switch them all (the numbers are not converted).
    for (const st of [...Object.values(s.styles), ...Object.values(s.colStyles)]) {
      const code = formatCurrencyCode(st?.nf);
      if (code && code !== own) otherCurrencies.set(code, (otherCurrencies.get(code) ?? 0) + 1);
    }
    return name === s.name ? s : { ...s, name };
  });
  // formulas inside the incoming sheets that name a renamed sheet (=Sales!A1) follow it to its new name,
  // otherwise they would read the workbook's own sheet of the old name
  const renames = new Map([...nameMap].filter(([a, b]) => a !== b));
  if (renames.size) {
    const moved = remapSheetRefs({ ...wb, sheets: newSheets, measures: [], names: res.names ?? [] }, renames);
    newSheets = moved.sheets;
    if (res.names) res = { ...res, names: moved.names };
  }
  wb = { ...wb, sheets: [...wb.sheets, ...newSheets] };
  for (const t of res.tables) {
    const sheet = wb.sheets.find(s => s.name === (nameMap.get(t.sheetName) ?? t.sheetName));
    if (!sheet) continue;
    // two-row report headings become one name per column ("Apr-26 Utilisation")
    if (t.headers?.length) {
      const sh = sheet;
      const rows = sh.rows.slice();
      const row = (rows[t.range.r1] ?? []).slice();
      t.headers.forEach((h, i) => { if (h) row[t.range.c1 + i] = h; });
      rows[t.range.r1] = row;
      wb = { ...wb, sheets: wb.sheets.map(x => (x.id === sh.id ? { ...sh, rows } : x)) };
    }
    // Excel-defined names are kept exactly so structured refs keep working
    const made = createTable(wb, sheet.id, t.range, t.name || sheet.name, { keepHeadings: t.keepHeadings });
    const extra: Partial<Table> = { ...(t.totals ? { totals: t.totals } : {}), ...(t.detected ? { detected: true, banded: false } : {}) };
    wb = Object.keys(extra).length ? { ...made.wb, tables: made.wb.tables.map(x => (x.id === made.table.id ? { ...x, ...extra } : x)) } : made.wb;
  }
  if (res.names?.length) {
    const have = new Set((wb.names ?? []).map(n => n.name.toLowerCase()));
    wb = { ...wb, names: [...(wb.names ?? []), ...res.names.filter(n => !have.has(n.name.toLowerCase()))] };
  }
  const rb = new ReportBuilder();
  if (res.pivots?.length) {
    const placed = placeImportedPivots(wb, res.pivots, n => nameMap.get(n) ?? n);
    wb = placed.wb;
    res.warnings.push(...placed.warnings.filter(w => !res.warnings.includes(w)));
    for (const o of placed.outcomes) {
      if (!o.live) rb.add('pivots', 'changed', 'PivotTables kept as saved values', { count: 1, detail: 'They show the figures Excel saved but don\'t refresh here.', where: [`${o.name} on ${o.sheet}: ${o.why}`] });
      else if (o.notes.length) rb.add('pivots', 'changed', 'Live PivotTables with differences', { count: 1, detail: 'Rebuilt over their source and refreshing, with these differences.', where: [`${o.name} on ${o.sheet}: ${o.notes.join('; ')}`] });
      else rb.add('pivots', 'preserved', 'Live PivotTables', { count: 1, detail: 'Rebuilt over their source with the same rows, columns, values, filters and layout; they refresh here.', where: [`${o.name} on ${o.sheet}`] });
    }
  }
  // the data model's relationships, between the tables that came in
  for (const mr of res.modelRelationships ?? []) {
    const find = (n: string) => wb.tables.find(t => t.name.toLowerCase() === n.toLowerCase());
    const from = find(mr.fromTable), to = find(mr.toTable);
    const label = `${mr.fromTable}[${mr.fromColumn}] → ${mr.toTable}[${mr.toColumn}]`;
    const has = (t: typeof from, c: string) => !!t && wb.sheets.some(sh => sh.id === t.sheetId && Array.from({ length: t.c2 - t.c1 + 1 }, (_, i) => String(sh.rows[t.headerRow]?.[t.c1 + i] ?? '').trim().toLowerCase()).includes(c.trim().toLowerCase()));
    if (!from || !to || !has(from, mr.fromColumn) || !has(to, mr.toColumn)) { rb.add('relationships', 'skipped', 'Relationships to tables only in the data model', { count: 1, detail: 'One side is not a table on a sheet, so there is nothing here to link.', where: [label] }); continue; }
    const col = (t: NonNullable<typeof from>, c: string) => { const sh = wb.sheets.find(x => x.id === t.sheetId)!; for (let i = t.c1; i <= t.c2; i++) { const h = String(sh.rows[t.headerRow]?.[i] ?? '').trim(); if (h.toLowerCase() === c.trim().toLowerCase()) return h; } return c; };
    const dup = wb.relationships.some(r => r.fromTable === from.id && r.toTable === to.id && r.fromColumn.toLowerCase() === mr.fromColumn.toLowerCase());
    if (!dup) wb = { ...wb, relationships: [...wb.relationships, { id: newId('rel'), fromTable: from.id, fromColumn: col(from, mr.fromColumn), toTable: to.id, toColumn: col(to, mr.toColumn), active: true }] };
    rb.add('relationships', 'preserved', 'Data model relationships', { count: 1, detail: 'Linked the same way here, many side to one side.', where: [label] });
  }
  if (!wb.sheets.length) wb = { ...wb, sheets: [createSheet('Sheet1')] };
  // a workbook always keeps one visible sheet
  if (wb.sheets.every(s => s.hidden)) wb = { ...wb, sheets: wb.sheets.map((s, i) => (i === 0 ? { ...s, hidden: undefined } : s)) };
  if (res.report) {
    // renamed sheets (adding to a workbook that has the same names) are reported and checked by their new names
    const renamed = [...nameMap].filter(([a, b]) => a !== b);
    if (renamed.length) rb.add('layout', 'changed', 'Sheets renamed', { count: renamed.length, detail: 'This workbook already had sheets with these names.', where: renamed.map(([a, b]) => `${a} → ${b}`) });
    if (res.savedResults && renamed.length) res.savedResults = res.savedResults.map(x => ({ ...x, sheet: nameMap.get(x.sheet) ?? x.sheet }));
    if (res.plainRangeFormulas && renamed.length) res.plainRangeFormulas = res.plainRangeFormulas.map(x => ({ ...x, sheet: nameMap.get(x.sheet) ?? x.sheet }));
    if (code.scripts.length) rb.add('data', 'preserved', 'MeeBI Code studio scripts', { count: code.scripts.length });
    if (otherCurrencies.size) rb.add('formatting', 'preserved', 'Currency formats in another currency', { count: [...otherCurrencies.values()].reduce((a, b) => a + b, 0), detail: `Amounts keep the file's currency (${[...otherCurrencies.keys()].join(', ')}), not this workbook's ${own}. Workbook settings can relabel them; the numbers are not converted.`, where: [...otherCurrencies.keys()] });
    res.report = { ...res.report, items: [...res.report.items, ...rb.items] };
    wb = addReport(wb, res.report);
  }
  return wb;
}
