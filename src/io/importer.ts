// File import: .xlsx/.xlsm/.xls/.ods via SheetJS (plus our own reading of the
// xlsx XML for fonts, borders, alignment, frozen panes and table
// definitions), and .csv/.tsv/.txt via the CSV parser.

import { readCsvFast, typeKernelGrid, kernelCell, loadCsvKernel } from './csvKernel';
import * as XLSX from 'xlsx';
import type { TotalFn, Raw, Sheet, CellStyle, Range, Workbook, BorderSpec, DataValidation, ValidationRule, NamedRange, FillPattern, LineStyle } from '../engine/types';

const PATTERN_NAMES = new Set(['gray125', 'gray0625', 'lightGray', 'mediumGray', 'darkGray', 'lightHorizontal', 'lightVertical', 'lightDown', 'lightUp', 'lightGrid', 'lightTrellis', 'darkHorizontal', 'darkVertical', 'darkDown', 'darkUp', 'darkGrid', 'darkTrellis']);
const LINE_NAMES = new Set(['hair', 'thin', 'dotted', 'dashed', 'dashDot', 'medium', 'mediumDashed', 'thick', 'double']);
import { createSheet, createTable, sanitizeSheetName, uniqueName, DEFAULT_ROWS, DEFAULT_COLS } from '../engine/workbook';
import { cellKey, parseRange, parseA1, newId } from '../engine/address';
import { parseSparklines } from '../engine/objects';
import { parseCsvText, typeGrid, decodeBytes, sepHint, detectDelimiter, detectColumnDateOrders, detectDecimalComma, fromDecimalComma, type TextEncodingName } from './csv';
import { formatValue } from '../engine/format';
import { detectTables } from './detect';
import { fixColumnTypes } from './typefix';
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
import { swapFormatsDeep, currencyByCode, defaultCurrencyCode } from '../engine/currency';
import { GOOGLE_ONLINE } from '../engine/formula/functions-google';
import { takeCodeSheet, mergeScripts } from './codeExport';

export interface ImportedTable { sheetName: string; range: Range; name?: string; totals?: Record<string, TotalFn>; /** column names to write into the heading row (two-row report headings) */ headers?: string[] }
export interface ImportResult { sheets: Sheet[]; tables: ImportedTable[]; warnings: string[]; names?: NamedRange[]; /** VBA project of an .xlsm (base64), kept to write back */ vbaProject?: string; /** Protect Workbook (structure) */ workbookProtection?: WorkbookProtection; /** Excel PivotTables, placed when the workbook is put together */ pivots?: ImportedPivot[] }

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
    return res;
  }
  if ((ext === 'xlsx' || ext === 'xlsm') && buf.length >= FAST_XLSX_BYTES) {
    try {
      const fast = await importBigSpreadsheet(buf, dateOrder === 'mdy' ? 'mdy' : 'dmy', progress);
      if (fast) return fast;
    } catch { /* the general reader below handles anything unusual */ }
  }
  progress(0.1, 'Reading the workbook');
  const res = importSpreadsheet(buf, dateOrder === 'mdy' ? 'mdy' : 'dmy');
  progress(0.95, 'Finishing');
  return res;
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
      const sparks = parseSparklines(outside, sheet.name, () => newId('sp'));
      if (sparks.length) sheet.sparklines = sparks;
    }
    applyPrintNames(sheet, fast.printNames, fast.sheets.indexOf(sheet));
    if (!Object.keys(sheet.colWidths).length) autoWidths(sheet);
  }
  const out = finishImport(fast.sheets, fast.tables, warnings, dateOrder);
  progress(0.97, 'Finishing');
  return { ...out, names: fast.names, workbookProtection: parseWorkbookProtection(fast.workbookXml) };
}

const DELIM_NAMES: Record<string, string> = { ',': 'comma', ';': 'semicolon', '\t': 'tab', '|': 'pipe', ':': 'colon' };
const ENC_NAMES: Record<string, string> = { 'utf-8': 'UTF-8', 'utf-16le': 'UTF-16', 'utf-16be': 'UTF-16 (big-endian)', 'windows-1252': 'Windows-1252' };

export function importCsv(text: string, baseName: string, fallbackOrder: 'dmy' | 'mdy' | 'ymd', delimiter?: string, encoding: TextEncodingName = 'utf-8'): ImportResult {
  if (text.charCodeAt(0) === 0xfeff) text = text.slice(1);
  const d = delimiter ?? sepHint(text) ?? detectDelimiter(text);
  // the Rust reader (when loaded) for anything sizeable; the same rows either way
  const fast = text.length > 100_000 ? readCsvFast(sepHint(text) ? text.slice(text.indexOf('\n') + 1) : text, d) : null;
  let grid: string[][] | null = fast ? null : parseCsvText(text, d);
  const head = fast ? fast.head : grid!;
  const orders = detectColumnDateOrders(head, fallbackOrder === 'mdy' ? 'mdy' : 'dmy');
  const decimalComma = detectDecimalComma(head, d);
  // decimal commas rewrite every cell first, which the TypeScript reader does
  if (fast && decimalComma) grid = parseCsvText(text, d);
  const { rows, colFormats } = fast && !decimalComma ? typeKernelGrid(fast, orders) : typeGrid(grid!, orders, 1, { decimalComma });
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
  const sheet = createSheet(sanitizeSheetName(baseName || 'Data'), rows);
  // a CSV can hold more than one table (blank rows between, or a second heading row);
  // then each table gets its own formats instead of one per column for the whole sheet
  const found = rows.length < 200_000 ? detectTables(sheet) : [];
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
    return { sheets: [sheet], tables, warnings };
  }
  for (const [c, f] of Object.entries(colFormats)) sheet.colStyles[+c] = { nf: f };
  autoWidths(sheet);
  const header = rows[0] ?? [];
  const tables: ImportedTable[] = [];
  if (rows.length > 1 && header.length) tables.push({ sheetName: sheet.name, range: { r1: 0, c1: 0, r2: rows.length - 1, c2: Math.max(0, header.length - 1) } });
  styleHeaderRow(sheet, 0, 0, Math.max(0, header.length - 1));
  return { sheets: [sheet], tables, warnings };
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
    if (vs.length === 1 || size > 200_000) { out.push(...vs); continue; }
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

export function importSpreadsheet(buf: Uint8Array, dateOrder: 'dmy' | 'mdy' = 'dmy'): ImportResult {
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

  wb.SheetNames.forEach((sname, si) => {
    const ws = wb.Sheets[sname];
    const name = uniqueName(sanitizeSheetName(sname), taken);
    taken.push(name);
    const sheet = createSheet(name, []);
    byOrigName.set(sname.toLowerCase(), sheet);
    if (!ws || !ws['!ref']) { sheets.push(sheet); return; }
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
      let v: Raw = null;
      if (cell.f !== undefined && cell.f !== '') {
        const fx = String(cell.f).replace(/_xlfn\.|_xlws\.|_xlpm\./gi, '');
        v = '=' + fx;
        // the value Excel last showed, so headings and data made by formulas are read as what they say
        const shown = cell.t === 'n' || cell.t === 's' || (cell.t as string) === 'str' || cell.t === 'b' ? cell.v : undefined;
        if (shown !== undefined && shown !== '') (shownRows[a.r] ||= [])[a.c] = shown as Raw;
        // a formula reading another workbook ([1]Sheet!A1) can't be worked out here: keep the value Excel last
        // showed, as Excel does for a link it can't update, so the figures and everything built on them stay right
        if (EXTERNAL_REF.test(fx)) { v = shown !== undefined && shown !== '' ? (shown as Raw) : cell.t === 'e' ? '=' + (cell.w ?? '#REF!') : null; externalLinks++; }
      } else if (cell.t === 'n') v = typeof cell.v === 'number' ? cell.v : Number(cell.v);
      else if (cell.t === 's' || (cell.t as string) === 'str') v = cell.v === undefined || cell.v === '' ? null : String(cell.v);
      else if (cell.t === 'b') v = !!cell.v;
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
    for (let r = 0; r < rows.length; r++) {
      if (!rows[r]) { rows[r] = []; continue; }
      const row = rows[r];
      for (let c = 0; c < row.length; c++) if (row[c] === undefined) row[c] = null;
    }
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
      const px = col.wpx ?? (col.wch !== undefined ? Math.round(col.wch * 7 + 5) : col.width !== undefined ? Math.round(col.width * 7 + 5) : undefined);
      if (px !== undefined) sheet.colWidths[c] = Math.max(20, Math.round(px * 1.1));
      if (col.hidden) sheet.hiddenCols[c] = true;
    });
    (ws['!rows'] || []).forEach((row, r) => {
      if (!row) return;
      if (row.hpx) sheet.rowHeights[r] = Math.max(16, Math.round(row.hpx * 1.1));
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
      const ex = parseSheetExtras(sheetXml, dxfs);
      if (ex.tabColor) sheet.tabColor = ex.tabColor;
      if (ex.pageSetup) sheet.pageSetup = ex.pageSetup;
      applyProtection(sheet, ex);
      if (ex.condFormats.length) sheet.condFormats = ex.condFormats;
      const dvs = parseValidations(sheetXml);
      if (dvs.length) sheet.validations = dvs;
      const sparks = parseSparklines(sheetXml, sheet.name, () => newId('sp'));
      if (sparks.length) sheet.sparklines = sparks;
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
        if (!rg || attr(head, 'headerRowCount') === '0') continue;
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

  // charts: each chart part in a sheet's drawing becomes a sheet chart over the same cells
  for (const d of drawings) {
    const xml = fileText(files, d.path);
    if (!xml) continue;
    const rels = relsMap(fileText(files, d.path.replace(/([^/]+)$/, '_rels/$1.rels')));
    for (const at of drawingCharts(xml, d.sheet)) {
      const target = rels[at.rid];
      const cx = target ? fileText(files, resolvePath(d.path, target)) : null;
      const rc = cx ? parseChartXml(cx) : null;
      const ch = rc ? toSheetChart(rc, at, d.sheet, n => byOrigName.get(n.toLowerCase())) : null;
      if (ch) (d.sheet.charts ??= []).push(ch);
      else if (cx) warnings.push(`A chart on ${d.sheet.name} has no cell references, so it was left out.`);
    }
  }

  // PivotTables: read now, placed over their source when the workbook is put together
  const pivots = pivotParts.flatMap(p => readSheetPivots(path => fileText(files, path), p.sheetPath, p.sheetXml, p.rels, p.name, n => byOrigName.get(n.toLowerCase())?.name, resolvePath));

  return { ...finishImport(sheets, tables, warnings, dateOrder, pivots), ...(pivots.length ? { pivots } : {}), names: workbookNames(wb), vbaProject: vbaOf(files, warnings), workbookProtection: parseWorkbookProtection(fileText(files, 'xl/workbook.xml')) };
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

/** Tables the file doesn't define are found, and numbers or dates stored as text become real ones. */
function finishImport(sheets: Sheet[], tables: ImportedTable[], warnings: string[], dateOrder: 'dmy' | 'mdy', pivots: ImportedPivot[] = []): { sheets: Sheet[]; tables: ImportedTable[]; warnings: string[] } {
  // auto-detect tables where the file defines none (the cells a PivotTable fills are not a table)
  for (const s of sheets) {
    // a hidden sheet is the workbook's own working: it stays for formulas but is not data to analyse
    if (s.hidden) continue;
    const existing = [...tables.filter(t => t.sheetName === s.name).map(t => t.range), ...pivotAreas(pivots, s.name)];
    const shown = asShown(s);
    for (const d of detectTables(shown, existing)) {
      const cells = (d.range.r2 - d.range.r1 + 1) * (d.range.c2 - d.range.c1 + 1);
      if (cells < 4 || !worthATable(shown, d.range)) continue;
      tables.push({ sheetName: s.name, range: d.range, name: d.title, ...(d.headers ? { headers: d.headers } : {}) });
    }
  }
  // numbers and dates that were exported as text become real numbers and dates
  for (const t of tables) {
    const s = sheets.find(x => x.name === t.sheetName);
    if (!s) continue;
    const fixes = fixColumnTypes(s, t.range, dateOrder);
    if (fixes.length) warnings.push(`Read ${fixes.map(f => `${f.column} as ${f.to === 'date' ? 'dates' : 'numbers'}`).join(', ')} (they were stored as text).`);
  }
  if (!sheets.length) warnings.push('The file contains no sheets.');
  return { sheets, tables, warnings };
}

function workbookNames(wb: XLSX.WorkBook): NamedRange[] {
  // workbook-level defined names (skip Excel's internal _xlnm.* names and sheet-scoped ones)
  const names: NamedRange[] = [];
  for (const n of (wb.Workbook?.Names ?? []) as { Name: string; Ref: string; Sheet?: number; Hidden?: boolean }[]) {
    if (!n.Name || n.Name.startsWith('_xlnm') || n.Sheet !== undefined || n.Hidden || /#REF!/.test(n.Ref)) continue;
    names.push({ name: n.Name, ref: n.Ref.replace(/^=/, '').replace(/_xlfn\.|_xlws\.|_xlpm\./gi, '') });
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
  const newSheets = res.sheets.map(s => {
    const name = uniqueName(s.name, wb.sheets.map(x => x.name));
    nameMap.set(s.name, name);
    // imported currency formats show the workbook's own currency (rupees unless changed)
    const sym = currencyByCode(defaultCurrencyCode(wb.settings))?.symbol ?? wb.settings.currency;
    const t = { ...s, styles: swapFormatsDeep(s.styles, sym), colStyles: swapFormatsDeep(s.colStyles, sym) };
    return name === s.name ? t : { ...t, name };
  });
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
    const made = createTable(wb, sheet.id, t.range, t.name || sheet.name);
    wb = t.totals ? { ...made.wb, tables: made.wb.tables.map(x => (x.id === made.table.id ? { ...x, totals: t.totals } : x)) } : made.wb;
  }
  if (res.names?.length) {
    const have = new Set((wb.names ?? []).map(n => n.name.toLowerCase()));
    wb = { ...wb, names: [...(wb.names ?? []), ...res.names.filter(n => !have.has(n.name.toLowerCase()))] };
  }
  if (res.pivots?.length) { const placed = placeImportedPivots(wb, res.pivots, n => nameMap.get(n) ?? n); wb = placed.wb; res.warnings.push(...placed.warnings.filter(w => !res.warnings.includes(w))); }
  if (!wb.sheets.length) wb = { ...wb, sheets: [createSheet('Sheet1')] };
  // a workbook always keeps one visible sheet
  if (wb.sheets.every(s => s.hidden)) wb = { ...wb, sheets: wb.sheets.map((s, i) => (i === 0 ? { ...s, hidden: undefined } : s)) };
  return wb;
}
