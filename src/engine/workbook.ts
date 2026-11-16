// Pure, immutable operations on workbooks and sheets.
//
// Every function returns new objects and shares untouched rows, which lets the
// calc engine detect edits by reference and keeps undo snapshots cheap.

import type { Workbook, Sheet, Raw, CellStyle, Range, Table, CondFormat, AutoFilter, DataValidation } from './types';
import { FILE_VERSION } from './types';
import { cellKey, parseKey, newId, colToLetters, quoteSheetName, SHEET_ROWS, SHEET_COLS, pastSheetEnd } from './address';
import { mapRefs, isFormula, shiftFormula, tokenize, structToString, type RefInfo, type RefPart } from './formula/parser';
import { formatValue, isDateFormat } from './format';
import type { Value, Scalar } from './types';
import { isError } from './types';

export const DEFAULT_ROWS = 200;
export const DEFAULT_COLS = 26;
export const DEFAULT_COL_WIDTH = 100;
export const DEFAULT_ROW_HEIGHT = 24;

export function createSheet(name: string, rows: Raw[][] = []): Sheet {
  return {
    id: newId('sh'), name, rows,
    styles: {}, colStyles: {}, colWidths: {}, rowHeights: {}, hiddenCols: {}, hiddenRows: {},
    merges: [], freeze: { rows: 0, cols: 0 }, condFormats: [],
    rowCount: Math.max(DEFAULT_ROWS, rows.length + 50),
    colCount: Math.max(DEFAULT_COLS, maxCols(rows) + 5),
  };
}

export function createWorkbook(name = 'Untitled workbook'): Workbook {
  const dateOrder = typeof navigator !== 'undefined' && /^en-US/i.test(navigator.language) ? 'mdy' : 'dmy';
  return {
    id: newId('wb'), name,
    sheets: [createSheet('Sheet1')],
    tables: [], relationships: [], measures: [], reports: [], pivots: [],
    customFormulas: [],
    settings: { dateOrder, currency: '₹', currencyCode: 'INR', locale: typeof navigator !== 'undefined' ? navigator.language : 'en-IN' },
    version: FILE_VERSION,
  };
}

/**
 * Whether there is anything to put in a report: data in a cell, a table, a visual,
 * a pivot, a measure or a saved script. A brand-new empty workbook has nothing.
 */
export function hasReportContent(wb: Workbook): boolean {
  if (wb.tables.length || wb.pivots.length || wb.measures.length || wb.codeScripts?.length) return true;
  if (wb.reports.some(r => r.pages.some(p => p.visuals.length))) return true;
  for (const sh of wb.sheets) {
    for (const row of sh.rows) {
      if (!row) continue;
      for (const v of row) if (v !== null && v !== undefined && v !== '') return true;
    }
  }
  return false;
}

export const NO_REPORT_DATA = 'There is nothing to report yet. Add some data, a visual or a pivot first, then open Report.';

export function maxCols(rows: Raw[][]): number {
  let m = 0;
  for (const r of rows) if (r && r.length > m) m = r.length;
  return m;
}

/** Used extent (last non-empty row/col + 1). */
/** Indexes of an array's filled slots, in order. A sheet row or row list can be sparse
 * (a value typed at row 1,000,000,000 or column ABCD): those are walked by their keys,
 * so the empty gap before them costs nothing. */
/** Copy holds at most this many cells (a selection running to row 1,000,000,000 would not fit in memory). */
export const COPY_MAX_CELLS = 5_000_000;
export const COPY_TOO_BIG = `That selection is too big to copy (over ${COPY_MAX_CELLS.toLocaleString('en-US')} cells). Select a smaller range, or use File > Export.`;
/** The part of a range that has cells in it, and whether it is small enough to copy. */
export function copyArea(sheet: Sheet, range: Range): { r2: number; c2: number; ok: boolean } {
  const ext = usedExtent(sheet);
  const r2 = Math.min(range.r2, Math.max(range.r1, ext.rows - 1)), c2 = Math.min(range.c2, Math.max(range.c1, ext.cols - 1));
  return { r2, c2, ok: (r2 - range.r1 + 1) * (c2 - range.c1 + 1) <= COPY_MAX_CELLS };
}

/** The nearest cell with something typed in it from (r, c) on, one step at a time along (dr, dc),
 * found by its stored cells so a gap of a billion empty rows costs no more than a short one. */
export function nextFilled(sheet: Sheet, r: number, c: number, dr: number, dc: number): { r: number; c: number } | null {
  const filled = (v: unknown) => v !== undefined && v !== null && v !== '';
  let best = -1;
  if (dc === 0) {
    eachIndex(sheet.rows, (row, i) => {
      if (dr > 0 ? i < r : i > r) return dr > 0 ? undefined : false;
      if (!filled(row[c])) return;
      best = i;
      if (dr > 0) return false;
    });
    return best < 0 ? null : { r: best, c };
  }
  eachIndex(sheet.rows[r], (v, i) => {
    if (dc > 0 ? i < c : i > c) return dc > 0 ? undefined : false;
    if (!filled(v)) return;
    best = i;
    if (dc > 0) return false;
  });
  return best < 0 ? null : { r, c: best };
}

export function eachIndex<T>(arr: readonly (T | undefined)[] | undefined, fn: (v: T, i: number) => void | boolean): void {
  if (!arr) return;
  const n = arr.length;
  if (n > SPARSE_WALK && looksSparse(arr)) {
    for (const k in arr) {
      const i = +k;
      if (!(i >= 0 && i < n)) continue;
      const v = arr[i];
      if (v !== undefined && fn(v as T, i) === false) return;
    }
    return;
  }
  for (let i = 0; i < n; i++) {
    const v = arr[i];
    if (v !== undefined && fn(v as T, i) === false) return;
  }
}
/** Mostly empty slots? Checked at 64 evenly spaced places, so it costs nothing on a full list. */
function looksSparse(arr: readonly unknown[]): boolean {
  const n = arr.length, step = Math.floor(n / 64);
  let filled = 0;
  for (let i = 0; i < 64; i++) if (arr[i * step] !== undefined) filled++;
  return filled < 16;
}
/** Arrays longer than this are walked by key (see eachIndex). */
export const SPARSE_WALK = 100_000;

/** Rows that are long and mostly empty (a value at row 1,000,000,000 or column AHAJAK), in the sheet
 * or in one row. Written as JSON they would be a "null" for every empty slot: gigabytes, and the tab dies. */
export function isSparseSheet(sh: { rows: readonly (readonly unknown[] | undefined)[] }): boolean {
  if (sh.rows.length > SPARSE_WALK && looksSparse(sh.rows)) return true;
  let sparse = false;
  eachIndex(sh.rows, row => { if (row.length > SPARSE_WALK && looksSparse(row)) { sparse = true; return false; } });
  return sparse;
}
/** The cells of sparse rows as [row, column, value] (see isSparseSheet). */
export function packCells(rows: readonly (readonly Raw[] | undefined)[]): [number, number, Raw][] {
  const out: [number, number, Raw][] = [];
  eachIndex(rows, (row, r) => eachIndex(row, (v, c) => { out.push([r, c, v]); }));
  return out;
}
/** Rows back from packCells. */
export function unpackCells(cells: readonly [number, number, Raw][]): Raw[][] {
  const rows: Raw[][] = [];
  for (const [r, c, v] of cells) {
    if (!Number.isInteger(r) || !Number.isInteger(c) || pastSheetEnd(r, c)) continue;
    (rows[r] ??= [])[c] = v;
  }
  return rows;
}

/** A shallow copy of a sheet's row list (or one row) that stays fast when it is sparse:
 * Array.slice walks every empty slot, which froze the app after a value at row 1,000,000,000. */
export function copyRows<T>(arr: T[]): T[] {
  if (arr.length <= SPARSE_WALK || !looksSparse(arr)) return arr.slice();
  const out: T[] = [];
  eachIndex(arr, (v, i) => { out[i] = v as T; });
  out.length = arr.length;
  return out;
}

export function usedExtent(sheet: Sheet): { rows: number; cols: number } {
  let rows = 0, cols = 0;
  eachIndex(sheet.rows, (row, r) => {
    for (let c = row.length - 1; c >= 0; c--) {
      const v = row[c];
      if (v !== null && v !== undefined && v !== '') { rows = r + 1; if (c + 1 > cols) cols = c + 1; break; }
    }
  });
  return { rows, cols };
}

export const getRaw = (s: Sheet, r: number, c: number): Raw => s.rows[r]?.[c] ?? null;

export function getStyle(s: Sheet, r: number, c: number): CellStyle | undefined {
  const cs = s.styles[cellKey(r, c)];
  const col = s.colStyles[c];
  if (!col) return cs;
  if (!cs) return col;
  return { ...col, ...cs };
}

export interface CellUpdate { r: number; c: number; v: Raw }

/** Rows longer than this stay sparse (holes are not filled with nulls). */
export const DENSE_ROW_LIMIT = 20_000;

export function setCells(sheet: Sheet, updates: CellUpdate[]): Sheet {
  // nothing is written past the end of the grid (row 10,000,000, column XFD)
  if (updates.some(u => pastSheetEnd(u.r, u.c))) updates = updates.filter(u => !pastSheetEnd(u.r, u.c));
  if (!updates.length) return sheet;
  const rows = copyRows(sheet.rows);
  const touched = new Set<number>();
  let maxR = sheet.rowCount, maxC = sheet.colCount;
  for (const { r, c, v } of updates) {
    if (!touched.has(r)) {
      rows[r] = rows[r] ? copyRows(rows[r]) : [];
      touched.add(r);
    }
    const val = v === '' || v === undefined ? null : v;
    rows[r][c] = val;
    if (r + 20 > maxR) maxR = Math.max(maxR, Math.min(r + 50, SHEET_ROWS));
    if (c + 3 > maxC) maxC = Math.max(maxC, Math.min(c + 5, SHEET_COLS));
  }
  // fill holes in touched rows so sparse arrays behave predictably, and trim trailing nulls
  for (const r of touched) {
    const row = rows[r];
    if (!row) continue;
    // a value typed far to the right (column ABCD) leaves a huge gap: keep that row sparse,
    // filling millions of holes froze the app and ran out of memory
    if (row.length <= DENSE_ROW_LIMIT) for (let i = 0; i < row.length; i++) if (row[i] === undefined) row[i] = null;
    let end = row.length;
    while (end > 0 && (row[end - 1] === null || row[end - 1] === undefined)) end--;
    row.length = end;
  }
  for (const r of touched) {
    if (rows[r] === undefined) rows[r] = [];
  }
  // a loop, not Math.max(...touched): spreading a few hundred thousand rows overflows the call stack
  let maxTouched = 0;
  for (const r of touched) if (r > maxTouched) maxTouched = r;
  if (maxTouched >= sheet.rows.length) {
    const lim = Math.min(maxTouched, 100_000);
    for (let i = sheet.rows.length; i <= lim; i++) if (rows[i] === undefined) rows[i] = [];
  }
  let end = rows.length;
  while (end > 0 && (!rows[end - 1] || rows[end - 1].length === 0)) end--;
  rows.length = end;
  return { ...sheet, rows, rowCount: maxR, colCount: maxC };
}

export function setStyles(sheet: Sheet, range: Range, fn: (prev: CellStyle | undefined) => CellStyle | undefined): Sheet {
  const styles = { ...sheet.styles };
  const area = (range.r2 - range.r1 + 1) * (range.c2 - range.c1 + 1);
  // whole-column selections go to column styles to stay cheap
  if (area > 50_000 && range.r1 === 0) {
    const colStyles = { ...sheet.colStyles };
    for (let c = range.c1; c <= range.c2; c++) {
      const next = fn(colStyles[c]);
      if (next && Object.keys(next).length) colStyles[c] = next; else delete colStyles[c];
    }
    // also update explicit cell styles in those columns
    for (const k of Object.keys(styles)) {
      const { c } = parseKey(k);
      if (c >= range.c1 && c <= range.c2) { const nx = fn(styles[k]); if (nx && Object.keys(nx).length) styles[k] = nx; else delete styles[k]; }
    }
    return { ...sheet, colStyles, styles };
  }
  for (let r = range.r1; r <= range.r2; r++) for (let c = range.c1; c <= range.c2; c++) {
    const k = cellKey(r, c);
    const next = fn(styles[k] ?? sheet.colStyles[c]);
    if (next && Object.keys(next).length) styles[k] = next; else delete styles[k];
  }
  return { ...sheet, styles };
}

export const patchStyle = (patch: Partial<CellStyle>) => (prev: CellStyle | undefined): CellStyle => {
  const out: CellStyle = { ...(prev || {}), ...patch };
  for (const k of Object.keys(out) as (keyof CellStyle)[]) if (out[k] === undefined) delete out[k];
  return out;
};

// ── Sheets ─────────────────────────────────────────────────────────────────

export function uniqueName(base: string, taken: string[]): string {
  const low = new Set(taken.map(t => t.toLowerCase()));
  if (!low.has(base.toLowerCase())) return base;
  for (let i = 2; ; i++) { const n = `${base}${i}`; if (!low.has(n.toLowerCase())) return n; }
}

export function sanitizeSheetName(n: string): string {
  return n.replace(/[\\/?*[\]:]/g, ' ').trim().slice(0, 31) || 'Sheet';
}

export function sanitizeTableName(n: string): string {
  let s = n.replace(/[^A-Za-z0-9_]/g, '_').replace(/_+/g, '_').replace(/^_|_$/g, '');
  if (!s || /^\d/.test(s)) s = 'T_' + s;
  if (/^[A-Za-z]{1,3}\d+$/.test(s) || /^(TRUE|FALSE)$/i.test(s)) s = s + '_';
  return s.slice(0, 60);
}

export function addSheet(wb: Workbook, name?: string, rows?: Raw[][]): { wb: Workbook; sheet: Sheet } {
  const sheet = createSheet(uniqueName(sanitizeSheetName(name || 'Sheet'), wb.sheets.map(s => s.name)), rows);
  if (!name) sheet.name = uniqueName('Sheet' + (wb.sheets.length + 1), wb.sheets.map(s => s.name));
  return { wb: { ...wb, sheets: [...wb.sheets, sheet] }, sheet };
}

/** Rewrite every formula in the workbook. */
function mapAllFormulas(wb: Workbook, fn: (formula: string, host: Sheet) => string): Workbook {
  let changed = false;
  const sheets = wb.sheets.map(s => {
    let rowsCopy: Raw[][] | null = null;
    s.rows.forEach((row, r) => {
      if (!row) return;
      let rowCopy: Raw[] | null = null;
      row.forEach((v, c) => {
        if (!isFormula(v)) return;
        const nv = fn(v as string, s);
        if (nv !== v) {
          if (!rowsCopy) rowsCopy = s.rows.slice();
          if (!rowCopy) { rowCopy = row.slice(); rowsCopy[r] = rowCopy; }
          rowCopy[c] = nv;
        }
      });
    });
    // formula rules of conditional formatting follow the cells like any formula
    let cfs: CondFormat[] | null = null;
    s.condFormats.forEach((cf, i) => {
      if (cf.kind !== 'formula') return;
      const f = cf.formula.startsWith('=') ? cf.formula : '=' + cf.formula;
      const nf = fn(f, s);
      if (nf !== f) { cfs ??= s.condFormats.slice(); cfs[i] = { ...cf, formula: nf }; }
    });
    // and so do the formulas of data validation rules (a list from a range, a custom rule, a bound such as =C2)
    let dvs: DataValidation[] | null = null;
    s.validations?.forEach((v, i) => {
      const fx = (t: string | undefined) => (t !== undefined && isFormula(t.trim()) ? fn(t.trim(), s) : t);
      const r = v.rule;
      const rule = r.kind === 'list' ? { ...r, source: fx(r.source)! }
        : r.kind === 'custom' ? { ...r, formula: fn(r.formula.trim().startsWith('=') ? r.formula.trim() : '=' + r.formula.trim(), s) }
          : { ...r, v1: fx(r.v1)!, v2: fx(r.v2) };
      if (JSON.stringify(rule) !== JSON.stringify(r)) { dvs ??= s.validations!.slice(); dvs[i] = { ...v, rule } as DataValidation; }
    });
    if (rowsCopy || cfs || dvs) { changed = true; return { ...s, rows: rowsCopy ?? s.rows, condFormats: cfs ?? s.condFormats, ...(dvs ? { validations: dvs } : {}) }; }
    return s;
  });
  const measures = wb.measures.map(m => {
    const nf = fn('=' + m.formula, wb.sheets[0]).slice(1);
    if (nf !== m.formula) { changed = true; return { ...m, formula: nf }; }
    return m;
  });
  const names = wb.names?.map(n => {
    const nf = fn('=' + n.ref.replace(/^=/, ''), wb.sheets[0]).slice(1);
    if (nf !== n.ref) { changed = true; return { ...n, ref: nf }; }
    return n;
  });
  return changed ? { ...wb, sheets, measures, names } : wb;
}

/** Point sheet-qualified references at new sheet names in one pass (old names compared case-insensitively),
 *  so A→B and B→C never chain. Rewrites the given workbook's cells, rules, measures and names. */
export function remapSheetRefs(wb: Workbook, renames: Map<string, string>): Workbook {
  const low = new Map([...renames].filter(([a, b]) => a !== b).map(([a, b]) => [a.toLowerCase(), b]));
  if (!low.size) return wb;
  return mapAllFormulas(wb, f => mapRefs(f, ref => {
    const to = ref.sheet ? low.get(ref.sheet.toLowerCase()) : undefined;
    const last = ref.sheetTo ? low.get(ref.sheetTo.toLowerCase()) : undefined;
    return to || last ? { ...ref, ...(to ? { sheet: to } : {}), ...(last ? { sheetTo: last } : {}) } : ref;
  }));
}

export function renameSheet(wb: Workbook, sid: string, newName: string): Workbook {
  const sheet = wb.sheets.find(s => s.id === sid);
  if (!sheet) return wb;
  const name = uniqueName(sanitizeSheetName(newName), wb.sheets.filter(s => s.id !== sid).map(s => s.name));
  const old = sheet.name.toLowerCase();
  let next: Workbook = { ...wb, sheets: wb.sheets.map(s => (s.id === sid ? { ...s, name } : s)) };
  next = mapAllFormulas(next, f => mapRefs(f, ref => {
    const a = ref.sheet?.toLowerCase() === old, b = ref.sheetTo?.toLowerCase() === old;
    return a || b ? { ...ref, ...(a ? { sheet: name } : {}), ...(b ? { sheetTo: name } : {}) } : ref;
  }));
  // automations name their sheets: they follow the rename rather than stop finding the sheet
  if (next.automations?.length) next = { ...next, automations: renameInAutomations(next.automations, old, name) };
  return next;
}

/** Automations with a sheet's name changed wherever they mention it (old name compared case-insensitively). */
export function renameInAutomations(list: NonNullable<Workbook['automations']>, oldLow: string, name: string): NonNullable<Workbook['automations']> {
  const fix = (n: string | undefined) => (n !== undefined && n.toLowerCase() === oldLow ? name : n);
  return list.map(a => {
    const t = a.trigger;
    const trigger = (t.kind === 'change' || t.kind === 'button') && t.sheet.toLowerCase() === oldLow ? { ...t, sheet: name } : t;
    const actions = a.actions.map(x => {
      if (x.kind === 'copyRow') return { ...x, to: fix(x.to)! };
      if (x.kind === 'copyRows') return { ...x, to: fix(x.to)!, ...(x.from !== undefined ? { from: fix(x.from) } : {}) };
      if (x.kind === 'setValue' && x.sheet !== undefined) return { ...x, sheet: fix(x.sheet) };
      return x;
    });
    return trigger === t && actions.every((x, i) => x === a.actions[i]) && !actions.some((x, i) => JSON.stringify(x) !== JSON.stringify(a.actions[i])) ? a : { ...a, trigger, actions };
  });
}

export function deleteSheet(wb: Workbook, sid: string): Workbook {
  if (wb.sheets.length <= 1) return wb;
  const sheet = wb.sheets.find(s => s.id === sid);
  if (!sheet) return wb;
  const old = sheet.name.toLowerCase();
  const removedTables = new Set(wb.tables.filter(t => t.sheetId === sid).map(t => t.id));
  let next: Workbook = {
    ...wb,
    sheets: wb.sheets.filter(s => s.id !== sid),
    tables: wb.tables.filter(t => !removedTables.has(t.id)),
    relationships: wb.relationships.filter(r => !removedTables.has(r.fromTable) && !removedTables.has(r.toTable)),
    pivots: wb.pivots.filter(p => !removedTables.has(p.tableId)),
  };
  next = mapAllFormulas(next, f => mapRefs(f, ref => (ref.sheet?.toLowerCase() === old || ref.sheetTo?.toLowerCase() === old ? null : ref)));
  return next;
}

export function duplicateSheet(wb: Workbook, sid: string): Workbook {
  const idx = wb.sheets.findIndex(s => s.id === sid);
  if (idx < 0) return wb;
  const src = wb.sheets[idx];
  const copy: Sheet = { ...src, id: newId('sh'), name: uniqueName(src.name + ' (2)', wb.sheets.map(s => s.name)) };
  const sheets = [...wb.sheets];
  sheets.splice(idx + 1, 0, copy);
  return { ...wb, sheets };
}

export function moveSheet(wb: Workbook, sid: string, toIndex: number): Workbook {
  const sheets = [...wb.sheets];
  const i = sheets.findIndex(s => s.id === sid);
  if (i < 0) return wb;
  const [s] = sheets.splice(i, 1);
  sheets.splice(Math.max(0, Math.min(toIndex, sheets.length)), 0, s);
  return { ...wb, sheets };
}

// ── Row / column insertion & deletion ─────────────────────────────────────

type Axis = 'row' | 'col';

function shiftPart(p: RefPart, axis: Axis, at: number, n: number): RefPart {
  const v = axis === 'row' ? p.row : p.col;
  if (v === undefined || v < at) return p;
  return axis === 'row' ? { ...p, row: v + n } : { ...p, col: v + n };
}

function adjustRefForInsert(ref: RefInfo, axis: Axis, at: number, n: number): RefInfo {
  return { ...ref, a: shiftPart(ref.a, axis, at, n), b: ref.b ? shiftPart(ref.b, axis, at, n) : undefined };
}

function adjustRefForDelete(ref: RefInfo, axis: Axis, at: number, n: number): RefInfo | null {
  const get = (p: RefPart) => (axis === 'row' ? p.row : p.col);
  const set = (p: RefPart, v: number): RefPart => (axis === 'row' ? { ...p, row: v } : { ...p, col: v });
  const end = at + n - 1;
  const a = get(ref.a);
  if (a === undefined) return ref; // whole row/col refs along other axis
  if (!ref.b) {
    if (a < at) return ref;
    if (a <= end) return null;
    return { ...ref, a: set(ref.a, a - n) };
  }
  const b = get(ref.b)!;
  const lo = Math.min(a, b), hi = Math.max(a, b);
  if (hi < at) return ref;
  if (lo > end) return { ...ref, a: set(ref.a, a - n), b: set(ref.b, b - n) };
  if (lo >= at && hi <= end) return null;
  const nlo = lo < at ? lo : at;
  const nhi = hi > end ? hi - n : at - 1;
  return { ...ref, a: set(ref.a, nlo), b: set(ref.b, nhi) };
}

function shiftIndexMap<T>(map: Record<number, T>, at: number, n: number): Record<number, T> {
  const out: Record<number, T> = {};
  for (const [k, v] of Object.entries(map)) {
    const i = +k;
    if (n < 0 && i >= at && i < at - n) continue;
    out[i >= at ? i + n : i] = v;
  }
  return out;
}

function shiftStyles<T>(styles: Record<string, T>, axis: Axis, at: number, n: number): Record<string, T> {
  const out: Record<string, T> = {};
  for (const [k, v] of Object.entries(styles)) {
    const { r, c } = parseKey(k);
    const x = axis === 'row' ? r : c;
    if (n < 0 && x >= at && x < at - n) continue;
    const nx = x >= at ? x + n : x;
    out[axis === 'row' ? cellKey(nx, c) : cellKey(r, nx)] = v;
  }
  return out;
}

function shiftRange(rg: Range, axis: Axis, at: number, n: number): Range | null {
  const [lo, hi] = axis === 'row' ? [rg.r1, rg.r2] : [rg.c1, rg.c2];
  let nlo = lo, nhi = hi;
  if (n > 0) {
    if (lo >= at) nlo += n;
    if (hi >= at) nhi += n;
  } else {
    const d = -n, end = at + d - 1;
    if (lo >= at && hi <= end) return null;
    if (lo > end) nlo -= d; else if (lo >= at) nlo = at;
    if (hi > end) nhi -= d; else if (hi >= at) nhi = at - 1;
  }
  return axis === 'row' ? { ...rg, r1: nlo, r2: nhi } : { ...rg, c1: nlo, c2: nhi };
}

export function insertOrDelete(wb: Workbook, sid: string, axis: Axis, at: number, n: number): Workbook {
  // n > 0 inserts n rows/cols before `at`; n < 0 deletes -n starting at `at`
  const sheet = wb.sheets.find(s => s.id === sid);
  if (!sheet || n === 0) return wb;
  const del = n < 0;
  const count = Math.abs(n);
  let rows: Raw[][];
  if (axis === 'row') {
    rows = sheet.rows.slice();
    if (del) rows.splice(at, count);
    else if (at < rows.length) rows.splice(at, 0, ...Array.from({ length: count }, () => [] as Raw[]));
  } else {
    rows = sheet.rows.map(row => {
      if (!row || row.length <= at) return row;
      const nr = row.slice();
      if (del) nr.splice(at, count);
      else nr.splice(at, 0, ...Array(count).fill(null));
      return nr;
    });
  }
  const merges = sheet.merges.map(m => shiftRange(m, axis, at, n)).filter((m): m is Range => !!m);
  const condFormats = sheet.condFormats
    .map(cf => { const range = shiftRange(cf.range, axis, at, n); return range ? ({ ...cf, range } as CondFormat) : null; })
    .filter((x): x is CondFormat => !!x);
  const shiftFilter = (f: AutoFilter | undefined): AutoFilter | undefined => {
    if (!f) return f;
    const range = shiftRange(f.range, axis, at, n);
    if (!range) return undefined;
    return { range, criteria: axis === 'col' ? shiftIndexMap(f.criteria, at, n) : f.criteria };
  };
  const shiftIndex = (i: number, ax: Axis): number | null => (ax !== axis ? i : n > 0 ? (i >= at ? i + n : i) : i < at ? i : i < at - n ? null : i + n);
  const filter = shiftFilter(sheet.filter);
  // filter views and the default filter kept aside while one is shown
  const filterViews = sheet.filterViews?.flatMap(v => {
    const f = shiftFilter(v.filter);
    if (!f) return [];
    return [{ ...v, filter: f, sort: v.sort?.flatMap(k => { const col = shiftIndex(k.col, 'col'); return col === null ? [] : [{ ...k, col }]; }) }];
  });
  const baseFilter = sheet.baseFilter ? shiftFilter(sheet.baseFilter) ?? null : sheet.baseFilter;
  // manual page breaks move with their rows / columns
  const shiftBreaks = (list: number[] | undefined, ax: Axis) => list && [...new Set(list.map(b => shiftIndex(b, ax)).filter((b): b is number => b !== null && b > 0))].sort((a, b) => a - b);
  const pageSetup = sheet.pageSetup && (sheet.pageSetup.rowBreaks || sheet.pageSetup.colBreaks)
    ? { ...sheet.pageSetup, rowBreaks: shiftBreaks(sheet.pageSetup.rowBreaks, 'row'), colBreaks: shiftBreaks(sheet.pageSetup.colBreaks, 'col') }
    : sheet.pageSetup;
  const newSheet: Sheet = {
    ...sheet,
    rows,
    styles: shiftStyles(sheet.styles, axis, at, n),
    colStyles: axis === 'col' ? shiftIndexMap(sheet.colStyles, at, n) : sheet.colStyles,
    colWidths: axis === 'col' ? shiftIndexMap(sheet.colWidths, at, n) : sheet.colWidths,
    hiddenCols: axis === 'col' ? shiftIndexMap(sheet.hiddenCols, at, n) : sheet.hiddenCols,
    rowHeights: axis === 'row' ? shiftIndexMap(sheet.rowHeights, at, n) : sheet.rowHeights,
    hiddenRows: axis === 'row' ? shiftIndexMap(sheet.hiddenRows, at, n) : sheet.hiddenRows,
    rowLevels: axis === 'row' && sheet.rowLevels ? shiftIndexMap(sheet.rowLevels, at, n) : sheet.rowLevels,
    colLevels: axis === 'col' && sheet.colLevels ? shiftIndexMap(sheet.colLevels, at, n) : sheet.colLevels,
    merges, condFormats, pageSetup,
    // a shown filter view whose range was deleted closes, and the default filter comes back
    ...(sheet.activeFilterView && !filterViews?.some(v => v.id === sheet.activeFilterView)
      ? { filter: baseFilter ?? undefined, baseFilter: undefined, activeFilterView: undefined, filterViews: filterViews?.length ? filterViews : undefined }
      : { filter, baseFilter, filterViews }),
    allowRanges: sheet.allowRanges?.flatMap(a => { const range = shiftRange(a.range, axis, at, n); return range ? [{ ...a, range }] : []; }),
    notes: sheet.notes && shiftStyles(sheet.notes, axis, at, n),
    comments: sheet.comments && shiftStyles(sheet.comments, axis, at, n),
    links: sheet.links && shiftStyles(sheet.links, axis, at, n),
    unlocked: sheet.unlocked && shiftStyles(sheet.unlocked, axis, at, n),
    headerBlocks: sheet.headerBlocks?.flatMap(b => {
      if (axis === 'row' && del && at <= b.r1 && b.r1 < at + count) return [];   // its heading row is gone
      const range = shiftRange(b, axis, at, n);
      return range ? [range] : [];
    }),
    validations: sheet.validations?.map(v => { const range = shiftRange(v.range, axis, at, n); return range ? { ...v, range } : null; }).filter((v): v is NonNullable<typeof v> => !!v),
    // sparklines move with their cell, and their data range follows the cells it reads
    sparklines: sheet.sparklines?.flatMap(sp => {
      const cell = shiftRange({ r1: sp.at.r, c1: sp.at.c, r2: sp.at.r, c2: sp.at.c }, axis, at, n);
      const data = shiftRange(sp.data, axis, at, n);
      return cell && data ? [{ ...sp, at: { r: cell.r1, c: cell.c1 }, data }] : [];
    }),
    rowCount: axis === 'row' ? Math.max(DEFAULT_ROWS, sheet.rowCount + n) : sheet.rowCount,
    colCount: axis === 'col' ? Math.max(DEFAULT_COLS, sheet.colCount + n) : sheet.colCount,
  };
  // tables on this sheet
  const tables: Table[] = [];
  for (const t of wb.tables) {
    if (t.sheetId !== sid) { tables.push(t); continue; }
    const rg = shiftRange({ r1: t.headerRow, c1: t.c1, r2: t.endRow, c2: t.c2 }, axis, at, n);
    if (!rg) continue;
    if (axis === 'row' && del && at <= t.headerRow && t.headerRow < at + count) continue; // header deleted
    tables.push({ ...t, headerRow: rg.r1, endRow: rg.r2, c1: rg.c1, c2: rg.c2 });
  }
  const tablesChanged = tables.length !== wb.tables.length || tables.some((t, i) => t !== wb.tables[i]);
  // charts (on any sheet) whose data lives on this sheet follow the cells
  const shiftCharts = (s: Sheet): Sheet => {
    if (!s.charts?.some(ch => ch.source.sheetId === sid)) return s;
    return { ...s, charts: s.charts.flatMap(ch => {
      if (ch.source.sheetId !== sid) return [ch];
      const range = shiftRange(ch.source.range, axis, at, n);
      if (!range) return [];
      // series with their own cells follow them too; one whose values were deleted is dropped
      const series = ch.series?.flatMap(s => {
        const vals = shiftRange(s.vals, axis, at, n);
        if (!vals) return [];
        const cats = s.cats ? shiftRange(s.cats, axis, at, n) ?? undefined : undefined;
        const nameAt = s.nameAt ? shiftRange({ r1: s.nameAt.r, c1: s.nameAt.c, r2: s.nameAt.r, c2: s.nameAt.c }, axis, at, n) : null;
        return [{ ...s, vals, cats, nameAt: nameAt ? { r: nameAt.r1, c: nameAt.c1 } : undefined }];
      });
      return [{ ...ch, source: { ...ch.source, range }, ...(ch.series ? { series: series?.length ? series : undefined } : {}) }];
    }) };
  };
  // PivotTables placed on this sheet move with their cells
  const pivotsMoved = wb.pivots.some(p => p.place?.sheetId === sid);
  const pivots = !pivotsMoved ? wb.pivots : wb.pivots.map(p => {
    if (p.place?.sheetId !== sid) return p;
    const at1 = shiftRange({ r1: p.place.r, c1: p.place.c, r2: p.place.r, c2: p.place.c }, axis, at, n) ?? { r1: axis === 'row' ? at : p.place.r, c1: axis === 'col' ? at : p.place.c, r2: 0, c2: 0 };
    const out = p.out && (shiftRange(p.out, axis, at, n) ?? undefined);
    return { ...p, place: { ...p.place, r: at1.r1, c: at1.c1 }, out };
  });
  let next: Workbook = {
    ...wb,
    sheets: wb.sheets.map(s => shiftCharts(s.id === sid ? newSheet : s)),
    tables: tablesChanged ? tables : wb.tables,
    pivots,
  };
  const target = sheet.name.toLowerCase();
  next = mapAllFormulas(next, (f, host) => mapRefs(f, ref => {
    const refSheet = (ref.sheet ?? host.name).toLowerCase();
    if (refSheet !== target) return ref;
    return del ? adjustRefForDelete(ref, axis, at, count) : adjustRefForInsert(ref, axis, at, count);
  }));
  if (next.measures?.length) {
    next = {
      ...next,
      measures: next.measures.map(m => ({
        ...m,
        formula: mapRefs(m.formula, ref => {
          const refSheet = (ref.sheet ?? sheet.name).toLowerCase();
          if (refSheet !== target) return ref;
          return del ? adjustRefForDelete(ref, axis, at, count) : adjustRefForInsert(ref, axis, at, count);
        })
      }))
    };
  }
  // rows inserted inside a table get its calculated columns' formulas, as in Excel
  if (axis === 'row' && n > 0) next = fillInsertedTableRows(next, sid, at, n);
  return next;
}

/** Rows at..at+n-1 were inserted: in tables that now span them, calculated columns fill the new cells. */
function fillInsertedTableRows(wb: Workbook, sid: string, at: number, n: number): Workbook {
  let sheet = wb.sheets.find(s => s.id === sid);
  if (!sheet) return wb;
  const end = at + n - 1;
  for (const t of wb.tables) {
    if (t.sheetId !== sid || t.big || at <= t.headerRow || end > t.endRow) continue;
    // a few rows on each side of the new ones show whether a column repeats one formula
    const sample: number[] = [];
    for (let r = at - 1; r > t.headerRow && sample.length < 10; r--) sample.push(r);
    for (let r = end + 1; r <= t.endRow && sample.length < 20; r++) sample.push(r);
    if (!sample.length) continue;
    const updates: CellUpdate[] = [];
    for (let c = t.c1; c <= t.c2; c++) {
      const r0 = sample[0];
      const f0 = getRaw(sheet, r0, c);
      if (!isFormula(f0) || !sample.every(r => getRaw(sheet!, r, c) === shiftFormula(f0 as string, r - r0, 0))) continue;
      for (let r = at; r <= end; r++) if (blank(getRaw(sheet, r, c))) updates.push({ r, c, v: shiftFormula(f0 as string, r - r0, 0) });
    }
    if (updates.length) sheet = setCells(sheet, updates);
  }
  const done = sheet;
  return done === wb.sheets.find(s => s.id === sid) ? wb : { ...wb, sheets: wb.sheets.map(s => (s.id === sid ? done : s)) };
}

// ── Sorting ───────────────────────────────────────────────────────────────

export interface SortKey { col: number; asc: boolean }

/**
 * Sort the rows of `range` (excluding a header row if hasHeader). `valueOf`
 * returns computed values so formula results sort correctly. Styles move with
 * their rows.
 */
export function sortRange(sheet: Sheet, range: Range, keys: SortKey[], hasHeader: boolean, valueOf: (r: number, c: number) => Value): Sheet {
  const start = range.r1 + (hasHeader ? 1 : 0);
  if (start > range.r2) return sheet;
  const idx: number[] = [];
  for (let r = start; r <= range.r2; r++) idx.push(r);
  // each row's sort values are read once, up front: reading them inside the comparison made a
  // 300,000-row sort take several seconds (millions of look-ups)
  const n = idx.length;
  const prepared = keys.map(k => {
    const kind = new Int8Array(n);          // 0 a value, 1 an error, 2 blank (blanks last)
    const type = new Int8Array(n);          // numbers, then text, then TRUE/FALSE (as compareValues)
    const numv = new Float64Array(n);
    const strv: string[] = new Array(n);
    for (let i = 0; i < n; i++) {
      const v = valueOf(idx[i], k.col);
      if (v === null || v === '') { kind[i] = 2; continue; }
      if (isError(v)) { kind[i] = 1; strv[i] = String(v.code); continue; }
      if (typeof v === 'number') { type[i] = 0; numv[i] = v; }
      else if (typeof v === 'boolean') { type[i] = 2; numv[i] = v ? 1 : 0; }
      else { type[i] = 1; strv[i] = String(v).toLowerCase(); }
    }
    return { asc: k.asc, kind, type, numv, strv };
  });
  const order = Array.from({ length: n }, (_, i) => i);
  order.sort((a, b) => {
    for (const k of prepared) {
      const ka = k.kind[a], kb = k.kind[b];
      if (ka !== kb) return ka - kb;
      if (ka === 2) continue;
      let c = 0;
      if (ka === 1) c = k.strv[a] === k.strv[b] ? 0 : k.strv[a] < k.strv[b] ? -1 : 1;
      else if (k.type[a] !== k.type[b]) c = k.type[a] - k.type[b];
      else if (k.type[a] === 1) c = k.strv[a] === k.strv[b] ? 0 : k.strv[a] < k.strv[b] ? -1 : 1;
      else c = k.numv[a] === k.numv[b] ? 0 : k.numv[a] < k.numv[b] ? -1 : 1;
      if (c) return k.asc ? c : -c;
    }
    return a - b;
  });
  const sortedIdx = order.map(i => idx[i]);
  idx.length = 0;
  for (const r of sortedIdx) idx.push(r);
  const rows = sheet.rows.slice();
  const oldStyles = sheet.styles;
  // styles are kept per cell: clear the sorted block by walking the styles there are, not every
  // cell of the block (a 300,000-row block has millions of cells and usually a handful of styles)
  const styles: typeof oldStyles = {};
  const moved: [number, number, CellStyle][] = [];
  const pos = new Map<number, number>();
  idx.forEach((src, i) => { if (src !== start + i) pos.set(src, start + i); });
  for (const key of Object.keys(oldStyles)) {
    const [r, c] = key.split(':').map(Number);
    if (r >= start && r <= range.r2 && c >= range.c1 && c <= range.c2) { const to = pos.get(r); moved.push([to ?? r, c, oldStyles[key]]); }
    else styles[key] = oldStyles[key];
  }
  for (const [r, c, st] of moved) styles[cellKey(r, c)] = st;
  const heights = { ...sheet.rowHeights };
  const whole = range.c1 === 0;
  // a formula moves with its row the way Excel and Google Sheets move it: its relative
  // references shift by the distance the row moved (=B6*2 sorted into row 3 becomes =B3*2)
  const moveRaw = (v: Raw | undefined, dr: number): Raw | undefined => (dr && isFormula(v) ? shiftFormula(v as string, dr, 0) : v);
  idx.forEach((src, i) => {
    const dst = start + i;
    const dr = dst - src;
    const raw = sheet.rows[src] ?? [];
    const srcRow = dr && raw.some(v => isFormula(v)) ? raw.map(v => moveRaw(v, dr)) as Raw[] : raw;
    // a block that starts at column A and covers the whole row moves the row as it is
    const width = Math.max(srcRow.length, sheet.rows[dst]?.length ?? 0);
    if (whole && range.c2 >= width - 1) {
      let ok = true;
      for (let c = 0; c < srcRow.length; c++) if (srcRow[c] === undefined) { ok = false; break; }
      rows[dst] = ok ? srcRow : srcRow.map(v => (v === undefined ? null : v));
    } else {
      const dstRow = (sheet.rows[dst] ?? []).slice();
      for (let c = range.c1; c <= range.c2; c++) dstRow[c] = srcRow[c] ?? null;
      for (let i2 = 0; i2 < dstRow.length; i2++) if (dstRow[i2] === undefined) dstRow[i2] = null;
      rows[dst] = dstRow;
    }
    if (sheet.rowHeights[src] !== undefined) heights[dst] = sheet.rowHeights[src]; else delete heights[dst];
  });
  for (let i = 0; i < rows.length; i++) if (!rows[i]) rows[i] = [];
  return { ...sheet, rows, styles, rowHeights: heights };
}

// ── Tables ────────────────────────────────────────────────────────────────

const blank = (v: Raw | undefined) => v === null || v === undefined || v === '';

/** Excel's "current region": the contiguous non-blank block around (r, c). */
export function currentRegion(sheet: Sheet, r: number, c: number): Range {
  let rg: Range = { r1: r, c1: c, r2: r, c2: c };
  const rowHas = (row: number, c1: number, c2: number) => { const x = sheet.rows[row]; if (!x) return false; for (let i = Math.max(0, c1); i <= c2; i++) if (!blank(x[i])) return true; return false; };
  const colHas = (col: number, r1: number, r2: number) => { if (col < 0) return false; for (let i = Math.max(0, r1); i <= r2; i++) if (!blank(sheet.rows[i]?.[col])) return true; return false; };
  // grow a whole run of rows or columns at a time: one step per row would stop
  // early on big sheets and costs a full column scan for every row added
  for (let guard = 0; guard < 10000; guard++) {
    let grew = false;
    while (rg.r1 > 0 && rowHas(rg.r1 - 1, rg.c1 - 1, rg.c2 + 1)) { rg = { ...rg, r1: rg.r1 - 1 }; grew = true; }
    while (rg.r2 + 1 < sheet.rows.length && rowHas(rg.r2 + 1, rg.c1 - 1, rg.c2 + 1)) { rg = { ...rg, r2: rg.r2 + 1 }; grew = true; }
    while (rg.c1 > 0 && colHas(rg.c1 - 1, rg.r1 - 1, rg.r2 + 1)) { rg = { ...rg, c1: rg.c1 - 1 }; grew = true; }
    while (colHas(rg.c2 + 1, rg.r1 - 1, rg.r2 + 1)) { rg = { ...rg, c2: rg.c2 + 1 }; grew = true; }
    if (!grew) break;
  }
  return rg;
}

/** A number heading as it shows in its date format, or the plain number when that can't show (########). */
export function shownHeading(v: number, nf: string): string {
  const t = formatValue(v, nf).text.trim();
  return t && !t.startsWith('#') ? t : String(v);
}

export function createTable(wb: Workbook, sid: string, range: Range, name?: string, opts: { keepHeadings?: boolean } = {}): { wb: Workbook; table: Table } {
  const sheet = wb.sheets.find(s => s.id === sid)!;
  const base = sanitizeTableName(name || sheet.name);
  const tname = uniqueName(base, wb.tables.map(t => t.name));
  // ensure header cells are non-empty, unique text
  const updates: CellUpdate[] = [];
  const seen = new Set<string>();
  for (let c = range.c1; c <= range.c2; c++) {
    const v = getRaw(sheet, range.r1, c);
    // a found block whose heading dates or formulas are read by other formulas keeps those cells; they show as headings
    if (opts.keepHeadings && (typeof v === 'number' || (typeof v === 'string' && v.startsWith('=')))) continue;
    // a heading typed as a month or year (Apr-24) keeps the text it shows, as Excel does
    const nf = typeof v === 'number' ? getStyle(sheet, range.r1, c)?.nf : undefined;
    let h = blank(v) ? `Column${c - range.c1 + 1}` : nf && isDateFormat(nf) ? shownHeading(v as number, nf) : String(v).trim();
    // a name starting with @ would read as "this row" in Table[@Column]: "@" over a figure is its rate
    if (h.startsWith('@')) h = h.replace(/^@\s*/, '') ? `At ${h.replace(/^@\s*/, '')}` : 'Rate';
    const orig = h;
    let i = 2;
    while (seen.has(h.toLowerCase())) h = `${orig}${i++}`;
    seen.add(h.toLowerCase());
    if (h !== v) updates.push({ r: range.r1, c, v: h });
  }
  let s2 = setCells(sheet, updates);
  const table: Table = { id: newId('tb'), name: tname, sheetId: sid, headerRow: range.r1, c1: range.c1, c2: range.c2, endRow: Math.max(range.r2, range.r1), banded: true };
  s2 = s2 === sheet ? sheet : s2;
  return { wb: { ...wb, sheets: wb.sheets.map(s => (s.id === sid ? s2 : s)), tables: [...wb.tables, table] }, table };
}

/**
 * Excel auto-expansion: a table grows when data is typed in the row directly
 * below it or the column directly to its right.
 */
export function growTables(wb: Workbook, sid: string): Workbook {
  let changed = false;
  let sheet = wb.sheets.find(s => s.id === sid);
  if (!sheet) return wb;
  const tables = wb.tables.map(t => {
    if (t.sheetId !== sid) return t;
    const s = sheet!;
    let { endRow, c2 } = t;
    const rowHas = (r: number) => { const x = s.rows[r]; if (!x) return false; for (let c = t.c1; c <= c2; c++) if (!blank(x[c])) return true; return false; };
    const colHas = (c: number) => { if (wb.tables.some(o => o !== t && o.sheetId === sid && o.c1 === c && o.headerRow <= endRow && o.endRow >= t.headerRow)) return false; for (let r = t.headerRow; r <= endRow; r++) if (!blank(s.rows[r]?.[c])) return true; return false; };
    for (let guard = 0; guard < 1000; guard++) {
      let grew = false;
      while (!t.totals && rowHas(endRow + 1)) { endRow++; grew = true; }   // a Total Row stays the last row
      if (colHas(c2 + 1)) { c2++; grew = true; }
      if (!grew) break;
    }
    if (endRow === t.endRow && c2 === t.c2) return t;
    changed = true;
    // new rows pick up the table's calculated columns, as in Excel
    if (endRow > t.endRow) sheet = extendCalculatedColumns(sheet!, t, endRow);
    if (c2 > t.c2) {
      // give new columns a header name
      const s = sheet!;
      const taken: string[] = [];
      for (let c = t.c1; c <= t.c2; c++) taken.push(String(getRaw(s, t.headerRow, c) ?? ''));
      const updates: CellUpdate[] = [];
      for (let c = t.c2 + 1; c <= c2; c++) {
        const h = getRaw(s, t.headerRow, c);
        if (blank(h)) { const n = uniqueName(`Column${c - t.c1 + 1}`, taken); taken.push(n); updates.push({ r: t.headerRow, c, v: n }); }
        else taken.push(String(h));
      }
      sheet = setCells(s, updates);
    }
    return { ...t, endRow, c2 };
  });
  if (!changed) return wb;
  const finalSheet = sheet;
  return { ...wb, tables, sheets: wb.sheets.map(s => (s.id === sid ? finalSheet : s)) };
}

/**
 * The formula a table column repeats on every data row (Excel's calculated column), or null.
 * Looks at the last rows only, so it stays quick on long tables.
 */
export function calculatedFormula(sheet: Sheet, t: Pick<Table, 'headerRow' | 'endRow'>, c: number): { formula: string; row: number } | null {
  const first = t.headerRow + 1;
  if (t.endRow < first) return null;
  const from = Math.max(first, t.endRow - 19);
  const f0 = getRaw(sheet, from, c);
  if (!isFormula(f0)) return null;
  for (let r = from + 1; r <= t.endRow; r++) if (getRaw(sheet, r, c) !== shiftFormula(f0 as string, r - from, 0)) return null;
  return { formula: f0 as string, row: from };
}

/** Rows newEnd > t.endRow were added to table t: empty cells of its calculated columns get the column's formula. */
function extendCalculatedColumns(sheet: Sheet, t: Table, newEnd: number): Sheet {
  const updates: CellUpdate[] = [];
  for (let c = t.c1; c <= t.c2; c++) {
    const calc = calculatedFormula(sheet, t, c);
    if (!calc) continue;
    for (let r = t.endRow + 1; r <= newEnd; r++) if (blank(getRaw(sheet, r, c))) updates.push({ r, c, v: shiftFormula(calc.formula, r - calc.row, 0) });
  }
  return updates.length ? setCells(sheet, updates) : sheet;
}

/**
 * A formula typed into a table column whose other data cells are empty fills the whole column
 * (Excel's calculated column). Returns the workbook unchanged when (r, c) is not such a cell.
 */
export function fillCalculatedColumn(wb: Workbook, sid: string, r: number, c: number): Workbook {
  const t = wb.tables.find(x => x.sheetId === sid && !x.big && r > x.headerRow && r <= x.endRow && c >= x.c1 && c <= x.c2);
  const sheet = wb.sheets.find(s => s.id === sid);
  if (!t || !sheet || t.endRow - t.headerRow > 1_100_000) return wb;
  const f = getRaw(sheet, r, c);
  if (!isFormula(f)) return wb;
  for (let rr = t.headerRow + 1; rr <= t.endRow; rr++) if (rr !== r && !blank(getRaw(sheet, rr, c))) return wb;
  const updates: CellUpdate[] = [];
  for (let rr = t.headerRow + 1; rr <= t.endRow; rr++) if (rr !== r) updates.push({ r: rr, c, v: shiftFormula(f as string, rr - r, 0) });
  if (!updates.length) return wb;
  const next = setCells(sheet, updates);
  return { ...wb, sheets: wb.sheets.map(s => (s.id === sid ? next : s)) };
}

/** The table whose header cell is (r, c), with the column's current name. */
export function tableHeaderAt(wb: Workbook, sid: string, r: number, c: number): { table: Table; name: string } | null {
  const t = wb.tables.find(x => x.sheetId === sid && x.headerRow === r && c >= x.c1 && c <= x.c2);
  const sheet = wb.sheets.find(s => s.id === sid);
  if (!t || !sheet) return null;
  const v = getRaw(sheet, r, c);
  return blank(v) ? null : { table: t, name: String(v) };
}

export function renameTable(wb: Workbook, tid: string, newName: string): Workbook {
  const t = wb.tables.find(x => x.id === tid);
  if (!t) return wb;
  const name = uniqueName(sanitizeTableName(newName), wb.tables.filter(x => x.id !== tid).map(x => x.name));
  const old = t.name.toLowerCase();
  let next: Workbook = { ...wb, tables: wb.tables.map(x => (x.id === tid ? { ...x, name } : x)) };
  next = mapAllFormulas(next, f => mapRefs(f, r => r, (st, s) => (st.table?.toLowerCase() === old ? name + s.slice(st.table.length) : s)));
  return next;
}

/** Rename a table column (header cell) and update structured references. */
export function renameTableColumn(wb: Workbook, tid: string, oldName: string, newName: string): Workbook {
  const t = wb.tables.find(x => x.id === tid);
  if (!t) return wb;
  const sheet = wb.sheets.find(s => s.id === t.sheetId)!;
  let col = -1;
  for (let c = t.c1; c <= t.c2; c++) if (String(getRaw(sheet, t.headerRow, c) ?? '').toLowerCase() === oldName.toLowerCase()) col = c;
  if (col < 0) return wb;
  const s2 = setCells(sheet, [{ r: t.headerRow, c: col, v: newName }]);
  let next: Workbook = { ...wb, sheets: wb.sheets.map(s => (s.id === sheet.id ? s2 : s)) };
  const low = oldName.toLowerCase();
  next = mapAllFormulas(next, (f, host) => mapRefs(f, r => r, (st, text) => {
    const targets = st.table ? st.table.toLowerCase() === t.name.toLowerCase() : host.id === t.sheetId;
    if (!targets || !st.cols?.some(c => c?.toLowerCase() === low)) return text;
    const cols = st.cols.map(c => (c && c.toLowerCase() === low ? newName : c)) as [string, string?];
    return structToString({ ...st, cols });
  }));
  // fields in reports / pivots / relationships reference columns by name
  const rn = (tableId: string | undefined, column: string | undefined) => (tableId === tid && column?.toLowerCase() === oldName.toLowerCase() ? newName : column);
  next = {
    ...next,
    relationships: next.relationships.map(r => ({ ...r, fromColumn: rn(r.fromTable, r.fromColumn)!, toColumn: rn(r.toTable, r.toColumn)! })),
  };
  return next;
}

export function defaultTableName(sheetName: string, idx: number) {
  return sanitizeTableName(idx > 0 ? `${sheetName}_${idx + 1}` : sheetName);
}

export { colToLetters };

/** Rename a defined name and every formula that uses it: cells, conditional formatting, other names and validation rules. */
export function renameDefinedName(wb: Workbook, oldName: string, newName: string): Workbook {
  const low = oldName.toLowerCase();
  if (!newName || low === newName.toLowerCase() && oldName === newName) return wb;
  const swap = (f: string): string => {
    if (!isFormula(f)) return f;
    let toks;
    try { toks = tokenize(f.slice(1)); } catch { return f; }
    if (!toks.some(t => t.t === 'name' && t.v.toLowerCase() === low)) return f;
    return '=' + toks.map(t => (t.t === 'name' && t.v.toLowerCase() === low ? newName : t.s)).join('');
  };
  const body = (ref: string) => swap('=' + ref.replace(/^=/, '')).slice(1);
  const next = mapAllFormulas(wb, f => swap(f));
  return { ...next, names: next.names?.map(n => ({ ...n, name: n.name.toLowerCase() === low ? newName : n.name, ref: body(n.ref) })) };
}

/** Turn a heading into a valid defined name ("Unit price" → Unit_price), or '' when nothing is left. */
export function nameFromLabel(label: string): string {
  let n = label.trim().replace(/[^A-Za-z0-9_.\\]+/g, '_').replace(/^_+|_+$/g, '');
  if (!n) return '';
  if (/^[0-9.]/.test(n)) n = '_' + n;
  // names that look like cell addresses (Q1, FY2026) or R1C1 references aren't allowed: Excel adds an underscore
  if (/^[A-Za-z]{1,3}\d+$/.test(n) || /^[RrCc]$/.test(n) || /^[Rr]\d*[Cc]\d*$/.test(n)) n += '_';
  return n;
}

/**
 * Excel's Formulas > Create from Selection: one name per column (from the top row) and/or per row
 * (from the left column), each referring to the cells next to its label.
 */
export function namesFromSelection(sheet: Sheet, range: Range, opts: { top: boolean; left: boolean; bottom?: boolean; right?: boolean }, valueOf: (r: number, c: number) => Value): { name: string; ref: string }[] {
  const out: { name: string; ref: string }[] = [];
  const q = quoteSheetName(sheet.name);
  const abs = (r1: number, c1: number, r2: number, c2: number) => `${q}!$${colToLetters(c1)}$${r1 + 1}` + (r1 === r2 && c1 === c2 ? '' : `:$${colToLetters(c2)}$${r2 + 1}`);
  const label = (r: number, c: number) => { const v = valueOf(r, c); return v === null || v === undefined || isError(v) ? '' : nameFromLabel(formatValue(v as Scalar).text); };
  const r1 = range.r1 + (opts.top ? 1 : 0), r2 = range.r2 - (opts.bottom ? 1 : 0);
  const c1 = range.c1 + (opts.left ? 1 : 0), c2 = range.c2 - (opts.right ? 1 : 0);
  if (r1 > r2 || c1 > c2) return out;
  const add = (name: string, ref: string) => { if (name && !out.some(o => o.name.toLowerCase() === name.toLowerCase())) out.push({ name, ref }); };
  if (opts.top) for (let c = c1; c <= c2; c++) add(label(range.r1, c), abs(r1, c, r2, c));
  if (opts.bottom) for (let c = c1; c <= c2; c++) add(label(range.r2, c), abs(r1, c, r2, c));
  if (opts.left) for (let r = r1; r <= r2; r++) add(label(r, range.c1), abs(r, c1, r, c2));
  if (opts.right) for (let r = r1; r <= r2; r++) add(label(r, range.c2), abs(r, c1, r, c2));
  return out;
}
