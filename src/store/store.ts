import { tidyStatements } from '../engine/statements';
import { parseClipboardHtml } from '../engine/htmlPaste';
import { create } from 'zustand';
import { useUi } from './ui';
import type { Workbook, Sheet, CellAddr, Range, CellStyle, Raw, Table, Relationship, Measure, CalcGroup, Report, ReportPage, Visual, Bookmark, ButtonAction, PivotDef, CommentThread, CondFormat, CondFormatInput, FilterCriterion, WorkbookSettings, DataValidation, NamedRange, Macro, RecipeStep, DataAlert, FxRates, CustomFormula } from '../engine/types';
import { validationAt, checkValidation, errorStyleOf } from '../engine/validation';
import { learn, runProgram } from '../engine/flashfill';
import { bestSpelling } from '../engine/doctor';
import { autoFormatSheet } from '../engine/autoformat';
import { recommendPivots } from '../engine/autopivot';
import { fetchFxRates, swapCurrency, swapFormatCurrency, formatCurrencyCode, currencyFormat, currencyByCode, measureOfColumn } from '../engine/currency';
import { formatValue } from '../engine/format';
import { CalcEngine } from '../engine/calc';
import { whenBigFormulasWanted, takeBigFormulaQuestions, putBigFormulaAnswer } from '../engine/bigFormulas';
import { whenPyCellsWanted, takePyCellJobs, putPyCellAnswer, clearPyCellAnswers, type PyCellAnswer, type PyCellJob } from '../engine/pyCells';
import { syncTrust, isRestricted, onTrusted } from '../security/trust';
import { CellError, type Value } from '../engine/types';
import { Model } from '../engine/model';
import { renameTableInDax, renameColumnInDax } from '../engine/daxRefs';
import { syncSlicers, captureBookmark, bookmarkParams, applyBookmark as applyBookmarkTo, clearSlicers as clearSlicersOn, resolveButton, backTarget, moveVisual, type ButtonOutcome } from '../engine/reportOps';
import { calendarRows, modelDateRange, wholeYears, dateColumns } from '../engine/calendar';
import {
  createWorkbook, setCells, setStyles, patchStyle, addSheet as addSheetOp, renameSheet as renameSheetOp, deleteSheet as deleteSheetOp,
  duplicateSheet as duplicateSheetOp, moveSheet as moveSheetOp, insertOrDelete, sortRange as sortRangeOp, createTable as createTableOp,
  growTables, fillCalculatedColumn, tableHeaderAt, uniqueName, renameDefinedName, renameTable as renameTableOp, renameTableColumn as renameTableColumnOp, getRaw, getStyle, usedExtent, currentRegion, hasReportContent, NO_REPORT_DATA, type CellUpdate, type SortKey,
  copyArea, COPY_TOO_BIG,
} from '../engine/workbook';
import { normRange, newId, inRange, rangesIntersect, colToLetters, addrToA1, rangeToA1, cellKey, SHEET_ROWS, SHEET_COLS, SHEET_LIMIT_MESSAGE, pastSheetEnd } from '../engine/address';
import { parseInput } from '../engine/values';
import { shiftFormula, isFormula, tokenize, FormulaSyntaxError, parse } from '../engine/formula/parser';
import { evaluateCustomFormula } from '../engine/customFormula';
import { saveLocal, saveVersion, keepStorage, loadLocal, isStoredCopy, markOpened } from '../io/persist';
import { announceSave, savedElsewhere, noteSavedElsewhere, resolveConflict } from './tabs';

const OTHER_TAB = 'this workbook was saved from another tab, so this tab is not saving over it until you choose which copy to keep';
import { detectTopicSections, topicGrid, repairedPasteGrid } from '../io/pasteParser';
import type { SavedQuery } from '../engine/queries';
import { isDateFormat } from '../engine/format';
import { seriesFor, FILL_MODE_LABELS, setCustomLists, type FillMode } from '../engine/fill';
import { pasteSpecial as pasteSpecialOp, copiedValidations, type CopiedBlock, type PasteOptions } from '../engine/paste';
import { replaceAll, commentAuthor, type FindScope, type FindLookIn } from '../engine/findReplace';
import { commentPeople, findMentions } from '../engine/comments';
import type { RecordedStep } from '../macros/recorded';
import { bigBridge } from './bigBridge';
import { MAX_ROWS_PER_STEP } from '../engine/bigRows';
import { insertCheckboxes as insertCheckboxesOp, toggleCheckboxes as toggleCheckboxesOp, deleteCheckboxes as deleteCheckboxesOp } from '../engine/checkbox';
import {
  checkWorkbookChange, checkOp, cellIsLocked, canSelectCell, checkPassword, hashPassword, PROTECTED_MESSAGE, STRUCTURE_MESSAGE, DEFAULT_PROTECTION_OPTIONS,
  type ChangeAllowance, type ProtectedOp, type SheetProtectionOptions, type ProtectionHash, type AllowEditRange,
} from '../engine/protection';
import { createFilterView as createFilterViewOp, showFilterView as showFilterViewOp, renameFilterView as renameFilterViewOp, deleteFilterView as deleteFilterViewOp, duplicateFilterView as duplicateFilterViewOp, rememberViewSort } from '../engine/filterViews';
import { insertPageBreak as insertPageBreakOp, removePageBreak as removePageBreakOp, resetPageBreaks as resetPageBreaksOp, moveBreak, printRange } from '../engine/pagination';
import { syncPivots, pivotAt, pivotBlock, layoutPivot, erasePivot, drillRows, resetPivotCache, type PivotBlock } from '../engine/pivotLayout';

export const PIVOT_READ_ONLY = 'You can\'t change this part of a PivotTable. Change its fields in the PivotTable Fields pane, or use Data > Refresh.';

export type View = 'sheet' | 'data' | 'pivot' | 'report' | 'consolidated' | 'code';
export type ColumnTransform = 'trim' | 'upper' | 'lower' | 'proper' | 'toNumber' | 'toDate' | 'toText' | 'fillDown' | 'replace' | 'clean';

/** Pivots and report visuals that use a renamed column follow it to its new name. */
export function renameFieldRefs(wb: Workbook, tableId: string, oldName: string, newName: string): Workbook {
  const fix = (f: import('../engine/types').FieldRef) => (f.table === tableId && f.column?.toLowerCase() === oldName.toLowerCase() ? { ...f, column: newName } : f);
  const same = (k: string) => k.toLowerCase() === oldName.toLowerCase();
  const rekey = <T,>(m: Record<string, T> | undefined, val?: (v: T) => T) => (m ? Object.fromEntries(Object.entries(m).map(([k, v]) => [same(k) ? newName : k, val ? val(v) : v])) : m);
  return {
    ...wb,
    // column properties (Summarize by, Sort by column, data type) and hierarchy levels follow the new name
    tables: wb.tables.map(t => (t.id !== tableId || !(t.summarizeBy || t.sortBy || t.columnTypes) ? t : { ...t, summarizeBy: rekey(t.summarizeBy), sortBy: rekey(t.sortBy, v => (same(v) ? newName : v)), columnTypes: rekey(t.columnTypes) })),
    hierarchies: wb.hierarchies?.map(h => (h.tableId === tableId ? { ...h, levels: h.levels.map(l => (same(l) ? newName : l)) } : h)),
    pivots: wb.pivots.map(p => ({ ...p, rows: p.rows.map(fix), cols: p.cols.map(fix), values: p.values.map(fix), filters: p.filters.map(x => ({ ...x, field: fix(x.field) })) })),
    reports: wb.reports.map(rep => ({ ...rep, pages: rep.pages.map(pg => ({ ...pg, filters: pg.filters.map(x => ({ ...x, field: fix(x.field) })), visuals: pg.visuals.map(v => ({ ...v, category: v.category.map(fix), series: v.series && fix(v.series), values: v.values.map(fix), secondary: v.secondary?.map(fix), filters: v.filters.map(x => ({ ...x, field: fix(x.field) })) })) })) })),
  };
}

/** Rename a table column and everything that names it: formulas, pivots, visuals, relationships and measures. */
function renameColumnEverywhere(wb: Workbook, tableId: string, oldName: string, newName: string): Workbook {
  const next = renameFieldRefs(renameTableColumnOp(wb, tableId, oldName, newName), tableId, oldName, newName);
  const tname = next.tables.find(t => t.id === tableId)?.name;
  if (!tname) return next;
  // Table[Old] in a measure's DAX becomes Table[New]
  return { ...next, measures: next.measures.map(m => { const f = renameColumnInDax(m.formula, tname, oldName, newName); return f === m.formula ? m : { ...m, formula: f }; }) };
}

// Data-prep steps are recorded per table so they can be replayed when the data is refreshed.
let replaying = false;
function withRecipe(w: Workbook, tableId: string, step: RecipeStep): Workbook {
  if (replaying) return w;
  const cur = w.recipes?.[tableId] ?? [];
  // repeating the same column step (e.g. trim twice) is recorded once
  if (cur.length && JSON.stringify(cur[cur.length - 1]) === JSON.stringify(step)) return w;
  return { ...w, recipes: { ...(w.recipes ?? {}), [tableId]: [...cur, step] } };
}

/** `extra`: further blocks picked with Ctrl+click (the anchor/focus block is the one being worked in). */
export interface SheetSelection { anchor: CellAddr; focus: CellAddr; extra?: Range[] }

/** Most cells one Lock/Unlock can change (each is kept by itself). */
export const UNLOCK_CELL_LIMIT = 2_000_000;

/**
 * The cells a Lock/Unlock changes: all of the selection, or, for whole columns, the rows in use and
 * 10,000 below them (said in a note). A selection too big for that is refused, never half done.
 */
export function unlockPlan(range: Range, usedRows: number): { range: Range; note?: string } | { error: string } {
  const cols = range.c2 - range.c1 + 1;
  let r2 = range.r2, note: string | undefined;
  const whole = range.r1 === 0 && range.r2 >= Math.max(usedRows + 10_000, 100_000);
  if (whole) { r2 = Math.max(0, usedRows - 1) + 10_000; note = `Whole columns: rows 1 to ${(r2 + 1).toLocaleString()} (the data and 10,000 rows below it) were changed.`; }
  const cells = (r2 - range.r1 + 1) * cols;
  if (cells > UNLOCK_CELL_LIMIT) return { error: `That selection has ${cells.toLocaleString()} cells; Lock and Unlock change at most ${UNLOCK_CELL_LIMIT.toLocaleString()} at once, so nothing was changed. Select fewer rows or columns, or use Review > Allow Edit Ranges for a large area.` };
  return { range: { ...range, r2 }, note };
}

export interface ToastAction { label: string; run: () => void }
/** `action` is the first of `actions` (kept for callers that look for one). */
export interface Toast { id: number; msg: string; kind: 'info' | 'error' | 'success'; action?: ToastAction; actions?: ToastAction[] }

export interface ClipboardData extends CopiedBlock { cut: boolean }

export interface CrossFilter { visualId: string; filters: { field: import('../engine/types').FieldRef; values: string[] }[] }
/** A drill-through in progress: the target page shows only the data point that was drilled from. */
export interface DrillState { pageId: string; fromPageId: string; filters: import('../engine/types').VisualFilter[]; label: string }

interface State {
  wb: Workbook;
  engine: CalcEngine;
  model: Model;
  gen: number;
  started: boolean;
  view: View;
  activeSheetId: string;
  selections: Record<string, SheetSelection>;
  activePivotId?: string;
  activeReportId?: string;
  activePageId?: string;
  selectedVisualId?: string;
  crossFilter?: CrossFilter;
  drill?: DrillState;
  /** pages visited before the open one, for Back buttons */
  pageHistory: string[];
  undoStack: { wb: Workbook; label: string }[];
  redoStack: { wb: Workbook; label: string }[];
  lastSavedAt?: number;
  /** Why the last autosave failed, until one succeeds again. */
  saveError?: string;
  /** Counts changes to the open workbook (opening one counts too). The save badge compares it with
   * `savedRev`, so "Saved" is only shown for the copy on screen, never for an earlier one. */
  docRev: number;
  /** The `docRev` of the copy last written to this device (or opened from it unchanged). */
  savedRev: number;
  /** Another tab saved this workbook after this tab opened it: this tab writes nothing until the
   * person loads the newer copy or keeps this tab's copy. Shown ahead of any earlier "Saved". */
  saveConflict: boolean;
  toasts: Toast[];
  clipboard: ClipboardData | null;
  editing: boolean;
  lastRepeat?: () => void;
  recording?: { steps: RecordedStep[]; sheetId: string; startSheet: string };
}

interface Actions {
  // lifecycle
  openWorkbook(wb: Workbook, note?: string): void;
  /** Statement-like sheets (line items down, years or months across) get a live long table that analysis reads: before Auto-build and Ask. */
  prepareStatements(): number;
  /** Put in changes that arrived from a shared copy (Drive live sync) without disturbing this person:
   * the sheet, selection, view and undo history stay as they are, and nothing animates or opens. */
  applyRemote(wb: Workbook): void;
  newWorkbook(): void;
  closeWorkbook(): void;
  setView(v: View): void;
  /** Show a short message; returns its id so it can be updated (one message per event, not a stack). */
  toast(msg: string, kind?: Toast['kind'], action?: ToastAction | ToastAction[], durationMs?: number): number;
  /** Change a message that is still showing (adds a finding to it, say). False when it has gone. */
  updateToast(id: number, patch: { msg?: string; kind?: Toast['kind']; actions?: ToastAction[] }, durationMs?: number): boolean;
  dismissToast(id: number): void;
  /** Keep a message up while the pointer or keyboard is on it; it goes a little after it is left. */
  holdToast(id: number, held: boolean): void;
  /** Write any autosave that is still waiting (used before the desktop app closes). */
  /** `overwrite`: the person chose to keep this tab's copy over one another tab saved. */
  flushSave(opts?: { overwrite?: boolean }): Promise<void>;
  /** Another tab saved the open workbook first: stop saving, show it, and offer both copies (once). */
  saveConflictFound(id: string): void;
  /** Show the two choices again (the save badge offers them while there is a conflict). */
  offerCopyChoice(): void;
  /** Drop this tab's unsaved edits and open the copy saved on this device. */
  loadNewerCopy(): Promise<boolean>;
  /** The person chose this tab's copy: save it over the newer one (the other tab is then told). */
  keepThisCopy(): Promise<boolean>;
  commit(label: string, fn: (wb: Workbook) => Workbook): void;
  /** runs several store actions so that one Ctrl+Z undoes them all */
  undoGroup(label: string, fn: () => void): void;
  /** A change that is not an undo step of its own (a big table's preview catching up with its rows). */
  commitQuiet(label: string, fn: (wb: Workbook) => Workbook): void;
  /** A change MeeBI makes itself (not the user's edit): allowed on protected sheets, not an undo step. */
  commitSystem(label: string, fn: (wb: Workbook) => Workbook): void;
  undo(): void;
  redo(): void;
  setWorkbookName(name: string): void;
  setSettings(p: Partial<WorkbookSettings>): void;
  /** Default currency for the workbook; every currency format switches to it. */
  setCurrency(code: string): void;
  /** Store exchange rates with the workbook (formulas recalculate). */
  setFxRates(fx: FxRates | undefined): void;
  /** Download current exchange rates. Only runs when the person asks; nothing refreshes by itself. */
  refreshFxRates(base?: string): Promise<boolean>;
  setEditing(b: boolean): void;
  /** Recalculate all formulas and refresh the data model. */
  recalc(): void;

  // sheets
  setActiveSheet(id: string): void;
  addSheet(): void;
  renameSheet(id: string, name: string): void;
  deleteSheet(id: string): void;
  duplicateSheet(id: string): void;
  moveSheet(id: string, to: number): void;
  /** Hide or show a sheet's tab (Excel's Hide / Unhide). At least one sheet stays visible. */
  hideSheet(id: string, hide: boolean): void;
  setTabColor(id: string, color?: string): void;
  updateSheet(id: string, fn: (s: Sheet) => Sheet, label?: string): void;
  growSheet(id: string, rowCount: number, colCount: number): void;
  // Excel extras
  addValidation(sheetId: string, v: Omit<DataValidation, 'id'>): void;
  removeValidations(sheetId: string, range: Range): void;
  setNote(sheetId: string, r: number, c: number, text: string | null): void;
  setLink(sheetId: string, r: number, c: number, url: string | null, label?: string): void;
  /** Replace the defined names; `renames` (old → new) are carried into every formula that uses them. */
  setNames(names: NamedRange[], renames?: { from: string; to: string }[]): void;
  /** Protect (with an optional password hash and Excel's options) or unprotect a sheet. Unprotecting a sheet with a password needs unprotectSheet. */
  protectSheet(sheetId: string, on: boolean, opts?: { password?: ProtectionHash; allow?: Partial<SheetProtectionOptions> }): void;
  /** Unprotect after checking the password; false (and a message) when it's wrong. */
  unprotectSheet(sheetId: string, password?: string): boolean;
  setUnlocked(sheetId: string, range: Range, unlocked: boolean): void;
  /** Review > Allow Edit Ranges (only while the sheet is unprotected, like Excel). */
  setAllowRanges(sheetId: string, ranges: AllowEditRange[]): void;
  /** Review > Protect Workbook: protect the structure (with an optional password), or unprotect it (checking the password). */
  protectWorkbook(on: boolean, password?: string): boolean;
  /** Is this structural change allowed on a protected sheet? Shows Excel's message when not. */
  allowedOn(sheetId: string, op: ProtectedOp, range?: Range): boolean;
  // filter views (Data tab)
  createFilterView(name?: string): void;
  /** Show a filter view (null: back to the sheet's own filter). */
  showFilterView(id: string | null): void;
  renameFilterView(id: string, name: string): void;
  deleteFilterView(id: string): void;
  duplicateFilterView(id: string): void;
  // page breaks (Page Layout tab)
  insertPageBreak(): void;
  removePageBreak(): void;
  resetPageBreaks(): void;
  /** Page Break Preview: drag a break from one row/column to another (out of the print range removes it). */
  movePageBreak(axis: 'row' | 'col', from: number, to: number): void;
  flashFill(sheetId: string, r: number, c: number): number;
  fillSelectionWith(text: string): string | null;
  repeatLast(): void;
  // macros
  saveMacro(m: Macro): void;
  deleteMacro(id: string): void;
  startRecording(): void;
  stopRecording(): { steps: RecordedStep[]; startSheet: string } | null;

  // selection & cells
  select(sheetId: string, anchor: CellAddr, focus?: CellAddr, keepExtra?: boolean): void;
  /** Ctrl+click: keep what is selected and start another block at `anchor`. */
  addSelection(sheetId: string, anchor: CellAddr, focus?: CellAddr): void;
  selectedRange(sheetId?: string): Range;
  /** every selected block: the current one first, then the Ctrl+click ones */
  selectedRanges(sheetId?: string): Range[];
  setCellInput(sheetId: string, r: number, c: number, text: string): string | null;
  setRangeRaw(sheetId: string, r: number, c: number, grid: Raw[][], label?: string): void;
  clearRange(sheetId: string, range: Range, what: 'contents' | 'formats' | 'all' | 'notes'): void;
  styleRange(sheetId: string, range: Range, patch: Partial<CellStyle>): void;
  /** Insert → Checkbox: the selection shows TRUE/FALSE as checkboxes (its empty cells become FALSE). */
  insertCheckboxes(sheetId?: string): void;
  /** Tick or untick checkbox cells (all ticked → all unticked, else all ticked). False when none is a checkbox. */
  toggleCheckboxes(sheetId: string, cells: CellAddr[]): boolean;
  /** Delete on checkbox cells: untick, or remove the checkboxes when none is ticked. False when the ranges have none. */
  deleteCheckboxes(sheetId: string, ranges: Range[]): boolean;
  styleSelection(patch: Partial<CellStyle> | ((prev: CellStyle | undefined) => Partial<CellStyle>)): void;
  applyCellStyleBulk(target: 'headers' | 'data', allSheets: boolean): void;
  copy(cut: boolean): ClipboardData | null;
  pasteInternal(target: CellAddr, data: ClipboardData, mode?: 'all' | 'values' | 'formats' | 'formulas' | 'transpose'): void;
  /** Paste Special: part of what was copied, optionally combined with what is there. */
  pasteSpecial(target: CellAddr, data: ClipboardData, opts: PasteOptions): void;
  pasteText(target: CellAddr, text: string): void;
  /** Paste what Excel or Google Sheets copied, keeping text cells, exact numbers, formats and styles; false when the HTML has no table. */
  pasteHtml(target: CellAddr, html: string): boolean;
  fill(dir: 'down' | 'right'): void;
  autoFill(sheetId: string, src: Range, dest: Range, mode?: FillMode): void;
  insertRows(at: number, n: number): void;
  deleteRows(at: number, n: number): void;
  insertCols(at: number, n: number): void;
  deleteCols(at: number, n: number): void;
  /** Insert or delete just the selected cells, shifting the rest of their rows or columns (Excel's Insert/Delete cells). */
  shiftCells(range: Range, dir: 'down' | 'right', insert: boolean): void;
  sort(range: Range, keys: SortKey[], hasHeader: boolean): void;
  merge(range: Range, mode: 'merge' | 'center' | 'across'): void;
  unmerge(range: Range): void;
  setFreeze(rows: number, cols: number): void;
  setColWidth(sheetId: string, cols: number[], w: number): void;
  setRowHeight(sheetId: string, rows: number[], h: number): void;
  hideCols(cols: number[], hide: boolean): void;
  hideRows(rows: number[], hide: boolean): void;
  toggleFilter(): void;
  /** Tidy a sheet: drop empty rows/cols above and left of the data, style + freeze the header, number formats, column widths. */
  autoFormat(sheetId?: string): string[];
  setFilterCriterion(col: number, crit: FilterCriterion | null): void;
  addCondFormat(cf: CondFormatInput): void;
  removeCondFormats(range: Range | null): void;
  findReplace(find: string, replace: string, opts: { matchCase: boolean; whole: boolean; allSheets: boolean; regex?: boolean; scope?: FindScope; lookIn?: FindLookIn; sheetId?: string; selection?: Range }): number;
  /** Start a comment thread; `assign` assigns it to a person (usually one @mentioned in it). */
  addComment(sheetId: string, r: number, c: number, text: string, opts?: { assign?: string }): void;
  replyComment(sheetId: string, r: number, c: number, text: string, opts?: { assign?: string }): void;
  /** Assign a comment thread to a person, or take the assignment off (null). */
  assignComment(sheetId: string, r: number, c: number, person: string | null): void;
  editComment(sheetId: string, r: number, c: number, replyId: string, text: string): void;
  deleteCommentReply(sheetId: string, r: number, c: number, replyId: string): void;
  resolveComment(sheetId: string, r: number, c: number, resolved: boolean): void;
  deleteComment(sheetId: string, r: number, c: number): void;
  removeDuplicates(range: Range, cols: number[], hasHeader: boolean): number;
  textToColumns(range: Range, delimiter: string): void;

  // data model
  createTable(sheetId: string, range: Range, name?: string, hasHeaders?: boolean): Table | null;
  deleteTable(id: string): void;
  renameTable(id: string, name: string): void;
  renameTableColumn(tableId: string, oldName: string, newName: string): void;
  setColumnFormat(tableId: string, column: string, nf: string): void;
  /** One column's currency (and the measures that only add it up), leaving the rest of the workbook as it is. */
  setColumnCurrency(tableId: string, column: string, code: string, fmt?: string): void;
  transformColumn(tableId: string, column: string, op: ColumnTransform, arg?: { find?: string; replace?: string }): number;
  addCalculatedColumn(tableId: string, name: string, formula: string): string | null;
  /** Several calculated columns at once, in one recalculation (much faster on a big table than one by one). */
  addCalculatedColumns(tableId: string, cols: { name: string; formula: string }[]): string | null;
  /** Apply one data-prep step to a table (recorded in the table's recipe unless replaying). Returns cells/rows changed. */
  applyStep(tableId: string, step: RecipeStep, record?: boolean): number;
  unifyValues(tableId: string, column: string, map: Record<string, string>, auto?: boolean): number;
  cleanTableRows(tableId: string, mode: 'dedupe' | 'blank'): number;
  replayRecipe(tableId: string): number;
  /** Replace a table's rows with new data (keeping calculated columns), then replay its recipe. */
  refreshTable(tableId: string, rows: Raw[][], headers: string[]): { rows: number; missing: string[] };
  setAlerts(alerts: DataAlert[]): void;
  removeBlankRows(tableId: string): number;
  createTableFromGrid(name: string, grid: Raw[][], formats?: Record<string, string | undefined>): Table | null;
  /** Save (add or update) a Get data query. */
  saveQuery(q: SavedQuery): void;
  deleteQuery(id: string): void;
  /** Put a query's result into its table: a new sheet the first time, the same table (same id, so reports keep working) after that. */
  loadQueryResult(queryId: string, headers: string[], rows: Raw[][], formats?: (string | undefined)[]): Table | null;
  addRelationship(r: Omit<Relationship, 'id'>): void;
  updateRelationship(id: string, p: Partial<Relationship>): void;
  deleteRelationship(id: string): void;
  addMeasure(m: Omit<Measure, 'id'>): Measure;
  updateMeasure(id: string, p: Partial<Measure>): void;
  deleteMeasure(id: string): void;
  /** Make (or rebuild) the calendar table from every date in the model, for a fiscal start month; optionally link date columns to it. */
  buildCalendar(opts: { fiscalYearStart: number; link: boolean }): Table | null;
  addCalcGroup(g: Omit<CalcGroup, 'id'>): CalcGroup;
  updateCalcGroup(id: string, p: Partial<CalcGroup>): void;
  deleteCalcGroup(id: string): void;
  /** Where a table card sits on the model diagram. */
  moveModelCard(tableId: string, pos: { x: number; y: number }): void;

  // custom formulas
  addCustomFormula(f: Omit<CustomFormula, 'id'> & { id?: string }): CustomFormula;
  deleteCustomFormula(id: string): void;
  importCustomFormulas(imported: CustomFormula[]): number;
  applyCustomFormula(id: string, targetTableId: string, outputColName: string, placement?: 'single' | 'broadcast'): boolean;

  // pivots
  addPivot(tableId: string): void;
  /** Build the pivot tables the data calls for (see engine/autopivot) and open the first. Returns how many were added. */
  autoPivots(): number;
  updatePivot(id: string, p: Partial<PivotDef>): void;
  deletePivot(id: string): void;
  setActivePivot(id?: string): void;
  /**
   * Insert > PivotTable: an Excel-style PivotTable drawn into a sheet, from a table or a range (made
   * into a table so the pivot follows it), on a new sheet or at a cell. Returns the pivot's id.
   */
  insertPivotTable(source: { tableId: string } | { sheetId: string; range: Range }, dest: 'new' | { sheetId: string; r: number; c: number }): string | null;
  /** Put a pivot onto a sheet, or move it to another place. */
  placePivot(id: string, dest: 'new' | { sheetId: string; r: number; c: number }): void;
  /** Data > Refresh: draw placed pivots again from their source (all of them, or one). */
  refreshPivots(id?: string): Promise<void>;
  /** Expand or collapse a row group of a placed pivot. */
  togglePivotGroup(id: string, path: string): void;
  /** Double-click a pivot value: its source rows on a new sheet. False when the cell holds no value of a pivot. */
  drillPivot(sheetId: string, r: number, c: number): boolean;

  // reports
  addReport(): Report;
  updateReport(id: string, fn: (r: Report) => Report, label?: string): void;
  deleteReport(id: string): Promise<void> | void;
  setActiveReport(id?: string, pageId?: string): void;
  addPage(): void;
  updatePage(fn: (p: ReportPage) => ReportPage, label?: string): void;
  addVisual(v: Partial<Visual> & Pick<Visual, 'type'>): Visual | null;
  updateVisual(id: string, fn: (v: Visual) => Visual, label?: string): void;
  /** Slicer selections: saved with the report but not added to undo history. */
  setVisualFiltersSilently(id: string, filters: Visual['filters']): void;
  deleteVisual(id: string): void;
  selectVisual(id?: string): void;
  setCrossFilter(cf?: CrossFilter): void;
  /** Open a drill-through page filtered to one data point; drillBack returns to the page it came from. */
  drillThrough(d: DrillState): void;
  drillBack(): void;
  /** Visual settings changed by using the visual (a decomposition tree path): saved, not added to undo. */
  setVisualFormatSilently(id: string, format: Partial<Visual['format']>): void;
  /** Selection pane: show or hide a visual, and move it through the layers. */
  setVisualHidden(id: string, hidden: boolean): void;
  moveVisualLayer(id: string, to: 'forward' | 'backward' | 'front' | 'back'): void;
  /** Move a visual of the open report to another page (a page id, or 'new' for a new page). Returns the page it went to. */
  moveVisualToPage(id: string, to: string): string | undefined;
  /** Copy a visual of the open report to another page (a page id, or 'new' for a new page). Returns the page it went to. */
  copyVisualToPage(id: string, to: string): string | undefined;
  /** Bookmarks of the open report: capture the open page, re-capture, rename, delete and apply. */
  addBookmark(name?: string): Bookmark | null;
  updateBookmark(id: string): void;
  renameBookmark(id: string, name: string): void;
  deleteBookmark(id: string): void;
  applyBookmark(id: string): void;
  /** Clear every slicer that filters the open page, and any selection in a visual. */
  clearAllSlicers(): void;
  /** Go back to the page visited before this one (or out of a drill-through). */
  pageBack(): boolean;
  /** Do what a button does; a web address is returned for the caller to open. */
  runButtonAction(action: ButtonAction | undefined): ButtonOutcome;
}

export type Store = State & Actions;

let toastId = 0;
/** When each message goes, and how long it had left when it was held. */
const toastTimers = new Map<number, { timer?: ReturnType<typeof setTimeout>; left: number; at: number }>();
/** Time to read a message: a few seconds, more for longer text and for one with buttons. */
export function toastDuration(msg: string, kind: Toast['kind'], actions: number): number {
  const reading = 2500 + msg.length * 55;
  return Math.min(16_000, Math.max(kind === 'error' || actions ? 9000 : 4000, reading + actions * 1500));
}
let saveTimer: ReturnType<typeof setTimeout> | undefined;
let savePending = false;
let saving: Promise<void> | null = null;   // an autosave being written right now
let flushing: Promise<void> | null = null;   // a save started because the page is closing
let leaving: Promise<void> | null = null;   // the last edits of a workbook being closed or switched away from
/** Edits not yet written to this device: an autosave waiting, or one being written. */
export const hasUnsavedWork = () => savePending || !!saving || !!flushing || !!leaving;

export type SaveStatus = 'conflict' | 'error' | 'unsaved' | 'saved' | 'idle';
/** What the save badge says. A conflict comes first (an earlier successful save does not hide it),
 * then a failed save, then edits not yet written; "saved" only when the copy on screen is the one
 * written (or opened unchanged). */
export function saveStatus(s: Pick<State, 'saveConflict' | 'saveError' | 'docRev' | 'savedRev' | 'lastSavedAt'>): SaveStatus {
  if (s.saveConflict) return 'conflict';
  if (s.saveError) return 'error';
  if (s.docRev !== s.savedRev) return 'unsaved';
  return s.lastSavedAt ? 'saved' : 'idle';
}
let lastVersionAt = Date.now();
let retryTimer: ReturnType<typeof setTimeout> | undefined;
/** The two "which copy to keep" messages, taken down once a copy has been chosen. */
let conflictToasts: number[] = [];
/** After a failed autosave, the next try. */
const SAVE_RETRY_MS = 15_000;
let lastSaveWarning = 0;

/** Normalise a typed formula: upper-case function names, balance parentheses. */
export function normalizeFormula(text: string): string {
  let src = text.slice(1);
  let open = 0, inStr = false;
  for (const ch of src) { if (ch === '"') inStr = !inStr; else if (!inStr) { if (ch === '(') open++; else if (ch === ')') open--; } }
  if (!inStr && open > 0) src += ')'.repeat(open);
  try {
    const toks = tokenize(src);
    return '=' + toks.map(t => (t.t === 'func' ? t.v + '(' : t.t === 'bool' ? t.s.toUpperCase() : t.s)).join('');
  } catch {
    return '=' + src;
  }
}

export function formulaError(text: string): string | null {
  try { parse(text.slice(1)); return null; } catch (e) { return e instanceof FormulaSyntaxError ? e.message : String(e); }
}

const DATE_FNS = new Set(['DATE', 'TODAY', 'EDATE', 'EOMONTH', 'WORKDAY', 'DATEVALUE', 'WORKDAY.INTL']);
const INHERIT_FNS = new Set(['SUM', 'MIN', 'MAX', 'AVERAGE', 'ROUND', 'ROUNDUP', 'ROUNDDOWN', 'SUMIF', 'SUMIFS', 'AVERAGEIF', 'AVERAGEIFS', 'MINIFS', 'MAXIFS', 'MEDIAN', 'LARGE', 'SMALL', 'IF', 'IFERROR', 'XLOOKUP', 'VLOOKUP', 'INDEX', 'ABS']);

/** Excel-like automatic number format for a newly entered formula. */
export function inferFormulaFormat(formula: string, wb: Workbook, host: Sheet): string | undefined {
  let ast: import('../engine/formula/parser').Node;
  try { ast = parse(formula.slice(1)); } catch { return undefined; }
  const refFormat = (n: import('../engine/formula/parser').Node): string | undefined => {
    if (n.k !== 'ref' || n.ref.a.row === undefined || n.ref.a.col === undefined) return undefined;
    const sh = n.ref.sheet ? wb.sheets.find(x => x.name.toLowerCase() === n.ref.sheet!.toLowerCase()) : host;
    const nf = sh ? getStyle(sh, n.ref.a.row, n.ref.a.col)?.nf : undefined;
    return nf && nf !== 'General' && nf !== '@' ? nf : undefined;
  };
  const walk = (n: import('../engine/formula/parser').Node): string | undefined => {
    switch (n.k) {
      case 'ref': return refFormat(n);
      case 'call':
        if (DATE_FNS.has(n.name)) return 'dd-mm-yyyy';
        if (n.name === 'NOW') return 'dd-mm-yyyy hh:mm';
        if (INHERIT_FNS.has(n.name)) for (const a of n.args) { const f = walk(a); if (f) return f; }
        return undefined;
      case 'bin':
        if (n.op === '+' || n.op === '-') return walk(n.l) ?? walk(n.r);
        return undefined;
      case 'un': return walk(n.e);
      default: return undefined;
    }
  };
  const f = walk(ast);
  // date minus date is a number of days, not a date
  if (f && isDateFormat(f) && ast.k === 'bin' && ast.op === '-' && isDateFormat(walk(ast.r) ?? '')) return undefined;
  return f;
}

/** A cell on a protected sheet that can't be changed (locked, and not in an allow-edit range). */
export function isLocked(s: Sheet, r: number, c: number) {
  return cellIsLocked(s, r, c);
}

// What the next commit may skip in the protection check: a change already checked by its action.
let allowance: ChangeAllowance = {};
function trusted<T>(a: ChangeAllowance, fn: () => T): T {
  const prev = allowance;
  allowance = a;
  try { return fn(); } finally { allowance = prev; }
}

// Macro recorder hook: store actions write down steps while recording (turned into JavaScript or Python when it stops).
let recorder: ((fn: RecordedStep['fn'], args: unknown[], sheetId: string) => void) | null = null;
function recordAction(fn: RecordedStep['fn'], args: unknown[], sheetId: string) { recorder?.(fn, args, sheetId); }

/** The sheet to show: `id` when it exists and is visible, else the first visible sheet. */
export function shownSheetId(wb: Workbook, id?: string): string {
  const cur = id ? wb.sheets.find(x => x.id === id) : undefined;
  if (cur && !cur.hidden) return cur.id;
  return (wb.sheets.find(x => !x.hidden) ?? wb.sheets[0]).id;
}

/** A format over many rows of a big table goes on its whole columns, as one column format, instead of one entry per cell. */
function bigWide(sheetId: string, range: Range): Range {
  if (range.r2 - range.r1 + 1 <= 20_000 || range.r1 === 0 || !bigBridge(sheetId)) return range;
  return { ...range, r1: 0, r2: 1_048_575 };
}

function mapSheet(wb: Workbook, id: string, fn: (s: Sheet) => Sheet): Workbook {
  let changed = false;
  const sheets = wb.sheets.map(s => { if (s.id !== id) return s; const n = fn(s); if (n !== s) changed = true; return n; });
  return changed ? { ...wb, sheets } : wb;
}

export const useStore = create<Store>((set, get) => {
  const initial = createWorkbook();
  const engine = new CalcEngine(initial);

  const apply = (next: Workbook, label: string, record = true, blocks?: Map<string, PivotBlock>, force?: Set<string>, extraState?: Partial<Store>) => {
    const { wb, engine, model } = get();
    if (next === wb && !blocks && !force && !extraState) return;
    if (next !== wb) {
      // protected sheets and a protected workbook structure: refuse the change, with Excel's message
      const why = checkWorkbookChange(wb, next, allowance);
      if (why) { get().toast(why, 'error'); return; }
    }
    engine.update(next);
    model.setWorkbook(next);
    // placed PivotTables follow their definition and source, in the same undo step
    if (next.pivots.some(p => p.place)) {
      const synced = syncPivots(next, model, { blocks, force });
      if (synced.wb !== next) { next = synced.wb; engine.update(next); model.setWorkbook(next); }
      if (synced.stale.length) setTimeout(() => { void refreshBig(synced.stale); });
    }
    if (next === wb && !extraState) return;
    set(s => ({
      wb: next,
      gen: engine.generation,
      docRev: next !== wb ? s.docRev + 1 : s.docRev,
      undoStack: record ? [...s.undoStack.slice(-99), { wb, label }] : s.undoStack,
      redoStack: record ? [] : s.redoStack,
      ...(extraState ?? {}),
    }));
    scheduleSave();
  };

  const scheduleSave = () => {
    clearTimeout(saveTimer);
    savePending = true;
    saveTimer = setTimeout(async () => {
      const wb = get().wb, rev = get().docRev;
      // another tab saved this workbook since: writing now would overwrite its newer edits
      if (savedElsewhere(wb.id)) { get().saveConflictFound(wb.id); return; }
      savePending = false;
      try {
        saving = saveLocal(wb);
        await saving;
        announceSave(wb.id);
        // the badge says "saved" for the copy that was written; an edit made while it was being
        // written keeps docRev ahead, so it still reads as unsaved until its own save
        if (get().wb.id === wb.id) set({ lastSavedAt: Date.now(), saveError: undefined, savedRev: rev, saveConflict: savedElsewhere(wb.id) });
        // ask the browser once not to clear saved work when the disk runs low
        void keepStorage();
        // automatic version snapshot every 10 minutes of editing
        if (Date.now() - lastVersionAt > 10 * 60_000) { lastVersionAt = Date.now(); await saveVersion(wb, 'Automatic snapshot'); }
      }
      catch (e) {
        if (get().wb.id === wb.id) savePending = true;
        // another tab saved this workbook first: nothing was written, the other copy stays whole,
        // and autosave waits for the person to choose which copy to keep (no retry loop)
        if ((e as Error)?.name === 'WorkbookConflictError') { noteSavedElsewhere(wb.id); get().saveConflictFound(wb.id); return; }
        // the edits are still not on this device: keep them counted as unsaved (so closing the tab
        // warns) and try again shortly, e.g. once space was freed
        saveFailed(e);
        clearTimeout(retryTimer);
        // a retry saves the workbook open then, and is checked against the other tabs again
        retryTimer = setTimeout(() => { if (savePending && !saving) scheduleSave(); }, SAVE_RETRY_MS);
      }
      finally { saving = null; }
    }, 700);
  };

  const clearConflictToasts = () => {
    for (const id of conflictToasts) get().dismissToast(id);
    conflictToasts = [];
  };

  /** Closing a workbook or switching to another: its last edits are written now (they would
   * otherwise wait for a timer that the next workbook resets). A stale copy writes nothing. */
  const saveLeaving = (wb: Workbook) => {
    clearTimeout(saveTimer);
    clearTimeout(retryTimer);
    if (!savePending) return;
    savePending = false;
    const keep = { label: 'Keep this tab\'s copy', run: () => { void saveLocal(wb, { overwrite: true }).then(() => { announceSave(wb.id); get().toast(`Saved this tab's copy of "${wb.name}".`, 'success'); }, (e: Error) => get().toast(e.message, 'error')); } };
    if (savedElsewhere(wb.id)) {
      get().toast(`Your last changes to "${wb.name}" in this tab were not saved: another tab saved a newer copy.`, 'error', keep, 30_000);
      return;
    }
    const p = saveLocal(wb).then(() => announceSave(wb.id), (e: Error) => {
      if (e?.name === 'WorkbookConflictError') { noteSavedElsewhere(wb.id); get().toast(`Your last changes to "${wb.name}" in this tab were not saved: another tab saved a newer copy.`, 'error', keep, 30_000); }
      else get().toast(`Your last changes to "${wb.name}" couldn't be saved on this device (${e?.message ?? e}).`, 'error');
    });
    const tracked: Promise<void> = p.finally(() => { if (leaving === tracked) leaving = null; });
    leaving = tracked;
  };

  // autosave that fails (disk full, storage blocked) used to fail silently: say so, and offer a file
  const saveFailed = (e: unknown) => {
    console.warn('Autosave failed', e);
    const msg = String((e as Error)?.name === 'QuotaExceededError' ? 'this device is out of space for saved work' : (e as Error)?.message ?? e);
    set({ saveError: msg });
    if (Date.now() - lastSaveWarning < 120_000) return;
    lastSaveWarning = Date.now();
    get().toast(`Autosave couldn't save your latest changes (${msg}). Save a copy as a file so nothing is lost.`, 'error', {
      label: 'Save a copy',
      run: () => { void import('../ui/shell/fileActions').then(m => m.saveWorkbookFile()); },
    });
  };

  // a big table's pivot is answered by DuckDB over every row, then drawn again
  const refreshBig = async (ids: string[], record = false) => {
    const { withBigAnswers } = await import('../io/bigTables');
    const blocks = new Map<string, PivotBlock>();
    for (const id of ids) {
      const def = get().wb.pivots.find(p => p.id === id);
      if (!def?.place) continue;
      try { blocks.set(id, await withBigAnswers(get().model, () => layoutPivot(get().model, def), 4, { totals: false })); }
      catch (e) { console.warn('Pivot refresh failed', e); }
    }
    if (blocks.size) apply(get().wb, 'Refresh PivotTable', record, blocks);
  };

  const sheet = (id?: string) => { const { wb, activeSheetId } = get(); return wb.sheets.find(s => s.id === (id ?? activeSheetId)) ?? wb.sheets[0]; };

  const inputToUpdates = (s: Sheet, r: number, c: number, text: string): { upd: CellUpdate; nf?: string } => {
    if (text.length > 1 && text[0] === '=') {
      const f = normalizeFormula(text);
      const cur = getStyle(s, r, c)?.nf;
      return { upd: { r, c, v: f }, nf: cur && cur !== 'General' ? undefined : inferFormulaFormat(f, get().wb, s) };
    }
    if (text.startsWith("'")) return { upd: { r, c, v: text.slice(1) } };
    const cur = getStyle(s, r, c)?.nf;
    if (cur === '@') return { upd: { r, c, v: text === '' ? null : text } };
    const p = parseInput(text, get().wb.settings.dateOrder);
    const keepFmt = cur && cur !== 'General' && !(p.format && isDateFormat(p.format) && !isDateFormat(cur));
    return { upd: { r, c, v: p.value }, nf: !keepFmt && p.format ? p.format : undefined };
  };

  /** Move or copy a visual of the open report to another page ('new' makes one), at the bottom of what is there. One undo step. */
  const sendVisualToPage = (id: string, to: string, copy: boolean): string | undefined => {
    const { wb, activeReportId } = get();
    const rep = wb.reports.find(r => r.id === activeReportId);
    const from = rep?.pages.find(p => p.visuals.some(v => v.id === id));
    const v = from?.visuals.find(x => x.id === id);
    if (!rep || !from || !v) return undefined;
    if (to === from.id && !copy) return from.id;
    const fresh: ReportPage | undefined = to === 'new' ? { id: newId('pg'), name: `Page ${rep.pages.length + 1}`, visuals: [], filters: [] } : undefined;
    const target = fresh ?? rep.pages.find(p => p.id === to);
    if (!target) return undefined;
    const bottom = target.visuals.reduce((m, x) => Math.max(m, x.layout.y + x.layout.h), 0);
    const placed: Visual = { ...v, id: copy ? newId('vz') : v.id, layout: { ...v.layout, x: target.id === from.id ? v.layout.x : Math.min(v.layout.x, 12 - v.layout.w), y: bottom } };
    get().updateReport(rep.id, r => {
      const pages = r.pages.map(p => {
        let vs = p.visuals;
        if (!copy && p.id === from.id) vs = vs.filter(x => x.id !== id);
        if (p.id === target.id) vs = [...vs, placed];
        return vs === p.visuals ? p : { ...p, visuals: vs };
      });
      return { ...r, pages: fresh ? [...pages, { ...fresh, visuals: [placed] }] : pages };
    }, `${copy ? 'Copy' : 'Move'} visual to ${target.name}`);
    if (!copy) set(s => ({ selectedVisualId: s.selectedVisualId === id ? undefined : s.selectedVisualId, crossFilter: s.crossFilter?.visualId === id ? undefined : s.crossFilter }));
    get().toast(`${copy ? 'Copied' : 'Moved'} to ${target.name}.`, 'success');
    return target.id;
  };

  return {
    wb: initial,
    engine,
    model: new Model(initial, engine),
    gen: engine.generation,
    started: false,
    view: 'sheet',
    activeSheetId: shownSheetId(initial),
    selections: {},
    undoStack: [],
    redoStack: [],
    toasts: [],
    clipboard: null,
    editing: false,
    pageHistory: [],
    docRev: 0,
    savedRev: 0,
    saveConflict: false,

    openWorkbook(wb, note) {
      const { engine, model } = get();
      // exactly as read from this device: opening it is not a change, so nothing is saved (a save
      // would publish a new revision and put every other tab with it open into conflict)
      const stored = isStoredCopy(wb);
      const prev = get().wb;
      if (prev.id !== wb.id) saveLeaving(prev);
      else { clearTimeout(saveTimer); clearTimeout(retryTimer); savePending = false; }
      // a fresh read is the newest copy: nothing is stale any more
      if (stored) resolveConflict(wb.id);
      // before anything recalculates: is this workbook's code allowed to run? (security/trust.ts)
      syncTrust(wb);
      resetPivotCache();
      engine.fullRecalc(wb);
      model.setWorkbook(wb);
      // placed PivotTables (an opened .xlsx's among them) are drawn from their source straight away
      if (wb.pivots.some(p => p.place)) {
        const synced = syncPivots(wb, model);
        if (synced.wb !== wb) { wb = synced.wb; engine.update(wb); model.setWorkbook(wb); }
        if (synced.stale.length) setTimeout(() => { void refreshBig(synced.stale); });
      }
      set({
        wb, gen: engine.generation, started: true, view: 'sheet',
        activeSheetId: shownSheetId(wb, lastPlace(wb.id)?.sheetId), selections: {}, undoStack: [], redoStack: [],
        activeReportId: wb.reports[0]?.id, activePageId: wb.reports[0]?.pages[0]?.id, activePivotId: wb.pivots[0]?.id,
        selectedVisualId: undefined, crossFilter: undefined, drill: undefined, clipboard: null, pageHistory: [],
        docRev: get().docRev + 1, savedRev: stored ? get().docRev + 1 : get().savedRev,
        saveConflict: false, saveError: undefined, lastSavedAt: stored ? Date.now() : undefined,
      });
      if (stored) void markOpened(wb.id); else scheduleSave();
      if (note) get().toast(note, 'info');
    },
    applyRemote(next) {
      const cur = get().wb;
      if (next === cur) return;
      next = { ...next, id: cur.id };
      // a sheet that went away elsewhere: show the nearest one that is left
      const active = next.sheets.some(s => s.id === get().activeSheetId) ? get().activeSheetId : shownSheetId(next, undefined);
      const selections = Object.fromEntries(Object.entries(get().selections).filter(([id]) => next.sheets.some(s => s.id === id)));
      apply(next, 'Changes from others', false, undefined, undefined, { activeSheetId: active, selections });
    },
    recalc() {
      const { engine, wb, model } = get();
      resetPivotCache();
      engine.fullRecalc(wb);
      model.setWorkbook(wb);
      set({ gen: engine.generation });
    },
    newWorkbook() { get().openWorkbook(createWorkbook()); },
    prepareStatements() {
      const { wb, engine } = get();
      const res = tidyStatements(wb, engine);
      if (!res.made.length) return 0;
      get().commit('Model data for statements', () => res.wb);
      return res.made.length;
    },
    closeWorkbook() { saveLeaving(get().wb); set({ started: false }); },
    setView(view) {
      // the consolidated report needs something to report on
      if (view === 'consolidated' && !hasReportContent(get().wb)) { get().toast(NO_REPORT_DATA, 'info'); return; }
      set({ view, editing: false });
    },
    toast(msg, kind = 'info', action, durationMs) {
      const id = ++toastId;
      const actions = (Array.isArray(action) ? action : action ? [action] : []).slice(0, 5);
      // the same message twice in a row (two quick clicks) shows once
      const same = get().toasts.find(t => t.msg === msg && t.kind === kind);
      if (same) get().dismissToast(same.id);
      set(s => ({ toasts: [...s.toasts.slice(-2), { id, msg, kind, action: actions[0], actions: actions.length ? actions : undefined }] }));
      const ms = durationMs ?? toastDuration(msg, kind, actions.length);
      toastTimers.set(id, { timer: setTimeout(() => get().dismissToast(id), ms), left: ms, at: Date.now() });
      return id;
    },
    updateToast(id, patch, durationMs) {
      const t = get().toasts.find(x => x.id === id);
      if (!t) return false;
      const actions = (patch.actions ?? t.actions ?? []).slice(0, 5);
      const next: Toast = { ...t, msg: patch.msg ?? t.msg, kind: patch.kind ?? t.kind, action: actions[0], actions: actions.length ? actions : undefined };
      set(s => ({ toasts: s.toasts.map(x => (x.id === id ? next : x)) }));
      // more to read: the clock starts again (unless it is being held)
      const tm = toastTimers.get(id);
      const ms = durationMs ?? toastDuration(next.msg, next.kind, actions.length);
      if (tm?.timer) { clearTimeout(tm.timer); toastTimers.set(id, { timer: setTimeout(() => get().dismissToast(id), ms), left: ms, at: Date.now() }); }
      else if (tm) tm.left = ms;
      return true;
    },
    dismissToast(id) {
      clearTimeout(toastTimers.get(id)?.timer);
      toastTimers.delete(id);
      set(s => ({ toasts: s.toasts.filter(t => t.id !== id) }));
    },
    holdToast(id, held) {
      const tm = toastTimers.get(id);
      if (!tm) return;
      if (held && tm.timer) { clearTimeout(tm.timer); tm.left = Math.max(0, tm.left - (Date.now() - tm.at)); tm.timer = undefined; }
      else if (!held && !tm.timer) { const ms = Math.max(2500, tm.left); tm.at = Date.now(); tm.left = ms; tm.timer = setTimeout(() => get().dismissToast(id), ms); }
    },
    async flushSave(opts = {}) {
      if (saving) await saving.catch(() => undefined);
      if (leaving) await leaving.catch(() => undefined);
      const force = !!opts.overwrite;
      // a save that failed earlier is still owed (savePending stays set): try it again rather than
      // report success. Nothing owed: nothing to write (a stale tab with no edits writes nothing either)
      if (!force && !savePending) return;
      clearTimeout(saveTimer);
      clearTimeout(retryTimer);
      const wb = get().wb, rev = get().docRev;
      if (!force && savedElsewhere(wb.id)) { get().saveConflictFound(wb.id); throw new Error(`${OTHER_TAB}.`); }
      savePending = false;
      flushing = saveLocal(wb, force ? { overwrite: true } : {});
      // a failed save is shown and also passed on, so a caller about to replace the workbook or
      // build a backup stops instead of going ahead without the latest changes
      try {
        await flushing;
        announceSave(wb.id);
        if (get().wb.id === wb.id) set({ lastSavedAt: Date.now(), saveError: undefined, savedRev: rev, saveConflict: savedElsewhere(wb.id) });
      }
      catch (e) {
        if (get().wb.id === wb.id) savePending = true;
        if ((e as Error)?.name === 'WorkbookConflictError') { noteSavedElsewhere(wb.id); get().saveConflictFound(wb.id); throw new Error(`${OTHER_TAB}.`); }
        saveFailed(e); throw new Error(`The latest changes couldn't be saved on this device (${(e as Error)?.message ?? e}).`);
      }
      finally { flushing = null; }
    },
    saveConflictFound(id) {
      if (get().wb.id !== id) return;
      const first = !get().saveConflict;
      set({ saveConflict: true, saveError: OTHER_TAB });
      if (first) get().offerCopyChoice();
    },
    offerCopyChoice() {
      const name = get().wb.name;
      conflictToasts = [
        get().toast(`"${name}" was saved from another tab. This tab has stopped saving it so neither overwrites the other.`, 'error', {
          label: 'Load the newer copy',
          run: () => { void get().loadNewerCopy(); },
        }, 60_000),
        get().toast('Or keep this tab\'s copy: it is saved over the other tab\'s (close the other tab first, or it stops saving too).', 'info', {
          label: 'Keep this tab\'s copy',
          run: () => { void get().keepThisCopy(); },
        }, 60_000),
      ];
    },
    async loadNewerCopy() {
      const id = get().wb.id;
      // this tab's unsaved edits are given up: nothing of them may be written over the newer copy
      const owed = savePending;
      clearTimeout(saveTimer);
      clearTimeout(retryTimer);
      savePending = false;
      if (saving) await saving.catch(() => undefined);
      if (flushing) await flushing.catch(() => undefined);
      let w: Workbook | null;
      try { w = await loadLocal(id); }
      catch (e) { savePending = owed; get().toast((e as Error).message, 'error'); return false; }
      if (!w) { savePending = owed; get().toast('That workbook is no longer stored in this browser.', 'error'); return false; }
      if (get().wb.id !== id) return false;
      get().openWorkbook(w);
      clearConflictToasts();
      return true;
    },
    async keepThisCopy() {
      const id = get().wb.id;
      resolveConflict(id);
      try {
        await get().flushSave({ overwrite: true });
        clearConflictToasts();
        get().toast('Kept this tab\'s copy. Any other tab with this workbook open now stops saving it.', 'success');
        return true;
      } catch (e) {
        get().toast((e as Error).message, 'error');
        return false;
      }
    },
    commit(label, fn) { apply(fn(get().wb), label); },
    undoGroup(label, fn) {
      const before = get().undoStack, top = before[before.length - 1];
      try { fn(); } finally {
        const stack = get().undoStack;
        const at = top ? stack.lastIndexOf(top) + 1 : 0;
        if (stack.length - at > 1) set({ undoStack: [...stack.slice(0, at), { wb: stack[at].wb, label }] });
      }
    },
    commitQuiet(label, fn) { apply(fn(get().wb), label, false); },
    commitSystem(label, fn) { trusted({ cells: true, layout: true, filter: true }, () => apply(fn(get().wb), label, false)); },
    undo() {
      const { undoStack, wb, engine, model } = get();
      const last = undoStack[undoStack.length - 1];
      if (!last) return;
      engine.update(last.wb); model.setWorkbook(last.wb);
      set(s => ({
        wb: last.wb, gen: engine.generation, docRev: s.docRev + 1, undoStack: s.undoStack.slice(0, -1), redoStack: [...s.redoStack, { wb, label: last.label }],
        activeSheetId: shownSheetId(last.wb, s.activeSheetId),
      }));
      scheduleSave();
    },
    redo() {
      const { redoStack, wb, engine, model } = get();
      const next = redoStack[redoStack.length - 1];
      if (!next) return;
      engine.update(next.wb); model.setWorkbook(next.wb);
      set(s => ({
        wb: next.wb, gen: engine.generation, docRev: s.docRev + 1, redoStack: s.redoStack.slice(0, -1), undoStack: [...s.undoStack, { wb, label: next.label }],
        activeSheetId: shownSheetId(next.wb, s.activeSheetId),
      }));
      scheduleSave();
    },
    setWorkbookName(name) { get().commit('Rename workbook', wb => ({ ...wb, name: name.trim() || 'Untitled workbook' })); },
    setCurrency(code) { get().commit('Change currency', wb => swapCurrency(wb, code)); },
    setSettings(p) { get().commit('Change settings', wb => ({ ...wb, settings: { ...wb.settings, ...p } })); },
    setFxRates(fx) { get().commit(fx ? 'Exchange rates' : 'Clear exchange rates', wb => ({ ...wb, fx })); },
    async refreshFxRates(base) {
      const b = (base ?? get().wb.fx?.base ?? 'USD').toUpperCase();
      try {
        const fx = await fetchFxRates(b);
        get().setFxRates(fx);
        get().toast(`Exchange rates updated from ${fx.source} (${Object.keys(fx.rates).length} currencies).`, 'success');
        return true;
      } catch (e) {
        get().toast((e as Error).message, 'error');
        return false;
      }
    },
    setEditing(editing) { set({ editing }); },

    // ── sheets ──
    setActiveSheet(id) {
      const sh = get().wb.sheets.find(x => x.id === id);
      if (sh?.hidden) { get().toast(`"${sh.name}" is hidden. Right-click any sheet tab and choose Unhide to show it.`, 'info'); return; }
      set({ activeSheetId: id, view: 'sheet' });
    },
    addSheet() {
      if (get().wb.protection?.structure) { get().toast(STRUCTURE_MESSAGE, 'error'); return; }
      const r = addSheetOp(get().wb);
      recordAction('addSheet', [r.sheet.name], r.sheet.id);
      apply(r.wb, 'Add sheet');
      set({ activeSheetId: r.sheet.id, view: 'sheet' });
    },
    renameSheet(id, name) { if (get().wb.protection?.structure) { get().toast(STRUCTURE_MESSAGE, 'error'); return; } if (name.trim()) recordAction('rename', [name.trim()], id); if (name.trim()) get().commit('Rename sheet', wb => renameSheetOp(wb, id, name)); },
    deleteSheet(id) {
      const { wb } = get();
      if (wb.protection?.structure) { get().toast(STRUCTURE_MESSAGE, 'error'); return; }
      if (wb.sheets.length <= 1) { get().toast('A workbook needs at least one sheet.', 'error'); return; }
      if (!wb.sheets.find(s => s.id === id)?.hidden && wb.sheets.filter(s => !s.hidden).length <= 1) { get().toast('A workbook must keep at least one visible sheet. Unhide another sheet first.', 'error'); return; }
      const idx = wb.sheets.findIndex(s => s.id === id);
      get().commit('Delete sheet', w => deleteSheetOp(w, id));
      const rest = get().wb.sheets;
      const next = rest.slice(0, Math.max(0, idx)).reverse().find(s => !s.hidden) ?? rest.find(s => !s.hidden) ?? rest[0];
      if (get().activeSheetId === id || !rest.some(s => s.id === get().activeSheetId)) set({ activeSheetId: next.id });
    },
    duplicateSheet(id) {
      if (get().wb.protection?.structure) { get().toast(STRUCTURE_MESSAGE, 'error'); return; }
      if (get().wb.tables.some(t => t.big && t.sheetId === id)) { get().toast('A big table\'s sheet can\'t be copied: its rows live in DuckDB. Download it as CSV or add a formula column instead.', 'info'); return; }
      get().commit('Duplicate sheet', wb => duplicateSheetOp(wb, id)); },
    moveSheet(id, to) { if (get().wb.protection?.structure) { get().toast(STRUCTURE_MESSAGE, 'error'); return; } get().commit('Move sheet', wb => moveSheetOp(wb, id, to)); },
    hideSheet(id, hide) {
      const { wb, activeSheetId } = get();
      const sh = wb.sheets.find(x => x.id === id);
      if (!sh || !!sh.hidden === hide) return;
      if (wb.protection?.structure) { get().toast(STRUCTURE_MESSAGE, 'error'); return; }
      if (hide && wb.sheets.filter(x => !x.hidden).length <= 1) { get().toast('A workbook must keep at least one visible sheet.', 'error'); return; }
      get().commit(hide ? 'Hide sheet' : 'Unhide sheet', w => mapSheet(w, id, x => ({ ...x, hidden: hide || undefined })));
      if (hide && activeSheetId === id) {
        const all = get().wb.sheets, i = all.findIndex(x => x.id === id);
        const next = all.slice(i + 1).find(x => !x.hidden) ?? all.slice(0, i).reverse().find(x => !x.hidden);
        if (next) set({ activeSheetId: next.id });
      }
      if (!hide) set({ activeSheetId: id, view: 'sheet' });
    },
    setTabColor(id, color) { get().updateSheet(id, s => ({ ...s, tabColor: color }), 'Tab colour'); },
    updateSheet(id, fn, label = 'Edit sheet') { get().commit(label, wb => mapSheet(wb, id, fn)); },
    addValidation(sheetId, v) {
      get().commit('Data validation', wb => mapSheet(wb, sheetId, s => ({ ...s, validations: [...(s.validations ?? []).filter(x => !(x.range.r1 >= v.range.r1 && x.range.r2 <= v.range.r2 && x.range.c1 >= v.range.c1 && x.range.c2 <= v.range.c2)), { ...v, id: newId('dv') }] })));
    },
    removeValidations(sheetId, range) {
      get().commit('Clear validation', wb => mapSheet(wb, sheetId, s => ({ ...s, validations: (s.validations ?? []).filter(x => !rangesIntersect(x.range, range)) })));
    },
    setNote(sheetId, r, c, text) {
      get().commit(text ? 'Note' : 'Delete note', wb => mapSheet(wb, sheetId, s => { const notes = { ...(s.notes ?? {}) }; if (text) notes[cellKey(r, c)] = text; else delete notes[cellKey(r, c)]; return { ...s, notes }; }));
    },
    setLink(sheetId, r, c, url, label) {
      const bb = bigBridge(sheetId);
      const big = !!bb;
      if (bb && url && label !== undefined && label.trim()) void bb.setActiveText(label);
      get().commit(url ? 'Hyperlink' : 'Remove link', wb => mapSheet(wb, sheetId, s => {
        const links = { ...(s.links ?? {}) };
        let x = s;
        if (url) {
          links[cellKey(r, c)] = url;
          // a big table's cells are DuckDB's: the text is changed there (below), not in the preview sheet
          if (!big && (label !== undefined || getRaw(s, r, c) === null)) x = setCells(x, [{ r, c, v: label || url }]);
          x = setStyles(x, { r1: r, c1: c, r2: r, c2: c }, patchStyle({ fc: '#1d4ed8', u: true }));
        } else {
          delete links[cellKey(r, c)];
          x = setStyles(x, { r1: r, c1: c, r2: r, c2: c }, patchStyle({ fc: undefined, u: undefined }));
        }
        return { ...x, links };
      }));
    },
    setNames(names, renames = []) {
      // a renamed name is renamed in every formula that uses it, as in Excel's Name Manager
      get().commit('Names', wb => renames.reduce<Workbook>((w, rn) => renameDefinedName(w, rn.from, rn.to), { ...wb, names }));
    },
    protectSheet(sheetId, on, opts) {
      const sh = sheet(sheetId);
      if (!on && sh.protection?.password) { get().toast('This sheet has a password. Use Review > Unprotect Sheet and type it.', 'error'); return; }
      if (on) get().updateSheet(sheetId, s => ({ ...s, protected: true, protection: { password: opts?.password, allow: { ...DEFAULT_PROTECTION_OPTIONS, ...(opts?.allow ?? {}) } } }), 'Protect sheet');
      else get().updateSheet(sheetId, s => ({ ...s, protected: undefined, protection: undefined }), 'Unprotect sheet');
    },
    unprotectSheet(sheetId, password = '') {
      const sh = sheet(sheetId);
      if (!sh.protected) return true;
      if (!checkPassword(password, sh.protection?.password)) { get().toast('The password you supplied is not correct. Check that the CAPS LOCK key is off and be sure to use the correct capitalisation.', 'error'); return false; }
      get().updateSheet(sheetId, s => ({ ...s, protected: undefined, protection: undefined }), 'Unprotect sheet');
      return true;
    },
    setAllowRanges(sheetId, ranges) {
      if (sheet(sheetId).protected) { get().toast('Edit ranges can only be changed while the sheet is unprotected.', 'error'); return; }
      get().updateSheet(sheetId, s => ({ ...s, allowRanges: ranges.length ? ranges : undefined }), 'Allow edit ranges');
    },
    protectWorkbook(on, password = '') {
      const p = get().wb.protection;
      if (on) { get().commit('Protect workbook', wb => ({ ...wb, protection: { structure: true, password: hashPassword(password) } })); return true; }
      if (!p) return true;
      if (!checkPassword(password, p.password)) { get().toast('The password you supplied is not correct.', 'error'); return false; }
      get().commit('Unprotect workbook', wb => ({ ...wb, protection: undefined }));
      return true;
    },
    allowedOn(sheetId, op, range) {
      const sh = sheet(sheetId);
      const why = checkOp(sh, op, range, usedExtent(sh));
      if (why) get().toast(why, 'error');
      return !why;
    },
    createFilterView(name) {
      const sid = get().activeSheetId;
      if (bigBridge(sid)) { get().toast('Filter views work on sheet data. A big table keeps its own filter (Ctrl+Shift+L).', 'info'); return; }
      const s = sheet(sid);
      const sel = get().selectedRange(sid);
      const t = get().wb.tables.find(t => t.sheetId === sid && inRange({ r1: t.headerRow, c1: t.c1, r2: t.endRow, c2: t.c2 }, sel.r1, sel.c1));
      const range: Range = t ? { r1: t.headerRow, c1: t.c1, r2: t.endRow, c2: t.c2 } : sel.r1 === sel.r2 && sel.c1 === sel.c2 ? currentRegion(s, sel.r1, sel.c1) : sel;
      const made = createFilterViewOp(s, range, name);
      if (!made) { get().toast('Select a range with a header row and data, or turn on a filter, to make a filter view.', 'error'); return; }
      trusted({ filter: true }, () => get().updateSheet(sid, () => made.sheet, 'New filter view'));
      if (sheet(sid).activeFilterView === made.view.id) get().toast(`Filter view "${made.view.name}" made from the current filter. Changes to its filters and sort are saved with it.`, 'success');
    },
    showFilterView(id) {
      const sid = get().activeSheetId;
      const { engine } = get();
      const s = sheet(sid);
      if ((s.activeFilterView ?? null) === id) return;
      const name = id ? s.filterViews?.find(v => v.id === id)?.name : undefined;
      trusted({ filter: true }, () => get().updateSheet(sid, x => showFilterViewOp(x, id, (r, c) => engine.getValue(sid, r, c)), name ? `Filter view: ${name}` : 'Close filter view'));
    },
    renameFilterView(id, name) { const sid = get().activeSheetId; trusted({ filter: true }, () => get().updateSheet(sid, s => renameFilterViewOp(s, id, name), 'Rename filter view')); },
    deleteFilterView(id) { const sid = get().activeSheetId; trusted({ filter: true }, () => get().updateSheet(sid, s => deleteFilterViewOp(s, id), 'Delete filter view')); },
    duplicateFilterView(id) { const sid = get().activeSheetId; trusted({ filter: true }, () => get().updateSheet(sid, s => duplicateFilterViewOp(s, id), 'Duplicate filter view')); },
    insertPageBreak() {
      const sid = get().activeSheetId;
      const a = get().selections[sid]?.anchor ?? { r: 0, c: 0 };
      if (a.r === 0 && a.c === 0) { get().toast('Select the cell below and right of where the new page should start (row 1 and column A already start a page).', 'info'); return; }
      get().updateSheet(sid, s => ({ ...s, pageSetup: insertPageBreakOp(s.pageSetup, a) }), 'Insert page break');
    },
    removePageBreak() {
      const sid = get().activeSheetId;
      const a = get().selections[sid]?.anchor ?? { r: 0, c: 0 };
      const ps = sheet(sid).pageSetup;
      if (!ps?.rowBreaks?.includes(a.r) && !ps?.colBreaks?.includes(a.c)) { get().toast('There is no manual page break above or left of the active cell.', 'info'); return; }
      get().updateSheet(sid, s => ({ ...s, pageSetup: removePageBreakOp(s.pageSetup, a) }), 'Remove page break');
    },
    resetPageBreaks() { get().updateSheet(get().activeSheetId, s => ({ ...s, pageSetup: resetPageBreaksOp(s.pageSetup) }), 'Reset all page breaks'); },
    movePageBreak(axis, from, to) {
      if (from === to) return;
      get().updateSheet(get().activeSheetId, s => ({ ...s, pageSetup: moveBreak(s.pageSetup, axis, from, to, printRange(s)) }), 'Move page break');
    },
    setUnlocked(sheetId, range, unlocked) {
      const plan = unlockPlan(range, sheet(sheetId).rows.length);
      if ('error' in plan) { get().toast(plan.error, 'error'); return; }
      const rg = plan.range;
      get().updateSheet(sheetId, s => {
        const u = { ...(s.unlocked ?? {}) };
        for (let r = rg.r1; r <= rg.r2; r++) for (let c = rg.c1; c <= rg.c2; c++) { if (unlocked) u[cellKey(r, c)] = true; else delete u[cellKey(r, c)]; }
        return { ...s, unlocked: u };
      }, unlocked ? 'Unlock cells' : 'Lock cells');
      if (plan.note) get().toast(plan.note, 'info');
    },
    flashFill(sheetId, r, c) {
      // a big table learns from the examples in its active column and fills every row itself (with its own message)
      { const bb = bigBridge(sheetId); if (bb) { if (bb.flashFill) bb.flashFill(); else get().toast('On a big table, add a formula column (such as =LEFT([Name], 3)) to fill a column from the others for every row.', 'info'); return -1; } }
      // examples: filled cells in column c next to a source block on the left/right
      const s = sheet(sheetId);
      const { engine } = get();
      const text = (rr: number, cc: number) => { const v = engine.getValue(sheetId, rr, cc); return v === null ? '' : formatValue(v, getStyle(s, rr, cc)?.nf).text; };
      const region = currentRegion(s, r, c === 0 ? 0 : c - 1);
      const top = Math.min(region.r1, r), bottom = Math.max(region.r2, r);
      const srcCols: number[] = [];
      for (let cc = region.c1; cc <= region.c2; cc++) if (cc !== c) srcCols.push(cc);
      if (!srcCols.length) return 0;
      const examples: { sources: string[]; output: string; row: number }[] = [];
      const blanks: number[] = [];
      for (let rr = top; rr <= bottom; rr++) {
        const out = text(rr, c);
        const sources = srcCols.map(cc => text(rr, cc));
        if (sources.every(x => !x)) continue;
        if (out) examples.push({ sources, output: out, row: rr }); else blanks.push(rr);
      }
      // the top row might be a header ("Full name" | "Last name"): drop it if it doesn't fit the pattern
      let prog = learn(examples.slice(0, 5));
      if (!prog && examples.length > 1 && examples[0].row === top) prog = learn(examples.slice(1, 5));
      if (!prog || !blanks.length) return 0;
      const upd: CellUpdate[] = [];
      for (const rr of blanks) { const out = runProgram(prog, srcCols.map(cc => text(rr, cc))); if (out !== null) upd.push({ r: rr, c, v: out }); }
      if (upd.length) get().commit('Flash fill', wb => mapSheet(wb, sheetId, x => setCells(x, upd)));
      return upd.length;
    },
    fillSelectionWith(text) {
      const sid = get().activeSheetId;
      const rg = get().selectedRange(sid);
      const s = sheet(sid);
      const ext = usedExtent(s);
      const r2 = Math.min(rg.r2, Math.max(rg.r1, ext.rows + 1000));
      const updates: CellUpdate[] = [];
      const first = inputToUpdates(s, rg.r1, rg.c1, text);
      if (isFormula(first.upd.v)) { const e = formulaError(first.upd.v as string); if (e) return e; }
      for (let r = rg.r1; r <= r2; r++) for (let c = rg.c1; c <= rg.c2; c++) {
        if (isLocked(s, r, c)) continue;
        updates.push({ r, c, v: isFormula(first.upd.v) ? shiftFormula(first.upd.v as string, r - rg.r1, c - rg.c1) : first.upd.v });
      }
      get().commit('Fill selection', wb => growTables(mapSheet(wb, sid, x => { let y = setCells(x, updates); if (first.nf) y = setStyles(y, rg, patchStyle({ nf: first.nf })); return y; }), sid));
      return null;
    },
    repeatLast() { get().lastRepeat?.(); },
    saveMacro(m) { get().commit('Save macro', wb => ({ ...wb, macros: [...(wb.macros ?? []).filter(x => x.id !== m.id), m] })); },
    deleteMacro(id) { get().commit('Delete macro', wb => ({ ...wb, macros: (wb.macros ?? []).filter(x => x.id !== id) })); },
    startRecording() {
      const steps: RecordedStep[] = [];
      const startSheet = get().wb.sheets.find(x => x.id === get().activeSheetId)?.name ?? '';
      set({ recording: { steps, sheetId: get().activeSheetId, startSheet } });
      recorder = (fn, args, sid) => {
        const name = get().wb.sheets.find(x => x.id === sid)?.name ?? '';
        steps.push({ sheet: name, fn, args });
        set({ recording: { steps: [...steps], sheetId: sid, startSheet } });
      };
    },
    stopRecording() {
      const rec = get().recording;
      recorder = null;
      set({ recording: undefined });
      return rec ? { steps: rec.steps, startSheet: rec.startSheet } : null;
    },
    growSheet(id, rowCount, colCount) {
      const s = sheet(id);
      rowCount = Math.min(rowCount, Math.max(s.rowCount, SHEET_ROWS));
      colCount = Math.min(colCount, Math.max(s.colCount, SHEET_COLS));
      if (rowCount <= s.rowCount && colCount <= s.colCount) return;
      apply(mapSheet(get().wb, id, x => ({ ...x, rowCount: Math.max(x.rowCount, rowCount), colCount: Math.max(x.colCount, colCount) })), 'Grow', false);
    },

    // ── selection & cells ──
    select(sheetId, anchor, focus, keepExtra) {
      const sh = get().wb.sheets.find(x => x.id === sheetId);
      if (sh?.protected && !canSelectCell(sh, anchor.r, anchor.c)) return;
      set(s => {
        const extra = keepExtra ? s.selections[sheetId]?.extra : undefined;
        return { selections: { ...s.selections, [sheetId]: extra?.length ? { anchor, focus: focus ?? anchor, extra } : { anchor, focus: focus ?? anchor } } };
      });
    },
    addSelection(sheetId, anchor, focus) {
      set(s => {
        const cur = s.selections[sheetId];
        const extra = cur ? [...(cur.extra ?? []), normRange({ r1: cur.anchor.r, c1: cur.anchor.c, r2: cur.focus.r, c2: cur.focus.c })] : [];
        return { selections: { ...s.selections, [sheetId]: { anchor, focus: focus ?? anchor, extra: extra.slice(-200) } } };
      });
    },
    selectedRanges(sheetId) {
      const sid = sheetId ?? get().activeSheetId;
      return [get().selectedRange(sid), ...(get().selections[sid]?.extra ?? [])];
    },
    selectedRange(sheetId) {
      const sid = sheetId ?? get().activeSheetId;
      const sel = get().selections[sid] ?? { anchor: { r: 0, c: 0 }, focus: { r: 0, c: 0 } };
      return normRange({ r1: sel.anchor.r, c1: sel.anchor.c, r2: sel.focus.r, c2: sel.focus.c });
    },
    setCellInput(sheetId, r, c, text) {
      if (text.length > 1 && text[0] === '=') {
        const e = formulaError(normalizeFormula(text));
        if (e) return e;
      }
      const s = sheet(sheetId);
      if (pastSheetEnd(r, c)) return SHEET_LIMIT_MESSAGE;
      if (isLocked(s, r, c)) return PROTECTED_MESSAGE;
      if (pivotAt(get().wb, sheetId, r, c)) return PIVOT_READ_ONLY;
      const { upd, nf } = inputToUpdates(s, r, c, text);
      const dv = validationAt(s, r, c);
      if (dv && !isFormula(upd.v)) {
        const msg = checkValidation(dv, upd.v, get().engine, sheetId, r, c);
        const style = errorStyleOf(dv);
        if (msg && style === 'stop') return msg;
        // Warning and Information keep the entry, then ask (the dialog can take it back with undo)
        if (msg) setTimeout(() => window.dispatchEvent(new CustomEvent('meebi:dv-alert', { detail: { style, title: dv.errorTitle, message: msg, sheetId, r, c, text } })));
      }
      if (get().clipboard) set({ clipboard: null });
      if (/\b(FXCONVERT|FXRATE|EXCHANGERATE|CURRENCYRATE|CONVERTCURRENCY|CURRENCYCONVERT)\(/i.test(text)) {
        const fx = get().wb.fx;
        const isStale = !fx || (Date.now() - Date.parse(fx.at)) > 24 * 3600 * 1000;
        if (isStale) {
          get().toast('Fetching recent live exchange rates...', 'info');
          void get().refreshFxRates();
        }
      }
      recordAction('setValue', [addrToA1(r, c), text], sheetId);
      // typing a new name over a table's heading renames the column everywhere (formulas, pivots, visuals), as in Excel
      const header = tableHeaderAt(get().wb, sheetId, r, c);
      const newHeading = typeof upd.v === 'string' && !isFormula(upd.v) ? upd.v.trim() : typeof upd.v === 'number' ? String(upd.v) : '';
      if (header && newHeading && newHeading !== header.name) {
        const t = header.table;
        const others = get().engine.tableInfo(t)?.headers.filter(h => h.toLowerCase() !== header.name.toLowerCase()) ?? [];
        const name = newHeading.toLowerCase() === header.name.toLowerCase() ? newHeading : uniqueName(newHeading, others);
        get().commit('Rename column', wb => renameColumnEverywhere(wb, t.id, header.name, name));
        return null;
      }
      get().commit('Edit cell', wb => {
        let next = mapSheet(wb, sheetId, sh => {
          let x = setCells(sh, [upd]);
          if (nf) x = setStyles(x, { r1: r, c1: c, r2: r, c2: c }, patchStyle({ nf }));
          return x;
        });
        next = growTables(next, sheetId);
        // a formula in an empty table column fills the column (a calculated column)
        if (isFormula(upd.v)) next = fillCalculatedColumn(next, sheetId, r, c);
        return next;
      });
      return null;
    },
    setRangeRaw(sheetId, r, c, grid, label = 'Paste') {
      const updates: CellUpdate[] = [];
      grid.forEach((row, i) => row.forEach((v, j) => updates.push({ r: r + i, c: c + j, v })));
      const isHeavy = updates.length > 2000;
      if (isHeavy) {
        useUi.getState().setLoading({ title: 'Pasting data...', stage: `Updating ${updates.length.toLocaleString()} cells...`, done: 0.5 });
      }
      try {
        get().commit(label, wb => growTables(mapSheet(wb, sheetId, s => setCells(s, updates)), sheetId));
      } finally {
        // cleared even when the paste fails, so the loading screen never stays stuck
        if (isHeavy) setTimeout(() => useUi.getState().setLoading(null), 100);
      }
    },
    clearRange(sheetId, range, what) {
      const bb = bigBridge(sheetId);
      if (bb && (what === 'all' || what === 'contents')) { bb.clear(); if (what === 'contents') return; }
      recordAction('clear', [rangeToA1(range), what], sheetId);
      if (bb) range = bigWide(sheetId, range);
      get().commit(what === 'formats' ? 'Clear formats' : what === 'notes' ? 'Clear notes and comments' : 'Clear', wb => mapSheet(wb, sheetId, s => {
        let x = s;
        if (what === 'all' || what === 'notes') {
          const drop = <T,>(m: Record<string, T> | undefined) => {
            if (!m) return m;
            const out: Record<string, T> = {};
            for (const [k, v] of Object.entries(m)) { const [r, c] = k.split(':').map(Number); if (!inRange(range, r, c)) out[k] = v; }
            return out;
          };
          x = { ...x, notes: drop(x.notes), comments: drop(x.comments) };
          if (what === 'notes') return x;
        }
        if (what !== 'formats' && !bb) {
          const ext = usedExtent(s);
          const r2 = Math.min(range.r2, ext.rows - 1), c2 = Math.min(range.c2, ext.cols - 1);
          const upd: CellUpdate[] = [];
          for (let r = range.r1; r <= r2; r++) for (let c = range.c1; c <= c2; c++) if (getRaw(s, r, c) !== null) upd.push({ r, c, v: null });
          x = setCells(x, upd);
        }
        if (what !== 'contents') {
          x = setStyles(x, range, () => undefined);
          x = { ...x, condFormats: x.condFormats.filter(cf => !(cf.range.r1 >= range.r1 && cf.range.r2 <= range.r2 && cf.range.c1 >= range.c1 && cf.range.c2 <= range.c2)) };
        }
        return x;
      }));
    },
    insertCheckboxes(sheetId) {
      const sid = sheetId ?? get().activeSheetId;
      { const bb = bigBridge(sid); if (bb) { bb.insertCheckboxes(); return; } }
      const blocks = get().selectedRanges(sid);
      get().commit('Checkbox', wb => mapSheet(wb, sid, s => blocks.reduce((x, rg) => insertCheckboxesOp(x, rg), s)));
    },
    toggleCheckboxes(sheetId, cells) {
      const s = sheet(sheetId);
      const next = toggleCheckboxesOp(s, cells.filter(({ r, c }) => !isLocked(s, r, c)));
      if (!next) return false;
      get().commit('Checkbox', wb => mapSheet(wb, sheetId, () => next));
      return true;
    },
    deleteCheckboxes(sheetId, ranges) {
      const s = sheet(sheetId);
      if (s.protected) return false;
      let x: Sheet | null = null;
      for (const rg of ranges) x = deleteCheckboxesOp(x ?? s, rg) ?? x;
      if (!x) return false;
      const next = x;
      get().commit('Clear', wb => mapSheet(wb, sheetId, () => next));
      return true;
    },
    styleRange(sheetId, range, patch) { const rg = bigWide(sheetId, range); get().commit('Format', wb => mapSheet(wb, sheetId, s => setStyles(s, rg, patchStyle(patch)))); },
    styleSelection(patch) {
      const sid = get().activeSheetId;
      const range = get().selectedRange(sid);
      set({ lastRepeat: () => get().styleSelection(patch) });
      if (typeof patch !== 'function') recordAction('format', [rangeToA1(range), patch], sid);
      const blocks = get().selectedRanges(sid).map(rg => bigWide(sid, rg));
      get().commit('Format', wb => mapSheet(wb, sid, s => blocks.reduce((x, rg) => setStyles(x, rg, prev => ({ ...(prev || {}), ...(typeof patch === 'function' ? patch(prev) : patch) })), s)));
    },
    applyCellStyleBulk(target, allSheets) {
      const sid = get().activeSheetId;
      const sh = sheet(sid);
      const sel = get().selectedRange(sid);
      const style = getStyle(sh, sel.r1, sel.c1);
      if (!style) {
        get().toast('Select a cell with styling first.', 'info');
        return;
      }

      const patch: Partial<CellStyle> = {
        b: style.b,
        i: style.i,
        u: style.u,
        s: style.s,
        fc: style.fc,
        bg: style.bg,
        fs: style.fs,
        ff: style.ff,
        ha: style.ha,
        va: style.va,
        wrap: style.wrap,
        nf: style.nf,
        bd: style.bd,
        bds: style.bds,
      };

      get().commit(
        target === 'headers' ? (allSheets ? 'Apply style to all headers (all sheets)' : 'Apply style to all headers') : (allSheets ? 'Apply style to all data cells (all sheets)' : 'Apply style to all data cells'),
        wb => {
          const sheetsToUpdate = allSheets ? wb.sheets : wb.sheets.filter(s => s.id === sid);
          return {
            ...wb,
            sheets: wb.sheets.map(s => {
              if (!sheetsToUpdate.some(u => u.id === s.id)) return s;
              const ext = usedExtent(s);
              const tbls = wb.tables.filter(t => t.sheetId === s.id);
              let nextSheet = s;

              if (target === 'headers') {
                if (tbls.length > 0) {
                  for (const t of tbls) {
                    nextSheet = setStyles(nextSheet, { r1: t.headerRow, c1: t.c1, r2: t.headerRow, c2: t.c2 }, patchStyle(patch));
                  }
                } else if (ext.rows > 0) {
                  nextSheet = setStyles(nextSheet, { r1: 0, c1: 0, r2: 0, c2: Math.max(0, ext.cols - 1) }, patchStyle(patch));
                }
              } else {
                // Normal data cells
                if (tbls.length > 0) {
                  for (const t of tbls) {
                    if (t.endRow > t.headerRow) {
                      nextSheet = setStyles(nextSheet, { r1: t.headerRow + 1, c1: t.c1, r2: t.endRow, c2: t.c2 }, patchStyle(patch));
                    }
                  }
                } else if (ext.rows > 1) {
                  nextSheet = setStyles(nextSheet, { r1: 1, c1: 0, r2: ext.rows - 1, c2: Math.max(0, ext.cols - 1) }, patchStyle(patch));
                }
              }
              return nextSheet;
            }),
          };
        }
      );

      get().toast(
        target === 'headers'
          ? (allSheets ? 'Style applied to all headers across all sheets!' : 'Style applied to all headers on this sheet!')
          : (allSheets ? 'Style applied to all data cells across all sheets!' : 'Style applied to all data cells on this sheet!'),
        'success'
      );
    },
    copy(cut) {
      const sid = get().activeSheetId;
      const s = sheet(sid);
      const range = get().selectedRange(sid);
      const { engine } = get();
      const rows: Raw[][] = [], values: Raw[][] = [], styles: (CellStyle | undefined)[][] = [];
      const notes: (string | undefined)[][] = [], comments: ClipboardData['comments'] = [];
      const { r2, c2, ok } = copyArea(s, range);
      if (!ok) { get().toast(COPY_TOO_BIG, 'info'); return null; }
      for (let r = range.r1; r <= r2; r++) {
        const row: Raw[] = [], vals: Raw[] = [], st: (CellStyle | undefined)[] = [], nt: (string | undefined)[] = [], cm: ClipboardData['comments'][number] = [];
        for (let c = range.c1; c <= c2; c++) {
          const k = `${r}:${c}`;
          row.push(getRaw(s, r, c));
          const v = engine.getValue(sid, r, c);
          vals.push(v !== null && typeof v === 'object' ? null : v);
          st.push(s.styles[k]); nt.push(s.notes?.[k]); cm.push(s.comments?.[k]);
        }
        rows.push(row); values.push(vals); styles.push(st); notes.push(nt); comments.push(cm);
      }
      const block = { ...range, r2, c2 };
      const colWidths = Array.from({ length: c2 - range.c1 + 1 }, (_, j) => s.colWidths[range.c1 + j]);
      const data: ClipboardData = { sheetId: sid, sheetName: s.name, range: block, cut, rows, values, styles, notes, comments, validations: copiedValidations(s, block), colWidths };
      set({ clipboard: data });
      return data;
    },
    pasteInternal(target, data, mode = 'all') {
      const bb = bigBridge(get().activeSheetId);
      if (bb) { void bb.paste(data.values.map(r => r.map(v => (v === null ? '' : String(v))).join('\t')).join('\n')); return; }
      if (mode !== 'all' || !data.cut) {
        const what = mode === 'transpose' || mode === 'all' ? 'all' : mode;
        get().pasteSpecial(target, data, { what, op: 'none', skipBlanks: false, transpose: mode === 'transpose' });
        return;
      }
      // cut and paste moves the cells, formulas unchanged
      const sid = get().activeSheetId;
      const updates: CellUpdate[] = [];
      data.rows.forEach((row, i) => row.forEach((v, j) => updates.push({ r: target.r + i, c: target.c + j, v })));
      get().commit('Move', wb => {
        const clear: CellUpdate[] = [];
        for (let r = data.range.r1; r <= data.range.r2; r++) for (let c = data.range.c1; c <= data.range.c2; c++) clear.push({ r, c, v: null });
        let next = mapSheet(wb, data.sheetId, s => {
          const st = { ...s.styles };
          const notes = s.notes && { ...s.notes }, comments = s.comments && { ...s.comments };
          for (let r = data.range.r1; r <= data.range.r2; r++) for (let c = data.range.c1; c <= data.range.c2; c++) { const k = `${r}:${c}`; delete st[k]; if (notes) delete notes[k]; if (comments) delete comments[k]; }
          return { ...setCells(s, clear), styles: st, notes, comments };
        });
        next = mapSheet(next, sid, s => {
          const x = setCells(s, updates);
          const st = { ...x.styles };
          const notes = { ...(x.notes ?? {}) }, comments = { ...(x.comments ?? {}) };
          data.styles.forEach((row, i) => row.forEach((v, j) => { const k = `${target.r + i}:${target.c + j}`; if (v) st[k] = v; else delete st[k]; }));
          data.notes.forEach((row, i) => row.forEach((v, j) => { if (v !== undefined) notes[`${target.r + i}:${target.c + j}`] = v; }));
          data.comments.forEach((row, i) => row.forEach((v, j) => { if (v !== undefined) comments[`${target.r + i}:${target.c + j}`] = v; }));
          return { ...x, styles: st, notes, comments };
        });
        return growTables(next, sid);
      });
      set({ clipboard: null });
      const h = data.rows.length, w = data.rows[0]?.length ?? 1;
      get().select(sid, target, { r: target.r + h - 1, c: target.c + w - 1 });
    },
    pasteSpecial(target, data, opts) {
      const sid = get().activeSheetId;
      const bb = bigBridge(sid);
      if (bb) { void bb.pasteSpecial(data.values.map(r => r.map(v => (v === null ? '' : String(v))).join('\t')).join('\n'), opts); return; }
      const label = opts.link ? 'Paste link' : opts.what === 'all' && opts.op === 'none' && !opts.skipBlanks ? (opts.transpose ? 'Paste transposed' : 'Paste') : 'Paste special';
      get().commit(label, wb => growTables(mapSheet(wb, sid, s => pasteSpecialOp(s, target.r, target.c, data, opts)), sid));
      const h = data.rows.length, w = data.rows[0]?.length ?? 1;
      const [hh, ww] = opts.transpose ? [w, h] : [h, w];
      get().select(sid, target, { r: target.r + hh - 1, c: target.c + ww - 1 });
    },
    pasteText(target, text) {
      const sid = get().activeSheetId;
      const bb = bigBridge(sid);
      if (bb) { void bb.paste(text); return; }
      const s = sheet(sid);
      const lines = text.replace(/\r\n/g, '\n').replace(/\n$/, '').split('\n');
      // plain notes with several topics ("Fruits" / "Vegetables:" / "## Team A") go one topic per column;
      // a copy from a spreadsheet (tabs) or a single list pastes line by line as before
      const topics = text.includes('\t') ? null : detectTopicSections(text, { stripEmail: false });
      const rebuilt = topics ? null : repairedPasteGrid(text);
      const grid = topics ? topicGrid(topics) : rebuilt ?? lines.map(l => l.split('\t'));
      if (rebuilt) get().toast(`Rebuilt a table that was copied one cell per line: ${rebuilt.length} rows. Ctrl+Z undoes it.`, 'info');
      const updates: CellUpdate[] = [];
      const fmts: { r: number; c: number; nf: string }[] = [];
      grid.forEach((row, i) => row.forEach((cell, j) => {
        const { upd, nf } = inputToUpdates(s, target.r + i, target.c + j, cell);
        updates.push(upd);
        if (nf) fmts.push({ r: upd.r, c: upd.c, nf });
      }));
      get().commit('Paste', wb => growTables(mapSheet(wb, sid, sh => {
        let x = setCells(sh, updates);
        for (const f of fmts) x = setStyles(x, { r1: f.r, c1: f.c, r2: f.r, c2: f.c }, patchStyle({ nf: f.nf }));
        return x;
      }), sid));
      const w = grid.reduce((m, r) => Math.max(m, r.length), 0);
      get().select(sid, target, { r: target.r + grid.length - 1, c: target.c + w - 1 });
    },
    pasteHtml(target, html) {
      const sid = get().activeSheetId;
      if (bigBridge(sid)) return false;
      const grid = parseClipboardHtml(html);
      if (!grid?.length) return false;
      const s = sheet(sid);
      const updates: CellUpdate[] = [];
      const styled: { r: number; c: number; st: CellStyle }[] = [];
      grid.forEach((row, i) => row.forEach((cell, j) => {
        const r = target.r + i, c = target.c + j;
        let nf: string | undefined;
        if (cell.value !== undefined) updates.push({ r, c, v: cell.value });
        else { const x = inputToUpdates(s, r, c, cell.text); updates.push(x.upd); nf = x.nf; }
        const st: CellStyle = { ...(cell.style ?? {}) };
        // text kept as text (00123) gets the Text format, so editing it keeps the zeros
        if (typeof cell.value === 'string' && /^[+-]?[\d.,\s/:-]+$/.test(cell.value) && !st.nf) st.nf = '@';
        if (!st.nf && nf) st.nf = nf;
        if (Object.keys(st).length) styled.push({ r, c, st });
      }));
      get().commit('Paste', wb => growTables(mapSheet(wb, sid, sh => {
        let x = setCells(sh, updates);
        for (const f of styled) x = setStyles(x, { r1: f.r, c1: f.c, r2: f.r, c2: f.c }, patchStyle(f.st));
        return x;
      }), sid));
      const w = grid.reduce((m, r) => Math.max(m, r.length), 0);
      get().select(sid, target, { r: target.r + grid.length - 1, c: target.c + w - 1 });
      return true;
    },
    fill(dir) {
      const sid = get().activeSheetId;
      const bb = bigBridge(sid);
      if (bb) { bb.fill(dir); return; }
      const range = get().selectedRange(sid);
      if (dir === 'down' && range.r2 > range.r1) get().autoFill(sid, { ...range, r2: range.r1 }, { ...range, r1: range.r1 + 1 }, 'copy');
      if (dir === 'right' && range.c2 > range.c1) get().autoFill(sid, { ...range, c2: range.c1 }, { ...range, c1: range.c1 + 1 }, 'copy');
    },
    autoFill(sheetId, src, dest, mode = 'auto') {
      const bb = bigBridge(sheetId);
      if (bb) { bb.fill(dest.c1 === src.c1 && dest.c2 === src.c2 ? 'down' : 'right'); return; }
      const s = sheet(sheetId);
      const updates: CellUpdate[] = [];
      const st = { ...s.styles };
      const vertical = dest.c1 === src.c1 && dest.c2 === src.c2;
      const forward = vertical ? dest.r1 > src.r2 : dest.c1 > src.c2;
      const lines = vertical ? src.c2 - src.c1 + 1 : src.r2 - src.r1 + 1;
      for (let l = 0; l < lines; l++) {
        const srcVals: { r: number; c: number; v: Raw }[] = [];
        if (vertical) for (let r = src.r1; r <= src.r2; r++) srcVals.push({ r, c: src.c1 + l, v: getRaw(s, r, src.c1 + l) });
        else for (let c = src.c1; c <= src.c2; c++) srcVals.push({ r: src.r1 + l, c, v: getRaw(s, src.r1 + l, c) });
        const ordered = forward ? srcVals : [...srcVals].reverse();
        const isDate = ordered.some(x => isDateFormat(getStyle(s, x.r, x.c)?.nf));
        const series = ordered.some(x => isFormula(x.v)) ? null : seriesFor(ordered.map(x => x.v), mode, isDate, forward ? 1 : -1);
        const count = vertical ? dest.r2 - dest.r1 + 1 : dest.c2 - dest.c1 + 1;
        for (let i = 0; i < count; i++) {
          const tr = vertical ? (forward ? dest.r1 + i : dest.r2 - i) : src.r1 + l;
          const tc = vertical ? src.c1 + l : forward ? dest.c1 + i : dest.c2 - i;
          const from = ordered[i % ordered.length];
          if (mode !== 'formats') {
            let v: Raw;
            if (series) v = series(i);
            else if (isFormula(from.v)) v = shiftFormula(from.v as string, tr - from.r, tc - from.c);
            else v = from.v;
            updates.push({ r: tr, c: tc, v });
          }
          if (mode === 'values') continue;
          const fs = s.styles[`${from.r}:${from.c}`];
          if (fs) st[`${tr}:${tc}`] = fs; else delete st[`${tr}:${tc}`];
        }
      }
      const isHeavy = updates.length > 2000;
      if (isHeavy) {
        useUi.getState().setLoading({ title: 'Filling cells...', stage: `Updating ${updates.length.toLocaleString()} cells...`, done: 0.5 });
      }
      get().commit(FILL_MODE_LABELS[mode] === 'Auto Fill' ? 'Fill' : FILL_MODE_LABELS[mode], wb => growTables(mapSheet(wb, sheetId, sh => ({ ...setCells(sh, updates), styles: st })), sheetId));
      if (isHeavy) {
        setTimeout(() => useUi.getState().setLoading(null), 100);
      }
    },
    insertRows(at, n) { const bb = bigBridge(get().activeSheetId); if (bb) { bb.insertRows(); return; } if (!get().allowedOn(get().activeSheetId, 'insertRows')) return; recordAction('insertRows', [at + 1, n], get().activeSheetId); set({ lastRepeat: () => { const r = get().selectedRange(); get().insertRows(r.r1, n); } }); trusted({ cells: true, layout: true }, () => get().commit('Insert rows', wb => insertOrDelete(wb, get().activeSheetId, 'row', at, n))); },
    deleteRows(at, n) { const bb = bigBridge(get().activeSheetId); if (bb) { bb.deleteRows(); return; } if (!get().allowedOn(get().activeSheetId, 'deleteRows', { r1: at, r2: at + n - 1, c1: 0, c2: 0 })) return; recordAction('deleteRows', [at + 1, n], get().activeSheetId); set({ lastRepeat: () => { const r = get().selectedRange(); get().deleteRows(r.r1, n); } }); trusted({ cells: true, layout: true }, () => get().commit('Delete rows', wb => insertOrDelete(wb, get().activeSheetId, 'row', at, -n))); },
    insertCols(at, n) { const bb = bigBridge(get().activeSheetId); if (bb) { bb.insertCols(); return; } if (!get().allowedOn(get().activeSheetId, 'insertColumns')) return; recordAction('insertColumns', [colToLetters(at), n], get().activeSheetId); set({ lastRepeat: () => { const r = get().selectedRange(); get().insertCols(r.c1, n); } }); trusted({ cells: true, layout: true }, () => get().commit('Insert columns', wb => insertOrDelete(wb, get().activeSheetId, 'col', at, n))); },
    deleteCols(at, n) { const bb = bigBridge(get().activeSheetId); if (bb) { bb.deleteCols(Array.from({ length: n }, (_, i) => at + i)); return; } if (!get().allowedOn(get().activeSheetId, 'deleteColumns', { r1: 0, r2: 0, c1: at, c2: at + n - 1 })) return; recordAction('deleteColumns', [colToLetters(at), n], get().activeSheetId); set({ lastRepeat: () => { const r = get().selectedRange(); get().deleteCols(r.c1, n); } }); trusted({ cells: true, layout: true }, () => get().commit('Delete columns', wb => insertOrDelete(wb, get().activeSheetId, 'col', at, -n))); },
    shiftCells(range, dir, insert) {
      const sid = get().activeSheetId;
      if (bigBridge(sid)) { if (insert) get().insertRows(range.r1, range.r2 - range.r1 + 1); else get().deleteRows(range.r1, range.r2 - range.r1 + 1); return; }
      const down = dir === 'down';
      const n = down ? range.r2 - range.r1 + 1 : range.c2 - range.c1 + 1;
      get().commit(`${insert ? 'Insert' : 'Delete'} cells`, wb => mapSheet(wb, sid, s => {
        const ext = usedExtent(s);
        const end = (down ? Math.max(ext.rows, range.r2 + 1) : Math.max(ext.cols, range.c2 + 1)) + n;
        const from = down ? range.r1 : range.c1;
        const updates: CellUpdate[] = [];
        const st = { ...s.styles };
        for (let a = from; a < end; a++) {
          const src = insert ? a - n : a + n;
          for (let b = down ? range.c1 : range.r1; b <= (down ? range.c2 : range.r2); b++) {
            const [r, c] = down ? [a, b] : [b, a];
            const [sr, sc] = down ? [src, b] : [b, src];
            const ok = src >= from;
            updates.push({ r, c, v: ok ? getRaw(s, sr, sc) : null });
            const sk = `${sr}:${sc}`, k = `${r}:${c}`;
            if (ok && s.styles[sk]) st[k] = s.styles[sk]; else delete st[k];
          }
        }
        return { ...setCells(s, updates), styles: st };
      }));
    },
    sort(range, keys, hasHeader) {
      const bb = bigBridge(get().activeSheetId);
      if (bb) { bb.sort(keys); return; }
      recordAction('sort', [rangeToA1(range), keys.map(k => ({ column: colToLetters(k.col), ascending: k.asc })), hasHeader], get().activeSheetId);
      const sid = get().activeSheetId;
      const { engine } = get();
      if (!get().allowedOn(sid, 'sort', range)) return;
      const rowCount = range.r2 - range.r1 + 1;
      const isHeavy = rowCount > 2000;
      if (isHeavy) {
        useUi.getState().setLoading({ title: 'Sorting rows...', stage: `Sorting ${rowCount.toLocaleString()} rows...`, done: 0.5 });
      }
      // a sort of a shown filter view's rows is saved with the view
      trusted({ cells: true, filter: true }, () => get().commit('Sort', wb => mapSheet(wb, sid, s => rememberViewSort(sortRangeOp(s, range, keys, hasHeader, (r, c) => engine.getValue(sid, r, c)), range, keys))));
      if (isHeavy) {
        setTimeout(() => useUi.getState().setLoading(null), 100);
      }
    },
    merge(range, mode) {
      if (range.r1 === range.r2 && range.c1 === range.c2) return;
      if (bigBridge(get().activeSheetId)) { get().toast('Cells in a big table can\'t be merged: each row stays a row of the data.', 'info'); return; }
      const sid = get().activeSheetId;
      get().updateSheet(sid, s => {
        const others = s.merges.filter(m => !rangesIntersect(m, range));
        const add: Range[] = mode === 'across' ? Array.from({ length: range.r2 - range.r1 + 1 }, (_, i) => ({ r1: range.r1 + i, r2: range.r1 + i, c1: range.c1, c2: range.c2 })) : [range];
        let x: Sheet = { ...s, merges: [...others, ...add.filter(m => m.c2 > m.c1 || m.r2 > m.r1)] };
        if (mode === 'center') x = setStyles(x, { r1: range.r1, c1: range.c1, r2: range.r1, c2: range.c1 }, patchStyle({ ha: 'center', va: 'middle' }));
        return x;
      }, 'Merge cells');
    },
    unmerge(range) { get().updateSheet(get().activeSheetId, s => ({ ...s, merges: s.merges.filter(m => !rangesIntersect(m, range)) }), 'Unmerge'); },
    setFreeze(rows, cols) { recordAction('freeze', [rows, cols], get().activeSheetId); get().updateSheet(get().activeSheetId, s => ({ ...s, freeze: { rows, cols } }), 'Freeze panes'); },
    setColWidth(sheetId, cols, w) {
      get().updateSheet(sheetId, s => { const cw = { ...s.colWidths }; cols.forEach(c => (cw[c] = Math.max(8, Math.round(w)))); return { ...s, colWidths: cw }; }, 'Column width');
    },
    setRowHeight(sheetId, rows, h) {
      if (rows.length > MAX_ROWS_PER_STEP && bigBridge(sheetId)) { get().toast(`Set the height of up to ${MAX_ROWS_PER_STEP.toLocaleString()} rows of a big table at a time.`, 'info'); return; }
      get().updateSheet(sheetId, s => { const rh = { ...s.rowHeights }; rows.forEach(r => (rh[r] = Math.max(8, Math.round(h)))); return { ...s, rowHeights: rh }; }, 'Row height');
    },
    hideCols(cols, hide) { get().updateSheet(get().activeSheetId, s => { const h = { ...s.hiddenCols }; cols.forEach(c => (hide ? (h[c] = true) : delete h[c])); return { ...s, hiddenCols: h }; }, hide ? 'Hide columns' : 'Unhide columns'); },
    hideRows(rows, hide) { if (bigBridge(get().activeSheetId) && rows.length > MAX_ROWS_PER_STEP) { get().toast(`Hide up to ${MAX_ROWS_PER_STEP.toLocaleString()} rows of a big table at a time. To take out more, filter them out (Ctrl+Shift+L).`, 'info'); return; } get().updateSheet(get().activeSheetId, s => { const h = { ...s.hiddenRows }; rows.forEach(r => (hide ? (h[r] = true) : delete h[r])); return { ...s, hiddenRows: h }; }, hide ? 'Hide rows' : 'Unhide rows'); },
    autoFormat(sheetId) {
      const sid = sheetId ?? get().activeSheetId;
      const { engine, wb } = get();
      const res = autoFormatSheet(wb, sid, (s, r, c) => engine.getValue(s, r, c), wb.settings.currency);
      if (res.changes.length) get().commit('Auto-format sheet', () => res.wb);
      return res.changes;
    },
    toggleFilter() {
      const sid = get().activeSheetId;
      const bb = bigBridge(sid);
      if (bb) { bb.toggleFilter(); return; }
      const s = sheet(sid);
      if (s.protected) { get().toast(PROTECTED_MESSAGE, 'error'); return; }
      recordAction('autoFilter', [], sid);
      if (s.filter) { get().updateSheet(sid, x => ({ ...x, filter: undefined }), 'Remove filter'); return; }
      const sel = get().selectedRange(sid);
      const t = get().wb.tables.find(t => t.sheetId === sid && inRange({ r1: t.headerRow, c1: t.c1, r2: t.endRow, c2: t.c2 }, sel.r1, sel.c1));
      let range: Range = t ? { r1: t.headerRow, c1: t.c1, r2: t.endRow, c2: t.c2 } : sel.r1 === sel.r2 && sel.c1 === sel.c2 ? currentRegion(s, sel.r1, sel.c1) : sel;
      if (range.r2 <= range.r1) { get().toast('Select a range with a header row and data to filter.', 'error'); return; }
      range = { ...range, r2: Math.max(range.r2, usedExtent(s).rows - 1) };
      get().updateSheet(sid, x => ({ ...x, filter: { range, criteria: {} } }), 'Filter');
    },
    setFilterCriterion(col, crit) {
      get().updateSheet(get().activeSheetId, s => {
        if (!s.filter) return s;
        const criteria = { ...s.filter.criteria };
        if (crit) criteria[col] = crit; else delete criteria[col];
        return { ...s, filter: { ...s.filter, criteria } };
      }, 'Filter');
    },
    addCondFormat(cf) { get().updateSheet(get().activeSheetId, s => ({ ...s, condFormats: [...s.condFormats, { ...cf, id: newId('cf') } as CondFormat] }), 'Conditional format'); },
    removeCondFormats(range) {
      get().updateSheet(get().activeSheetId, s => ({ ...s, condFormats: range ? s.condFormats.filter(cf => !rangesIntersect(cf.range, range)) : [] }), 'Clear rules');
    },
    findReplace(find, replace, opts) {
      if (!find) return 0;
      const { wb, activeSheetId } = get();
      const bb = bigBridge(opts.sheetId ?? activeSheetId);
      if (bb) { void bb.replace(find, replace, { matchCase: opts.matchCase, whole: opts.whole, regex: !!opts.regex }); return -1; }
      const res = replaceAll(wb, find, replace, {
        matchCase: opts.matchCase, whole: opts.whole, regex: !!opts.regex,
        scope: opts.scope ?? (opts.allSheets ? 'workbook' : 'sheet'), lookIn: opts.lookIn ?? 'formulas',
        sheetId: opts.sheetId ?? activeSheetId, selection: opts.selection ?? get().selectedRange(activeSheetId),
      });
      if (res.count) apply(res.wb, 'Replace');
      return res.count;
    },
    addComment(sheetId, r, c, text, opts) {
      const t = text.trim();
      if (!t) return;
      get().commit('New comment', wb => mapSheet(wb, sheetId, s => {
        const mentions = findMentions(t, commentPeople(wb, opts?.assign ? [opts.assign] : []));
        const th: CommentThread = { id: newId('cm'), replies: [{ id: newId('re'), author: commentAuthor(), text: t, at: Date.now(), ...(mentions.length ? { mentions } : {}) }], ...(opts?.assign?.trim() ? { assignee: opts.assign.trim() } : {}) };
        return { ...s, comments: { ...(s.comments ?? {}), [cellKey(r, c)]: th } };
      }));
    },
    replyComment(sheetId, r, c, text, opts) {
      const t = text.trim();
      if (!t) return;
      get().commit('Reply', wb => mapSheet(wb, sheetId, s => {
        const k = cellKey(r, c), th = s.comments?.[k];
        if (!th) return s;
        const mentions = findMentions(t, commentPeople(wb, opts?.assign ? [opts.assign] : []));
        const reply = { id: newId('re'), author: commentAuthor(), text: t, at: Date.now(), ...(mentions.length ? { mentions } : {}) };
        return { ...s, comments: { ...s.comments, [k]: { ...th, resolved: false, replies: [...th.replies, reply], ...(opts?.assign?.trim() ? { assignee: opts.assign.trim() } : {}) } } };
      }));
    },
    assignComment(sheetId, r, c, person) {
      const who = person?.trim() || undefined;
      get().commit(who ? `Assign comment to ${who}` : 'Unassign comment', wb => mapSheet(wb, sheetId, s => {
        const k = cellKey(r, c), th = s.comments?.[k];
        if (!th || th.assignee === who) return s;
        const next: CommentThread = { ...th, assignee: who };
        if (!who) delete next.assignee;
        return { ...s, comments: { ...s.comments, [k]: next } };
      }));
    },
    editComment(sheetId, r, c, replyId, text) {
      get().commit('Edit comment', wb => mapSheet(wb, sheetId, s => {
        const k = cellKey(r, c), th = s.comments?.[k];
        if (!th) return s;
        const people = commentPeople(wb);
        return { ...s, comments: { ...s.comments, [k]: { ...th, replies: th.replies.map(x => {
          if (x.id !== replyId) return x;
          const t = text.trim() || x.text;
          const mentions = findMentions(t, people);
          const { mentions: _old, ...rest } = x;
          void _old;
          return { ...rest, text: t, ...(mentions.length ? { mentions } : {}) };
        }) } } };
      }));
    },
    deleteCommentReply(sheetId, r, c, replyId) {
      get().commit('Delete reply', wb => mapSheet(wb, sheetId, s => {
        const k = cellKey(r, c), th = s.comments?.[k];
        if (!th) return s;
        const replies = th.replies.filter(x => x.id !== replyId);
        const comments = { ...s.comments };
        if (replies.length && th.replies[0].id !== replyId) comments[k] = { ...th, replies }; else delete comments[k];
        return { ...s, comments };
      }));
    },
    resolveComment(sheetId, r, c, resolved) {
      get().commit(resolved ? 'Resolve comment' : 'Reopen comment', wb => mapSheet(wb, sheetId, s => {
        const k = cellKey(r, c), th = s.comments?.[k];
        return th ? { ...s, comments: { ...s.comments, [k]: { ...th, resolved } } } : s;
      }));
    },
    deleteComment(sheetId, r, c) {
      get().commit('Delete comment', wb => mapSheet(wb, sheetId, s => { const comments = { ...(s.comments ?? {}) }; delete comments[cellKey(r, c)]; return { ...s, comments }; }));
    },
    removeDuplicates(range, cols, hasHeader) {
      const sid = get().activeSheetId;
      const bb = bigBridge(sid);
      if (bb) { void bb.removeDuplicates(cols); return -1; }
      const s = sheet(sid);
      const { engine } = get();
      const start = range.r1 + (hasHeader ? 1 : 0);
      const seen = new Set<string>();
      const keep: Raw[][] = [];
      let removed = 0;
      for (let r = start; r <= range.r2; r++) {
        const key = cols.map(c => { const v = engine.getValue(sid, r, c); return typeof v === 'string' ? v.toLowerCase() : String(v); }).join('\u0001');
        if (seen.has(key)) { removed++; continue; }
        seen.add(key);
        const row: Raw[] = [];
        for (let c = range.c1; c <= range.c2; c++) row.push(getRaw(s, r, c));
        keep.push(row);
      }
      if (!removed) return 0;
      const upd: CellUpdate[] = [];
      for (let i = 0; start + i <= range.r2; i++) for (let c = range.c1; c <= range.c2; c++) upd.push({ r: start + i, c, v: i < keep.length ? keep[i][c - range.c1] : null });
      get().commit('Remove duplicates', wb => mapSheet(wb, sid, x => setCells(x, upd)));
      return removed;
    },
    textToColumns(range, delimiter) {
      const sid = get().activeSheetId;
      const bb = bigBridge(sid);
      if (bb) { void bb.textToColumns(range.c1, delimiter); return; }
      const s = sheet(sid);
      const upd: CellUpdate[] = [];
      for (let r = range.r1; r <= range.r2; r++) {
        const v = getRaw(s, r, range.c1);
        if (v === null || isFormula(v)) continue;
        String(v).split(delimiter).forEach((part, i) => {
          const p = parseInput(part, get().wb.settings.dateOrder);
          upd.push({ r, c: range.c1 + i, v: p.value });
        });
      }
      get().commit('Text to columns', wb => mapSheet(wb, sid, x => setCells(x, upd)));
    },

    // ── data model ──
    createTable(sheetId, range, name, hasHeaders = true) {
      let { wb } = get();
      let targetRange = range;
      if (!hasHeaders) {
        const sheet = wb.sheets.find(s => s.id === sheetId);
        if (sheet) {
          let canUseRowAbove = range.r1 > 0;
          if (canUseRowAbove) {
            for (let c = range.c1; c <= range.c2; c++) {
              const v = sheet.rows[range.r1 - 1]?.[c];
              if (v !== null && v !== undefined && v !== '') { canUseRowAbove = false; break; }
            }
          }
          if (canUseRowAbove) {
            const updates: CellUpdate[] = [];
            for (let c = range.c1; c <= range.c2; c++) {
              updates.push({ r: range.r1 - 1, c, v: `Column${c - range.c1 + 1}` });
            }
            const s2 = setCells(sheet, updates);
            wb = { ...wb, sheets: wb.sheets.map(s => (s.id === sheetId ? s2 : s)) };
            targetRange = { r1: range.r1 - 1, c1: range.c1, r2: range.r2, c2: range.c2 };
          } else {
            const moved: CellUpdate[] = [];
            for (let r = range.r2; r >= range.r1; r--) {
              for (let c = range.c1; c <= range.c2; c++) {
                moved.push({ r: r + 1, c, v: sheet.rows[r]?.[c] ?? null });
              }
            }
            const updates: CellUpdate[] = [];
            for (let c = range.c1; c <= range.c2; c++) {
              updates.push({ r: range.r1, c, v: `Column${c - range.c1 + 1}` });
            }
            const s2 = setCells(sheet, [...moved, ...updates]);
            wb = { ...wb, sheets: wb.sheets.map(s => (s.id === sheetId ? s2 : s)) };
            targetRange = { r1: range.r1, c1: range.c1, r2: range.r2 + 1, c2: range.c2 };
          }
        }
      }
      const clash = wb.tables.find(t => t.sheetId === sheetId && rangesIntersect({ r1: t.headerRow, c1: t.c1, r2: t.endRow, c2: t.c2 }, targetRange));
      if (clash) { get().toast(`That range overlaps table ${clash.name}.`, 'error'); return null; }
      if (targetRange.r2 <= targetRange.r1) { get().toast('A table needs a header row and at least one data row.', 'error'); return null; }
      const r = createTableOp(wb, sheetId, targetRange, name);
      apply(r.wb, 'Create table');
      return r.table;
    },
    deleteTable(id) {
      get().commit('Remove table', wb => ({
        ...wb,
        tables: wb.tables.filter(t => t.id !== id),
        relationships: wb.relationships.filter(r => r.fromTable !== id && r.toTable !== id),
        pivots: wb.pivots.filter(p => p.tableId !== id),
      }));
    },
    renameTable(id, name) {
      if (!name.trim()) return;
      get().commit('Rename table', wb => {
        const before = wb.tables.find(t => t.id === id);
        const next = renameTableOp(wb, id, name);
        const after = next.tables.find(t => t.id === id);
        if (!before || !after || before.name === after.name) return next;
        // measures and calculated tables name tables in their DAX: they follow the new name, and the old one is kept as an alias
        const fix = (f: string) => renameTableInDax(f, before.name, after.name);
        return {
          ...next,
          tables: next.tables.map(t => (t.id === id ? { ...t, formerNames: [...new Set([...(t.formerNames ?? []), before.name])].filter(n => n.toLowerCase() !== after.name.toLowerCase()) } : t.calcTable ? { ...t, calcTable: fix(t.calcTable) } : t)),
          // read as DAX from the formulas as they were (the sheet-formula rename does not know DAX quoting: 'Sheet1'[MRR])
          measures: wb.measures.map(m => { const f = fix(m.formula); return f === m.formula ? m : { ...m, formula: f }; }),
        };
      });
    },
    renameTableColumn(tableId, oldName, newName) {
      if (!newName.trim() || oldName === newName) return;
      get().commit('Rename column', wb => renameColumnEverywhere(wb, tableId, oldName, newName.trim()));
    },
    setColumnFormat(tableId, column, nf) {
      const { wb, engine } = get();
      const t = wb.tables.find(x => x.id === tableId);
      if (!t) return;
      const info = engine.tableInfo(t);
      const i = info?.headers.findIndex(h => h.toLowerCase() === column.toLowerCase()) ?? -1;
      if (i < 0) return;
      const c = t.c1 + i;
      get().commit('Column format', w => mapSheet(w, t.sheetId, s => setStyles(s, { r1: t.headerRow + 1, c1: c, r2: Math.max(t.endRow, t.headerRow + 1), c2: c }, patchStyle({ nf }))));
    },
    setColumnCurrency(tableId, column, code, fmt) {
      const { wb, engine } = get();
      const t = wb.tables.find(x => x.id === tableId);
      if (!t) return;
      const info = engine.tableInfo(t);
      const i = info?.headers.findIndex(h => h.toLowerCase() === column.toLowerCase()) ?? -1;
      if (i < 0) return;
      const c = t.c1 + i;
      const symbol = currencyByCode(code)?.symbol ?? `${code.toUpperCase()} `;
      const nf = fmt && formatCurrencyCode(fmt) ? swapFormatCurrency(fmt, symbol) : currencyFormat({ code });
      get().commit('Column currency', w => {
        const next = mapSheet(w, t.sheetId, s => setStyles(s, { r1: t.headerRow + 1, c1: c, r2: Math.max(t.endRow, t.headerRow + 1), c2: c }, patchStyle({ nf })));
        // a measure that only adds up this column shows its currency too (a % stays a %)
        const quoted = `"${symbol.replace(/"/g, '')}"`;
        const measures = next.measures.map(m => (!measureOfColumn(m.formula, t.name, column) || /%/.test(m.format ?? '') ? m
          : { ...m, format: m.format && formatCurrencyCode(m.format) ? swapFormatCurrency(m.format, symbol) : `${quoted}${m.format && /[#0]/.test(m.format) ? m.format : '#,##0'}` }));
        return { ...next, measures };
      });
    },
    transformColumn(tableId, column, op, arg) {
      const { wb, engine } = get();
      const t = wb.tables.find(x => x.id === tableId);
      if (!t) return 0;
      const info = engine.tableInfo(t);
      const i = info?.headers.findIndex(h => h.toLowerCase() === column.toLowerCase()) ?? -1;
      if (i < 0) return 0;
      const c = t.c1 + i;
      const sheet = wb.sheets.find(x => x.id === t.sheetId)!;
      const order = wb.settings.dateOrder;
      const upd: CellUpdate[] = [];
      let last: Raw = null;
      let dateFmt = false;
      for (let r = t.headerRow + 1; r <= t.endRow; r++) {
        const v = getRaw(sheet, r, c);
        if (isFormula(v)) continue;
        let nv: Raw = v;
        const str = v === null ? '' : String(v);
        switch (op) {
          case 'trim': if (typeof v === 'string') nv = v.replace(/\s+/g, ' ').trim(); break;
          case 'clean': if (typeof v === 'string') nv = v.replace(/[\x00-\x1f\u00a0]/g, ' ').replace(/\s+/g, ' ').trim(); break;
          case 'upper': if (typeof v === 'string') nv = v.toUpperCase(); break;
          case 'lower': if (typeof v === 'string') nv = v.toLowerCase(); break;
          case 'proper': if (typeof v === 'string') nv = v.toLowerCase().replace(/(^|[^a-z])([a-z])/g, (_m, p1, p2) => p1 + p2.toUpperCase()); break;
          case 'toNumber': if (typeof v === 'string') { const n = Number(str.replace(/[,\s₹$€£]/g, '').replace(/^\((.*)\)$/, '-$1')); if (str.trim() !== '' && !isNaN(n)) nv = /%$/.test(str.trim()) ? Number(str.replace(/[%,\s]/g, '')) / 100 : n; } break;
          case 'toDate': if (typeof v === 'string') { const p = parseInput(str, order); if (typeof p.value === 'number') { nv = p.value; dateFmt = true; } } break;
          case 'toText': if (v !== null && typeof v !== 'string') nv = String(v); break;
          case 'fillDown': if (v === null || v === '') nv = last; else last = v; break;
          case 'replace': if (v !== null && arg?.find !== undefined && str.includes(arg.find)) { const rep = str.split(arg.find).join(arg.replace ?? ''); const p = parseInput(rep, order); nv = typeof v === 'string' ? rep : p.value; } break;
        }
        if (nv !== v) upd.push({ r, c, v: nv });
      }
      if (!upd.length && !dateFmt) return 0;
      get().commit('Transform column', w => withRecipe(mapSheet(w, t.sheetId, sh => {
        let x = setCells(sh, upd);
        if (dateFmt) x = setStyles(x, { r1: t.headerRow + 1, c1: c, r2: t.endRow, c2: c }, patchStyle({ nf: 'dd-mm-yyyy' }));
        if (op === 'toText') x = setStyles(x, { r1: t.headerRow + 1, c1: c, r2: t.endRow, c2: c }, patchStyle({ nf: '@' }));
        return x;
      }), tableId, { kind: 'transform', column, op, arg }));
      return upd.length;
    },
    addCalculatedColumn(tableId, name, formula) {
      const { wb } = get();
      const t = wb.tables.find(x => x.id === tableId);
      if (!t) return 'Table not found';
      const f = normalizeFormula(formula.startsWith('=') ? formula : '=' + formula);
      const e = formulaError(f);
      if (e) return e;
      const c = t.c2 + 1;
      const sheet = wb.sheets.find(x => x.id === t.sheetId)!;
      for (let r = t.headerRow; r <= t.endRow; r++) if (getRaw(sheet, r, c) !== null) return `Column ${colToLetters(c)} next to the table isn't empty. Insert a column first.`;
      const upd: CellUpdate[] = [{ r: t.headerRow, c, v: name.trim() || 'Column' }];
      for (let r = t.headerRow + 1; r <= t.endRow; r++) upd.push({ r, c, v: f });
      get().commit('Add calculated column', w => withRecipe({
        ...mapSheet(w, t.sheetId, sh => setCells(sh, upd)),
        tables: w.tables.map(x => (x.id === tableId ? { ...x, c2: c } : x)),
      }, tableId, { kind: 'calc', name: name.trim() || 'Column', formula: f }));
      return null;
    },
    addCalculatedColumns(tableId, cols) {
      const { wb } = get();
      const t = wb.tables.find(x => x.id === tableId);
      if (!t) return 'Table not found';
      if (!cols.length) return null;
      const fs = cols.map(c => normalizeFormula(c.formula.startsWith('=') ? c.formula : '=' + c.formula));
      for (let k = 0; k < fs.length; k++) { const e = formulaError(fs[k]); if (e) return `${cols[k].name}: ${e}`; }
      const sheet = wb.sheets.find(x => x.id === t.sheetId)!;
      const c0 = t.c2 + 1;
      for (let k = 0; k < cols.length; k++) for (let r = t.headerRow; r <= t.endRow; r++) if (getRaw(sheet, r, c0 + k) !== null) return `Column ${colToLetters(c0 + k)} next to the table isn't empty. Insert a column first.`;
      const upd: CellUpdate[] = [];
      cols.forEach((col, k) => {
        upd.push({ r: t.headerRow, c: c0 + k, v: col.name.trim() || 'Column' });
        for (let r = t.headerRow + 1; r <= t.endRow; r++) upd.push({ r, c: c0 + k, v: fs[k] });
      });
      get().commit(cols.length === 1 ? 'Add calculated column' : 'Add calculated columns', w => {
        let next: Workbook = { ...mapSheet(w, t.sheetId, sh => setCells(sh, upd)), tables: w.tables.map(x => (x.id === tableId ? { ...x, c2: c0 + cols.length - 1 } : x)) };
        cols.forEach((col, k) => { next = withRecipe(next, tableId, { kind: 'calc', name: col.name.trim() || 'Column', formula: fs[k] }); });
        return next;
      });
      return null;
    },
    applyStep(tableId, step, record = true) {
      const was = replaying;
      replaying = !record || was;
      try {
        switch (step.kind) {
          case 'transform': return get().transformColumn(tableId, step.column, step.op, step.arg);
          case 'unify': return get().unifyValues(tableId, step.column, step.map, step.auto);
          case 'dedupe': return get().cleanTableRows(tableId, 'dedupe');
          case 'dropBlankRows': return get().cleanTableRows(tableId, 'blank');
          case 'calc': {
            const t = get().wb.tables.find(x => x.id === tableId);
            const info = t && get().engine.tableInfo(t);
            if (info?.headers.some(h => h.toLowerCase() === step.name.toLowerCase())) return 0;   // already there
            return get().addCalculatedColumn(tableId, step.name, step.formula) ? 0 : 1;
          }
        }
      } finally { replaying = was; }
      return 0;
    },
    unifyValues(tableId, column, map, auto) {
      const { wb, engine } = get();
      const t = wb.tables.find(x => x.id === tableId);
      const info = t && engine.tableInfo(t);
      const i = info?.headers.findIndex(h => h.toLowerCase() === column.toLowerCase()) ?? -1;
      if (!t || i < 0) return 0;
      const c = t.c1 + i, sheet = wb.sheets.find(x => x.id === t.sheetId)!;
      let target = map;
      if (auto) {
        // recompute on the current data: spellings chosen before win, otherwise the most common one
        const norm = (v: string) => v.replace(/\s+/g, ' ').trim().toLowerCase();
        const preferred = new Map(Object.values(map).map(v => [norm(v), v]));
        const groups = new Map<string, Map<string, number>>();
        for (let r = t.headerRow + 1; r <= t.endRow; r++) { const v = getRaw(sheet, r, c); if (typeof v !== 'string' || !v) continue; const g = groups.get(norm(v)) ?? new Map(); g.set(v, (g.get(v) ?? 0) + 1); groups.set(norm(v), g); }
        target = {};
        for (const [k, g] of groups) {
          const best = preferred.get(k) ?? bestSpelling(g);
          for (const v of g.keys()) if (v !== best) target[v] = best;
        }
      }
      const upd: CellUpdate[] = [];
      for (let r = t.headerRow + 1; r <= t.endRow; r++) { const v = getRaw(sheet, r, c); if (typeof v === 'string' && target[v] !== undefined && target[v] !== v) upd.push({ r, c, v: target[v] }); }
      if (!upd.length) return 0;
      get().commit('Unify values', w => withRecipe(mapSheet(w, t.sheetId, sh => setCells(sh, upd)), tableId, { kind: 'unify', column, map, auto }));
      return upd.length;
    },
    cleanTableRows(tableId, mode) {
      const { wb } = get();
      const t = wb.tables.find(x => x.id === tableId);
      if (!t) return 0;
      const sheet = wb.sheets.find(x => x.id === t.sheetId)!;
      const keep: Raw[][] = [];
      const seen = new Set<string>();
      let removed = 0;
      for (let r = t.headerRow + 1; r <= t.endRow; r++) {
        const row: Raw[] = [];
        for (let c = t.c1; c <= t.c2; c++) row.push(getRaw(sheet, r, c));
        const blank = row.every(v => v === null || v === '');
        if (blank) { if (mode === 'blank') { removed++; continue; } keep.push(row); continue; }
        if (mode === 'dedupe') {
          const k = JSON.stringify(row.map(v => (typeof v === 'string' ? v.trim().toLowerCase() : v)));
          if (seen.has(k)) { removed++; continue; }
          seen.add(k);
        }
        keep.push(row);
      }
      if (!removed) return 0;
      const upd: CellUpdate[] = [];
      for (let i = 0; t.headerRow + 1 + i <= t.endRow; i++) for (let c = t.c1; c <= t.c2; c++) upd.push({ r: t.headerRow + 1 + i, c, v: i < keep.length ? keep[i][c - t.c1] : null });
      const endRow = t.headerRow + Math.max(1, keep.length);
      get().commit(mode === 'dedupe' ? 'Remove duplicate rows' : 'Remove empty rows', w => withRecipe({
        ...mapSheet(w, t.sheetId, sh => setCells(sh, upd)),
        tables: w.tables.map(x => (x.id === tableId ? { ...x, endRow } : x)),
      }, tableId, mode === 'dedupe' ? { kind: 'dedupe' } : { kind: 'dropBlankRows' }));
      return removed;
    },
    replayRecipe(tableId) {
      let n = 0;
      for (const step of get().wb.recipes?.[tableId] ?? []) n += get().applyStep(tableId, step, false);
      return n;
    },
    refreshTable(tableId, rows, headers) {
      const { wb, engine } = get();
      const t = wb.tables.find(x => x.id === tableId);
      const info = t && engine.tableInfo(t);
      if (!t || !info) return { rows: 0, missing: [] };
      const sheet = wb.sheets.find(x => x.id === t.sheetId)!;
      const src = headers.map(h => h.trim().toLowerCase());
      const missing: string[] = [];
      const colSrc = info.headers.map((h, i) => {
        const j = src.indexOf(h.trim().toLowerCase());
        if (j >= 0) return { j };
        const first = getRaw(sheet, t.headerRow + 1, t.c1 + i);
        if (isFormula(first)) return { formula: first as string };    // calculated column: keep its formula
        missing.push(h);
        return {};
      });
      const n = rows.length, oldEnd = t.endRow;
      const upd: CellUpdate[] = [];
      for (let i = 0; i < n; i++) colSrc.forEach((cs, k) => upd.push({ r: t.headerRow + 1 + i, c: t.c1 + k, v: 'j' in cs ? rows[i][cs.j!] ?? null : 'formula' in cs ? cs.formula! : null }));
      for (let r = t.headerRow + 1 + n; r <= oldEnd; r++) for (let c = t.c1; c <= t.c2; c++) upd.push({ r, c, v: null });
      const endRow = t.headerRow + Math.max(1, n);
      replaying = true;
      try {
        get().commit('Refresh data', w => ({
          ...mapSheet(w, t.sheetId, sh => ({ ...setCells(sh, upd), rowCount: Math.max(sh.rowCount, endRow + 50) })),
          tables: w.tables.map(x => (x.id === tableId ? { ...x, endRow } : x)),
        }));
      } finally { replaying = false; }
      get().replayRecipe(tableId);
      return { rows: n, missing };
    },
    setAlerts(alerts: DataAlert[]) { get().commit('Data alerts', w => ({ ...w, alerts })); },
    createTableFromGrid(name, grid, formats = {}) {
      if (grid.length < 2) { get().toast('The result has no rows.', 'info'); return null; }
      let created: Table | null = null;
      let sheetId = '';
      get().commit(`Create ${name}`, wb => {
        const r = addSheetOp(wb, name, grid);
        sheetId = r.sheet.id;
        let sh = r.sheet;
        const colStyles: Record<number, CellStyle> = {};
        (grid[0] as Raw[]).forEach((h, c) => { const f = formats[String(h).toLowerCase()]; if (f) colStyles[c] = { nf: f }; });
        sh = { ...sh, colStyles, colWidths: Object.fromEntries((grid[0] as Raw[]).map((h, c) => [c, Math.min(260, Math.max(90, String(h).length * 8 + 30))])) };
        let next = { ...r.wb, sheets: r.wb.sheets.map(x => (x.id === sh.id ? sh : x)) };
        const t = createTableOp(next, sh.id, { r1: 0, c1: 0, r2: grid.length - 1, c2: Math.max(0, grid[0].length - 1) }, name);
        created = t.table;
        next = t.wb;
        return next;
      });
      set({ activeSheetId: sheetId });
      return created;
    },
    saveQuery(q) {
      get().commit(`Save query ${q.name}`, w => {
        const list = w.queries ?? [];
        return { ...w, queries: list.some(x => x.id === q.id) ? list.map(x => (x.id === q.id ? q : x)) : [...list, q] };
      });
    },
    deleteQuery(id) { get().commit('Delete query', w => ({ ...w, queries: (w.queries ?? []).filter(q => q.id !== id) })); },
    loadQueryResult(queryId, headers, rows, formats) {
      const q = get().wb.queries?.find(x => x.id === queryId);
      if (!q) return null;
      const grid: Raw[][] = [headers, ...rows];
      const existing = q.tableId ? get().wb.tables.find(t => t.id === q.tableId) : undefined;
      const sheet = existing && get().wb.sheets.find(s => s.id === existing.sheetId);
      // reuse the table when it still sits alone at the top-left of its own sheet
      const alone = existing && sheet && existing.headerRow === 0 && existing.c1 === 0 && !get().wb.tables.some(t => t.id !== existing.id && t.sheetId === existing.sheetId);
      const colStyles = (sh: Sheet) => {
        const out: Record<number, CellStyle> = { ...sh.colStyles };
        headers.forEach((_, c) => { const f = formats?.[c]; if (f) out[c] = { ...(out[c] ?? {}), nf: f }; else if (out[c]?.nf && /[dmy]{2}/i.test(out[c].nf!)) { const { nf: _nf, ...rest } = out[c]; out[c] = rest; } });
        return out;
      };
      if (existing && sheet && alone) {
        const endRow = Math.max(1, rows.length);
        const c2 = Math.max(0, headers.length - 1);
        get().commit(`Refresh ${q.name}`, w => ({
          ...mapSheet(w, sheet.id, sh => ({ ...sh, rows: grid, colStyles: colStyles(sh), rowCount: Math.max(endRow + 50, 100), colCount: Math.max(sh.colCount, c2 + 5), filter: undefined, headerBlocks: undefined })),
          tables: w.tables.map(t => (t.id === existing.id ? { ...t, c2, endRow } : t)),
          queries: (w.queries ?? []).map(x => (x.id === queryId ? { ...x, loadedAt: Date.now(), rows: rows.length } : x)),
        }));
        set({ activeSheetId: sheet.id });
        return get().wb.tables.find(t => t.id === existing.id) ?? null;
      }
      const fm: Record<string, string | undefined> = {};
      headers.forEach((h, c) => { if (formats?.[c]) fm[h.toLowerCase()] = formats[c]; });
      const t = get().createTableFromGrid(q.name, grid, fm);
      if (t) {
        // fit columns to the data (not just the heading), so numbers never show as ####
        const widths: Record<number, number> = {};
        headers.forEach((h, c) => {
          let len = String(h).length + 2;
          for (let r = 0; r < Math.min(rows.length, 300); r++) {
            const v = rows[r][c];
            const n = v === null || v === undefined ? 0 : formats?.[c] && typeof v === 'number' ? 11 : typeof v === 'number' ? String(Math.round(v * 100) / 100).length + 1 : String(v).length;
            if (n > len) len = n;
          }
          widths[c] = Math.min(320, Math.max(70, Math.round(len * 7.5 + 20)));
        });
        get().commit('Fit columns', w => mapSheet(w, t.sheetId, sh => ({ ...sh, colWidths: widths })));
        useStore.setState({ undoStack: get().undoStack.slice(0, -1) });
      }
      if (t) get().commit('Link query', w => ({ ...w, queries: (w.queries ?? []).map(x => (x.id === queryId ? { ...x, tableId: t.id, loadedAt: Date.now(), rows: rows.length } : x)) }));
      return t;
    },
    removeBlankRows(tableId) {
      const { wb } = get();
      const t = wb.tables.find(x => x.id === tableId);
      if (!t) return 0;
      const sheet = wb.sheets.find(x => x.id === t.sheetId)!;
      const keep: Raw[][] = [];
      let removed = 0;
      for (let r = t.headerRow + 1; r <= t.endRow; r++) {
        const row: Raw[] = [];
        let any = false;
        for (let c = t.c1; c <= t.c2; c++) { const v = getRaw(sheet, r, c); row.push(v); if (v !== null && v !== '') any = true; }
        if (any) keep.push(row); else removed++;
      }
      if (!removed) return 0;
      const upd: CellUpdate[] = [];
      for (let i = 0; t.headerRow + 1 + i <= t.endRow; i++) for (let c = t.c1; c <= t.c2; c++) upd.push({ r: t.headerRow + 1 + i, c, v: i < keep.length ? keep[i][c - t.c1] : null });
      get().commit('Remove blank rows', w => ({ ...mapSheet(w, t.sheetId, sh => setCells(sh, upd)), tables: w.tables.map(x => (x.id === tableId ? { ...x, endRow: t.headerRow + Math.max(1, keep.length) } : x)) }));
      return removed;
    },
    addRelationship(r) {
      const dup = get().wb.relationships.find(x => x.fromTable === r.fromTable && x.toTable === r.toTable && x.fromColumn === r.fromColumn && x.toColumn === r.toColumn);
      if (dup) { get().toast('That relationship already exists.', 'error'); return; }
      get().commit('Add relationship', wb => ({ ...wb, relationships: [...wb.relationships, { ...r, id: newId('rel') }] }));
    },
    updateRelationship(id, p) { get().commit('Edit relationship', wb => ({ ...wb, relationships: wb.relationships.map(r => (r.id === id ? { ...r, ...p } : r)) })); },
    deleteRelationship(id) { get().commit('Delete relationship', wb => ({ ...wb, relationships: wb.relationships.filter(r => r.id !== id) })); },
    addMeasure(m) {
      const measure: Measure = { ...m, id: newId('ms') };
      get().commit('Add measure', wb => ({ ...wb, measures: [...wb.measures, measure] }));
      return measure;
    },
    updateMeasure(id, p) { get().commit('Edit measure', wb => ({ ...wb, measures: wb.measures.map(m => (m.id === id ? { ...m, ...p } : m)) })); },
    deleteMeasure(id) { get().commit('Delete measure', wb => ({ ...wb, measures: wb.measures.filter(m => m.id !== id) })); },
    buildCalendar({ fiscalYearStart, link }) {
      const { wb, model } = get();
      const range = modelDateRange(model);
      if (!range) { get().toast('No date columns found. Add a table with a date column first.', 'error'); return null; }
      const start = Math.min(12, Math.max(1, Math.floor(fiscalYearStart) || 1));
      const [a, b] = wholeYears(range[0], range[1], start);
      const grid = calendarRows(a, b, start);
      const old = wb.tables.find(t => t.dateTable && t.headerRow === 0 && t.c1 === 0);
      const links = link ? dateColumns(model, old?.id) : [];
      let made: Table | null = null;
      get().commit(old ? 'Update calendar table' : 'Create calendar table', w => {
        let next: Workbook = { ...w, settings: { ...w.settings, fiscalYearStart: start } };
        let cal: Table;
        if (old) {
          // rebuild in place: same table id, so relationships and visuals keep working
          next = mapSheet(next, old.sheetId, sh => ({ ...sh, rows: grid, rowCount: Math.max(sh.rowCount, grid.length + 50) }));
          cal = { ...old, endRow: grid.length - 1, c2: grid[0].length - 1, dateTable: { column: 'Date', fiscalYearStart: start } };
          next = { ...next, tables: next.tables.map(t => (t.id === old.id ? cal : t)) };
        } else {
          const r = addSheetOp(next, 'Calendar', grid);
          const sh: Sheet = { ...r.sheet, colStyles: { 0: { nf: 'dd-mm-yyyy' } }, colWidths: Object.fromEntries(grid[0].map((h, c) => [c, Math.max(90, String(h).length * 8 + 30)])) };
          next = { ...r.wb, sheets: r.wb.sheets.map(x => (x.id === sh.id ? sh : x)) };
          const t = createTableOp(next, sh.id, { r1: 0, c1: 0, r2: grid.length - 1, c2: grid[0].length - 1 }, 'Calendar');
          cal = { ...t.table, dateTable: { column: 'Date', fiscalYearStart: start } };
          next = { ...t.wb, tables: t.wb.tables.map(x => (x.id === cal.id ? cal : x)) };
        }
        made = cal;
        // link each date column: the first one per table is active, the rest are role-playing (inactive, for USERELATIONSHIP)
        const rels = [...next.relationships];
        for (const d of links) {
          if (rels.some(r => r.fromTable === d.table && r.toTable === cal.id && r.fromColumn.toLowerCase() === d.column.toLowerCase())) continue;
          const active = !rels.some(r => r.fromTable === d.table && r.toTable === cal.id && r.active);
          rels.push({ id: newId('rel'), fromTable: d.table, fromColumn: d.column, toTable: cal.id, toColumn: 'Date', active });
        }
        return { ...next, relationships: rels };
      });
      return made;
    },
    addCalcGroup(g) {
      const group: CalcGroup = { ...g, id: newId('cg') };
      get().commit('Add calculation group', wb => ({ ...wb, calcGroups: [...(wb.calcGroups ?? []), group] }));
      return group;
    },
    updateCalcGroup(id, p) { get().commit('Edit calculation group', wb => ({ ...wb, calcGroups: (wb.calcGroups ?? []).map(g => (g.id === id ? { ...g, ...p } : g)) })); },
    deleteCalcGroup(id) { get().commit('Delete calculation group', wb => ({ ...wb, calcGroups: (wb.calcGroups ?? []).filter(g => g.id !== id) })); },
    moveModelCard(tableId, pos) { get().commit('Move table card', wb => ({ ...wb, modelLayout: { ...wb.modelLayout, [tableId]: pos } })); },

    // ── custom formulas ──
    addCustomFormula(f) {
      const formula: CustomFormula = { ...f, id: f.id || newId('cf'), createdAt: f.createdAt || new Date().toISOString() };
      get().commit('Add custom formula', wb => ({ ...wb, customFormulas: [...(wb.customFormulas ?? []), formula] }));
      return formula;
    },
    deleteCustomFormula(id) {
      get().commit('Delete custom formula', wb => ({ ...wb, customFormulas: (wb.customFormulas ?? []).filter(f => f.id !== id) }));
    },
    importCustomFormulas(imported) {
      if (!imported.length) return 0;
      get().commit('Import custom formulas', wb => {
        const existing = new Set((wb.customFormulas ?? []).map(f => f.name.toLowerCase()));
        const toAdd = imported.filter(f => !existing.has(f.name.toLowerCase()));
        return { ...wb, customFormulas: [...(wb.customFormulas ?? []), ...toAdd] };
      });
      return imported.length;
    },
    applyCustomFormula(id, targetTableId, outputColName, placement = 'single') {
      const { wb, model } = get();
      const formula = (wb.customFormulas ?? []).find(f => f.id === id);
      if (!formula) return false;
      const res = evaluateCustomFormula(formula, wb, model);
      if (!res.success) {
        get().toast(res.error || 'Failed to evaluate custom formula', 'error');
        return false;
      }
      const table = wb.tables.find(t => t.id === targetTableId);
      if (!table) {
        get().toast(`Target table not found`, 'error');
        return false;
      }
      const colName = (outputColName || formula.name).trim();
      const sheet = wb.sheets.find(s => s.id === table.sheetId);
      if (sheet) {
        get().commit(`Calculate column: ${colName}`, w => {
          const t = w.tables.find(x => x.id === targetTableId)!;
          const sh = w.sheets.find(x => x.id === t.sheetId)!;
          const newCol = t.c2 + 1;
          const updates: CellUpdate[] = [{ r: t.headerRow, c: newCol, v: colName }];
          const tableRows = Math.max(1, t.endRow - t.headerRow);
          const effectivePlacement = placement ?? formula.placement ?? 'single';
          const shouldBroadcast = res.isScalar && effectivePlacement === 'broadcast';
          const dataLen = shouldBroadcast ? tableRows : res.values.length;
          for (let r = 0; r < dataLen; r++) {
            const rawVal = shouldBroadcast ? res.scalarResult : res.values[r];
            const v: Raw = (rawVal === undefined || rawVal === null) ? null : rawVal;
            updates.push({ r: t.headerRow + 1 + r, c: newCol, v });
          }
          const updatedSheet = setCells(sh, updates);
          updatedSheet.styles = { ...updatedSheet.styles, [cellKey(t.headerRow, newCol)]: { b: true } };
          updatedSheet.colWidths = { ...updatedSheet.colWidths, [newCol]: Math.max(100, colName.length * 9 + 30) };
          const updatedTable: Table = {
            ...t,
            c2: newCol,
            endRow: Math.max(t.endRow, t.headerRow + dataLen),
          };
          return {
            ...w,
            sheets: w.sheets.map(x => (x.id === updatedSheet.id ? updatedSheet : x)),
            tables: w.tables.map(x => (x.id === updatedTable.id ? updatedTable : x)),
          };
        });
        const effectivePlacement = placement ?? formula.placement ?? 'single';
        const summaryMsg = res.isScalar
          ? (effectivePlacement === 'broadcast'
              ? `Added calculated column "${colName}" populated across all rows (${res.scalarResult ?? 0}).`
              : `Added calculated column "${colName}" with 1 single cell answer (${res.scalarResult ?? 0}).`)
          : `Added calculated column "${colName}" (${res.values.length} rows calculated).`;
        get().toast(summaryMsg, 'success');
        return true;
      }
      return false;
    },

    // ── pivots ──
    addPivot(tableId) {
      const { wb } = get();
      const t = wb.tables.find(x => x.id === tableId);
      const p: PivotDef = { id: newId('pv'), name: `Pivot ${wb.pivots.length + 1}${t ? ': ' + t.name : ''}`, tableId, rows: [], cols: [], values: [], filters: [], showRowTotals: true, showColTotals: true, showSubtotals: true, valueDisplay: 'raw' };
      get().commit('Add pivot', w => ({ ...w, pivots: [...w.pivots, p] }));
      set({ activePivotId: p.id, view: 'pivot' });
    },
    autoPivots() {
      const { wb, model } = get();
      const have = new Set(wb.pivots.map(p => p.name.toLowerCase()));
      const defs = recommendPivots(wb, model).map(p => p.def).filter(d => !have.has(d.name.toLowerCase()));
      if (!defs.length) { const first = wb.pivots[0]; if (first) set({ activePivotId: first.id, view: 'pivot' }); return 0; }
      get().commit('Auto pivots', w => ({ ...w, pivots: [...w.pivots, ...defs] }));
      set({ activePivotId: defs[0].id, view: 'pivot' });
      return defs.length;
    },
    updatePivot(id, p) { get().commit('Edit pivot', wb => ({ ...wb, pivots: wb.pivots.map(x => (x.id === id ? { ...x, ...p } : x)) })); },
    deletePivot(id) {
      get().commit('Delete pivot', wb => {
        const def = wb.pivots.find(x => x.id === id);
        const w = def ? erasePivot(wb, def) : wb;
        return {
          ...w,
          pivots: w.pivots.filter(x => x.id !== id),
          // its slicers go with it
          sheets: w.sheets.map(sh => (sh.objects?.some(o => o.pivot === id) ? { ...sh, objects: sh.objects.filter(o => o.pivot !== id) } : sh)),
        };
      });
      set({ activePivotId: get().wb.pivots[0]?.id });
    },
    setActivePivot(id) { set({ activePivotId: id, view: 'pivot' }); },
    insertPivotTable(source, dest) {
      const { wb } = get();
      const tableIn = (w: Workbook, sid: string, rg: Range) => w.tables.find(t => t.sheetId === sid && rangesIntersect({ r1: t.headerRow, c1: t.c1, r2: t.endRow, c2: t.c2 }, rg));
      if ('range' in source && !tableIn(wb, source.sheetId, source.range) && source.range.r2 <= source.range.r1) {
        get().toast('Pick a range with a header row and at least one row of data.', 'error');
        return null;
      }
      let name = '';
      for (let i = wb.pivots.length + 1; !name || wb.pivots.some(p => p.name.toLowerCase() === name.toLowerCase()); i++) name = `PivotTable${i}`;
      const id = newId('pv');
      let target = '';
      const at = dest === 'new' ? { r: 2, c: 0 } : { r: dest.r, c: dest.c };
      get().commit('Insert PivotTable', w0 => {
        let w = w0;
        let tableId: string;
        if ('tableId' in source) tableId = source.tableId;
        else {
          const hit = tableIn(w, source.sheetId, source.range);
          if (hit) tableId = hit.id;
          else { const made = createTableOp(w, source.sheetId, source.range); w = made.wb; tableId = made.table.id; }
        }
        if (dest === 'new') { const r = addSheetOp(w); w = r.wb; target = r.sheet.id; }
        else target = dest.sheetId;
        const p: PivotDef = { id, name, tableId, rows: [], cols: [], values: [], filters: [], showRowTotals: true, showColTotals: true, showSubtotals: true, layout: 'compact', place: { sheetId: target, ...at } };
        return { ...w, pivots: [...w.pivots, p] };
      });
      set(s => ({ activeSheetId: target, view: 'sheet', activePivotId: id, selections: { ...s.selections, [target]: { anchor: at, focus: at } } }));
      return id;
    },
    placePivot(id, dest) {
      let target = '';
      const at = dest === 'new' ? { r: 2, c: 0 } : { r: dest.r, c: dest.c };
      get().commit('Move PivotTable', w0 => {
        const def = w0.pivots.find(p => p.id === id);
        if (!def) return w0;
        let w = erasePivot(w0, def);
        if (dest === 'new') { const r = addSheetOp(w); w = r.wb; target = r.sheet.id; }
        else target = dest.sheetId;
        return { ...w, pivots: w.pivots.map(p => (p.id === id ? { ...p, place: { sheetId: target, ...at }, out: undefined } : p)) };
      });
      if (target) set(s => ({ activeSheetId: target, view: 'sheet', activePivotId: id, selections: { ...s.selections, [target]: { anchor: at, focus: at } } }));
    },
    async refreshPivots(id) {
      const { wb } = get();
      const placed = wb.pivots.filter(p => p.place && (!id || p.id === id));
      if (!placed.length) return;
      const isBig = (p: PivotDef) => !!wb.tables.find(t => t.id === p.tableId)?.big;
      const small = new Set(placed.filter(p => !isBig(p)).map(p => p.id));
      if (small.size) apply(get().wb, 'Refresh PivotTable', true, undefined, small);
      const big = placed.filter(isBig).map(p => p.id);
      if (big.length) await refreshBig(big, !small.size);
    },
    togglePivotGroup(id, path) {
      const def = get().wb.pivots.find(p => p.id === id);
      if (!def) return;
      const cur = new Set(def.collapsed ?? []);
      const shut = !cur.has(path);
      if (shut) cur.add(path); else cur.delete(path);
      get().commit(shut ? 'Collapse field' : 'Expand field', wb => ({ ...wb, pivots: wb.pivots.map(p => (p.id === id ? { ...p, collapsed: [...cur] } : p)) }));
    },
    drillPivot(sheetId, r, c) {
      const { wb, model } = get();
      const def = pivotAt(wb, sheetId, r, c);
      if (!def?.place) return false;
      const det = drillRows(model, def, pivotBlock(model, def), r - def.place.r, c - def.place.c);
      if (!det) return false;
      if (det.rows.length > 200_000) { get().toast('Too many rows to list on a sheet (over 200,000). Filter the pivot first.', 'error'); return true; }
      let created = '';
      get().commit('Show details', w => {
        const made = addSheetOp(w, `Details ${def.name}`.slice(0, 31), [det.headers, ...det.rows]);
        created = made.sheet.id;
        const colStyles = { ...made.sheet.colStyles };
        det.formats.forEach((f, k) => { if (f) colStyles[k] = { nf: f }; });
        const sh = { ...made.sheet, colStyles };
        const w2 = { ...made.wb, sheets: made.wb.sheets.map(x => (x.id === sh.id ? sh : x)) };
        return createTableOp(w2, sh.id, { r1: 0, c1: 0, r2: det.rows.length, c2: Math.max(0, det.headers.length - 1) }, `Details ${def.name}`).wb;
      });
      if (created) set({ activeSheetId: created });
      get().toast(`${det.rows.length} source ${det.rows.length === 1 ? 'row' : 'rows'} behind this value, on a new sheet.`, 'success');
      return true;
    },

    // ── reports ──
    addReport() {
      const page: ReportPage = { id: newId('pg'), name: 'Page 1', visuals: [], filters: [] };
      const r: Report = { id: newId('rp'), name: `Report ${get().wb.reports.length + 1}`, pages: [page] };
      get().commit('Add report', wb => ({ ...wb, reports: [...wb.reports, r] }));
      set({ activeReportId: r.id, activePageId: page.id, view: 'report', selectedVisualId: undefined, crossFilter: undefined });
      return r;
    },
    updateReport(id, fn, label = 'Edit report') { get().commit(label, wb => ({ ...wb, reports: wb.reports.map(r => (r.id === id ? fn(r) : r)) })); },
    async deleteReport(id) {
      const { wb, model } = get();
      const target = wb.reports.find(r => r.id === id);
      if (!target) return;

      const remaining = wb.reports.filter(r => r.id !== id);
      const nextReport = remaining[0];
      const nextReportId = nextReport?.id;
      const nextPageId = nextReport?.pages?.[0]?.id;

      // Yield frame helper safe in browser and tests
      const nextFrame = () =>
        typeof requestAnimationFrame === 'function'
          ? new Promise<void>(r => requestAnimationFrame(() => setTimeout(r, 0)))
          : new Promise<void>(r => setTimeout(r, 0));

      const ui = (await import('./ui')).useUi.getState();
      ui.setLoading({
        title: `Deleting "${target.name}"`,
        stage: 'Cancelling background queries and rebalancing load...',
        done: 0.15,
      });
      await nextFrame();

      try {
        // 1. Cancel background query queue and clear stale frame/query caches
        try {
          const { cancelScheduledWork, clearScheduledCache } = await import('../ui/report/schedule');
          cancelScheduledWork();
          clearScheduledCache(model);
        } catch (e) {
          console.warn('schedule cleanup error:', e);
        }

        try {
          const { clearBigFrames } = await import('../io/bigTables');
          clearBigFrames();
        } catch (e) {
          console.warn('big frames cleanup error:', e);
        }

        try {
          const { clearQueryCache } = await import('../engine/columnar');
          clearQueryCache(model);
        } catch (e) {
          console.warn('columnar query cache cleanup error:', e);
        }

        ui.setLoading({
          title: `Deleting "${target.name}"`,
          stage: 'Rebalancing dashboard visuals and pages...',
          done: 0.55,
        });
        await nextFrame();

        // 2. Atomically update workbook and report navigation state in one state dispatch
        const nextWb = { ...wb, reports: remaining };
        apply(nextWb, 'Delete report', true, undefined, undefined, {
          activeReportId: nextReportId,
          activePageId: nextPageId,
          selectedVisualId: undefined,
          crossFilter: undefined,
          drill: undefined,
          pageHistory: [],
        });

        ui.setLoading({
          title: `Deleting "${target.name}"`,
          stage: 'Persisting changes...',
          done: 0.85,
        });
        await nextFrame();

        // 3. Flush save (a failure is already shown by the save itself; the report is deleted either way)
        await get().flushSave().catch(() => undefined);

        ui.setLoading({
          title: `Deleted "${target.name}"`,
          stage: 'Completed',
          done: 1.0,
        });
        await nextFrame();

        get().toast(`Deleted report "${target.name}".`, 'info');
      } catch (err) {
        console.error('Error in deleteReport:', err);
        get().toast(`Could not delete report: ${(err as Error).message}`, 'error');
      } finally {
        ui.setLoading(null);
      }
    },
    setActiveReport(id, pageId) {
      const r = get().wb.reports.find(x => x.id === id);
      const { activeReportId, activePageId, pageHistory } = get();
      const next = pageId ?? r?.pages[0]?.id;
      // the page left behind is where a Back button returns to
      const history = activeReportId !== id ? [] : activePageId && activePageId !== next ? [...pageHistory.slice(-49), activePageId] : pageHistory;
      set({ activeReportId: id, activePageId: next, view: 'report', selectedVisualId: undefined, crossFilter: undefined, drill: undefined, pageHistory: history });
    },
    addPage() {
      const { activeReportId, wb } = get();
      const rep = wb.reports.find(r => r.id === activeReportId);
      if (!rep) return;
      const page: ReportPage = { id: newId('pg'), name: `Page ${rep.pages.length + 1}`, visuals: [], filters: [] };
      get().updateReport(rep.id, r => ({ ...r, pages: [...r.pages, page] }), 'Add page');
      set({ activePageId: page.id, selectedVisualId: undefined, crossFilter: undefined });
    },
    updatePage(fn, label = 'Edit page') {
      const { activeReportId, activePageId } = get();
      if (!activeReportId) return;
      get().updateReport(activeReportId, r => ({ ...r, pages: r.pages.map(p => (p.id === activePageId ? fn(p) : p)) }), label);
    },
    addVisual(v) {
      const { activePageId, activeReportId, wb } = get();
      const page = wb.reports.find(r => r.id === activeReportId)?.pages.find(p => p.id === activePageId);
      if (!page) return null;
      const maxY = page.visuals.reduce((m, x) => Math.max(m, x.layout.y + x.layout.h), 0);
      const size: Record<string, [number, number]> = { card: [3, 3], kpi: [3, 3], bullet: [4, 3], slicer: [3, 6], text: [6, 2], table: [6, 8], matrix: [6, 8], gauge: [4, 4], multiCard: [6, 3], narrative: [6, 6] };
      const [w, h] = size[v.type] ?? [6, 7];
      const visual: Visual = { category: [], values: [], filters: [], format: { showLegend: true, showLabels: false }, ...v, layout: v.layout ?? { x: 0, y: maxY, w, h }, id: newId('vz') } as Visual;
      get().updatePage(p => ({ ...p, visuals: [...p.visuals, visual] }), 'Add visual');
      set({ selectedVisualId: visual.id });
      return visual;
    },
    updateVisual(id, fn, label = 'Edit visual') { get().updatePage(p => ({ ...p, visuals: p.visuals.map(v => (v.id === id ? fn(v) : v)) }), label); },
    setVisualFiltersSilently(id, filters) {
      const { wb, activeReportId } = get();
      // synced slicers on other pages take the same selection
      apply({ ...wb, reports: wb.reports.map(r => (r.id !== activeReportId ? r : syncSlicers(r, id, filters))) }, 'Slicer', false);
    },
    setVisualFormatSilently(id, format) {
      const { wb, activeReportId } = get();
      apply({ ...wb, reports: wb.reports.map(r => (r.id !== activeReportId ? r : { ...r, pages: r.pages.map(p => ({ ...p, visuals: p.visuals.map(v => (v.id === id ? { ...v, format: { ...v.format, ...format } } : v)) })) })) }, 'Visual', false);
    },
    drillThrough(d) { set({ activePageId: d.pageId, drill: d, selectedVisualId: undefined, crossFilter: undefined, view: 'report' }); },
    drillBack() {
      const d = get().drill;
      set({ activePageId: d?.fromPageId ?? get().activePageId, drill: undefined, selectedVisualId: undefined, crossFilter: undefined });
    },
    deleteVisual(id) {
      get().updatePage(p => ({ ...p, visuals: p.visuals.filter(v => v.id !== id) }), 'Delete visual');
      set(s => ({ selectedVisualId: s.selectedVisualId === id ? undefined : s.selectedVisualId, crossFilter: s.crossFilter?.visualId === id ? undefined : s.crossFilter }));
    },
    selectVisual(id) { set({ selectedVisualId: id }); },
    setCrossFilter(cf) { set({ crossFilter: cf }); },
    setVisualHidden(id, hidden) {
      get().updateVisual(id, v => ({ ...v, hidden: hidden || undefined }), hidden ? 'Hide visual' : 'Show visual');
      if (hidden) set(s => ({ crossFilter: s.crossFilter?.visualId === id ? undefined : s.crossFilter }));
    },
    moveVisualLayer(id, to) { get().updatePage(p => moveVisual(p, id, to), to === 'forward' || to === 'front' ? 'Bring forward' : 'Send backward'); },
    moveVisualToPage(id, to) { return sendVisualToPage(id, to, false); },
    copyVisualToPage(id, to) { return sendVisualToPage(id, to, true); },
    addBookmark(name) {
      const { wb, activeReportId, activePageId, crossFilter } = get();
      const rep = wb.reports.find(r => r.id === activeReportId);
      if (!rep || !activePageId) return null;
      const b = captureBookmark(rep, activePageId, name?.trim() || `Bookmark ${(rep.bookmarks?.length ?? 0) + 1}`, newId('bm'), crossFilter, wb.fieldParams);
      if (!b) return null;
      get().updateReport(rep.id, r => ({ ...r, bookmarks: [...(r.bookmarks ?? []), b] }), 'Add bookmark');
      return b;
    },
    updateBookmark(id) {
      const { wb, activeReportId, activePageId, crossFilter } = get();
      const rep = wb.reports.find(r => r.id === activeReportId);
      const old = rep?.bookmarks?.find(b => b.id === id);
      if (!rep || !old || !activePageId) return;
      const b = captureBookmark(rep, activePageId, old.name, old.id, crossFilter, wb.fieldParams);
      if (b) get().updateReport(rep.id, r => ({ ...r, bookmarks: (r.bookmarks ?? []).map(x => (x.id === id ? b : x)) }), 'Update bookmark');
    },
    renameBookmark(id, name) {
      const { activeReportId } = get();
      if (activeReportId && name.trim()) get().updateReport(activeReportId, r => ({ ...r, bookmarks: (r.bookmarks ?? []).map(b => (b.id === id ? { ...b, name: name.trim() } : b)) }), 'Rename bookmark');
    },
    deleteBookmark(id) {
      const { activeReportId } = get();
      if (activeReportId) get().updateReport(activeReportId, r => ({ ...r, bookmarks: (r.bookmarks ?? []).filter(b => b.id !== id) }), 'Delete bookmark');
    },
    applyBookmark(id) {
      const { wb, activeReportId } = get();
      const rep = wb.reports.find(r => r.id === activeReportId);
      const b = rep?.bookmarks?.find(x => x.id === id);
      if (!rep || !b) return;
      if (!rep.pages.some(p => p.id === b.pageId)) { get().toast(`The page of bookmark "${b.name}" is no longer in the report.`, 'error'); return; }
      // like a slicer click, applying a bookmark changes the view, not the report: no undo step
      const next = applyBookmarkTo(rep, b);
      apply({ ...wb, fieldParams: bookmarkParams(wb.fieldParams, b), reports: wb.reports.map(r => (r.id === rep.id ? next : r)) }, 'Bookmark', false);
      get().setActiveReport(rep.id, b.pageId);
      const sel = b.selection && next.pages.find(p => p.id === b.pageId)?.visuals.some(v => v.id === b.selection!.visualId && !v.hidden) ? b.selection : undefined;
      set({ crossFilter: sel });
    },
    clearAllSlicers() {
      const { wb, activeReportId, activePageId } = get();
      const rep = wb.reports.find(r => r.id === activeReportId);
      if (!rep || !activePageId) return;
      const next = clearSlicersOn(rep, activePageId);
      if (next !== rep) apply({ ...wb, reports: wb.reports.map(r => (r.id === rep.id ? next : r)) }, 'Slicer', false);
      set({ crossFilter: undefined });
    },
    pageBack() {
      const { wb, activeReportId, activePageId, drill, pageHistory } = get();
      if (drill && drill.pageId === activePageId) { get().drillBack(); return true; }
      const rep = wb.reports.find(r => r.id === activeReportId);
      if (!rep || !activePageId) return false;
      const back = backTarget(rep, pageHistory, activePageId);
      if (!back.pageId) return false;
      set({ activePageId: back.pageId, pageHistory: back.history, selectedVisualId: undefined, crossFilter: undefined, drill: undefined });
      return true;
    },
    runButtonAction(action) {
      const { wb, activeReportId } = get();
      const rep = wb.reports.find(r => r.id === activeReportId);
      if (!rep) return { kind: 'none', why: 'Open a report first.' };
      const out = resolveButton(rep, action);
      switch (out.kind) {
        case 'page': get().setActiveReport(rep.id, out.pageId); break;
        case 'bookmark': get().applyBookmark(out.bookmark.id); break;
        case 'clearSlicers': get().clearAllSlicers(); break;
        case 'back': if (!get().pageBack()) get().toast('There is no earlier page to go back to.', 'info'); break;
        case 'none': get().toast(out.why, 'info'); break;
        case 'url': break;
      }
      return out;
    },
  };
});

// Recalculate volatile functions (NOW, TODAY, RAND) every minute.
if (typeof window !== 'undefined') {
  setInterval(() => {
    const { engine, started, editing } = useStore.getState();
    if (!started || editing || !engine.volatileCount) return;
    engine.recalcVolatile();
    useStore.setState({ gen: engine.generation });
  }, 60_000);
}

// Sheet formulas over a big table's columns (=SUM(Sales[Revenue])) are worked out by DuckDB over every
// row; when the answers are in, those formulas are worked out again.
whenBigFormulasWanted(() => {
  void (async () => {
    const asked = takeBigFormulaQuestions();
    if (!asked.length) return;
    const [{ readyBig }, { queryFrame }] = await Promise.all([import('../io/bigTables'), import('../io/duck')]);
    for (const q of asked) {
      const t = useStore.getState().wb.tables.find(x => x.id === q.tableId);
      try {
        if (!t?.big || !(await readyBig(t))) { putBigFormulaAnswer(q.key, new CellError('#REF!', `Open ${t?.big?.fileName ?? 'the big file'} again to work this out`)); continue; }
        const f = await queryFrame(q.sql);
        const v = f.rows[0]?.[0] ?? null;
        putBigFormulaAnswer(q.key, typeof v === 'bigint' ? Number(v) : (v as Value));
      } catch (e) { putBigFormulaAnswer(q.key, new CellError('#VALUE!', (e as Error).message)); }
    }
    const { engine } = useStore.getState();
    engine.recalcVolatile();
    useStore.setState({ gen: engine.generation });
  })();
});

// =PY() cells run in the background Python worker, one after another; each cell
// shows #BUSY! until its answer is in, and is worked out again then.
whenPyCellsWanted(() => {
  void (async () => {
    const jobs = takePyCellJobs();
    if (!jobs.length) return;
    let run: (j: PyCellJob) => Promise<PyCellAnswer>;
    // a workbook from a file: its Python cells wait until it is trusted (then they run, below)
    if (isRestricted()) run = async () => ({ ok: false, error: 'Python is off until you trust this workbook (the bar at the top).' });
    else {
      try { run = (await import('../python/run')).runPyCell; }
      catch (e) { run = async () => ({ ok: false, error: `Python could not start: ${(e as Error).message}` }); }
    }
    await Promise.all(jobs.map(async j => {
      let a: PyCellAnswer;
      try { a = await run(j); } catch (e) { a = { ok: false, error: (e as Error).message }; }
      putPyCellAnswer(j.key, a);
      const { engine } = useStore.getState();
      engine.recalcPython();
      useStore.setState({ gen: engine.generation });
    }));
  })();
});

// trusting the workbook: its Python cells (shown as #PYTHON! while it was restricted) run now
onTrusted(() => {
  clearPyCellAnswers();
  const st = useStore.getState();
  if (st.started) st.recalc();
});

export const sheetById = (wb: Workbook, id: string) => wb.sheets.find(s => s.id === id);

// the sheet a workbook was last on, so reopening it (from /recents or the start page) lands there again
const PLACE_KEY = 'meebi:last-place';
function lastPlace(wbId: string): { sheetId: string } | undefined {
  try {
    const all = JSON.parse(localStorage.getItem(PLACE_KEY) || '{}') as Record<string, { sheetId: string }>;
    return all[wbId];
  } catch { return undefined; }
}
let placeTimer: ReturnType<typeof setTimeout> | undefined;
useStore.subscribe((st, prev) => {
  if (!st.started || (st.activeSheetId === prev.activeSheetId && st.wb.id === prev.wb.id)) return;
  clearTimeout(placeTimer);
  placeTimer = setTimeout(() => {
    try {
      const all = JSON.parse(localStorage.getItem(PLACE_KEY) || '{}') as Record<string, { sheetId: string; at: number }>;
      all[st.wb.id] = { sheetId: st.activeSheetId, at: Date.now() };
      // keep the 50 most recent workbooks
      const keep = Object.entries(all).sort((a, b) => (b[1].at ?? 0) - (a[1].at ?? 0)).slice(0, 50);
      localStorage.setItem(PLACE_KEY, JSON.stringify(Object.fromEntries(keep)));
    } catch { /* storage may be blocked */ }
  }, 300);
});

// the fill handle reads the open workbook's custom lists
let seenLists: string[][] | undefined | null = null;
useStore.subscribe(s => { const l = s.wb.settings.customLists; if (l !== seenLists) { seenLists = l; setCustomLists(l); } });
