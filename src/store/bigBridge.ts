// The sheet's tools on a big table. A big table's rows stay in DuckDB and its sheet only holds a
// preview, so the ribbon, the dialogs and the store's actions hand their work to the big table on
// screen through this bridge instead of changing the preview. Columns are the sheet's columns.

export type GoToSpecialKind = 'formulas' | 'constants' | 'blanks' | 'notes' | 'condFormats' | 'validation' | 'errors';

export interface FindOptions { matchCase?: boolean; whole?: boolean; regex?: boolean }

export interface BigBridge {
  sheetId: string;
  sort(keys: { col: number; asc: boolean }[]): void;
  toggleFilter(): void;
  insertRows(): void;
  deleteRows(): void;
  insertCols(): void;
  deleteCols(cols: number[]): void;
  fill(dir: 'down' | 'right'): void;
  clear(): void;
  copy(cut: boolean): Promise<void>;
  paste(text?: string): Promise<void>;
  openFind(replace: boolean): void;
  replace(find: string, to: string, opts: FindOptions): Promise<number>;
  removeDuplicates(cols: number[]): Promise<void>;
  textToColumns(col: number, delim: string): Promise<void>;
  autoSum(fn?: string): void;
  /** fit sheet columns to their longest value in every row */
  autoFit(cols: number[]): void;
  /** type text into the active cell's editor (Insert function, symbols) */
  type(text: string): void;
  /** go to the store's selected cell (Go To, a found match) */
  reveal(): void;
  /** fit sheet rows (the sheet's row numbers) to their tallest cell */
  autoFitRows(rows: number[]): void;
  /** Paste Special: the text on the clipboard put in as the dialog asked */
  pasteSpecial(text: string, opts: { what: string; op: string; skipBlanks: boolean; transpose: boolean }): Promise<void>;
  /** Insert > Checkbox: the selected TRUE/FALSE columns show as checkboxes. Says why not for the others. */
  insertCheckboxes(): void;
  /** Space on a checkbox cell; false when the active cell is not one. */
  toggleCheckboxes(): boolean;
  /** show only the rows that have the active cell's value */
  filterByValue(): void;
  /** open the active cell's editor (the formula bar was clicked) */
  editActive(): void;
  /** put text in the active cell, as typing it and pressing Enter would */
  setActiveText(text: string): Promise<void>;
  /** apply the format painter's format to the selection */
  applyPainter(): void;
  /** search DuckDB for text/id across all columns and jump to the matching cell */
  findAndGo?(text: string): Promise<boolean>;
  /** Go To Special: mark the cells of that kind in the selected columns (every row), with a count */
  goToSpecial?(kind: GoToSpecialKind): void;
  /** Flash Fill (Ctrl+E): learn from the examples typed in the active column and fill its blanks on every row */
  flashFill?(): void;
}

/** The active cell of the big table on screen, for the formula bar to show (its rows are not in the sheet). */
export interface BigActive { sheetId: string; text: string; editable: boolean }
let active: BigActive | null = null;
const listeners = new Set<() => void>();
export function setBigActive(a: BigActive | null) {
  if (active === a || (active && a && active.sheetId === a.sheetId && active.text === a.text && active.editable === a.editable)) return;
  active = a;
  listeners.forEach(l => l());
}
export const bigActiveNow = () => active;
export function subscribeBigActive(l: () => void) { listeners.add(l); return () => { listeners.delete(l); }; }

let current: BigBridge | null = null;

export function setBigBridge(b: BigBridge | null, owner?: BigBridge) {
  // a view going away only clears the bridge it put there
  if (!b && owner && current !== owner) return;
  current = b;
}

/** The big table's tools when the sheet is a big table on screen. */
export function bigBridge(sheetId: string): BigBridge | null {
  return current && current.sheetId === sheetId ? current : null;
}
