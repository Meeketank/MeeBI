// The sheet's tools on a big table. A big table's rows stay in DuckDB and its sheet only holds a
// preview, so the ribbon, the dialogs and the store's actions hand their work to the big table on
// screen through this bridge instead of changing the preview. Columns are the sheet's columns.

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
}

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
