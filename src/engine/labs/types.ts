// The shape every MeeLabs add-in shares: what it asks for, an example to start from, and what
// it gives back. The hub draws the inputs and results from these, so each add-in is plain data
// plus one function.

export type LabGroup = 'quant' | 'stats' | 'kit' | 'plugin';

/** A table typed into an add-in. Cells are kept as typed text until the add-in reads them. */
export interface GridValue {
  /** column names (fixed or typed by the person) */
  cols: string[];
  /** an optional row above the table, one cell per column (for example the objective) */
  top?: string[];
  /** rows: a name (when the table has row names) and one cell per column, then the extra columns */
  rows: { label: string; cells: string[] }[];
  /** an optional row below the table, one cell per column (for example demand) */
  bottom?: string[];
}

export type LabValue = string | GridValue;
export type LabValues = Record<string, LabValue>;

interface Base { key: string; label: string; hint?: string; showIf?: (v: LabValues) => boolean }
export type ParamSpec =
  | (Base & { kind: 'number'; step?: number; min?: number; max?: number; placeholder?: string })
  | (Base & { kind: 'select'; options: { value: string; label: string }[] })
  | (Base & { kind: 'text'; placeholder?: string })
  | (Base & { kind: 'textarea'; rows?: number; placeholder?: string });

export interface GridSpec extends Base {
  kind: 'grid';
  /** heading of the row-name column; leave out for a table with no row names */
  rowLabel?: string;
  /** what one row is called, for "Add a …" */
  rowNoun: string;
  /** fixed column names; leave out to let the person add and name columns */
  fixedCols?: string[];
  /** what one column is called, for "Add a …", when the columns can be added */
  colNoun?: string;
  /** columns that always come last (for example Supply, or Sign and Right-hand side) */
  extraCols?: string[];
  /** name of the row above the table */
  top?: string;
  /** name of the row below the table */
  bottom?: string;
  /** the columns are the same as the rows (a transition table) */
  square?: boolean;
  /** cells that hold text rather than numbers, by column name */
  textCols?: string[];
  /** offer "Use selected cells" to fill the table from the sheet */
  fromSheet?: boolean;
}

export type InputSpec = ParamSpec | GridSpec;

export type LabCell = string | number | null;
export interface LabTable { title: string; headers: string[]; rows: LabCell[][]; note?: string }
export interface LabChart {
  kind: 'line' | 'bar';
  title: string;
  labels: string[];
  series: { name: string; values: (number | null)[]; dashed?: boolean; color?: string }[];
}

export interface LabResult {
  /** the answer in one sentence */
  headline: string;
  /** what the answer means, a line each */
  notes: string[];
  tables: LabTable[];
  chart?: LabChart;
  /** a picture the add-in drew (MeeCode) */
  svg?: string;
  /** a file the person can save (MeeMerge letters) */
  file?: { name: string; mime: string; content: string };
}

export interface LabModule {
  id: string;
  /** the MeeBI name */
  name: string;
  /** the kind of tool it stands in for, in generic words */
  classic: string;
  group: LabGroup;
  blurb: string;
  /** search words */
  words: string;
  inputs: InputSpec[];
  example: () => LabValues;
  run: (v: LabValues) => LabResult;
}
