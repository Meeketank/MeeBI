// Core data model for MeeBI.
//
// A Workbook holds Sheets (the spreadsheet side, like Excel) plus a data model
// (Tables, Relationships, Measures) and Reports (the dashboard side, like
// Power BI). Tables are named regions on sheets, so editing a cell in the grid
// immediately flows through to pivots and reports.

import type { SavedQuery } from './queries';
import type { SheetProtection, AllowEditRange, WorkbookProtection } from './protection';

export type ErrorCode = '#NULL!' | '#DIV/0!' | '#VALUE!' | '#REF!' | '#NAME?' | '#NUM!' | '#N/A' | '#SPILL!' | '#CALC!' | '#CIRC!' | '#GETTING_DATA' | '#BUSY!' | '#PYTHON!';

export class CellError {
  constructor(public readonly code: ErrorCode, public readonly detail?: string) {}
  toString() { return this.code; }
}

export const isError = (v: unknown): v is CellError => v instanceof CellError;

/** A scalar value as stored or computed. Dates are Excel serial numbers. */
export type Scalar = number | string | boolean | null;
export type Value = Scalar | CellError;
/** Raw cell input: a literal, or a string starting with "=" for a formula. */
export type Raw = Scalar;

export interface Range { r1: number; c1: number; r2: number; c2: number }
export interface CellAddr { r: number; c: number }

export type HAlign = 'left' | 'center' | 'right' | 'justify' | 'fill' | 'centerAcross' | 'distributed';
export type VAlign = 'top' | 'middle' | 'bottom';

export interface BorderSpec { t?: string; r?: string; b?: string; l?: string }
export type LineStyle = 'hair' | 'thin' | 'dotted' | 'dashed' | 'dashDot' | 'medium' | 'mediumDashed' | 'thick' | 'double';
/** Excel fill patterns (the Pattern Style list in Format Cells → Fill). */
export type FillPattern =
  | 'gray125' | 'gray0625' | 'lightGray' | 'mediumGray' | 'darkGray'
  | 'lightHorizontal' | 'lightVertical' | 'lightDown' | 'lightUp' | 'lightGrid' | 'lightTrellis'
  | 'darkHorizontal' | 'darkVertical' | 'darkDown' | 'darkUp' | 'darkGrid' | 'darkTrellis';

export interface CellStyle {
  b?: boolean; i?: boolean; u?: boolean; s?: boolean;
  fc?: string;        // font colour
  bg?: string;        // fill colour
  fs?: number;        // font size (px)
  ff?: string;        // font family
  ha?: HAlign; va?: VAlign;
  wrap?: boolean;
  nf?: string;        // Excel-style number format code
  bd?: BorderSpec;
  indent?: number;
  /** line style per border side (thin when unset) */
  bds?: Partial<Record<keyof BorderSpec, LineStyle>>;
  /** diagonal borders: colour of the line going up (bottom-left to top-right) and down */
  dg?: { up?: string; down?: string; style?: LineStyle };
  u2?: boolean;       // double underline
  sup?: boolean;      // superscript
  sub?: boolean;      // subscript
  /** text angle in degrees, -90 to 90 (positive turns counterclockwise, like Excel) */
  rot?: number;
  /** stacked vertical text */
  vert?: boolean;
  /** shrink the font so the text fits the cell */
  shrink?: boolean;
  /** fill pattern drawn in `pc` over the fill colour */
  pat?: FillPattern;
  pc?: string;
  /** two-colour gradient fill */
  grad?: { c1: string; c2: string; dir: 'h' | 'v' | 'up' | 'down' | 'center' };
  /** hide the formula in the formula bar when the sheet is protected */
  hideFx?: boolean;
  /** checkbox cell (Insert → Checkbox): TRUE and FALSE show as a box that a click or Space ticks */
  cb?: boolean;
}

export type FilterCriterion =
  | { kind: 'values'; values: string[] }              // keep only these display strings
  | { kind: 'condition'; op: CondOp; value: string; value2?: string };

export type CondOp = 'eq' | 'neq' | 'has' | 'hasNot' | 'gt' | 'gte' | 'lt' | 'lte' | 'between' | 'contains' | 'notContains' | 'begins' | 'ends' | 'blank' | 'notBlank' | 'top10' | 'aboveAvg' | 'belowAvg' | 'duplicate' | 'unique' | 'bottom10' | 'top10pct' | 'bottom10pct';

export interface AutoFilter {
  range: Range;                                       // header row is range.r1
  criteria: Record<number, FilterCriterion>;          // keyed by absolute column
}

export type CondFormatInput =
  | { kind: 'rule'; range: Range; op: CondOp; value: string; value2?: string; style: CellStyle }
  | { kind: 'scale'; range: Range; min: string; mid?: string; max: string }
  | { kind: 'bar'; range: Range; color: string }
  | { kind: 'icons'; range: Range; set: IconSet; reverse?: boolean }
  /** "Use a formula to determine which cells to format": written for the range's top-left cell, shifted like a copy for the others */
  | { kind: 'formula'; range: Range; formula: string; style: CellStyle };
/** Conditional-format icon sets (Home → Conditional formatting → Icon sets). */
export type IconSet = 'arrows3' | 'arrows4' | 'arrows5' | 'triangles3' | 'traffic3' | 'signs3' | 'symbols3' | 'flags3' | 'stars3' | 'ratings4' | 'ratings5' | 'quarters5';
export type CondFormat = CondFormatInput & { id: string };

export interface Sheet {
  id: string;
  name: string;
  rows: Raw[][];                         // sparse; rows[r]?.[c]
  styles: Record<string, CellStyle>;     // "r:c" -> style
  colStyles: Record<number, CellStyle>;  // column-wide defaults (e.g. date format)
  colWidths: Record<number, number>;
  rowHeights: Record<number, number>;
  hiddenCols: Record<number, boolean>;
  hiddenRows: Record<number, boolean>;   // manually hidden (filter hiding is computed)
  merges: Range[];
  freeze: { rows: number; cols: number };
  filter?: AutoFilter;
  condFormats: CondFormat[];
  rowCount: number;                      // grid extent shown (grows as needed)
  colCount: number;
  showGridlines?: boolean;
  gridColor?: string;                    // gridline colour (default light grey)
  tabColor?: string;
  hidden?: boolean;                      // hidden sheet: no tab, still usable in formulas (right-click a tab → Unhide)
  /** Made by Auto sheet from another sheet (its id), or by Autopilot ('workbook'): built again, it is replaced. */
  autoFrom?: string;
  validations?: DataValidation[];
  headerBlocks?: Range[];                // tables found by auto-format (heading row first); their heading stays in view while scrolling
  notes?: Record<string, string>;        // "r:c" -> cell note (the yellow hover kind)
  comments?: Record<string, CommentThread>; // "r:c" -> threaded comment conversation
  links?: Record<string, string>;        // "r:c" -> hyperlink URL
  protected?: boolean;                   // sheet protection (locked cells can't be edited)
  unlocked?: Record<string, boolean>;    // cells left editable on a protected sheet
  protection?: SheetProtection;          // password hash and what is still allowed while protected (Review > Protect Sheet)
  allowRanges?: AllowEditRange[];        // Review > Allow Edit Ranges: cells editable on the protected sheet
  filterViews?: FilterView[];            // saved, named filter and sort states (Data > Filter views)
  activeFilterView?: string;             // the filter view being shown; `filter` is then that view's filter
  baseFilter?: AutoFilter | null;        // the sheet's own filter, kept aside while a filter view is shown
  charts?: SheetChart[];                 // charts floating over the cells
  objects?: SheetObject[];               // shapes, text boxes, pictures, slicers and timelines over the cells
  sparklines?: Sparkline[];              // tiny charts drawn inside cells
  pageSetup?: PageSetup;                 // printing (Page Layout tab)
  scriptOutput?: boolean;                // made by a Python script's meebi.set_table (the next run replaces it)
  rowLevels?: Record<number, number>;    // Group/outline level of each grouped row (1 to 7)
  colLevels?: Record<number, number>;    // Group/outline level of each grouped column
  ignoredErrors?: Record<string, boolean>; // "r:c" -> error checking told to ignore this cell (green triangle)
  views?: CustomView[];                  // View > Custom Views: named ways of looking at the sheet
}

/** View > Custom Views: hidden rows and columns, the filter, the zoom and the selection, saved under a name. */
export interface CustomView {
  id: string;
  name: string;
  hiddenRows: number[];
  hiddenCols: number[];
  filter?: AutoFilter;
  zoom: number;
  selection: { anchor: CellAddr; focus: CellAddr };
}

/** A saved, named filter and sort (Google Sheets' filter views). */
export interface FilterView {
  id: string;
  name: string;
  filter: AutoFilter;
  /** sort keys on absolute columns, applied to the rows under the filter's header */
  sort?: { col: number; asc: boolean }[];
}

export type PageNumberFormat = 'decimal' | 'roman-lower' | 'roman-upper' | 'page-of-pages' | 'split-roman-decimal';

export interface PageSetup {
  area?: Range;
  /** manual page breaks: a new page starts at each of these rows / columns (Excel's rowBreaks / colBreaks) */
  rowBreaks?: number[];
  colBreaks?: number[];                          // print area (default: used range)
  orientation?: 'portrait' | 'landscape';
  paper?: 'a4' | 'letter' | 'legal' | 'a3';
  margins?: 'normal' | 'narrow' | 'wide';
  fit?: 'none' | 'width';
  gridlines?: boolean;
  headings?: boolean;
  repeatRows?: number;                   // header rows repeated on every page
  center?: boolean;
  /** header and footer text, left/centre/right; codes &[Page] &[Pages] &[Date] &[Time] &[Sheet] &[File] */
  header?: { l?: string; c?: string; r?: string };
  footer?: { l?: string; c?: string; r?: string };
  pageNumberFormat?: PageNumberFormat;
  startPageNumber?: number;
  splitRomanCount?: number;
  showHeaderFileName?: boolean;
  showFooterLogo?: boolean;
}

export type ShapeKind = 'rect' | 'roundRect' | 'ellipse' | 'triangle' | 'rightTriangle' | 'diamond' | 'pentagon' | 'hexagon' | 'star' | 'arrowRight' | 'arrowLeft' | 'arrowUp' | 'arrowDown' | 'chevron' | 'callout' | 'line' | 'heart' | 'plus';

/** Something floating over the cells, positioned in unzoomed pixels from A1 like a chart. */
export interface SheetObject {
  id: string;
  kind: 'shape' | 'textbox' | 'wordart' | 'picture' | 'slicer' | 'timeline' | 'button' | 'smartart' | 'camera';
  /** buttons: the automation they run */
  automation?: string;
  x: number; y: number; w: number; h: number;
  shape?: ShapeKind;
  fill?: string;
  stroke?: string;
  text?: string;
  fontSize?: number;
  color?: string;
  bold?: boolean;
  italic?: boolean;
  align?: 'left' | 'center' | 'right';
  /** pictures: a data: URL */
  src?: string;
  /** SmartArt: how its items are laid out (the items are `text`, one per line, tabs for levels) */
  layout?: 'list' | 'process' | 'cycle' | 'hierarchy';
  /** camera (linked picture): the sheet the pictured `range` is on */
  source?: string;
  /** slicers and timelines: the data (header row first) and the absolute column they filter; cameras: the cells pictured */
  range?: Range;
  col?: number;
  /** a slicer connected to a PivotTable: the pivot it filters and the source column it lists */
  pivot?: string;
  field?: string;
  title?: string;
  /** alternative text read out by screen readers (Review > Check accessibility) */
  alt?: string;
}

/** A Line, Column or Win/Loss sparkline in one cell, from a row or column of numbers. */
export interface Sparkline {
  id: string;
  type: 'line' | 'column' | 'winloss';
  data: Range;
  at: { r: number; c: number };
  color?: string;
  /** mark the highest and lowest points, and negatives */
  high?: boolean;
  low?: boolean;
  markers?: boolean;
  /** mark the first and last points, and negative points (Excel's Sparkline > Show) */
  first?: boolean;
  last?: boolean;
  negative?: boolean;
  /** draw the horizontal axis at zero when the values cross it */
  axis?: boolean;
}

export type SummarizeFn = 'count' | 'sum' | 'avg' | 'min' | 'max' | 'countDistinct';
/** One number per X-axis value: fn of a column (offset in the range), or a row count when value is unset. */
export interface ChartMeasure { value?: number; fn: SummarizeFn }
/**
 * A chart built from fields: X axis = `by` (a column offset in the range), Y axis = the measure
 * (value/fn) plus any `extra` measures, optionally split into one series per value of `split`.
 */
export interface ChartSummary extends ChartMeasure {
  by: number;
  extra?: ChartMeasure[];
  split?: number;
  /** order of the X-axis values: biggest first (default), A→Z / oldest→newest, or as they appear */
  sort?: 'value' | 'label' | 'none';
}
export type SheetChartType =
  | 'column' | 'stackedColumn' | 'percentColumn' | 'bar' | 'stackedBar' | 'percentBar'
  | 'line' | 'lineMarkers' | 'smoothLine' | 'stackedLine' | 'stepLine' | 'area' | 'stackedArea' | 'percentArea'
  | 'combo' | 'comboArea' | 'pie' | 'donut' | 'halfDonut' | 'polarArea' | 'sunburst' | 'treemap'
  | 'scatter' | 'scatterLines' | 'bubble' | 'radar' | 'filledRadar'
  | 'histogram' | 'pareto' | 'boxWhisker' | 'waterfall' | 'funnel' | 'stock' | 'gauge' | 'kpi' | 'heatmap';

/** An Excel-style chart placed on a sheet, drawn from a cell range. */
export interface SheetChart {
  id: string;
  type: SheetChartType;
  source: { sheetId: string; range: Range };
  title?: string;
  /** alternative text read out by screen readers (Review > Check accessibility) */
  alt?: string;
  /** position and size in unzoomed pixels, relative to cell A1 */
  x: number; y: number; w: number; h: number;
  seriesInRows?: boolean;
  /** the first column (row) holds the X-axis labels even when they are plain numbers (e.g. years or periods) */
  categoriesFirst?: boolean;
  /** group identical values: by = column offset in the range, value = column offset to aggregate (none = count rows) */
  summarize?: ChartSummary;
  /** inserted with nothing picked yet: shows a prompt until fields are chosen in Edit */
  blank?: boolean;
  legend?: 'top' | 'bottom' | 'right' | 'none';
  dataLabels?: boolean;
  trendline?: boolean;
  /** colour theme (index into CHART_PALETTES) */
  palette?: number;
  xTitle?: string;
  yTitle?: string;
  /** hide the value gridlines */
  noGridlines?: boolean;
  /** histogram: number of bins (automatic when unset) */
  bins?: number;
  /** gauge: the maximum (automatic when unset) and an optional target needle */
  max?: number;
  target?: number;
  /** own series colours (pie-like charts: one per category), e.g. kept from an Excel file; the palette fills the rest */
  colors?: string[];
  /** each series with its own cells on the source sheet, as an Excel file defines them (categories in
   *  column B and values in column F, a name typed in): drawn exactly so instead of from the block */
  series?: ChartSeriesRef[];
}

/** One chart series by its cells: values, the category (X) labels and the series name. */
export interface ChartSeriesRef { vals: Range; cats?: Range; name?: string; nameAt?: { r: number; c: number } }

/** One message in a threaded comment. `at` is a JS timestamp. */
export interface CommentReply { id: string; author: string; text: string; at: number; /** people @mentioned in the text */ mentions?: string[] }
/** A comment conversation on a cell: the first reply starts it; resolved threads stay but are greyed out. */
export interface CommentThread { id: string; replies: CommentReply[]; resolved?: boolean; /** the person it is assigned to */ assignee?: string }

export type ValidationRule =
  | { kind: 'list'; source: string }                       // "a,b,c" or "=Sheet1!A1:A9" / "=Table[Col]"
  | { kind: 'whole' | 'decimal' | 'date' | 'time' | 'textLength'; op: 'between' | 'notBetween' | 'eq' | 'neq' | 'gt' | 'lt' | 'gte' | 'lte'; v1: string; v2?: string }
  | { kind: 'custom'; formula: string };                   // formula evaluated for the cell, TRUE = valid

export interface DataValidation {
  id: string;
  range: Range;
  rule: ValidationRule;
  allowBlank: boolean;
  strict: boolean;          // reject invalid input (otherwise warn)
  /** Stop rejects, Warning asks "Continue?", Information just tells (default from `strict`). */
  errorStyle?: 'stop' | 'warning' | 'information';
  inputTitle?: string;
  inputMessage?: string;
  errorTitle?: string;
  errorMessage?: string;
  /** show the input message while the cell is selected (default on) */
  showInput?: boolean;
  /** list rules: show the in-cell dropdown arrow (default on) */
  dropdown?: boolean;
}

export interface NamedRange { name: string; ref: string; comment?: string }  // ref is a formula body, e.g. Sheet1!$A$1:$A$10 or 0.18

export interface Macro {
  id: string;
  name: string;
  code: string;             // JavaScript run with the MeeBI macro API, or Python when lang is "python"
  lang?: 'js' | 'python';
  shortcut?: string;        // e.g. "Ctrl+Shift+M"
  description?: string;
  english?: string;         // plain-English source when the macro was written in English
}

/** An Excel-style table: header row + data rows below, over a span of columns. */
export interface Table {
  id: string;
  name: string;            // used in structured refs: Sales[Revenue]
  /** names the table had before it was renamed, so a request that still uses an old name finds it */
  formerNames?: string[];
  sheetId: string;
  headerRow: number;
  c1: number;
  c2: number;
  endRow: number;          // last data row (inclusive); kept in sync with data
  banded?: boolean;
  color?: string;
  /** found by MeeBI in a plain range of an opened file (the file has no table there): drawn without table
   *  colours and not written into an exported .xlsx as an Excel table, so the file looks as it did */
  detected?: boolean;
  /** loaded from a web link: refreshed on demand or every `every` minutes */
  web?: { url: string; every?: number };
  /** Marked as the date table (made by the calendar builder): its Date column is the key. */
  dateTable?: { column: string; fiscalYearStart: number };
  /** Total row under the data (row endRow + 1): column heading to its total, as in Excel's table Total Row */
  totals?: Record<string, TotalFn>;
  /** Display folders for columns in the field list, by column name ("Address\\Geo") */
  columnFolders?: Record<string, string>;
  /** made by a calculated table (DAX), refreshed from it when asked */
  calcTable?: string;
  /** Summarize by, per column (Power BI's column property): 'none' is Don't summarize */
  summarizeBy?: Record<string, ColumnSummarize>;
  /** Sort by column: a column shown in the order of another one (Month by Month No) */
  sortBy?: Record<string, string>;
  /** Data type picked for a column (Decimal Number, Whole Number, Date...), used when exporting the model */
  columnTypes?: Record<string, ColumnDataType>;
  /** A big table: its rows stay in DuckDB (the sheet holds only a preview) and visuals run there as SQL. */
  big?: BigTableRef;
  /** A report laid out for reading (bands, sections, totals): its figures were laid out plainly in this table, which analysis uses instead. */
  readAs?: string;
  /** Made from a report on another sheet (Auto sheet): that sheet's id. */
  readFrom?: string;
}

export type ColumnSummarize = 'none' | 'sum' | 'average' | 'count' | 'distinctCount' | 'min' | 'max';
export type ColumnDataType = 'decimal' | 'whole' | 'currency' | 'percent' | 'date' | 'datetime' | 'text' | 'bool';

/** A pre-aggregated summary of a big table, grouped by some of its columns (dates at a level). */
export interface AggregationDef {
  id: string;
  tableId: string;
  groupBy: { column: string; dateLevel?: DateLevel }[];
}

export interface BigTableRef {
  view: string;
  fileName: string;
  kind: 'csv' | 'parquet' | 'json';
  rows: number;
  bytes?: number;
  columns: { name: string; type: string }[];
  /** loaded into DuckDB's compressed columnar store (true) or read from the file per query */
  inMemory?: boolean;
  /** rows in the file itself; rows changes as rows are added and deleted */
  fileRows?: number;
  /** changes made to the rows, replayed on DuckDB's copy (engine/bigEdits.ts) */
  edits?: BigEdit[];
  /** formulas typed in the empty rows under the data, such as a total: "rowsBelow:column" → formula */
  below?: Record<string, string>;
}

/** One change to a big table's rows or columns (engine/bigEdits.ts). */
export type BigEdit =
  /** one cell changed; `formula` is kept when a formula was typed (in the row's own [@Column] form when it reads only its row) */
  | { id: string; op: 'set'; rid: number; col: string; type: string; value: Raw; old: Raw; formula?: string }
  | { id: string; op: 'delete'; rids: number[] }
  | { id: string; op: 'deleteWhere'; col: string; type: string; value: Raw; count: number }
  | { id: string; op: 'append'; rid: number; values: Raw[]; cols: string[]; types: string[] }
  /** a new column: empty, worked out by a formula for every row, or one part of another column's text (Text to columns) */
  | { id: string; op: 'addColumn'; name: string; type: string; formula?: string; split?: { col: string; delim: string; part: number } }
  | { id: string; op: 'renameColumn'; from: string; to: string }
  | { id: string; op: 'dropColumn'; name: string }
  /** a clean-up of every value in a text column (fill down works on any column, in row order) */
  | { id: string; op: 'transform'; col: string; type: string; fn: BigTextFn }
  /** a piece of text replaced inside every value of a column */
  | { id: string; op: 'replace'; col: string; type: string; find: string; to: string; matchCase?: boolean; whole?: boolean; regex?: boolean }
  /** a column changed to numbers, dates or text (values that don't convert become blank) */
  | { id: string; op: 'retype'; col: string; from: string; to: string; order?: 'dmy' | 'mdy' | 'ymd' }
  /** rows that repeat an earlier row in every column (or in the key columns) removed */
  | { id: string; op: 'dedupe'; count: number; keys?: string[] }
  /** rows with every column blank removed */
  | { id: string; op: 'dropBlankRows'; count: number }
  /** several cells changed at once: a paste, a fill, or clearing a block */
  | { id: string; op: 'cells'; cells: BigCellChange[] }
  /** several rows added at the end at once (a paste past the last row) */
  | { id: string; op: 'appendRows'; rids: number[]; rows: Raw[][]; cols: string[]; types: string[] }
  /** every value of a column set to one value (filling or clearing a whole column), or worked out by a row formula for every row */
  | { id: string; op: 'fillColumn'; col: string; type: string; value: Raw; formula?: string }
  /** Flash Fill: the blanks of a text column filled by a pattern learnt from the examples typed in it */
  | { id: string; op: 'flashFill'; col: string; type: string; pieces: BigFlashPiece[] };

/** One part of a Flash Fill pattern: fixed text, or a word of another column (from the start or the end). */
export type BigFlashPiece =
  | { kind: 'lit'; text: string }
  | { kind: 'word'; col: string; idx: number; fromEnd: boolean; mode: 'same' | 'upper' | 'lower' | 'proper'; initial: boolean; rest?: boolean };

/** One cell of a block change; `formula` as on a 'set' step. */
export interface BigCellChange { rid: number; col: string; type: string; value: Raw; old: Raw; formula?: string }

export type BigTextFn = 'trim' | 'clean' | 'upper' | 'lower' | 'proper' | 'fillDown';


/** What a table's Total Row shows under a column (Excel's choices). */
export type TotalFn = 'sum' | 'average' | 'count' | 'countNums' | 'min' | 'max' | 'stdDev' | 'var' | 'none';

export interface Relationship {
  id: string;
  fromTable: string;       // many side (fact), table id
  fromColumn: string;
  toTable: string;         // one side (dimension), table id
  toColumn: string;
  active: boolean;
  /** 'both': the many side filters the one side too (bidirectional). Default single. */
  crossFilter?: 'single' | 'both';
  /** Default many to one. One to one relationships filter both ways. */
  cardinality?: RelCardinality;
}

export type RelCardinality = 'manyToOne' | 'oneToOne' | 'manyToMany';

export interface Measure {
  id: string;
  name: string;
  tableId: string;         // home table (for organisation only)
  formula: string;         // e.g. SUM(Sales[Revenue]) / SUM(Sales[Units])
  format?: string;
  /** Display folder, nested with backslashes like Power BI: "Financials\\Margins". */
  folder?: string;
  description?: string;
}

/**
 * A calculation group: items such as YoY % or YTD that apply to any measure
 * through SELECTEDMEASURE(), so the formula is written once.
 */
export interface CalcGroup {
  id: string;
  name: string;            // used like a table: CALCULATE([Sales], 'Time Calcs'[Name] = "YTD")
  column?: string;         // the item column name, "Name" by default
  precedence?: number;
  items: CalcItem[];
}

export interface CalcItem {
  id: string;
  name: string;
  formula: string;         // e.g. CALCULATE(SELECTEDMEASURE(), DATESYTD(Calendar[Date]))
  format?: string;         // overrides the measure's format, e.g. 0.0% for YoY %
}

// ── Reports ────────────────────────────────────────────────────────────────

export type Agg = 'sum' | 'avg' | 'count' | 'countDistinct' | 'min' | 'max' | 'median' | 'stdev' | 'var' | 'first' | 'last' | 'none';
export type DateLevel = 'year' | 'quarter' | 'month' | 'yearMonth' | 'day' | 'weekday';

export interface FieldRef {
  table?: string;          // table id (column field)
  column?: string;
  measure?: string;        // measure id
  agg?: Agg;               // for column fields used as values
  dateLevel?: DateLevel;   // for date columns used as categories
  label?: string;          // display override
  calcItem?: string;       // calculation item id applied to a measure (calculation groups)
  hier?: string;           // the hierarchy this category came from (drill down through its levels)
  param?: string;          // a field parameter: the field picked in it is used here
  showAs?: PivotShowAs;    // pivot values: Show Values As (% of total, difference, running total, rank)
  calc?: TableCalc;        // report visual values: a table calculation worked out from the rows shown
}

/** A table calculation on a visual's value (Tableau's quick table calculations). See tableCalc.ts. */
export type TableCalcKind = 'runningTotal' | 'pctTotal' | 'pctRunningTotal' | 'difference' | 'pctDifference' | 'rank' | 'movingAvg';
export interface TableCalc { kind: TableCalcKind; /** moving average: how many rows, this one included (default 3) */ n?: number }

/** Excel's Show Values As for a pivot value field. */
export type ShowAsKind = 'pctGrand' | 'pctCol' | 'pctRow' | 'pctParentRow' | 'pctParentCol' | 'pctParent' | 'difference' | 'pctDifference' | 'runningTotal' | 'rank';
export interface PivotShowAs {
  kind: ShowAsKind;
  /** base field for % of parent, difference, running total and rank: a row or column field, as "column|dateLevel" */
  base?: string;
  /** base item for difference: '(previous)', '(next)' or an item key */
  item?: string;
}

export type VisualType =
  | 'card' | 'multiCard' | 'bar' | 'column' | 'stackedBar' | 'stackedColumn' | 'percentColumn'
  | 'line' | 'area' | 'combo' | 'pie' | 'donut' | 'scatter' | 'waterfall' | 'funnel' | 'gauge'
  | 'table' | 'matrix' | 'slicer' | 'text' | 'treemap' | 'narrative' | 'kpi' | 'decomposition'
  | 'filledMap' | 'map' | 'sankey' | 'gantt' | 'boxPlot' | 'histogram' | 'heatmap' | 'bullet' | 'radar' | 'ribbon' | 'keyInfluencers' | 'qa' | 'button' | 'python' | 'rScript'
  | 'percentBar' | 'stackedArea' | 'percentArea' | 'comboStacked' | 'goals' | 'image' | 'shape'
  // MeeVisuals
  | 'dial' | 'wordCloud' | 'tornado' | 'sunburst' | 'chord' | 'candlestick' | 'calendar' | 'pareto' | 'controlChart'
  | 'dumbbell' | 'lollipop' | 'radialBar' | 'waffle' | 'liquid' | 'marimekko' | 'slope' | 'bubbles' | 'bump'
  | 'stream' | 'rose' | 'icicle' | 'parallel' | 'quadrant' | 'beeswarm'
  // drawn by an installed plug-in (format.plugin names which one)
  | 'plugin';

/** What a button does when it is clicked (Ctrl+click while editing the report). */
export interface ButtonAction {
  kind: 'page' | 'bookmark' | 'clearSlicers' | 'back' | 'url';
  target?: string;         // page id, bookmark id or web address
}

export interface VisualFilter {
  field: FieldRef;
  values?: string[];                  // keep these category keys
  op?: CondOp; value?: string; value2?: string;
  group?: boolean;                    // set by the visual's own rows and columns (ALLSELECTED removes only these)
  slicer?: boolean;                   // set by a slicer on a sheet (a PivotTable shows it on the slicer, not as a report filter)
  axis?: boolean;                     // hides items of a PivotTable row or column field (Excel's Row Labels filter), not a report filter
  /** Top N filter: keep the N (or the bottom N) values of the field ranked by another field or measure */
  topN?: { n: number; by: FieldRef; bottom?: boolean };
  /** advanced filtering: a second condition, joined with And (or Or) */
  and?: { op: CondOp; value?: string; value2?: string; or?: boolean };
  /** relative date filtering: the last, this or next N days, weeks, months or years */
  rel?: { when: 'last' | 'this' | 'next'; n: number; unit: 'day' | 'week' | 'month' | 'year'; anchor?: 'today' | 'data' };
}

export interface Visual {
  id: string;
  type: VisualType;
  title?: string;
  layout: { x: number; y: number; w: number; h: number };
  category: FieldRef[];     // axis / rows / slicer field
  series?: FieldRef;        // legend / matrix columns
  values: FieldRef[];       // measures / aggregated columns
  secondary?: FieldRef[];   // combo line values, gauge target, scatter y, KPI target
  size?: FieldRef;          // scatter and map: bubble size
  tooltips?: FieldRef[];    // extra values shown when hovering a data point
  multiples?: FieldRef;     // small multiples: one small chart per value of this field
  play?: FieldRef;          // play axis: the chart steps through this field's values one at a time
  filters: VisualFilter[];
  hidden?: boolean;         // hidden in the selection pane: not drawn when viewing the report
  locked?: boolean;         // locked in position: cannot be dragged or resized on canvas
  sort?: { by: 'category' | 'value'; dir: 'asc' | 'desc' };
  topN?: number;
  format: {
    showLabels?: boolean;
    showLegend?: boolean;
    color?: string;
    palette?: string[];
    numberFormat?: string;
    text?: string;          // text box content
    fontSize?: number;
    slicerStyle?: 'list' | 'dropdown' | 'buttons' | 'horizontal' | 'between' | 'relative';
    relative?: { when: 'last' | 'this' | 'next'; n: number; unit: 'day' | 'week' | 'month' | 'year'; anchor?: 'today' | 'data' }; // relative date slicer
    shape?: ShapeKind;      // shape visual
    fill?: string;          // shape visual: fill colour
    lineColor?: string;     // shape visual: outline colour
    lineWidth?: number;     // shape visual: outline width
    imageUrl?: string;      // image visual: a web address or an uploaded picture (data URL)
    imageFit?: 'contain' | 'cover' | 'fill' | 'none'; // image visual: how it fills the box
    singleSelect?: boolean; // slicers: one item at a time
    allPages?: boolean;     // slicers: the selection filters every page of the report, not only this one
    target?: number;        // gauge max
    trend?: boolean;        // linear trend line
    errorBars?: { kind: 'percent' | 'value' | 'stddev'; amount?: number }; // analytics: a range above and below each bar or point
    ratioLine?: boolean;    // scatter: the line through zero at the overall y / x ratio
    symmetry?: boolean;     // scatter: shade where y is above x and where it is below
    logX?: boolean;         // scatter: logarithmic x axis
    logY?: boolean;         // scatter: logarithmic y axis
    forecast?: number;      // periods to forecast along the trend
    /** no axis field: each value is a point on the axis (Opening, Drawals, Repayments… for a bridge, or Q1…Q4 columns of one figure) */
    valuesAxis?: boolean;
    /** with valuesAxis: the values are periods × series, period by period ([Q1 In, Q1 Out, Q2 In, Q2 Out…]) */
    valueGrid?: { periods: string[]; series: string[] };
    /** narrative: the table whose data it describes (each page tells its own story); the main table when unset */
    narrativeTable?: string;
    anomalies?: { sensitivity?: number }; // analytics: mark points outside the expected range (line and area charts)
    colorScale?: boolean;   // table/matrix background scale
    diverging?: boolean;    // colours split at zero: red below, green above (filled map, matrix, table)
    bubbleScale?: number;   // map and scatter: bubble size, 25 to 300 percent
    categoryLabels?: boolean; // map: the place name beside each bubble
    cfColumns?: Record<string, 'scale' | 'diverging' | 'bars'>; // table/matrix: conditional formatting per value column (by its label)
    dataBars?: boolean;     // table/matrix bars behind the numbers
    sparkline?: { value: FieldRef; date: FieldRef; level?: 'year' | 'quarter' | 'yearMonth'; kind?: 'line' | 'column' }; // table: a small trend chart in each row
    stepped?: boolean;      // matrix: stepped (indented) rows; false shows one column per row field
    subtotals?: boolean;    // matrix: subtotals on parent rows (default on)
    interactions?: 'filter' | 'highlight' | 'none';   // how this visual reacts when another visual is clicked
    syncGroup?: string;     // slicers: slicers in the same group share their selection across pages
    tooltipPage?: string;   // report page shown as the hover tooltip
    multiplesCols?: number; // small multiples: charts per row (automatic when empty)
    lowerIsBetter?: boolean;// KPI: a value below target is good (costs, returns, days)
    subKpis?: Array<{ id: string; title: string; field?: FieldRef; targetField?: FieldRef; lowerIsBetter?: boolean }>; // KPI: sub-metric subsections (e.g. Profit / Cash)
    treePath?: { dim: number; key?: string }[];  // decomposition tree: the expanded path
    refLines?: { kind: 'constant' | 'average' | 'median' | 'percentile' | 'min' | 'max'; value?: number; pct?: number; label?: string; color?: string; axis?: 'x' | 'y' }[]; // analytics: reference lines
    band?: boolean;         // analytics: confidence band around the forecast
    clusters?: number | 'auto'; // analytics: k-means clusters on a scatter chart
    bins?: number;          // histogram: number of bins (automatic when empty)
    question?: string;      // Q&A visual: the question asked
    positive?: string;      // key influencers: the value whose share is analysed, for a text column
    action?: ButtonAction;  // buttons: what a click does
    pointUrl?: string;      // charts: a web address opened from a data point's menu, e.g. https://example.com/?q={value}
    icon?: 'none' | 'left' | 'right' | 'home' | 'bookmark' | 'clear' | 'link' | 'info';  // buttons: the icon beside the text
    navigator?: boolean;    // buttons: a page navigator, one button per page shown when presenting
    script?: string;        // Python (or R) visual: the script that draws it from `dataset`
    plugin?: string;        // plug-in visual: "plugin-id/visual-id"
    varyColors?: boolean;   // charts: multi-color mode (vary colors across data points/categories like Excel & PowerBI)
    customColors?: Record<string, string>; // charts: per-category custom color overrides (label -> hex color)
    shadow?: 'none' | 'soft' | 'medium' | 'strong'; // visual container: drop shadow
    borderRadius?: number;  // visual container: corner border radius in pixels
    displayUnits?: 'auto' | 'none' | 'thousands' | 'millions' | 'billions' | 'trillions'; // Card / KPI / charts: compact display unit format
    slicerSearch?: boolean; // slicers: live search input to filter values
    slicerSelectAll?: boolean; // slicers: show "Select all" toggle
  };
}

export interface ReportPage {
  id: string;
  name: string;
  visuals: Visual[];
  filters: VisualFilter[];  // page-level filters
  drillThrough?: FieldRef[];  // this page is a drill-through target for these fields
  tooltip?: boolean;          // this page is a tooltip page (shown when hovering other visuals)
  hidden?: boolean;           // hidden while presenting
  /** phone layout: the visuals shown on a phone, top to bottom, each with its height in pixels */
  mobile?: MobileSlot[];
  /** page size, page background and wallpaper (Power BI's canvas settings) */
  canvas?: PageCanvas;
}

export type PageSize = 'dynamic' | '16:9' | '4:3' | 'letter' | 'custom';
export interface PageCanvas {
  size?: PageSize;
  width?: number;           // custom size, pixels
  height?: number;
  align?: 'top' | 'middle';
  /** page background: colour, image (data URL), how the image fits, transparency 0 to 100 */
  color?: string;
  image?: string;
  fit?: 'normal' | 'fit' | 'fill';
  transparency?: number;
  /** wallpaper: the area around the page */
  wallpaper?: string;
  wallpaperImage?: string;
  wallpaperTransparency?: number;
}

/** Colours of a report. Same shape as the useful part of a Power BI theme file. */
/** One visual placed on the phone canvas of a page. */
export interface MobileSlot { visualId: string; h: number }

export interface ReportTheme {
  name: string;
  dataColors: string[];
  background: string;   // canvas behind the visuals
  card: string;         // visual background
  foreground: string;   // titles and numbers
  muted: string;        // axis labels and secondary text
  grid: string;         // gridlines
  border: string;       // visual borders
  accent: string;       // selections, slicer buttons
  good: string;         // KPI on target
  bad: string;          // KPI off target
  dark?: boolean;
}

export interface Report {
  id: string;
  name: string;
  pages: ReportPage[];
  theme?: ReportTheme;
  kioskSeconds?: number;      // kiosk mode: seconds on each page before moving to the next
  filters?: VisualFilter[];   // report-level filters: they apply to every page
  bookmarks?: Bookmark[];
}

/**
 * A saved view of a report: the page, the slicer selections and visual filters on it (and on
 * report-wide slicers), its page filters, which visuals are hidden and any selected data point.
 */
export interface Bookmark {
  id: string;
  name: string;
  pageId: string;
  filters: Record<string, VisualFilter[]>;   // by visual id
  pageFilters: VisualFilter[];
  hidden: string[];                          // visual ids hidden on the page
  selection?: { visualId: string; filters: { field: FieldRef; values: string[] }[] };
  /** report-level filters when the bookmark was made */
  reportFilters?: VisualFilter[];
  /** field parameters used on the page: the field each one showed, by parameter id */
  params?: Record<string, number>;
}

export interface PivotDef {
  id: string;
  name: string;
  tableId: string;
  rows: FieldRef[];
  cols: FieldRef[];
  values: FieldRef[];
  filters: VisualFilter[];
  showRowTotals: boolean;
  showColTotals: boolean;
  showSubtotals: boolean;
  valueDisplay?: 'raw' | 'pctGrand' | 'pctRow' | 'pctCol';
  /** Excel-style PivotTable drawn into a sheet: the top-left cell of the report (filters first) */
  place?: { sheetId: string; r: number; c: number };
  /** the cells it filled when it was last drawn (on place.sheetId) */
  out?: Range;
  /** Compact (one indented row-label column), Outline or Tabular form */
  layout?: 'compact' | 'outline' | 'tabular';
  /** row groups that are collapsed, as their key paths (keys joined by U+0001) */
  collapsed?: string[];
}

export interface WorkbookSettings {
  dateOrder: 'dmy' | 'mdy' | 'ymd';
  currency: string;         // e.g. "₹", "$"
  currencyCode?: string;    // ISO code of the default currency, e.g. "INR"
  locale: string;
  /** month the fiscal year starts, 1 to 12 (default 1); 4 means April to March. FY2026 is the year ending in 2026 */
  fiscalYearStart?: number;
  /** iterative calculation for circular models (e.g. interest on average debt) */
  calc?: { iterate: boolean; maxIterations: number; maxChange: number };
  /** Excel's Custom Lists: dragging the fill handle from one item continues the list (North, South, East, West…) */
  customLists?: string[][];
}

/** A named set of input values (Scenario Manager): Base, Bull, Bear… */
export interface Scenario {
  id: string;
  name: string;
  sheetId: string;
  /** the input cells and the value each takes in this scenario */
  cells: { r: number; c: number; v: Scalar }[];
  comment?: string;
}

/** Exchange rates saved with the workbook; downloaded only when the person asks. */
export interface FxRates {
  base: string;                       // e.g. "USD"
  rates: Record<string, number>;      // units of each currency per 1 base
  at: string;                         // ISO time they were downloaded or typed
  source: string;                     // where they came from ("open.er-api.com", "manual")
}

/** A script saved in the Code studio. */
export interface CodeScript {
  id: string;
  name: string;
  lang: 'dax' | 'm' | 'sql' | 'python';
  code: string;
  /** the English it was written from, if any */
  prompt?: string;
  updated: number;
}

export interface Workbook {
  id: string;
  name: string;
  sheets: Sheet[];
  tables: Table[];
  relationships: Relationship[];
  measures: Measure[];
  calcGroups?: CalcGroup[];
  /** Positions of table cards on the model diagram, by table id. */
  modelLayout?: Record<string, { x: number; y: number }>;
  reports: Report[];
  pivots: PivotDef[];
  settings: WorkbookSettings;
  names?: NamedRange[];
  macros?: Macro[];
  /** Code studio: DAX, Power Query M, SQL and Python scripts saved by name (see engine/code) */
  codeScripts?: CodeScript[];
  recipes?: Record<string, RecipeStep[]>;   // table id → recorded data-prep steps (replayed on refresh)
  queries?: SavedQuery[];                   // Get data: sources + applied steps, loaded into tables (refreshed only when asked)
  alerts?: DataAlert[];
  fx?: FxRates;
  /** the VBA project of an opened .xlsm (base64), written back when exporting as .xlsm */
  vbaProject?: string;
  /** Scenario Manager: named sets of input values */
  scenarios?: Scenario[];
  /** Summary tables for big tables: used instead of the full table when a visual's grain allows. */
  aggregations?: AggregationDef[];
  /** Data model extras like Power BI: drill hierarchies, row-level security roles, field parameters, perspectives, calculated tables */
  hierarchies?: Hierarchy[];
  roles?: Role[];
  fieldParams?: FieldParameter[];
  perspectives?: Perspective[];
  calcTables?: CalcTable[];
  /** Automations: a trigger (open, a cell change, a refresh, a button, a timer) and the steps it runs */
  automations?: Automation[];
  /** Watch Window: cells whose values are kept in view while working elsewhere */
  watches?: { sheetId: string; r: number; c: number }[];
  /** Review > Protect Workbook */
  protection?: WorkbookProtection;
  /** Paginated reports: printable multi-page tables and matrices (see engine/paginated.ts) */
  paginatedReports?: import('./paginated').PaginatedSpec[];
  /** Custom multi-sheet cross-table formulas (exportable/importable as .tank files, encrypted when a password is given) */
  customFormulas?: CustomFormula[];
  /** What each imported file kept: one compatibility report per import (newest last) */
  importReports?: import('../io/compat').CompatReport[];
  /** Business definitions: grain, keys, units, dates, blanks, aggregation rules, metrics and vocabulary (see engine/definitions) */
  definitions?: import('./definitions/types').BusinessDefinitions;
  version: number;          // file format version
}

/** One recorded data-preparation step for a table. */
export type RecipeStep =
  | { kind: 'transform'; column: string; op: 'trim' | 'upper' | 'lower' | 'proper' | 'toNumber' | 'toDate' | 'toText' | 'fillDown' | 'replace' | 'clean'; arg?: { find?: string; replace?: string } }
  | { kind: 'unify'; column: string; map: Record<string, string>; auto?: boolean }   // auto: also unify new variants (most common spelling wins)
  | { kind: 'calc'; name: string; formula: string }
  | { kind: 'dedupe' }
  | { kind: 'dropBlankRows' };

/** A data alert: notify when a number crosses a threshold. */
export interface DataAlert {
  id: string;
  name: string;
  field: FieldRef;          // measure or aggregated column
  op: 'gt' | 'lt' | 'gte' | 'lte' | 'changeUp' | 'changeDown';
  value: number;            // threshold (or % for change ops, e.g. 10 = 10%)
  enabled: boolean;
}

export const FILE_FORMAT = 'MEEBI_WORKBOOK';
export const FILE_VERSION = 2;

/** A drill path through columns of one table, e.g. Category, Subcategory, Product. */
export interface Hierarchy { id: string; name: string; tableId: string; levels: string[] }

/** A row-level security role: a DAX true/false filter per table, by table id. */
export interface Role { id: string; name: string; filters: Record<string, string>; members?: string[] }

/** A field parameter: a list of fields a viewer picks from; visuals using it show the picked one. */
export interface FieldParameter { id: string; name: string; fields: FieldRef[]; pick?: number }

/** A perspective: the part of the model a group of people needs (empty lists mean all). */
export interface Perspective { id: string; name: string; tables: string[]; measures: string[] }

/** A table worked out by a DAX table expression, written to its own sheet. */
export interface CalcTable { id: string; name: string; dax: string }

export type AutomationTrigger =
  | { kind: 'open' }
  | { kind: 'change'; sheet: string; column?: string; range?: string; op?: CondOp; value?: string }
  | { kind: 'refresh'; queries?: string[] }
  | { kind: 'button'; sheet: string; label: string }
  | { kind: 'timer'; minutes: number };

export type AutomationAction =
  | { kind: 'macro'; macro: string }
  | { kind: 'refresh'; queries: string[] }
  | { kind: 'copyRow'; to: string; move?: boolean }
  | { kind: 'copyRows'; from?: string; to: string; where?: { column: string; op: CondOp; value: string } }
  | { kind: 'setValue'; column?: string; cell?: string; sheet?: string; value: string }
  | { kind: 'notify'; message: string }
  | { kind: 'export'; format: 'pdf' | 'xlsx' | 'csv'; folder?: string }
  | { kind: 'steps'; english: string };

export interface Automation {
  id: string;
  name: string;
  enabled: boolean;
  trigger: AutomationTrigger;
  actions: AutomationAction[];
  /** the sentence it was made from, when made in plain English */
  english?: string;
  lastRun?: number;
  lastResult?: string;
}

// ── Custom Cross-Sheet Formulas ──────────────────────────────────────────

export type CustomFormulaFn =
  | 'add'
  | 'subtract'
  | 'multiply'
  | 'divide'
  | 'sum'
  | 'avg'
  | 'min'
  | 'max'
  | 'ratio'
  | 'pct'
  | 'diffPct'
  | 'colSumRatio'
  | 'colSumAdd'
  | 'colSumSubtract'
  | 'delete'
  | 'custom';

export interface CustomFormulaParam {
  sheetOrTable: string;
  column: string;
  /** 'R' for full data row, 'SUM' for sum of entire column, 'AVG', 'MIN', 'MAX', or range e.g. 'A1:A17', or cell list e.g. 'A1, A7, A10' */
  selection: string;
}

export interface CustomFormula {
  id: string;
  name: string;               // e.g. "MyRoI"
  fn: CustomFormulaFn;        // dropdown operation: divide, add, sum, delete, etc.
  rawExpression: string;      // e.g. "=MyROI({sheet1[Cash], R}, {sheet2[Debt], R})"
  params: CustomFormulaParam[];
  targetTableId?: string;     // target table for resulting column
  outputColumn?: string;      // name of the output calculated column
  placement?: 'single' | 'broadcast';
  description?: string;
  createdAt?: string;
}

