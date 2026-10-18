import { colToLetters } from '../../engine/address';
import type { Sheet, Table } from '../../engine/types';

export interface StatusBarWidgetDef {
  id: string;
  label: string;
  shortLabel: string;
  defaultActive: boolean;
  fnName: string;
  bigFn: string;
  description: string;
  requiresNumbers?: boolean;
}

export const STATUS_BAR_WIDGETS: StatusBarWidgetDef[] = [
  {
    id: 'average',
    label: 'Average',
    shortLabel: 'Avg',
    defaultActive: true,
    fnName: 'AVERAGE',
    bigFn: 'AvgAllC',
    description: 'Calculates the arithmetic mean of selected numbers',
    requiresNumbers: true,
  },
  {
    id: 'count',
    label: 'Count',
    shortLabel: 'Count',
    defaultActive: true,
    fnName: 'COUNTA',
    bigFn: 'CountAllC',
    description: 'Counts the number of non-empty cells in the selection',
  },
  {
    id: 'countNumbers',
    label: 'Numerical Count',
    shortLabel: 'Nums',
    defaultActive: false,
    fnName: 'COUNT',
    bigFn: 'CountNumsAllC',
    description: 'Counts only the cells that contain numeric values',
    requiresNumbers: true,
  },
  {
    id: 'countBlank',
    label: 'Blank Count',
    shortLabel: 'Blanks',
    defaultActive: false,
    fnName: 'COUNTBLANK',
    bigFn: 'CountBlankAllC',
    description: 'Counts empty or blank cells within the selected range',
  },
  {
    id: 'sum',
    label: 'Sum',
    shortLabel: 'Sum',
    defaultActive: true,
    fnName: 'SUM',
    bigFn: 'SumAllC',
    description: 'Calculates the total sum of selected numbers',
    requiresNumbers: true,
  },
  {
    id: 'min',
    label: 'Min',
    shortLabel: 'Min',
    defaultActive: true,
    fnName: 'MIN',
    bigFn: 'MinAllC',
    description: 'Finds the lowest/minimum numerical value',
    requiresNumbers: true,
  },
  {
    id: 'max',
    label: 'Max',
    shortLabel: 'Max',
    defaultActive: true,
    fnName: 'MAX',
    bigFn: 'MaxAllC',
    description: 'Finds the highest/maximum numerical value',
    requiresNumbers: true,
  },
  {
    id: 'median',
    label: 'Median',
    shortLabel: 'Median',
    defaultActive: false,
    fnName: 'MEDIAN',
    bigFn: 'MedianAllC',
    description: 'The middle value in a distribution of numbers',
    requiresNumbers: true,
  },
  {
    id: 'distinct',
    label: 'Distinct Count',
    shortLabel: 'Distinct',
    defaultActive: false,
    fnName: 'DISTINCTCOUNT',
    bigFn: 'DistinctCountAllC',
    description: 'Counts the number of unique or distinct values',
  },
  {
    id: 'stdev',
    label: 'Standard Deviation',
    shortLabel: 'StdDev',
    defaultActive: false,
    fnName: 'STDEV',
    bigFn: 'StDevAllC',
    description: 'Measures dispersion or variation from the average',
    requiresNumbers: true,
  },
  {
    id: 'variance',
    label: 'Variance',
    shortLabel: 'Var',
    defaultActive: false,
    fnName: 'VAR',
    bigFn: 'VarAllC',
    description: 'Calculates the variance of numbers from the mean',
    requiresNumbers: true,
  },
  {
    id: 'range',
    label: 'Range (Max - Min)',
    shortLabel: 'Spread',
    defaultActive: false,
    fnName: 'MAXMIN_DIFF',
    bigFn: 'RangeAllC',
    description: 'The numerical difference between the maximum and minimum',
    requiresNumbers: true,
  },
  {
    id: 'first',
    label: 'First Value',
    shortLabel: 'First',
    defaultActive: false,
    fnName: 'FIRST',
    bigFn: 'FirstAllC',
    description: 'The first cell value in the selection',
  },
  {
    id: 'last',
    label: 'Last Value',
    shortLabel: 'Last',
    defaultActive: false,
    fnName: 'LAST',
    bigFn: 'LastAllC',
    description: 'The last cell value in the selection',
  },
];

export const DEFAULT_WIDGET_IDS = ['average', 'count', 'sum', 'min', 'max'];

const STORAGE_KEY = 'meebi:statusbar:widgets';

export function getStoredWidgetIds(): string[] {
  try {
    const raw = localStorage.getItem(STORAGE_KEY);
    if (raw) {
      const parsed = JSON.parse(raw);
      if (Array.isArray(parsed) && parsed.length > 0) {
        return parsed.filter(id => STATUS_BAR_WIDGETS.some(w => w.id === id));
      }
    }
  } catch {
    // fallback to defaults
  }
  return [...DEFAULT_WIDGET_IDS];
}

export function setStoredWidgetIds(ids: string[]): void {
  try {
    localStorage.setItem(STORAGE_KEY, JSON.stringify(ids));
  } catch {
    // ignore
  }
}

export interface ComputedStatValues {
  count: number;
  nums: number;
  sum: number;
  average: number | null;
  min: number | null;
  max: number | null;
  median: number | null;
  distinct: number;
  countNumbers: number;
  countBlank: number;
  stdev: number | null;
  variance: number | null;
  range: number | null;
  first: string | number | boolean | null;
  last: string | number | boolean | null;
  nf?: string;
}

export function computeSelectionStats(
  numArr: number[],
  valArr: (string | number | boolean)[],
  totalBoundingCells: number,
  nf?: string,
  /** the widgets shown; the costly ones (median, distinct) are skipped when not shown */
  need?: ReadonlySet<string>
): ComputedStatValues {
  const nums = numArr.length;
  const count = valArr.length;
  const countNumbers = nums;
  const countBlank = Math.max(0, totalBoundingCells - count);
  const distinct = !need || need.has('distinct') ? new Set(valArr).size : 0;

  let sum = 0;
  let min = Infinity;
  let max = -Infinity;

  for (let i = 0; i < nums; i++) {
    const n = numArr[i];
    sum += n;
    if (n < min) min = n;
    if (n > max) max = n;
  }

  const average = nums > 0 ? sum / nums : null;
  const safeMin = min !== Infinity ? min : null;
  const safeMax = max !== -Infinity ? max : null;
  const spread = safeMin !== null && safeMax !== null ? safeMax - safeMin : null;

  // Median
  let median: number | null = null;
  if (nums > 0 && (!need || need.has('median'))) {
    const sorted = Float64Array.from(numArr).sort();
    const mid = Math.floor(sorted.length / 2);
    median = sorted.length % 2 !== 0 ? sorted[mid] : (sorted[mid - 1] + sorted[mid]) / 2;
  }

  // StdDev & Variance
  let variance: number | null = null;
  let stdev: number | null = null;
  if (nums > 1 && average !== null) {
    let sqDiffSum = 0;
    for (let i = 0; i < nums; i++) {
      const d = numArr[i] - average;
      sqDiffSum += d * d;
    }
    variance = sqDiffSum / (nums - 1);
    stdev = Math.sqrt(variance);
  }

  return {
    count,
    nums,
    sum,
    average,
    min: safeMin,
    max: safeMax,
    median,
    distinct,
    countNumbers,
    countBlank,
    stdev,
    variance,
    range: spread,
    first: valArr.length > 0 ? valArr[0] : null,
    last: valArr.length > 0 ? valArr[valArr.length - 1] : null,
    nf,
  };
}

export interface SelectionScopeInfo {
  type: 'column' | 'row' | 'range' | 'cell';
  description: string;
  refA1: string;
  isEntireColumn: boolean;
  isEntireRow: boolean;
  colName?: string;
  colLetter?: string;
  rowNumber?: number;
  sheetName: string;
  tableName?: string;
}

export function detectSelectionScope(
  sel: { anchor: { r: number; c: number }; focus: { r: number; c: number } },
  sheet: Sheet,
  table?: Table
): SelectionScopeInfo {
  const r1 = Math.min(sel.anchor.r, sel.focus.r);
  const r2 = Math.max(sel.anchor.r, sel.focus.r);
  const c1 = Math.min(sel.anchor.c, sel.focus.c);
  const c2 = Math.max(sel.anchor.c, sel.focus.c);

  const isAllRows = r1 === 0 && (r2 >= 1_000_000 || (r2 >= (sheet.rows.length - 1) && r2 > 100));
  const isAllCols = c1 === 0 && (c2 >= (sheet.colCount ?? 26) - 1 || c2 >= 16_000);

  const colLetter1 = colToLetters(c1);
  const colLetter2 = colToLetters(c2);

  // If table column
  if (table && table.big?.columns) {
    const tableC1 = table.c1 ?? 0;
    const colIdx = c1 - tableC1;
    const colDef = table.big.columns[colIdx];
    if (colDef && isAllRows) {
      return {
        type: 'column',
        description: `Entire Column [${colDef.name}] (${table.name})`,
        refA1: `${colLetter1}:${colLetter1}`,
        isEntireColumn: true,
        isEntireRow: false,
        colName: colDef.name,
        colLetter: colLetter1,
        sheetName: sheet.name,
        tableName: table.name,
      };
    }
  }

  if (isAllRows && c1 === c2) {
    return {
      type: 'column',
      description: `Entire Column ${colLetter1}:${colLetter1}`,
      refA1: `${colLetter1}:${colLetter1}`,
      isEntireColumn: true,
      isEntireRow: false,
      colLetter: colLetter1,
      sheetName: sheet.name,
      tableName: table?.name,
    };
  }

  if (isAllRows && c1 < c2) {
    return {
      type: 'column',
      description: `Columns ${colLetter1}:${colLetter2}`,
      refA1: `${colLetter1}:${colLetter2}`,
      isEntireColumn: true,
      isEntireRow: false,
      colLetter: `${colLetter1}:${colLetter2}`,
      sheetName: sheet.name,
      tableName: table?.name,
    };
  }

  if (isAllCols && r1 === r2) {
    const rowNum = r1 + 1;
    return {
      type: 'row',
      description: `Entire Row ${rowNum}:${rowNum}`,
      refA1: `${rowNum}:${rowNum}`,
      isEntireColumn: false,
      isEntireRow: true,
      rowNumber: rowNum,
      sheetName: sheet.name,
      tableName: table?.name,
    };
  }

  if (r1 === r2 && c1 === c2) {
    const cellA1 = `${colLetter1}${r1 + 1}`;
    return {
      type: 'cell',
      description: `Single Cell ${cellA1}`,
      refA1: cellA1,
      isEntireColumn: false,
      isEntireRow: false,
      sheetName: sheet.name,
      tableName: table?.name,
    };
  }

  const rangeA1 = `${colLetter1}${r1 + 1}:${colLetter2}${r2 + 1}`;
  return {
    type: 'range',
    description: `Range ${rangeA1}`,
    refA1: rangeA1,
    isEntireColumn: false,
    isEntireRow: false,
    sheetName: sheet.name,
    tableName: table?.name,
  };
}

export function buildDynamicFormula(
  widget: StatusBarWidgetDef,
  scope: SelectionScopeInfo
): { formula: string; defaultName: string } {
  const cleanSheet = /^[A-Za-z0-9_]+$/.test(scope.sheetName) ? scope.sheetName : `'${scope.sheetName.replace(/'/g, "''")}'`;

  // Case 1: DuckDB Table with Entire Column
  if (scope.tableName && scope.colName && scope.isEntireColumn) {
    const colRef = `{${scope.tableName}[${scope.colName}]}`;
    let formula = '';
    switch (widget.id) {
      case 'sum': formula = `SumAllC(${colRef})`; break;
      case 'average': formula = `AvgAllC(${colRef})`; break;
      case 'min': formula = `MinAllC(${colRef})`; break;
      case 'max': formula = `MaxAllC(${colRef})`; break;
      case 'count': formula = `CountAllC(${colRef})`; break;
      case 'distinct': formula = `DistinctCountAllC(${colRef})`; break;
      case 'median': formula = `MedianAllC(${colRef})`; break;
      default: formula = `${widget.fnName}(${colRef})`; break;
    }
    const cleanColName = scope.colName.replace(/[^A-Za-z0-9_]/g, '_');
    const defaultName = `${scope.tableName}_${cleanColName}_${widget.shortLabel}`;
    return { formula, defaultName };
  }

  // Case 2: Entire Column in Sheet (e.g. J:J or B:B)
  if (scope.isEntireColumn && scope.colLetter) {
    const ref = `${cleanSheet}!${scope.colLetter}:${scope.colLetter}`;
    const formula = `=${widget.fnName}(${ref})`;
    const defaultName = `${scope.sheetName}_Col${scope.colLetter}_${widget.shortLabel}`;
    return { formula, defaultName };
  }

  // Case 3: Entire Row in Sheet (e.g. 5:5)
  if (scope.isEntireRow && scope.rowNumber) {
    const ref = `${cleanSheet}!${scope.rowNumber}:${scope.rowNumber}`;
    const formula = `=${widget.fnName}(${ref})`;
    const defaultName = `${scope.sheetName}_Row${scope.rowNumber}_${widget.shortLabel}`;
    return { formula, defaultName };
  }

  // Case 4: Single Cell
  if (scope.type === 'cell') {
    const ref = `${cleanSheet}!${scope.refA1}`;
    const formula = `=${ref}`;
    const defaultName = `${scope.sheetName}_${scope.refA1}_Val`;
    return { formula, defaultName };
  }

  // Case 5: Bounded Range (e.g. B2:B20)
  const ref = `${cleanSheet}!${scope.refA1}`;
  const formula = `=${widget.fnName}(${ref})`;
  const cleanRange = scope.refA1.replace(/[:$]/g, '_');
  const defaultName = `${scope.sheetName}_${cleanRange}_${widget.shortLabel}`;
  return { formula, defaultName };
}
