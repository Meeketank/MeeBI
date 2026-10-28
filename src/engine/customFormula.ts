// Custom Cross-Sheet & Multi-Table Formula Engine for MeeBI
// Supports custom formulas like =MyROI({sheet1[Cash], R}, {sheet2[Debt], R})
// and .tank formula files: password-encrypted (AES-GCM, format 2) or, without a password,
// only scrambled so they aren't readable as text (format 1, not encryption).

import type { CustomFormula, CustomFormulaFn, CustomFormulaParam, Workbook } from './types';
import type { Model } from './model';
import { colToLetters, lettersToCol } from './address';
import { seal, unseal, isSealed, SealError } from '../security/seal';

export interface ColumnMeta {
  colIndex: number;
  colLetter: string;
  startRow: number;
  endRow: number;
  defaultRange: string;
  defaultCells: string;
  rowCount: number;
}

/**
 * Finds the actual spreadsheet column letter, data start row, and sample range/cells
 * for any given table/sheet and column name.
 * e.g. for "t_5m_sales_records" and "Order ID", returns colLetter "G", defaultRange "G2:G17"
 */
export function findColumnMeta(
  wb: Workbook,
  model: any,
  targetName: string,
  colName: string
): ColumnMeta {
  const normTarget = (targetName || '').trim().toLowerCase();
  const normCol = (colName || '').trim().toLowerCase();

  // 1. Look in tables
  const table = wb.tables.find(t => t.name.toLowerCase() === normTarget);
  if (table) {
    let colIdx = -1;
    let totalRows = 16;
    if (table.big?.columns && table.big.columns.length > 0) {
      const idx = table.big.columns.findIndex(c => c.name.toLowerCase() === normCol);
      if (idx >= 0) colIdx = table.c1 + idx;
      totalRows = table.big.rows || 16;
    }
    if (colIdx === -1) {
      const ds = model?.dataset ? model.dataset(table.id) : null;
      if (ds && Array.isArray(ds.headers)) {
        const idx = (ds.headers as string[]).findIndex((h: string) => String(h ?? '').toLowerCase() === normCol);
        if (idx >= 0) colIdx = table.c1 + idx;
        totalRows = ds.rows || 16;
      }
    }
    if (colIdx === -1) {
      const tSheet = wb.sheets.find(s => s.id === table.sheetId) || wb.sheets.find(s => s.name.toLowerCase() === table.name.toLowerCase());
      if (tSheet) {
        const headerRow = tSheet.rows[table.headerRow] ?? [];
        const idx = headerRow.findIndex((h: unknown) => String(h ?? '').trim().toLowerCase() === normCol);
        if (idx >= 0) colIdx = idx;
        totalRows = Math.max(1, tSheet.rows.length - (table.headerRow + 1));
      }
    }

    if (colIdx >= 0) {
      const colLetter = colToLetters(colIdx);
      const startRow = (table.headerRow ?? 0) + 2;
      const endRow = Math.max(startRow, startRow + Math.min(totalRows - 1, 15));
      return {
        colIndex: colIdx,
        colLetter,
        startRow,
        endRow,
        defaultRange: `${colLetter}${startRow}:${colLetter}${endRow}`,
        defaultCells: `${colLetter}${startRow}, ${colLetter}${startRow + 3}, ${colLetter}${startRow + 6}`,
        rowCount: totalRows,
      };
    }
  }

  // 2. Look in sheets
  const sheet = wb.sheets.find(s => s.name.toLowerCase() === normTarget);
  if (sheet) {
    const headerRow = sheet.rows[0] ?? [];
    let colIdx = headerRow.findIndex((h: unknown) => String(h ?? '').trim().toLowerCase() === normCol);
    if (colIdx === -1 && /^[A-Za-z]+$/.test(colName)) {
      colIdx = lettersToCol(colName);
    }
    if (colIdx >= 0) {
      const colLetter = colToLetters(colIdx);
      const startRow = 2;
      const totalRows = Math.max(1, sheet.rows.length - 1);
      const endRow = Math.max(startRow, startRow + Math.min(totalRows - 1, 15));
      return {
        colIndex: colIdx,
        colLetter,
        startRow,
        endRow,
        defaultRange: `${colLetter}${startRow}:${colLetter}${endRow}`,
        defaultCells: `${colLetter}${startRow}, ${colLetter}${startRow + 3}, ${colLetter}${startRow + 6}`,
        rowCount: totalRows,
      };
    }
  }

  // 3. Fallback: Search across all tables and sheets
  if (normCol) {
    for (const t of wb.tables) {
      const ds = model?.dataset ? model.dataset(t.id) : null;
      if (ds && Array.isArray(ds.headers)) {
        const idx = (ds.headers as string[]).findIndex((h: string) => String(h ?? '').toLowerCase() === normCol);
        if (idx >= 0) {
          const colIdx = t.c1 + idx;
          const colLetter = colToLetters(colIdx);
          const startRow = (t.headerRow ?? 0) + 2;
          const totalRows = ds.rows || 16;
          const endRow = Math.max(startRow, startRow + Math.min(totalRows - 1, 15));
          return {
            colIndex: colIdx,
            colLetter,
            startRow,
            endRow,
            defaultRange: `${colLetter}${startRow}:${colLetter}${endRow}`,
            defaultCells: `${colLetter}${startRow}, ${colLetter}${startRow + 3}, ${colLetter}${startRow + 6}`,
            rowCount: totalRows,
          };
        }
      }
    }
  }

  return {
    colIndex: 0,
    colLetter: 'A',
    startRow: 2,
    endRow: 17,
    defaultRange: 'A2:A17',
    defaultCells: 'A2, A5, A10',
    rowCount: 16,
  };
}

/** Header of a scrambled (format 1) .tank file: \x89TANK\x01\xFE\xFD */
export const TANK_MAGIC = new Uint8Array([0x89, 0x54, 0x41, 0x4E, 0x4B, 0x01, 0xFE, 0xFD]);
/** Header of a password-encrypted (format 2) .tank file: \x89TANK\x02\xFE\xFD */
export const TANK_MAGIC_V2 = new Uint8Array([0x89, 0x54, 0x41, 0x4E, 0x4B, 0x02, 0xFE, 0xFD]);

// Format 1 only scrambles: this fixed key ships inside MeeBI, so anyone with MeeBI (or this
// source code) can unscramble a format 1 file. It is kept so older files still open.
const TANK_CIPHER_KEY = 'MEEBI_PROPRIETARY_TANK_SECURITY_DOMAIN_KEY_9981_CONFIDENTIAL_SYSTEM';

/**
 * Parses expression such as =MyROI({sheet1[Cash], R}, {sheet2[Debt], R})
 */
export function parseCustomFormulaExpression(expr: string): { name: string; params: CustomFormulaParam[] } | null {
  if (!expr) return null;
  const trimmed = expr.trim();
  const eq = trimmed.startsWith('=') ? trimmed.slice(1).trim() : trimmed;
  const parenIdx = eq.indexOf('(');
  if (parenIdx === -1 || !eq.endsWith(')')) return null;

  const name = eq.slice(0, parenIdx).trim();
  const argsContent = eq.slice(parenIdx + 1, -1).trim();

  // Match all parameter blocks of format: {SheetOrTable[Column], Selection}
  // Selection can be 'R', or range 'A1:A17', or cell list 'A1, A7, A10'
  const paramRegex = /\{\s*([^\[\]]+)\[([^\[\]]+)\]\s*,\s*([^}]+)\}/g;
  const params: CustomFormulaParam[] = [];
  let match: RegExpExecArray | null;

  while ((match = paramRegex.exec(argsContent)) !== null) {
    params.push({
      sheetOrTable: match[1].trim(),
      column: match[2].trim(),
      selection: match[3].trim(),
    });
  }

  if (params.length === 0) return null;
  return { name, params };
}

/**
 * Builds formatted expression string from formula name and parameters
 */
export function buildCustomFormulaExpression(name: string, params: CustomFormulaParam[]): string {
  const safeName = name.trim().replace(/[^a-zA-Z0-9_]/g, '') || 'CustomFormula';
  const paramStrings = params.map(p => `{${p.sheetOrTable}[${p.column}], ${p.selection}}`);
  return `=${safeName}(${paramStrings.join(', ')})`;
}

/**
 * Parses selection string: 'R' (all rows), 'A1:A17' (range), 'A1, A7, A10' (picked rows/cells)
 * Returns a set of zero-based row indices or null if all rows ('R').
 */
export function parseSelectionRows(selection: string, maxRows: number): number[] {
  const s = selection.trim().toUpperCase();
  if (s === 'R' || s === 'SUM' || s === 'TOTAL' || s === 'AVG' || s === 'AVERAGE' || s === 'MIN' || s === 'MAX' || s === 'COUNT') {
    return Array.from({ length: maxRows }, (_, i) => i);
  }

  // Check if range like A1:A17 or 1:17
  const rangeMatch = s.match(/^(?:[A-Z]+)?(\d+)\s*:\s*(?:[A-Z]+)?(\d+)$/);
  if (rangeMatch) {
    const start = Math.max(0, parseInt(rangeMatch[1], 10) - 1);
    const end = Math.min(maxRows - 1, parseInt(rangeMatch[2], 10) - 1);
    const rows: number[] = [];
    for (let i = start; i <= end; i++) rows.push(i);
    return rows;
  }

  // Check if list of cells/rows like A1, A7, A10 or 1, 7, 10
  const parts = s.split(',').map(p => p.trim()).filter(Boolean);
  const rows: number[] = [];
  for (const part of parts) {
    const m = part.match(/^(?:[A-Z]+)?(\d+)$/);
    if (m) {
      const r = parseInt(m[1], 10) - 1;
      if (r >= 0 && r < maxRows && !rows.includes(r)) rows.push(r);
    }
  }

  return rows.length > 0 ? rows.sort((a, b) => a - b) : Array.from({ length: maxRows }, (_, i) => i);
}

/**
 * Checks if a selection token represents a column-level aggregation (e.g. SUM, AVG, MIN, MAX)
 */
export function isAggregateSelection(sel: string): boolean {
  if (!sel) return false;
  const s = sel.trim().toUpperCase();
  return s === 'SUM' || s === 'TOTAL' || s === 'AVG' || s === 'AVERAGE' || s === 'MIN' || s === 'MAX' || s === 'COUNT';
}

/**
 * Calculates aggregate value across all valid numeric rows of a column
 */
export function computeAggregate(vals: (number | string | null)[], sel: string): number {
  const nums = vals
    .map(v => (typeof v === 'number' ? v : parseFloat(String(v ?? ''))))
    .filter(n => !isNaN(n));
  if (nums.length === 0) return 0;

  const s = sel.trim().toUpperCase();
  if (s === 'AVG' || s === 'AVERAGE') {
    return nums.reduce((acc, x) => acc + x, 0) / nums.length;
  }
  if (s === 'MIN') {
    return Math.min(...nums);
  }
  if (s === 'MAX') {
    return Math.max(...nums);
  }
  if (s === 'COUNT') {
    return nums.length;
  }
  // Default to SUM / TOTAL
  return nums.reduce((acc, x) => acc + x, 0);
}

/**
 * Extracts raw values of a specified column from a table or sheet
 */
export function extractColumnValues(
  sheetOrTable: string,
  columnName: string,
  wb: Workbook,
  model: Model
): { values: (number | string | null)[] } {
  const t = wb.tables.find(tbl => tbl.name.toLowerCase() === sheetOrTable.toLowerCase() || tbl.id === sheetOrTable);
  if (t) {
    const ds = model.dataset(t.id);
    if (ds) {
      const colIdx = ds.headers.findIndex(h => h.toLowerCase() === columnName.toLowerCase());
      if (colIdx !== -1) {
        const vals = ds.cols[colIdx] ?? [];
        return { values: vals as (number | string | null)[] };
      }
    }
  }

  // Fallback to checking sheet headers
  const sh = wb.sheets.find(s => s.name.toLowerCase() === sheetOrTable.toLowerCase() || s.id === sheetOrTable);
  if (sh) {
    // Find header cell matching columnName in first 10 rows
    let headerRow = 0;
    let colIdx = -1;
    for (let r = 0; r < Math.min(10, sh.rows.length); r++) {
      const row = sh.rows[r];
      if (!row) continue;
      for (let c = 0; c < row.length; c++) {
        const val = row[c];
        if (typeof val === 'string' && val.trim().toLowerCase() === columnName.toLowerCase()) {
          headerRow = r;
          colIdx = c;
          break;
        }
      }
      if (colIdx !== -1) break;
    }

    if (colIdx !== -1) {
      const vals: (number | string | null)[] = [];
      for (let r = headerRow + 1; r < sh.rows.length; r++) {
        const raw = sh.rows[r]?.[colIdx];
        vals.push(raw === undefined || raw === null ? null : (typeof raw === 'number' || typeof raw === 'string' ? raw : String(raw)));
      }
      return { values: vals };
    }
  }

  return { values: [] };
}

export interface CustomFormulaResult {
  success: boolean;
  values: (number | string | null)[];
  error?: string;
  warning?: string;
  rowCount: number;
  isScalar?: boolean;
  scalarResult?: number | null;
  col1Total?: number;
  col1Name?: string;
  col1Op?: string;
  col1Count?: number;
  col1IsNumeric?: boolean;
  col2Total?: number;
  col2Name?: string;
  col2Op?: string;
  col2Count?: number;
  col2IsNumeric?: boolean;
  formulaDesc?: string;
  tableRowCount?: number;
}

import { bigColumnTotals } from './bigStats';

/**
 * Resolves aggregate value and row count for a column, checking Big Table DuckDB statistics first
 */
export function getColumnAggregate(
  sheetOrTable: string,
  columnName: string,
  selection: string,
  wb: Workbook,
  model: Model
): { value: number; count: number; isNumeric: boolean; isBig: boolean } {
  const normTarget = (sheetOrTable || '').trim().toLowerCase();
  const normCol = (columnName || '').trim().toLowerCase();
  const sel = (selection || 'SUM').trim().toUpperCase();

  const table = wb.tables.find(t => t.name.toLowerCase() === normTarget || t.id.toLowerCase() === normTarget);
  if (table?.big) {
    const bct = bigColumnTotals(table, normCol);
    if (bct) {
      const isNumeric = (bct.nums ?? 0) > 0;
      let val = 0;
      if (sel === 'AVG' || sel === 'AVERAGE') {
        val = bct.nums ? (bct.sum ?? 0) / bct.nums : 0;
      } else if (sel === 'MIN') {
        val = bct.min ?? 0;
      } else if (sel === 'MAX') {
        val = bct.max ?? 0;
      } else if (sel === 'COUNT') {
        val = bct.filled;
      } else {
        // Default to SUM / TOTAL
        val = bct.sum ?? 0;
      }
      return { value: val, count: table.big.rows, isNumeric, isBig: true };
    }
  }

  const { values } = extractColumnValues(sheetOrTable, columnName, wb, model);
  const nums = values
    .map(v => (typeof v === 'number' ? v : parseFloat(String(v ?? ''))))
    .filter(n => !isNaN(n));
  const isNumeric = nums.length > 0;
  const val = computeAggregate(values, sel);
  return { value: val, count: values.length, isNumeric, isBig: false };
}

/**
 * Evaluates a custom cross-sheet formula
 */
export function evaluateCustomFormula(
  formula: CustomFormula,
  wb: Workbook,
  model: Model
): CustomFormulaResult {
  if (!formula.params || formula.params.length === 0) {
    return { success: false, values: [], error: 'Formula has no parameters', rowCount: 0 };
  }

  const p1 = formula.params[0];
  const { values: vals1 } = extractColumnValues(p1.sheetOrTable, p1.column, wb, model);
  
  // Also check if p1 exists in a Big Table
  const t1 = wb.tables.find(tbl => tbl.name.toLowerCase() === p1.sheetOrTable.toLowerCase() || tbl.id === p1.sheetOrTable);
  const p1InBig = !!(t1?.big && t1.big.columns.some(c => c.name.toLowerCase() === p1.column.toLowerCase()));

  if (vals1.length === 0 && !p1InBig) {
    return { success: false, values: [], error: `Could not find column "${p1.column}" in "${p1.sheetOrTable}"`, rowCount: 0 };
  }

  const p2 = formula.params[1];
  const { values: vals2 } = p2
    ? extractColumnValues(p2.sheetOrTable, p2.column, wb, model)
    : { values: [] };
  const t2 = p2 ? wb.tables.find(tbl => tbl.name.toLowerCase() === p2.sheetOrTable.toLowerCase() || tbl.id === p2.sheetOrTable) : undefined;
  const p2InBig = !!(t2?.big && p2 && t2.big.columns.some(c => c.name.toLowerCase() === p2.column.toLowerCase()));

  if (p2 && vals2.length === 0 && !p2InBig) {
    return { success: false, values: [], error: `Could not find column "${p2.column}" in "${p2.sheetOrTable}"`, rowCount: 0 };
  }

  const forceColSum = formula.fn === 'colSumRatio' || formula.fn === 'colSumAdd' || formula.fn === 'colSumSubtract';
  const isAgg1 = forceColSum || isAggregateSelection(p1.selection);
  const isAgg2 = p2 ? (forceColSum || isAggregateSelection(p2.selection)) : false;

  const agg1Info = isAgg1
    ? getColumnAggregate(p1.sheetOrTable, p1.column, forceColSum ? 'SUM' : p1.selection, wb, model)
    : { value: 0, count: vals1.length, isNumeric: true, isBig: false };
  const agg2Info = (isAgg2 && p2)
    ? getColumnAggregate(p2.sheetOrTable, p2.column, forceColSum ? 'SUM' : p2.selection, wb, model)
    : { value: 0, count: vals2.length, isNumeric: true, isBig: false };

  const agg1 = agg1Info.value;
  const agg2 = agg2Info.value;

  // Non-numeric warnings
  let warning: string | undefined;
  if (isAgg1 && !agg1Info.isNumeric) {
    warning = `Column "${p1.column}" is text (non-numeric). Sum is 0.`;
  } else if (isAgg2 && p2 && !agg2Info.isNumeric) {
    warning = `Column "${p2.column}" is text (non-numeric). Sum is 0.`;
  }

  const effectiveRows1 = agg1Info.isBig ? agg1Info.count : vals1.length;
  const effectiveRows2 = agg2Info.isBig ? agg2Info.count : (vals2.length || effectiveRows1);
  const totalRows = Math.max(effectiveRows1, effectiveRows2, 1);

  // Parse explicit selected row indices for both parameters
  const selRows1 = parseSelectionRows(p1.selection, totalRows);
  const selRows2 = p2 ? parseSelectionRows(p2.selection, totalRows) : [];

  const isScalar1 = isAgg1 || (selRows1.length === 1 && !forceColSum && p1.selection.trim().toUpperCase() !== 'R');
  const isScalar2 = p2 ? (isAgg2 || (selRows2.length === 1 && !forceColSum && p2.selection.trim().toUpperCase() !== 'R')) : true;

  // Single cell or aggregate scalar value for parameter 1
  const singleVal1 = isAgg1
    ? agg1
    : (typeof vals1[selRows1[0]] === 'number'
        ? (vals1[selRows1[0]] as number)
        : parseFloat(String(vals1[selRows1[0]] ?? '0')) || 0);

  // Single cell or aggregate scalar value for parameter 2
  const singleVal2 = p2
    ? (isAgg2
        ? agg2
        : (typeof vals2[selRows2[0]] === 'number'
            ? (vals2[selRows2[0]] as number)
            : parseFloat(String(vals2[selRows2[0]] ?? '0')) || 0))
    : undefined;

  const applyOp = (fn: CustomFormulaFn, n1: number, n2?: number): number | null => {
    if (n2 === undefined) {
      if (fn === 'delete') return null;
      return n1;
    }
    switch (fn) {
      case 'colSumAdd':
      case 'add':
      case 'sum':
        return n1 + n2;
      case 'colSumSubtract':
      case 'subtract':
        return n1 - n2;
      case 'multiply':
        return n1 * n2;
      case 'colSumRatio':
      case 'divide':
      case 'ratio':
        if (n2 === 0) {
          warning = warning || 'Denominator is 0. Result is 0.';
          return 0;
        }
        return n1 / n2;
      case 'pct':
        if (n2 === 0) {
          warning = warning || 'Denominator is 0. Result is 0%.';
          return 0;
        }
        return (n1 / n2) * 100;
      case 'diffPct':
        if (n2 === 0) return 0;
        return ((n1 - n2) / n2) * 100;
      case 'avg':
        return (n1 + n2) / 2;
      case 'min':
        return Math.min(n1, n2);
      case 'max':
        return Math.max(n1, n2);
      case 'delete':
        return null;
      default:
        return n2 !== 0 ? n1 / n2 : n1 + n2;
    }
  };

  const op1Label = isAgg1 ? (forceColSum ? 'SUM' : p1.selection.trim().toUpperCase()) : (isScalar1 ? `Cell ${p1.selection}` : 'R');
  const op2Label = p2 ? (isAgg2 ? (forceColSum ? 'SUM' : p2.selection.trim().toUpperCase()) : (isScalar2 ? `Cell ${p2.selection}` : 'R')) : '';
  const formulaDesc = p2
    ? `${op1Label}(${p1.column}) ${formula.fn === 'divide' || formula.fn === 'colSumRatio' ? '/' : formula.fn === 'multiply' ? '*' : formula.fn === 'subtract' || formula.fn === 'colSumSubtract' ? '-' : '+'} ${op2Label}(${p2.column})`
    : `${op1Label}(${p1.column})`;

  // Combination 1: One cell & One cell (or single cell parameter) -> Exactly 1 Cell as Answer
  if (isScalar1 && isScalar2) {
    const rawRes = applyOp(formula.fn, singleVal1, singleVal2);
    const finalVal = rawRes !== null && !isNaN(rawRes) ? Math.round(rawRes * 10000) / 10000 : null;

    return {
      success: true,
      values: [finalVal],
      rowCount: 1,
      tableRowCount: totalRows,
      warning,
      isScalar: true,
      scalarResult: finalVal,
      col1Total: isAgg1 ? agg1 : singleVal1,
      col1Name: p1.column,
      col1Op: op1Label,
      col1Count: agg1Info.count,
      col1IsNumeric: agg1Info.isNumeric,
      col2Total: p2 ? (isAgg2 ? agg2 : singleVal2) : undefined,
      col2Name: p2?.column,
      col2Op: op2Label,
      col2Count: p2 ? agg2Info.count : undefined,
      col2IsNumeric: p2 ? agg2Info.isNumeric : undefined,
      formulaDesc,
    };
  }

  // Combination 2: Single cell 1 and Multiple rows 2 -> Broadcast cell 1 against each row of 2
  if (isScalar1 && !isScalar2 && p2) {
    const results: (number | string | null)[] = [];
    for (let i = 0; i < selRows2.length; i++) {
      const r = selRows2[i];
      const raw2 = vals2[r];
      const n2 = typeof raw2 === 'number' ? raw2 : parseFloat(String(raw2 ?? '0')) || 0;
      const res = applyOp(formula.fn, singleVal1, n2);
      results.push(res !== null && !isNaN(res) ? Math.round(res * 10000) / 10000 : null);
    }
    return {
      success: true,
      values: results,
      rowCount: results.length,
      warning,
      formulaDesc,
      col1Total: isAgg1 ? agg1 : singleVal1,
      col1Name: p1.column,
      col1Op: op1Label,
      col2Total: isAgg2 ? agg2 : undefined,
      col2Name: p2?.column,
      col2Op: op2Label,
    };
  }

  // Combination 3: Multiple rows 1 and Single cell 2 -> Apply each row of 1 with cell 2
  if (!isScalar1 && isScalar2 && p2) {
    const results: (number | string | null)[] = [];
    for (let i = 0; i < selRows1.length; i++) {
      const r = selRows1[i];
      const raw1 = vals1[r];
      const n1 = typeof raw1 === 'number' ? raw1 : parseFloat(String(raw1 ?? '0')) || 0;
      const res = applyOp(formula.fn, n1, singleVal2);
      results.push(res !== null && !isNaN(res) ? Math.round(res * 10000) / 10000 : null);
    }
    return {
      success: true,
      values: results,
      rowCount: results.length,
      warning,
      formulaDesc,
      col1Total: isAgg1 ? agg1 : undefined,
      col1Name: p1.column,
      col1Op: op1Label,
      col2Total: isAgg2 ? agg2 : singleVal2,
      col2Name: p2?.column,
      col2Op: op2Label,
    };
  }

  // Combination 4: Multiple rows 1 and Multiple rows 2 (aligned row-by-row)
  const isBothAllRows = p1.selection.trim().toUpperCase() === 'R' && (!p2 || p2.selection.trim().toUpperCase() === 'R');
  const results: (number | string | null)[] = [];

  if (isBothAllRows) {
    for (let i = 0; i < totalRows; i++) {
      const raw1 = vals1[i];
      const n1 = typeof raw1 === 'number' ? raw1 : parseFloat(String(raw1 ?? '0')) || 0;
      if (!p2) {
        results.push(formula.fn === 'delete' ? null : n1);
        continue;
      }
      const raw2 = vals2[i];
      const n2 = typeof raw2 === 'number' ? raw2 : parseFloat(String(raw2 ?? '0')) || 0;
      const res = applyOp(formula.fn, n1, n2);
      results.push(res !== null && !isNaN(res) ? Math.round(res * 10000) / 10000 : null);
    }
  } else {
    const maxLen = Math.max(selRows1.length, selRows2.length);
    for (let k = 0; k < maxLen; k++) {
      const r1 = selRows1[Math.min(k, selRows1.length - 1)];
      const raw1 = vals1[r1];
      const n1 = typeof raw1 === 'number' ? raw1 : parseFloat(String(raw1 ?? '0')) || 0;
      if (!p2) {
        results.push(formula.fn === 'delete' ? null : n1);
        continue;
      }
      const r2 = selRows2[Math.min(k, selRows2.length - 1)];
      const raw2 = vals2[r2];
      const n2 = typeof raw2 === 'number' ? raw2 : parseFloat(String(raw2 ?? '0')) || 0;
      const res = applyOp(formula.fn, n1, n2);
      results.push(res !== null && !isNaN(res) ? Math.round(res * 10000) / 10000 : null);
    }
  }

  return { success: true, values: results, rowCount: results.length, warning, formulaDesc };
}

// ── .tank formula files ─────────────────────────────────────────────────
// Format 2 (with a password): AES-256-GCM with a PBKDF2 key, see security/seal.ts. Without the
// password nobody can read it, and any change to the file is detected.
// Format 1 (no password): bytes are rotated and XOR-ed with a key built into MeeBI. That is
// obfuscation, not encryption: it only stops the file reading as text in Notepad.

/** Scramble (format 1). Not encryption: the key is built into MeeBI. */
function scrambleTank(jsonStr: string): Uint8Array {
  const encoder = new TextEncoder();
  const rawBytes = encoder.encode(jsonStr);
  const keyBytes = encoder.encode(TANK_CIPHER_KEY);

  // Buffer: Magic (8) + Length (4) + Payload
  const out = new Uint8Array(TANK_MAGIC.length + 4 + rawBytes.length);
  out.set(TANK_MAGIC, 0);

  // Write payload length (big endian 32-bit uint)
  const len = rawBytes.length;
  out[8] = (len >> 24) & 0xff;
  out[9] = (len >> 16) & 0xff;
  out[10] = (len >> 8) & 0xff;
  out[11] = len & 0xff;

  // rotate left 3 bits, then XOR with the built-in key
  for (let i = 0; i < rawBytes.length; i++) {
    const k = keyBytes[i % keyBytes.length];
    const b = rawBytes[i];
    const rotated = ((b << 3) | (b >> 5)) & 0xff;
    out[12 + i] = (rotated ^ k ^ 0xaa) & 0xff;
  }

  return out;
}

/** Unscramble a format 1 .tank buffer back to its JSON text. */
function unscrambleTank(buffer: ArrayBuffer): string {
  const bytes = new Uint8Array(buffer);
  if (bytes.length < TANK_MAGIC.length + 4) {
    throw new Error('Invalid .tank file: File is too small or corrupted.');
  }

  for (let i = 0; i < TANK_MAGIC.length; i++) {
    if (bytes[i] !== TANK_MAGIC[i]) {
      throw new Error('Invalid .tank file: the header is not a MeeBI formula file.');
    }
  }

  const len = ((bytes[8] << 24) | (bytes[9] << 16) | (bytes[10] << 8) | bytes[11]) >>> 0;
  if (bytes.length < 12 + len) {
    throw new Error('Invalid .tank file: the file is cut short.');
  }

  const keyBytes = new TextEncoder().encode(TANK_CIPHER_KEY);
  const rawBytes = new Uint8Array(len);
  for (let i = 0; i < len; i++) {
    const k = keyBytes[i % keyBytes.length];
    const unxor = (bytes[12 + i] ^ k ^ 0xaa) & 0xff;
    rawBytes[i] = ((unxor >> 3) | (unxor << 5)) & 0xff;
  }

  return new TextDecoder().decode(rawBytes);
}

function tankJson(formulas: CustomFormula[], encrypted: boolean): string {
  return JSON.stringify({
    _domain: 'MeeBI-Proprietary-Tank-Domain',
    version: encrypted ? 2 : 1,
    exportedAt: new Date().toISOString(),
    count: formulas.length,
    formulas,
  });
}

const toBlob = (b: Uint8Array) => new Blob([b.slice().buffer as ArrayBuffer], { type: 'application/octet-stream' });

/**
 * Formulas as a scrambled (format 1) .tank file, without a password. Not encryption: anyone with
 * MeeBI can open it. Use exportEncryptedTank to keep formulas confidential.
 */
export function exportTankBlob(formulas: CustomFormula[]): Blob {
  return toBlob(scrambleTank(tankJson(formulas, false)));
}

/** Formulas as a password-encrypted (format 2) .tank file. */
export async function exportEncryptedTank(formulas: CustomFormula[], password: string, rounds?: number): Promise<Blob> {
  return toBlob(await seal(new TextEncoder().encode(tankJson(formulas, true)), password, 'formulas', { magic: TANK_MAGIC_V2, rounds }));
}

/** Does this .tank file need a password to open? */
export function tankNeedsPassword(buffer: ArrayBuffer): boolean {
  return isSealed(new Uint8Array(buffer), TANK_MAGIC_V2);
}

export interface TankImport { success: boolean; formulas?: CustomFormula[]; error?: string; encrypted?: boolean; needsPassword?: boolean; wrongPassword?: boolean }

function formulasFrom(jsonStr: string, encrypted: boolean): TankImport {
  const container = JSON.parse(jsonStr);
  if (!container || !Array.isArray(container.formulas)) {
    return { success: false, error: 'Invalid .tank structure: Missing formula definitions.' };
  }
  return { success: true, formulas: container.formulas, encrypted };
}

/** Read a scrambled (format 1) .tank file. An encrypted one answers needsPassword: use importTankFile. */
export function importTankBuffer(buffer: ArrayBuffer): TankImport {
  if (tankNeedsPassword(buffer)) return { success: false, needsPassword: true, encrypted: true, error: 'This .tank file is encrypted. Enter its password to open it.' };
  try {
    return formulasFrom(unscrambleTank(buffer), false);
  } catch (err) {
    return { success: false, error: (err as Error).message || 'Failed to read the .tank file.' };
  }
}

/** Read any .tank file; an encrypted one needs its password. */
export async function importTankFile(buffer: ArrayBuffer, password?: string): Promise<TankImport> {
  if (!tankNeedsPassword(buffer)) return importTankBuffer(buffer);
  if (!password) return { success: false, needsPassword: true, encrypted: true, error: 'This .tank file is encrypted. Enter its password to open it.' };
  try {
    const plain = await unseal(new Uint8Array(buffer), password, 'formulas', TANK_MAGIC_V2);
    return formulasFrom(new TextDecoder().decode(plain), true);
  } catch (err) {
    const wrong = err instanceof SealError && err.reason === 'password';
    return { success: false, encrypted: true, wrongPassword: wrong, error: (err as Error).message || 'Failed to open the .tank file.' };
  }
}
