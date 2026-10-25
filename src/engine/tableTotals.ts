// A table's Total Row (Table Design > Total Row in Excel): one row under the
// data with a SUBTOTAL per column, so it totals only the rows a filter
// leaves showing. Formulas use structured references (=SUBTOTAL(109,Sales[Units]))
// and the row is reachable as Sales[#Totals].

import type { Table, TotalFn, Workbook, Value } from './types';
import { setCells, setStyles, patchStyle, insertOrDelete, getStyle } from './workbook';

export const TOTAL_CODES: Record<Exclude<TotalFn, 'none'>, number> = { average: 101, countNums: 102, count: 103, max: 104, min: 105, stdDev: 107, sum: 109, var: 110 };
export const TOTAL_LABEL: Record<TotalFn, string> = { none: 'None', sum: 'Sum', average: 'Average', count: 'Count', countNums: 'Count numbers', min: 'Min', max: 'Max', stdDev: 'StdDev', var: 'Var' };
const CODE_FN = Object.fromEntries(Object.entries(TOTAL_CODES).map(([k, v]) => [v, k])) as Record<number, TotalFn>;

const quoteCol = (h: string) => h.replace(/([[\]#'])/g, "'$1");
export const totalFormula = (t: Table, header: string, fn: TotalFn) => (fn === 'none' ? null : `=SUBTOTAL(${TOTAL_CODES[fn]},${t.name}[${quoteCol(header)}])`);

/** The function a total cell's formula uses (null when it is not a plain SUBTOTAL of the column). */
export function totalFnOf(formula: unknown): TotalFn | null {
  const m = typeof formula === 'string' ? /^=SUBTOTAL\((\d+),/i.exec(formula.trim()) : null;
  return m ? CODE_FN[+m[1]] ?? null : null;
}

/** Sensible totals: Sum under number columns, the word Total under the first column. */
export function defaultTotals(headers: string[], isNumber: (i: number) => boolean): Record<string, TotalFn> {
  const out: Record<string, TotalFn> = {};
  headers.forEach((h, i) => { out[h] = i > 0 && isNumber(i) ? 'sum' : 'none'; });
  if (!Object.values(out).some(f => f !== 'none') && headers.length) out[headers[headers.length - 1]] = 'count';
  return out;
}

/**
 * Turn a table's Total Row on or off. Turning it on writes the row under the data (a row is
 * inserted first when something is already there); off clears that row.
 */
export function setTotalRow(wb: Workbook, tableId: string, on: boolean, headers: string[], valueAt: (r: number, c: number) => Value, fns?: Record<string, TotalFn>): Workbook {
  let t = wb.tables.find(x => x.id === tableId);
  if (!t) return wb;
  const row = t.endRow + 1;
  if (!on) {
    if (!t.totals) return wb;
    const sid = t.sheetId;
    const sheets = wb.sheets.map(s => {
      if (s.id !== sid) return s;
      const cleared = setCells(s, Array.from({ length: t!.c2 - t!.c1 + 1 }, (_, i) => ({ r: row, c: t!.c1 + i, v: null })));
      return setStyles(cleared, { r1: row, c1: t!.c1, r2: row, c2: t!.c2 }, () => undefined);
    });
    return { ...wb, sheets, tables: wb.tables.map(x => (x.id === tableId ? { ...x, totals: undefined } : x)) };
  }
  const sheet = wb.sheets.find(s => s.id === t!.sheetId);
  if (!sheet) return wb;
  // keep whatever sits under the table: push it down a row
  if (!t.totals) {
    let busy = false;
    for (let c = t.c1; c <= t.c2; c++) { const v = sheet.rows[row]?.[c]; if (v !== null && v !== undefined && v !== '') busy = true; }
    if (busy) { wb = insertOrDelete(wb, sheet.id, 'row', row, 1); t = wb.tables.find(x => x.id === tableId)!; }
  }
  const totals = fns ?? t.totals ?? defaultTotals(headers, i => { for (let r = t!.headerRow + 1; r <= Math.min(t!.endRow, t!.headerRow + 50); r++) { const v = valueAt(r, t!.c1 + i); if (typeof v === 'number') return true; if (v !== null && v !== '') return false; } return false; });
  const tt = t;
  const updates = headers.map((h, i) => {
    const fn = totals[h] ?? 'none';
    return { r: row, c: tt.c1 + i, v: (i === 0 && fn === 'none' ? 'Total' : totalFormula(tt, h, fn)) as Value };
  });
  const sheets = wb.sheets.map(s => {
    if (s.id !== tt.sheetId) return s;
    let next = setCells(s, updates as never);
    next = setStyles(next, { r1: row, c1: tt.c1, r2: row, c2: tt.c2 }, patchStyle({ b: true, bd: { t: '#4472c4' }, bds: { t: 'double' } }));
    // totals keep the number format of the column above
    for (let i = 0; i < headers.length; i++) { const nf = getStyle(s, tt.endRow, tt.c1 + i)?.nf; if (nf) next = setStyles(next, { r1: row, c1: tt.c1 + i, r2: row, c2: tt.c1 + i }, patchStyle({ nf })); }
    return next;
  });
  return { ...wb, sheets, tables: wb.tables.map(x => (x.id === tableId ? { ...x, totals } : x)) };
}

/** Change what one column of the Total Row shows. */
export function setTotalFn(wb: Workbook, tableId: string, headers: string[], column: string, fn: TotalFn, valueAt: (r: number, c: number) => Value): Workbook {
  const t = wb.tables.find(x => x.id === tableId);
  if (!t) return wb;
  const key = headers.find(h => h.toLowerCase() === column.toLowerCase()) ?? column;
  return setTotalRow(wb, tableId, true, headers, valueAt, { ...(t.totals ?? defaultTotals(headers, () => false)), [key]: fn });
}
