// Shared building blocks for the ready-made sheets: a cell-by-cell builder,
// the modelling colours (blue inputs on light yellow) and number formats.

import type { CellStyle, DataValidation, Raw, Sheet, Workbook } from '../types';
import { isError } from '../types';
import { createSheet, createWorkbook } from '../workbook';
import { CalcEngine } from '../calc';
import { colToLetters } from '../address';

/** The value given, else the worked example's when asked for one, else blank. */
export const pick = <T extends Raw>(given: T | undefined, example: T, o: { example?: boolean }): T | null => given ?? (o.example ? example : null);

// ── styles ──────────────────────────────────────────────────────────────

export const INPUT: CellStyle = { fc: '#1d4ed8', bg: '#fef9c3' };
export const TITLE: CellStyle = { b: true, fs: 16, fc: '#0f172a' };
export const NOTE: CellStyle = { i: true, fc: '#64748b' };
export const SECTION: CellStyle = { b: true, fc: '#ffffff', bg: '#1e3a8a' };
export const HEAD: CellStyle = { b: true, bg: '#e2e8f0', ha: 'right' };
export const TOTAL: CellStyle = { b: true, bd: { t: '#0f172a', b: '#0f172a' }, bds: { t: 'thin', b: 'double' } };
export const SUBTOTAL: CellStyle = { b: true, bd: { t: '#0f172a' }, bds: { t: 'thin' } };
export const NUM = '#,##0_);(#,##0);"-"_)';
export const NUM2 = '#,##0.00_);(#,##0.00);"-"_)';
export const PCT = '0.0%';
export const DATE = 'dd-mm-yyyy';
export const MULT = '0.00"x"';

/** Builds a sheet cell by cell; rows and columns are 0-based. */
export class Builder {
  rows: Raw[][] = [];
  styles: Record<string, CellStyle> = {};
  validations: DataValidation[] = [];
  notes: Record<string, string> = {};
  put(r: number, c: number, v: Raw, st?: CellStyle) {
    (this.rows[r] ??= [])[c] = v;
    if (c === 0 && st?.ha === 'right') st = { ...st, ha: undefined };
    if (st) this.style(r, c, st);
    return this;
  }
  style(r: number, c: number, st: CellStyle) { const k = `${r}:${c}`; this.styles[k] = { ...this.styles[k], ...st }; return this; }
  styleRow(r: number, c1: number, c2: number, st: CellStyle) { for (let c = c1; c <= c2; c++) this.style(r, c, st); return this; }
  input(r: number, c: number, v: Raw, nf?: string) { return this.put(r, c, v, { ...INPUT, ...(nf ? { nf } : {}) }); }
  section(r: number, text: string, c2: number) { this.put(r, 0, text); return this.styleRow(r, 0, c2, SECTION); }
  sheet(name: string, widths: Record<number, number>, freeze?: { rows: number; cols: number }): Sheet {
    for (let i = 0; i < this.rows.length; i++) { const row = this.rows[i] ?? []; for (let j = 0; j < row.length; j++) if (row[j] === undefined) row[j] = null; this.rows[i] = row; }
    const sh = createSheet(name, this.rows);
    return quietBlanks({ ...sh, styles: this.styles, colWidths: widths, rowHeights: { 0: 32 }, freeze: freeze ?? { rows: 0, cols: 0 }, validations: this.validations.length ? this.validations : undefined, notes: Object.keys(this.notes).length ? this.notes : undefined, showGridlines: false });
  }
}

/**
 * With inputs left blank some formulas divide by zero or work on an empty
 * cell. Wrap just those in IFERROR(...,"") so a fresh template shows empty
 * cells, not a page of #DIV/0!. Data tables (=TABLE) are left alone. Repeats
 * because an emptied cell can make the cells that use it fail in turn.
 */
export function quietBlanks(sheet: Sheet): Sheet {
  let rows = sheet.rows;
  for (let pass = 0; pass < 12; pass++) {
    const wb: Workbook = { ...createWorkbook(), sheets: [{ ...sheet, rows }] };
    const e = new CalcEngine(wb);
    let changed = false;
    const next = rows.map((row, r) => row.map((v, c) => {
      if (typeof v !== 'string' || v[0] !== '=' || /^=TABLE\(/i.test(v) || /^=IFERROR\(/i.test(v)) return v;
      if (!isError(e.getValue(sheet.id, r, c))) return v;
      changed = true;
      return `=IFERROR(${v.slice(1)},"")`;
    }));
    if (!changed) break;
    rows = next;
  }
  return rows === sheet.rows ? sheet : { ...sheet, rows };
}

/** A1 reference; abs adds $ signs. */
export const A = (r: number, c: number, abs = false) => (abs ? `$${colToLetters(c)}$${r + 1}` : `${colToLetters(c)}${r + 1}`);
