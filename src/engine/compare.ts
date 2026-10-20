// Workbook compare (like Excel's Spreadsheet Compare): this workbook against another one.
//
// Sheets are matched by name (ignoring case). For every cell of a matched pair the typed content
// (a formula, or a constant), the worked-out value and the format are compared; a sheet that is
// only in one of the two is listed as added or removed. The other workbook is treated as the
// earlier version: "before" is the other file, "after" is this workbook.

import type { CellStyle, Raw, Sheet, Value, Workbook } from './types';
import { isError } from './types';
import { cellKey } from './address';
import { getRaw, getStyle, usedExtent } from './workbook';
import { isFormula } from './formula/parser';

export type DiffKind = 'value' | 'formula' | 'format';

export interface CellSide { raw: Raw; value: Value; style?: CellStyle }
export interface CellDiff { r: number; c: number; kinds: DiffKind[]; before: CellSide; after: CellSide }

export interface SheetDiff {
  name: string;
  /** changed or same: in both; added: only in this workbook; removed: only in the other one */
  status: 'changed' | 'same' | 'added' | 'removed';
  /** the sheet in this workbook (missing for a removed sheet) */
  sheetId?: string;
  cells: CellDiff[];
  /** how many cells differ in each way (counted past the listing limit too) */
  counts: Record<DiffKind, number>;
  /** how many cells differ (counted past the listing limit too) */
  differing: number;
  /** more cells differ than are listed */
  truncated: boolean;
}

export interface WorkbookDiff { sheets: SheetDiff[]; total: number }

export type ValueOf = (sheet: Sheet, r: number, c: number) => Value;

const sameValue = (a: Value, b: Value): boolean => {
  const blank = (v: Value) => v === null || v === undefined || v === '';
  if (blank(a) && blank(b)) return true;
  if (typeof a === 'number' && typeof b === 'number') return a === b || Math.abs(a - b) <= 1e-9 * Math.max(1, Math.abs(a), Math.abs(b));
  if (isError(a) || isError(b)) return isError(a) && isError(b) && a.code === b.code;
  return a === b;
};

/** A formula as compared: without spaces outside text, in upper case outside text. */
function normFormula(f: string): string {
  let out = '', q = false;
  for (const ch of f) {
    if (ch === '"') q = !q;
    out += q || ch === '"' ? ch : /\s/.test(ch) ? '' : ch.toUpperCase();
  }
  return out;
}

/** A style as compared: its own keys, sorted, without empty ones. */
function styleKey(st?: CellStyle): string {
  if (!st) return '';
  const keys = Object.keys(st).filter(k => { const v = (st as Record<string, unknown>)[k]; return v !== undefined && v !== null && v !== false && v !== '' && !(k === 'nf' && v === 'General'); }).sort();
  return keys.length ? JSON.stringify(keys.map(k => [k, (st as Record<string, unknown>)[k]])) : '';
}

/** What differs in one cell (empty when nothing does). */
export function diffCell(before: CellSide, after: CellSide): DiffKind[] {
  const kinds: DiffKind[] = [];
  const fa = isFormula(before.raw), fb = isFormula(after.raw);
  if ((fa || fb) && (!fa || !fb || normFormula(String(before.raw)) !== normFormula(String(after.raw)))) kinds.push('formula');
  if (!sameValue(before.value, after.value)) kinds.push('value');
  if (styleKey(before.style) !== styleKey(after.style)) kinds.push('format');
  return kinds;
}

function compareSheets(a: Sheet, b: Sheet, valueA: ValueOf, valueB: ValueOf, limit: number): Omit<SheetDiff, 'name' | 'status' | 'sheetId'> {
  const ea = usedExtent(a), eb = usedExtent(b);
  const rows = Math.max(ea.rows, eb.rows), cols = Math.max(ea.cols, eb.cols);
  const cells: CellDiff[] = [];
  const counts: Record<DiffKind, number> = { value: 0, formula: 0, format: 0 };
  let truncated = false, differing = 0;
  const seen = new Set<string>();
  const visit = (r: number, c: number) => {
    const k = cellKey(r, c);
    if (seen.has(k)) return;
    seen.add(k);
    const before: CellSide = { raw: getRaw(b, r, c), value: valueB(b, r, c), style: getStyle(b, r, c) };
    const after: CellSide = { raw: getRaw(a, r, c), value: valueA(a, r, c), style: getStyle(a, r, c) };
    const kinds = diffCell(before, after);
    if (!kinds.length) return;
    differing++;
    for (const kd of kinds) counts[kd]++;
    if (cells.length < limit) cells.push({ r, c, kinds, before, after });
    else truncated = true;
  };
  for (let r = 0; r < rows; r++) for (let c = 0; c < cols; c++) visit(r, c);
  // formats on cells past the last value
  for (const k of new Set([...Object.keys(a.styles), ...Object.keys(b.styles)])) {
    const i = k.indexOf(':');
    const r = +k.slice(0, i), c = +k.slice(i + 1);
    if (r >= rows || c >= cols) visit(r, c);
  }
  cells.sort((x, y) => x.r - y.r || x.c - y.c);
  return { cells, counts, truncated, differing };
}

/**
 * Compare this workbook (`a`) with another (`b`, the earlier version). `valueA` / `valueB` give a
 * cell's worked-out value in each. At most `limit` differing cells are listed per sheet.
 */
export function compareWorkbooks(a: Workbook, valueA: ValueOf, b: Workbook, valueB: ValueOf, limit = 5000): WorkbookDiff {
  const sheets: SheetDiff[] = [];
  const other = new Map(b.sheets.map(s => [s.name.toLowerCase(), s]));
  const zero = (): Record<DiffKind, number> => ({ value: 0, formula: 0, format: 0 });
  for (const sa of a.sheets) {
    const sb = other.get(sa.name.toLowerCase());
    if (!sb) { sheets.push({ name: sa.name, status: 'added', sheetId: sa.id, cells: [], counts: zero(), differing: 0, truncated: false }); continue; }
    other.delete(sa.name.toLowerCase());
    const d = compareSheets(sa, sb, valueA, valueB, limit);
    sheets.push({ name: sa.name, status: d.differing ? 'changed' : 'same', sheetId: sa.id, ...d });
  }
  for (const sb of other.values()) sheets.push({ name: sb.name, status: 'removed', cells: [], counts: zero(), differing: 0, truncated: false });
  const total = sheets.reduce((n, s) => n + (s.status === 'added' || s.status === 'removed' ? 1 : s.differing), 0);
  return { sheets, total };
}

/** A short description of a style difference ("bold, fill #ffff00 → none"). */
export function describeStyle(st?: CellStyle): string {
  if (!st) return 'none';
  const parts: string[] = [];
  if (st.nf && st.nf !== 'General') parts.push(st.nf);
  if (st.b) parts.push('bold');
  if (st.i) parts.push('italic');
  if (st.u || st.u2) parts.push('underline');
  if (st.s) parts.push('strikethrough');
  if (st.fc) parts.push(`font ${st.fc}`);
  if (st.bg) parts.push(`fill ${st.bg}`);
  if (st.fs) parts.push(`${st.fs} pt`);
  if (st.ff) parts.push(st.ff);
  if (st.ha) parts.push(`align ${st.ha}`);
  if (st.bd) parts.push('borders');
  if (st.wrap) parts.push('wrap');
  return parts.join(', ') || 'other formatting';
}
