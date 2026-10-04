// Paste Special (Ctrl+Alt+V): paste only part of what was copied (formulas, values, formats,
// notes, validation, column widths), combine it with what is already there (add, subtract,
// multiply, divide), skip blank source cells, transpose, or paste links back to the source.

import type { CellStyle, CommentThread, DataValidation, Range, Raw, Sheet } from './types';
import { cellKey, colToLetters, newId, quoteSheetName } from './address';
import { setCells, type CellUpdate } from './workbook';
import { isFormula, shiftFormula } from './formula/parser';

export type PasteWhat =
  | 'all' | 'formulas' | 'values' | 'formats' | 'notes' | 'validation' | 'colWidths'
  | 'allExceptBorders' | 'formulasAndNumberFormats' | 'valuesAndNumberFormats';
export type PasteOp = 'none' | 'add' | 'subtract' | 'multiply' | 'divide';

export interface PasteOptions {
  what: PasteWhat;
  op: PasteOp;
  skipBlanks: boolean;
  transpose: boolean;
  /** Paste Link: formulas pointing back at the copied cells instead of their contents */
  link?: boolean;
}

export const PASTE_WHAT_LABELS: [PasteWhat, string][] = [
  ['all', 'All'],
  ['formulas', 'Formulas'],
  ['values', 'Values'],
  ['formats', 'Formats'],
  ['notes', 'Notes and comments'],
  ['validation', 'Validation'],
  ['colWidths', 'Column widths'],
  ['allExceptBorders', 'All except borders'],
  ['formulasAndNumberFormats', 'Formulas and number formats'],
  ['valuesAndNumberFormats', 'Values and number formats'],
];
export const PASTE_OP_LABELS: [PasteOp, string][] = [['none', 'None'], ['add', 'Add'], ['subtract', 'Subtract'], ['multiply', 'Multiply'], ['divide', 'Divide']];

/** What was copied, captured when it was copied. */
export interface CopiedBlock {
  sheetId: string;
  sheetName: string;
  range: Range;
  rows: Raw[][];                               // as typed (formulas included)
  values: Raw[][];                             // what the cells showed
  styles: (CellStyle | undefined)[][];
  notes: (string | undefined)[][];
  comments: (CommentThread | undefined)[][];
  validations: DataValidation[];               // ranges relative to the copied block's top-left
  colWidths: (number | undefined)[];
}

const blank = (v: Raw | undefined) => v === null || v === undefined || v === '';
const OP_SIGN: Record<Exclude<PasteOp, 'none'>, string> = { add: '+', subtract: '-', multiply: '*', divide: '/' };

/** Combine a pasted value with what the target cell holds (Paste Special operations). */
function combine(dest: Raw, src: Raw, srcVal: Raw, op: Exclude<PasteOp, 'none'>): Raw | undefined {
  const sign = OP_SIGN[op];
  const srcExpr = isFormula(src) ? `(${(src as string).slice(1)})` : typeof srcVal === 'number' ? String(srcVal) : blank(srcVal) ? '0' : null;
  if (srcExpr === null) return blank(dest) ? srcVal : undefined;   // text never takes part in arithmetic; it fills only empty cells
  if (isFormula(dest)) return `=(${(dest as string).slice(1)})${sign}${srcExpr}`;
  if (typeof dest === 'string' && dest !== '') return undefined;
  const d = typeof dest === 'number' ? dest : dest === true ? 1 : 0;
  if (isFormula(src)) return `=${d}${sign}${srcExpr}`;
  const x = Number(srcExpr);
  if (op === 'divide' && x === 0) return `=${d}/0`;
  const r = op === 'add' ? d + x : op === 'subtract' ? d - x : op === 'multiply' ? d * x : d / x;
  return parseFloat(r.toPrecision(15));
}

function withoutBorders(st: CellStyle | undefined): CellStyle | undefined {
  if (!st) return st;
  const { bd: _bd, bds: _bds, dg: _dg, ...rest } = st;
  return Object.keys(rest).length ? rest : undefined;
}

/** Paste a copied block into `target` with its top-left at (r0, c0). */
export function pasteSpecial(target: Sheet, r0: number, c0: number, data: CopiedBlock, opts: PasteOptions): Sheet {
  const { what, op, skipBlanks, transpose } = opts;
  const h = data.rows.length, w = data.rows[0]?.length ?? 0;
  const updates: CellUpdate[] = [];
  const styles = { ...target.styles };
  let notes = target.notes, comments = target.comments;
  const content = opts.link || ['all', 'formulas', 'values', 'allExceptBorders', 'formulasAndNumberFormats', 'valuesAndNumberFormats'].includes(what);
  const asValues = what === 'values' || what === 'valuesAndNumberFormats';
  const formats = what === 'all' || what === 'formats' || what === 'allExceptBorders';
  const numberFormats = what === 'formulasAndNumberFormats' || what === 'valuesAndNumberFormats';
  const notesToo = what === 'all' || what === 'notes';
  const prefix = data.sheetId === target.id ? '' : quoteSheetName(data.sheetName) + '!';

  for (let i = 0; i < h; i++) for (let j = 0; j < w; j++) {
    const src = data.rows[i][j], val = data.values[i]?.[j] ?? src;
    if (skipBlanks && blank(src)) continue;
    const r = r0 + (transpose ? j : i), c = c0 + (transpose ? i : j);
    const sr = data.range.r1 + i, sc = data.range.c1 + j;
    if (content) {
      let v: Raw | undefined;
      if (opts.link) v = `=${prefix}${colToLetters(sc)}${sr + 1}`;
      else if (asValues) v = val;
      else v = isFormula(src) ? shiftFormula(src as string, r - sr, c - sc) : src;
      if (op !== 'none' && !opts.link) v = combine(target.rows[r]?.[c] ?? null, asValues ? val : v ?? null, val, op);
      if (v !== undefined) updates.push({ r, c, v });
    }
    const k = cellKey(r, c), st = data.styles[i]?.[j];
    if (formats) {
      const next = what === 'allExceptBorders' ? { ...withoutBorders(st), bd: target.styles[k]?.bd, bds: target.styles[k]?.bds } : st;
      const clean = next && Object.fromEntries(Object.entries(next).filter(([, x]) => x !== undefined));
      if (clean && Object.keys(clean).length) styles[k] = clean as CellStyle; else delete styles[k];
    } else if (numberFormats && st?.nf) styles[k] = { ...(styles[k] ?? {}), nf: st.nf };
    if (notesToo) {
      const n = data.notes[i]?.[j], cm = data.comments[i]?.[j];
      if (n !== undefined) notes = { ...(notes ?? {}), [k]: n };
      if (cm !== undefined) comments = { ...(comments ?? {}), [k]: { ...cm, id: newId('cm') } };
    }
  }

  let next: Sheet = setCells({ ...target, styles, notes, comments }, updates);
  if (what === 'all' || what === 'validation') {
    const added: DataValidation[] = data.validations.map(v => {
      const rr = v.range;
      const range = transpose
        ? { r1: r0 + rr.c1, c1: c0 + rr.r1, r2: r0 + rr.c2, c2: c0 + rr.r2 }
        : { r1: r0 + rr.r1, c1: c0 + rr.c1, r2: r0 + rr.r2, c2: c0 + rr.c2 };
      return { ...v, id: newId('dv'), range };
    });
    if (added.length) next = { ...next, validations: [...(next.validations ?? []), ...added] };
  }
  if (what === 'colWidths') {
    const cw = { ...next.colWidths };
    data.colWidths.forEach((x, j) => { if (x !== undefined) cw[c0 + j] = x; else delete cw[c0 + j]; });
    next = { ...next, colWidths: cw };
  }
  return next;
}

/** The validations of a sheet that touch a copied range, clipped to it and made relative to its top-left. */
export function copiedValidations(sheet: Sheet, range: Range): DataValidation[] {
  const out: DataValidation[] = [];
  for (const v of sheet.validations ?? []) {
    const r1 = Math.max(v.range.r1, range.r1), r2 = Math.min(v.range.r2, range.r2);
    const c1 = Math.max(v.range.c1, range.c1), c2 = Math.min(v.range.c2, range.c2);
    if (r1 > r2 || c1 > c2) continue;
    out.push({ ...v, range: { r1: r1 - range.r1, c1: c1 - range.c1, r2: r2 - range.r1, c2: c2 - range.c1 } });
  }
  return out;
}
