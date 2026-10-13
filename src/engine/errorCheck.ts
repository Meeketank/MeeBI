// Background error checking (Excel's green triangles): a number stored as text, and a formula that
// doesn't match the formulas around it. Only cells being drawn are checked, so a 100k-row sheet
// costs no more than a small one; each check reads a handful of neighbouring cells.

import type { Raw, Sheet } from './types';
import { cellKey } from './address';
import { getRaw } from './workbook';
import { isFormula, shiftFormula, tokenize, type Token } from './formula/parser';

export type CellIssue =
  | { kind: 'numberAsText'; value: number }
  /** the formula differs from the matching formulas on both sides; `from` is where to copy the pattern from */
  | { kind: 'inconsistent'; from: 'above' | 'left'; formula: string };

const NUM_TEXT = /^\s*[-+]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][-+]?\d+)?\s*$/;
const GROUPED = /^\s*[-+]?\d{1,3}(?:,\d{3})+(?:\.\d+)?\s*$/;

/** The number a text holds when it is just a number written as text ("123", " 4.5", "1,250"), else null. */
export function textNumber(raw: Raw): number | null {
  if (typeof raw !== 'string' || isFormula(raw) || raw.trim() === '') return null;
  if (NUM_TEXT.test(raw)) { const n = Number(raw.trim()); return Number.isFinite(n) ? n : null; }
  if (GROUPED.test(raw)) { const n = Number(raw.trim().replace(/,/g, '')); return Number.isFinite(n) ? n : null; }
  return null;
}

// tokens of each formula text, kept while the same texts are drawn again
const tokenCache = new Map<string, Token[] | null>();
function tokensOf(formula: string): Token[] | null {
  let t = tokenCache.get(formula);
  if (t === undefined) {
    try { t = tokenize(formula.slice(1)); } catch { t = null; }
    if (tokenCache.size > 20_000) tokenCache.clear();
    tokenCache.set(formula, t);
  }
  return t;
}

/**
 * A formula's shape, the same for every cell of a filled-down (or across) column: relative
 * references become offsets from the cell (R[-1]C[0]), absolute ones stay where they are.
 */
export function formulaShape(formula: string, r: number, c: number): string {
  const toks = tokensOf(formula);
  if (!toks) return formula;
  let out = '';
  for (const t of toks) {
    if (t.t === 'ws') continue;
    if (t.t !== 'ref') { out += t.t === 'func' || t.t === 'name' || t.t === 'bool' ? t.s.toUpperCase() : t.s; continue; }
    const part = (p: typeof t.ref.a) =>
      (p.row === undefined ? '' : p.rowAbs ? `R${p.row}` : `R[${p.row - r}]`) + (p.col === undefined ? '' : p.colAbs ? `C${p.col}` : `C[${p.col - c}]`);
    out += (t.ref.sheet !== undefined ? t.ref.sheet.toLowerCase() + '!' : '') + part(t.ref.a) + (t.ref.b ? ':' + part(t.ref.b) : '') + (t.ref.spill ? '#' : '');
  }
  return out;
}

const formulaAt = (sheet: Sheet, r: number, c: number): string | null => {
  if (r < 0 || c < 0) return null;
  const v = getRaw(sheet, r, c);
  return isFormula(v) ? (v as string) : null;
};

/**
 * Whether the formula in (r, c) breaks the pattern of its neighbours: the cells on both sides (above
 * and below, or left and right) hold formulas of one shape and this cell's is different.
 */
function inconsistent(sheet: Sheet, r: number, c: number, f: string): CellIssue | null {
  const own = formulaShape(f, r, c);
  const pair = (r1: number, c1: number, r2: number, c2: number): string | null => {
    const a = formulaAt(sheet, r1, c1), b = formulaAt(sheet, r2, c2);
    if (!a || !b) return null;
    const sa = formulaShape(a, r1, c1);
    return sa === formulaShape(b, r2, c2) ? sa : null;
  };
  const v = pair(r - 1, c, r + 1, c);
  if (v !== null && v !== own) return { kind: 'inconsistent', from: 'above', formula: shiftFormula(formulaAt(sheet, r - 1, c)!, 1, 0) };
  const h = pair(r, c - 1, r, c + 1);
  if (h !== null && h !== own) return { kind: 'inconsistent', from: 'left', formula: shiftFormula(formulaAt(sheet, r, c - 1)!, 0, 1) };
  return null;
}

/** What error checking finds in a cell, or null (also when the cell was told to ignore it). */
export function cellIssue(sheet: Sheet, r: number, c: number): CellIssue | null {
  const raw = getRaw(sheet, r, c);
  if (raw === null || typeof raw === 'number' || typeof raw === 'boolean') return null;
  if (sheet.ignoredErrors?.[cellKey(r, c)]) return null;
  if (isFormula(raw)) return inconsistent(sheet, r, c, raw as string);
  const n = textNumber(raw);
  return n === null ? null : { kind: 'numberAsText', value: n };
}

/** A one-line description of the issue, for the warning button's menu. */
export function issueText(issue: CellIssue): string {
  return issue.kind === 'numberAsText' ? 'Number stored as text' : 'Inconsistent formula: the formulas next to it follow another pattern';
}
