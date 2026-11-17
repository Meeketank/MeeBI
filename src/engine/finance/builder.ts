// Shared building blocks for the ready-made sheets: a cell-by-cell builder,
// the modelling colours (blue inputs on light yellow) and number formats.

import type { CellStyle, DataValidation, Raw, Sheet, Workbook } from '../types';
import { isError } from '../types';
import { createSheet, createWorkbook, DEFAULT_COL_WIDTH, DEFAULT_ROW_HEIGHT } from '../workbook';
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
    return quietBlanks(fitText({ ...sh, styles: this.styles, colWidths: { ...widths }, rowHeights: { 0: 32 }, freeze: freeze ?? { rows: 0, cols: 0 }, validations: this.validations.length ? this.validations : undefined, notes: Object.keys(this.notes).length ? this.notes : undefined, showGridlines: false }));
  }
}

// ── text that fits ──────────────────────────────────────────────────────

/** About how wide `text` draws, in pixels, at `fs` points (the grid draws 11 pt as 13 px Inter). */
export function textWidth(text: string, fs = 11, bold = false): number {
  const em = fs * 1.2;
  let w = 0;
  for (const ch of text) w += ch === ' ' ? 0.28 : /[A-Z0-9%#@MW]/.test(ch) ? 0.64 : /[iljtf.,:;'|!()\/]/.test(ch) ? 0.32 : 0.54;
  return w * em * (bold ? 1.08 : 1);
}

/** The lines `text` takes when wrapped to `width` pixels. */
export function wrappedLines(text: string, width: number, fs = 11, bold = false): number {
  let lines = 0;
  for (const para of text.split('\n')) {
    let line = 0;
    lines++;
    for (const word of para.split(/\s+/).filter(Boolean)) {
      const w = textWidth(word, fs, bold), gap = line ? textWidth(' ', fs, bold) : 0;
      if (line && line + gap + w > width) { lines++; line = 0; }
      if (w > width) { lines += Math.ceil(w / width) - 1; line = w % width; } else line += (line ? gap : 0) + w;
    }
  }
  return Math.max(1, lines);
}

const PAD = 12;   // the grid's padding inside a cell, both sides
const lineHeight = (fs: number) => Math.round(fs * 1.2 * 1.3);

/**
 * No text cut off in a ready-made sheet: a heading that wraps gets a row tall enough for all its
 * lines ("Income tax withheld" over two lines, not one and a half), and a label that runs into a
 * filled neighbour widens its column a little, or wraps when it would need too much.
 */
export function fitText(sheet: Sheet): Sheet {
  const widths = { ...sheet.colWidths }, heights = { ...sheet.rowHeights }, styles = { ...sheet.styles };
  const merged = (r: number, c: number) => sheet.merges.some(m => r >= m.r1 && r <= m.r2 && c >= m.c1 && c <= m.c2);
  const filled = (r: number, c: number) => c >= 0 && sheet.rows[r]?.[c] !== null && sheet.rows[r]?.[c] !== undefined && sheet.rows[r]?.[c] !== '';
  const width = (c: number) => widths[c] ?? DEFAULT_COL_WIDTH;
  // first widen where a short widening is enough, then size the rows for every wrapped cell
  for (let r = 0; r < sheet.rows.length; r++) {
    const row = sheet.rows[r] ?? [];
    for (let c = 0; c < row.length; c++) {
      const v = row[c];
      if (typeof v !== 'string' || !v || v[0] === '=' || merged(r, c)) continue;
      const st = styles[`${r}:${c}`];
      if (st?.wrap) continue;
      const need = textWidth(v, st?.fs, st?.b) + PAD;
      if (need <= width(c)) continue;
      const right = st?.ha === 'right', centre = st?.ha === 'center';
      // text spills into the next cell when that one is empty; only a filled neighbour cuts it off
      const blocked = centre ? filled(r, c - 1) || filled(r, c + 1) : right ? c > 0 && filled(r, c - 1) : filled(r, c + 1);
      if (!blocked) continue;
      if (need <= 240 && !(st?.b && st?.bg)) widths[c] = Math.ceil(need);
      else styles[`${r}:${c}`] = { ...st, wrap: true };
    }
  }
  for (const k in styles) {
    const st = styles[k];
    if (!st.wrap) continue;
    const [r, c] = k.split(':').map(Number);
    const v = sheet.rows[r]?.[c];
    if (typeof v !== 'string' || !v || v[0] === '=' || merged(r, c)) continue;
    const fs = st.fs ?? 11;
    // a wrapped cell breaks between words: the longest word still has to fit on a line
    const word = Math.max(...v.split(/\s+/).map(w => textWidth(w, fs, st.b))) + PAD;
    if (word > width(c)) widths[c] = Math.ceil(Math.min(240, word));
    const lines = wrappedLines(v, width(c) - PAD, fs, st.b);
    const h = lines * lineHeight(fs) + 8;
    if (h > (heights[r] ?? DEFAULT_ROW_HEIGHT)) heights[r] = h;
  }
  return { ...sheet, colWidths: widths, rowHeights: heights, styles };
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
