// Checkbox cells (Excel's Insert → Checkbox). A cell format, not an object: the cell holds TRUE
// or FALSE like any other, formulas read it as such, and the grid draws a box that a click or
// Space ticks. An empty checkbox cell counts as unticked.

import type { CellAddr, Range, Sheet } from './types';
import { cellKey } from './address';
import { getRaw, getStyle, setCells, setStyles, usedExtent, type CellUpdate } from './workbook';

export const isCheckbox = (sheet: Sheet, r: number, c: number): boolean => !!getStyle(sheet, r, c)?.cb;

/** A selection's rows, with whole columns stopping at the data (a checkbox down a million rows helps no one). */
function rowsOf(sheet: Sheet, range: Range): Range {
  if (range.r2 - range.r1 < 10_000) return range;
  return { ...range, r2: Math.max(range.r1, Math.min(range.r2, usedExtent(sheet).rows - 1)) };
}

/** Insert → Checkbox: the range shows TRUE and FALSE as checkboxes, and its empty cells become FALSE. */
export function insertCheckboxes(sheet: Sheet, range: Range): Sheet {
  const rg = rowsOf(sheet, range);
  const upd: CellUpdate[] = [];
  for (let r = rg.r1; r <= rg.r2; r++) for (let c = rg.c1; c <= rg.c2; c++) {
    const raw = getRaw(sheet, r, c);
    if (raw === null || raw === '') upd.push({ r, c, v: false });
  }
  return setStyles(setCells(sheet, upd), rg, prev => ({ ...(prev || {}), cb: true }));
}

/** The checkbox cells among `cells` that a click can change: no formula in them, and TRUE, FALSE or empty. */
function tickable(sheet: Sheet, cells: CellAddr[]): CellAddr[] {
  return cells.filter(({ r, c }) => {
    if (!isCheckbox(sheet, r, c)) return false;
    const raw = getRaw(sheet, r, c);
    return raw === null || raw === '' || typeof raw === 'boolean';
  });
}

/**
 * Click or Space on checkbox cells: when every one is ticked they are all unticked, otherwise they
 * are all ticked (Excel's rule for several at once). Null when none of the cells is a checkbox.
 */
export function toggleCheckboxes(sheet: Sheet, cells: CellAddr[]): Sheet | null {
  const boxes = tickable(sheet, cells);
  if (!boxes.length) return null;
  const allOn = boxes.every(({ r, c }) => getRaw(sheet, r, c) === true);
  return setCells(sheet, boxes.map(({ r, c }) => ({ r, c, v: !allOn })));
}

/**
 * Delete on a range with checkboxes, like Excel: ticked boxes are unticked first; when none is
 * ticked the checkboxes themselves go (the format and the FALSE values). Other cells in the range
 * are cleared as usual. Null when the range has no checkbox, so the plain clear applies.
 */
export function deleteCheckboxes(sheet: Sheet, range: Range): Sheet | null {
  const rg = rowsOf(sheet, { ...range, r2: Math.min(range.r2, usedExtent(sheet).rows - 1), c2: Math.min(range.c2, Math.max(range.c1, usedExtent(sheet).cols - 1)) });
  const boxes: CellAddr[] = [], others: CellUpdate[] = [];
  for (let r = rg.r1; r <= rg.r2; r++) for (let c = rg.c1; c <= rg.c2; c++) {
    if (isCheckbox(sheet, r, c)) boxes.push({ r, c });
    else if (getRaw(sheet, r, c) !== null) others.push({ r, c, v: null });
  }
  if (!boxes.length) return null;
  const anyOn = boxes.some(({ r, c }) => getRaw(sheet, r, c) === true);
  if (anyOn) return setCells(sheet, [...others, ...boxes.filter(({ r, c }) => getRaw(sheet, r, c) === true).map(({ r, c }) => ({ r, c, v: false }))]);
  const x = setCells(sheet, [...others, ...boxes.filter(({ r, c }) => typeof getRaw(sheet, r, c) === 'boolean').map(({ r, c }) => ({ r, c, v: null }))]);
  const styles = { ...x.styles };
  for (const { r, c } of boxes) {
    const k = cellKey(r, c);
    const { cb: _cb, ...rest } = styles[k] ?? x.colStyles[c] ?? {};
    // a column-wide checkbox format stays on the column, so the cell says no to it
    if (x.colStyles[c]?.cb) styles[k] = { ...rest, cb: false };
    else if (Object.keys(rest).length) styles[k] = rest;
    else delete styles[k];
  }
  return { ...x, styles };
}
