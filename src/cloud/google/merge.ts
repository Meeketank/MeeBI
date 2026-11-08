// Two people editing the same Drive workbook at once: their changes are put together cell by cell,
// the way Google Sheets does, instead of one save replacing the other.
//
// `base` is the workbook as it was when this copy last matched Drive, `mine` is the open workbook
// and `theirs` is what is on Drive now. The result starts from theirs and adds every change made
// here since base: cell values, formats, column widths and row heights, new sheets, and anything
// else (reports, measures, names...) that only this copy changed. When both changed the same cell,
// this copy's value wins, because it is the newer edit on this screen and the next save shares it.

import type { Raw, Sheet, Workbook } from '../../engine/types';
import { eachIndex, setCells, type CellUpdate } from '../../engine/workbook';

const same = (a: unknown, b: unknown) => a === b || JSON.stringify(a) === JSON.stringify(b);

/** Cells whose value differs between two versions of a sheet. */
function changedCells(base: Sheet, mine: Sheet): CellUpdate[] {
  if (base.rows === mine.rows) return [];
  const out: CellUpdate[] = [];
  const rows = new Set<number>();
  eachIndex(base.rows, (_r, i) => { rows.add(i); });
  eachIndex(mine.rows, (_r, i) => { rows.add(i); });
  for (const r of rows) {
    const a = base.rows[r], b = mine.rows[r];
    if (a === b) continue;
    const cols = new Set<number>();
    eachIndex(a, (_v, c) => { cols.add(c); });
    eachIndex(b, (_v, c) => { cols.add(c); });
    for (const c of cols) {
      const va: Raw = a?.[c] ?? null, vb: Raw = b?.[c] ?? null;
      if (va !== vb) out.push({ r, c, v: vb });
    }
  }
  return out;
}

/** Keys of a record that changed between base and mine, applied onto theirs. */
function mergeRecord<T>(base: Record<string | number, T> | undefined, mine: Record<string | number, T> | undefined, theirs: Record<string | number, T> | undefined): Record<string | number, T> | undefined {
  if (base === mine) return theirs;
  const out: Record<string | number, T> = { ...(theirs ?? {}) };
  const keys = new Set([...Object.keys(base ?? {}), ...Object.keys(mine ?? {})]);
  let changed = false;
  for (const k of keys) {
    const a = base?.[k], b = mine?.[k];
    if (same(a, b)) continue;
    changed = true;
    if (b === undefined) delete out[k]; else out[k] = b;
  }
  return changed ? out : theirs;
}

function mergeSheet(base: Sheet, mine: Sheet, theirs: Sheet): Sheet {
  if (base === mine) return theirs;
  let out = theirs;
  const cells = changedCells(base, mine);
  if (cells.length) out = setCells(out, cells);
  const styles = mergeRecord(base.styles, mine.styles, out.styles);
  const colWidths = mergeRecord(base.colWidths, mine.colWidths, out.colWidths);
  const rowHeights = mergeRecord(base.rowHeights, mine.rowHeights, out.rowHeights);
  const hiddenRows = mergeRecord(base.hiddenRows, mine.hiddenRows, out.hiddenRows);
  const hiddenCols = mergeRecord(base.hiddenCols, mine.hiddenCols, out.hiddenCols);
  const notes = mergeRecord(base.notes, mine.notes, out.notes);
  const links = mergeRecord(base.links, mine.links, out.links);
  out = { ...out, styles: styles ?? {}, colWidths: colWidths ?? {}, rowHeights: rowHeights ?? {}, hiddenRows: hiddenRows ?? {}, hiddenCols: hiddenCols ?? {}, notes, links };
  // everything else on the sheet (name, freeze, filter, charts...): this copy's version when it changed here
  const skip = new Set(['rows', 'styles', 'colWidths', 'rowHeights', 'hiddenRows', 'hiddenCols', 'notes', 'links', 'rowCount', 'colCount']);
  const patch: Record<string, unknown> = {};
  for (const k of Object.keys({ ...base, ...mine }) as (keyof Sheet)[]) {
    if (skip.has(k)) continue;
    if (!same(base[k], mine[k])) patch[k] = mine[k];
  }
  return { ...out, ...patch, rowCount: Math.max(out.rowCount, mine.rowCount), colCount: Math.max(out.colCount, mine.colCount) } as Sheet;
}

/** Put this copy's changes since `base` on top of `theirs` (see the top of this file). */
export function mergeWorkbooks(base: Workbook, mine: Workbook, theirs: Workbook): Workbook {
  if (base === mine) return { ...theirs, id: mine.id };
  const baseById = new Map(base.sheets.map(s => [s.id, s]));
  const theirsById = new Map(theirs.sheets.map(s => [s.id, s]));
  const sheets: Sheet[] = [];
  for (const t of theirs.sheets) {
    const b = baseById.get(t.id), m = mine.sheets.find(s => s.id === t.id);
    if (b && !m) continue;                 // deleted here
    sheets.push(b && m ? mergeSheet(b, m, t) : t);
  }
  // sheets added here go in where they are in this copy
  mine.sheets.forEach((m, i) => {
    if (theirsById.has(m.id) || baseById.has(m.id)) return;
    sheets.splice(Math.min(i, sheets.length), 0, m);
  });
  const out: Record<string, unknown> = { ...theirs, sheets };
  for (const k of Object.keys({ ...base, ...mine }) as (keyof Workbook)[]) {
    if (k === 'sheets' || k === 'id') continue;
    if (!same(base[k], mine[k])) out[k] = mine[k];
  }
  out.id = mine.id;
  return out as unknown as Workbook;
}
