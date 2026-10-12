// Changing a big table from the grid: each change becomes a step in the workbook (so undo, redo
// and autosave work as on any sheet), then runs on DuckDB's copy of the rows, and the preview
// rows in the table's sheet catch up so formulas and the model see the change.

import { useStore } from '../../store/store';
import type { BigEdit, Raw, Table, Workbook } from '../../engine/types';
import { newId } from '../../engine/address';
import { withBigEdit, nextRid, fitsType, typeKind } from '../../engine/bigEdits';
import { BIG_PREVIEW_ROWS, readyBig } from '../../io/bigTables';

type Step = { [K in BigEdit['op']]: Omit<Extract<BigEdit, { op: K }>, 'id'> }[BigEdit['op']];

const tableOf = (id: string) => useStore.getState().wb.tables.find(t => t.id === id);

/** Why a big table read from the file per query can't be edited, and what to do. */
export const NOT_EDITABLE = (fileName: string) =>
  `${fileName} is read from the file on each query, so it can't be edited in this tab. That happens when this browser has no storage for the app's database (or the app is already open in another tab) and the file is too big for memory. Close the other tab and reload, or filter or summarise it into a smaller table to edit that.`;

/** Why a value can't go in a column, or null when it fits. */
export function misfit(v: Raw, col: { name: string; type: string }): string | null {
  if (fitsType(v, col.type)) return null;
  const kind = typeKind(col.type);
  return `${col.name} holds ${kind === 'number' ? 'numbers' : kind === 'date' ? 'dates' : 'TRUE or FALSE'}, so "${String(v)}" can't go there.`;
}

/** The preview sheet with its header row changed to follow a column step. */
function followColumns(wb: Workbook, t: Table, e: Step): Workbook {
  if (e.op !== 'addColumn' && e.op !== 'renameColumn' && e.op !== 'dropColumn') return wb;
  const at = (name: string) => t.big!.columns.findIndex(c => c.name === name);
  let c2 = t.c2;
  const sheets = wb.sheets.map(sh => {
    if (sh.id !== t.sheetId) return sh;
    const rows = sh.rows.map(r => (r ? r.slice() : r));
    const head = (rows[t.headerRow] ??= []);
    if (e.op === 'addColumn') { c2 = t.c1 + t.big!.columns.length; head[c2] = e.name; }
    else if (e.op === 'renameColumn') head[t.c1 + at(e.from)] = e.to;
    else {
      const j = t.c1 + at(e.name);
      for (const r of rows) if (r && r.length > j) r.splice(j, 1);
      c2 = Math.max(t.c1, t.c2 - 1);
    }
    return { ...sh, rows, colCount: Math.max(sh.colCount, c2 + 1) };
  });
  return { ...wb, sheets, tables: wb.tables.map(x => (x.id === t.id ? { ...x, c2 } : x)) };
}

/**
 * Make a change: a step in the workbook, then on DuckDB's rows. If DuckDB turns it down the step is
 * taken back. Returns false when it didn't happen.
 */
export async function changeBig(tableId: string, step: Step, label: string): Promise<boolean> {
  const t = tableOf(tableId);
  if (!t?.big) return false;
  const s = useStore.getState();
  if (!t.big.inMemory) {
    s.toast(NOT_EDITABLE(t.big.fileName), 'error');
    return false;
  }
  const e = { ...step, id: newId('be') } as BigEdit;
  s.commit(label, wb => {
    const w = followColumns(wb, t, step);
    return { ...w, tables: w.tables.map(x => (x.id === t.id ? { ...x, big: withBigEdit(x.big!, e) } : x)) };
  });
  try {
    const now = tableOf(tableId)!;
    await readyBig(now);
    void refreshPreview(tableId);
    return true;
  } catch (err) {
    const last = useStore.getState().wb.tables.find(x => x.id === tableId)?.big?.edits?.at(-1);
    if (last?.id === e.id) useStore.getState().undo();
    useStore.getState().toast(`That change couldn't be made: ${(err as Error).message}`, 'error');
    return false;
  }
}

/** The next row id, for a row being added. */
export const newRowId = (t: Table) => nextRid(t.big!);

/** Bring the preview rows in the table's sheet in line with DuckDB's (not an undo step of its own). */
export async function refreshPreview(tableId: string): Promise<void> {
  const t = tableOf(tableId);
  if (!t?.big) return;
  const { bigPage } = await import('../../io/bigTables');
  const f = await bigPage(t, 0, BIG_PREVIEW_ROWS);
  const cur = tableOf(tableId);
  if (!cur || cur.big?.edits?.at(-1)?.id !== t.big.edits?.at(-1)?.id) return; // another change came in meanwhile
  useStore.getState().commitQuiet('Preview', wb => ({
    ...wb,
    sheets: wb.sheets.map(sh => {
      if (sh.id !== t.sheetId) return sh;
      const rows = sh.rows.slice(0, t.headerRow + 1);
      rows[t.headerRow] = t.big!.columns.map(c => c.name);
      f.rows.forEach((r, i) => { rows[t.headerRow + 1 + i] = r.slice(); });
      return { ...sh, rows, rowCount: Math.max(sh.rowCount, rows.length + 20) };
    }),
    tables: wb.tables.map(x => (x.id === t.id ? { ...x, endRow: t.headerRow + Math.max(1, f.rows.length), c2: t.c1 + Math.max(0, t.big!.columns.length - 1) } : x)),
  }));
}

/** A heading not used yet ("Column 9", "Notes 2"). */
export function freeName(t: Table, base: string): string {
  const taken = new Set(t.big!.columns.map(c => c.name.toLowerCase()));
  if (!taken.has(base.toLowerCase())) return base;
  for (let i = 2; ; i++) if (!taken.has(`${base} ${i}`.toLowerCase())) return `${base} ${i}`;
}
