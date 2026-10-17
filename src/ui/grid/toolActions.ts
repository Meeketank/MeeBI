// Group/outline, table Total Row and Watch Window actions, shared by the
// ribbon, the grid's +/- buttons, macros and plain-English commands.

import { create } from 'zustand';
import { useStore } from '../../store/store';
import type { Range, Table, TotalFn } from '../../engine/types';
import { group, ungroup, outlineGroups, groupAt, groupsEndingAt, setCollapsed, showLevel, clearOutline, type Axis } from '../../engine/outline';
import { setTotalRow, setTotalFn } from '../../engine/tableTotals';
import { MAX_ROWS_PER_STEP } from '../../engine/bigRows';
import { parseRange, parseA1 } from '../../engine/address';

const st = () => useStore.getState();
const active = () => st().wb.sheets.find(s => s.id === st().activeSheetId)!;
const span = (rg: Range, axis: Axis): [number, number] => (axis === 'rows' ? [rg.r1, rg.r2] : [rg.c1, rg.c2]);

/** Rows when the selection is whole columns, else rows (Excel asks; this guesses like its default). */
export function axisOf(rg: Range): Axis {
  const sh = active();
  return rg.r1 === 0 && rg.r2 >= sh.rowCount - 1 && !(rg.c1 === 0 && rg.c2 >= sh.colCount - 1) ? 'cols' : 'rows';
}

function rangeOr(a1?: string): Range {
  if (!a1) return st().selectedRange();
  // "3:8" rows or "C:E" columns
  const rows = /^(\d+):(\d+)$/.exec(a1.trim()), cols = /^([A-Z]+):([A-Z]+)$/i.exec(a1.trim());
  if (rows) return { r1: +rows[1] - 1, c1: 0, r2: +rows[2] - 1, c2: active().colCount - 1 };
  if (cols) { const a = parseA1(cols[1] + '1')!, b = parseA1(cols[2] + '1')!; return { r1: 0, c1: a.c, r2: active().rowCount - 1, c2: b.c }; }
  const rg = parseRange(a1) ?? (() => { const a = parseA1(a1); return a ? { r1: a.r, c1: a.c, r2: a.r, c2: a.c } : null; })();
  if (rg) return rg;
  throw new Error(`Bad range "${a1}"`);
}

export function groupSelection(axis?: Axis, a1?: string) {
  const rg = rangeOr(a1), ax = axis ?? axisOf(rg);
  const [a, b] = span(rg, ax);
  if (ax === 'rows' && b - a + 1 > MAX_ROWS_PER_STEP && st().wb.tables.some(t => t.big && t.sheetId === active().id)) { st().toast(`Group up to ${MAX_ROWS_PER_STEP.toLocaleString()} rows of a big table at a time.`, 'info'); return; }
  st().updateSheet(active().id, s => group(s, ax, a, b), ax === 'rows' ? 'Group rows' : 'Group columns');
}
export function ungroupSelection(axis?: Axis, a1?: string) {
  const rg = rangeOr(a1), ax = axis ?? axisOf(rg);
  const [a, b] = span(rg, ax);
  st().updateSheet(active().id, s => ungroup(s, ax, a, b), ax === 'rows' ? 'Ungroup rows' : 'Ungroup columns');
}

/** Hide (collapse) or show (expand) the group at the selection: inside it, or on its summary row. */
export function showDetail(show: boolean, axis?: Axis, a1?: string): boolean {
  const rg = rangeOr(a1), ax = axis ?? axisOf(rg);
  const sh = active();
  const [a] = span(rg, ax);
  const g = groupsEndingAt(sh, ax, a).pop() ?? groupAt(sh, ax, a);
  if (!g) return false;
  st().updateSheet(sh.id, s => setCollapsed(s, ax, g, !show), show ? 'Show detail' : 'Hide detail');
  return true;
}
export function toggleGroup(axis: Axis, g: { start: number; end: number; level: number; collapsed: boolean }) {
  st().updateSheet(active().id, s => setCollapsed(s, axis, g, !g.collapsed), g.collapsed ? 'Show detail' : 'Hide detail');
}
export function outlineLevel(n: number, axis: Axis = 'rows') {
  st().updateSheet(active().id, s => showLevel(s, axis, n), `Show outline level ${n}`);
}
export function clearAllOutline() {
  st().updateSheet(active().id, s => clearOutline(clearOutline(s, 'rows'), 'cols'), 'Clear outline');
}
export const hasOutline = () => { const s = active(); return !!(outlineGroups(s, 'rows').length || outlineGroups(s, 'cols').length); };

/** The table at the cursor, or by name. */
export function tableFor(name?: string): Table | undefined {
  const { wb } = st();
  if (name) return wb.tables.find(t => t.name.toLowerCase() === name.toLowerCase());
  const rg = st().selectedRange(), sid = st().activeSheetId;
  return wb.tables.find(t => t.sheetId === sid && rg.r1 >= t.headerRow && rg.r1 <= t.endRow + (t.totals ? 1 : 0) && rg.c1 >= t.c1 && rg.c1 <= t.c2)
    ?? (wb.tables.filter(t => t.sheetId === sid).length === 1 ? wb.tables.find(t => t.sheetId === sid) : undefined);
}
const headersOf = (t: Table) => st().engine.tableInfo(t)?.headers ?? [];
const valueAt = (t: Table) => (r: number, c: number) => st().engine.getValue(t.sheetId, r, c);

/** Turn a table's Total Row on or off (toggle when `on` is left out). */
export function totalRow(t: Table, on?: boolean) {
  const want = on ?? !t.totals;
  st().commit(want ? 'Total row' : 'Remove total row', wb => setTotalRow(wb, t.id, want, headersOf(t), valueAt(t)));
}
export function totalFor(t: Table, column: string, fn: TotalFn) {
  const h = headersOf(t);
  if (!h.some(x => x.toLowerCase() === column.toLowerCase())) throw new Error(`Table ${t.name} has no column "${column}"`);
  st().commit('Total row', wb => setTotalFn(wb, t.id, h, column, fn, valueAt(t)));
}

// Watch Window: open state is per window; the watched cells are saved with the workbook
export const useWatch = create<{ open: boolean; set(open: boolean): void }>(set => ({ open: false, set: open => set({ open }) }));
export function addWatch(a1?: string) {
  const rg = rangeOr(a1), sid = st().activeSheetId;
  const have = st().wb.watches ?? [];
  const add: { sheetId: string; r: number; c: number }[] = [];
  for (let r = rg.r1; r <= Math.min(rg.r2, rg.r1 + 49); r++) for (let c = rg.c1; c <= Math.min(rg.c2, rg.c1 + 49); c++) {
    if (!have.some(w => w.sheetId === sid && w.r === r && w.c === c) && add.length < 100) add.push({ sheetId: sid, r, c });
  }
  if (add.length) st().commit('Add watch', wb => ({ ...wb, watches: [...(wb.watches ?? []), ...add] }));
  useWatch.getState().set(true);
  return add.length;
}
export function removeWatch(i: number) {
  st().commit('Delete watch', wb => ({ ...wb, watches: (wb.watches ?? []).filter((_, j) => j !== i) }));
}
