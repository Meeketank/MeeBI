// wb.excel in macros: group/outline, table Total Rows, Watch Window and Evaluate Formula.

import { useUi } from '../store/ui';
import { useStore } from '../store/store';
import type { TotalFn } from '../engine/types';
import type { Axis } from '../engine/outline';
import { groupSelection, ungroupSelection, showDetail, outlineLevel, clearAllOutline, tableFor, totalRow, totalFor, addWatch, useWatch } from '../ui/grid/toolActions';
import { TOTAL_CODES } from '../engine/tableTotals';
import { parseA1 } from '../engine/address';

const FNS = new Set<string>([...Object.keys(TOTAL_CODES), 'none']);
const table = (name?: string) => {
  const t = tableFor(name);
  if (!t) throw new Error(name ? `No table called "${name}"` : 'Put the cursor in a table, or name the table');
  return t;
};

export function excelApi() {
  return {
    /** Group rows ("3:8") or columns ("C:E"), or the selection: wb.excel.group("3:8"). */
    group(a1?: string, axis?: Axis) { groupSelection(axis, a1); },
    ungroup(a1?: string, axis?: Axis) { ungroupSelection(axis, a1); },
    /** Hide the group at these rows (or its summary row). */
    collapse(a1?: string, axis?: Axis) { if (!showDetail(false, axis, a1)) throw new Error('There is no group there'); },
    expand(a1?: string, axis?: Axis) { if (!showDetail(true, axis, a1)) throw new Error('There is no group there'); },
    /** Excel's 1 2 3 outline buttons: show levels below n. */
    showLevel(n: number, axis: Axis = 'rows') { outlineLevel(n, axis); },
    clearOutline() { clearAllOutline(); },
    /** Table Total Row on or off: wb.excel.totalRow("Sales", true). */
    totalRow(name?: string, on = true) { totalRow(table(name), on); },
    /** What one column of the Total Row shows: sum, average, count, countNums, min, max, stdDev, var or none. */
    setTotal(name: string | undefined, column: string, fn: TotalFn) {
      if (!FNS.has(fn)) throw new Error(`Unknown total "${fn}"`);
      const t = table(name);
      if (!t.totals) totalRow(t, true);
      totalFor(tableFor(t.name)!, column, fn);
    },
    /** Add cells to the Watch Window and show it. */
    watch(a1?: string) { return addWatch(a1); },
    showWatchWindow(open = true) { useWatch.getState().set(open); },
    /** Open Evaluate Formula on a cell. */
    evaluate(a1?: string) {
      const s = useStore.getState();
      const a = a1 ? parseA1(a1) : null;
      if (a1 && !a) throw new Error(`Bad cell "${a1}"`);
      if (a) s.select(s.activeSheetId, a);
      useUi.getState().open('evaluate');
    },
  };
}
