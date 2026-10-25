// Group and outline (Data > Group): rows or columns get an outline level
// (1 to 7, like Excel). A run of rows at a level or deeper is one group; its
// summary row is the one just below it (just right of it for columns),
// where the +/- button sits. Collapsing hides the group's rows; a group is
// collapsed when all its rows are hidden.

import type { Sheet } from './types';

export type Axis = 'rows' | 'cols';
export interface OutlineGroup { start: number; end: number; level: number; collapsed: boolean }
export const MAX_OUTLINE = 7;

const levelsOf = (sheet: Sheet, axis: Axis) => (axis === 'rows' ? sheet.rowLevels : sheet.colLevels) ?? {};
const hiddenOf = (sheet: Sheet, axis: Axis) => (axis === 'rows' ? sheet.hiddenRows : sheet.hiddenCols);

function withLevels(sheet: Sheet, axis: Axis, levels: Record<number, number>): Sheet {
  const clean: Record<number, number> = {};
  for (const [k, v] of Object.entries(levels)) if (v > 0) clean[+k] = Math.min(MAX_OUTLINE, v);
  const val = Object.keys(clean).length ? clean : undefined;
  return axis === 'rows' ? { ...sheet, rowLevels: val } : { ...sheet, colLevels: val };
}
function withHidden(sheet: Sheet, axis: Axis, hidden: Record<number, boolean>): Sheet {
  return axis === 'rows' ? { ...sheet, hiddenRows: hidden } : { ...sheet, hiddenCols: hidden };
}

/** Group rows (or columns) a..b one level deeper. */
export function group(sheet: Sheet, axis: Axis, a: number, b: number): Sheet {
  const lv = { ...levelsOf(sheet, axis) };
  for (let i = Math.min(a, b); i <= Math.max(a, b); i++) lv[i] = Math.min(MAX_OUTLINE, (lv[i] ?? 0) + 1);
  return withLevels(sheet, axis, lv);
}

/** Take rows (or columns) a..b out of one level of grouping; they show again when they leave every group. */
export function ungroup(sheet: Sheet, axis: Axis, a: number, b: number): Sheet {
  const lv = { ...levelsOf(sheet, axis) };
  const hidden = { ...hiddenOf(sheet, axis) };
  for (let i = Math.min(a, b); i <= Math.max(a, b); i++) {
    if (!lv[i]) continue;
    lv[i]--;
    if (!lv[i]) delete hidden[i];
  }
  return withHidden(withLevels(sheet, axis, lv), axis, hidden);
}

/** Every group, outer ones first. */
export function outlineGroups(sheet: Sheet, axis: Axis): OutlineGroup[] {
  const lv = levelsOf(sheet, axis);
  const hidden = hiddenOf(sheet, axis);
  const idx = Object.keys(lv).map(Number).filter(i => lv[i] > 0).sort((x, y) => x - y);
  if (!idx.length) return [];
  const max = Math.max(...idx.map(i => lv[i]));
  const out: OutlineGroup[] = [];
  for (let L = 1; L <= max; L++) {
    let start = -1, prev = -2;
    const close = () => {
      if (start < 0) return;
      let all = true;
      for (let i = start; i <= prev; i++) if (!hidden[i]) { all = false; break; }
      out.push({ start, end: prev, level: L, collapsed: all });
    };
    for (const i of idx) {
      if (lv[i] < L) continue;
      if (i !== prev + 1) { close(); start = i; }
      prev = i;
    }
    close();
  }
  return out;
}

/** Deepest outline level used (0 when nothing is grouped). */
export function outlineDepth(sheet: Sheet, axis: Axis): number {
  return Math.max(0, ...Object.values(levelsOf(sheet, axis)));
}

/** Groups whose summary row (or column) is `at`: the +/- buttons drawn there. */
export function groupsEndingAt(sheet: Sheet, axis: Axis, at: number): OutlineGroup[] {
  return outlineGroups(sheet, axis).filter(g => g.end === at - 1);
}

/** Collapse (hide) or expand (show) one group (expanding shows everything inside it). */
export function setCollapsed(sheet: Sheet, axis: Axis, g: { start: number; end: number; level: number }, collapse: boolean): Sheet {
  const hidden = { ...hiddenOf(sheet, axis) };
  if (collapse) for (let i = g.start; i <= g.end; i++) hidden[i] = true;
  else for (let i = g.start; i <= g.end; i++) delete hidden[i];
  return withHidden(sheet, axis, hidden);
}

/** Excel's 1 2 3 buttons: show only outline levels below n (n = depth + 1 shows everything). */
export function showLevel(sheet: Sheet, axis: Axis, n: number): Sheet {
  const hidden = { ...hiddenOf(sheet, axis) };
  for (const g of outlineGroups(sheet, axis)) for (let i = g.start; i <= g.end; i++) delete hidden[i];
  for (const g of outlineGroups(sheet, axis)) if (g.level >= n) for (let i = g.start; i <= g.end; i++) hidden[i] = true;
  return withHidden(sheet, axis, hidden);
}

/** Remove all grouping (and show the rows the outline had hidden). */
export function clearOutline(sheet: Sheet, axis: Axis): Sheet {
  const hidden = { ...hiddenOf(sheet, axis) };
  for (const g of outlineGroups(sheet, axis)) if (g.collapsed) for (let i = g.start; i <= g.end; i++) delete hidden[i];
  return withLevels(withHidden(sheet, axis, hidden), axis, {});
}

/** The group a row (or column) belongs to, deepest first; null when it is not grouped. */
export function groupAt(sheet: Sheet, axis: Axis, i: number): OutlineGroup | null {
  const gs = outlineGroups(sheet, axis).filter(g => i >= g.start && i <= g.end);
  return gs.length ? gs[gs.length - 1] : null;
}
