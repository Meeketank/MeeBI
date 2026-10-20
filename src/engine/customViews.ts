// Custom views (View > Custom Views, as in Excel): a named way of looking at a sheet — which rows
// and columns are hidden, the filter, the zoom and the selection — saved with the sheet and put
// back with one click.

import type { Sheet, CustomView, CellAddr } from './types';
import { newId } from './address';

const keysOf = (h: Record<number, boolean>) => Object.keys(h).filter(k => h[+k]).map(Number).sort((a, b) => a - b);
const toMap = (list: number[]) => Object.fromEntries(list.map(n => [n, true])) as Record<number, boolean>;

/** What the sheet looks like now, as a view called `name`. */
export function captureView(sheet: Sheet, name: string, zoom: number, selection: { anchor: CellAddr; focus: CellAddr }): CustomView {
  return {
    id: newId('cv'),
    name: name.trim(),
    hiddenRows: keysOf(sheet.hiddenRows),
    hiddenCols: keysOf(sheet.hiddenCols),
    ...(sheet.filter ? { filter: structuredClone(sheet.filter) } : {}),
    zoom,
    selection: { anchor: { ...selection.anchor }, focus: { ...selection.focus } },
  };
}

/** Add a view, replacing one with the same name (names are not case-sensitive, like Excel). */
export function saveView(sheet: Sheet, view: CustomView): Sheet {
  const views = sheet.views ?? [];
  const i = views.findIndex(v => v.name.toLowerCase() === view.name.toLowerCase());
  return { ...sheet, views: i >= 0 ? views.map((v, j) => (j === i ? { ...view, id: v.id } : v)) : [...views, view] };
}

export function deleteView(sheet: Sheet, id: string): Sheet {
  const views = (sheet.views ?? []).filter(v => v.id !== id);
  const next: Sheet = { ...sheet, views };
  if (!views.length) delete next.views;
  return next;
}

export function renameView(sheet: Sheet, id: string, name: string): Sheet {
  return { ...sheet, views: (sheet.views ?? []).map(v => (v.id === id ? { ...v, name: name.trim() } : v)) };
}

/**
 * The sheet as the view shows it: its hidden rows and columns and its filter. The zoom and the
 * selection are not part of the sheet; the caller sets them from the view.
 */
export function applyView(sheet: Sheet, view: CustomView): Sheet {
  const next: Sheet = { ...sheet, hiddenRows: toMap(view.hiddenRows), hiddenCols: toMap(view.hiddenCols) };
  if (view.filter) next.filter = structuredClone(view.filter);
  else delete next.filter;
  return next;
}

/** One line on what a view holds, for the list. */
export function describeView(v: CustomView): string {
  const parts: string[] = [];
  if (v.hiddenRows.length) parts.push(`${v.hiddenRows.length} hidden row${v.hiddenRows.length === 1 ? '' : 's'}`);
  if (v.hiddenCols.length) parts.push(`${v.hiddenCols.length} hidden column${v.hiddenCols.length === 1 ? '' : 's'}`);
  const crit = v.filter ? Object.keys(v.filter.criteria).length : 0;
  if (v.filter) parts.push(crit ? `filter on ${crit} column${crit === 1 ? '' : 's'}` : 'filter buttons');
  parts.push(`${Math.round(v.zoom * 100)}% zoom`);
  return parts.join(', ');
}
