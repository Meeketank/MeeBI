// Filter views (like Google Sheets): saved, named filter and sort states per
// sheet. Showing a view puts its filter on the sheet and applies its sort; the
// sheet's own filter is kept aside (`baseFilter`) and comes back, unchanged,
// when the view is closed. While a view is shown, the filter buttons edit the
// view (its live state is `sheet.filter`), and a sort of its rows is saved
// with it.

import type { AutoFilter, FilterView, Range, Sheet, Value } from './types';
import { newId } from './address';
import { sortRange, uniqueName, type SortKey } from './workbook';

/** The sheet's filter views, the shown one brought up to date with the filter on the sheet. */
export function filterViewsOf(sheet: Sheet): FilterView[] {
  const views = sheet.filterViews ?? [];
  if (!sheet.activeFilterView || !sheet.filter) return views;
  return views.map(v => (v.id === sheet.activeFilterView && v.filter !== sheet.filter ? { ...v, filter: sheet.filter! } : v));
}

export function activeFilterView(sheet: Sheet): FilterView | undefined {
  return sheet.activeFilterView ? filterViewsOf(sheet).find(v => v.id === sheet.activeFilterView) : undefined;
}

/** The sheet's own filter (the default one), whether or not a filter view is shown. */
export function defaultFilter(sheet: Sheet): AutoFilter | undefined {
  return sheet.activeFilterView ? sheet.baseFilter ?? undefined : sheet.filter;
}

/** Close the shown filter view (saving its live state) and put the default filter back. */
export function closeFilterView(sheet: Sheet): Sheet {
  if (!sheet.activeFilterView) return sheet;
  return { ...sheet, filterViews: filterViewsOf(sheet), filter: sheet.baseFilter ?? undefined, baseFilter: undefined, activeFilterView: undefined };
}

/** Rows a view's sort reorders: everything under the header of its filter range. */
const sortArea = (f: AutoFilter): Range => f.range;

/**
 * Show a filter view (or none, with null): its filter goes on the sheet and its
 * sort is applied to the rows. The default filter is kept and not changed.
 */
export function showFilterView(sheet: Sheet, id: string | null, valueOf: (r: number, c: number) => Value): Sheet {
  let s = closeFilterView(sheet);
  if (!id) return s;
  const v = (s.filterViews ?? []).find(x => x.id === id);
  if (!v) return s;
  s = { ...s, baseFilter: s.filter ?? null, filter: v.filter, activeFilterView: v.id };
  if (v.sort?.length) s = sortRange(s, sortArea(v.filter), v.sort as SortKey[], true, valueOf);
  return s;
}

/**
 * A new filter view from the current filter (or, when the sheet has none, over
 * `range` with no conditions yet). It is shown straight away.
 */
export function createFilterView(sheet: Sheet, range: Range | null, name?: string): { sheet: Sheet; view: FilterView } | null {
  const from = sheet.filter ?? (range && range.r2 > range.r1 ? { range, criteria: {} } : null);
  if (!from) return null;
  const views = filterViewsOf(sheet);
  const view: FilterView = {
    id: newId('fv'),
    name: uniqueName(name?.trim() || `Filter ${views.length + 1}`, views.map(v => v.name)),
    filter: { range: { ...from.range }, criteria: { ...from.criteria } },
    sort: activeFilterView(sheet)?.sort,
  };
  const base = closeFilterView(sheet);
  return { sheet: { ...base, filterViews: [...(base.filterViews ?? []), view], baseFilter: base.filter ?? null, filter: view.filter, activeFilterView: view.id }, view };
}

export function renameFilterView(sheet: Sheet, id: string, name: string): Sheet {
  const n = name.trim();
  const views = filterViewsOf(sheet);
  if (!n || !views.some(v => v.id === id)) return sheet;
  return { ...sheet, filterViews: views.map(v => (v.id === id ? { ...v, name: uniqueName(n, views.filter(x => x.id !== id).map(x => x.name)) } : v)) };
}

export function deleteFilterView(sheet: Sheet, id: string): Sheet {
  const s = sheet.activeFilterView === id ? closeFilterView(sheet) : sheet;
  const views = (s.filterViews ?? []).filter(v => v.id !== id);
  return { ...s, filterViews: views.length ? views : undefined };
}

/** Make a copy of a view (Google Sheets' Duplicate). */
export function duplicateFilterView(sheet: Sheet, id: string): Sheet {
  const views = filterViewsOf(sheet);
  const v = views.find(x => x.id === id);
  if (!v) return sheet;
  const copy: FilterView = { ...v, id: newId('fv'), name: uniqueName(`Copy of ${v.name}`, views.map(x => x.name)) };
  return { ...sheet, filterViews: [...views, copy] };
}

/** A sort of the shown view's rows is saved with the view. */
export function rememberViewSort(sheet: Sheet, range: Range, keys: SortKey[]): Sheet {
  const v = activeFilterView(sheet);
  if (!v) return sheet;
  const f = v.filter.range;
  const inside = range.c1 >= f.c1 && range.c2 <= f.c2 && range.r1 >= f.r1 && range.r1 <= f.r1 + 1 && range.r2 <= f.r2 + 1;
  if (!inside) return sheet;
  return { ...sheet, filterViews: filterViewsOf(sheet).map(x => (x.id === v.id ? { ...x, sort: keys.map(k => ({ col: k.col, asc: k.asc })) } : x)) };
}
