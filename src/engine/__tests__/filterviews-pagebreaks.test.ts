import { describe, it, expect, beforeEach } from 'vitest';
import { createWorkbook, createSheet, insertOrDelete, DEFAULT_ROW_HEIGHT } from '../workbook';
import { createFilterView, showFilterView, renameFilterView, deleteFilterView, defaultFilter, filterViewsOf, rememberViewSort, duplicateFilterView } from '../filterViews';
import { paginate, splitAxis, insertPageBreak, removePageBreak, moveBreak, resetPageBreaks, pageContentHeight, defaultPageSetup } from '../pagination';
import { useStore } from '../../store/store';
import { workbookToBlob, workbookFromFile } from '../../io/persist';
import type { AutoFilter, Sheet, Workbook } from '../types';

const data = () => createSheet('S', [['Name', 'Qty'], ['b', 2], ['a', 3], ['c', 1]]);
const valueOf = (s: Sheet) => (r: number, c: number) => s.rows[r]?.[c] ?? null;
const RANGE = { r1: 0, c1: 0, r2: 3, c2: 1 };
const own: AutoFilter = { range: RANGE, criteria: { 0: { kind: 'values', values: ['a', 'b'] } } };

describe('filter views', () => {
  it('are made from the current filter, shown, and closed without touching the default filter', () => {
    const s0: Sheet = { ...data(), filter: own };
    const made = createFilterView(s0, null, 'Mine')!;
    expect(made.view.name).toBe('Mine');
    expect(made.sheet.activeFilterView).toBe(made.view.id);
    expect(made.sheet.filter).toEqual(own);
    expect(defaultFilter(made.sheet)).toEqual(own);
    // change the view's filter while it is shown: the default stays as it was
    const changed: Sheet = { ...made.sheet, filter: { range: RANGE, criteria: { 1: { kind: 'condition', op: 'gt', value: '1' } } } };
    const closed = showFilterView(changed, null, valueOf(changed));
    expect(closed.filter).toEqual(own);
    expect(closed.activeFilterView).toBeUndefined();
    expect(closed.filterViews![0].filter.criteria).toEqual({ 1: { kind: 'condition', op: 'gt', value: '1' } });
  });

  it('switching applies the view filter and its sort', () => {
    let s: Sheet = data();
    s = createFilterView(s, RANGE, 'By qty')!.sheet;
    const id = s.activeFilterView!;
    s = rememberViewSort(s, { r1: 1, c1: 0, r2: 3, c2: 1 }, [{ col: 1, asc: false }]);
    expect(filterViewsOf(s)[0].sort).toEqual([{ col: 1, asc: false }]);
    s = showFilterView(s, null, valueOf(s));
    expect(s.filter).toBeUndefined();          // there was no default filter: it stays off
    s = { ...s, rows: [['Name', 'Qty'], ['b', 2], ['a', 3], ['c', 1]] };
    s = showFilterView(s, id, valueOf(s));
    expect(s.rows.slice(1).map(r => r[1])).toEqual([3, 2, 1]);
    expect(s.filter?.range).toEqual(RANGE);
  });

  it('rename, duplicate and delete (deleting the shown view brings the default filter back)', () => {
    let s: Sheet = { ...data(), filter: own };
    s = createFilterView(s, null)!.sheet;
    const id = s.activeFilterView!;
    s = renameFilterView(s, id, 'Renamed');
    expect(s.filterViews![0].name).toBe('Renamed');
    s = duplicateFilterView(s, id);
    expect(s.filterViews!.map(v => v.name)).toEqual(['Renamed', 'Copy of Renamed']);
    s = { ...s, filter: { range: RANGE, criteria: {} } };
    s = deleteFilterView(s, id);
    expect(s.activeFilterView).toBeUndefined();
    expect(s.filter).toEqual(own);
    expect(s.filterViews!.length).toBe(1);
  });

  it('follow inserted columns', () => {
    const wb0 = createWorkbook('w');
    let s: Sheet = createFilterView({ ...data(), filter: own }, null)!.sheet;
    s = rememberViewSort(s, { r1: 1, c1: 0, r2: 3, c2: 1 }, [{ col: 1, asc: true }]);
    const wb = insertOrDelete({ ...wb0, sheets: [s] }, s.id, 'col', 0, 1);
    const out = wb.sheets[0];
    expect(out.filter?.range).toEqual({ r1: 0, c1: 1, r2: 3, c2: 2 });
    expect(out.baseFilter?.criteria).toEqual({ 1: own.criteria[0] });
    expect(out.filterViews![0].sort).toEqual([{ col: 2, asc: true }]);
  });

  describe('in the store', () => {
    beforeEach(() => {
      const wb = createWorkbook('fv');
      wb.sheets[0] = { ...wb.sheets[0], rows: [['Name', 'Qty'], ['b', 2], ['a', 3], ['c', 1]] };
      useStore.getState().openWorkbook(wb);
    });
    const st = () => useStore.getState();
    const sh = () => st().wb.sheets[0];

    it('are undoable commits, remember the sort and save with the workbook', async () => {
      st().select(sh().id, { r: 0, c: 0 });
      st().toggleFilter();
      st().setFilterCriterion(0, { kind: 'values', values: ['a', 'b'] });
      const mine = sh().filter;
      st().createFilterView('Top');
      const id = sh().activeFilterView!;
      st().setFilterCriterion(0, null);
      st().sort({ r1: 0, c1: 0, r2: 3, c2: 1 }, [{ col: 1, asc: false }], true);
      st().showFilterView(null);
      expect(sh().filter).toEqual(mine);
      expect(sh().filterViews![0]).toMatchObject({ name: 'Top', sort: [{ col: 1, asc: false }], filter: { criteria: {} } });
      st().undo();
      expect(sh().activeFilterView).toBe(id);
      st().redo();
      st().renameFilterView(id, 'Best');
      // the native file keeps them
      const back = (await workbookFromFile(await workbookToBlob(st().wb))).wb as Workbook;
      expect(back.sheets[0].filterViews?.[0].name).toBe('Best');
      st().deleteFilterView(id);
      expect(sh().filterViews).toBeUndefined();
      st().undo();
      expect(sh().filterViews?.length).toBe(1);
    });
  });
});

describe('pagination and page breaks', () => {
  const tall = () => createSheet('P', Array.from({ length: 120 }, (_, i) => [i, `row ${i}`]));

  it('splits rows into pages where they fill up, and at manual breaks', () => {
    expect(splitAxis(0, 9, () => 10, 35, [])).toEqual([{ at: 3, manual: false }, { at: 6, manual: false }, { at: 9, manual: false }]);
    expect(splitAxis(0, 9, () => 10, 35, [5])).toEqual([{ at: 3, manual: false }, { at: 5, manual: true }, { at: 8, manual: false }]);
    // repeated heading rows take room on later pages
    expect(splitAxis(0, 9, () => 10, 35, [], 10)).toEqual([{ at: 3, manual: false }, { at: 5, manual: false }, { at: 7, manual: false }, { at: 9, manual: false }]);
  });

  it('numbers pages down, then over', () => {
    const s: Sheet = { ...tall(), pageSetup: { fit: 'none', colBreaks: [1] } };
    const lay = paginate(s);
    const perPage = Math.floor(pageContentHeight(defaultPageSetup()) / DEFAULT_ROW_HEIGHT);
    expect(lay.rowBreaks[0]).toEqual({ at: perPage, manual: false });
    const downPages = lay.rowBreaks.length + 1;
    expect(lay.pages.length).toBe(downPages * 2);
    expect(lay.pages[1]).toMatchObject({ n: 2, c1: 0, c2: 0, r1: perPage });
    expect(lay.pages[downPages]).toMatchObject({ n: downPages + 1, c1: 1, r1: 0 });
  });

  it('insert, remove, move and reset manual breaks', () => {
    let ps = insertPageBreak(undefined, { r: 10, c: 2 });
    expect(ps).toMatchObject({ rowBreaks: [10], colBreaks: [2] });
    ps = insertPageBreak(ps, { r: 5, c: 0 });
    expect(ps.rowBreaks).toEqual([5, 10]);
    expect(ps.colBreaks).toEqual([2]);
    ps = removePageBreak(ps, { r: 10, c: 0 });
    expect(ps.rowBreaks).toEqual([5]);
    const area = { r1: 0, c1: 0, r2: 50, c2: 5 };
    ps = moveBreak(ps, 'row', 5, 20, area);
    expect(ps.rowBreaks).toEqual([20]);
    ps = moveBreak(ps, 'row', 20, 0, area);        // dragged off the print range: gone
    expect(ps.rowBreaks).toBeUndefined();
    ps = moveBreak(ps, 'row', 33, 30, area);       // an automatic break dragged becomes manual
    expect(ps.rowBreaks).toEqual([30]);
    expect(resetPageBreaks(ps)).toMatchObject({ rowBreaks: undefined, colBreaks: undefined });
  });

  it('manual breaks follow inserted rows, and store commands are undoable', () => {
    const wb0 = createWorkbook('w');
    const s: Sheet = { ...tall(), pageSetup: { rowBreaks: [10, 40] } };
    const wb = insertOrDelete({ ...wb0, sheets: [s] }, s.id, 'row', 5, 2);
    expect(wb.sheets[0].pageSetup?.rowBreaks).toEqual([12, 42]);
    useStore.getState().openWorkbook({ ...wb0, sheets: [s] });
    const st = useStore.getState;
    st().select(s.id, { r: 25, c: 0 });
    st().insertPageBreak();
    expect(st().wb.sheets[0].pageSetup?.rowBreaks).toEqual([10, 25, 40]);
    st().movePageBreak('row', 25, 30);
    expect(st().wb.sheets[0].pageSetup?.rowBreaks).toEqual([10, 30, 40]);
    st().undo();
    st().removePageBreak();
    expect(st().wb.sheets[0].pageSetup?.rowBreaks).toEqual([10, 40]);
    st().resetPageBreaks();
    expect(st().wb.sheets[0].pageSetup?.rowBreaks).toBeUndefined();
    st().undo();
    expect(st().wb.sheets[0].pageSetup?.rowBreaks).toEqual([10, 40]);
  });
});
