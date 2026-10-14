import { describe, it, expect } from 'vitest';
import { CalcEngine } from '../calc';
import { Model } from '../model';
import { runPivot } from '../query';
import { createWorkbook, createTable } from '../workbook';
import { dateToSerial } from '../values';
import { applyShowAs, resolveShowAs, baseFieldKey } from '../pivotCalc';
import { layoutPivot, syncPivots, pivotAt, drillRows, resetPivotCache } from '../pivotLayout';
import { isError, type FieldRef, type PivotDef, type Raw, type Workbook } from '../types';
import { useStore } from '../../store/store';

const d = (y: number, m: number, day: number) => dateToSerial(y, m, day);

function build() {
  let wb: Workbook = createWorkbook();
  const rows: Raw[][] = [
    ['Region', 'Product', 'Date', 'Units'],
    ['North', 'Apples', d(2024, 1, 5), 10],
    ['North', 'Pears', d(2024, 4, 1), 6],
    ['South', 'Apples', d(2024, 2, 9), 4],
    ['South', 'Pears', d(2025, 7, 3), 8],
    ['North', 'Apples', d(2025, 11, 20), 12],
    ['East', 'Apples', d(2025, 12, 1), 3],
  ];
  wb.sheets[0] = { ...wb.sheets[0], name: 'Sales', rows, colStyles: { 2: { nf: 'dd-mm-yyyy' } } };
  wb = createTable(wb, wb.sheets[0].id, { r1: 0, c1: 0, r2: rows.length - 1, c2: 3 }, 'Sales').wb;
  const T = wb.tables[0].id;
  const model = new Model(wb, new CalcEngine(wb));
  const f = (column: string, p: Partial<FieldRef> = {}): FieldRef => ({ table: T, column, ...p });
  const def = (p: Partial<PivotDef>): PivotDef => ({ id: 'pv1', name: 'PivotTable1', tableId: T, rows: [], cols: [], values: [], filters: [], showRowTotals: true, showColTotals: true, showSubtotals: true, ...p });
  return { wb, model, T, f, def };
}

const label = (h: { kind: string; keys: { label: string }[] }) => (h.kind === 'grand' ? 'Grand' : h.keys.map(k => k.label).join('/'));
const col0 = (cells: unknown[][][], vi = 0) => cells.map(r => r[0][vi]);

describe('pivot Show Values As', () => {
  it('works out % of grand, row and column totals', () => {
    const { model, f, def } = build();
    const base = def({ rows: [f('Region')], cols: [f('Product')], values: [f('Units', { agg: 'sum' })] });
    const plain = runPivot(model, base);
    expect(plain.rows.map(label)).toEqual(['East', 'North', 'South', 'Grand']);
    expect(plain.cols.map(label)).toEqual(['Apples', 'Pears', 'Grand']);
    expect(plain.cells[1].map(c => c[0])).toEqual([22, 6, 28]);
    const grand = runPivot(model, { ...base, values: [f('Units', { agg: 'sum', showAs: { kind: 'pctGrand' } })] });
    expect(grand.cells[1][0][0]).toBeCloseTo(22 / 43);
    expect(grand.cells[3][2][0]).toBe(1);
    const row = runPivot(model, { ...base, values: [f('Units', { agg: 'sum', showAs: { kind: 'pctRow' } })] });
    expect(row.cells[1][0][0]).toBeCloseTo(22 / 28);
    expect(row.cells[1][2][0]).toBe(1);
    const col = runPivot(model, { ...base, values: [f('Units', { agg: 'sum', showAs: { kind: 'pctCol' } })] });
    expect(col.cells[1][0][0]).toBeCloseTo(22 / 29);
    expect(col.cells[3][0][0]).toBe(1);
  });

  it('keeps % of grand total right when the grand totals are hidden', () => {
    const { model, f, def } = build();
    const p = runPivot(model, def({ rows: [f('Region')], values: [f('Units', { agg: 'sum', showAs: { kind: 'pctGrand' } })], showColTotals: false }));
    expect(p.rows.map(label)).toEqual(['East', 'North', 'South']);
    expect(p.cells[0][0][0]).toBeCloseTo(3 / 43);
  });

  it('works out % of parent total, difference from, running total and rank', () => {
    const { model, f, def } = build();
    const rows = [f('Region'), f('Product')];
    const run = (showAs: FieldRef['showAs']) => runPivot(model, def({ rows, values: [f('Units', { agg: 'sum', showAs })] }));
    // rows: East, East/Apples, North, North/Apples, North/Pears, South, South/Apples, South/Pears, Grand
    const parent = run({ kind: 'pctParentRow' });
    expect(parent.rows.map(label)).toEqual(['East', 'East/Apples', 'North', 'North/Apples', 'North/Pears', 'South', 'South/Apples', 'South/Pears', 'Grand']);
    expect(col0(parent.cells)[3]).toBeCloseTo(22 / 28);
    expect(col0(parent.cells)[2]).toBeCloseTo(28 / 43);
    expect(col0(parent.cells)[8]).toBe(1);
    const ofRegion = run({ kind: 'pctParent', base: baseFieldKey(f('Region')) });
    expect(col0(ofRegion.cells)[4]).toBeCloseTo(6 / 28);
    expect(col0(ofRegion.cells)[2]).toBe(1);
    const running = run({ kind: 'runningTotal', base: baseFieldKey(f('Region')) });
    // regions in order: East 3, North 28, South 12
    expect([0, 2, 5].map(i => col0(running.cells)[i])).toEqual([3, 31, 43]);
    expect(col0(running.cells)[8]).toBeNull();
    const rank = run({ kind: 'rank', base: baseFieldKey(f('Region')) });
    expect([0, 2, 5].map(i => col0(rank.cells)[i])).toEqual([3, 1, 2]);
    const diff = run({ kind: 'difference', base: baseFieldKey(f('Region')), item: '(previous)' });
    expect([0, 2, 5].map(i => col0(diff.cells)[i])).toEqual([null, 25, -16]);
    const vsNorth = run({ kind: 'pctDifference', base: baseFieldKey(f('Region')), item: 'snorth' });
    expect(col0(vsNorth.cells)[5]).toBeCloseTo((12 - 28) / 28);
    expect(col0(vsNorth.cells)[2]).toBeNull();
    // Apples under South compared with Apples under North
    expect(col0(vsNorth.cells)[6]).toBeCloseTo((4 - 22) / 22);
  });

  it('works on headers and numbers alone', () => {
    const k = (...keys: string[]) => keys.map(key => ({ key }));
    const rows = [{ keys: k('a'), kind: 'item' as const }, { keys: k('b'), kind: 'item' as const }, { keys: [], kind: 'grand' as const }];
    const cols = [{ keys: [], kind: 'grand' as const }];
    const cells = [[[2]], [[6]], [[8]]];
    applyShowAs(rows, cols, cells, [{ kind: 'runningTotal', axis: 'rows', level: 0 }]);
    expect(cells.map(r => r[0][0])).toEqual([2, 8, null]);
    const c2 = [[[2]], [[0]], [[0]]];
    applyShowAs(rows, cols, c2, [{ kind: 'pctGrand' }]);
    expect(isError(c2[0][0][0])).toBe(true);
    expect(resolveShowAs({ column: 'Units', showAs: { kind: 'rank' } }, [], [{ column: 'Year' }])).toEqual({ kind: 'rank', axis: 'cols', level: 0, item: undefined });
  });
});

describe('pivot date grouping and totals', () => {
  it('groups dates by years, quarters and months', () => {
    const { model, f, def } = build();
    const p = def({ rows: [f('Date', { dateLevel: 'year' }), f('Date', { dateLevel: 'quarter' }), f('Date', { dateLevel: 'month' })], values: [f('Units', { agg: 'sum' })] });
    const res = runPivot(model, p);
    expect(res.rows.filter(h => h.kind === 'subtotal' && h.keys.length === 1).map(label)).toEqual(['2024', '2025']);
    expect(res.rows.filter(h => h.keys.length === 3).map(h => h.keys[2].label)).toEqual(['Jan', 'Feb', 'Apr', 'Jul', 'Nov', 'Dec']);
    const block = layoutPivot(model, p, res);
    const labels = block.cells.map(r => r[0]);
    expect(labels).toEqual(['Row Labels', '2024', 'Qtr1', 'Jan', 'Feb', 'Qtr2', 'Apr', '2025', 'Qtr3', 'Jul', 'Qtr4', 'Nov', 'Dec', 'Grand Total']);
    expect(block.cells[1][1]).toBe(20);
    expect(block.cells[2][1]).toBe(14);
    expect(block.cells[13][1]).toBe(43);
  });

  it('turns subtotals and grand totals on and off', () => {
    const { model, f, def } = build();
    const base = def({ rows: [f('Region'), f('Product')], cols: [f('Date', { dateLevel: 'year' })], values: [f('Units', { agg: 'sum' })] });
    const on = layoutPivot(model, base);
    // header rows: caption + Column Labels, then the years
    expect(on.cells[0].slice(0, 2)).toEqual(['Sum of Units', 'Column Labels']);
    expect(on.cells[1]).toEqual(['Row Labels', '2024', '2025', 'Grand Total']);
    expect(on.cells[2]).toEqual(['East', null, 3, 3]);
    const off = layoutPivot(model, { ...base, showSubtotals: false, showRowTotals: false, showColTotals: false });
    expect(off.cells[1]).toEqual(['Row Labels', '2024', '2025']);
    // the group row shows its label only, and there is no Grand Total row
    expect(off.cells[2].slice(0, 1)).toEqual(['East']);
    expect(off.cells[2][1]).toBeNull();
    expect(off.cells.some(r => r[0] === 'Grand Total')).toBe(false);
  });

  it('lays out Compact, Outline and Tabular forms and collapses groups', () => {
    const { model, f, def } = build();
    const base = def({ rows: [f('Region'), f('Product')], values: [f('Units', { agg: 'sum' })] });
    const compact = layoutPivot(model, base);
    expect(compact.cells.slice(0, 4).map(r => r[0])).toEqual(['Row Labels', 'East', 'Apples', 'North']);
    expect(compact.styles.get('2:0')?.indent).toBe(1);
    expect(compact.toggles.map(t => t.r)).toEqual([1, 3, 6]);
    const outline = layoutPivot(model, { ...base, layout: 'outline' });
    expect(outline.cells[0].slice(0, 3)).toEqual(['Region', 'Product', 'Sum of Units']);
    expect(outline.cells[1]).toEqual(['East', null, 3]);
    expect(outline.cells[2].slice(1, 3)).toEqual(['Apples', 3]);
    const tabular = layoutPivot(model, { ...base, layout: 'tabular' });
    expect(tabular.cells[1]).toEqual(['East', 'Apples', 3]);
    expect(tabular.cells[2]).toEqual(['East Total', null, 3]);
    expect(tabular.cells[3].slice(0, 3)).toEqual(['North', 'Apples', 22]);
    const shut = layoutPivot(model, { ...base, collapsed: ['snorth'] });
    expect(shut.cells.map(r => r[0])).toEqual(['Row Labels', 'East', 'Apples', 'North', 'South', 'Apples', 'Pears', 'Grand Total']);
    expect(shut.cells[3][1]).toBe(28);
    expect(shut.toggles.find(t => t.path === 'snorth')?.collapsed).toBe(true);
  });

  it('shows report filters above the table', () => {
    const { model, f, def } = build();
    const block = layoutPivot(model, def({ rows: [f('Product')], values: [f('Units', { agg: 'sum' })], filters: [{ field: f('Region'), values: ['snorth'] }] }));
    expect(block.cells[0]).toEqual(['Region', 'North']);
    expect(block.tableTop).toBe(2);
    expect(block.filters).toEqual([{ r: 0, c: 1, index: 0 }]);
    expect(block.cells[3]).toEqual(['Apples', 22]);
  });
});

describe('pivots placed on a sheet', () => {
  it('draws into the cells, follows the source and puts edited cells back', () => {
    resetPivotCache();
    const { wb: wb0, f, def } = build();
    const sid = wb0.sheets[0].id;
    const p = def({ rows: [f('Region')], values: [f('Units', { agg: 'sum' })], place: { sheetId: sid, r: 0, c: 6 } });
    let wb: Workbook = { ...wb0, pivots: [p] };
    const engine = new CalcEngine(wb);
    const model = new Model(wb, engine);
    const set = (next: Workbook) => { engine.update(next); model.setWorkbook(next); };
    let out = syncPivots(wb, model);
    wb = out.wb;
    const sh = () => wb.sheets[0];
    expect(sh().rows[0][6]).toBe('Row Labels');
    expect(sh().rows[2][6]).toBe('North');
    expect(sh().rows[2][7]).toBe(28);
    expect(wb.pivots[0].out).toEqual({ r1: 0, c1: 6, r2: 4, c2: 7 });
    expect(pivotAt(wb, sid, 3, 7)?.id).toBe('pv1');
    expect(pivotAt(wb, sid, 3, 9)).toBeUndefined();
    // nothing changed: same workbook back
    expect(syncPivots(wb, model).wb).toBe(wb);
    // the source changes: North Apples 10 → 20
    const rows = sh().rows.map(r => r.slice());
    rows[1][3] = 20;
    wb = { ...wb, sheets: [{ ...sh(), rows }] };
    set(wb);
    out = syncPivots(wb, model);
    wb = out.wb;
    expect(sh().rows[2][7]).toBe(38);
    // a typed-over pivot cell is drawn again
    const typed = sh().rows.map(r => r.slice());
    typed[2][7] = 'oops';
    wb = { ...wb, sheets: [{ ...sh(), rows: typed }] };
    set(wb);
    wb = syncPivots(wb, model).wb;
    expect(sh().rows[2][7]).toBe(38);
    // a smaller pivot clears what it no longer covers
    wb = { ...wb, pivots: [{ ...wb.pivots[0], filters: [{ field: f('Region'), values: ['seast'] }] }] };
    set(wb);
    wb = syncPivots(wb, model).wb;
    expect(sh().rows[0].slice(6, 8)).toEqual(['Region', 'East']);
    expect(wb.pivots[0].out).toEqual({ r1: 0, c1: 6, r2: 4, c2: 7 });
    expect(sh().rows[3][6]).toBe('East');
    expect(sh().rows[4][6]).toBe('Grand Total');
  });

  it('lists the source rows behind a value', () => {
    const { model, f, def } = build();
    const p = def({ rows: [f('Region')], cols: [f('Product')], values: [f('Units', { agg: 'sum' })] });
    const block = layoutPivot(model, p);
    // North row, Apples column
    const r = block.cells.findIndex(x => x[0] === 'North');
    const det = drillRows(model, p, block, r, 1)!;
    expect(det.headers).toEqual(['Region', 'Product', 'Date', 'Units']);
    expect(det.rows.map(x => x[3])).toEqual([10, 12]);
    expect(drillRows(model, p, block, 0, 0)).toBeNull();
  });
});

describe('PivotTables in the store', () => {
  it('inserts, edits, refreshes, drills and deletes as undoable steps', () => {
    const { wb } = build();
    const s = useStore.getState;
    s().openWorkbook({ ...wb, pivots: [] });
    const src = s().wb.sheets[0].id;
    const id = s().insertPivotTable({ sheetId: src, range: { r1: 0, c1: 0, r2: 6, c2: 3 } }, 'new')!;
    expect(id).toBeTruthy();
    const target = s().activeSheetId;
    expect(target).not.toBe(src);
    // the range already was a table, so no second one is made
    expect(s().wb.tables.length).toBe(1);
    const T = s().wb.tables[0].id;
    const sheetOf = () => s().wb.sheets.find(x => x.id === target)!;
    expect(sheetOf().rows[2]?.[0]).toBe('PivotTable1');
    s().updatePivot(id, { rows: [{ table: T, column: 'Region' }], values: [{ table: T, column: 'Units', agg: 'sum' }] });
    expect(sheetOf().rows[2][0]).toBe('Row Labels');
    expect(sheetOf().rows[4]).toEqual(['North', 28]);
    // typing into the pivot is refused
    expect(s().setCellInput(target, 4, 1, '5')).toMatch(/PivotTable/);
    // the source changes and the pivot follows, in the same undo step
    expect(s().setCellInput(src, 1, 3, '20')).toBeNull();
    expect(sheetOf().rows[4]).toEqual(['North', 38]);
    s().undo();
    expect(sheetOf().rows[4]).toEqual(['North', 28]);
    // collapse/expand and drill through
    s().updatePivot(id, { rows: [{ table: T, column: 'Region' }, { table: T, column: 'Product' }] });
    s().togglePivotGroup(id, 'snorth');
    expect(s().wb.pivots[0].collapsed).toEqual(['snorth']);
    const northRow = sheetOf().rows.findIndex(r => r[0] === 'North');
    expect(sheetOf().rows[northRow + 1][0]).toBe('South');
    expect(s().drillPivot(target, northRow, 1)).toBe(true);
    const det = s().wb.sheets.find(x => x.id === s().activeSheetId)!;
    expect(det.name).toMatch(/^Details/);
    expect(det.rows.length).toBe(4);
    s().undo();
    s().deletePivot(id);
    expect(s().wb.pivots.length).toBe(0);
    expect(sheetOf().rows.flat().filter(v => v !== null).length).toBe(0);
    s().undo();
    expect(s().wb.pivots.length).toBe(1);
  });
});
