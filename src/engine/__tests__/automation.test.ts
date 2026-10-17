import { describe, it, expect } from 'vitest';
import { useStore } from '../../store/store';
import { createWorkbook, createSheet, createTable } from '../workbook';
import { diagnose, fixOrder } from '../doctor';

function load() {
  let wb = createWorkbook('t');
  const sh = createSheet('Data', [
    ['Region', 'Amount', 'Date'],
    ['North ', '1,200', '2025-01-03'],
    ['north', '300', '2025-01-04'],
    ['South', '450', '2025-01-05'],
    ['South', '450', '2025-01-05'],
    [null, null, null],
    ['East', '90', '2025-01-06'],
  ]);
  wb = { ...wb, sheets: [sh] };
  // force the numbers and dates to stay text, like a badly exported file
  sh.rows = sh.rows.map((r, i) => (i === 0 ? r : r.map(v => (v === null ? null : String(v)))));
  const res = createTable(wb, sh.id, { r1: 0, c1: 0, r2: 6, c2: 2 }, 'Data');
  useStore.getState().openWorkbook(res.wb);
  return res.table.id;
}

describe('Data Doctor + recipes', () => {
  it('finds problems and fixes them, recording each step', () => {
    const tid = load();
    const s = useStore.getState();
    const issues = diagnose(s.wb, s.model);
    const kinds = issues.map(i => `${i.kind}:${i.column ?? ''}`);
    expect(kinds).toEqual(expect.arrayContaining(['spaces:Region', 'numberText:Amount', 'dateText:Date', 'variants:Region', 'duplicates:', 'blankRows:']));
    for (const i of fixOrder(diagnose(useStore.getState().wb, useStore.getState().model))) useStore.getState().applyStep(i.tableId, i.fix);
    const after = useStore.getState();
    expect(diagnose(after.wb, after.model).filter(i => i.severity !== 'low')).toEqual([]);
    const t = after.wb.tables.find(x => x.id === tid)!;
    const rows = after.wb.sheets[0].rows.slice(1, t.endRow + 1);
    expect(rows.map(r => r[0])).toEqual(['North', 'North', 'South', 'East']);
    expect(rows.map(r => r[1])).toEqual([1200, 300, 450, 90]);
    expect(typeof rows[0][2]).toBe('number');
    expect(after.wb.recipes?.[tid]?.length).toBeGreaterThanOrEqual(5);
  });

  it('refreshes a table from new data and replays the recipe automatically', () => {
    const tid = load();
    for (const i of fixOrder(diagnose(useStore.getState().wb, useStore.getState().model))) useStore.getState().applyStep(i.tableId, i.fix);
    useStore.getState().addCalculatedColumn(tid, 'Double', '=[@Amount]*2');
    // next month's messy file: same problems again, plus a new row
    const r = useStore.getState().refreshTable(tid, [['south ', '10', '2025-02-01'], ['South', '5', '2025-02-02'], ['West', '7', '2025-02-03'], ['West', '7', '2025-02-03']], ['Region', 'Amount', 'Date']);
    expect(r.missing).toEqual([]);
    const s = useStore.getState();
    const t = s.wb.tables.find(x => x.id === tid)!;
    const sid = s.wb.sheets[0].id;
    const vals = Array.from({ length: t.endRow - t.headerRow }, (_, i) => [0, 1, 3].map(c => s.engine.getValue(sid, t.headerRow + 1 + i, c)));
    expect(vals).toEqual([['South', 10, 20], ['South', 5, 10], ['West', 7, 14]]);
  });

  it('recommends and creates auto pivots on the data', () => {
    load();
    const count = useStore.getState().autoPivots();
    expect(count).toBeGreaterThan(0);
    expect(useStore.getState().wb.pivots.length).toBeGreaterThan(0);
  });
});
