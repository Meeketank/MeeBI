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

  it('autopilot analyzes each sheet into 2 individual reports + 1 consolidated report without creating random datasheets', async () => {
    const { autopilot } = await import('../../ui/insights/Automation');
    let wb = createWorkbook('MultiSheetTest');
    const sh1 = createSheet('Orders', [
      ['Product', 'Sales', 'Date', 'Region'],
      ['Widgets', 1000, '2025-01-01', 'North'],
      ['Gadgets', 2000, '2025-01-02', 'South'],
      ['Doodads', 1500, '2025-01-03', 'East'],
      ['Widgets', 1200, '2025-01-04', 'West'],
    ]);
    const sh2 = createSheet('Customers', [
      ['Customer', 'Spend', 'Tier', 'City'],
      ['Acme Corp', 5000, 'Gold', 'Mumbai'],
      ['Global Industries', 3200, 'Silver', 'Delhi'],
      ['Initech', 1800, 'Bronze', 'Bangalore'],
      ['Umbrella Corp', 4100, 'Gold', 'Pune'],
    ]);
    wb = { ...wb, sheets: [sh1, sh2] };
    const t1 = createTable(wb, sh1.id, { r1: 0, c1: 0, r2: 4, c2: 3 }, 'Orders');
    const t2 = createTable(t1.wb, sh2.id, { r1: 0, c1: 0, r2: 4, c2: 3 }, 'Customers');
    useStore.getState().openWorkbook(t2.wb);

    const sheetCountBefore = useStore.getState().wb.sheets.length;
    const sheetNamesBefore = useStore.getState().wb.sheets.map(s => s.name);

    await autopilot();

    const afterWb = useStore.getState().wb;
    // Check that NO random datasheets like "Model data", "Orders data", "Customers data" were created
    const sheetNamesAfter = afterWb.sheets.map(s => s.name);
    expect(sheetNamesAfter).toEqual(sheetNamesBefore);
    expect(afterWb.sheets.length).toBe(sheetCountBefore);
    expect(sheetNamesAfter).not.toContain('Model data');
    expect(sheetNamesAfter.some(n => n.endsWith(' data'))).toBe(false);

    // Check that original tables were NOT marked with readAs
    expect(afterWb.tables.every(t => !t.readAs)).toBe(true);

    // Check reports: each sheet gets individual reports, dedicated Regional Analytics if region/geo exists, plus 1 consolidated analytics report
    const rep = afterWb.reports[0];
    expect(rep).toBeDefined();
    expect(rep.pages.length).toBe(7);

    const pageTitles = rep.pages.map(p => p.name);
    // Individual reports for Orders (including Regional Analytics)
    expect(pageTitles.filter(t => t.startsWith('Orders:'))).toHaveLength(3);
    expect(pageTitles).toContain('Orders: Regional Analytics');
    // Individual reports for Customers (including Regional Analytics)
    expect(pageTitles.filter(t => t.startsWith('Customers:'))).toHaveLength(3);
    expect(pageTitles).toContain('Customers: Regional Analytics');
    // Consolidated report
    expect(pageTitles).toContain('Consolidated Analytics');
  }, 30000);

  it('runAutoSheet analyzes sheet into 2 individual reports without creating random datasheets', async () => {
    const { runAutoSheet } = await import('../../ui/insights/AutoSheet');
    let wb = createWorkbook('SingleSheetTest');
    const sh1 = createSheet('SalesData', [
      ['Item', 'Revenue', 'Category', 'Quarter'],
      ['Laptops', 15000, 'Hardware', 'Q1'],
      ['Monitors', 6000, 'Hardware', 'Q1'],
      ['Support', 4000, 'Services', 'Q1'],
      ['Laptops', 18000, 'Hardware', 'Q2'],
      ['Monitors', 7500, 'Hardware', 'Q2'],
      ['Support', 4500, 'Services', 'Q2'],
    ]);
    wb = { ...wb, sheets: [sh1] };
    const t1 = createTable(wb, sh1.id, { r1: 0, c1: 0, r2: 6, c2: 3 }, 'SalesData');
    useStore.getState().openWorkbook(t1.wb);

    const sheetCountBefore = useStore.getState().wb.sheets.length;
    await runAutoSheet(sh1.id, {}, { format: true, pivots: true, dashboard: true });

    const afterWb = useStore.getState().wb;
    // No random datasheet like "SalesData data" or "SalesData report" sheet created
    expect(afterWb.sheets.length).toBe(sheetCountBefore);
    expect(afterWb.sheets[0].name).toBe('SalesData');

    // 2 individual reports created in Report view
    const rep = afterWb.reports[0];
    expect(rep).toBeDefined();
    expect(rep.pages.length).toBeGreaterThanOrEqual(2);
    expect(rep.pages.filter(p => p.name.startsWith('SalesData:'))).toHaveLength(2);
  }, 30000);
});
