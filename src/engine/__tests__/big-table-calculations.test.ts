import { describe, it, expect } from 'vitest';
import { createWorkbook, addSheet, createTable } from '../workbook';
import { CalcEngine } from '../calc';
import { Model, DaxTable } from '../model';
import { putBigTotals } from '../bigStats';

describe('Big table calculations and full dataset processing', () => {
  it('returns full big table row count for COUNTROWS without truncation', () => {
    let wb = createWorkbook('test_big');
    const a = addSheet(wb, 'Sales', [['Region', 'Units Sold'], ['North', 10], ['South', 20]]);
    const tb = createTable(a.wb, a.sheet.id, { r1: 0, c1: 0, r2: 2, c2: 1 }, 'Sales');
    const bigRef = {
      view: 't_sales_5m',
      fileName: 'sales_5m.csv',
      kind: 'csv' as const,
      rows: 5_000_001,
      columns: [
        { name: 'Region', type: 'VARCHAR' },
        { name: 'Units Sold', type: 'BIGINT' },
      ],
      inMemory: true,
    };
    wb = {
      ...tb.wb,
      tables: tb.wb.tables.map(t => (t.id === tb.table.id ? { ...t, big: bigRef } : t)),
    };
    const e = new CalcEngine(wb);
    const model = new Model(wb, e);

    // COUNTROWS(Sales)
    const count = model.evalMeasure('COUNTROWS(Sales)', []);
    expect(count).toBe(5_000_001);
  });

  it('evaluates simple DAX measures over full big table using column totals', () => {
    let wb = createWorkbook('test_big_totals');
    const a = addSheet(wb, 'Sales', [['Region', 'Units Sold'], ['North', 10], ['South', 20]]);
    const tb = createTable(a.wb, a.sheet.id, { r1: 0, c1: 0, r2: 2, c2: 1 }, 'Sales');
    const bigRef = {
      view: 't_sales_5m_totals',
      fileName: 'sales_5m.csv',
      kind: 'csv' as const,
      rows: 5_000_001,
      columns: [
        { name: 'Region', type: 'VARCHAR' },
        { name: 'Units Sold', type: 'BIGINT' },
      ],
      inMemory: true,
    };
    wb = {
      ...tb.wb,
      tables: tb.wb.tables.map(t => (t.id === tb.table.id ? { ...t, big: bigRef } : t)),
    };

    // Populate big totals (as loaded from DuckDB)
    putBigTotals(bigRef, {
      rows: 5_000_001,
      columns: [
        { name: 'Region', type: 'text', filled: 5_000_001, distinct: 12 },
        { name: 'Units Sold', type: 'number', filled: 5_000_001, distinct: 1000, sum: 25_000_000_000, nums: 5_000_001, min: 1, max: 10000 },
      ],
    });

    const e = new CalcEngine(wb);
    const model = new Model(wb, e);

    // SUM(Sales[Units Sold])
    const sumVal = model.evalMeasure('SUM(Sales[Units Sold])', []);
    expect(sumVal).toBe(25_000_000_000);

    // AVERAGE(Sales[Units Sold])
    const avgVal = model.evalMeasure('AVERAGE(Sales[Units Sold])', []);
    expect(avgVal).toBeCloseTo(25_000_000_000 / 5_000_001, 2);
  });

  it('DaxTable totalRowCount preserves row count while keeping row data slice', () => {
    const previewRows = [[10], [20]];
    const daxTable = new DaxTable(previewRows, [{ column: 'Units Sold' }], undefined, 5_000_001);
    expect(daxTable.h).toBe(5_000_001);
    expect(daxTable.rows.length).toBe(2);
  });
});
