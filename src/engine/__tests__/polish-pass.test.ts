import { describe, it, expect } from 'vitest';
import { createWorkbook, createTable } from '../workbook';
import { Model } from '../model';
import { CalcEngine } from '../calc';
import type { Workbook, Raw } from '../types';

function build() {
  let wb: Workbook = createWorkbook();
  const rows: Raw[][] = [
    ['Region', 'Units', 'Revenue'],
    ['East', 10, 100],
    ['West', 5, 250],
    ['East', 2, 100],
  ];
  wb.sheets[0] = { ...wb.sheets[0], name: 'Sales', rows };
  wb = createTable(wb, wb.sheets[0].id, { r1: 0, c1: 0, r2: 3, c2: 2 }, 'Sales').wb;
  const engine = new CalcEngine(wb);
  const model = new Model(wb, engine);
  return { ev: (dax: string) => model.evalMeasure(dax, []), engine, sid: wb.sheets[0].id };
}

describe('quoted table names in measures', () => {
  const { ev } = build();
  it("reads 'Sales' as the table, not as text", () => {
    expect(ev("COUNTROWS('Sales')")).toBe(3);
    expect(ev("SUMX('Sales', 'Sales'[Units] * 'Sales'[Revenue])")).toBe(1000 + 1250 + 200);
    expect(ev("DIVIDE(SUMX('Sales', 'Sales'[Units] * 'Sales'[Revenue]), SUM('Sales'[Units]))")).toBeCloseTo(2450 / 17, 9);
  });
});

describe('KPI helpers take cell references', () => {
  const { ev } = build();
  it('PCTCHANGE, SAFE_DIVIDE and MARGIN read cells', () => {
    expect(ev('PCTCHANGE(Sales!B2, Sales!B3)')).toBeCloseTo(-0.5, 9);
    expect(ev('SAFE_DIVIDE(Sales!C2, Sales!B2, 0)')).toBe(10);
    expect(ev('MARGIN(Sales!C3, Sales!C2)')).toBeCloseTo(0.6, 9);
  });
  it('series of cells match the sheet rows', () => {
    expect(ev('SUM(Sales!B2:B3)')).toBe(15);
    expect(ev('SUM(Sales!B2, Sales!B4)')).toBe(12);
  });
});
