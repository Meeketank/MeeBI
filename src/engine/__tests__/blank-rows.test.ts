import { describe, it, expect } from 'vitest';
import { CalcEngine } from '../calc';
import { Model } from '../model';
import { runQuery } from '../query';
import { createWorkbook, createTable } from '../workbook';
import type { Raw, Workbook } from '../types';

function build(extra: Raw[][]) {
  let wb: Workbook = createWorkbook();
  const rows: Raw[][] = [
    ['EmpID', 'Age', 'Department', 'Income'],
    ['E1', 30, 'Sales', 100],
    ['E2', 40, 'Sales', 200],
    ['E3', 50, 'HR', 300],
    ...extra,
  ];
  wb.sheets[0] = { ...wb.sheets[0], name: 'Sheet1', rows };
  wb = createTable(wb, wb.sheets[0].id, { r1: 0, c1: 0, r2: rows.length - 1, c2: 3 }, 'Sheet1').wb;
  return { wb, model: new Model(wb, new CalcEngine(wb)), T: wb.tables[0] };
}

const avgByDept = (extra: Raw[][]) => {
  const { model, T } = build(extra);
  const r = runQuery(model, { category: [{ table: T.id, column: 'Department' }], values: [{ table: T.id, column: 'Age', agg: 'avg' }], filters: [] });
  return { rows: r.rows.map(x => [x.keys[0].label, x.values[0]]), count: model.dataset(T.id)!.rowCount };
};

describe('rows under the data are not records', () => {
  it('drops trailing blank rows, so there is no (Blank) group', () => {
    expect(avgByDept([[null, null, null, null], ['', ' ', null, '']])).toEqual({ rows: [['HR', 50], ['Sales', 35]], count: 3 });
  });
  it('drops rows that only hold formulas filled down past the data', () => {
    expect(avgByDept([[null, null, null, '=IF(C5="Sales",1,0)']])).toEqual({ rows: [['HR', 50], ['Sales', 35]], count: 3 });
  });
  it('drops a totals line under the data', () => {
    expect(avgByDept([[null, 120, null, 600]]).rows).toEqual([['HR', 50], ['Sales', 35]]);
    expect(avgByDept([['Total', 120, null, 600]]).count).toBe(3);
  });
  it('keeps real records, even ones with blanks in them', () => {
    expect(avgByDept([['E4', 60, null, 400]]).count).toBe(4);
    expect(avgByDept([['E4', 120, 'HR', 600]]).count).toBe(4);
    expect(avgByDept([[null, 60, null, null]]).count).toBe(4);
  });
});
