import { describe, it, expect } from 'vitest';
import { createWorkbook, createTable } from '../workbook';
import { CalcEngine } from '../calc';
import { runDaxQuery } from '../daxQuery';
import type { Raw, Workbook } from '../types';

function shop(): Workbook {
  let wb = createWorkbook('Shop');
  const rows: Raw[][] = [['Region', 'Product', 'Amount'], ['North', 'Fan', 100], ['South', 'Fan', 40], ['North', 'Lamp', 30], ['East', 'Lamp', 80], ['South', 'Lamp', 10]];
  wb.sheets[0] = { ...wb.sheets[0], name: 'Sales', rows };
  wb = createTable(wb, wb.sheets[0].id, { r1: 0, c1: 0, r2: rows.length - 1, c2: 2 }, 'Sales').wb;
  return { ...wb, measures: [{ id: 'm1', name: 'Total', tableId: wb.tables[0].id, formula: 'SUM(Sales[Amount])' }] };
}
const run = (wb: Workbook, q: string) => runDaxQuery(wb, new CalcEngine(wb), q);

describe('DAX query view', () => {
  it('evaluates a table and sorts it with ORDER BY', () => {
    const [r] = run(shop(), 'EVALUATE SUMMARIZECOLUMNS(Sales[Region], "Sum", [Total]) ORDER BY [Sum] DESC');
    expect(r.error).toBeUndefined();
    expect(r.headers).toEqual(['Sales[Region]', '[Sum]']);
    expect(r.rows).toEqual([['North', 130], ['East', 80], ['South', 50]]);
  });

  it('uses measures defined for the query only, and runs several EVALUATEs', () => {
    const wb = shop();
    const out = run(wb, `// share of the total
DEFINE
  MEASURE Sales[Share] = DIVIDE([Total], CALCULATE([Total], ALL(Sales)))
  MEASURE Sales[Total] = SUM(Sales[Amount]) * 2
EVALUATE SUMMARIZECOLUMNS(Sales[Product], "Share", [Share], "Double", [Total]) ORDER BY Sales[Product]
EVALUATE { [Total] }`);
    expect(out).toHaveLength(2);
    expect(out[0].rows.map(r => r[0])).toEqual(['Fan', 'Lamp']);
    expect(out[0].rows[0][1]).toBeCloseTo(140 / 260, 12);
    expect(out[0].rows.map(r => r[2])).toEqual([280, 240]);
    expect(out[1].rows).toEqual([[520]]);
    // the model itself is unchanged
    expect(wb.measures.map(m => m.formula)).toEqual(['SUM(Sales[Amount])']);
  });

  it('says what is wrong', () => {
    expect(run(shop(), 'SUM(Sales[Amount])')[0].error).toMatch(/EVALUATE/);
    expect(run(shop(), 'EVALUATE NOPE(')[0].error).toBeTruthy();
    expect(run(shop(), 'EVALUATE VALUES(Sales[Region]) ORDER BY [Nope]')[0].error).toMatch(/not in the result/);
  });
});
