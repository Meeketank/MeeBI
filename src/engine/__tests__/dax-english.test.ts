import { describe, it, expect } from 'vitest';
import { createWorkbook, createTable, addSheet } from '../workbook';
import { Model } from '../model';
import { CalcEngine } from '../calc';
import { runDaxQuery } from '../daxQuery';
import { daxFromEnglish } from '../daxFromEnglish';
import { isError, type Workbook, type Raw } from '../types';

const D = (m: number, d: number) => Math.round((Date.UTC(2025, m - 1, d) - Date.UTC(1899, 11, 30)) / 86400000);
function build() {
  let wb: Workbook = createWorkbook();
  const sales: Raw[][] = [
    ['Order Date', 'Region', 'Product', 'Units', 'Unit Price', 'Revenue', 'Cost'],
    [D(1, 5), 'East', 'Widget', 10, 10, 100, 60],
    [D(1, 20), 'West', 'Gadget', 5, 50, 250, 200],
    [D(2, 3), 'East', 'Gadget', 2, 50, 100, 80],
    [D(3, 9), 'North', 'Widget', 8, 10, 80, 40],
    [D(3, 15), 'West', 'Widget', 1, 10, 10, 5],
  ];
  wb.sheets[0] = { ...wb.sheets[0], name: 'Sales', rows: sales, colStyles: { 0: { nf: 'dd-mm-yyyy' } } };
  wb = createTable(wb, wb.sheets[0].id, { r1: 0, c1: 0, r2: 5, c2: 6 }, 'Sales').wb;
  void addSheet;
  const model = new Model(wb, new CalcEngine(wb));
  const ev = (dax: string) => model.evalMeasure(dax, []);
  const q = (dax: string) => runDaxQuery(model.wb, model.engine, dax)[0];
  return { model, ev, q };
}

describe('DAX from plain English', () => {
  const b = build();
  const m = (s: string) => { const d = daxFromEnglish(b.model, s); expect(d, s).not.toBeNull(); return d!; };
  it('writes measures from messy English', () => {
    expect(b.ev(m('totl revnue').dax)).toBe(540);
    expect(b.ev(m('pls give me the total slaes for east').dax)).toBe(200);
    expect(b.ev(m('revenue for east or west').dax)).toBe(460);
    expect(b.ev(m('revenue not east').dax)).toBe(340);
    expect(b.ev(m('revenue excluding widget').dax)).toBe(350);
    expect(b.ev(m('sum of revenue where units over 4').dax)).toBe(430);
    expect(b.ev(m('revenue with units between 2 and 8').dax)).toBe(430);
    expect(b.ev(m('revenue in march 2025').dax)).toBe(90);
    expect(b.ev(m('revenue in 2025').dax)).toBe(540);
    expect(b.ev(m('avrage unit price').dax)).toBe(26);
    expect(b.ev(m('how many orders').dax)).toBe(5);
  });
  it('puts two values together', () => {
    expect(b.ev(m('revenue divided by units').dax)).toBeCloseTo(540 / 26, 8);
    expect(b.ev(m('revenue minus cost').dax)).toBe(155);
    expect(b.ev(m('profit margin').dax)).toBeCloseTo(155 / 540, 8);
    expect(b.ev(m('cost as a % of revenue').dax)).toBeCloseTo(385 / 540, 8);
    expect(b.ev(m('weighted average unit price by units').dax)).toBeCloseTo(540 / 26, 8);
  });
  it('writes calculated columns', () => {
    const c = m('new column unit price times units');
    expect(c.kind).toBe('column');
    expect(c.dax).toBe('Sales[Unit Price] * Sales[Units]');
    expect(m('add a column revenue minus cost for each row').formula).toBe('=[@[Revenue]]-[@[Cost]]');
    expect(m('new column if units over 5 then big else small').dax).toBe('IF(Sales[Units] > 5, "Big", "Small")');
    expect(m('calculated column month name of order date').dax).toContain('FORMAT(Sales[Order Date], "mmmm")');
  });
  it('writes pivots as DAX queries', () => {
    const p = m('pivot of revenue by region');
    expect(p.kind).toBe('query');
    const r = b.q(p.dax);
    expect(r.error).toBeUndefined();
    expect(r.rows.find(x => x[0] === 'West')?.[1]).toBe(260);
    const two = b.q(m('pivot table revenue and units by region and product').dax);
    expect(two.error).toBeUndefined();
    expect(two.rows.length).toBe(5);
    const month = b.q(m('revnue by month').dax);
    expect(month.error).toBeUndefined();
    expect(month.rows.map(x => x[1])).toEqual([350, 100, 90]);
    const top = b.q(m('top 2 region by revenue').dax);
    expect(top.rows.length).toBe(2);
    const both = m('revenue by region and month');
    const rb = b.q(both.dax);
    expect(rb.error).toBeUndefined();
    expect(rb.rows.every(x => !isError(x[2]))).toBe(true);
  });
});
