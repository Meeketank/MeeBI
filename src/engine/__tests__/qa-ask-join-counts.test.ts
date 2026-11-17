// QA release blocker: after joining tables, Ask must count what was asked for. Two orders, one
// product category, only one order with a gift message: "count messages" is 1, "count orders"
// and "count distinct orders" are 2. The planner used to swap the non-blank message count for a
// count of different order IDs on the lines (2).

import { describe, it, expect } from 'vitest';
import * as XLSX from 'xlsx';
import { useStore } from '../../store/store';
import { createWorkbook } from '../workbook';
import { importSpreadsheet, mergeImport } from '../../io/importer';
import { converse } from '../assistant';
import { relationshipsToAdd } from '../autoRelate';
import { newId } from '../address';
import { reachPlan } from '../assistant/reach';
import { runQuery } from '../query';
import type { Plan } from '../assistant/read';

const st = () => useStore.getState();
type Rows = (string | number | null)[][];

function open(sheets: Record<string, Rows>) {
  const wb = XLSX.utils.book_new();
  for (const [n, rows] of Object.entries(sheets)) XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(rows), n);
  st().openWorkbook(mergeImport(createWorkbook('Q'), importSpreadsheet(new Uint8Array(XLSX.write(wb, { type: 'array', bookType: 'xlsx' }))), true));
  const links = relationshipsToAdd(st().model);
  st().commit('Link', w => ({ ...w, relationships: [...w.relationships, ...links.map(r => ({ ...r, id: newId('rel') }))] }));
}
const ask = (q: string) => converse(q, st().model, { history: [] })!;

const fixture = (): Record<string, Rows> => ({
  Orders: [['Order_ID', 'Order_Date', 'Gift_Message'], ['O1', '2025-01-01', 'Happy birthday'], ['O2', '2025-01-02', null]],
  Order_Items: [['Item_ID', 'Order_ID', 'Product_ID', 'Qty'], ['I1', 'O1', 'P1', 1], ['I2', 'O1', 'P2', 2], ['I3', 'O2', 'P1', 1]],
  Products: [['Product_ID', 'Product_Name', 'Product_Category'], ['P1', 'Mug', 'Kitchen'], ['P2', 'Pan', 'Kitchen']],
});


describe('Ask keeps the requested count through a join (QA P1)', () => {
  it('relationships exist from the lines to orders and products', () => {
    open(fixture());
    expect(st().wb.relationships.filter(r => r.active).length).toBeGreaterThanOrEqual(2);
  });

  for (const [q, want] of [
    ['count gift messages by product category', 1],
    ['count orders by product category', 2],
    ['count distinct orders by product category', 2],
  ] as const) {
    it(`"${q}" gives ${want} for Kitchen`, () => {
      open(fixture());
      const r = ask(q);
      expect(r.text).toMatch(new RegExp(`Kitchen[^\\d]*\\b${want}\\b`));
      expect(r.verification?.failed ?? []).toEqual([]);
    });
  }

  it('the join planner keeps a non-blank message count as it is (the plan QA built by hand)', () => {
    open(fixture());
    const orders = st().wb.tables.find(t => t.name === 'Orders')!.id;
    const products = st().wb.tables.find(t => t.name === 'Products')!.id;
    const plan = { op: 'breakdown', table: orders, values: [{ table: orders, column: 'Gift_Message', agg: 'count' }], dim: { table: products, column: 'Product_Category' }, filters: [], found: 2 } as unknown as Plan;
    const out = reachPlan(plan, st().model).plan;
    expect(out.values[0]).toMatchObject({ table: orders, column: 'Gift_Message', agg: 'count' });
    const res = runQuery(st().model, { category: [out.dim!], values: out.values, filters: [] });
    expect(res.rows.map(r => [r.keys[0].label, r.values[0]])).toEqual([['Kitchen', 1]]);
    // a count of the orders themselves still moves to the different orders on the lines
    const orderCount = reachPlan({ ...plan, values: [{ table: orders, column: 'Order_ID', agg: 'count' }] } as Plan, st().model).plan;
    expect(orderCount.values[0]).toMatchObject({ column: 'Order_ID', agg: 'countDistinct' });
    expect(runQuery(st().model, { category: [out.dim!], values: orderCount.values, filters: [] }).rows[0].values[0]).toBe(2);
  });

  it('without a grouping, "count gift messages" counts the one filled-in message', () => {
    open(fixture());
    expect(ask('count gift messages').text).toMatch(/\b1\b/);
  });

  it('a named COUNTA measure over the message column keeps its blank handling through the join (QA retest)', () => {
    open(fixture());
    const orders = st().wb.tables.find(t => t.name === 'Orders')!.id;
    const products = st().wb.tables.find(t => t.name === 'Products')!.id;
    st().commit('Measures', w => ({ ...w, measures: [...w.measures,
      { id: 'm_gift', name: 'Gift Messages', tableId: orders, formula: 'COUNTA(Orders[Gift_Message])' },
      { id: 'm_ord', name: 'Distinct Orders', tableId: orders, formula: 'DISTINCTCOUNT(Orders[Order_ID])' },
    ] }));
    const run = (measure: string) => {
      const plan = { op: 'breakdown', table: orders, values: [{ measure }], dim: { table: products, column: 'Product_Category' }, filters: [], found: 2 } as unknown as Plan;
      const out = reachPlan(plan, st().model).plan;
      return runQuery(st().model, { category: [out.dim!], values: out.values, filters: [] }).rows.map(r => [r.keys[0].label, r.values[0]]);
    };
    expect(run('m_gift')).toEqual([['Kitchen', 1]]);
    expect(run('m_ord')).toEqual([['Kitchen', 2]]);
  });
});
