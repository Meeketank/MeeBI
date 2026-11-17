// QA release blocker (wrong counts across joined tables). A three-table model: order lines point at
// Orders and at Products, and Orders and Products are not linked to each other. Split by
// Products[Category], counts of Orders columns must count each order under every category it has a
// line in. Before the fix the DAX measures COUNTROWS, COUNTA and DISTINCTCOUNT over Orders ignored
// the category (every category showed the grand total: 2 distinct statuses for the Paid orders in
// Kitchen instead of 1, a gift-message count of 2 in each category instead of 1), and Ask's check
// reported no failure for those wrong figures.
//
// Every expected figure here is worked out independently, by joining the raw rows by hand.

import { describe, it, expect } from 'vitest';
import { createWorkbook, createTable, addSheet } from '../workbook';
import { CalcEngine } from '../calc';
import { Model } from '../model';
import { runQuery } from '../query';
import { converse } from '../assistant';
import { recheck } from '../interpret/verify';
import type { Workbook, Raw, FieldRef, VisualFilter } from '../types';

const PRODUCTS: Raw[][] = [['ProductID', 'Category'], ['P1', 'Kitchen'], ['P2', 'Kitchen'], ['P3', 'Garden'], ['P4', 'Garden'], ['P5', 'Toys'], ['P6', 'Toys']];
const ORDERS: Raw[][] = [
  ['OrderID', 'Status', 'GiftMessage'],
  ['O1', 'Paid', 'Happy birthday'],
  ['O2', 'Paid', null],
  ['O3', 'Refunded', ''],
  ['O4', 'Pending', 'Congrats'],
  ['O5', 'Paid', null],
  ['O6', 'Paid', 'Enjoy'],
  ['O7', null, null],          // no status: a blank, not a status of its own for COUNTA
  ['O8', 'Pending', null],     // no lines at all: in the grand totals of Orders, under no category
];
// duplicates: O1 has two Kitchen lines, O4 two Garden lines; O6 spans Kitchen and Toys
const ITEMS: Raw[][] = [
  ['LineID', 'OrderID', 'ProductID', 'Qty'],
  ['L1', 'O1', 'P1', 1], ['L2', 'O1', 'P2', 2], ['L3', 'O2', 'P1', 1], ['L4', 'O3', 'P3', 1],
  ['L5', 'O4', 'P3', 3], ['L6', 'O4', 'P4', 1], ['L7', 'O5', 'P4', 1], ['L8', 'O1', 'P3', 1],
  ['L9', 'O6', 'P2', 1], ['L10', 'O6', 'P5', 2], ['L11', 'O7', 'P6', 1], ['L12', 'O7', 'P5', 1],
];

function fixture() {
  let wb: Workbook = createWorkbook('Shop');
  wb.sheets[0] = { ...wb.sheets[0], name: 'Items', rows: ITEMS };
  wb = createTable(wb, wb.sheets[0].id, { r1: 0, c1: 0, r2: ITEMS.length - 1, c2: 3 }, 'Items').wb;
  let r = addSheet(wb, 'Orders', ORDERS); wb = createTable(r.wb, r.sheet.id, { r1: 0, c1: 0, r2: ORDERS.length - 1, c2: 2 }, 'Orders').wb;
  r = addSheet(wb, 'Products', PRODUCTS); wb = createTable(r.wb, r.sheet.id, { r1: 0, c1: 0, r2: PRODUCTS.length - 1, c2: 1 }, 'Products').wb;
  const [I, O, P] = wb.tables;
  wb = {
    ...wb,
    relationships: [
      { id: 'r1', fromTable: I.id, fromColumn: 'OrderID', toTable: O.id, toColumn: 'OrderID', active: true },
      { id: 'r2', fromTable: I.id, fromColumn: 'ProductID', toTable: P.id, toColumn: 'ProductID', active: true },
    ],
    measures: [
      { id: 'm1', name: 'Order Rows', tableId: O.id, formula: 'COUNTROWS(Orders)' },
      { id: 'm2', name: 'Gift Messages', tableId: O.id, formula: 'COUNTA(Orders[GiftMessage])' },
      { id: 'm3', name: 'Statuses', tableId: O.id, formula: 'DISTINCTCOUNT(Orders[Status])' },
    ],
  };
  return { wb, I, O, P, m: new Model(wb, new CalcEngine(wb)) };
}

// ── the independent working: join the raw rows by hand ──────────────────────
const blank = (v: Raw) => v === null || v === undefined || v === '';
type OrderRow = { id: string; status: Raw; gift: Raw };
const orders: OrderRow[] = ORDERS.slice(1).map(r => ({ id: r[0] as string, status: r[1], gift: r[2] }));
const categoryOf = new Map(PRODUCTS.slice(1).map(r => [r[0] as string, r[1] as string]));
const CATEGORIES = [...new Set(categoryOf.values())];
/** the orders with at least one line in the category (each once, however many lines) */
const ordersIn = (cat: string | null, keep: (o: OrderRow) => boolean = () => true) => orders.filter(o => keep(o) && (cat === null || ITEMS.slice(1).some(l => l[1] === o.id && categoryOf.get(l[2] as string) === cat)));
const expected = (cat: string | null, keep?: (o: OrderRow) => boolean) => {
  const os = ordersIn(cat, keep);
  return {
    countrows: os.length,
    counta: os.filter(o => !blank(o.gift)).length,
    distinct: new Set(os.filter(o => !blank(o.status)).map(o => String(o.status).toLowerCase())).size,
  };
};
const paid = (o: OrderRow) => o.status === 'Paid';

describe('counts of an order table split by a product category, through the order lines', () => {
  it('the hand-joined expectations are what QA described', () => {
    // two Paid orders in Kitchen (O1, O2, and O6) but one distinct status; one gift message per category
    expect(expected('Kitchen', paid).distinct).toBe(1);
    expect(expected('Kitchen').counta).toBe(2);
    expect(expected('Toys').counta).toBe(1);
  });

  const cases: { name: string; measure: string; key: 'countrows' | 'counta' | 'distinct' }[] = [
    { name: 'COUNTROWS(Orders)', measure: 'm1', key: 'countrows' },
    { name: 'COUNTA(Orders[GiftMessage])', measure: 'm2', key: 'counta' },
    { name: 'DISTINCTCOUNT(Orders[Status])', measure: 'm3', key: 'distinct' },
  ];
  for (const filt of [null, 'Paid'] as const) {
    for (const c of cases) {
      it(`${c.name} per category and in total${filt ? ', Paid orders only' : ''}`, () => {
        const { m, O, P } = fixture();
        const filters: VisualFilter[] = filt ? [{ field: { table: O.id, column: 'Status' }, values: ['spaid'] }] : [];
        const keep = filt ? paid : undefined;
        const res = runQuery(m, { category: [{ table: P.id, column: 'Category' }], values: [{ measure: c.measure }], filters });
        const got = Object.fromEntries(res.rows.map(x => [x.keys[0].label, x.values[0]]));
        for (const cat of CATEGORIES) {
          const want = expected(cat, keep)[c.key];
          expect({ cat, v: got[cat] ?? 0 }).toEqual({ cat, v: want });
        }
        expect(res.totals[0]).toBe(expected(null, keep)[c.key]);
        // the same measure evaluated directly in a filter context
        expect(m.evalMeasure(m.measure(c.measure)!, [...filters, { field: { table: P.id, column: 'Category' }, values: ['skitchen'] }])).toBe(expected('Kitchen', keep)[c.key]);
      });
    }
  }

  it('column counts (count, distinct count) of Orders columns in a visual agree too', () => {
    const { m, O, P } = fixture();
    const cat = [{ table: P.id, column: 'Category' }];
    const count = runQuery(m, { category: cat, values: [{ table: O.id, column: 'GiftMessage', agg: 'count' }, { table: O.id, column: 'Status', agg: 'countDistinct' }], filters: [] });
    for (const row of count.rows) {
      const e = expected(row.keys[0].label);
      expect([row.keys[0].label, row.values[0], row.values[1]]).toEqual([row.keys[0].label, e.counta, e.distinct]);
    }
    const p = runQuery(m, { category: cat, values: [{ table: O.id, column: 'Status', agg: 'countDistinct' }], filters: [{ field: { table: O.id, column: 'Status' }, values: ['spaid'] }] });
    expect(Object.fromEntries(p.rows.map(x => [x.keys[0].label, x.values[0]]))).toEqual({ Kitchen: 1, Garden: 1, Toys: 1 });
  });

  it('a filter straight on Orders still reaches the lines and products (one side filters many)', () => {
    const { m, I, O } = fixture();
    const f: VisualFilter[] = [{ field: { table: O.id, column: 'Status' }, values: ['spaid'] }];
    // lines of the Paid orders O1, O2, O5, O6
    expect(m.evalMeasure('COUNTROWS(Items)', f)).toBe(ITEMS.slice(1).filter(l => ['O1', 'O2', 'O5', 'O6'].includes(l[1] as string)).length);
    void I;
  });

  it('CROSSFILTER and USERELATIONSHIP calculations keep their own reading', () => {
    const { m } = fixture();
    // switching the order link off: Orders is not reached from Products at all, so every order counts
    expect(m.evalMeasure("CALCULATE(COUNTROWS(Orders), Products[Category] = \"Kitchen\", CROSSFILTER(Items[OrderID], Orders[OrderID], NONE))", [])).toBe(orders.length);
  });
});

describe('Ask on the three-table fixture', () => {
  const asks: { q: string; key: 'counta' | 'distinct'; keep?: (o: OrderRow) => boolean }[] = [
    { q: 'count of gift messages by category', key: 'counta' },
    { q: 'how many gift messages by category', key: 'counta' },
    { q: 'distinct count of status by category', key: 'distinct' },
    { q: 'distinct count of status by category for paid orders', key: 'distinct', keep: paid },
  ];
  for (const a of asks) {
    it(`"${a.q}" matches the hand-joined counts, and its check finds no failure`, () => {
      const { m } = fixture();
      const r = converse(a.q, m)!;
      expect(r.visual).toBeTruthy();
      const res = runQuery(m, { category: r.visual!.category, values: r.visual!.values, filters: r.visual!.filters ?? [] });
      for (const row of res.rows) expect([row.keys[0].label, row.values[0]]).toEqual([row.keys[0].label, expected(row.keys[0].label, a.keep)[a.key]]);
      expect(r.verification?.failed ?? []).toEqual([]);
      expect(r.verification?.passed.length).toBeGreaterThan(0);
    });
  }

  it('the check surfaces a discrepancy when the answer differs from the expected calculation', () => {
    const { m, P } = fixture();
    // put the old defect back (filters on Products never reach Orders in a measure) and ask for the counts
    (m as unknown as { bridged: (out: unknown) => unknown }).bridged = out => out;
    const value: FieldRef = { measure: 'm2' };
    const reply = {
      text: 'Kitchen has the most gift messages, at 3.', points: [], followUps: [], confidence: 0.9,
      visual: { type: 'bar' as const, title: 'Gift Messages by Category', category: [{ table: P.id, column: 'Category' }], values: [value], filters: [] },
    };
    const wrong = runQuery(m, { category: reply.visual.category, values: [value], filters: [] });
    // the defect: every category shows the grand total
    expect(new Set(wrong.rows.map(x => x.values[0]))).toEqual(new Set([expected(null).counta]));
    const v = recheck(m, reply as never)!;
    expect(v.failed.length).toBeGreaterThanOrEqual(CATEGORIES.length);
    expect(v.failed.join(' ')).toMatch(/Kitchen: the answer works out 3, but filtering the rows to Kitchen on their own gives 2/);
  });
});
