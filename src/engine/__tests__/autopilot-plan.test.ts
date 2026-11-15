import { describe, it, expect } from 'vitest';
import { useStore } from '../../store/store';
import { ecommerceWorkbook, type Shape } from './fixtures/ecommerce';
import { relationshipsToAdd } from '../autoRelate';
import { keyOf } from '../model';
import { readWorkbook, planPilotPages, buildPilotPage } from '../autopilotPlan';

function open(shape: Shape) {
  useStore.getState().openWorkbook(ecommerceWorkbook(shape));
  for (const r of relationshipsToAdd(useStore.getState().model)) useStore.getState().addRelationship(r);
  return useStore.getState();
}
const col = (ds: { headers: string[]; cols: unknown[][] }, name: string) => ds.cols[ds.headers.indexOf(name)];
const role = (r: ReturnType<typeof readWorkbook>, name: string) => r.sheets.find(s => s.name === name)?.role;

describe('Autopilot reads a workbook of many sheets before building', () => {
  it('tells data sheets from lookups, the calendar and unlinked lists', () => {
    const s = open({ orders: 1500 });
    const r = readWorkbook(s.wb, s.model);
    expect(r.sheets).toHaveLength(16);
    expect(s.wb.tables.find(t => t.id === r.hub)?.name).toBe('Orders');
    for (const n of ['Orders', 'Order_Items', 'Payments', 'Shipments', 'Tracking_Events', 'Reviews', 'Returns_Refunds', 'Support_Tickets', 'Marketing_Daily']) expect(role(r, n), n).toBe('fact');
    for (const n of ['Customers', 'Products', 'Sellers', 'Couriers', 'Campaigns']) expect(role(r, n), n).toBe('lookup');
    expect(role(r, 'Calendar')).toBe('calendar');
    expect(role(r, 'Fulfillment_Hubs')).toBe('reference');
    // the one thing it cannot settle: a list linked to nothing
    expect(r.questions.map(q => q.id)).toEqual(['reference']);
  });

  it('plans a handful of pages, not four per sheet, and every page builds', () => {
    const s = open({ orders: 1500 });
    const r = readWorkbook(s.wb, s.model);
    const { pages, leftOut } = planPilotPages(r);
    expect(pages.length).toBeLessThanOrEqual(8);
    expect(leftOut).toEqual([]);
    const titles = pages.map(p => p.title).join(' | ');
    // lookups, the calendar and the unlinked list get no page of their own
    for (const n of ['Customers', 'Products', 'Sellers', 'Couriers', 'Campaigns', 'Calendar', 'Fulfillment_Hubs']) expect(titles).not.toContain(n);
    // every data sheet is on a page
    const on = new Set(pages.flatMap(p => p.tableIds));
    for (const sh of r.sheets.filter(x => x.role === 'fact')) expect(on.has(sh.tableId), sh.name).toBe(true);
    for (const p of pages) {
      const plan = buildPilotPage(s.wb, s.model, p);
      expect(plan?.visuals.length, p.title).toBeGreaterThan(0);
    }
    // the main table's page splits by its lookups' columns (Customers' Age_Band, Segment…)
    const main = buildPilotPage(s.wb, s.model, pages[0])!;
    const custId = s.wb.tables.find(t => t.name === 'Customers')!.id;
    expect(main.visuals.some(v => v.category.some(c => c.table === custId))).toBe(true);
    // the person can ask for the list's page
    expect(planPilotPages(r, { reference: 'page' }).pages.map(p => p.title)).toContain('Fulfillment_Hubs: overview');
  });

  it('only reads the sheets picked with the arrow', () => {
    const s = open({ orders: 800 });
    const ids = s.wb.sheets.filter(x => ['Orders', 'Customers', 'Payments'].includes(x.name)).map(x => x.id);
    const r = readWorkbook(s.wb, s.model, ids);
    expect(r.sheets.map(x => x.name).sort()).toEqual(['Customers', 'Orders', 'Payments']);
    const { pages } = planPilotPages(r);
    expect(pages.flatMap(p => p.tableIds).every(id => r.sheets.some(x => x.tableId === id))).toBe(true);
  });

  it('asks about sheets with the same columns, and keeps 40 sheets to a few pages either way', () => {
    const s = open({ orders: 600, extraSheets: 24 });
    const r = readWorkbook(s.wb, s.model);
    expect(r.sheets).toHaveLength(40);
    const q = r.questions.find(x => x.id === 'copies');
    expect(q?.recommended).toBe('one');
    expect(r.sheets.filter(x => x.role === 'copy')).toHaveLength(24);
    const one = planPilotPages(r, { copies: 'one' });
    expect(one.pages.length).toBeLessThanOrEqual(8);
    const each = planPilotPages(r, { copies: 'each' });
    expect(each.pages.length).toBeLessThanOrEqual(12);
  });

  it('40 different sheets: at most 12 pages, and says which did not fit', () => {
    const s = open({ orders: 600, extraSheets: 24, distinct: true });
    const r = readWorkbook(s.wb, s.model);
    const { pages, leftOut } = planPilotPages(r);
    expect(pages.length).toBeLessThanOrEqual(12);
    const on = new Set(pages.filter(p => p.kind !== 'consolidated').flatMap(p => p.tableIds));
    const facts = r.sheets.filter(x => x.role === 'fact');
    expect(facts.filter(f => !on.has(f.tableId)).map(f => f.name).sort()).toEqual([...leftOut].sort());
  });
});

describe('filters passed along relationships (the speed-up behind Autopilot pages)', () => {
  it('a share measure split by a lookup column gives the same numbers as counting by hand', () => {
    const s = open({ orders: 900 });
    const orders = s.wb.tables.find(t => t.name === 'Orders')!, cust = s.wb.tables.find(t => t.name === 'Customers')!;
    const od = s.model.dataset(orders.id)!, cd = s.model.dataset(cust.id)!;
    const seg = new Map(col(cd, 'Customer_ID').map((id, i) => [id, col(cd, 'Segment')[i]]));
    const cid = col(od, 'Customer_ID'), ex = col(od, 'Is_Express');
    for (const g of ['New', 'Regular', 'Loyal']) {
      let n = 0, yes = 0;
      for (let i = 0; i < od.rowCount; i++) if (seg.get(cid[i]) === g) { n++; if (ex[i] === 'Yes') yes++; }
      const f = [{ field: { table: cust.id, column: 'Segment' }, values: [keyOf(g, 'text').key] }];
      expect(s.model.evalMeasure('COUNTROWS(Orders)', f)).toBe(n);
      expect(s.model.evalMeasure('DIVIDE(CALCULATE(COUNTROWS(Orders), Orders[Is_Express] = "Yes"), COUNTROWS(Orders))', f) as number).toBeCloseTo(yes / n, 10);
      // two hops: tracking events of the orders of these customers
      const ship = s.wb.tables.find(t => t.name === 'Shipments')!;
      const sd = s.model.dataset(ship.id)!;
      const orderSeg = new Map(col(od, 'Order_ID').map((id, i) => [id, seg.get(cid[i])]));
      const shipOk = new Set(col(sd, 'Shipment_ID').filter((_, i) => orderSeg.get(col(sd, 'Order_ID')[i]) === g));
      const ev = s.model.dataset(s.wb.tables.find(t => t.name === 'Tracking_Events')!.id)!;
      const want = col(ev, 'Shipment_ID').filter(v => shipOk.has(v)).length;
      expect(s.model.evalMeasure('COUNTROWS(Tracking_Events)', f)).toBe(want);
    }
  });
});
