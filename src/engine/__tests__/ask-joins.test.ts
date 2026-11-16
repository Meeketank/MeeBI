// Ask works out how tables join, the way a person would, on workbooks it has never seen: through
// a lines table that points at both sides, through a table both point at, by codes whose headings
// differ, and with a one-click link when nothing joins them yet. Every figure is compared with the
// same sum worked out here from the raw rows.

import { describe, it, expect } from 'vitest';
import * as XLSX from 'xlsx';
import { useStore } from '../../store/store';
import { createWorkbook } from '../workbook';
import { importSpreadsheet, mergeImport } from '../../io/importer';
import { converse } from '../assistant';
import { relationshipsToAdd, linkOffers } from '../autoRelate';
import { newId } from '../address';
import { runQuery } from '../query';

const st = () => useStore.getState();
type Rows = (string | number | null)[][];

function open(sheets: Record<string, Rows>, link = true) {
  const wb = XLSX.utils.book_new();
  for (const [n, rows] of Object.entries(sheets)) XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(rows), n);
  st().openWorkbook(mergeImport(createWorkbook('J'), importSpreadsheet(new Uint8Array(XLSX.write(wb, { type: 'array', bookType: 'xlsx' }))), true));
  if (link) {
    const links = relationshipsToAdd(st().model);
    st().commit('Link', w => ({ ...w, relationships: [...w.relationships, ...links.map(r => ({ ...r, id: newId('rel') }))] }));
  }
}
const ask = (q: string) => converse(q, st().model, { history: [] })!;
const tid = (name: string) => st().wb.tables.find(t => t.name === name)!.id;
const fig = (x: number) => Math.round(x).toLocaleString('en-US');
const num = (s: string) => Number(s.replace(/,/g, ''));

// a shop: orders with a state and an order-level amount, lines with the product and their own value,
// products with a category, shipments with a courier, and reviews of the order
const STATES = ['Kerala', 'Punjab', 'Goa', 'Assam'];
const CATS = ['Toys', 'Garden', 'Kitchen', 'Books', 'Music'];
const COURIERS = ['Swiftly', 'Parcelo', 'Boxer'];
function shop() {
  const products: Rows = [['SKU', 'Title', 'Department']];
  for (let i = 1; i <= 40; i++) products.push([`SK-${1000 + i}`, `Item ${i}`, CATS[(i * 7) % 5]]);
  const orders: Rows = [['Order Ref', 'Placed On', 'Ship State', 'Order Amount', 'Paid Amount']];
  const lines: Rows = [['Line Ref', 'Order Ref', 'Line No', 'SKU', 'Qty', 'Line Value']];
  const ships: Rows = [['Parcel', 'Order Ref', 'Carrier', 'Parcel Seq']];
  const carriers: Rows = [['Carrier', 'Carrier Name']];
  COURIERS.forEach((c, i) => carriers.push([`CR${i + 1}`, c]));
  const reviews: Rows = [['Review Ref', 'Order Ref', 'Stars']];
  let ln = 0, pn = 0;
  for (let o = 1; o <= 300; o++) {
    const id = `ORD${String(o).padStart(5, '0')}`;
    const n = (o % 3) + 1;
    let amt = 0;
    for (let k = 1; k <= n; k++) {
      const sku = `SK-${1000 + ((o * 13 + k * 7) % 40) + 1}`;
      const qty = ((o + k) % 4) + 1, val = qty * (10 + ((o * k) % 37));
      amt += val;
      lines.push([`L${++ln}`, id, k, sku, qty, val]);
    }
    orders.push([id, `2025-${String((o % 12) + 1).padStart(2, '0')}-0${(o % 9) + 1}`, STATES[o % 4], amt, o % 10 === 0 ? amt - 5 : amt]);
    for (let p = 0; p < (o % 4 === 0 ? 2 : 1); p++) ships.push([`P${++pn}`, id, `CR${((o + p) % 3) + 1}`, p + 1]);
    if (o % 2) reviews.push([`R${o}`, id, (o % 5) + 1]);
  }
  return { Orders: orders, Lines: lines, Products: products, Shipments: ships, Carriers: carriers, Reviews: reviews };
}

describe('Ask joins tables it was never told how to join', () => {
  it('splits sales by a category on another table through the lines (any names)', () => {
    const d = shop();
    open(d);
    const orderState = new Map(d.Orders.slice(1).map(r => [r[0], r[2]]));
    const cat = new Map(d.Products.slice(1).map(r => [r[0], r[2]]));
    const want = new Map<string, number>();
    for (const l of d.Lines.slice(1)) if (orderState.get(l[1]) === 'Kerala') want.set(cat.get(l[3]) as string, (want.get(cat.get(l[3]) as string) ?? 0) + (l[5] as number));
    const best = [...want].sort((a, b) => b[1] - a[1])[0];
    const r = ask('which department is best selling in Kerala?');
    expect(r.text).toContain(best[0]);
    expect(r.text).toContain(fig(best[1]));
    expect(r.text).not.toMatch(/No relationship path|not linked/);
    // the checks ran, and none failed
    expect(r.verification?.passed.length).toBeGreaterThan(0);
    expect(r.verification?.failed).toEqual([]);
  });

  it('counts each order once under every department it has a line in', () => {
    const d = shop();
    open(d);
    const cat = new Map(d.Products.slice(1).map(r => [r[0], r[2]]));
    const sets = new Map<string, Set<unknown>>();
    for (const l of d.Lines.slice(1)) { const c = cat.get(l[3]) as string; if (!sets.has(c)) sets.set(c, new Set()); sets.get(c)!.add(l[1]); }
    const r = ask('number of orders by department');
    for (const [c, s] of sets) expect(r.text + r.points.join(' ')).toContain(`${c} ${fig(s.size)}`);
    // they overlap, so no share of a total is claimed
    expect(r.points.join(' ')).not.toMatch(/in all|of the total/);
  });

  it('averages review stars by courier, meeting at the order both point to', () => {
    const d = shop();
    open(d);
    const name = new Map(d.Carriers.slice(1).map(r => [r[0], r[1]]));
    const byOrder = new Map<unknown, Set<string>>();
    for (const s of d.Shipments.slice(1)) { if (!byOrder.has(s[1])) byOrder.set(s[1], new Set()); byOrder.get(s[1])!.add(name.get(s[2]) as string); }
    const sum = new Map<string, [number, number]>();
    for (const rv of d.Reviews.slice(1)) for (const c of byOrder.get(rv[1]) ?? []) { const a = sum.get(c) ?? [0, 0]; a[0] += rv[2] as number; a[1]++; sum.set(c, a); }
    const r = ask('average stars by carrier');
    expect(r.visual?.category[0].column).toBe('Carrier Name');
    const res = runQuery(st().model, { category: r.visual!.category, values: r.visual!.values, filters: r.visual!.filters ?? [] });
    for (const row of res.rows) { const [s, n] = sum.get(row.keys[0].label)!; expect(row.values[0]).toBeCloseTo(s / n, 9); }
    expect(r.verification?.failed).toEqual([]);
    expect(r.verification?.passed.length).toBeGreaterThan(0);
  });

  it('says how an order amount was matched when only the order has it', () => {
    const d = shop();
    open(d);
    const cat = new Map(d.Products.slice(1).map(r => [r[0], r[2]]));
    const amt = new Map(d.Orders.slice(1).map(r => [r[0], r[4] as number]));
    const sets = new Map<string, Set<unknown>>();
    for (const l of d.Lines.slice(1)) { const c = cat.get(l[3]) as string; if (!sets.has(c)) sets.set(c, new Set()); sets.get(c)!.add(l[1]); }
    const r = ask('total paid amount by department');
    for (const [c, s] of sets) expect(r.text + r.points.join(' ')).toContain(`${c} ${fig([...s].reduce((t: number, o) => t + amt.get(o as string)!, 0))}`);
    expect((r.caveats ?? []).join(' ')).toMatch(/reached through Lines/);
  });

  it('leaves a second path between two tables switched off, so no line is dropped', () => {
    const d = shop();
    // lines also name their parcel, which names the order: a second way from lines to orders
    d.Lines[0].push('Parcel');
    const parcelOf = new Map(d.Shipments.slice(1).map(s => [s[1], s[0]]));
    d.Lines.slice(1).forEach((l, i) => l.push(i % 5 === 0 ? null : parcelOf.get(l[1]) as string));
    open(d);
    const rels = st().wb.relationships;
    const active = rels.filter(r => r.active).map(r => `${st().wb.tables.find(t => t.id === r.fromTable)?.name}>${st().wb.tables.find(t => t.id === r.toTable)?.name}`);
    expect(active).toContain('Lines>Orders');
    expect(active).not.toContain('Lines>Shipments');
    const kerala = d.Lines.slice(1).filter(l => d.Orders.find(o => o[0] === l[1])![2] === 'Kerala').reduce((t, l) => t + (l[5] as number), 0);
    expect(num(/is ([\d,]+)/.exec(ask('total line value in Kerala').text)![1])).toBe(kerala);
  });
});

describe('codes with different headings, and tables with no link', () => {
  // timesheets name the employee by code; employees name their unit; units belong to a division
  function hr() {
    const units: Rows = [['Unit', 'Unit Title', 'Division']];
    ['North Ops', 'South Ops', 'Finance', 'People', 'Tech'].forEach((u, i) => units.push([`U${i + 1}`, u, i < 2 ? 'Operations' : i === 4 ? 'Technology' : 'Corporate']));
    const staff: Rows = [['Staff Code', 'Full Name', 'Unit']];
    for (let i = 1; i <= 60; i++) staff.push([`E${100 + i}`, `Person ${i}`, `U${(i % 5) + 1}`]);
    const sheets: Rows = [['Entry', 'Who', 'Week', 'Hours Logged']];
    for (let i = 1; i <= 500; i++) sheets.push([i, `E${100 + ((i * 7) % 60) + 1}`, (i % 12) + 1, 20 + (i % 23)]);
    return { Timesheets: sheets, Staff: staff, Units: units };
  }

  it('follows two links to a division from codes named differently', () => {
    const d = hr();
    open(d);
    const unitOf = new Map(d.Staff.slice(1).map(r => [r[0], r[2]]));
    const div = new Map(d.Units.slice(1).map(r => [r[0], r[2]]));
    const want = new Map<string, number>();
    for (const t of d.Timesheets.slice(1)) { const v = div.get(unitOf.get(t[1]) ?? null) as string; want.set(v, (want.get(v) ?? 0) + (t[3] as number)); }
    const r = ask('total hours logged by division');
    for (const [v, x] of want) expect(r.text + r.points.join(' ')).toContain(`${v} ${fig(x)}`);
    expect(r.verification?.failed).toEqual([]);
  });

  it('offers the link a person would make, then answers once it is made', () => {
    // store numbers are plain whole numbers with headings that say nothing about being a key
    const stores: Rows = [['Branch', 'Town']];
    for (let i = 0; i < 30; i++) stores.push([5000 + i * 3, ['Pune', 'Nashik', 'Surat'][i % 3]]);
    const sales: Rows = [['Till', 'Takings']];
    for (let i = 0; i < 400; i++) sales.push([5000 + ((i * 11) % 30) * 3, 100 + (i % 50)]);
    open({ Sales: sales, Stores: stores });
    expect(st().wb.relationships.length).toBe(0);
    const offers = linkOffers(st().model, tid('Sales'), [tid('Stores')]);
    expect(offers[0]).toMatchObject({ fromTable: tid('Sales'), fromColumn: 'Till', toTable: tid('Stores'), toColumn: 'Branch' });
    const r = ask('total takings by town');
    expect(r.text).toMatch(/not linked yet/);
    expect(r.link?.[0]).toMatchObject({ fromColumn: 'Till', toColumn: 'Branch' });
    st().commit('Link', w => ({ ...w, relationships: [...w.relationships, { id: newId('rel'), ...r.link![0], active: true }] }));
    const town = new Map(stores.slice(1).map(s => [s[0], s[1]]));
    const want = new Map<string, number>();
    for (const s of sales.slice(1)) { const t = town.get(s[0]) as string; want.set(t, (want.get(t) ?? 0) + (s[1] as number)); }
    const again = ask('total takings by town');
    for (const [t, x] of want) expect(again.text + again.points.join(' ')).toContain(`${t} ${fig(x)}`);
  });

  it('says plainly when two tables share nothing', () => {
    open({ Sales: [['Region', 'Amount'], ['East', 5], ['West', 7], ['East', 2]], Weather: [['Day', 'Rain mm'], ['Mon', 3], ['Tue', 0]] });
    const r = ask('total amount by day');
    expect(r.text).not.toMatch(/No relationship path|Data > Relationships\.$/);
  });
});

describe('lists and the questions offered after them', () => {
  it('lists names with a checked count and offers sales by them, never a step number', () => {
    const d = shop();
    // tracking events: a big table whose only number is a step in a sequence
    const ev: Rows = [['Event', 'Parcel', 'Event Sequence', 'Status']];
    let e = 0;
    for (const s of d.Shipments.slice(1)) for (let k = 1; k <= 4; k++) ev.push([`EV${++e}`, s[0], k, ['Packed', 'Shipped', 'Out', 'Done'][k - 1]]);
    const sellers: Rows = [['Seller Code', 'Seller Name', 'Seller City']];
    for (let i = 1; i <= 12; i++) sellers.push([`SL${i}`, `Shop ${i}`, ['Mumbai', 'Delhi', 'Agra'][i % 3]]);
    d.Lines[0].push('Seller Code');
    d.Lines.slice(1).forEach((l, i) => l.push(`SL${(i % 12) + 1}`));
    open({ ...d, Events: ev, Sellers: sellers });
    const r = ask('name all the sellers in mumbai');
    const want = sellers.slice(1).filter(s => s[2] === 'Mumbai').map(s => s[1] as string);
    expect(r.text).toMatch(new RegExp(`^There are ${want.length} sellers in Mumbai`));
    for (const w of want) expect(r.text).toContain(w);
    expect(r.verification?.passed.length).toBe(1);
    expect(r.verification?.notChecked).toEqual([]);
    expect(r.followUps.join(' ')).not.toMatch(/Sequence/i);
    expect(r.followUps.join(' ')).toMatch(/Line Value by seller/);
  });
});

describe('a model that already has two active paths between two tables', () => {
  it('filters the lines by their own order, not again through their parcels', () => {
    const d = shop();
    d.Lines[0].push('Parcel');
    const parcelOf = new Map(d.Shipments.slice(1).map(s => [s[1], s[0]]));
    d.Lines.slice(1).forEach((l, i) => l.push(i % 5 === 0 ? null : parcelOf.get(l[1]) as string));
    open(d);
    // as a Power BI file can bring it: every link switched on
    st().commit('All on', w => ({ ...w, relationships: w.relationships.map(r => ({ ...r, active: true })) }));
    const kerala = d.Lines.slice(1).filter(l => d.Orders.find(o => o[0] === l[1])![2] === 'Kerala').reduce((t, l) => t + (l[5] as number), 0);
    expect(num(/is ([\d,]+)/.exec(ask('total line value in Kerala').text)![1])).toBe(kerala);
  });

});
