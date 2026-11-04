import { beforeEach, describe, expect, it } from 'vitest';
import * as XLSX from 'xlsx';
import { useStore } from '../../store/store';
import { createWorkbook } from '../workbook';
import { importSpreadsheet, mergeImport } from '../../io/importer';
import { converse } from '../assistant';
import { linkTablesForAsk } from '../../store/askLinks';

const st = () => useStore.getState();
const cities = ['Pune', 'Delhi', 'Mumbai', 'Chennai'], segs = ['Consumer', 'Corporate', 'Home Office'], cats = ['Furniture', 'Tech', 'Office'];
const customers = [['CustomerID', 'Customer Name', 'Segment', 'City'], ...Array.from({ length: 30 }, (_, i) => [`C${i + 1}`, `Cust ${i + 1}`, segs[i % 3], cities[i % 4]])];
const products = [['ProductID', 'Product Name', 'Category', 'Unit Cost'], ...Array.from({ length: 12 }, (_, i) => [`P${i + 1}`, `Prod ${i + 1}`, cats[i % 3], 10 + i])];
const orders = [['OrderID', 'CustomerID', 'ProductID', 'Order Date', 'Quantity', 'Sales'], ...Array.from({ length: 200 }, (_, i) => [`O${i + 1}`, `C${(i * 7 + (i % 5)) % 28 + 1}`, `P${(i * 5) % 12 + 1}`, `2025-${String((i % 12) + 1).padStart(2, '0')}-10`, (i % 5) + 1, 50 + ((i * 37) % 400)])];

function open() {
  const wb = XLSX.utils.book_new();
  for (const [n, rows] of Object.entries({ Orders: orders, Customers: customers, Products: products })) XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(rows), n);
  st().openWorkbook(mergeImport(createWorkbook('M'), importSpreadsheet(new Uint8Array(XLSX.write(wb, { type: 'array', bookType: 'xlsx' }))), true));
}
const ask = (q: string) => converse(q, st().model, {})!;
// the sales of the orders whose customer matches
const salesWhere = (test: (c: unknown[]) => boolean) => orders.slice(1).filter(o => test(customers.find(c => c[0] === o[1])!)).reduce((s, o) => s + (o[5] as number), 0);

describe('Ask across several tables', () => {
  beforeEach(open);

  it('says the tables are not linked instead of giving the grand total', () => {
    const r = ask('total sales for corporate customers');
    expect(r.text).toMatch(/not linked/);
    expect(r.visual).toBeUndefined();
    expect(r.confidence).toBeLessThanOrEqual(0.5);
  });

  it('links the tables once, says so, and can be undone', () => {
    const said = linkTablesForAsk();
    expect(said).toMatch(/I linked Orders to (Customers|Products)/);
    expect(st().wb.relationships?.length).toBe(2);
    expect(linkTablesForAsk()).toBeNull();
    const r = ask('total sales for corporate customers in pune');
    const want = salesWhere(c => c[2] === 'Corporate' && c[3] === 'Pune');
    expect(r.text.replace(/,/g, '')).toContain(String(want));
  });

  it('finds the customers with no orders', () => {
    linkTablesForAsk();
    const used = new Set(orders.slice(1).map(o => o[1]));
    const none = customers.slice(1).filter(c => !used.has(c[0]));
    expect(ask('how many customers have no orders').text).toMatch(new RegExp(`^${none.length} of 30 customers`));
    const listed = ask('customers who never ordered').text;
    for (const c of none) expect(listed).toContain(String(c[0]));
    expect(ask('which products have never sold').text).toMatch(/Every one of the 12 products/);
  });

  it('splits by two fields from two tables', () => {
    linkTablesForAsk();
    const r = ask('sales by category and segment');
    expect(r.visual?.type).toBe('stackedColumn');
    expect(r.visual?.category[0].column).toBe('Category');
    expect(r.visual?.series?.column).toBe('Segment');
    expect(r.text).toMatch(/^By Category and Segment, the highest total Sales is \w+ \/ [\w ]+ at/);
  });

  it('reads "orders per customer city" as a split by City', () => {
    linkTablesForAsk();
    const r = ask('number of orders per customer city');
    expect(r.visual?.category[0].column).toBe('City');
    expect(r.text).not.toMatch(/Orders per Customer/);
  });
});
