import { describe, it, expect, beforeAll } from 'vitest';
import * as XLSX from 'xlsx';
import { useStore } from '../../store/store';
import { createWorkbook } from '../workbook';
import { importSpreadsheet, mergeImport } from '../../io/importer';
import { converse, type Turn } from '../assistant';

let seed = 7;
const rnd = () => { seed = (seed * 1103515245 + 12345) % 2147483648; return seed / 2147483648; };
const pick = <T,>(a: T[]) => a[Math.floor(rnd() * a.length)];
const serial = (y: number, m: number, d: number) => Math.round((Date.UTC(y, m - 1, d) - Date.UTC(1899, 11, 30)) / 86400000);

// Everyday English: the way people type, including short forms common in Indian English
// ("region wise", "in loss"), relative dates counted from the data, and values typed in other capitals.
describe('Ask reads everyday English', () => {
  beforeAll(() => {
    const rows: unknown[][] = [['Order ID', 'Order Date', 'Region', 'Category', 'Product', 'Customer', 'Sales', 'Quantity', 'Profit', 'Discount']];
    for (let i = 0; i < 1500; i++) {
      const y = 2023 + (i % 2), m = 1 + Math.floor(rnd() * 12);
      const cat = pick(['Furniture', 'Technology', 'Office Supplies']);
      const prod = pick({ Furniture: ['Chair', 'Table', 'Bookcase'], Technology: ['Phone', 'Laptop', 'Printer'], 'Office Supplies': ['Paper', 'Binder', 'Pens'] }[cat]!);
      const sales = Math.round(20 + rnd() * 900);
      rows.push([`O-${1000 + i}`, serial(y, m, 1 + Math.floor(rnd() * 27)), pick(['East', 'West', 'North', 'South']), cat, prod, `Customer ${1 + Math.floor(rnd() * 40)}`, sales, 1 + Math.floor(rnd() * 9), Math.round(sales * (rnd() * 0.5 - 0.1)), Math.round(rnd() * 30) / 100]);
    }
    const wb = XLSX.utils.book_new();
    const ws = XLSX.utils.aoa_to_sheet(rows);
    for (let r = 1; r < rows.length; r++) ws[XLSX.utils.encode_cell({ r, c: 1 })].z = 'yyyy-mm-dd';
    XLSX.utils.book_append_sheet(wb, ws, 'Sales');
    useStore.getState().openWorkbook(mergeImport(createWorkbook('T'), importSpreadsheet(new Uint8Array(XLSX.write(wb, { type: 'array', bookType: 'xlsx' }))), true));
  });
  const ask = (q: string) => converse(q, useStore.getState().model, { history: [] as Turn[] });
  it('region wise profit', () => { const r = ask('region wise profit'); expect(r?.text, 'region wise profit').toMatch(/West has the highest total Profit/); });
  it('sales month wise', () => { const r = ask('sales month wise'); expect(r?.text, 'sales month wise').toMatch(/Jan 2023 to .*Dec 2024/); });
  it('which product is in loss', () => { const r = ask('which product is in loss'); expect(r?.text, 'which product is in loss').toMatch(/No Product is below zero/); });
  it('sales between jan and march 2024', () => { const r = ask('sales between jan and march 2024'); expect(r?.text, 'sales between jan and march 2024').toMatch(/Total Sales in Jan 2024 to Mar 2024 is 87,514/); });
  it('total profit from jan to mar 2024', () => { const r = ask('total profit from jan to mar 2024'); expect(r?.text, 'total profit from jan to mar 2024').toMatch(/Jan 2024 to Mar 2024/); });
  it('sales last 3 months', () => { const r = ask('sales last 3 months'); expect(r?.text, 'sales last 3 months').toMatch(/Oct 2024 to Dec 2024 is 69,437/); });
  it('sales last 7 days', () => { const r = ask('sales last 7 days'); expect(r?.text, 'sales last 7 days').toMatch(/21 Dec 2024 to 27 Dec 2024/); });
  it('how did sales change from jan 2024 to mar 2024', () => { const r = ask('how did sales change from jan 2024 to mar 2024'); expect(r?.text, 'how did sales change from jan 2024 to mar 2024').toMatch(/from 30,310 in Jan 2024 to 27,181 in Mar 2024/); });
  it('top product in each region', () => { const r = ask('top product in each region'); expect(r?.text, 'top product in each region').toMatch(/within each Region/); });
  it('orders above 500', () => { const r = ask('orders above 500'); expect(r?.text, 'orders above 500').toMatch(/687 orders/); });
  it('tell me about the data', () => { const r = ask('tell me about the data'); expect(r?.text, 'tell me about the data').toMatch(/1,500 orders/); });
  it('customers who never bought technology', () => { const r = ask('customers who never bought technology'); expect(r?.text, 'customers who never bought technology').toMatch(/Every Customer/); });
  it('customers who never bought laptops', () => { const r = ask('customers who never bought laptops'); expect(r?.text, 'customers who never bought laptops').toMatch(/never have Product Laptop|Every Customer/); });
  it('how much did customer 5 spend', () => { const r = ask('how much did customer 5 spend'); expect(r?.text, 'how much did customer 5 spend').toMatch(/Total Sales for Customer 5 is 17,715/); });
  it('total sales for customer 5', () => { const r = ask('total sales for customer 5'); expect(r?.text, 'total sales for customer 5').toMatch(/17,715/); });
  it('profit in percent', () => { const r = ask('profit in percent'); expect(r?.text, 'profit in percent').toMatch(/Profit Margin % is/); });
  it('how much profit we made last year', () => { const r = ask('how much profit we made last year'); expect(r?.text, 'how much profit we made last year').toMatch(/Total Profit in 2023/); });
  it('this year vs last year', () => { const r = ask('this year vs last year'); expect(r?.text, 'this year vs last year').toMatch(/from 351,700 in 2023 to 338,977 in 2024/); });
  it('why profit is down', () => { const r = ask('why profit is down'); expect(r?.text, 'why profit is down').toMatch(/2023 to .*2024/); });
  it('show sales for technology only', () => { const r = ask('show sales for technology only'); expect(r?.text, 'show sales for technology only').toMatch(/Total Sales for Technology is 210,423/); });
  it('which region is performing bad', () => { const r = ask('which region is performing bad'); expect(r?.text, 'which region is performing bad').toMatch(/South has the lowest/); });
  it('which product sold maximum quantity', () => { const r = ask('which product sold maximum quantity'); expect(r?.text, 'which product sold maximum quantity').toMatch(/highest total Quantity/); });
  it('which customer bought most laptops', () => { const r = ask('which customer bought most laptops'); expect(r?.text, 'which customer bought most laptops').toMatch(/Quantity for Laptop/); });
  it('is sales going up or down', () => { const r = ask('is sales going up or down'); expect(r?.text, 'is sales going up or down').toMatch(/fell overall/); });
  it('how much profit per order', () => { const r = ask('how much profit per order'); expect(r?.text, 'how much profit per order').toMatch(/Average Profit/); });
  it('whats the revenue', () => { const r = ask('whats the revenue'); expect(r?.text, 'whats the revenue').toMatch(/Total Sales is 690,677/); });
});
