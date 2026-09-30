// A realistic demo workbook: related tables, a calculated column, measures,
// a pivot table and a report — so new users can see every feature working.

import type { Workbook, Raw, Visual, Report, PivotDef, FieldRef } from '../engine/types';
import { createWorkbook, createSheet, createTable, setStyles, patchStyle } from '../engine/workbook';
import { dateToSerial } from '../engine/values';
import { newId } from '../engine/address';
import { autoWidths } from './importer';

function rng(seed: number) {
  let s = seed >>> 0;
  return () => { s = (s * 1664525 + 1013904223) >>> 0; return s / 4294967296; };
}

export function sampleWorkbook(): Workbook {
  const rand = rng(42);
  const pick = <T,>(a: T[]) => a[Math.floor(rand() * a.length)];
  let wb = createWorkbook('Sample – Sales analysis');
  const cur = wb.settings.currency;

  const regions = ['North', 'South', 'East', 'West'];
  const segments = ['Consumer', 'Corporate', 'Small Business'];
  const firstNames = ['Aarav', 'Diya', 'Kabir', 'Meera', 'Rohan', 'Sara', 'Vikram', 'Anaya', 'Ishaan', 'Nisha', 'Arjun', 'Kiara', 'Dev', 'Riya', 'Aditya', 'Tara'];
  const lastNames = ['Traders', 'Enterprises', 'Retail', 'Industries', 'Stores', 'Supplies', 'Mart', 'Solutions'];
  const customers: Raw[][] = [['CustomerID', 'Customer', 'Region', 'Segment']];
  for (let i = 1; i <= 40; i++) customers.push([`C${String(i).padStart(3, '0')}`, `${pick(firstNames)} ${pick(lastNames)}`, pick(regions), pick(segments)]);

  const products: Raw[][] = [
    ['Product', 'Category', 'Unit Price', 'Unit Cost'],
    ['Laptop', 'Electronics', 55000, 41000], ['Monitor', 'Electronics', 12000, 8400], ['Keyboard', 'Accessories', 1500, 700],
    ['Mouse', 'Accessories', 800, 350], ['Desk', 'Furniture', 9000, 5600], ['Chair', 'Furniture', 7000, 4100],
    ['Printer', 'Electronics', 15000, 11000], ['Headset', 'Accessories', 2500, 1200],
  ];

  const sales: Raw[][] = [['OrderID', 'Date', 'CustomerID', 'Product', 'Units', 'Discount', 'Revenue']];
  const start = dateToSerial(2024, 1, 1);
  for (let i = 1; i <= 600; i++) {
    const d = start + Math.floor(rand() * 730);
    const p = pick(products.slice(1));
    const units = (p[2] as number) > 20000 ? 1 + Math.floor(rand() * 4) : 1 + Math.floor(rand() * 20);
    const disc = pick([0, 0, 0, 0.05, 0.1]);
    sales.push([`SO-${10000 + i}`, d, pick(customers.slice(1))[0], p[0], units, disc, null]);
  }
  sales.sort((a, b) => (typeof a[1] === 'number' && typeof b[1] === 'number' ? a[1] - b[1] : 0));
  // calculated column using structured references
  for (let r = 1; r < sales.length; r++) sales[r][6] = '=[@Units]*XLOOKUP([@Product],Products[Product],Products[Unit Price])*(1-[@Discount])';

  const salesSheet = createSheet('Sales', sales);
  salesSheet.freeze = { rows: 1, cols: 0 };
  salesSheet.colStyles = { 1: { nf: 'dd-mmm-yyyy' }, 5: { nf: '0%' }, 6: { nf: `"${cur}"#,##0` } };
  const custSheet = createSheet('Customers', customers);
  custSheet.freeze = { rows: 1, cols: 0 };
  const prodSheet = createSheet('Products', products);
  prodSheet.colStyles = { 2: { nf: `"${cur}"#,##0` }, 3: { nf: `"${cur}"#,##0` } };
  for (const s of [salesSheet, custSheet, prodSheet]) autoWidths(s);
  salesSheet.colWidths[6] = 120;
  wb = { ...wb, sheets: [salesSheet, custSheet, prodSheet] };

  wb = createTable(wb, salesSheet.id, { r1: 0, c1: 0, r2: sales.length - 1, c2: 6 }, 'Sales').wb;
  wb = createTable(wb, custSheet.id, { r1: 0, c1: 0, r2: customers.length - 1, c2: 3 }, 'Customers').wb;
  wb = createTable(wb, prodSheet.id, { r1: 0, c1: 0, r2: products.length - 1, c2: 3 }, 'Products').wb;
  // bold headers
  wb = { ...wb, sheets: wb.sheets.map(s => setStyles(s, { r1: 0, c1: 0, r2: 0, c2: 7 }, patchStyle({ b: true }))) };

  const [S, C, P] = wb.tables;
  wb.relationships = [
    { id: newId('rel'), fromTable: S.id, fromColumn: 'CustomerID', toTable: C.id, toColumn: 'CustomerID', active: true },
    { id: newId('rel'), fromTable: S.id, fromColumn: 'Product', toTable: P.id, toColumn: 'Product', active: true },
  ];
  const mRev = { id: newId('ms'), name: 'Total Revenue', tableId: S.id, formula: 'SUM(Sales[Revenue])', format: `"${cur}"#,##0` };
  const mUnits = { id: newId('ms'), name: 'Units Sold', tableId: S.id, formula: 'SUM(Sales[Units])', format: '#,##0' };
  const mOrders = { id: newId('ms'), name: 'Orders', tableId: S.id, formula: 'COUNTA(Sales[OrderID])', format: '#,##0' };
  const mAov = { id: newId('ms'), name: 'Avg Order Value', tableId: S.id, formula: '[Total Revenue]/[Orders]', format: `"${cur}"#,##0` };
  wb.measures = [mRev, mUnits, mOrders, mAov];

  const f = (table: string, column: string, extra: Partial<FieldRef> = {}): FieldRef => ({ table, column, ...extra });
  const m = (id: string): FieldRef => ({ measure: id });
  const vis = (v: Partial<Visual> & Pick<Visual, 'type' | 'layout'>): Visual => ({ id: newId('vz'), category: [], values: [], filters: [], format: { showLegend: true }, ...v });
  const report: Report = {
    id: newId('rp'), name: 'Sales overview',
    pages: [{
      id: newId('pg'), name: 'Overview', filters: [],
      visuals: [
        vis({ type: 'card', title: 'Total revenue', values: [m(mRev.id)], layout: { x: 0, y: 0, w: 3, h: 3 } }),
        vis({ type: 'card', title: 'Orders', values: [m(mOrders.id)], layout: { x: 3, y: 0, w: 3, h: 3 } }),
        vis({ type: 'card', title: 'Units sold', values: [m(mUnits.id)], layout: { x: 6, y: 0, w: 3, h: 3 } }),
        vis({ type: 'card', title: 'Avg order value', values: [m(mAov.id)], layout: { x: 9, y: 0, w: 3, h: 3 } }),
        vis({ type: 'column', title: 'Revenue by month', category: [f(S.id, 'Date', { dateLevel: 'yearMonth' })], values: [m(mRev.id)], layout: { x: 0, y: 3, w: 8, h: 8 } }),
        vis({ type: 'slicer', title: 'Region', category: [f(C.id, 'Region')], layout: { x: 8, y: 3, w: 4, h: 4 }, format: { slicerStyle: 'buttons' } }),
        vis({ type: 'slicer', title: 'Year', category: [f(S.id, 'Date', { dateLevel: 'year' })], layout: { x: 8, y: 7, w: 4, h: 4 }, format: { slicerStyle: 'buttons' } }),
        vis({ type: 'bar', title: 'Revenue by category', category: [f(P.id, 'Category')], values: [m(mRev.id)], sort: { by: 'value', dir: 'desc' }, layout: { x: 0, y: 11, w: 4, h: 8 }, format: { showLabels: true } }),
        vis({ type: 'donut', title: 'Revenue by segment', category: [f(C.id, 'Segment')], values: [m(mRev.id)], layout: { x: 4, y: 11, w: 4, h: 8 }, format: { showLegend: true } }),
        vis({ type: 'table', title: 'Top customers', category: [f(C.id, 'Customer')], values: [m(mRev.id), m(mOrders.id)], sort: { by: 'value', dir: 'desc' }, topN: 10, layout: { x: 8, y: 11, w: 4, h: 8 } }),
        vis({ type: 'stackedColumn', title: 'Units by region and category', category: [f(C.id, 'Region')], series: f(P.id, 'Category'), values: [f(S.id, 'Units', { agg: 'sum' })], layout: { x: 0, y: 19, w: 6, h: 8 } }),
        vis({ type: 'line', title: 'Orders by quarter', category: [f(S.id, 'Date', { dateLevel: 'quarter' })], values: [m(mOrders.id)], layout: { x: 6, y: 19, w: 6, h: 8 }, format: { showLabels: true } }),
      ],
    }],
  };
  const pivot: PivotDef = {
    id: newId('pv'), name: 'Revenue by region × category', tableId: S.id,
    rows: [f(C.id, 'Region'), f(C.id, 'Segment')], cols: [f(P.id, 'Category')], values: [f(S.id, 'Revenue', { agg: 'sum' })],
    filters: [], showRowTotals: true, showColTotals: true, showSubtotals: true, valueDisplay: 'raw',
  };
  return { ...wb, reports: [report], pivots: [pivot] };
}
