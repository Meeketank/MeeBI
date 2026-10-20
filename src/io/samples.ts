// Sample workbooks for the start screen gallery, made on this device from a fixed seed (no
// download): sales, people (HR), finance and inventory. Each has related tables and a few
// measures; a dashboard is designed for it when it opens, like for any other data.

import type { Workbook, Raw, Measure, Relationship } from '../engine/types';
import { createWorkbook, createSheet, createTable, setStyles, patchStyle } from '../engine/workbook';
import { dateToSerial } from '../engine/values';
import { newId } from '../engine/address';
import { autoWidths } from './importer';
import { sampleWorkbook } from './sample';

export type SampleKind = 'sales' | 'hr' | 'finance' | 'inventory';

export const SAMPLES: { kind: SampleKind; title: string; desc: string; words: string }[] = [
  { kind: 'sales', title: 'Sales', desc: 'Orders, customers and products with a dashboard and a pivot.', words: 'sales revenue orders customers' },
  { kind: 'hr', title: 'People (HR)', desc: 'Employees, departments, salaries, hiring and leavers.', words: 'hr people staff employees headcount attrition payroll' },
  { kind: 'finance', title: 'Finance', desc: 'Budget against actual by account and month.', words: 'finance budget actual accounts expenses p&l ledger' },
  { kind: 'inventory', title: 'Inventory', desc: 'Stock levels, reorder points, warehouses and suppliers.', words: 'inventory stock warehouse supplier reorder' },
];

function rng(seed: number) {
  let s = seed >>> 0;
  return () => { s = (s * 1664525 + 1013904223) >>> 0; return s / 4294967296; };
}

interface Built { name: string; sheets: { name: string; rows: Raw[][]; formats?: Record<number, string> }[]; rels: [string, string, string, string][]; measures: [string, string, string, string?][] }

function assemble(b: Built): Workbook {
  let wb = createWorkbook(b.name);
  const sheets = b.sheets.map(s => {
    const sh = createSheet(s.name, s.rows);
    if (s.formats) sh.colStyles = Object.fromEntries(Object.entries(s.formats).map(([c, nf]) => [c, { nf }]));
    autoWidths(sh);
    return sh;
  });
  wb = { ...wb, sheets };
  for (const [i, s] of b.sheets.entries()) wb = createTable(wb, sheets[i].id, { r1: 0, c1: 0, r2: s.rows.length - 1, c2: s.rows[0].length - 1 }, s.name).wb;
  wb = { ...wb, sheets: wb.sheets.map((s, i) => setStyles(s, { r1: 0, c1: 0, r2: 0, c2: b.sheets[i].rows[0].length - 1 }, patchStyle({ b: true }))) };
  const tid = (name: string) => wb.tables.find(t => t.name === name)!.id;
  const relationships: Relationship[] = b.rels.map(([ft, fc, tt, tc]) => ({ id: newId('rel'), fromTable: tid(ft), fromColumn: fc, toTable: tid(tt), toColumn: tc, active: true }));
  const measures: Measure[] = b.measures.map(([table, name, formula, format]) => ({ id: newId('ms'), name, tableId: tid(table), formula, format: format ?? '#,##0' }));
  return { ...wb, relationships, measures };
}

const DATE = 'dd-mm-yyyy';

function hr(): Workbook {
  const r = rng(7), pick = <T,>(a: T[]) => a[Math.floor(r() * a.length)];
  const depts: Raw[][] = [['Department', 'Division', 'Head count budget'], ['Sales', 'Commercial', 30], ['Marketing', 'Commercial', 12], ['Engineering', 'Product', 45], ['Support', 'Operations', 20], ['Finance', 'Operations', 8], ['People', 'Operations', 6]];
  const first = ['Asha', 'Ben', 'Chen', 'Divya', 'Elena', 'Farid', 'Grace', 'Hiro', 'Isha', 'Jon', 'Kavya', 'Liam', 'Maya', 'Nikhil', 'Olu', 'Priya', 'Quinn', 'Ravi', 'Sana', 'Tom'];
  const last = ['Shah', 'Lee', 'Patel', 'Garcia', 'Okafor', 'Khan', 'Smith', 'Rao', 'Silva', 'Mehta'];
  const levels = ['Associate', 'Senior', 'Lead', 'Manager'];
  const rows: Raw[][] = [['EmployeeID', 'Name', 'Department', 'Level', 'Gender', 'Location', 'Hire Date', 'Leave Date', 'Salary', 'Performance']];
  for (let i = 1; i <= 160; i++) {
    const level = pick(levels), hire = dateToSerial(2017, 1, 1) + Math.floor(r() * 2900);
    const left = r() < 0.18 ? hire + 120 + Math.floor(r() * 900) : null;
    rows.push([`E${String(i).padStart(4, '0')}`, `${pick(first)} ${pick(last)}`, pick(depts.slice(1))[0], level, r() < 0.5 ? 'Female' : 'Male', pick(['Mumbai', 'London', 'Austin', 'Singapore']), hire, left,
      Math.round((35000 + levels.indexOf(level) * 18000 + r() * 12000) / 100) * 100, pick([1, 2, 3, 3, 4, 4, 5])]);
  }
  return assemble({
    name: 'Sample: People and HR',
    sheets: [{ name: 'Employees', rows, formats: { 6: DATE, 7: DATE, 8: '#,##0' } }, { name: 'Departments', rows: depts }],
    rels: [['Employees', 'Department', 'Departments', 'Department']],
    measures: [['Employees', 'Headcount', 'COUNTROWS(FILTER(Employees, ISBLANK(Employees[Leave Date])))'], ['Employees', 'Leavers', 'COUNT(Employees[Leave Date])'],
      ['Employees', 'Attrition %', 'DIVIDE([Leavers], COUNTROWS(Employees))', '0.0%'], ['Employees', 'Average Salary', 'AVERAGE(Employees[Salary])']],
  });
}

function finance(): Workbook {
  const r = rng(11);
  const accounts: Raw[][] = [['Account', 'Type', 'Group'], ['Product revenue', 'Income', 'Revenue'], ['Service revenue', 'Income', 'Revenue'], ['Salaries', 'Expense', 'People'], ['Rent', 'Expense', 'Premises'],
    ['Utilities', 'Expense', 'Premises'], ['Marketing', 'Expense', 'Growth'], ['Travel', 'Expense', 'Operations'], ['Software', 'Expense', 'Operations']];
  const base: Record<string, number> = { 'Product revenue': 420000, 'Service revenue': 160000, Salaries: 210000, Rent: 30000, Utilities: 6000, Marketing: 45000, Travel: 12000, Software: 18000 };
  const rows: Raw[][] = [['Month', 'Account', 'Cost Centre', 'Budget', 'Actual']];
  for (let y = 2024; y <= 2025; y++) for (let m = 1; m <= 12; m++) for (const a of accounts.slice(1)) for (const cc of ['North', 'South']) {
    const b = Math.round(base[a[0] as string] * (cc === 'North' ? 0.55 : 0.45) * (1 + (y - 2024) * 0.08) * (1 + 0.1 * Math.sin(m / 2)));
    rows.push([dateToSerial(y, m, 1), a[0], cc, b, Math.round(b * (0.85 + r() * 0.3))]);
  }
  return assemble({
    name: 'Sample: Finance budget and actual',
    sheets: [{ name: 'Ledger', rows, formats: { 0: 'mmm-yyyy', 3: '#,##0', 4: '#,##0' } }, { name: 'Accounts', rows: accounts }],
    rels: [['Ledger', 'Account', 'Accounts', 'Account']],
    measures: [['Ledger', 'Actual', 'SUM(Ledger[Actual])'], ['Ledger', 'Budget', 'SUM(Ledger[Budget])'], ['Ledger', 'Variance', '[Actual] - [Budget]'], ['Ledger', 'Variance %', 'DIVIDE([Actual] - [Budget], [Budget])', '0.0%']],
  });
}

function inventory(): Workbook {
  const r = rng(23), pick = <T,>(a: T[]) => a[Math.floor(r() * a.length)];
  const suppliers: Raw[][] = [['Supplier', 'Country', 'Lead Time (days)'], ['Northwind', 'India', 12], ['Contoso', 'Germany', 21], ['Fabrikam', 'USA', 9], ['Tailspin', 'China', 30]];
  const items: Raw[][] = [['SKU', 'Item', 'Category', 'Supplier', 'Unit Cost', 'Reorder Point']];
  const names = ['Bolt', 'Nut', 'Washer', 'Bracket', 'Hinge', 'Cable', 'Switch', 'Panel', 'Fan', 'Filter', 'Sensor', 'Valve'];
  names.forEach((n, i) => items.push([`SKU-${100 + i}`, n, i < 4 ? 'Fixings' : i < 8 ? 'Electrical' : 'Mechanical', pick(suppliers.slice(1))[0], Math.round((2 + r() * 60) * 100) / 100, 50 + Math.floor(r() * 150)]));
  const moves: Raw[][] = [['Date', 'SKU', 'Warehouse', 'Movement', 'Quantity']];
  for (let i = 0; i < 700; i++) {
    const inbound = r() < 0.35;
    moves.push([dateToSerial(2025, 1, 1) + Math.floor(r() * 365), pick(items.slice(1))[0], pick(['Pune', 'Leeds', 'Dallas']), inbound ? 'In' : 'Out', inbound ? 50 + Math.floor(r() * 250) : -(1 + Math.floor(r() * 60))]);
  }
  moves.sort((a, b) => (a[0] as number) - (b[0] as number));
  return assemble({
    name: 'Sample: Inventory',
    sheets: [{ name: 'Movements', rows: moves, formats: { 0: DATE } }, { name: 'Items', rows: items, formats: { 4: '#,##0.00' } }, { name: 'Suppliers', rows: suppliers }],
    rels: [['Movements', 'SKU', 'Items', 'SKU'], ['Items', 'Supplier', 'Suppliers', 'Supplier']],
    measures: [['Movements', 'Stock on Hand', 'SUM(Movements[Quantity])'], ['Movements', 'Units Shipped', '-SUMX(FILTER(Movements, Movements[Movement] = "Out"), Movements[Quantity])'],
      ['Movements', 'Stock Value', 'SUMX(Items, CALCULATE(SUM(Movements[Quantity])) * Items[Unit Cost])', '#,##0.00'],
      ['Items', 'Items to Reorder', 'COUNTROWS(FILTER(Items, CALCULATE(SUM(Movements[Quantity])) < Items[Reorder Point]))']],
  });
}

/** The sample a word means: "hr", "staff" and "employees" all mean the people sample. */
export function sampleKind(kind: string): SampleKind {
  const k = kind.toLowerCase();
  return (SAMPLES.find(s => s.kind === k) ?? SAMPLES.find(s => s.words.split(' ').some(w => k.includes(w))) ?? SAMPLES[0]).kind;
}

/** A sample workbook of the given kind ("sales", "hr", "finance", "inventory"; close words work too). */
export function sampleOf(kind: string): Workbook {
  const hit = sampleKind(kind);
  return hit === 'hr' ? hr() : hit === 'finance' ? finance() : hit === 'inventory' ? inventory() : sampleWorkbook();
}
