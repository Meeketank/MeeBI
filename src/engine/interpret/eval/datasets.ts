// Small, deterministic workbooks for the shared language evaluation. Four unrelated subjects, so a
// reading that only works for one set of column names shows up as a failure on the others.

import { createWorkbook, createSheet, createTable } from '../../workbook';
import { useStore } from '../../../store/store';
import type { Raw } from '../../types';

export type DatasetName = 'saas' | 'retail' | 'hr' | 'clinic' | 'logistics';

const serial = (y: number, m: number, d: number) => (Date.UTC(y, m - 1, d) - Date.UTC(1899, 11, 30)) / 86400000;
const pick = <T,>(xs: T[], i: number) => xs[i % xs.length];

function saas(): { sheet: string; rows: Raw[][] } {
  const head = ['Record ID', 'Subscription ID', 'Customer ID', 'Period Date', 'Signup Date', 'Churn Date', 'Plan', 'Region', 'Billing Cycle', 'List Revenue', 'Discount %', 'Net Revenue', 'Service Cost', 'Support Cost', 'Gross Profit', 'Tickets', 'Avg Resolution Hours', 'Seats', 'NPS Score'];
  const rows: Raw[][] = [head];
  for (let i = 0; i < 36; i++) {
    const lr = 100 + i * 10, d = (i % 3) / 10, nr = Math.round(lr * (1 - d) * 100) / 100, sc = 20 + (i % 5), su = 5 + (i % 2);
    rows.push([i + 1, 'S' + (i % 9), 'C' + (i % 5), serial(2023 + Math.floor(i / 12), (i % 12) + 1, 1), serial(2022, 12, 1 + (i % 9)), i % 11 === 5 ? serial(2023, 6, 30) : null,
      pick(['Basic', 'Pro', 'Enterprise'], i), pick(['East', 'West', 'North'], i), pick(['Monthly', 'Annual'], i), lr, d, nr, sc, su, Math.round((nr - sc - su) * 100) / 100, i % 4, i % 4 ? 3.5 + (i % 3) : null, 5 + (i % 7), 20 + (i % 60)]);
  }
  return { sheet: 'Subscriptions', rows };
}

function retail(): { sheet: string; rows: Raw[][] } {
  const head = ['Order ID', 'Order Date', 'Ship Date', 'Customer Name', 'Segment', 'Region', 'Category', 'Sub-Category', 'Product Name', 'Sales', 'Quantity', 'Discount', 'Profit', 'Ship Mode'];
  const rows: Raw[][] = [head];
  const subs: [string, string][] = [['Furniture', 'Chairs'], ['Furniture', 'Tables'], ['Technology', 'Phones'], ['Technology', 'Copiers'], ['Office Supplies', 'Paper'], ['Office Supplies', 'Binders']];
  for (let i = 0; i < 48; i++) {
    const [cat, sub] = pick(subs, i);
    const sales = 50 + ((i * 37) % 400), disc = pick([0, 0.1, 0.2, 0.5], i);
    rows.push(['O-' + (1000 + Math.floor(i / 2)), serial(2022 + (i % 3), (i % 12) + 1, 1 + (i % 27)), serial(2022 + (i % 3), (i % 12) + 1, 3 + (i % 25)), pick(['Asha Rao', 'Ben Cole', 'Chen Li', 'Dara Khan', 'Eva Moss'], i),
      pick(['Consumer', 'Corporate', 'Home Office'], i), pick(['Central', 'East', 'South', 'West'], i), cat, sub, `${sub} model ${i % 4}`, sales, 1 + (i % 6), disc, Math.round(sales * (0.3 - disc) * 100) / 100, pick(['Standard Class', 'First Class', 'Same Day'], i)]);
  }
  return { sheet: 'Orders', rows };
}

function hr(): { sheet: string; rows: Raw[][] } {
  const head = ['Emp ID', 'Name', 'Department', 'Job Role', 'Gender', 'Age', 'Monthly Income', 'Years At Company', 'Attrition', 'Performance Rating', 'Hire Date', 'OverTime'];
  const rows: Raw[][] = [head];
  for (let i = 0; i < 40; i++) {
    rows.push([5000 + i, `Person ${i}`, pick(['Sales', 'R&D', 'Human Resources'], i), pick(['Manager', 'Analyst', 'Engineer', 'Representative'], i), pick(['Female', 'Male'], i), 22 + (i % 35), 3000 + ((i * 431) % 9000), i % 15, i % 6 === 0 ? 'Yes' : 'No', 1 + (i % 4), serial(2010 + (i % 13), (i % 12) + 1, 5), pick(['Yes', 'No', 'No'], i)]);
  }
  return { sheet: 'Employees', rows };
}

function clinic(): { sheet: string; rows: Raw[][] } {
  const head = ['Visit ID', 'Patient ID', 'Visit Date', 'Doctor', 'Specialty', 'City', 'Fee', 'Insurance Paid', 'Wait Minutes', 'Readmitted'];
  const rows: Raw[][] = [head];
  for (let i = 0; i < 30; i++) {
    rows.push(['V' + (100 + i), 'P' + (i % 12), serial(2024, 1 + (i % 12), 1 + (i % 28)), pick(['Dr Mehta', 'Dr Silva', 'Dr Okafor'], i), pick(['Cardiology', 'Orthopedics', 'Pediatrics'], i), pick(['Pune', 'Mumbai', 'Delhi'], i), 500 + (i % 5) * 150, (i % 3) * 200, 5 + (i * 7) % 50, i % 7 === 0 ? 'Yes' : 'No']);
  }
  return { sheet: 'Visits', rows };
}

function logistics(): { sheet: string; rows: Raw[][] } {
  const head = ['Shipment No', 'Dispatch Date', 'Carrier', 'Origin', 'Destination', 'Client', 'Weight Kg', 'Freight Cost', 'Delivery Days', 'Late'];
  const rows: Raw[][] = [head];
  for (let i = 0; i < 32; i++) {
    rows.push(['SH' + (700 + i), serial(2023 + (i % 2), 1 + (i % 12), 2 + (i % 20)), pick(['BlueDart', 'DHL', 'FedEx'], i), pick(['Chennai', 'Kolkata', 'Jaipur'], i), pick(['Berlin', 'Dubai', 'Singapore', 'London'], i), pick(['Acme Corp', 'Globex', 'Initech'], i), 10 + (i * 13) % 90, 200 + (i * 37) % 800, 2 + (i % 9), i % 5 === 0 ? 'Yes' : 'No']);
  }
  return { sheet: 'Shipments', rows };
}

export const DATASETS: Record<DatasetName, () => { sheet: string; rows: Raw[][] }> = { saas, retail, hr, clinic, logistics };

/** Open one dataset as the only workbook, its sheet loaded as a table of the same name (or left a plain sheet). */
export function openDataset(name: DatasetName, opts: { asTable?: boolean } = {}) {
  const { sheet, rows } = DATASETS[name]();
  let wb = createWorkbook(`Eval ${name}`);
  const sh = createSheet(sheet, rows);
  wb = { ...wb, sheets: [sh], tables: [] };
  if (opts.asTable !== false) wb = createTable(wb, sh.id, { r1: 0, c1: 0, r2: rows.length - 1, c2: rows[0].length - 1 }, sheet).wb;
  useStore.getState().openWorkbook(wb);
  return useStore.getState().model;
}
