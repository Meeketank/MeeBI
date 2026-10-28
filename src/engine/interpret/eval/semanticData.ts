// Workbooks for the semantic evaluation (semantic.ts). Neither was used while the interpreter was
// tuned before it: a monthly billing table where one account has a row per month (so an ID that
// repeats is not the grain, MRR is a level and Billed is a flow), and a workbook with two tables
// that both have an Amount (so "total amount" cannot be answered without asking which).

import { createWorkbook, createSheet, createTable } from '../../workbook';
import { useStore } from '../../../store/store';
import type { Raw, Workbook } from '../../types';

const serial = (y: number, m: number, d: number) => (Date.UTC(y, m - 1, d) - Date.UTC(1899, 11, 30)) / 86400000;

function billing(): { sheet: string; rows: Raw[][] } {
  const head = ['Account ID', 'Account Name', 'Segment', 'Plan', 'Country', 'Signup Date', 'Cancel Date', 'Invoice Date', 'MRR', 'Billed', 'Seats', 'CSAT', 'Support Hours', 'Status'];
  const rows: Raw[][] = [head];
  const accounts = [
    ['A01', 'Acme', 'Enterprise', 'Scale', 'USA', [2023, 6, 12], null],
    ['A02', 'Birla Tools', 'Mid-Market', 'Growth', 'India', [2023, 9, 3], [2024, 9, 15]],
    ['A03', 'Cobalt', 'SMB', 'Starter', 'Germany', [2024, 2, 20], null],
    ['A04', 'Delta Foods', 'Enterprise', 'Growth', 'India', [2023, 11, 8], [2025, 2, 10]],
    ['A05', 'Evergreen', 'SMB', 'Starter', 'USA', [2024, 5, 1], null],
    ['A06', 'Fjord', 'Mid-Market', 'Scale', 'Germany', [2024, 8, 14], [2025, 5, 20]],
    ['A07', 'Ganesh Retail', 'SMB', 'Growth', 'India', [2024, 10, 2], null],
    ['A08', 'Helix', 'Enterprise', 'Scale', 'USA', [2025, 1, 6], null],
  ] as const;
  const price: Record<string, number> = { Starter: 40, Growth: 90, Scale: 200 };
  accounts.forEach(([id, name, seg, plan, country, su, ca], a) => {
    const signup = serial(su[0], su[1], su[2]);
    const cancel = ca ? serial(ca[0], ca[1], ca[2]) : null;
    for (let k = 0; k < 18; k++) {
      const y = 2024 + Math.floor(k / 12), m = (k % 12) + 1;
      const inv = serial(y, m, 1);
      if (inv < serial(su[0], su[1], 1) || (cancel !== null && inv > cancel)) continue;
      const seats = 5 + ((a * 3 + k) % 7);
      const mrr = price[plan] * seats;
      const billed = k % 6 === 5 ? Math.round(mrr * 0.9) : mrr;
      rows.push([id, name, seg, plan, country, signup, cancel, inv, mrr, billed, seats, (a + k) % 5 === 0 ? null : 6 + ((a * 2 + k) % 5), 2 + ((a + k * 3) % 9), cancel === null ? 'Active' : 'Cancelled']);
    }
  });
  return { sheet: 'Billing', rows };
}

function orders(prefix: string, extra: string, extras: string[], n: number, shift: number): Raw[][] {
  const rows: Raw[][] = [['Order ID', 'Order Date', 'Region', 'Amount', extra]];
  for (let i = 0; i < n; i++) rows.push([`${prefix}${100 + i}`, serial(2024, 1 + ((i + shift) % 12), 1 + (i % 27)), ['North', 'South', 'East'][i % 3], 20 + ((i * 29 + shift) % 300), extras[i % extras.length]]);
  return rows;
}

/** Support tickets: written for the second held-out set (semanticHeldOut.ts), after the first was tuned. */
function tickets(): Raw[][] {
  const rows: Raw[][] = [['Ticket ID', 'Opened Date', 'Closed Date', 'Agent', 'Team', 'Priority', 'Channel', 'Customer', 'Region', 'Resolution Hours', 'CSAT', 'Reopened', 'Cost']];
  const start = serial(2024, 7, 1);
  for (let i = 0; i < 60; i++) {
    const opened = start + i * 7;
    const open = i % 9 === 4;
    rows.push([`T-${5000 + i}`, opened, open ? null : opened + 1 + (i % 5), ['Ravi', 'Mia', 'Omar', 'Lena'][i % 4], ['Billing Desk', 'Tech', 'Onboarding'][i % 3], ['Low', 'Medium', 'High', 'Urgent'][(i * 3) % 4], ['Email', 'Chat', 'Phone'][(i + 1) % 3],
      ['Acme', 'Birla Tools', 'Cobalt', 'Delta Foods', 'Evergreen'][i % 5], ['APAC', 'EMEA', 'Americas'][(i * 2) % 3], open ? null : 2 + ((i * 7) % 30), i % 6 === 2 || open ? null : 1 + (i % 5), i % 7 === 3 ? 'Yes' : 'No', 15 + ((i * 13) % 80)]);
  }
  return rows;
}

export type SemanticDataset = 'billing' | 'pair' | 'tickets';

/** Open one of the workbooks above as the only workbook. */
export function openSemantic(name: SemanticDataset, change?: (wb: Workbook) => Workbook) {
  let wb = createWorkbook(`Eval ${name}`);
  const sheets: { name: string; rows: Raw[][] }[] = name === 'billing'
    ? [{ name: 'Billing', rows: billing().rows }]
    : name === 'tickets' ? [{ name: 'Tickets', rows: tickets() }]
    : [{ name: 'Online Orders', rows: orders('W', 'Channel', ['App', 'Web'], 30, 0) }, { name: 'Store Orders', rows: orders('S', 'Store', ['Pune Central', 'Delhi Mall', 'Mumbai Port'], 24, 5) }];
  wb = { ...wb, sheets: sheets.map(s => createSheet(s.name, s.rows)), tables: [] };
  for (const [i, s] of sheets.entries()) wb = createTable(wb, wb.sheets[i].id, { r1: 0, c1: 0, r2: s.rows.length - 1, c2: s.rows[0].length - 1 }, s.name).wb;
  if (change) wb = change(wb);
  useStore.getState().openWorkbook(wb);
  return useStore.getState().model;
}
