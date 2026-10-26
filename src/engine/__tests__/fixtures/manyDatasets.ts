// Made-up datasets of different shapes and naming styles, used to check that Ask, the schema
// reader and the build validator work on any data, not only on Superstore or HR files.
// Each one is deterministic so a test can state its exact figures.

let seed = 11;
const rnd = () => { seed = (seed * 1103515245 + 12345) % 2147483648; return seed / 2147483648; };
const pick = <T,>(a: T[]) => a[Math.floor(rnd() * a.length)];
const day = (y: number, m: number, d: number) => new Date(Date.UTC(y, m - 1, d));

/** SaaS subscriptions, one row per subscription invoice, with three dates that mean different things. */
export function saasRows(n = 300): unknown[][] {
  seed = 11;
  const rows: unknown[][] = [['Subscription ID', 'Customer ID', 'Plan', 'Region', 'Signup Date', 'Invoice Date', 'Snapshot Date', 'MRR', 'Seats', 'Hosting Expense', 'Support Tickets', 'Service Cost', 'Churned']];
  for (let i = 0; i < n; i++) {
    const plan = pick(['Basic', 'Pro', 'Enterprise']);
    const mrr = plan === 'Basic' ? 50 + Math.round(rnd() * 50) : plan === 'Pro' ? 200 + Math.round(rnd() * 200) : 1000 + Math.round(rnd() * 1500);
    const y = 2023 + Math.floor(rnd() * 2), m = 1 + Math.floor(rnd() * 12);
    rows.push([`SUB-${1000 + i}`, `C${100 + Math.floor(rnd() * 120)}`, plan, pick(['North America', 'Europe', 'APAC']), day(y - 1, m, 1 + Math.floor(rnd() * 27)), day(y, m, 1 + Math.floor(rnd() * 27)), day(y, m, 28), mrr, 1 + Math.floor(rnd() * 40), Math.round(mrr * 0.2), Math.floor(rnd() * 9), Math.round(mrr * 0.1), rnd() < 0.15 ? 'Yes' : 'No']);
  }
  return rows;
}

/** Warehouse shipments with snake_case names, identifier codes that look like numbers, and a cost that is sometimes blank or zero. */
export function shipmentRows(n = 250): unknown[][] {
  seed = 23;
  const rows: unknown[][] = [['shipment_ref', 'warehouse', 'product_line', 'postal_code', 'ship_date', 'units_shipped', 'unit_cost', 'freight_cost', 'delivery_days']];
  for (let i = 0; i < n; i++) {
    const units = 1 + Math.floor(rnd() * 80);
    rows.push([String(i + 1).padStart(6, '0'), pick(['Leeds', 'Bristol', 'Glasgow', 'Cardiff']), pick(['Garden', 'Kitchen', 'Tools', 'Lighting', 'Paint']), String(10000 + Math.floor(rnd() * 89999)), day(2024, 1 + Math.floor(rnd() * 12), 1 + Math.floor(rnd() * 27)), units, +(2 + rnd() * 30).toFixed(2), rnd() < 0.06 ? '' : rnd() < 0.05 ? 0 : +(units * (0.5 + rnd())).toFixed(2), 1 + Math.floor(rnd() * 9)]);
  }
  return rows;
}

/** Hospital admissions, with a true/false flag and two dates. */
export function admissionRows(n = 260): unknown[][] {
  seed = 37;
  const rows: unknown[][] = [['Patient Id', 'Department', 'Attending Doctor', 'Admitted On', 'Discharged On', 'Length Of Stay', 'Treatment Cost', 'Age', 'Readmitted']];
  for (let i = 0; i < n; i++) {
    const stay = 1 + Math.floor(rnd() * 14);
    const m = 1 + Math.floor(rnd() * 12), d = 1 + Math.floor(rnd() * 14);
    rows.push([`P${5000 + i}`, pick(['Cardiology', 'Oncology', 'Orthopaedics', 'Neurology', 'Paediatrics']), pick(['Dr Rao', 'Dr Silva', 'Dr Chen', 'Dr Okafor', 'Dr Novak', 'Dr Haddad']), day(2024, m, d), day(2024, m, d + stay), stay, Math.round(800 + stay * 650 + rnd() * 2000), 5 + Math.floor(rnd() * 85), rnd() < 0.18]);
  }
  return rows;
}

/** Marketing campaigns, one row per campaign per day, with a percentage column that must not be averaged blindly. */
export function campaignRows(n = 240): unknown[][] {
  seed = 41;
  const rows: unknown[][] = [['Campaign Name', 'Channel', 'Day', 'Impressions', 'Clicks', 'Conversions', 'Spend', 'CTR']];
  for (let i = 0; i < n; i++) {
    const imp = 1000 + Math.floor(rnd() * 20000);
    const clicks = Math.floor(imp * (0.005 + rnd() * 0.05));
    rows.push([pick(['Spring Promo', 'Brand Lift', 'Retarget', 'Black Friday', 'Newsletter']), pick(['Search', 'Social', 'Email', 'Display']), day(2024, 1 + (i % 12), 1 + (i % 27)), imp, clicks, Math.floor(clicks * rnd() * 0.2), +(clicks * (0.2 + rnd())).toFixed(2), +(clicks / imp).toFixed(4)]);
  }
  return rows;
}

/** Month-end account balances: a snapshot, where adding balances across months is wrong. */
export function balanceRows(): unknown[][] {
  seed = 53;
  const rows: unknown[][] = [['Account No', 'Branch', 'Segment', 'Snapshot Month', 'Closing Balance']];
  for (let a = 0; a < 30; a++) {
    const branch = pick(['Pune', 'Mumbai', 'Delhi']), seg = pick(['Retail', 'SME', 'Corporate']);
    let bal = 5000 + Math.floor(rnd() * 50000);
    for (let m = 1; m <= 6; m++) { bal = Math.round(bal * (0.95 + rnd() * 0.1)); rows.push([`AC${9000 + a}`, branch, seg, day(2024, m, 28), bal]); }
  }
  return rows;
}

/** Odd headings: trailing spaces, symbols, mixed case, a column of mixed numbers and words. */
export function oddNameRows(n = 120): unknown[][] {
  seed = 61;
  const rows: unknown[][] = [[' Store Name ', 'qty_SOLD', 'Amt ($)', 'Cat.', 'sale-date', 'Rating (1-5)', 'Notes']];
  for (let i = 0; i < n; i++) {
    rows.push([pick(['Alpha Mart', 'Beta Bazaar', 'Gamma Goods', 'Delta Depot']), 1 + Math.floor(rnd() * 12), +(5 + rnd() * 300).toFixed(2), pick(['Food', 'Toys', 'Books']), day(2024, 1 + Math.floor(rnd() * 6), 1 + Math.floor(rnd() * 27)), 1 + Math.floor(rnd() * 5), rnd() < 0.3 ? 'n/a' : rnd() < 0.5 ? String(Math.floor(rnd() * 100)) : 'ok']);
  }
  return rows;
}
