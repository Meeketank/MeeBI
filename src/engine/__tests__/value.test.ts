import { describe, it, expect } from 'vitest';
import * as XLSX from 'xlsx';
import { useStore } from '../../store/store';
import { createWorkbook } from '../workbook';
import { importSpreadsheet, mergeImport } from '../../io/importer';
import { analyze, intentsOf, type Analysis } from '../analyst';

// Made-up tables with different column names and planted patterns. Nothing in
// the analyst knows these names; it has to work out what each column means.
let seed = 11;
const rnd = () => { seed = (seed * 1103515245 + 12345) % 2147483648; return seed / 2147483648; };
const pick = <T,>(a: T[]) => a[Math.floor(rnd() * a.length)];

/** Shaped like a class storytelling dataset: one category sells a lot on deep discounts and keeps little. */
function storyRows(n = 240): unknown[][] {
  const rows: unknown[][] = [['Txn', 'Zone', 'Product Line', 'Sales Channel', 'Client Group', 'Revenue', 'Net Earnings', 'Markdown', 'Units Returned', 'CSAT']];
  for (let i = 0; i < n; i++) {
    const line = pick(['Gadgets', 'Gadgets', 'Kitchen', 'Stationery']);
    const zone = pick(['Coast', 'Hills', 'Plains', 'Capital']);
    const disc = line === 'Gadgets' ? pick([0.15, 0.2, 0.25, 0.3]) : pick([0, 0.05, 0.1]);
    const rev = Math.round(20000 + rnd() * 60000);
    const earn = Math.round(rev * (0.22 - disc * 0.85 + (rnd() - 0.5) * 0.04));
    rows.push([i + 1, zone, line, pick(['Web', 'Store']), pick(['Retail buyers', 'Wholesale', 'Government']), rev, earn, disc, Math.floor(rnd() * 8), Math.round((4.4 - disc * 1.5 + (rnd() - 0.5) * 0.4) * 10) / 10]);
  }
  return rows;
}

/** No profit column at all: profit has to come from revenue minus cost. Returns are planted in one store type. */
function costRows(n = 300): unknown[][] {
  const rows: unknown[][] = [['Bill No', 'Outlet Type', 'Range', 'Territory', 'Amount', 'Cost of Goods', 'Qty', 'Refunded Qty', 'Rebate %']];
  for (let i = 0; i < n; i++) {
    const outlet = pick(['Mall kiosk', 'High street', 'Marketplace']);
    const range = pick(['Premium', 'Value', 'Core']);
    const qty = 1 + Math.floor(rnd() * 10);
    const amount = Math.round(qty * (range === 'Premium' ? 900 : 400) * (0.9 + rnd() * 0.2));
    // the marketplace sends a lot back and pays for it
    const refunded = outlet === 'Marketplace' ? Math.round(qty * (0.3 + rnd() * 0.2)) : Math.round(qty * rnd() * 0.08);
    const cost = Math.round(amount * (0.62 + refunded / qty * 0.6));
    rows.push([`B-${1000 + i}`, outlet, range, pick(['East', 'West']), amount, cost, qty, refunded, pick([0, 5, 10])]);
  }
  return rows;
}

const toBuf = (sheets: [string, unknown[][]][]) => { const wb = XLSX.utils.book_new(); for (const [nm, r] of sheets) XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(r), nm); return new Uint8Array(XLSX.write(wb, { type: 'array', bookType: 'xlsx' })); };
const open = (sheets: [string, unknown[][]][]) => { const res = importSpreadsheet(toBuf(sheets)); useStore.getState().openWorkbook(mergeImport(createWorkbook('Test'), res, true)); };
const ask = (q: string): Analysis => {
  const r = analyze(q, useStore.getState().model);
  expect(r, q).not.toBeNull();
  expect(r!.analyses.length, `${q}: ${JSON.stringify(r!.lacking)}`).toBeGreaterThan(0);
  return r!.analyses[0];
};
const clean = (a: Analysis) => {
  for (const s of [a.headline, ...a.findings, ...a.actions, ...a.assumptions, ...a.gaps, ...a.tables.map(t => t.title)]) expect(s).not.toMatch(/[—–→⇒➜]/);
};

describe('reading value questions', () => {
  it('routes storytelling questions to the right analysis', () => {
    expect(intentsOf('Where is the business creating sales but potentially destroying value?')[0].id).toBe('value');
    expect(intentsOf('Are we actually creating value, or are we simply creating sales?')[0].id).toBe('value');
    expect(intentsOf('Is a particular category generating sales but weak profit?')[0].id).toBe('value');
    expect(intentsOf('Is higher discount associated with lower profitability?')[0].id).toBe('relation');
    expect(intentsOf('Are returns concentrated in a particular segment?')[0].id).toBe('concentration');
    expect(intentsOf('Which region is least profitable?')[0].id).toBe('profitability');
    expect(intentsOf('Identify one insight that could easily be missed by looking only at total sales')[0].id).toBe('value');
    expect(intentsOf('Analyse the relationship between training sessions and performance rating')[0].id).toBe('training');
    expect(intentsOf('Segment attrition by department, job role, tenure, performance rating, and salary slab')[0].id).toBe('attrition');
  });
});

describe('sales versus value, with names it has never seen', () => {
  it('finds the category that sells but keeps little, and the discount behind it', () => {
    open([['Ledger', storyRows()]]);
    const a = ask('Where is the business creating sales but potentially destroying value?');
    expect(a.intent).toBe('value');
    expect(a.headline).toMatch(/Gadgets \(Product Line\)/);
    expect(a.findings.join(' ')).toMatch(/Why: Markdown averages/);
    expect(a.actions.join(' ')).toMatch(/Cap Markdown on Gadgets at/);
    expect(a.actions.some(x => /^If I were the business manager, the ONE thing/.test(x))).toBe(true);
    expect(a.tables[0].chart?.also).toEqual([5]);
    expect(a.tables.some(t => /^Where to act first/.test(t.title))).toBe(true);
    clean(a);
  });

  it('answers yes or no on discount and profitability, using margin rather than raw profit', () => {
    const a = ask('Is higher discount associated with lower profitability?');
    expect(a.intent).toBe('relation');
    expect(a.headline).toMatch(/^Yes\. Markdown and Profit margin have a .*negative relationship/);
    expect(a.tables[0].formats?.[2]).toBe('0.0%');
  });

  it('checks whether the problem is local to one place', () => {
    const a = ask('Is the problem specific to a zone or channel?');
    expect(a.intent).toBe('value');
    expect(a.headline).toMatch(/Gadgets/);
    expect(a.findings.join(' ')).toMatch(/not specific to one (Zone|Sales Channel)/);
  });

  it('ranks profitability for the group the question names', () => {
    const a = ask('Which product line is least profitable?');
    expect(a.headline).toMatch(/^Gadgets is the least profitable Product Line/);
  });

  it('answers a question about ratings and the same issue', () => {
    const a = ask('Is customer satisfaction affected by the same issue?');
    expect(a.intent).toBe('value');
    expect(a.headline).toMatch(/^CSAT is .* in Gadgets/);
  });
});

describe('profit read from the values when no name says so', () => {
  it('treats a money column that moves with sales and dips below zero as profit', () => {
    const rows = storyRows(200).map((r, i) => (i === 0 ? r.map(h => (h === 'Net Earnings' ? 'Kept' : h)) : r));
    open([['Book', rows]]);
    const a = ask('Where is the business creating sales but potentially destroying value?');
    expect(a.used.find(u => u.concept === 'profit')?.column).toBe('Kept');
    expect(a.headline).toMatch(/Gadgets/);
  });
});

describe('profit worked out from cost, and returns', () => {
  it('builds profit from amount minus cost and finds where returns eat the margin', () => {
    open([['Bills', costRows()]]);
    const a = ask('Where are we generating revenue but losing value?');
    expect(a.intent).toBe('value');
    expect(a.used.some(u => /Amount minus Cost of Goods/.test(u.column))).toBe(true);
    expect(a.headline).toMatch(/Marketplace \(Outlet Type\)/);
    expect(a.findings.join(' ')).toMatch(/Why: .*(Return rate|Refunded Qty)/);
    clean(a);
  });

  it('says where returns are concentrated, against quantity sold', () => {
    const a = ask('Are refunds concentrated in a particular outlet type?');
    expect(a.intent).toBe('concentration');
    expect(a.headline).toMatch(/^Yes\. Refunded Qty is concentrated in Marketplace \(Outlet Type\)/);
    expect(a.headline).toMatch(/of Qty/);
  });
});

/** People data with joining and leaving years, a 0/1 copy of the outcome and a pay rise column. */
function peopleRows(n = 900): unknown[][] {
  const rows: unknown[][] = [['Staff Code', 'Team', 'Sex', 'Extra Hours', 'Pay Rise %', 'Left Company', 'Left Count', 'Year Joined', 'Year Left']];
  for (let i = 0; i < n; i++) {
    const team = pick(['Ops', 'Ops', 'Finance', 'Tech']);
    const ot = rnd() < 0.3 ? 'Yes' : 'No';
    const rise = 10 + Math.floor(rnd() * 12);
    const joined = 2014 + Math.floor(rnd() * 10);
    const p = 0.08 + (ot === 'Yes' ? 0.25 : 0) + (rise < 13 ? 0.08 : 0);
    const gone = rnd() < p;
    const leftYear = gone ? Math.min(2024, joined + 1 + Math.floor(rnd() * 4)) : null;
    rows.push([`S${i}`, team, rnd() < 0.35 ? 'Female' : 'Male', ot, rise, gone ? 'Yes' : 'No', gone ? 1 : 0, joined, leftYear]);
  }
  return rows;
}

describe('people questions on a sheet it has never seen', () => {
  it('rebuilds attrition by year and ignores a column that just copies the outcome', () => {
    open([['Staff', peopleRows()]]);
    const a = ask('Visualise attrition counts and rate by year');
    expect(a.intent).toBe('attrition');
    expect(a.tables[0].title).toBe('Attrition by year');
    expect(a.headline).toMatch(/^Year by year \(rebuilt from Year Joined and Year Left\)/);
    expect(a.tables.map(t => t.title).join(' ')).not.toMatch(/Left Count/);
    expect(a.headline + a.findings.join(' ')).not.toMatch(/Left Count/);
    expect(a.tables.find(t => t.title === 'Attrition drivers')!.rows[0][0]).toBe('Extra Hours');
  });

  it('breaks attrition down by the columns the question names', () => {
    const a = ask('Segment attrition by team and extra hours');
    expect(a.tables.some(t => t.title === 'Attrition by Team')).toBe(true);
    expect(a.tables.some(t => t.title === 'Attrition by Extra Hours')).toBe(true);
  });

  it('illustrates a hiring what-if on the gender mix', () => {
    const a = ask('Illustrate how gender balance would shift if 50% of new hires were women');
    expect(a.intent).toBe('whatif');
    expect(a.title).toBe('What-if: Sex mix');
    expect(a.tables[0].headers).toContain('Share after');
    expect(a.assumptions.join(' ')).toMatch(/not a forecast/);
  });

  it('turns a pay rise policy into a retention estimate', () => {
    const a = ask('How would a 3 point higher pay rise % translate into a retention estimate for attrition?');
    expect(a.intent).toBe('whatif');
    expect(a.title).toBe('What-if: Pay Rise %');
    expect(a.headline).toMatch(/more staying/);
  });
});
