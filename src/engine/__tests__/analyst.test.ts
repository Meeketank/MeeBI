import { describe, it, expect, beforeAll } from 'vitest';
import * as XLSX from 'xlsx';
import { useStore } from '../../store/store';
import { createWorkbook } from '../workbook';
import { importSpreadsheet, mergeImport } from '../../io/importer';
import { analyze, intentsOf, isBusinessQuestion, splitQuestions, type Analysis } from '../analyst';

// Made-up data shaped like two well-known teaching datasets: an HR attrition
// table and a global superstore order table. Patterns are planted on purpose
// so the answers can be checked.
let seed = 7;
const rnd = () => { seed = (seed * 1103515245 + 12345) % 2147483648; return seed / 2147483648; };
const pick = <T,>(a: T[]) => a[Math.floor(rnd() * a.length)];

export function hrRows(n = 1200): unknown[][] {
  const rows: unknown[][] = [['EmployeeNumber', 'Age', 'Attrition', 'BusinessTravel', 'Department', 'DistanceFromHome', 'EnvironmentSatisfaction', 'Gender', 'JobInvolvement', 'JobLevel', 'JobRole', 'JobSatisfaction', 'MaritalStatus', 'MonthlyIncome', 'OverTime', 'PercentSalaryHike', 'PerformanceRating', 'TrainingTimesLastYear', 'WorkLifeBalance', 'YearsAtCompany', 'YearsSinceLastPromotion']];
  for (let i = 0; i < n; i++) {
    const dept = pick(['Sales', 'Research & Development', 'Research & Development', 'Human Resources']);
    const level = 1 + Math.floor(rnd() * rnd() * 5);
    const ot = rnd() < 0.28 ? 'Yes' : 'No';
    const js = 1 + Math.floor(rnd() * 4), es = 1 + Math.floor(rnd() * 4), ji = 1 + Math.floor(rnd() * 4), wl = 1 + Math.floor(rnd() * 4);
    const years = Math.floor(rnd() * rnd() * 25);
    const gender = rnd() < 0.4 ? 'Female' : 'Male';
    const perf = rnd() < 0.15 ? 4 : 3;
    // women paid about 6% less at the same level (a planted gap)
    const income = Math.round((2000 + level * 3200 + rnd() * 1500) * (gender === 'Female' ? 0.94 : 1));
    const training = Math.floor(rnd() * 7);
    let p = 0.06 + (ot === 'Yes' ? 0.18 : 0) + (js === 1 ? 0.12 : 0) + (years <= 2 ? 0.12 : 0) + (level === 1 ? 0.08 : 0) + (dept === 'Sales' ? 0.04 : 0);
    if (ot === 'Yes' && js === 1 && years <= 2) p += 0.25;
    rows.push([1000 + i, 20 + Math.floor(rnd() * 38), rnd() < p ? 'Yes' : 'No', pick(['Travel_Rarely', 'Travel_Rarely', 'Travel_Frequently', 'Non-Travel']), dept, 1 + Math.floor(rnd() * 29), es, gender, ji, level,
      dept === 'Sales' ? pick(['Sales Executive', 'Sales Representative']) : dept === 'Human Resources' ? 'Human Resources' : pick(['Research Scientist', 'Laboratory Technician', 'Manager']), js, pick(['Single', 'Married', 'Divorced']),
      income, ot, 11 + Math.floor(rnd() * 14), perf, training, wl, years, Math.min(years, Math.floor(rnd() * 8))]);
  }
  return rows;
}

export function storeRows(n = 6000): unknown[][] {
  const rows: unknown[][] = [['Row ID', 'Order ID', 'Order Date', 'Ship Date', 'Ship Mode', 'Customer ID', 'Customer Name', 'Segment', 'Country', 'Market', 'Category', 'Sub-Category', 'Sales', 'Quantity', 'Discount', 'Profit', 'Shipping Cost', 'Order Priority']];
  const countries: [string, string][] = [['United States', 'US'], ['Canada', 'Canada'], ['France', 'EU'], ['Germany', 'EU'], ['Turkey', 'EMEA'], ['Nigeria', 'Africa'], ['India', 'APAC'], ['China', 'APAC'], ['Mexico', 'LATAM'], ['Brazil', 'LATAM']];
  const subs: [string, string][] = [['Tables', 'Furniture'], ['Chairs', 'Furniture'], ['Bookcases', 'Furniture'], ['Phones', 'Technology'], ['Copiers', 'Technology'], ['Machines', 'Technology'], ['Binders', 'Office Supplies'], ['Paper', 'Office Supplies'], ['Storage', 'Office Supplies']];
  const customers = Array.from({ length: 400 }, (_, k) => `CU-${String(10000 + k)}`);
  for (let i = 0; i < n; i++) {
    const y = 2011 + Math.floor(rnd() * 4), growth = 1 + (y - 2011) * 0.15;
    const m = 1 + Math.floor(rnd() * 12), d = 1 + Math.floor(rnd() * 28);
    if (rnd() > growth / 1.45) continue;   // later years have more orders
    const [country, market] = pick(countries);
    const [sub, cat] = pick(subs);
    const prio = pick(['Critical', 'High', 'Medium', 'Medium', 'Low']);
    const mode = prio === 'Critical' ? pick(['Same Day', 'First Class', 'First Class', 'Standard Class']) : prio === 'Low' ? pick(['Standard Class', 'Standard Class', 'Second Class', 'First Class']) : pick(['Second Class', 'Standard Class', 'Standard Class', 'First Class']);
    const shipDays = mode === 'Same Day' ? 0 : mode === 'First Class' ? 2 : mode === 'Second Class' ? 3 : 5;
    const disc = sub === 'Tables' ? pick([0.2, 0.3, 0.4, 0.5]) : country === 'Turkey' || country === 'Nigeria' ? pick([0.4, 0.5, 0.6]) : pick([0, 0, 0, 0.1, 0.2]);
    const sales = Math.round((50 + rnd() * 900) * (cat === 'Technology' ? 1.6 : 1) * (1 + (m >= 11 ? 0.4 : 0)) * 100) / 100;
    const profit = Math.round(sales * (0.28 - disc * 0.9 + (rnd() - 0.5) * 0.1) * 100) / 100;
    const cust = customers[Math.floor(rnd() * rnd() * customers.length)];
    rows.push([i + 1, `ORD-${y}-${10000 + i}`, `${String(d).padStart(2, '0')}-${String(m).padStart(2, '0')}-${y}`, `${String(Math.min(28, d + shipDays)).padStart(2, '0')}-${String(m).padStart(2, '0')}-${y}`, mode, cust, `Customer ${cust.slice(3)}`, pick(['Consumer', 'Consumer', 'Corporate', 'Home Office']), country, market, cat, sub, sales, 1 + Math.floor(rnd() * 6), disc, profit, Math.round(sales * (mode === 'Same Day' ? 0.12 : mode === 'First Class' ? 0.09 : mode === 'Second Class' ? 0.06 : 0.04) * 100) / 100, prio]);
  }
  return rows;
}

const toBuf = (sheets: [string, unknown[][]][]) => { const wb = XLSX.utils.book_new(); for (const [n, r] of sheets) XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(r), n); return new Uint8Array(XLSX.write(wb, { type: 'array', bookType: 'xlsx' })); };
const open = (sheets: [string, unknown[][]][]) => { const res = importSpreadsheet(toBuf(sheets)); useStore.getState().openWorkbook(mergeImport(createWorkbook('Test'), res, true)); };
const ask = (q: string): Analysis => {
  const r = analyze(q, useStore.getState().model);
  expect(r, q).not.toBeNull();
  expect(r!.analyses.length, `${q}: ${JSON.stringify(r!.lacking)}`).toBeGreaterThan(0);
  return r!.analyses[0];
};
const DASH = /[—–]/;
const noDashes = (a: Analysis) => {
  for (const s of [a.headline, ...a.findings, ...a.actions, ...a.assumptions, ...a.gaps, ...a.tables.map(t => t.title)]) expect(s).not.toMatch(DASH);
};

describe('reading business questions', () => {
  it('tells questions from commands and picks the right kind of analysis', () => {
    expect(isBusinessQuestion('filter City is Pune')).toBe(false);
    expect(isBusinessQuestion('total sales by region')).toBe(false);
    expect(intentsOf('Which employees show signs of quiet quitting?')[0].id).toBe('engagement');
    expect(intentsOf('Is there equitable compensation comparing performance versus salary across genders?')[0].id).toBe('diversity');
    expect(intentsOf('Are there departments with mismatches between performance ratings and financial rewards or promotion recency?')[0].id).toBe('payfit');
    expect(intentsOf('If attrition in Sales rises by 10%, what is the projected impact on workforce composition and costs?')[0].id).toBe('whatif');
    expect(intentsOf('Which customers are at high risk of lapsing and what is their CLV?')[0].id).toBe('customers');
    expect(intentsOf('Which countries should receive growth investments and which should be deprioritized?')[0].id).toBe('markets');
    expect(intentsOf('Where is the company losing money and what discount policy should we set?')[0].id).toBe('loss');
    expect(intentsOf('What will 2026 sales look like by market and how reliable is the forecast?')[0].id).toBe('forecast');
    expect(intentsOf('Is the shipping model efficient, are orders shipped by the right mode for their priority?')[0].id).toBe('shipping');
    expect(intentsOf('What combinations of low tenure, high overtime and low satisfaction define high-risk attrition segments?')[0].id).toBe('attrition');
  });

  it('splits a pasted list of questions', () => {
    const parts = splitQuestions('Pricing and Profitability: Where is the company losing money? Demand Planning: What will 2026 sales look like?');
    expect(parts.length).toBe(2);
  });
});

describe('people analytics', () => {
  beforeAll(() => open([['HR', hrRows()]]));

  it('finds the planted attrition segment and suggests interventions', () => {
    const a = ask('What combinations of variables (low tenure, high overtime, low satisfaction) define high-risk attrition segments, and what interventions can mitigate this?');
    expect(a.intent).toBe('attrition');
    const segs = a.tables.find(t => t.title === 'Attrition risk segments')!;
    expect(segs.rows.length).toBeGreaterThan(0);
    expect(String(segs.rows[0][0])).toMatch(/OverTime is Yes/);
    expect(a.actions.join(' ')).toMatch(/overtime/i);
    expect(a.tables.some(t => t.title === 'People at risk now' && t.rows.length > 0)).toBe(true);
    noDashes(a);
  });

  it('builds an engagement index and a quiet quitting list', () => {
    const a = ask('How does a composite engagement index correlate with productivity measures, and which long-tenured employees show signs of quiet quitting?');
    expect(a.intent).toBe('engagement');
    expect(a.headline).toMatch(/engagement index/);
    expect(a.tables.some(t => t.title === 'Quiet quitting watch list')).toBe(true);
    noDashes(a);
  });

  it('measures the pay gap like for like', () => {
    const a = ask('What is the diversity breakdown across job levels, and is there equitable compensation comparing performance versus salary across genders and roles?');
    expect(a.intent).toBe('diversity');
    expect(a.tables[0].title).toMatch(/Diversity by JobLevel/);
    const like = a.findings.find(x => /like with like/.test(x))!;
    expect(like).toMatch(/Female are paid [4-8]\.\d% less/);
  });

  it('finds pay and performance mismatches by department', () => {
    const a = ask('Are there specific departments or roles with significant mismatches between employee performance ratings and their financial rewards or promotion recency?');
    expect(a.intent).toBe('payfit');
    expect(a.tables.some(t => /Mismatches by Department/.test(t.title))).toBe(true);
  });

  it('checks training against performance', () => {
    const a = ask("How do last year's training sessions impact current performance, and are there employees with high training hours but below-average performance?");
    expect(a.intent).toBe('training');
    expect(a.tables.some(t => t.title === 'High training, low performance')).toBe(true);
  });

  it('projects a what-if on attrition with costs', () => {
    const a = ask('If attrition in Sales rises by 10%, what is the projected impact on workforce composition and estimated costs?');
    expect(a.intent).toBe('whatif');
    expect(a.headline).toMatch(/Department Sales/);
    expect(a.tables.some(t => t.title === 'Workforce after the change')).toBe(true);
    expect(a.findings.join(' ')).toMatch(/cost/);
  });

  it('explains any outcome', () => {
    const a = ask('What drives MonthlyIncome?');
    expect(a.intent).toBe('drivers');
    expect(a.headline).toMatch(/JobLevel/);
  });
});

describe('superstore decisions', () => {
  beforeAll(() => open([['Orders', storeRows()]]));

  it('finds where money is lost and sets a discount policy', () => {
    const a = ask('Where is the company losing money, what is causing the losses, and what specific discount policy should be implemented for FY2026?');
    expect(a.intent).toBe('loss');
    expect(a.findings.join(' ')).toMatch(/Tables/);
    expect(a.tables.some(t => t.title === 'Profit by discount level')).toBe(true);
    expect(a.actions[0]).toMatch(/FY2026/);
    noDashes(a);
  });

  it('forecasts by market, segment and category with reliability', () => {
    const a = ask('What will 2026 sales look like when broken down by market, segment, and category, and how reliable are these forecasts?');
    expect(a.intent).toBe('forecast');
    expect(a.tables.map(t => t.title)).toEqual(expect.arrayContaining(['2026 forecast by Market', '2026 forecast by Segment', '2026 forecast by Category']));
    expect(a.headline).toMatch(/Reliability/);
  });

  it('checks shipping modes against priority', () => {
    const a = ask('Is the current shipping model efficient, and are orders being dispatched using the correct shipping modes based on priority?');
    expect(a.intent).toBe('shipping');
    expect(a.tables.some(t => t.title === 'Shipping mode mismatches' && t.rows.length > 0)).toBe(true);
  });

  it('segments customers with churn risk and CLV', () => {
    const a = ask('Which customers deserve targeted investment, which are at high risk of lapsing, and what is their projected Customer Lifetime Value over the next three years?');
    expect(a.intent).toBe('customers');
    expect(a.tables.map(t => t.title)).toEqual(expect.arrayContaining(['Customer segments', 'Customers to invest in', 'Valuable customers at risk']));
  });

  it('sorts countries into invest, fix and deprioritize', () => {
    const a = ask('Which countries should receive growth investments, which require operational fixes, and which should be deprioritized based on market saturation and profitability?');
    expect(a.intent).toBe('markets');
    const t = a.tables[0];
    const verdict = (c: string) => t.rows.find(r => r[0] === c)?.[1];
    expect(verdict('Turkey')).toMatch(/Deprioritize|Fix/);
    expect(verdict('Nigeria')).toMatch(/Deprioritize|Fix/);
  });

  it('answers a what-if on discounts', () => {
    const a = ask('What happens to profit if discount increases by 5% in Furniture?');
    expect(a.intent).toBe('whatif');
    expect(a.headline).toMatch(/Category Furniture/);
  });

  it('answers several pasted questions at once', () => {
    const r = analyze('Pricing and Profitability: Where is the company losing money? Supply Chain: Is the current shipping model efficient? Market Expansion: Which countries should receive growth investments?', useStore.getState().model)!;
    expect(r.analyses.map(a => a.intent)).toEqual(['loss', 'shipping', 'markets']);
  });

  it('says what is missing when the data cannot answer', () => {
    const r = analyze('Which employees show signs of quiet quitting?', useStore.getState().model)!;
    expect(r.analyses.length).toBe(0);
    expect(r.lacking[0].need.join(' ')).toMatch(/engagement/);
  });
});

describe('plain punctuation in the app', () => {
  it('has no long dashes in any text the app shows', async () => {
    const { readdirSync, readFileSync, statSync } = await import('node:fs');
    const { join } = await import('node:path');
    const walk = (d: string): string[] => readdirSync(d).flatMap(n => { const p = join(d, n); return statSync(p).isDirectory() ? (n === '__tests__' ? [] : walk(p)) : /\.(ts|tsx)$/.test(n) ? [p] : []; });
    const bad: string[] = [];
    for (const f of walk('src')) {
      // Windows checkouts end lines with \r\n, and . never matches \r, so split on both
      readFileSync(f, 'utf8').split(/\r?\n/).forEach((line, i) => {
        const code = line.replace(/\/\/.*$/, '').replace(/^\s*(\*|\/\*).*$/, '');
        // a dash inside a regular expression only reads what people type
        if (/—/.test(code) || (/–/.test(code) && !/\/[^/\n]*–[^/\n]*\//.test(code))) bad.push(`${f.replace(/\\/g, '/')}:${i + 1}`);
      });
    }
    expect(bad).toEqual([]);
  });
});

describe('everyday words for columns', () => {
  beforeAll(() => open([['Orders', storeRows(400)]]));
  it('reads "revenue" as Sales and "earnings" as Profit in chart questions', async () => {
    const { answer } = await import('../nlq');
    const m = useStore.getState().model;
    const r = answer('revenue by market', m)!;
    expect(r.visual.values[0].column).toBe('Sales');
    expect(r.visual.category[0].column).toBe('Market');
    expect(answer('total earnings by country', m)!.visual.values[0].column).toBe('Profit');
  });
});
