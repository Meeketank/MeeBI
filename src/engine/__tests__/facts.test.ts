import { describe, it, expect } from 'vitest';
import * as XLSX from 'xlsx';
import { useStore } from '../../store/store';
import { createWorkbook } from '../workbook';
import { importSpreadsheet, mergeImport } from '../../io/importer';
import { analyze } from '../analyst';

let seed = 5;
const rnd = () => { seed = (seed * 1103515245 + 12345) % 2147483648; return seed / 2147483648; };
const pick = <T,>(a: T[]) => a[Math.floor(rnd() * a.length)];

/** Shaped like a list of Indian companies; nothing in the engine knows these names. */
function companyRows(n = 150): unknown[][] {
  const rows: unknown[][] = [['company_id', 'company_name', 'industry', 'state', 'founded_year', 'employees', 'annual_revenue_cr', 'listed']];
  const a = ['Zenith', 'Apex', 'Nova', 'Orbit', 'Sagar', 'Indus', 'Vayu', 'Prithvi', 'Kiran', 'Surya', 'Megh', 'Tara'];
  const b = ['Foods', 'Tech', 'Builders', 'Logistics', 'Retail', 'Pharma', 'Motors', 'Textiles', 'Labs', 'Works'];
  for (let i = 0; i < n; i++) {
    const ind = pick(['Manufacturing', 'Retail', 'IT/ITES', 'Construction', 'Agri/Food', 'Healthcare', 'Logistics']);
    rows.push([`C${1000 + i}`, `${a[i % a.length]} ${b[Math.floor(i / a.length) % b.length]} ${i}`, ind, pick(['Maharashtra', 'Karnataka', 'Gujarat', 'Tamil Nadu']), 1960 + Math.floor(rnd() * 60), 20 + Math.floor(rnd() * 5000), Math.round((5 + rnd() * 400) * 10) / 10, pick(['Yes', 'No'])]);
  }
  // planted answers
  rows[1][6] = 0.5; rows[1][2] = 'Retail'; rows[1][1] = 'Tiny Mart';
  rows[2][6] = 999; rows[2][2] = 'Healthcare'; rows[2][1] = 'Big Care';
  return rows;
}
const toBuf = (sheets: [string, unknown[][]][]) => { const wb = XLSX.utils.book_new(); for (const [nm, r] of sheets) XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(r), nm); return new Uint8Array(XLSX.write(wb, { type: 'array', bookType: 'xlsx' })); };
const open = (sheets: [string, unknown[][]][]) => { const res = importSpreadsheet(toBuf(sheets)); useStore.getState().openWorkbook(mergeImport(createWorkbook('Test'), res, true)); };

const headline = (q: string) => {
  const r = analyze(q, useStore.getState().model);
  expect(r, q).not.toBeNull();
  expect(r!.analyses.length, q).toBeGreaterThan(0);
  return r!.analyses[0];
};
const DASHES = new RegExp(`[${String.fromCharCode(8211, 8212)}]`);

describe('direct answers in words', () => {
  it('names the company with the least sales, overall and in each industry, even with a typo', () => {
    open([['Sheet1', companyRows()]]);
    const a = headline('which company has the least sales in the indstry');
    expect(a.intent).toBe('fact');
    expect(a.headline).toMatch(/^Tiny Mart \(Retail\) has the lowest annual revenue overall, at 0\.5 crore\./);
    expect(a.headline).toMatch(/In each industry, the company with the lowest annual revenue is/);
    // one row per industry, with the company named
    const t = a.tables[0];
    expect(t.headers).toEqual(['industry', 'company_name', 'Annual revenue']);
    expect(t.rows.length).toBe(7);
    expect(t.rows.find(r => r[0] === 'Retail')?.[1]).toBe('Tiny Mart');
  });

  it('answers loosely worded questions about one row', () => {
    open([['Sheet1', companyRows()]]);
    expect(headline('which company has the least sales').headline).toMatch(/^Tiny Mart \(Retail\) has the lowest annual revenue: 0\.5 crore, out of 150 companies\. Big Care has the highest/);
    expect(headline('which compnay made the most money').headline).toMatch(/^Big Care \(Healthcare\) has the highest annual revenue: 999 crore/);
    expect(headline('lowest earning firm').headline).toMatch(/^Tiny Mart/);
    expect(headline('hey can u pls tell me who earns the least in each state').headline).toMatch(/^Tiny Mart \(Karnataka\) has the lowest annual revenue overall.*In each state/);
    expect(headline('biggest employer').headline).toMatch(/has the most employees: [\d,]+, out of 150 companies/);
    expect(headline("who's the smallest company by employees").headline).toMatch(/has the fewest employees/);
    expect(headline('show me the company that made the least revenue in manufacturing').headline).toMatch(/has the lowest annual revenue in Manufacturing: .*out of \d+ companies/);
    expect(headline('which is the oldest company').headline).toMatch(/the oldest compan(y|ies) \(founded year \d{4}\)/);
  });

  it('ranks groups, counts, totals and looks things up', () => {
    open([['Sheet1', companyRows()]]);
    expect(headline('which industry has the highest revenue').headline).toMatch(/^\w+ has the highest total annual revenue: [\d,]+ crore, out of 7 industries/);
    expect(headline('which state has the most companies').headline).toMatch(/the most companies: \d+, out of 4 states/);
    expect(headline('top five companies by revenue').headline).toMatch(/^The 5 companies with the highest annual revenue are Big Care \(Healthcare, 999 crore\)/);
    expect(headline('which 3 states have the highest total revenue').tables[0].rows.length).toBeGreaterThanOrEqual(3);
    expect(headline('rank industries by revenue').headline).toMatch(/^Industries ranked by total annual revenue, highest first: /);
    expect(headline('how many companies are in retail').headline).toMatch(/^There are \d+ companies in Retail, [\d.]+% of all 150\.$/);
    expect(headline('how many industries are there').headline).toMatch(/^There are 7 different industries: /);
    expect(headline('how many listed companies').headline).toMatch(/^\d+ of 150 companies \([\d.]+%\) are listed\.$/);
    expect(headline('whats the total revenue').headline).toMatch(/^Total annual revenue is [\d,]+ crore, across 150 companies\.$/);
    expect(headline("what's the avg revenue of retail companies").headline).toMatch(/^Average annual revenue in Retail is [\d,.]+ crore/);
    expect(headline('average revenue per industry').headline).toMatch(/By industry, \S+ is highest at .* lowest at/);
    expect(headline('revenue of big care').headline).toMatch(/^Big Care has annual revenue of 999 crore, ranked 1 of 150 companies\./);
    expect(headline('is there any company in gujarat with revenue under 1').headline).toMatch(/^No, there is no company in Gujarat with annual revenue under 1 crore\. The lowest annual revenue in Gujarat is/);
  });

  it('says so when the data has nothing for the thing asked about', () => {
    open([['Sales', [['Txn', 'Region', 'Amount'], ...Array.from({ length: 30 }, (_, i) => [i + 1, ['North', 'South'][i % 2], 100 + i])]]]);
    const a = headline('which product sold the most');
    expect(a.headline).toMatch(/has no column for products/);
    expect(a.headline).toMatch(/Region/);
  });

  it('compares, answers yes or no, and reads chat spelling', () => {
    const rows: unknown[][] = [['Staff Code', 'Gender', 'Department', 'Age', 'Base Pay', 'Left']];
    for (let i = 0; i < 120; i++) {
      const g = i % 2 ? 'Female' : 'Male', d = ['Sales', 'Sales', 'Research & Development', 'Human Resources'][i % 4];
      rows.push([`S${i}`, g, d, d === 'Sales' ? 25 + (i % 10) : 35 + (i % 10), (g === 'Female' ? 52000 : 50000) + (i % 7) * 100, i % 5 === 0 ? 'Yes' : 'No']);
    }
    open([['Staff', rows]]);
    expect(headline('r men paid more than women').headline).toMatch(/^No\. Female has the higher average base pay: [\d,]+ against [\d,]+ for Male, [\d.]+% more\.$/);
    expect(headline('compare sales and hr departments').headline).toMatch(/^Sales has more staffs?: 60 against 30 for Human Resources, 2\.0 times as many\.$/);
    expect(headline('yo whats the avg salary for sales ppl').headline).toMatch(/^Average base pay in Sales is [\d,]+, across 60 /);
    expect(headline('which dept got the youngest employees').headline).toMatch(/^Sales has the youngest \w+ on average \(average age [\d.]+\)/);
    expect(headline('how many ppl left').headline).toMatch(/^24 of 120 \w+ \(20\.0%\) have Left Yes\.$/);
    expect(headline('how many women in r&d').headline).toMatch(/^There are \d+ \w+ in Research & Development where gender is Female/);
  });

  it('leaves chart commands and trends to the chart', () => {
    open([['Sheet1', companyRows()]]);
    const r = analyze('total revenue by month', useStore.getState().model);
    expect(r?.analyses.find(a => a.intent === 'fact')).toBeUndefined();
  });

  it('writes no long dashes', () => {
    open([['Sheet1', companyRows()]]);
    for (const q of ['which company has the least sales in each industry', 'how many companies in each state', 'which industry has the most companies', 'revenue of big care']) {
      const a = headline(q);
      for (const t of [a.headline, ...a.findings]) expect(DASHES.test(t), t).toBe(false);
    }
  });
});
