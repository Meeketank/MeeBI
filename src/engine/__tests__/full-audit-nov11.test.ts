// Checks from the full-system audit of 11 Nov 2026: plain-English questions that were answered
// wrongly or thinly, the import of codes like "E1000", and big sheets that crashed when a formula
// filled a table column.

import { describe, it, expect, beforeAll } from 'vitest';
import { useStore } from '../../store/store';
import { createWorkbook, setCells } from '../workbook';
import { importCsv, mergeImport } from '../../io/importer';
import { converse } from '../assistant';
import { parseInput } from '../values';
import { analyze } from '../analyst';
import { rowFormulaToSql } from '../bigFormulaSql';
import { maxOf, minOf } from '../safeMath';

const st = () => useStore.getState();
const ask = (q: string) => converse(q, st().model, { history: [] })!;
const all = (q: string) => { const r = ask(q); return `${r.text} ${r.points.join(' ')}`; };

function orders(): string {
  const regions = ['East', 'West', 'Central', 'South'], segs = ['Consumer', 'Corporate', 'Home Office'];
  const cats: Record<string, string[]> = { Furniture: ['Chairs', 'Tables'], Technology: ['Phones', 'Machines'], 'Office Supplies': ['Paper', 'Binders'] };
  const custs = ['Asha Rao', 'Ben Ortiz', 'Chen Li', 'Dev Patel', 'Ema Stone', 'Farid Khan', 'Gita Iyer', 'Hal Moore'];
  const names = Object.keys(cats);
  let csv = 'Order ID,Order Date,Ship Date,Ship Mode,Customer Name,Segment,Region,Category,Sub-Category,Sales,Quantity,Discount,Profit\n';
  for (let i = 0; i < 600; i++) {
    const t = Date.UTC(2022, 0, 3) + i * 2.4 * 86400000;
    const od = new Date(t).toISOString().slice(0, 10), sd = new Date(t + (1 + (i % 5)) * 86400000).toISOString().slice(0, 10);
    const c = names[i % 3], disc = [0, 0, 0.1, 0.2, 0.5][i % 5];
    const sales = Math.round((50 + ((i * 137) % 1900)) * (c === 'Technology' ? 1.6 : 1));
    csv += `CA-${10000 + i},${od},${sd},${['Standard Class', 'Second Class', 'First Class', 'Same Day'][i % 4]},${custs[(i * 5) % 8]},${segs[i % 3]},${regions[(i >> 2) % 4]},${c},${cats[c][(i >> 1) % 2]},${sales},${1 + (i % 6)},${disc},${Math.round(sales * (0.25 - disc * 0.9) - (i % 7) * 3)}\n`;
  }
  return csv;
}

describe('plain-English questions on sales data', () => {
  beforeAll(() => { st().openWorkbook(mergeImport(createWorkbook('Audit'), importCsv(orders(), 'Orders', 'ymd'), true)); });

  it('reads Hindi typed in English letters', () => {
    expect(ask('Kitne orders hai').text).toBe('There are 600 orders.');
    expect(ask('orders kitne hai').text).toBe('There are 600 orders.');
    expect(ask('sabse zyada sales kis region me hai').text).toMatch(/has the highest total Sales/);
    expect(ask('region ke hisaab se profit batao').text).toMatch(/highest total Profit/);
  });

  it('knows short forms and the main business words', () => {
    expect(ask('aov').text).not.toMatch(/could not match/);
    expect(ask('profit ratio').text).toMatch(/Profit Margin %/);
    expect(ask('what should i focus on').text).toMatch(/kept as Profit|leak/);
  });

  it('gives the share of rows with one value, not a split by order', () => {
    expect(ask('percentage of orders in Consumer segment').text).toBe('33.3% of orders are Consumer (Segment): 200 of 600.');
    expect(ask('share of Consumer in orders').text).toMatch(/^33\.3% of orders are Consumer/);
  });

  it('gives a short brief for "tell me about" one slice', () => {
    const t = all('tell me about Furniture');
    expect(t).toMatch(/Total Sales for Furniture/);
    expect(t).toMatch(/margin against/);
    expect(t).toMatch(/Inside Furniture, the biggest/);
    expect(ask('tell me about the West region').text).toMatch(/Total Sales for West/);
    expect(ask('tell me about the regions').text).toMatch(/^There are 4 regions/);
  });

  it('forecasts with figures, never n/a, and the next months asked for', () => {
    const r = ask('forecast next 3 months sales');
    expect(r.text).toMatch(/forecast at about [\d.,]+K?/);
    expect(r.text).not.toMatch(/n\/a/);
    expect(r.points[0]).toMatch(/^The next 3 months/);
  });

  it('answers the shape of the numbers', () => {
    expect(ask('distribution of sales').text).toMatch(/^Sales runs from .* with a median of/);
    expect(ask('outliers in profit').text).toMatch(/have an unusual Profit/);
    expect(ask('what percent of sales come from top 3 customers').text).toMatch(/^The top 3 Customer Name values make up [\d.]+% of total Sales/);
    expect(ask('pareto of customers').text).toMatch(/Customer Name values .* bring in 80% of Sales/);
    expect(ask('is there seasonality').text).toMatch(/season/);
    expect(ask('sales on weekends').text).toMatch(/^Weekends \(Saturday and Sunday\) bring/);
    expect(ask('sales growth by region').text).toMatch(/is growing fastest by Region/);
    expect(ask('orders shipped late').text).toMatch(/no promised or due date/);
    expect(ask('top customer each region').text).toMatch(/within each Region/);
  });

  it('does not contradict itself when the trend line and the end points disagree', () => {
    for (const q of ['quarterly profit', 'whats the trend of profit', 'show sales trend over time']) expect(ask(q).text).not.toMatch(/rose[^.]*\(down|fell[^.]*\(up/);
  });
});

describe('plain-English questions on staff data', () => {
  beforeAll(() => {
    const depts = ['Sales', 'R&D', 'HR', 'Finance', 'IT'];
    let csv = 'Employee ID,Name,Department,Job Role,Gender,Monthly Income,Years At Company,Performance Rating,Job Satisfaction,Overtime,Attrition,Hire Date\n';
    for (let i = 0; i < 400; i++) {
      const inc = 3000 + ((i * 173) % 9000);
      const left = i % 7 === 0 || (i % 5 === 0 && inc < 5000) ? 'Yes' : 'No';
      csv += `E${1000 + i},Person ${i},${depts[i % 5]},${['Analyst', 'Manager', 'Engineer', 'Executive'][(i >> 1) % 4]},${i % 2 ? 'Female' : 'Male'},${inc},${i % 15},${1 + (i % 4)},${1 + ((i * 3) % 4)},${i % 3 === 0 ? 'Yes' : 'No'},${left},${2010 + (i % 14)}-${String(1 + (i % 12)).padStart(2, '0')}-15\n`;
    }
    st().openWorkbook(mergeImport(createWorkbook('HR'), importCsv(csv, 'Employees', 'ymd'), true));
  });

  it('keeps IDs like E1000 as text, so they count', () => {
    expect(ask('how many employees').text).toBe('There are 400 employees.');
    expect(ask('how many people left').text).toBe('There are 73 leavers.');
    expect(ask('percentage of employees in IT').text).toMatch(/^20% of employees are IT/);
  });

  it('answers why people leave with the drivers', () => {
    expect(ask('why are people leaving').text).toMatch(/^Overall 18\.3% of people left/);
    expect(ask('kitne employees ne company chodi').text).toBe('There are 73 leavers.');
  });

  it('reads Yes/No columns and satisfaction words', () => {
    expect(ask('attrition rate for people working overtime').text).toMatch(/^The attrition rate where Overtime is Yes is/);
    expect(ask('which department has the happiest employees').text).toMatch(/average Job Satisfaction/);
    expect(ask('employees hired in 2020').text).toMatch(/^28 employees match/);
  });

  it('does not report a like-for-like pay gap the data cannot separate', () => {
    expect(all('is there a gender pay gap')).not.toMatch(/56\.\d% less/);
  });

  it('does not show a year-by-year attrition of 0% when no leaving date exists', () => {
    expect(all('what is the attrition rate')).not.toMatch(/Year by year \(rebuilt from Hire Date\)/);
  });

  it('treats a value named in the question as a value, not a missing number', () => {
    expect(ask('tell me about the Sales department').text).toMatch(/for Sales is/);
  });
});

describe('reading and big sheets', () => {
  it('reads codes that look like powers of ten as text', () => {
    expect(parseInput('E1000').value).toBe('E1000');
    expect(parseInput('e5').value).toBe('e5');
    expect(parseInput('1.5E3').value).toBe(1500);
  });

  it('finds the largest and smallest of a long list without overflowing', () => {
    const xs = Array.from({ length: 500_000 }, (_, i) => i - 7);
    expect(maxOf(xs)).toBe(499_992);
    expect(minOf(xs)).toBe(-7);
  });

  it('writes a few hundred thousand cells in one go', () => {
    const wb = createWorkbook('Big');
    const updates = Array.from({ length: 250_000 }, (_, r) => ({ r, c: 0, v: r }));
    const s = setCells(wb.sheets[0], updates);
    expect(s.rows[249_999][0]).toBe(249_999);
  });

  it('counts an empty cell as 0 when a big-table formula multiplies it', () => {
    const f = rowFormulaToSql('=[Units]*[Price]', ['Units', 'Price']);
    expect('sql' in f && f.sql).toBe('(coalesce("Units", 0) * coalesce("Price", 0))');
  });

  it('fills a formula typed into an empty table column, on a large table', () => {
    const parts = ['Order ID,Sales,Quantity'];
    for (let i = 0; i < 210_000; i++) parts.push(`O${i},${(i % 97) + 0.5},${1 + (i % 9)}`);
    st().openWorkbook(mergeImport(createWorkbook('Big'), importCsv(parts.join('\n'), 'Orders', 'ymd'), true));
    const sid = st().wb.sheets[0].id;
    st().setCellInput(sid, 0, 3, 'Total');
    st().setCellInput(sid, 1, 3, '=B2*C2');
    expect(st().wb.sheets[0].rows[2][3]).toBe('=B3*C3');
    expect(st().wb.sheets[0].rows[210_000][3]).toBe('=B210001*C210001');
  }, 60_000);

  it('the analyst forecast copes with months that never sell', () => {
    let csv = 'Order Date,Sales\n';
    for (let i = 0; i < 600; i++) csv += `${2022 + (i % 4)}-${String(((i * 7) % 12) + 1).padStart(2, '0')}-05,${100 + ((i * 37) % 500)}\n`;
    st().openWorkbook(mergeImport(createWorkbook('Gaps'), importCsv(csv, 'Orders', 'ymd'), true));
    const a = analyze('forecast sales', st().model)!.analyses[0];
    expect(a.headline).not.toMatch(/n\/a/);
  });
});
