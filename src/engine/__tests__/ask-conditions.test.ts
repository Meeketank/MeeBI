import { describe, it, expect, beforeAll } from 'vitest';
import * as XLSX from 'xlsx';
import { useStore } from '../../store/store';
import { createWorkbook } from '../workbook';
import { importSpreadsheet, mergeImport } from '../../io/importer';
import { converse } from '../assistant';
import { readPlan } from '../assistant/read';

// An HR file shaped like the IBM attrition data: camel-case headings, a Human Resources
// department next to a Healthcare Representative job role, and a MonthlyRate beside MonthlyIncome.
const N = 1000;
const dept = (i: number) => (i < 600 ? 'Research & Development' : i < 900 ? 'Sales' : 'Human Resources');
const income = (i: number) => (i < 600 ? 6000 : i < 900 ? 7000 : 5000) + (i % 10);
const left = (i: number) => (dept(i) === 'Sales' ? i % 5 === 0 : i % 10 === 0);
function rows(): unknown[][] {
  const out: unknown[][] = [['EmpID', 'Age', 'Attrition', 'Department', 'EmployeeNumber', 'JobRole', 'MonthlyIncome', 'MonthlyRate', 'OverTime']];
  for (let i = 0; i < N; i++) {
    const d = dept(i);
    out.push([`RM${i + 1}`, 20 + (i % 45), left(i) ? 'Yes' : 'No', d, i + 1,
      d === 'Human Resources' ? 'Human Resources' : d === 'Sales' ? 'Sales Executive' : i % 4 === 0 ? 'Healthcare Representative' : 'Research Scientist',
      income(i), 2000 + (i % 7) * 3000, i % 3 === 0 ? 'Yes' : 'No']);
  }
  return out;
}
const idx = [...Array(N).keys()];
const count = (f: (i: number) => boolean) => idx.filter(f).length;
const avg = (f: (i: number) => boolean) => { const xs = idx.filter(f).map(income); return xs.reduce((a, b) => a + b, 0) / xs.length; };
const fmt = (x: number) => Math.round(x).toLocaleString('en-US');

let model: ReturnType<typeof useStore.getState>['model'];
const ask = (q: string) => { const r = converse(q, model); expect(r, q).not.toBeNull(); return r!; };

beforeAll(() => {
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(rows()), 'Sheet1');
  const buf = new Uint8Array(XLSX.write(wb, { type: 'array', bookType: 'xlsx' }));
  useStore.getState().openWorkbook(mergeImport(createWorkbook('HR'), importSpreadsheet(buf), true));
  model = useStore.getState().model;
});

describe('Ask keeps the conditions, counts and named values of a question', () => {
  it('reads a camel-case heading typed as one word as a condition', () => {
    const r = ask('Department where EmployeeNumber is more than 500');
    expect(r.text).toMatch(/EmployeeNumber is above 500/);
    // each department's count of the matching rows, not the total income
    expect(r.text).not.toMatch(/MonthlyIncome/);
    expect(r.points.join(' ')).toContain(`Research & Development ${count(i => i >= 500 && i < 600)}`);
    expect(ask('how many employees have EmployeeNumber more than 500').text).toMatch(new RegExp(`There are ${count(i => i >= 500)} employees`));
  });

  it('reads "departments with more than 500 employees" as a condition on each department', () => {
    for (const q of ['Departments which has employees more than 500', 'which departments have more than 500 employees', 'departments having over 500 employees', 'departments with 500 or more employees']) {
      const r = ask(q);
      expect(r.text, q).toMatch(/^Only one department has (more than|at least) 500 employees: Research & Development \(600\)/);
    }
    expect(ask('which department has fewer than 200 employees').text).toMatch(/Human Resources \(100\)/);
    expect(ask('job roles with more than 200 employees').text).toMatch(/Sales Executive \(300\)/);
  });

  it('reads a condition on each group\'s average or total', () => {
    const r = ask('departments where average monthly income is more than 5500');
    expect(r.text).toMatch(/^2 of 3 departments have average MonthlyIncome above 5,500/);
    expect(r.text).not.toMatch(/Human Resources/);
  });

  it('reads "hr" and "R&D" as the departments they stand for', () => {
    const hr = avg(i => dept(i) === 'Human Resources');
    expect(ask('Average month income in hr department').text).toBe(`Average MonthlyIncome for Human Resources is ${fmt(hr)}.`);
    expect(ask('average monthly income of HR').text).toContain(fmt(hr));
    expect(ask('average monthly income in R&D').text).toContain(fmt(avg(i => dept(i) === 'Research & Development')));
    expect(ask('how many employees in hr').text).toMatch(/There are 100 employees for Human Resources/);
  });

  it('takes salary as the income, not the monthly rate beside it', () => {
    const r = ask('average salary in sales department');
    expect(r.choices).toBeUndefined();
    expect(r.text).toContain(fmt(avg(i => dept(i) === 'Sales')));
  });

  it('does not read "monthly" in a heading as a split by month', () => {
    const p = readPlan('employees in hr with monthly income above 5005', model)!;
    expect(p.dim?.dateLevel).toBeUndefined();
    expect(p.records).toBe('list');
  });

  it('reads older and younger as the age', () => {
    expect(ask('how many employees older than 50').text).toMatch(new RegExp(`There are ${count(i => 20 + (i % 45) > 50)} employees where Age is above 50`));
  });

  it('counts the yes rows of a yes/no heading', () => {
    expect(ask('how many employees work overtime').text).toMatch(new RegExp(`There are ${count(i => i % 3 === 0)} employees where OverTime is Yes`));
  });

  it('works out the attrition rate of each group', () => {
    const r = ask('attrition rate by department');
    expect(r.text).toMatch(/^Sales has the highest attrition rate, at 20%/);
    expect(ask('attrition rate in sales').text).toMatch(/The attrition rate for Sales is 20%/);
    expect(ask('departments where more than 50 people left').text).toMatch(/^2 of 3 departments have more than 50 leavers/);
  });
});
