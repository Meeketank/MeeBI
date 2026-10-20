import { describe, it, expect } from 'vitest';
import * as XLSX from 'xlsx';
import { useStore } from '../../store/store';
import { createWorkbook } from '../workbook';
import { importSpreadsheet, mergeImport } from '../../io/importer';
import { converse } from '../assistant';

function hrRows(n = 160): unknown[][] {
  const rows: unknown[][] = [['EmployeeID', 'Name', 'Department', 'Age', 'Salary', 'Attrition']];
  for (let i = 0; i < n; i++) {
    const isLeaver = i < 35; // exactly 35 leavers out of 160
    rows.push([
      `E${1000 + i}`,
      `Employee ${i + 1}`,
      ['Sales', 'Engineering', 'HR', 'Marketing'][i % 4],
      22 + (i % 30),
      40000 + (i % 50) * 1000,
      isLeaver ? 'Yes' : 'No',
    ]);
  }
  return rows;
}

const toBuf = (sheets: [string, unknown[][]][]) => {
  const wb = XLSX.utils.book_new();
  for (const [nm, r] of sheets) XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(r), nm);
  return new Uint8Array(XLSX.write(wb, { type: 'array', bookType: 'xlsx' }));
};

const open = (sheets: [string, unknown[][]][]) => {
  const res = importSpreadsheet(toBuf(sheets));
  useStore.getState().openWorkbook(mergeImport(createWorkbook('Test'), res, true));
};

describe('Natural Language Comprehension for Attrition and People', () => {
  it('correctly answers leaver questions without asking EmployeeID vs Name ambiguity', () => {
    open([['Employees', hrRows(160)]]);
    const model = useStore.getState().model;

    // 1. "how many people left the company ?"
    const r1 = converse('how many people left the company ?', model);
    expect(r1).not.toBeNull();
    // Must NOT ask which people (EmployeeID or Name)
    expect(r1!.choices).toBeUndefined();
    expect(r1!.text).not.toMatch(/Which people do you mean/i);
    expect(r1!.text).toMatch(/35/);

    // 2. "leave count ?"
    const r2 = converse('leave count ?', model);
    expect(r2).not.toBeNull();
    expect(r2!.choices).toBeUndefined();
    expect(r2!.text).toMatch(/35/);

    // 3. "leave people ?"
    const r3 = converse('leave people ?', model);
    expect(r3).not.toBeNull();
    expect(r3!.choices).toBeUndefined();
    expect(r3!.text).toMatch(/35/);

    // 4. "total employee count"
    const r4 = converse('total employee count', model);
    expect(r4).not.toBeNull();
    expect(r4!.text).toMatch(/160/);

    // 5. "what drives Leavers?" or "what drives attrition?"
    const r5 = converse('what drives attrition?', model);
    expect(r5).not.toBeNull();
    expect(r5!.text).toMatch(/attrition|people/i);

    // 6. Arbitrary / varied English phrasing:
    // "how many staff exited"
    const r6 = converse('how many staff exited', model);
    expect(r6).not.toBeNull();
    expect(r6!.choices).toBeUndefined();
    expect(r6!.text).toMatch(/35/);

    // "count of resignations"
    const r7 = converse('count of resignations', model);
    expect(r7).not.toBeNull();
    expect(r7!.choices).toBeUndefined();
    expect(r7!.text).toMatch(/35/);

    // "tally of departures"
    const r8 = converse('tally of departures', model);
    expect(r8).not.toBeNull();
    expect(r8!.choices).toBeUndefined();
    expect(r8!.text).toMatch(/35/);

    // "who quit"
    const r9 = converse('who quit', model);
    expect(r9).not.toBeNull();
    expect(r9!.choices).toBeUndefined();
    expect(r9!.text).toMatch(/Employee/i);

    // "churn count"
    const r10 = converse('churn count', model);
    expect(r10).not.toBeNull();
    expect(r10!.choices).toBeUndefined();
    expect(r10!.text).toMatch(/35/);

    // "headcount that resigned"
    const r11 = converse('headcount that resigned', model);
    expect(r11).not.toBeNull();
    expect(r11!.choices).toBeUndefined();
    expect(r11!.text).toMatch(/35/);

    // "total who departed"
    const r12 = converse('total who departed', model);
    expect(r12).not.toBeNull();
    expect(r12!.choices).toBeUndefined();
    expect(r12!.text).toMatch(/35/);

    // Grammatical check: "There are 35 leavers."
    expect(r1!.text).toMatch(/^There are 35 leavers\./);
  });

  it('correctly answers how many employees left in the month of march with dates', () => {
    function hrRowsWithDates(n = 160): unknown[][] {
      const rows: unknown[][] = [['EmployeeID', 'Name', 'Department', 'HireDate', 'ExitDate', 'Attrition']];
      for (let i = 0; i < n; i++) {
        const isLeaver = i < 35;
        // Exactly 12 leavers left in March 2024
        // 23 leavers left in January 2024
        const exitDate = isLeaver ? (i < 12 ? '2024-03-15' : '2024-01-10') : '';
        rows.push([
          `E${1000 + i}`,
          `Employee ${i + 1}`,
          ['Sales', 'Engineering', 'HR', 'Marketing'][i % 4],
          '2022-05-01',
          exitDate,
          isLeaver ? 'Yes' : 'No',
        ]);
      }
      return rows;
    }

    open([['Employees', hrRowsWithDates(160)]]);
    const model = useStore.getState().model;

    // 1. "how many employees left in the month of march"
    const r1 = converse('how many employees left in the month of march', model);
    expect(r1).not.toBeNull();
    expect(r1!.choices).toBeUndefined();
    expect(r1!.text).toMatch(/12/);

    // 2. "how many employees left in march"
    const r2 = converse('how many employees left in march', model);
    expect(r2).not.toBeNull();
    expect(r2!.choices).toBeUndefined();
    expect(r2!.text).toMatch(/12/);

    // 3. "how many people left in the month of march 2024"
    const r3 = converse('how many people left in the month of march 2024', model);
    expect(r3).not.toBeNull();
    expect(r3!.choices).toBeUndefined();
    expect(r3!.text).toMatch(/12/);

    // 4. "resignations in march"
    const r4 = converse('resignations in march', model);
    expect(r4).not.toBeNull();
    expect(r4!.choices).toBeUndefined();
    expect(r4!.text).toMatch(/12/);
  });

  it('correctly answers how many employees left in march with ExitDate-only table (no Attrition column)', () => {
    function hrExitDateOnly(n = 160): unknown[][] {
      const rows: unknown[][] = [['EmployeeID', 'Name', 'Department', 'HireDate', 'ExitDate']];
      for (let i = 0; i < n; i++) {
        const isLeaver = i < 35;
        const exitDate = isLeaver ? (i < 12 ? '2024-03-15' : '2024-01-10') : '';
        rows.push([
          `E${1000 + i}`,
          `Employee ${i + 1}`,
          ['Sales', 'Engineering', 'HR', 'Marketing'][i % 4],
          '2022-05-01',
          exitDate,
        ]);
      }
      return rows;
    }

    open([['Employees', hrExitDateOnly(160)]]);
    const model = useStore.getState().model;

    const r = converse('how many employees left in the month of march', model);
    expect(r).not.toBeNull();
    expect(r!.choices).toBeUndefined();
    expect(r!.text).toMatch(/12/);
  });

  it('correctly answers how many employees left in march when Month is a text column', () => {
    function hrMonthText(n = 160): unknown[][] {
      const rows: unknown[][] = [['EmployeeID', 'Name', 'Department', 'Attrition', 'Month']];
      for (let i = 0; i < n; i++) {
        const isLeaver = i < 35;
        const month = isLeaver ? (i < 12 ? 'March' : 'January') : 'Active';
        rows.push([
          `E${1000 + i}`,
          `Employee ${i + 1}`,
          ['Sales', 'Engineering', 'HR', 'Marketing'][i % 4],
          isLeaver ? 'Yes' : 'No',
          month,
        ]);
      }
      return rows;
    }

    open([['Employees', hrMonthText(160)]]);
    const model = useStore.getState().model;

    const r = converse('how many employees left in the month of march', model);
    expect(r).not.toBeNull();
    expect(r!.choices).toBeUndefined();
    expect(r!.text).toMatch(/12/);
  });

  it('dynamically resolves different action verbs to corresponding date columns on any dataset', () => {
    function ordersRows(n = 100): unknown[][] {
      const rows: unknown[][] = [['OrderID', 'Customer', 'OrderDate', 'ShipDate', 'Amount']];
      for (let i = 0; i < n; i++) {
        // 8 orders placed in March 2024
        const orderDate = i < 8 ? '2024-03-10' : '2024-01-15';
        // 15 orders shipped in March 2024
        const shipDate = i >= 10 && i < 25 ? '2024-03-20' : '2024-02-01';
        rows.push([`ORD-${1000 + i}`, `Cust ${i + 1}`, orderDate, shipDate, 500 + i * 10]);
      }
      return rows;
    }

    open([['Orders', ordersRows(100)]]);
    const model = useStore.getState().model;

    // "shipped in march" dynamically matches ShipDate
    const rShip = converse('how many orders were shipped in march', model);
    expect(rShip).not.toBeNull();
    expect(rShip!.choices).toBeUndefined();
    expect(rShip!.text).toMatch(/15/);

    // "placed in march" dynamically matches OrderDate
    const rOrder = converse('how many orders were placed in march', model);
    expect(rOrder).not.toBeNull();
    expect(rOrder!.choices).toBeUndefined();
    expect(rOrder!.text).toMatch(/8/);
  });
});

