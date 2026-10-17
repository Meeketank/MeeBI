import { describe, it, expect } from 'vitest';
import * as XLSX from 'xlsx';
import { useStore } from '../../store/store';
import { createWorkbook } from '../workbook';
import { importSpreadsheet, mergeImport } from '../../io/importer';
import { translateEnglish } from '../../macros/english';
import { blockHeaders, blockValues } from '../../macros/block';
import { runMacro } from '../../macros/runtime';
import { converse } from '../assistant';

const open = (rows: unknown[][], sheet: string) => {
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(rows), sheet);
  useStore.getState().openWorkbook(mergeImport(createWorkbook('T'), importSpreadsheet(new Uint8Array(XLSX.write(wb, { type: 'array', bookType: 'xlsx', cellDates: true }))), true));
};

const plan = (text: string) => {
  const s = useStore.getState();
  const sh = (n: string | null) => (n ? s.wb.sheets.find(x => x.name.toLowerCase() === n.toLowerCase()) : undefined) ?? s.wb.sheets.find(x => x.id === s.activeSheetId)!;
  return translateEnglish(text, s.wb.sheets.map(x => x.name), n => blockHeaders(sh(n), s.wb.tables), n => blockValues(sh(n), s.wb.tables, (r, c) => s.engine.getValue(sh(n).id, r, c)));
};

describe('User conversational macros and Ask session scenarios', () => {
  it('understands creating employees sheet and filtering ketan data', async () => {
    const data = [
      ['Employee', 'Department', 'Salary'],
      ['ketan', 'Engineering', 90000],
      ['rahul', 'Sales', 60000],
      ['ketan', 'Product', 95000],
      ['priya', 'HR', 70000],
    ];
    open(data, 'Staff');

    const prompt = 'Make a new sheet called employees filter the name from employee column named ketan and add all the data of it in the sheet';
    const prog = plan(prompt);

    expect(prog.steps.length).toBeGreaterThanOrEqual(1);
    expect(prog.problems).toEqual([]);

    const res = await runMacro({ name: 'create_employees', code: prog.code, lang: 'js' });
    expect(res.ok).toBe(true);

    const s = useStore.getState();
    const empSheet = s.wb.sheets.find(x => x.name.toLowerCase() === 'employees');
    expect(empSheet).toBeDefined();

    // The employees sheet should have headers + 2 ketan rows
    const r0 = [s.engine.getValue(empSheet!.id, 0, 0), s.engine.getValue(empSheet!.id, 0, 1), s.engine.getValue(empSheet!.id, 0, 2)];
    expect(r0).toEqual(['Employee', 'Department', 'Salary']);

    const r1 = [s.engine.getValue(empSheet!.id, 1, 0), s.engine.getValue(empSheet!.id, 1, 1), s.engine.getValue(empSheet!.id, 1, 2)];
    expect(r1).toEqual(['ketan', 'Engineering', 90000]);

    const r2 = [s.engine.getValue(empSheet!.id, 2, 0), s.engine.getValue(empSheet!.id, 2, 1), s.engine.getValue(empSheet!.id, 2, 2)];
    expect(r2).toEqual(['ketan', 'Product', 95000]);
  });

  it('understands considering student meeket, summing marks, and writing formatted sheet', async () => {
    const data = [
      ['Student Name', 'english_marks', 'hindi_marks', 'maths_marks'],
      ['meeket', 85, 78, 92],
      ['rohit', 60, 65, 70],
      ['sneha', 90, 88, 95],
    ];
    open(data, 'ExamResults');

    const prompt = 'conder person meeket from student name column and then take sum of value of english_marks, hindi_marks, maths_marks and give that total value. Make a new sheet on the name of the student and in that write in format name and in next column its total marks';
    const prog = plan(prompt);

    expect(prog.steps.length).toBeGreaterThanOrEqual(2);
    expect(prog.problems).toEqual([]);

    const res = await runMacro({ name: 'student_marks', code: prog.code, lang: 'js' });
    expect(res.ok).toBe(true);

    const s = useStore.getState();
    const studentSheet = s.wb.sheets.find(x => x.name.toLowerCase() === 'meeket');
    expect(studentSheet).toBeDefined();

    // Sheet should have format: Name | Total Marks
    const h1 = s.engine.getValue(studentSheet!.id, 0, 0);
    const h2 = s.engine.getValue(studentSheet!.id, 0, 1);
    expect(h1).toBe('Name');
    expect(h2).toBe('Total Marks');

    // Row 2 should have: meeket | 255
    const valName = s.engine.getValue(studentSheet!.id, 1, 0);
    const valTotal = s.engine.getValue(studentSheet!.id, 1, 1);
    expect(valName).toBe('meeket');
    expect(valTotal).toBe(255); // 85 + 78 + 92 = 255
  });

  it('provides accurate results in Ask session for multi-column student marks', () => {
    const data = [
      ['Student Name', 'english_marks', 'hindi_marks', 'maths_marks'],
      ['meeket', 85, 78, 92],
      ['rohit', 60, 65, 70],
    ];
    open(data, 'ExamResults');

    const model = useStore.getState().model;
    const q = 'conder person meeket from student name column and then take sum of value of english_marks, hindi_marks, maths_marks and give that total value';
    const reply = converse(q, model);

    expect(reply).not.toBeNull();
    const fullText = [reply!.text, ...reply!.points].join(' ');
    // Sum should be 255
    expect(fullText).toContain('255');
  });

  it('routes sheet creation instruction intelligently in Ask session', () => {
    const data = [
      ['Employee', 'Department', 'Salary'],
      ['ketan', 'Engineering', 90000],
      ['rahul', 'Sales', 60000],
    ];
    open(data, 'Staff');

    const model = useStore.getState().model;
    const q = 'Make a new sheet called employees filter the name from employee column named ketan and add all the data of it in the sheet';
    const reply = converse(q, model);

    expect(reply).not.toBeNull();
    const fullText = [reply!.text, ...reply!.points].join(' ');
    expect(fullText.toLowerCase()).toContain('employees');
    expect(fullText.toLowerCase()).toContain('ketan');
    expect(reply!.confidence).toBeGreaterThanOrEqual(0.8);
  });

  it('understands diverse query types: aggregations, top performers, and filters in Ask session', () => {
    const data = [
      ['Employee', 'Department', 'Salary'],
      ['ketan', 'Engineering', 90000],
      ['rahul', 'Sales', 60000],
      ['priya', 'Engineering', 95000],
      ['amit', 'HR', 55000],
    ];
    open(data, 'Staff');
    const model = useStore.getState().model;

    // 1. Total salary for Engineering
    const qSum = 'total salary in Engineering';
    const repSum = converse(qSum, model);
    expect(repSum).not.toBeNull();
    const sumText = [repSum!.text, ...repSum!.points].join(' ');
    expect(sumText).toContain('185,000'); // 90000 + 95000

    // 2. Who has highest salary
    const qTop = 'who has the highest salary';
    const repTop = converse(qTop, model);
    expect(repTop).not.toBeNull();
    const topText = [repTop!.text, ...repTop!.points].join(' ');
    expect(topText.toLowerCase()).toContain('priya');

    // 3. Average salary
    const qAvg = 'what is the average salary';
    const repAvg = converse(qAvg, model);
    expect(repAvg).not.toBeNull();
    const avgText = [repAvg!.text, ...repAvg!.points].join(' ');
    expect(avgText).toContain('75,000'); // (90+60+95+55)/4 = 75k
  });

  it('writes a total in a format onto a new sheet, never over the data it read', async () => {
    open([
      ['Student Name', 'english_marks', 'hindi_marks'],
      ['asha', 70, 80],
      ['ravi', 50, 60],
    ], 'Marks');
    const prog = plan('take sum of english_marks, hindi_marks and give that total value then write in format name and total');
    expect(prog.problems).toEqual([]);
    const res = await runMacro({ name: 'totals', code: prog.code, lang: 'js' });
    expect(res.ok).toBe(true);
    const s = useStore.getState();
    const marks = s.wb.sheets.find(x => x.name === 'Marks')!;
    expect(s.engine.getValue(marks.id, 1, 0)).toBe('asha');
    const summary = s.wb.sheets.find(x => x.name === 'Summary')!;
    expect(summary).toBeDefined();
    expect(s.engine.getValue(summary.id, 1, 0)).toBe('Total');
    expect(s.engine.getValue(summary.id, 1, 1)).toBe(260);
  });

  it('offers a sheet command from Ask as a macro to run', () => {
    open([
      ['Employee', 'Department', 'Salary'],
      ['ketan', 'Engineering', 90000],
      ['rahul', 'Sales', 60000],
    ], 'Staff');
    const q = 'go to sheet Staff and filter employee is ketan into a new sheet called K';
    const reply = converse(q, useStore.getState().model);
    expect(reply?.macro).toBe(q);
    expect(reply!.points.join(' ').toLowerCase()).toContain('ketan');
    expect(reply!.followUps).not.toContain('open Macros');
  });
});
