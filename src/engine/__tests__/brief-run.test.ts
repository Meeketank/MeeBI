// A whole brief pasted into Ask is done for real: data preparation, every DAX measure and calculated
// column, every page described visual by visual, derived fields written in words, business questions
// answered on pages of their own and a what-if calculator. Every visual on every page made shows
// numbers, and everything goes into the Power BI export.

import { describe, it, expect } from 'vitest';
import * as XLSX from 'xlsx';
import { useStore } from '../../store/store';
import { createWorkbook } from '../workbook';
import { importSpreadsheet, mergeImport } from '../../io/importer';
import { globalSuperstore } from './fixtures/globalSuperstore';
import { hrCaseRows } from './fixtures/hrCase';
import { COLUMN_AND_PREP_BRIEF, PAGES_AND_DAX_BRIEF, HR_CASE_BRIEF } from './fixtures/userBriefs';
import { runBrief, isWholeBriefText, checkPage, type BriefProgress } from '../../store/briefRun';
import { splitBrief } from '../briefParts';
import { planBrief, isRowFormula } from '../prepBrief';
import { daxColumnToFormula } from '../daxColumn';
import { buildModel } from '../../io/pbiModel';
import { buildPowerBiProject } from '../../io/powerbi';
import type { Value } from '../types';

const st = useStore.getState;
const serial = (y: number, m: number, d: number) => Math.round((Date.UTC(y, m - 1, d) - Date.UTC(1899, 11, 30)) / 86400000);

function open(rows: unknown[][], sheet: string, dateCols: number[] = []) {
  const wb = XLSX.utils.book_new();
  const ws = XLSX.utils.aoa_to_sheet(rows);
  for (let r = 1; r < rows.length; r++) for (const c of dateCols) { const cell = ws[XLSX.utils.encode_cell({ r, c })]; if (cell) cell.z = 'dd-mm-yyyy'; }
  XLSX.utils.book_append_sheet(wb, ws, sheet);
  st().openWorkbook(mergeImport(createWorkbook('Brief'), importSpreadsheet(new Uint8Array(XLSX.write(wb, { type: 'array', bookType: 'xlsx' }))), true));
}
const table = (name: string) => st().wb.tables.find(t => t.name === name)!;
const col = (t: string, c: string): Value[] => { const d = st().model.dataset(table(t).id)!; return d.cols[d.headers.indexOf(c)]; };
const report = () => st().wb.reports[0];

describe('reading a brief into its parts', () => {
  it('tells page specs, DAX columns and measures apart', () => {
    const p = splitBrief(PAGES_AND_DAX_BRIEF);
    expect(p.spec.split('\n').filter(l => /^Page\s*\d/.test(l))).toHaveLength(3);
    expect(p.spec).toContain('Drillthrough page on Country');
    expect(p.prep).not.toMatch(/KPI Cards/);
    const plan = planBrief(p.prep)!;
    const of = (k: string) => plan.steps.filter(s => s.action.kind === k).map(s => (s.action as { name: string }).name);
    expect(of('column')).toEqual(['Discount Band', 'Days to Ship', 'Days to Deliver', 'Target Days', 'Late Delivery']);
    expect(of('measure')).toEqual(expect.arrayContaining(['% of Global Sales', '% Late Deliveries', 'Avg Days to Deliver', 'Product Profit Rank']));
    expect(plan.steps.some(s => s.action.kind === 'unknown')).toBe(false);
  });

  it('reads business question sections, deliverables and derived fields', () => {
    const p = splitBrief(HR_CASE_BRIEF);
    expect(p.questions.map(q => q.title)).toEqual(['Employee Attrition Risk Modeling', 'Employee Engagement & Productivity Index', 'Diversity, Inclusion & Pay Equity', 'Performance, Career Progression & Compensation Alignment', 'Training & Development ROI', 'What-If Scenario Calculator (Stretch Goal)']);
    expect(p.questions.every(q => q.bullets.length >= 3)).toBe(true);
    expect(p.deliverables.map(d => d.title)).toEqual(['Interactive Dashboard', 'Executive Visual Report']);
    expect(p.derived.map(d => d.name)).toEqual(['Tenure', 'Engagement Index', 'Attrition Risk Flag', 'Salary Band']);
  });

  it('keeps column notes as notes, not questions', () => {
    const p = splitBrief(COLUMN_AND_PREP_BRIEF);
    expect(p.questions).toEqual([]);
    expect(p.spec).toBe('');
  });

  it('knows a row by row formula from a measure', () => {
    expect(isRowFormula('DATEDIFF ( Orders[Order Date], Orders[Ship Date], DAY )')).toBe(true);
    expect(isRowFormula('IF ( Orders[Days to Deliver] > Orders[Target Days], 1, 0 )')).toBe(true);
    expect(isRowFormula('SUM ( Orders[Sales] )')).toBe(false);
    expect(isRowFormula('DIVIDE ( [Total Profit], [Total Sales] )')).toBe(false);
    expect(isRowFormula('CALCULATE ( [Total Sales], Orders[Profit] < 0 )')).toBe(false);
  });

  it('writes DAX columns as table formulas', () => {
    const ctx = { table: 'Orders', headers: ['Order Date', 'Ship Date', 'Discount', 'Ship Mode'] };
    expect(daxColumnToFormula('DATEDIFF ( Orders[Order Date], Orders[Ship Date], DAY )', ctx)).toEqual({ formula: '=(INT([@[Ship Date]])-INT([@[Order Date]]))' });
    expect(daxColumnToFormula('SWITCH ( TRUE (), Orders[Discount] = 0, "No discount", "Some" )', ctx)).toEqual({ formula: '=SWITCH( TRUE(), [@[Discount]] = 0, "No discount", "Some" )' });
    expect('error' in daxColumnToFormula('Orders[Nope] * 2', ctx)).toBe(true);
    const rel = daxColumnToFormula('RELATED ( Calendar[Year] )', { ...ctx, lookup: () => ({ table: 'Calendar', key: 'Order Date', otherKey: 'Date' }) });
    expect(rel).toEqual({ formula: "=XLOOKUP([@[Order Date]],'Calendar'[Date],'Calendar'[Year])" });
  });
});

describe('the Global Superstore brief, pasted in two parts', () => {
  it('does the column notes and data preparation, then every page, measure and column, with values on every visual', async () => {
    open(globalSuperstore(1500), 'Sheet1', [2, 3, 4]);
    expect(isWholeBriefText(COLUMN_AND_PREP_BRIEF)).toBeTruthy();
    const first = (await runBrief(COLUMN_AND_PREP_BRIEF))!;
    expect(first.headline).toMatch(/^All changes done/);
    expect(table('Orders')).toBeTruthy();
    expect(st().wb.measures.map(m => m.name)).toEqual(expect.arrayContaining(['Total Sales', 'Total Profit', 'Profit Margin %', 'Order Count']));
    // the column descriptions are read but folded away, not listed as steps
    expect(first.notes.length).toBeGreaterThan(10);
    expect(first.groups.flatMap(g => g.items).some(x => x.status === 'noted')).toBe(false);

    const steps: BriefProgress[] = [];
    const second = (await runBrief(PAGES_AND_DAX_BRIEF, p => steps.push(p)))!;
    expect(steps.length).toBeGreaterThan(10);
    expect(steps[steps.length - 1].done).toBe(steps[steps.length - 1].total);
    expect(second.failed, JSON.stringify(second.groups.flatMap(g => g.items.filter(x => x.status === 'failed')))).toBe(0);
    expect(second.headline).toMatch(/^All changes done/);

    // the calculated columns are real columns with the right values
    const od = col('Orders', 'Order Date'), sd = col('Orders', 'Ship Date'), dd = col('Orders', 'Delivery Date');
    const ship = col('Orders', 'Days to Ship'), deliver = col('Orders', 'Days to Deliver'), late = col('Orders', 'Late Delivery'), target = col('Orders', 'Target Days');
    for (let i = 0; i < 50; i++) {
      expect(ship[i]).toBe(Math.floor(sd[i] as number) - Math.floor(od[i] as number));
      expect(deliver[i]).toBe(Math.floor(dd[i] as number) - Math.floor(od[i] as number));
      expect(late[i]).toBe((deliver[i] as number) > (target[i] as number) ? 1 : 0);
    }
    expect(new Set(col('Orders', 'Discount Band'))).toEqual(new Set(['No discount', '1-20%', '21-40%', 'Over 40%'].filter(b => col('Orders', 'Discount Band').includes(b))));
    for (const m of ['Avg Order Value', 'Sales YoY %', '% of Global Sales', 'Avg Days to Ship', '% Late Deliveries', 'Shipping Cost % of Sales', 'Product Profit Rank']) {
      const v = st().model.evalMeasure(st().wb.measures.find(x => x.name === m)!, []);
      expect(typeof v, m).toBe('number');
    }

    // the three pages of the brief and the drill-through page, each visual with values
    const names = report().pages.map(p => p.name);
    expect(names).toEqual(expect.arrayContaining(['Executive Performance Overview', 'Profitability & Discount Analysis', 'Delivery Performance Drilldown']));
    expect(report().pages.some(p => p.drillThrough?.[0]?.column === 'Country')).toBe(true);
    for (const p of second.pages) expect(p.empty, p.name).toEqual([]);
    const page2 = report().pages.find(p => p.name === 'Profitability & Discount Analysis')!;
    expect(page2.visuals.map(v => v.type).sort()).toEqual(['bar', 'column', 'matrix', 'scatter']);
    expect(checkPage(report(), 'Delivery Performance Drilldown')!.empty).toEqual([]);

    // all of it goes to Power BI: the columns as DAX calculated columns, the measures, the pages
    const b = buildModel(st().wb, st().model, 'Superstore');
    const orders = b.tables.find(t => t.name === 'Orders')!;
    expect(orders.calc.map(c => c.name)).toEqual(expect.arrayContaining(['Discount Band', 'Days to Ship', 'Days to Deliver', 'Target Days', 'Late Delivery']));
    expect(orders.measures.map(m => m.name)).toEqual(expect.arrayContaining(['Sales YoY %', '% Late Deliveries', 'Avg Days to Deliver']));
    const out = buildPowerBiProject(st().wb, st().model, report(), ['#2A78D6']);
    expect(out.pages).toBeGreaterThanOrEqual(6);
    expect(out.problems).toEqual([]);
  }, 120000);

  it('does the same when both parts are pasted at once', async () => {
    open(globalSuperstore(800), 'Sheet1', [2, 3, 4]);
    const r = (await runBrief(`${COLUMN_AND_PREP_BRIEF}\n${PAGES_AND_DAX_BRIEF}`))!;
    expect(r.failed, JSON.stringify(r.groups.flatMap(g => g.items.filter(x => x.status === 'failed')))).toBe(0);
    // the brief's own pages, not the standard dashboard
    expect(report().pages.map(p => p.name)).not.toContain('Regional Analytics');
    expect(r.pages.map(p => p.name)).toEqual(expect.arrayContaining(['Executive Performance Overview', 'Delivery Performance Drilldown']));
    expect(r.pages.every(p => !p.empty.length)).toBe(true);
    // one undo takes the whole brief back
    st().undo();
    expect(st().wb.tables.some(t => t.name === 'Orders')).toBe(false);
  }, 120000);
});

describe('the HR case study brief', () => {
  it('makes the derived fields, answers each question on its own page, and builds a what-if calculator', async () => {
    open(hrCaseRows(), 'Employees', [9, 10]);
    const parts = isWholeBriefText(HR_CASE_BRIEF);
    expect(parts).toBeTruthy();
    const r = (await runBrief(HR_CASE_BRIEF))!;
    expect(r.failed, JSON.stringify(r.groups.flatMap(g => g.items.filter(x => x.status === 'failed')))).toBe(0);

    // derived fields are real columns
    const t = st().wb.tables[0].name;
    const tenure = col(t, 'Tenure'), join = col(t, 'Dateofjoining'), leave = col(t, 'Dateofliving');
    const i = leave.findIndex(v => typeof v === 'number');
    expect(tenure[i]).toBeCloseTo(((leave[i] as number) - (join[i] as number)) / 365.25, 1);
    const eng = col(t, 'Engagement Index'), js = col(t, 'JobSatisfaction'), es = col(t, 'EnvironmentSatisfaction'), rs = col(t, 'RelationshipSatisfaction'), wl = col(t, 'WorkLifeBalance');
    expect(eng[0]).toBeCloseTo(((js[0] as number) + (es[0] as number) + (rs[0] as number) + (wl[0] as number)) / 4, 2);
    expect(new Set(col(t, 'Attrition Risk Flag'))).toEqual(new Set(['High risk', 'Medium risk', 'Low risk']));
    expect(new Set(col(t, 'Salary Band')).size).toBeGreaterThanOrEqual(3);

    // a page per question, with the answer in words and charts with values
    const names = report().pages.map(p => p.name);
    for (const q of parts!.questions) expect(names.some(n => n.includes(q.title.slice(0, 20))), q.title).toBe(true);
    const page1 = report().pages.find(p => p.name.startsWith('1. Employee Attrition'))!;
    const words = page1.visuals.find(v => v.type === 'text')!.format.text!;
    expect(words).toMatch(/Recommendations/);
    expect(words).toMatch(/left/);
    expect(page1.visuals.filter(v => v.type !== 'text').length).toBeGreaterThanOrEqual(2);
    for (const p of r.pages) expect(p.empty, p.name).toEqual([]);

    // the what-if calculator: parameters you can change, results that follow, the assumption said
    const wi = report().pages.find(p => p.name === 'What-If Calculator')!;
    expect(wi.visuals.filter(v => v.type === 'slicer').length).toBeGreaterThanOrEqual(2);
    expect(wi.visuals.find(v => v.type === 'text')!.format.text).toMatch(/assumption/i);
    const m = (n: string) => st().model.evalMeasure(st().wb.measures.find(x => x.name === n)!, []) as number;
    expect(m('Projected Extra Leavers')).toBe(Math.round(m('Attrition Count') * 0.1));
    expect(m('Estimated Cost Impact')).toBe(m('Projected Extra Leavers') * 25000);

    // every deliverable bullet has an outcome; one no step did or checked is listed, not counted as done
    const del = r.groups.find(g => g.title === 'Deliverables')!;
    expect(del.items).toHaveLength(parts!.deliverables.flatMap(d => d.bullets).length);
    expect(del.items.every(x => ['checked', 'failed', 'unchecked'].includes(x.status))).toBe(true);
    expect(del.items.find(x => /What-If Calculator/i.test(x.text))?.status).toBe('checked');
    if (del.items.some(x => x.status === 'unchecked')) { expect(r.allDone).toBe(false); expect(r.headline).toMatch(/not checked/); }

    // exported with everything in it
    const out = buildPowerBiProject(st().wb, st().model, report(), ['#2A78D6']);
    expect(out.pages).toBeGreaterThanOrEqual(8);
    expect(out.measures).toBeGreaterThanOrEqual(10);
    const b = buildModel(st().wb, st().model, 'HR');
    expect(b.tables[0].calc.map(c => c.name)).toEqual(expect.arrayContaining(['Tenure', 'Engagement Index', 'Attrition Risk Flag', 'Salary Band']));
  }, 120000);
});

describe('any dataset, any brief', () => {
  it('builds a brief written for a table that is neither sales nor HR', async () => {
    const rows: unknown[][] = [['Student', 'Class', 'Score', 'Hours', 'Exam Date']];
    for (let i = 0; i < 120; i++) rows.push([`S${i}`, ['A', 'B', 'C'][i % 3], 30 + ((i * 37) % 70), 1 + (i % 9), serial(2024, 1 + (i % 12), 1 + (i % 27))]);
    open(rows, 'Results', [4]);
    const brief = `Rename the query to Results.
Avg Score = AVERAGE ( Results[Score] )
Pass Rate % = DIVIDE ( CALCULATE ( COUNTROWS ( Results ), Results[Score] >= 50 ), COUNTROWS ( Results ) )
Result (calculated column) = IF ( Results[Score] >= 50, "Pass", "Fail" )
Months Since Exam (calculated column) = DATEDIFF ( Results[Exam Date], DATE ( 2025, 1, 1 ), MONTH )
Page 1 - Class Results
- KPI Cards: Avg Score, Pass Rate %
- Column: Avg Score by Class
- Bar: Pass Rate % by Result
- Slicers: Class`;
    const r = (await runBrief(brief))!;
    expect(r.failed, JSON.stringify(r.groups.flatMap(g => g.items.filter(x => x.status === 'failed')))).toBe(0);
    expect(new Set(col('Results', 'Result'))).toEqual(new Set(['Pass', 'Fail']));
    expect(col('Results', 'Months Since Exam')[0]).toBe(12);
    const page = report().pages.find(p => p.name === 'Class Results')!;
    expect(page.visuals.map(v => v.type).sort()).toEqual(['bar', 'card', 'card', 'column', 'slicer']);
    expect(r.pages.find(p => p.name === 'Class Results')!.empty).toEqual([]);
  }, 60000);

  it('says "partly done" when a step fails, and still lists every step', async () => {
    const rows: unknown[][] = [['Student', 'Class', 'Score']];
    for (let i = 0; i < 30; i++) rows.push([`S${i}`, ['A', 'B'][i % 2], 40 + i]);
    open(rows, 'Results');
    const brief = `Rename the query to Results.
Avg Score = AVERAGE ( Results[Score] )
Avg Hours = AVERAGE ( Results[Hours] )
Page 1 - Class Results
- KPI Cards: Avg Score
- Column: Avg Score by Class`;
    const r = (await runBrief(brief))!;
    expect(r.failed).toBeGreaterThan(0);
    expect(r.allDone).toBe(false);
    expect(r.headline).toMatch(/^Partly done: \d+ of \d+ steps done, \d+ not done/);
    expect(r.headline).not.toMatch(/^Done|All changes done/);
    const items = r.groups.flatMap(g => g.items);
    expect(items.some(x => x.status === 'failed' && /Avg Hours/.test(x.text))).toBe(true);
    expect(items.some(x => x.status === 'done' && /Avg Score/.test(x.text))).toBe(true);
  }, 60000);
});
