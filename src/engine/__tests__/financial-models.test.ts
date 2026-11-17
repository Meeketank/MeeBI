// Financial models and business workbooks, end to end: a DCF, linked three statements, an LBO,
// a budget built on SUMIFS by month, messy sales data and a KPI sheet with months across
// (fixtures/models, made by make.py and recalculated in LibreOffice so each file holds the
// values a spreadsheet saved). Every formula must give the saved value, the file must survive
// a round trip, and Ask and Auto-build must read statements line by line, never adding Revenue
// to Growth % to Tax.

import { fileURLToPath } from 'url';
import { describe, it, expect } from 'vitest';
import { readFileSync } from 'fs';
import { useStore } from '../../store/store';
import { CalcEngine } from '../calc';
import { createWorkbook } from '../workbook';
import { importSpreadsheet, mergeImport } from '../../io/importer';
import { exportXlsx } from '../../io/exporter';
import { checkFormulas } from '../../io/compat';
import { converse, type Reply } from '../assistant';
import { recommendDashboards } from '../recommend';
import { readPeriodHeading, findStatements } from '../statements';

const path = (f: string) => fileURLToPath(new URL(`./fixtures/models/${f}`, import.meta.url));
const load = (f: string) => {
  const res = importSpreadsheet(new Uint8Array(readFileSync(path(f))));
  const wb = mergeImport(createWorkbook(f), res, true);
  return { res, wb, e: new CalcEngine(wb) };
};
const st = () => useStore.getState();
const openInStore = (f: string) => { st().openWorkbook(load(f).wb); st().prepareStatements(); };
const ask = (q: string): Reply => { const r = converse(q, st().model, { history: [] }); expect(r, q).not.toBeNull(); return r!; };
const valueOf = (r: Reply) => st().model.fieldValue(r.visual!.values[0], r.visual!.filters) as number;

describe('financial models calculate as the spreadsheet saved them', () => {
  for (const f of ['dcf.xlsx', 'three-statement.xlsx', 'lbo.xlsx', 'budget.xlsx', 'messy-sales.xlsx']) {
    it(f, () => {
      const { res, wb, e } = load(f);
      const fc = checkFormulas(wb, e, res.savedResults ?? [], res.savedResultCount);
      expect(fc.checked).toBeGreaterThan(5);
      // LibreOffice saves #NAME? for DAYS(); MeeBI works it out (1826 days), as Excel does
      const differ = fc.differ.filter(d => !(f === 'lbo.xlsx' && d.where === 'LBO!B52'));
      expect(differ, JSON.stringify(differ.slice(0, 5))).toEqual([]);
    });
  }

  it('keeps a heading row of month dates that SUMIFS reads as dates', () => {
    const { wb, e } = load('budget.xlsx');
    const b = wb.sheets.find(s => s.name === 'Budget')!;
    expect(typeof b.rows[0][1]).toBe('number');
    expect(e.getValue(b.id, 1, 1)).toBeCloseTo(13580.46, 2);
    // the block is still a table, its headings shown as months
    const t = wb.tables.find(x => x.sheetId === b.id)!;
    expect(e.tableInfo(t)!.headers.slice(0, 3)).toEqual(['Dept', 'Jan', 'Feb']);
  });

  it('keeps an EDATE chain of dates across the top of an LBO', () => {
    const { wb, e } = load('lbo.xlsx');
    const s = wb.sheets.find(x => x.name === 'LBO')!;
    expect(typeof s.rows[14][1]).toBe('number');
    expect(e.getValue(s.id, 50, 1)).toBeCloseTo(5.000456, 5); // YEARFRAC(B15,G15,1)
    expect(e.getValue(s.id, 31, 1)).toBeCloseTo(0.201155, 5); // XIRR
  });

  it('survives a round trip through .xlsx with the same values', async () => {
    for (const f of ['dcf.xlsx', 'three-statement.xlsx', 'budget.xlsx']) {
      const { wb, e } = load(f);
      const buf = new Uint8Array(await (await exportXlsx(wb, e)).arrayBuffer());
      const wb2 = mergeImport(createWorkbook('y'), importSpreadsheet(buf), true);
      const e2 = new CalcEngine(wb2);
      for (const s of wb.sheets) {
        const s2 = wb2.sheets.find(x => x.name === s.name)!;
        s.rows.forEach((row, r) => row?.forEach((v, c) => { if (typeof v === 'string' && v.startsWith('=')) expect(e2.getValue(s2.id, r, c), `${f} ${s.name} r${r} c${c}`).toEqual(e.getValue(s.id, r, c)); }));
      }
    }
  });
});

describe('statements: line items down, periods across', () => {
  it('reads period headings', () => {
    for (const h of ['2024', 'FY2024', 'FY24', '2025E', 'Q1 2024', '2024 Q3', 'Jan-24', 'March 2025', 'Year 1', '2024-01-01']) expect(readPeriodHeading(h), h).not.toBeNull();
    for (const h of ['Revenue', 'Total', 'Budget', 'Units', '2024 sales', 'Region', 'May be']) expect(readPeriodHeading(h), h).toBeNull();
  });

  it('finds the statements and not the plain lists', () => {
    const { wb, e } = load('budget.xlsx');
    const found = findStatements(wb, e).map(s => s.table.name);
    expect(found).toEqual(['Budget']);
    const three = load('three-statement.xlsx');
    expect(findStatements(three.wb, three.e).map(s => s.table.name)).toEqual(['IS', 'BS', 'CF', 'Schedules', 'Ratios']);
    const messy = load('messy-sales.xlsx');
    expect(findStatements(messy.wb, messy.e)).toEqual([]);
  });

  it('answers a three-statement model line by line', () => {
    openInStore('three-statement.xlsx');
    const ni = ask('what is net income in FY2025');
    expect(valueOf(ni)).toBeCloseTo(-6.5536, 3);
    const rev = ask('show revenue by year');
    expect(rev.visual?.type).toBe('line');
    expect(rev.text).toMatch(/800(\.00)? in 2023 to 1,048\.64 in 2027/);
    expect(ask('cash by year').text).toMatch(/Cash/);
  });

  it('stays live: a changed assumption flows into the answer', () => {
    openInStore('dcf.xlsx');
    const before = valueOf(ask('what is ebitda in 2026'));
    expect(before).toBeCloseTo(338.8, 1);
    const a = st().wb.sheets.find(s => s.name === 'Assumptions')!;
    st().setCellInput(a.id, 6, 1, '0.3'); // EBITDA margin 22% → 30%
    expect(valueOf(ask('what is ebitda in 2026'))).toBeCloseTo(1540 * 0.3, 1);
  });

  it('follows a KPI sheet with months across', () => {
    openInStore('kpi-wide.xlsx');
    const r = ask('mrr trend');
    expect(r.visual?.type).toBe('line');
    expect(r.text).toMatch(/MRR/);
    expect(r.text).toMatch(/Jun 2025/);
  });

  it('builds statement pages that follow lines, with no line added to another', () => {
    openInStore('three-statement.xlsx');
    const plans = recommendDashboards(st().wb, st().model);
    expect(plans.map(p => p.title)).toContain('IS: lines over time');
    const is = plans.find(p => p.title === 'IS: lines over time')!;
    expect(is.visuals.filter(v => v.type === 'card').map(v => v.title)).toEqual(['Revenue, 2027', 'Gross profit, 2027', 'EBITDA, 2027', 'Net income, 2027']);
    // no card adds up a whole year column of the statement
    expect(plans.flatMap(p => p.visuals).some(v => /^Total FY/.test(v.title ?? ''))).toBe(false);
    const card = is.visuals.find(v => v.title === 'Revenue, 2027')!;
    expect(st().model.fieldValue(card.values[0], card.filters) as number).toBeCloseTo(1048.6, 0);
  });
});

describe('Ask on a workbook of several tables', () => {
  it('splits a number by the column of its own table, and reads everyday words for cost', () => {
    openInStore('budget.xlsx');
    const byDept = ask('total amount by dept');
    expect(byDept.visual?.category[0].table).toBe(byDept.visual?.values[0].table);
    expect(byDept.text).toMatch(/Marketing has the highest total Amount/);
    for (const q of ['which category costs the most', 'biggest expense category']) expect(ask(q).text, q).toMatch(/^Rent has the highest total Amount/);
  });

  it('cleans messy sales data before adding it up', () => {
    openInStore('messy-sales.xlsx');
    // regions typed "north ", " South", "EAST"; revenue typed "$1,200.00" and "1,234.50"
    expect(ask('total revenue by region').text).toMatch(/North has the highest total Revenue, at 49,114 \(30\.8% of the total\)/);
  });
});
