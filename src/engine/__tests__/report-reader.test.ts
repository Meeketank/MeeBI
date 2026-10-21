import { describe, it, expect } from 'vitest';
import * as XLSX from 'xlsx';
import { importSpreadsheet, mergeImport } from '../../io/importer';
import { createWorkbook } from '../workbook';
import { CalcEngine } from '../calc';
import { Model } from '../model';
import { profileWorkbook } from '../understand';
import { readPeriod, readScenario, comparePlanActual } from '../reportReader';
import { readWorkbookSheet, buildAutoSheet, figuresPlan, figuresPivots, mainFigure } from '../autoSheet';

// Report-style sheets, made up here: nothing below is taken from any one file.

const toBuf = (sheets: [string, unknown[][], XLSX.Range[]?][]) => {
  const wb = XLSX.utils.book_new();
  for (const [n, rows, merges] of sheets) { const ws = XLSX.utils.aoa_to_sheet(rows); if (merges) ws['!merges'] = merges; XLSX.utils.book_append_sheet(wb, ws, n); }
  return new Uint8Array(XLSX.write(wb, { type: 'array', bookType: 'xlsx' }));
};
const open = (buf: Uint8Array) => { const wb = mergeImport(createWorkbook(), importSpreadsheet(buf), true); const engine = new CalcEngine(wb); return { wb, engine, val: (s: string, r: number, c: number) => engine.getValue(s, r, c) }; };

/** A budget-against-actual sheet: a band per month (Plan, Actual, Variance) over Volume / @ / Cost, sections, a total, months not filled in yet. */
function planActualSheet() {
  const months = ['Jan 2026', 'Feb 2026', 'Mar 2026', 'Apr 2026'];
  const band: unknown[] = ['Particulars'], sub: unknown[] = [null];
  const merges: XLSX.Range[] = [];
  months.forEach((m, i) => {
    for (const [k, s] of ['Budget', 'Actual', 'Variance'].entries()) {
      const c = 1 + i * 9 + k * 3;
      band.push(`${m} (${s})`, null, null); sub.push('Volume', '@', 'Cost');
      merges.push({ s: { r: 1, c }, e: { r: 1, c: c + 2 } });
    }
  });
  const line = (name: string, vol: number, rate: number, filled: number) => {
    const row: unknown[] = [name];
    months.forEach((_, i) => {
      const pv = vol, av = i < filled ? vol * (1 + 0.1 * (i + 1)) : 0;
      row.push(pv, rate, pv * rate, av, rate, av * rate, pv - av, 0, pv * rate - av * rate);
    });
    return row;
  };
  const rows: unknown[][] = [
    ['BUDGET VERSUS ACTUAL'], band, sub,
    ['Funded:'], line('Term loan', 1000, 0.08, 2), line('Working capital', 500, 0.1, 2),
    [], ['Non-funded:'], line('Letters of credit', 300, 0.01, 2),
  ];
  const total: unknown[] = ['Total cost'];
  for (let c = 1; c < rows[4].length; c++) total.push([4, 5, 8].reduce((s, r) => s + ((rows[r][c] as number) ?? 0), 0));
  rows.push(total);
  return { rows, merges };
}

describe('reading the words of a heading', () => {
  it('finds periods however they are written', () => {
    expect(readPeriod('April 2026 (Plan)').period).toMatchObject({ label: 'Apr-26', kind: 'month' });
    expect(readPeriod("July '26 (Estimates)").period).toMatchObject({ label: 'Jul-26', kind: 'month' });
    expect(readPeriod('Till May-26').period).toMatchObject({ kind: 'ytd' });
    expect(readPeriod('Q-1 (Plan)').period).toMatchObject({ label: 'Q1', kind: 'quarter' });
    expect(readPeriod('H1 FY27').period?.kind).toBe('half');
    expect(readPeriod('FY 2026-27').period).toMatchObject({ kind: 'year' });
    expect(readPeriod('Utilisation').period).toBeUndefined();
  });

  it('tells plans, actuals and variances apart, short forms too', () => {
    expect(readScenario('ABP Q1').scenario).toBe('Plan');
    expect(readScenario('Bgt').scenario).toBe('Plan');
    expect(readScenario('Estimates').scenario).toBe('Plan');
    expect(readScenario('Actual Sept-25').scenario).toBe('Actual');
    expect(readScenario('Inc/ (dec)').scenario).toBe('Variance');
    expect(readScenario('Variance Analysis : April 2026 (Plan V/s Actual)').scenario).toBe('Variance');
    expect(readScenario('Utilisation').scenario).toBeUndefined();
  });
});

describe('reading a report sheet', () => {
  const { rows, merges } = planActualSheet();
  const buf = toBuf([['BvA', rows, merges]]);

  it('lays the figures out as one line per item, month and scenario', () => {
    const { wb, val } = open(buf);
    const rd = readWorkbookSheet(wb, wb.sheets[0].id, val)!;
    expect(rd.report).toBe(true);
    const t = rd.tables[0];
    expect(t.headers).toEqual(['Section', 'Particulars', 'Period', 'Month', 'Scenario', 'Volume', 'Rate', 'Cost']);
    expect(t.kinds[t.headers.indexOf('Rate')]).toBe('rate');
    // the total line and the variance columns are left out; budget for every month, actuals for two
    expect(t.rows.some(r => r[1] === 'Total cost')).toBe(false);
    expect(t.scenarios).toEqual(['Plan', 'Actual']);
    expect(t.filled.Actual).toEqual(['Jan-26', 'Feb-26']);
    expect(t.rows.filter(r => r[4] === 'Plan').length).toBe(12);
    expect(new Set(t.rows.map(r => r[0]))).toEqual(new Set(['Funded', 'Non-funded']));
    expect(rd.questions.map(q => q.id)).toContain('empty-months-Actual');
  });

  it('compares plan and actual over the months that have actuals only', () => {
    const { wb, val } = open(buf);
    const t = readWorkbookSheet(wb, wb.sheets[0].id, val)!.tables[0];
    const cost = comparePlanActual(t).find(c => c.measure === 'Cost')!;
    expect(cost.periods).toEqual(['Jan-26', 'Feb-26']);
    const loan = cost.lines.find(l => l.key.endsWith('Term loan'))!;
    expect(loan.plan).toBeCloseTo(160);
    expect(loan.actual).toBeCloseTo(1100 * 0.08 + 1200 * 0.08);
    expect(mainFigure(t)).toBe('Cost');
  });

  it('keeps empty months when told they are real zeros', () => {
    const { wb, val } = open(buf);
    const t = readWorkbookSheet(wb, wb.sheets[0].id, val, { 'empty-months-Actual': 1 })!.tables[0];
    expect(t.rows.filter(r => r[4] === 'Actual').length).toBe(12);
  });

  it('builds the plain table and a report beside the sheet, and analysis uses the plain table', () => {
    const { wb, val } = open(toBuf([['Notes', [['hello']]], ['BvA', rows, merges], ['Other', [['x']]]]));
    const sid = wb.sheets.find(s => s.name === 'BvA')!.id;
    const res = buildAutoSheet(wb, sid, val)!;
    expect(res.wb.sheets.map(s => s.name)).toEqual(['Notes', 'BvA', 'BvA report', 'BvA data', 'Other']);
    const rep = res.wb.sheets.find(s => s.id === res.reportSheetId)!;
    const text = rep.rows.flat().filter(v => typeof v === 'string').join('\n');
    expect(text).toMatch(/Cost: plan against actual/);
    expect(text).toMatch(/not filled in yet/);
    const model = new Model(res.wb, new CalcEngine(res.wb));
    const names = profileWorkbook(model).map(p => p.table.id);
    expect(names).toContain(res.tableIds[0]);
    expect(res.wb.tables.filter(t => t.sheetId === sid).every(t => !names.includes(t.id))).toBe(true);
    // building again replaces what was built before
    const again = buildAutoSheet(res.wb, sid, (s, r, c) => new CalcEngine(res.wb).getValue(s, r, c))!;
    expect(again.wb.sheets.filter(s => s.name.startsWith('BvA')).length).toBe(3);
    const plan = figuresPlan(res.tableIds[0], res.tidy[0], 'BvA')!;
    expect(plan.visuals.some(v => v.series?.column === 'Scenario')).toBe(true);
    expect(plan.visuals.find(v => v.type === 'card')!.filters[0].values).toEqual(['sactual']);
    expect(figuresPivots(res.tableIds[0], res.tidy[0], 'BvA').map(p => p.name)).toEqual(['BvA: Cost by Particulars', 'BvA: Cost by month']);
  });

  it('reads an estimate block and an actual block side by side as one table', () => {
    const r: unknown[][] = [
      [null, "June '26 (Estimates)", null, null, null, "June '26 (Actual)"],
      ['Particulars', 'Vol', 'Rate', 'Cost', 'Particulars', 'Vol', 'Rate', 'Cost'],
      ['Import LC', 600, 0.004, 2.4, 'Import LC', 450, 0.004, 1.8],
      ['          - Domestic', 90, 0.01, 0.9, '          - Domestic', 110, 0.01, 1.1],
      ['Guarantees', 50, 0.005, 0.25, 'Guarantees', 125, 0.005, 0.6],
    ];
    r[0] = ['Particulars', "June '26 (Estimates)", null, null, null, "June '26 (Actual)"];
    r[1] = [null, 'Vol', 'Rate', 'Cost', 'Particulars', 'Vol', 'Rate', 'Cost'];
    const rows2 = [r[0].slice(0, 4).concat([null, ...r[0].slice(5)]), r[1], ...r.slice(2)].map(x => [x[0], x[1], x[2], x[3], null, ...x.slice(4)]);
    rows2[0] = ['Particulars', "June '26 (Estimates)", null, null, null, 'Particulars', "June '26 (Actual)"];
    rows2[1] = [null, 'Vol', 'Rate', 'Cost', null, null, 'Vol', 'Rate', 'Cost'];
    const mg = [{ s: { r: 0, c: 1 }, e: { r: 0, c: 3 } }, { s: { r: 0, c: 6 }, e: { r: 0, c: 8 } }];
    const { wb, val } = open(toBuf([['Month', rows2, mg]]));
    const t = readWorkbookSheet(wb, wb.sheets[0].id, val)!.tables[0];
    expect(t.scenarios).toEqual(['Plan', 'Actual']);
    expect(t.rows.map(x => x[t.headers.indexOf('Particulars')])).toContain('Import LC - Domestic');
    const cost = comparePlanActual(t).find(c => c.measure === 'Cost')!;
    expect(cost.lines.reduce((s, l) => s + l.actual, 0)).toBeCloseTo(3.5);
  });
});

describe('groups side by side', () => {
  it('leaves out a group that adds up the others', () => {
    const rows = [
      ['Particulars', 'All units', null, 'North', null, 'South'],
      [null, 'Volume', 'Cost', 'Volume', 'Cost', 'Volume', 'Cost'],
      ['Loans', 30, 3, 10, 1, 20, 2],
      ['Bonds', 50, 4, 20, 1.5, 30, 2.5],
      ['Leases', 7, 0.7, 7, 0.7, 0, 0],
    ];
    const merges = [{ s: { r: 0, c: 1 }, e: { r: 0, c: 2 } }, { s: { r: 0, c: 3 }, e: { r: 0, c: 4 } }, { s: { r: 0, c: 5 }, e: { r: 0, c: 6 } }];
    const { wb, val } = open(toBuf([['Units', rows, merges]]));
    const rd = readWorkbookSheet(wb, wb.sheets[0].id, val)!;
    const t = rd.tables[0];
    expect(new Set(t.rows.map(r => r[0]))).toEqual(new Set(['North', 'South']));
    expect(rd.notes.join(' ')).toMatch(/All units/);
  });
});

describe('formulas that read another workbook', () => {
  it('keep the value Excel last showed', () => {
    const wb = XLSX.utils.book_new();
    const ws = XLSX.utils.aoa_to_sheet([['Item', 'Amount'], ['A', 0], ['B', 0]]);
    ws.B2 = { t: 'n', v: 42, f: "'[3]Plan 2026'!$C$5" };
    ws.B3 = { t: 'n', v: 8, f: 'B2/2-13' };
    XLSX.utils.book_append_sheet(wb, ws, 'S');
    const res = importSpreadsheet(new Uint8Array(XLSX.write(wb, { type: 'array', bookType: 'xlsx' })));
    expect(res.sheets[0].rows[1][1]).toBe(42);
    expect(res.sheets[0].rows[2][1]).toBe('=B2/2-13');
    expect(res.warnings.join(' ')).toMatch(/another workbook/);
  });
});
