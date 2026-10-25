// A page spec pasted into Ask, on raw data (Sheet1 only) and on a prepared model (Orders, the base
// measures and a Calendar table marked as the date table): every visual is built, on a new page.

import { describe, it, expect, beforeAll } from 'vitest';
import * as XLSX from 'xlsx';
import { useStore } from '../../store/store';
import { createWorkbook } from '../workbook';
import { importSpreadsheet, mergeImport } from '../../io/importer';
import { converse, type Reply } from '../assistant';
import { applyBuild } from '../../store/askBuild';
import { calcTableGrid } from '../modelExtras';
import type { BuildVisual } from '../assistant/measureAsk';
import { globalSuperstore } from './fixtures/globalSuperstore';

const SPEC = `KPI Cards: Total Sales, Total Profit, Profit Margin %, Order Count, Sales YoY %
Filled Map: Total Profit by Country (diverging colours: red = loss, green = profit)
Line and Clustered Column: Total Sales (columns) and Profit Margin % (line) by Calendar Year
Slicers: Calendar Year, Market, Segment, Category`;

const DASH = new RegExp(`[${String.fromCharCode(8211, 8212)}]`);
const st = useStore.getState;

function open() {
  const rows = globalSuperstore(1500);
  const wb = XLSX.utils.book_new();
  const ws = XLSX.utils.aoa_to_sheet(rows);
  for (let r = 1; r < rows.length; r++) for (const c of [2, 3, 4]) ws[XLSX.utils.encode_cell({ r, c })].z = 'dd-mm-yyyy';
  XLSX.utils.book_append_sheet(wb, ws, 'Sheet1');
  st().openWorkbook(mergeImport(createWorkbook('Superstore'), importSpreadsheet(new Uint8Array(XLSX.write(wb, { type: 'array', bookType: 'xlsx' }))), true));
}

function ask(q: string): Reply {
  const r = converse(q, st().model);
  expect(r, q).not.toBeNull();
  expect([r!.text, ...r!.points].join(' '), q).not.toMatch(DASH);
  expect(r!.build, q).toBeTruthy();
  return r!;
}

const byType = (vs: BuildVisual[], t: string) => vs.filter(v => v.type === t);
const label = (f?: { measure?: string; column?: string }) => f?.measure?.replace(/^@/, '') ?? f?.column;

/** What every reading of the spec must build, whatever the wording. */
function checkSpec(r: Reply, year: (f: BuildVisual['category'][0]) => void) {
  const vs = r.build!.visuals;
  expect(byType(vs, 'card').map(v => label(v.values[0]))).toEqual(['Total Sales', 'Total Profit', 'Profit Margin %', 'Order Count', 'Sales YoY %']);
  expect(byType(vs, 'card').every(v => v.values.length === 1 && !v.category.length)).toBe(true);
  const map = byType(vs, 'filledMap');
  expect(map).toHaveLength(1);
  expect(map[0].category[0].column).toBe('Country');
  expect(label(map[0].values[0])).toBe('Total Profit');
  expect(map[0].format.diverging).toBe(true);
  const combo = byType(vs, 'combo');
  expect(combo).toHaveLength(1);
  expect(combo[0].values.map(label)).toEqual(['Total Sales']);
  expect(combo[0].secondary!.map(label)).toEqual(['Profit Margin %']);
  year(combo[0].category[0]);
  const slicers = byType(vs, 'slicer');
  expect(slicers).toHaveLength(4);
  year(slicers[0].category[0]);
  expect(slicers.slice(1).map(v => v.category[0].column)).toEqual(['Market', 'Segment', 'Category']);
  expect(vs).toHaveLength(11);
  // laid out: slicers in a bar along the top, cards in a row under them, nothing overlapping
  const sy = new Set(slicers.map(v => v.layout!.y)), cy = new Set(byType(vs, 'card').map(v => v.layout!.y));
  expect([sy.size, cy.size]).toEqual([1, 1]);
  expect([...cy][0]).toBeGreaterThan([...sy][0]);
  for (const a of vs) for (const b of vs) {
    if (a === b) continue;
    const [p, q] = [a.layout!, b.layout!];
    expect(p.x < q.x + q.w && q.x < p.x + p.w && p.y < q.y + q.h && q.y < p.y + p.h, `${a.title} overlaps ${b.title}`).toBe(false);
  }
  for (const v of vs) expect(v.layout!.x + v.layout!.w).toBeLessThanOrEqual(12);
}

/** Build it and check the new page holds every visual and every measure gives a number. */
function buildIt(r: Reply) {
  const before = st().wb.reports[0]?.pages.length ?? 0;
  const res = applyBuild(r.build!);
  expect(res.problems).toEqual([]);
  const rep = st().wb.reports[0];
  const page = rep.pages.find(p => p.id === res.pageId)!;
  expect(page.name).toBe(r.build!.page);
  expect(page.visuals).toHaveLength(11);
  expect(rep.pages.length).toBeGreaterThanOrEqual(Math.max(1, before));
  expect(st().activePageId).toBe(page.id);
  for (const v of page.visuals) for (const f of [...v.values, ...(v.secondary ?? [])]) expect(st().wb.measures.some(m => m.id === f.measure), `${v.title}: ${f.measure}`).toBe(true);
  for (const m of r.build!.measures) {
    const id = st().wb.measures.find(x => x.name === m.name)!.id;
    expect(typeof st().model.fieldValue({ measure: id }, []), m.name).toBe('number');
  }
  return page;
}

describe('a page spec on raw data (Sheet1, no measures, no calendar)', () => {
  beforeAll(open);

  it('makes the measures with sensible DAX and years from Order Date', () => {
    const r = ask(SPEC);
    const orderDateYear = (f: BuildVisual['category'][0]) => expect(f).toMatchObject({ column: 'Order Date', dateLevel: 'year' });
    checkSpec(r, orderDateYear);
    const dax = Object.fromEntries(r.build!.measures.map(m => [m.name, m.formula]));
    expect(dax['Total Sales']).toBe('SUM ( Sheet1[Sales] )');
    expect(dax['Total Profit']).toBe('SUM ( Sheet1[Profit] )');
    expect(dax['Profit Margin %']).toBe('DIVIDE ( [Total Profit], [Total Sales] )');
    expect(dax['Order Count']).toBe('COUNTROWS ( SUMMARIZE ( Sheet1, Sheet1[Order ID], Sheet1[Customer ID] ) )');
    expect(dax['Sales YoY %']).toMatch(/DIVIDE \( \[Total Sales\] - \[Total Sales LY\], \[Total Sales LY\] \)/);
    expect(dax['Total Sales LY']).toMatch(/SAMEPERIODLASTYEAR \( Sheet1\[Order Date\] \)/);
    expect(r.build!.page).toBe('Dashboard');
    expect(r.text).toMatch(/new page "Dashboard" with 6 new measures/);
    const page = buildIt(r);
    // a second build of the same spec goes to its own page
    const again = applyBuild(ask(SPEC).build!);
    expect(st().wb.reports[0].pages.find(p => p.id === again.pageId)!.name).toBe('Dashboard 2');
    expect(page.visuals.find(v => v.type === 'filledMap')!.format.diverging).toBe(true);
    // asked twice, measures are not made twice
    expect(st().wb.measures.filter(m => m.name === 'Total Sales')).toHaveLength(1);
  });

  it('reads the same spec however it is written', () => {
    const variants = [
      SPEC.split('\n').map(l => `- ${l}`).join('\n'),
      SPEC.toLowerCase(),
      `Make these on a new page called Executive Overview:
* KPI cards - Total Sales, Total Profit, Profit Margin %, Order Count, Sales YoY %
* Map: Total Profit by Country (diverging colours: red = loss, green = profit)
* Line & clustered column: Total Sales (columns) and Profit Margin % (line) by Calendar Year
* Slicer(s): Calendar Year, Market, Segment, Category`,
      `1. KPI Card: Total Sales, Total Profit, Profit Margin %, Order Count, Sales YoY %
2. Filled map - Total Profit by Country (diverging colours: red = loss, green = profit)
3. Line and Clustered Column Chart: Total Sales (columns) and Profit Margin % (line) by Calendar Year
4. Slicer: Calendar Year, Market, Segment, Category`,
    ];
    for (const q of variants) checkSpec(ask(q), f => expect(f, q).toMatchObject({ column: 'Order Date', dateLevel: 'year' }));
    expect(ask(variants[2]).build!.page).toBe('Executive Overview');
  });
});

describe('a page spec on a prepared model (Orders, base measures, marked Calendar)', () => {
  let cal = '';
  beforeAll(() => {
    open();
    const t = st().wb.tables[0];
    st().renameTable(t.id, 'Orders');
    for (const [name, formula] of [['Total Sales', 'SUM ( Orders[Sales] )'], ['Total Profit', 'SUM ( Orders[Profit] )'], ['Profit Margin %', 'DIVIDE ( [Total Profit], [Total Sales] )'], ['Order Count', 'COUNTROWS ( SUMMARIZE ( Orders, Orders[Order ID], Orders[Customer ID] ) )']]) st().addMeasure({ name, tableId: t.id, formula });
    const g = calcTableGrid(st().model, 'ADDCOLUMNS ( CALENDAR ( DATE ( 2022, 1, 1 ), DATE ( 2025, 12, 31 ) ), "Year", YEAR ( [Date] ), "Month No", MONTH ( [Date] ), "Month", FORMAT ( [Date], "MMM" ) )');
    if ('error' in g) throw new Error(g.error);
    expect(g.formats.date).toBe('dd-mm-yyyy');
    const c = st().createTableFromGrid('Calendar', g.grid, g.formats)!;
    cal = c.id;
    st().commit('Mark as date table', w => ({ ...w, tables: w.tables.map(x => (x.id === c.id ? { ...x, dateTable: { column: 'Date', fiscalYearStart: 1 } } : x)) }));
    st().addRelationship({ fromTable: t.id, fromColumn: 'Order Date', toTable: c.id, toColumn: 'Date', active: true });
  });

  it('reuses the measures, takes years from Calendar[Year] and builds YoY on [Total Sales] over the Calendar date', () => {
    const r = ask(SPEC);
    checkSpec(r, f => expect(f).toEqual({ table: cal, column: 'Year' }));
    const dax = Object.fromEntries(r.build!.measures.map(m => [m.name, m.formula]));
    expect(dax['Total Sales LY']).toBe("CALCULATE ( [Total Sales], SAMEPERIODLASTYEAR ( 'Calendar'[Date] ) )");
    expect(dax['Sales YoY %']).toBe('DIVIDE ( [Total Sales] - [Total Sales LY], [Total Sales LY] )');
    expect(r.text).toMatch(/2 new measures and 4 already in the model/);
    expect(r.points.join(' ')).toMatch(/Uses the measures already in the model: Total Sales, Total Profit, Profit Margin %, Order Count/);
    const before = st().wb.measures.length;
    const kept = st().wb.measures.find(m => m.name === 'Order Count')!;
    buildIt(r);
    // only the two time measures are new; the model's own measures are not duplicated or changed
    expect(st().wb.measures.length - before).toBe(2);
    for (const n of ['Total Sales', 'Total Profit', 'Profit Margin %', 'Order Count']) expect(st().wb.measures.filter(m => m.name === n)).toHaveLength(1);
    expect(st().wb.measures.find(m => m.name === 'Order Count')).toEqual(kept);
    // year on year by Calendar[Year]: 2024 against 2023
    const m = (n: string) => ({ measure: st().wb.measures.find(x => x.name === n)!.id });
    const inYear = (y: number) => [{ field: { table: cal, column: 'Year' }, values: [`n${y}`] }];
    const s23 = st().model.fieldValue(m('Total Sales'), inYear(2023)) as number, s24 = st().model.fieldValue(m('Total Sales'), inYear(2024)) as number;
    expect(s23).toBeGreaterThan(0);
    expect(st().model.fieldValue(m('Total Sales LY'), inYear(2024)) as number).toBeCloseTo(s23, 2);
    expect(st().model.fieldValue(m('Sales YoY %'), inYear(2024)) as number).toBeCloseTo((s24 - s23) / s23, 6);
  });
});
