// Course-style questions on a Global Superstore shaped file: Ask reads each from its parts (no
// question is written into the app), answers with the planted patterns, and what it builds in the
// report (DAX measures, a band column, visuals) gives the same numbers as the answer.

import { describe, it, expect, beforeAll } from 'vitest';
import * as XLSX from 'xlsx';
import { useStore } from '../../store/store';
import { createWorkbook } from '../workbook';
import { importSpreadsheet, mergeImport } from '../../io/importer';
import { converse, type Reply } from '../assistant';
import { runQuery } from '../query';
import { applyBuild } from '../../store/askBuild';
import { joinCallSpaces } from '../dax';
import { globalSuperstore } from './fixtures/globalSuperstore';

const DASH = new RegExp(`[${String.fromCharCode(8211, 8212)}]`);
const all = (r: Reply) => [r.text, ...r.points].join(' ');
let ask: (q: string) => Reply;

beforeAll(() => {
  const rows = globalSuperstore(1500);
  const wb = XLSX.utils.book_new();
  const ws = XLSX.utils.aoa_to_sheet(rows);
  for (let r = 1; r < rows.length; r++) for (const c of [2, 3, 4]) ws[XLSX.utils.encode_cell({ r, c })].z = 'dd-mm-yyyy';
  XLSX.utils.book_append_sheet(wb, ws, 'Sheet1');
  useStore.getState().openWorkbook(mergeImport(createWorkbook('Superstore'), importSpreadsheet(new Uint8Array(XLSX.write(wb, { type: 'array', bookType: 'xlsx' }))), true));
  ask = q => { const r = converse(q, useStore.getState().model); expect(r, q).not.toBeNull(); expect(all(r!), q).not.toMatch(DASH); return r!; };
});

describe('mock test business questions', () => {
  it('Q1: markets and countries that contribute most, and YoY growth of sales and profit', () => {
    const r = ask('Which markets and countries contribute most to sales and profit, and how fast did sales and profit grow year on year from 2022 to 2025?');
    expect(r.text).toMatch(/By Market, the highest Total Sales is/);
    expect(r.text).toMatch(/Sales YoY %: 2023 .*%, 2024 .*%, 2025/);
    expect(r.text).toMatch(/Profit YoY %/);
    expect(r.points.join(' ')).toMatch(/By Country/);
    expect(r.build!.measures.map(m => m.name)).toEqual(expect.arrayContaining(['Total Sales', 'Total Profit', 'Sales YoY %', 'Profit YoY %', '% of Total Sales']));
  });

  it('Q2: category and sub-category combinations that lose money, by market', () => {
    const r = ask('Which category and sub-category combinations lose money, and in which markets?');
    expect(r.text).toMatch(/Category \/ Sub-Category \/ Market combinations are below zero/);
    expect(r.text).toMatch(/Furniture \/ Tables/);
    const t = r.analyst!.analyses[0].tables[0];
    expect(t.headers.slice(0, 3)).toEqual(['Category', 'Sub-Category', 'Market']);
    expect(t.rows.every(x => (x[3] as number) < 0)).toBe(true);
  });

  it('Q3: discount against margin, and the band where losses start', () => {
    const r = ask('How does discount level affect profit margin? At which discount band does the business start losing money?');
    expect(r.text).toMatch(/starts losing money in the 21-40% discount band/);
    expect(r.build!.columns[0]).toMatchObject({ name: 'Discount Band' });
  });

  it('Q4: the biggest loss-making products and what to do with each', () => {
    const r = ask('Which products are the biggest loss-makers? Should they be repriced, discounted less, or dropped?');
    expect(r.text).toMatch(/Product Name values lose money/);
    expect(r.points.join(' ')).toMatch(/(Discount less|Reprice|Drop):/);
  });

  it('Q5: ship modes on delivery time and lateness; market or ship mode problem', () => {
    const r = ask('How do ship modes compare on delivery time and lateness? Is late delivery a market problem or a ship-mode problem?');
    expect(r.text).toMatch(/Avg Days to Deliver/);
    expect(r.text).toMatch(/mainly a ship mode problem/);
    expect(all(r)).toMatch(/Second Class/);
  });

  it('Q6: three actions to raise margin by 2 points', () => {
    const r = ask('Recommend three actions to raise global profit margin by 2 percentage points, supported by numbers.');
    expect(r.text).toMatch(/margin is .*% now\. These 3 actions would take it to about/);
    expect(r.points[0]).toMatch(/^1\. Cap Discount at 20%/);
    expect(r.points.join(' ')).toMatch(/Tables/);
  });
});

describe('handout exercises', () => {
  it('Furniture sales, average discount on losses, units per order', () => {
    expect(ask('write a measure for total sales of the Furniture category').text).toMatch(/Furniture/);
    expect(ask('What is the average discount on order lines that lost money?').text).toMatch(/^Avg Discount \(loss-making\) is [3-4]\d/);
    expect(ask('average number of units per order').text).toMatch(/^Units per Order is \d/);
  });

  it('segment share, rank within category, profit LY and YoY, running total', () => {
    expect(ask("each segment's share of total sales").build!.measures.map(m => m.name)).toContain('% of Total Sales');
    expect(ask('rank each sub-category by profit within its category').text).toMatch(/^Ranked by Total Profit within each Category\. Number 1:/);
    expect(ask('profit last year and profit yoy %').text).toMatch(/Profit YoY %: 2023/);
    expect(ask('running total of sales across all years').text).toMatch(/Sales Running Total: 2022/);
  });

  it('scorecard, where discounts destroy profit, fastest growth', () => {
    expect(ask('market scorecard with total sales, profit margin, avg shipping days and profit rank').text).toMatch(/needs attention first/);
    expect(ask('which market do discounts destroy the most profit').text).toMatch(/Profit Lost to Discounts is (EMEA|Africa)/);
    expect(ask('which market grew fastest in the latest year').text).toMatch(/grew the fastest in 2025/);
  });

  it('delivery measures with stated targets', () => {
    const r = ask('% late deliveries by ship mode, late means more than 30 days');
    expect(r.text).toMatch(/0(\.00)?%/);
    expect(ask('is same day really same day').text).toMatch(/^Same Day: Avg Days to Ship is 0/);
  });
});

describe('what Ask builds matches what it says', () => {
  it('margin by market: the DAX measure gives the answer numbers', () => {
    const r = ask('profit margin by market');
    const t = r.analyst!.analyses[0].tables[0];
    const res = applyBuild(r.build!, { newPage: true, pageName: 'Margins' });
    expect(res.problems).toEqual([]);
    const v = res.visuals[0];
    const q = runQuery(useStore.getState().model, { category: v.category, values: v.values, filters: [] });
    for (const row of t.rows) {
      const hit = q.rows.find(x => x.keys[0].label === row[0]);
      expect(hit, String(row[0])).toBeDefined();
      expect(hit!.values[0] as number).toBeCloseTo(row[1] as number, 4);
    }
  });

  it('late share, YoY and the discount band column work in the report', () => {
    const model = () => useStore.getState().model;
    const late = ask('% late deliveries by ship mode');
    const lr = applyBuild(late.build!, { newPage: true });
    const lq = runQuery(model(), { category: lr.visuals[0].category, values: lr.visuals[0].values, filters: [] });
    for (const row of late.analyst!.analyses[0].tables[0].rows) expect(lq.rows.find(x => x.keys[0].label === row[0])!.values[0] as number).toBeCloseTo(row[1] as number, 4);

    const yoy = ask('sales and sales yoy % by year');
    const yr = applyBuild(yoy.build!, { newPage: true });
    const v = yr.visuals[0];
    const yq = runQuery(model(), { category: v.category, values: [...v.values, ...(v.secondary ?? [])], filters: [] });
    const t = yoy.analyst!.analyses[0].tables[0];
    const y2024 = t.rows.find(x => x[0] === '2024')!;
    const q2024 = yq.rows.find(x => x.keys[0].label === '2024')!;
    expect(q2024.values[0] as number).toBeCloseTo(y2024[1] as number, 2);
    expect(q2024.values[1] as number).toBeCloseTo(y2024[2] as number, 4);

    const band = ask('profit by discount band');
    const br = applyBuild(band.build!, { newPage: true });
    expect(br.problems).toEqual([]);
    const headers = model().dataset(useStore.getState().wb.tables[0].id)!.headers;
    expect(headers).toContain('Discount Band');
    const bq = runQuery(model(), { category: br.visuals[0].category, values: br.visuals[0].values, filters: [] });
    expect(bq.rows.map(x => x.keys[0].label)).toEqual(expect.arrayContaining(['No discount', '1-20%', '21-40%', 'Over 40%']));
  });

  it('asking twice reuses the measures', () => {
    const before = useStore.getState().wb.measures.length;
    applyBuild(ask('profit margin by market').build!);
    expect(useStore.getState().wb.measures.length).toBe(before);
  });
});

describe('a dashboard brief, pasted as written', () => {
  const BRIEF = `Page 1 ${String.fromCharCode(8212)} Executive Performance Overview

-   KPI Cards: Total Sales, Total Profit, Profit Margin %, Order Count,
    Sales YoY %

-   Filled Map: Total Profit by Country (diverging colours: red = loss,
    green = profit)

-   Line and Clustered Column: Total Sales (columns) and Profit Margin %
    (line) by Calendar Year

-   Slicers: Calendar Year, Market, Segment, Category

Page 2 - Profitability & Discount Analysis

-   Matrix heatmap: Market > Region (rows) x Category (columns) showing
    Profit Margin %

-   Scatter Plot: Profit Margin % (Y) vs Avg Discount (X), Size = Total
    Sales, Legend = Category, Details = Sub-Category

-   Column: Total Profit by Discount Band

-   Bar: Bottom 10 products by Total Profit (Top N filter)

Page 3 - Delivery Performance Drilldown

-   Table: Market, Ship Mode, Avg Days to Deliver, % Late Deliveries,
    Shipping Cost % of Sales (conditional formatting on % Late
    Deliveries)

-   Drillthrough page on Country showing its sales, profit, discount and
    delivery KPIs`;

  it('builds every page, visual and measure the brief names', () => {
    const r = converse(BRIEF, useStore.getState().model)!;
    const b = r.build!;
    expect(b.page).toBe('Executive Performance Overview');
    expect(b.visuals.filter(v => v.type === 'card').map(v => v.title)).toEqual(['Total Sales', 'Total Profit', 'Profit Margin %', 'Order Count', 'Sales YoY %']);
    expect(b.visuals.find(v => v.type === 'filledMap')!.format.diverging).toBe(true);
    expect(b.visuals.find(v => v.type === 'combo')!.secondary![0].measure).toBe('@Profit Margin %');
    expect(b.visuals.filter(v => v.type === 'slicer')).toHaveLength(4);
    const [p2, p3, dt] = b.pages!;
    const mx = p2.visuals.find(v => v.type === 'matrix')!;
    expect(mx.category.map(f => f.column)).toEqual(['Market', 'Region']);
    expect(mx.series!.column).toBe('Category');
    const sc = p2.visuals.find(v => v.type === 'scatter')!;
    expect([sc.size!.measure, sc.series!.column, sc.category[0].column]).toEqual(['@Total Sales', 'Category', 'Sub-Category']);
    expect(p2.visuals.find(v => v.type === 'bar')!.filters[0].topN).toMatchObject({ n: 10, bottom: true });
    const tb = p3.visuals.find(v => v.type === 'table')!;
    expect(tb.category.map(f => f.column)).toEqual(['Market', 'Ship Mode']);
    expect(tb.format.cfColumns).toEqual({ '% Late Deliveries': 'scale' });
    expect(dt.drillThrough![0].column).toBe('Country');
    expect(dt.visuals.map(v => v.title)).toEqual(expect.arrayContaining(['Avg Days to Deliver', '% Late Deliveries']));

    const before = useStore.getState().wb.reports[0]?.pages.length ?? 0;
    const res = applyBuild(b);
    expect(res.problems).toEqual([]);
    const pages = useStore.getState().wb.reports[0].pages;
    expect(pages.length - before).toBeGreaterThanOrEqual(3);
    expect(pages.some(p => p.drillThrough?.[0].column === 'Country')).toBe(true);
    // every measure the brief made gives a number
    const model = useStore.getState().model;
    for (const m of b.measures) {
      const id = useStore.getState().wb.measures.find(x => x.name === m.name)!.id;
      expect(typeof model.fieldValue({ measure: id }, []), m.name).toBe('number');
    }
  });
});

describe('making any gallery visual from Ask', () => {
  const made = (q: string) => { const v = ask(q).build!.visuals[0]; return [v.type, v.category.map(f => f.dateLevel ?? f.column).join(','), v.series?.column ?? '', v.values.length, v.secondary?.length ?? 0].join('|'); };
  it('builds the visual each sentence names, with time along the axis', () => {
    expect(made('make a stacked bar chart of sales by region and category')).toBe('stackedBar|Region|Category|1|0');
    expect(made('make a 100% stacked bar chart of sales by market and category')).toBe('percentBar|Market|Category|1|0');
    expect(made('make a 100% stacked column chart of sales by market and segment')).toBe('percentColumn|Market|Segment|1|0');
    expect(made('make a stacked area chart of sales by year and category')).toBe('stackedArea|year|Category|1|0');
    expect(made('make a 100% stacked area chart of sales by year and segment')).toBe('percentArea|year|Segment|1|0');
    expect(made('make a line and stacked column chart of sales by year and category with profit margin as the line')).toBe('comboStacked|year|Category|1|1');
    expect(made('make a line and clustered column chart of sales and profit margin by year')).toBe('combo|year||1|1');
    expect(made('make a ribbon chart of sales by year and category')).toBe('ribbon|year|Category|1|0');
    expect(made('make a line chart of sales by month')).toBe('line|yearMonth||1|0');
    for (const [q, t] of [['make a clustered bar chart of profit by category', 'bar'], ['make a waterfall chart of profit by category', 'waterfall'], ['make a funnel of sales by segment', 'funnel'], ['make a pie chart of sales by segment', 'pie'], ['make a donut chart of sales by market', 'donut'], ['make a treemap of sales by category', 'treemap'], ['make a filled map of profit by country', 'filledMap'], ['make a gauge of profit margin', 'gauge'], ['make a multi-row card of sales, profit and quantity', 'multiCard'], ['make a matrix of sales by market and category', 'matrix'], ['make a decomposition tree of sales', 'decomposition'], ['make a key influencers of profit', 'keyInfluencers']]) expect(made(q).split('|')[0], q).toBe(t);
    expect(made('make a kpi of sales by month')).toBe('kpi|yearMonth||1|0');
    expect(made('make a slicer for market')).toBe('slicer|Market||0|0');
    expect(made('make a bubble chart of sales vs profit by sub-category sized by quantity')).toBe('scatter|Sub-Category||1|1');
    const mx = ask('make a matrix of profit margin by market and category with diverging colours').build!.visuals[0];
    expect([mx.type, mx.format.diverging]).toEqual(['matrix', true]);
    const tb = ask('make a table of sales, profit margin and % late deliveries by market with conditional formatting on profit margin').build!.visuals[0];
    expect(tb.format.cfColumns).toEqual({ 'Profit Margin %': 'scale' });
    expect(tb.values.map(f => f.measure)).toEqual(expect.arrayContaining(['@Total Sales', '@Profit Margin %', '@% Late Deliveries']));
    expect(made('make a goals scorecard of profit by market against a target of 40000')).toBe('goals|Market||1|1');
    // with charts already on the page, "make" still makes a new one rather than describing those
    const onPage = converse('make a 100% stacked bar chart of sales by market and category', useStore.getState().model, { page: { name: 'P', visuals: [{ v: { id: 'v1', type: 'filledMap', title: 'Total Profit by Country', category: [], values: [], filters: [], format: {}, layout: { x: 0, y: 0, w: 6, h: 6 } }, res: { rows: [], totals: [], seriesKeys: [] } as never, filters: [] }] } })!;
    expect(onPage.build!.visuals[0].type).toBe('percentBar');
    const g = ask('make a goals scorecard of sales against a target of 5 million').build!;
    expect(g.visuals[0].type).toBe('goals');
    expect(g.measures.find(m => m.name === 'Total Sales Target')!.formula).toBe('5000000');
  });
});

describe('DAX written the way Power BI formats it', () => {
  it('allows a space before the bracket of a call', () => {
    expect(joinCallSpaces('DIVIDE ( [Total Profit], [Total Sales] )')).toBe('DIVIDE( [Total Profit], [Total Sales] )');
    expect(joinCallSpaces('VAR x = SUM ( T[a] ) RETURN ( x )')).toBe('VAR x = SUM( T[a] ) RETURN ( x )');
    expect(joinCallSpaces('"SUM ( a )" & \'My Table\'[Col (x)]')).toBe('"SUM ( a )" & \'My Table\'[Col (x)]');
  });

  it('evaluates the mock test measures pasted as written', () => {
    const s = useStore.getState();
    const t = s.wb.tables[0];
    const add = (name: string, formula: string) => useStore.getState().addMeasure({ name, tableId: t.id, formula });
    add('MT Sales', 'SUM ( Sheet1[Sales] )');
    add('MT Profit', 'SUM ( Sheet1[Profit] )');
    const m = add('MT Margin', 'DIVIDE ( [MT Profit], [MT Sales] )');
    const o = add('MT Orders', 'COUNTROWS ( SUMMARIZE ( Sheet1, Sheet1[Order ID], Sheet1[Customer ID] ) )');
    const v = useStore.getState().model.fieldValue({ measure: m.id }, []) as number;
    expect(v).toBeGreaterThan(0.03);
    expect(v).toBeLessThan(0.2);
    expect(useStore.getState().model.fieldValue({ measure: o.id }, []) as number).toBeGreaterThan(1000);
  });
});

describe('auto-generate with places', () => {
  it('maps the countries, the states and the cities', async () => {
    const { recommendDashboards } = await import('../recommend');
    const st = useStore.getState();
    const where = recommendDashboards(st.wb, st.model).find(p => p.id === 'where');
    expect(where).toBeTruthy();
    const maps = where!.visuals.filter(v => v.type === 'filledMap' || v.type === 'map').map(v => `${v.type}:${v.category[0]?.column}`);
    expect(maps).toEqual(expect.arrayContaining(['filledMap:Country', 'filledMap:State', 'map:City']));
    // the headline page has a map too
    const overview = recommendDashboards(st.wb, st.model).find(p => p.id === 'overview');
    expect(overview!.visuals.some(v => v.type === 'filledMap' || v.type === 'map')).toBe(true);
  });
});

describe('Ask makes maps', () => {
  const visOf = (r: Reply) => [r.visual, ...(r.build?.visuals ?? [])].filter(Boolean).map(v => `${v!.type}:${v!.category?.[0]?.column}`);
  it.each([
    ['show sales by city on a map', 'map:City'],
    ['map of profit by state', 'filledMap:State'],
    ['make a filled map of sales by country', 'filledMap:Country'],
    ['bubble map of sales by city', 'map:City'],
  ])('%s', (q, want) => {
    expect(visOf(ask(q))).toContain(want);
  });
});

describe('filters on a visual', () => {
  const T = () => useStore.getState().wb.tables[0].id;
  const run = (filters: import('../types').VisualFilter[]) => runQuery(useStore.getState().model, { category: [{ table: T(), column: 'Region' }], values: [{ table: T(), column: 'Sales', agg: 'sum' }], filters });
  it('keeps the items whose value passes a condition (Sales greater than)', () => {
    const all = run([]);
    const cut = [...all.rows.map(r => r.values[0] as number)].sort((a, b) => a - b)[Math.floor(all.rows.length / 2)];
    const kept = run([{ field: { table: T(), column: 'Sales', agg: 'sum' }, op: 'gt', value: String(cut) }]);
    expect(kept.rows.length).toBeGreaterThan(0);
    expect(kept.rows.length).toBeLessThan(all.rows.length);
    expect(kept.rows.every(r => (r.values[0] as number) > cut)).toBe(true);
  });
  it('keeps the top or bottom N items by a value (Top N on Sum of Sales)', () => {
    const all = run([]).rows.map(r => [r.keys[0].label, r.values[0] as number] as const).sort((a, b) => a[1] - b[1]);
    const sales = { table: T(), column: 'Sales', agg: 'sum' as const };
    const low = run([{ field: sales, topN: { n: 3, by: sales, bottom: true } }]);
    expect(low.rows.map(r => r.keys[0].label).sort()).toEqual(all.slice(0, 3).map(x => x[0]).sort());
    const high = run([{ field: sales, topN: { n: 2, by: sales } }]);
    expect(high.rows.map(r => r.keys[0].label).sort()).toEqual(all.slice(-2).map(x => x[0]).sort());
  });
  it('builds a bar chart with a real Top N filter from one spec line', () => {
    const r = ask('Bar: Bottom 10 products by Total Profit (Top N filter)');
    const v = r.build!.visuals[0];
    expect(v.type).toBe('bar');
    expect(v.category[0].column).toBe('Product Name');
    expect(v.filters[0]).toMatchObject({ field: { column: 'Product Name' }, topN: { n: 10, bottom: true } });
    expect(r.build!.page).toBeUndefined();
  });
  it('joins two conditions with And or Or', () => {
    const regions = run([]).rows.map(r => r.keys[0].label);
    const a = regions[0], b = regions[1];
    const or = run([{ field: { table: T(), column: 'Region' }, op: 'eq', value: a, and: { op: 'eq', value: b, or: true } }]);
    expect(or.rows.map(r => r.keys[0].label).sort()).toEqual([a, b].sort());
    const and = run([{ field: { table: T(), column: 'Region' }, op: 'begins', value: a.slice(0, 2), and: { op: 'neq', value: a } }]);
    expect(and.rows.map(r => r.keys[0].label)).not.toContain(a);
  });
  it('keeps a relative date range counted from the latest date in the data', () => {
    const f = { field: { table: T(), column: 'Order Date' }, rel: { when: 'last' as const, n: 1, unit: 'year' as const, anchor: 'data' as const } };
    const year = runQuery(useStore.getState().model, { category: [{ table: T(), column: 'Order Date', dateLevel: 'year' }], values: [{ table: T(), column: 'Sales', agg: 'sum' }], filters: [f] });
    expect(year.rows.length).toBeGreaterThan(0);
    expect(year.rows.length).toBeLessThanOrEqual(2);
  });
});
