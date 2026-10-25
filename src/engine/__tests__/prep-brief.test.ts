// A data preparation brief pasted as plain English (Power Query and Data view steps, then DAX
// definitions with // comments) is read into steps, done with the store's actions and reported.

import { describe, it, expect, beforeAll } from 'vitest';
import * as XLSX from 'xlsx';
import { useStore } from '../../store/store';
import { createWorkbook } from '../workbook';
import { importSpreadsheet, mergeImport } from '../../io/importer';
import { globalSuperstore } from './fixtures/globalSuperstore';
import { SUPERSTORE_BRIEF } from './fixtures/prepBrief';
import { runPrepBrief, PREP_TITLE, type PrepReport } from '../../store/prepBrief';
import { planBrief } from '../prepBrief';
import { translateEnglish } from '../../macros/english';
import { translateMore } from '../../macros/more-english';
import { runMacro } from '../../macros/runtime';
import { runQuery } from '../query';
import { buildModel } from '../../io/pbiModel';
import { buildPowerBiProject } from '../../io/powerbi';
import { askedChart } from '../assistant/shape';
import { chartNamed } from '../assistant/measureAsk';
import { isError, type Table, type Value } from '../types';

const DASH = new RegExp(`[${String.fromCharCode(8211, 8212)}]`);
const serial = (y: number, m: number, d: number) => Math.round((Date.UTC(y, m - 1, d) - Date.UTC(1899, 11, 30)) / 86400000);

function openSuperstore(orders = 1500) {
  const rows = globalSuperstore(orders);
  const wb = XLSX.utils.book_new();
  const ws = XLSX.utils.aoa_to_sheet(rows);
  for (let r = 1; r < rows.length; r++) for (const c of [2, 3, 4]) ws[XLSX.utils.encode_cell({ r, c })].z = 'dd-mm-yyyy';
  XLSX.utils.book_append_sheet(wb, ws, 'Sheet1');
  useStore.getState().openWorkbook(mergeImport(createWorkbook('Superstore'), importSpreadsheet(new Uint8Array(XLSX.write(wb, { type: 'array', bookType: 'xlsx' }))), true));
  return rows;
}
const table = (name: string) => useStore.getState().wb.tables.find(t => t.name === name) as Table;
const ds = (name: string) => useStore.getState().model.dataset(table(name).id)!;
const col = (name: string, c: string): Value[] => { const d = ds(name); return d.cols[d.headers.indexOf(c)]; };
const measure = (name: string) => { const s = useStore.getState(); const m = s.wb.measures.find(x => x.name === name)!; return s.model.evalMeasure(m, []); };

describe('the Global Superstore brief', () => {
  let rows: unknown[][];
  let report: PrepReport;
  beforeAll(() => {
    rows = openSuperstore();
    report = runPrepBrief(SUPERSTORE_BRIEF)!;
  });

  it('reads the brief into steps', () => {
    const plan = planBrief(SUPERSTORE_BRIEF)!;
    const kinds = plan.steps.map(s => s.action.kind);
    for (const k of ['load', 'rename', 'types', 'remove', 'summarize', 'text', 'hierarchy', 'calendar', 'relate', 'markDate', 'sortBy', 'countAs', 'check', 'table', 'measure']) expect(kinds, k).toContain(k);
    expect(plan.steps.filter(s => s.action.kind === 'measure').map(s => (s.action as { name: string }).name)).toEqual(['Total Sales', 'Total Profit', 'Profit Margin %', 'Order Count']);
    expect(plan.steps.some(s => s.action.kind === 'unknown')).toBe(false);
  });

  it('renames the query to Orders', () => {
    expect(table('Orders')).toBeTruthy();
    expect(useStore.getState().wb.tables.some(t => t.name === 'Sheet1')).toBe(false);
  });

  it('sets the data types', () => {
    const d = ds('Orders');
    const type = (c: string) => d.types[d.headers.indexOf(c)];
    for (const c of ['Order Date', 'Ship Date', 'Delivery Date']) expect(type(c), c).toBe('date');
    for (const c of ['Sales', 'Discount', 'Profit', 'Shipping Cost', 'Quantity']) expect(type(c), c).toBe('number');
    expect(table('Orders').columnTypes).toMatchObject({ Sales: 'decimal', Discount: 'decimal', Profit: 'decimal', 'Shipping Cost': 'decimal', Quantity: 'whole' });
    expect(col('Orders', 'Quantity').every(v => typeof v === 'number' && Number.isInteger(v))).toBe(true);
    expect(d.formats[d.headers.indexOf('Sales')]).toMatch(/0\.00/);
  });

  it('removes Postal Code, sets Row ID to Don\'t summarize and trims Product Name', () => {
    expect(ds('Orders').headers).not.toContain('Postal Code');
    expect(ds('Orders').headers).toContain('Market');
    expect(table('Orders').summarizeBy?.['Row ID']).toBe('none');
    const names = col('Orders', 'Product Name') as string[];
    expect(names.length).toBe(rows.length - 1);
    expect(names.every(n => n === n.trim())).toBe(true);
  });

  it('makes the four measures, and Order Count counts Order ID + Customer ID pairs', () => {
    const o = table('Orders');
    for (const n of ['Total Sales', 'Total Profit', 'Profit Margin %', 'Order Count']) expect(useStore.getState().wb.measures.find(m => m.name === n)?.tableId, n).toBe(o.id);
    const sales = (col('Orders', 'Sales') as number[]).reduce((a, x) => a + x, 0);
    const profit = (col('Orders', 'Profit') as number[]).reduce((a, x) => a + x, 0);
    expect(measure('Total Sales') as number).toBeCloseTo(sales, 4);
    expect(measure('Total Profit') as number).toBeCloseTo(profit, 4);
    expect(measure('Profit Margin %') as number).toBeCloseTo(profit / sales, 8);
    const ids = col('Orders', 'Order ID'), cust = col('Orders', 'Customer ID');
    const pairs = new Set(ids.map((v, i) => `${v}|${cust[i]}`)).size;
    expect(measure('Order Count')).toBe(pairs);
    expect(useStore.getState().wb.measures.find(m => m.name === 'Profit Margin %')?.format).toMatch(/%/);
  });

  it('builds the Calendar from its DAX, marks it, relates it and sorts Month by Month No', () => {
    const cal = table('Calendar');
    expect(cal).toBeTruthy();
    const d = ds('Calendar');
    expect(d.headers).toEqual(['Date', 'Year', 'Month No', 'Month']);
    const dates = col('Calendar', 'Date') as number[];
    expect(Math.min(...dates)).toBe(serial(2022, 1, 1));
    expect(Math.max(...dates)).toBe(serial(2025, 12, 31));
    expect(dates.length).toBe(1461);
    expect(d.types[0]).toBe('date');
    expect(col('Calendar', 'Month').slice(0, 1)).toEqual(['Jan']);
    expect(cal.dateTable?.column).toBe('Date');
    expect(cal.sortBy?.Month).toBe('Month No');
    expect(useStore.getState().wb.calcTables?.some(c => c.name === 'Calendar' && /ADDCOLUMNS/.test(c.dax))).toBe(true);
    const rels = useStore.getState().wb.relationships.filter(r => r.toTable === cal.id && r.fromTable === table('Orders').id);
    expect(rels).toHaveLength(1);
    expect(rels[0]).toMatchObject({ fromColumn: 'Order Date', toColumn: 'Date', active: true });
  });

  it('shows Calendar months in Month No order, not A to Z', () => {
    const s = useStore.getState();
    const oc = s.wb.measures.find(m => m.name === 'Order Count')!;
    const res = runQuery(s.model, { category: [{ table: table('Calendar').id, column: 'Month' }], values: [{ measure: oc.id }], filters: [] });
    expect(res.rows.map(r => r.keys[0].label)).toEqual(['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec']);
    const total = res.rows.reduce((a, r) => a + (r.values[0] as number), 0);
    expect(total).toBeGreaterThan(0);
  });

  it('makes the Market > Region hierarchy', () => {
    const h = useStore.getState().wb.hierarchies?.find(x => x.tableId === table('Orders').id);
    expect(h?.levels).toEqual(['Market', 'Region']);
  });

  it('reports every step, with checks of the facts it states', () => {
    expect(report.failed).toBe(0);
    expect(report.lines[0]).toMatch(new RegExp(`^${PREP_TITLE}: \\d+ changes made\\.$`));
    const all = report.lines.join('\n');
    expect(all).not.toMatch(DASH);
    expect(all).toMatch(/Renamed the query Sheet1 to Orders/);
    expect(all).toMatch(/Removed the Postal Code column from Orders \(it was blank in \d+% of rows\)/);
    expect(all).toMatch(/Set Row ID to Don't summarize/);
    expect(all).toMatch(/Trimmed Product Name/);
    expect(all).toMatch(/Order Count counts orders as distinct Order ID \+ Customer ID/);
    expect(all).toMatch(/Region names? appears? in more than one Market/);
    expect(all).toMatch(/Order Date runs .* inside Jan 2022 to Dec 2025/);
    expect(all).toMatch(/Ship Date values? in Jan 2026/);
    expect(all).toMatch(/Marked Calendar as the date table on Date/);
    expect(all).toMatch(/Sorted Calendar\[Month\] by Month No/);
    expect(all).toMatch(/Made the measure Order Count on Orders/);
  });

  it('is one undo step', () => {
    const s = useStore.getState();
    expect(s.undoStack[s.undoStack.length - 1].label).toBe('Data preparation');
  });

  it('exports the column properties and the hierarchy to Power BI', () => {
    const s = useStore.getState();
    const b = buildModel(s.wb, s.model, 'Superstore');
    const orders = b.tables.find(t => t.name === 'Orders')!;
    expect(orders.cols.find(c => c.name === 'Row ID')?.summarizeBy).toBe('none');
    expect(orders.cols.find(c => c.name === 'Quantity')?.dataType).toBe('int64');
    expect(orders.cols.find(c => c.name === 'Sales')?.dataType).toBe('double');
    expect(orders.hierarchies.some(h => h.levels.map(l => l.column).join('>') === 'Market>Region')).toBe(true);
    const cal = b.tables.find(t => t.name === 'Calendar')!;
    expect(cal.cols.find(c => c.name === 'Month')?.sortBy).toBe('Month No');
    expect(cal.isDate).toBe(true);
  });
});

describe('the brief in other forms', () => {
  it('runs from the plain-English macro box and reports through wb.prepare', async () => {
    openSuperstore(300);
    const p = translateEnglish(SUPERSTORE_BRIEF);
    expect(p.problems).toEqual([]);
    expect(p.steps.length).toBeGreaterThan(10);
    expect(p.code).toMatch(/wb\.prepare\(/);
    const r = await runMacro({ name: '', code: p.code });
    expect(r.error ?? '').toBe('');
    expect(r.output[0]).toMatch(/^Data preparation: /);
    expect(table('Orders')).toBeTruthy();
    expect(translateMore(SUPERSTORE_BRIEF)?.code).toBe(p.code);
  });

  it('works when the line breaks are lost (pasted into a one-line box)', () => {
    openSuperstore(300);
    const flat = SUPERSTORE_BRIEF.replace(/\s+/g, ' ');
    const r = runPrepBrief(flat)!;
    expect(r.failed).toBe(0);
    expect(table('Orders')).toBeTruthy();
    expect(table('Calendar').sortBy?.Month).toBe('Month No');
    expect(useStore.getState().wb.measures.map(m => m.name)).toEqual(['Total Sales', 'Total Profit', 'Profit Margin %', 'Order Count']);
  });

  it('running it again changes nothing and says so', () => {
    openSuperstore(300);
    runPrepBrief(SUPERSTORE_BRIEF);
    const tables = useStore.getState().wb.tables.length;
    const again = runPrepBrief(SUPERSTORE_BRIEF)!;
    expect(again.failed).toBe(0);
    expect(useStore.getState().wb.tables.length).toBe(tables);
    expect(useStore.getState().wb.relationships).toHaveLength(1);
    expect(again.lines.join('\n')).toMatch(/The query is already called Orders/);
    expect(again.lines.join('\n')).toMatch(/Updated the measure Total Sales/);
  });

  it('reads other wording of the same kinds of steps', () => {
    openSuperstore(300);
    const r = runPrepBrief([
      'Import the Sheet1 table, then call it Sales.',
      'Set Quantity to Whole Number; make Discount a percentage.',
      'Delete the Postal Code and Order Priority columns.',
      "Don't summarize Row ID.",
      'Create a hierarchy Category > Sub-Category > Product Name.',
      'Build a calendar on the order dates and relate it to Order Date.',
      'Revenue = SUM ( Sales[Sales] )',
      'Average Order = DIVIDE ( [Revenue], DISTINCTCOUNT ( Sales[Order ID] ) )',
    ].join('\n'))!;
    expect(r.lines.join('\n')).not.toMatch(DASH);
    expect(r.lines.filter(l => /Not done/.test(l))).toEqual([]);
    expect(table('Sales')).toBeTruthy();
    expect(ds('Sales').headers).not.toContain('Order Priority');
    expect(ds('Sales').formats[ds('Sales').headers.indexOf('Discount')]).toMatch(/%/);
    expect(useStore.getState().wb.hierarchies?.[0].levels).toEqual(['Category', 'Sub-Category', 'Product Name']);
    // no calendar in the brief: one is made on the whole years of the order dates, months in order
    const cal = useStore.getState().wb.tables.find(t => t.dateTable)!;
    expect(cal.sortBy?.Month).toBe('Month No');
    expect(useStore.getState().wb.relationships.some(x => x.toTable === cal.id && x.fromColumn === 'Order Date' && x.active)).toBe(true);
    const v = measure('Average Order');
    expect(isError(v)).toBe(false);
    expect(v as number).toBeGreaterThan(0);
  });

  it('says what it could not do, and why', () => {
    openSuperstore(300);
    const r = runPrepBrief('Load Sheet1 and rename the query to Orders.\nSet Bogus to Whole Number.\nRelate Orders[Order ID] to Orders[Customer ID].\nTotal Sales = SUM ( Shop[Sales] )\nTotal Profit = SUM ( Orders[Profit] )')!;
    expect(r.failed).toBeGreaterThanOrEqual(3);
    const all = r.lines.join('\n');
    expect(all).toMatch(/Not done: Set Bogus to Whole Number: no such column in Orders/);
    expect(all).toMatch(/Not done: Make the measure Total Sales: no table called Shop/);
    expect(all).toMatch(/Done: Made the measure Total Profit on Orders/);
  });

  it('puts the report on the first report page as a text box', () => {
    openSuperstore(300);
    useStore.getState().addReport();
    const r = runPrepBrief(SUPERSTORE_BRIEF)!;
    expect(r.addedTo).toBe('Page 1');
    const page = useStore.getState().wb.reports[0].pages[0];
    const box = page.visuals.find(v => v.type === 'text' && v.title === PREP_TITLE);
    expect(box?.format.text).toMatch(/Renamed the query Sheet1 to Orders/);
    runPrepBrief(SUPERSTORE_BRIEF);
    expect(useStore.getState().wb.reports[0].pages[0].visuals.filter(v => v.title === PREP_TITLE)).toHaveLength(1);
  });

  it('leaves ordinary plain-English macros alone', () => {
    expect(planBrief('filter Region is North and sort by Sales descending')).toBeNull();
    expect(planBrief('go to sheet Sales, remove duplicates and copy the rows to a new sheet called B')).toBeNull();
    expect(planBrief('add a hierarchy Category, Subcategory, Product')).toBeNull();
    expect(planBrief('which market has the highest profit?')).toBeNull();
  });

  it('understands full brief with schema bullets, numbered steps, DAX and builds dashboards and exports to PBIX', () => {
    openSuperstore(500);
    const userBrief = `Each row is one order line: one product on one customer order.
•\tRow ID: Running row number (not a business value; never sum it).
•\tOrder ID: Order reference, e.g. CA-2024-123456. The same Order ID can appear for different customers in different markets.
•\tOrder Date / Ship Date / Delivery Date: Date the order was placed / shipped / delivered to the customer.
•\tShip Mode: Delivery service chosen: Same Day, First Class, Second Class or Standard Class.
•\tCustomer ID / Customer Name: Customer code / name.
•\tSegment: Customer type: Consumer, Corporate or Home Office.
•\tCity, State, Country: Delivery location.
•\tPostal Code: Postal code (filled only for United States orders).
•\tMarket: Sales market: APAC, EU, US, LATAM, EMEA, Africa or Canada.
•\tRegion: Region within the market (e.g. Central, South, Oceania). The same region name can appear in more than one market.
•\tProduct ID / Product Name: Product code / product description.
•\tCategory / Sub-Category: Furniture, Office Supplies or Technology / 17 sub-categories such as Tables, Phones, Binders.
•\tSales: Sales value of the order line after discount.
•\tQuantity: Units sold on the order line.
•\tDiscount: Discount given, as a decimal (0.2 = 20%).
•\tProfit: Profit on the order line (negative = loss).
•\tShipping Cost: Cost of shipping the order line.
•\tOrder Priority: Critical, High, Medium or Low.

1.\tLoad Sheet1 and rename the query to Orders. Check the data types: the three dates = Date; Sales, Discount, Profit and Shipping Cost = Decimal Number; Quantity = Whole Number.
2.\tRemove the Postal Code column (blank for about 80% of rows, and some codes have leading zeros). Set Row ID to Don't summarize.
3.\tTrim the Product Name column (Transform → Format → Trim): three product names end with an extra space.
4.\tOrder ID is not unique to one order: the same ID is reused for different customers. Count orders as distinct Order ID + Customer ID (measure below), not DISTINCTCOUNT of Order ID.
5.\tProduct ID maps to more than one product name, so use Product Name for product analysis.
6.\tRegion names repeat across markets (Central, North and South exist in EU, LATAM and US). Always use the Market → Region hierarchy, never Region on its own.
7.\tOrders run from Jan 2022 to Dec 2025; some ship and delivery dates fall in Jan 2026. Build the Calendar on the order dates and relate it to Order Date.
8.\tCreate the base measures and Calendar table below; build all other measures on top of them.

Total Sales = SUM ( Orders[Sales] )
Total Profit = SUM ( Orders[Profit] )
Profit Margin % = DIVIDE ( [Total Profit], [Total Sales] )
Order Count = COUNTROWS ( SUMMARIZE ( Orders, Orders[Order ID], Orders[Customer ID] ) )
Calendar = ADDCOLUMNS ( CALENDAR ( DATE ( 2022, 1, 1 ), DATE ( 2025, 12, 31 ) ),
    "Year", YEAR ( [Date] ), "Month No", MONTH ( [Date] ), "Month", FORMAT ( [Date],
        "MMM" ) )
    // mark as date table; relate Calendar[Date] to Orders[Order Date]; sort Month by
        Month No

Dataset Fields to Use
Order ID, Order Date, Ship Date, Delivery Date, Ship Mode, Customer ID, Segment, Country, Market, Region, Category, Sub-Category, Product Name, Sales, Quantity, Discount, Profit, Shipping Cost, Order Priority`;

    const plan = planBrief(userBrief);
    expect(plan).not.toBeNull();
    expect(plan!.definitions).toBe(5);

    const report = runPrepBrief(userBrief, { addToReport: true, buildDashboard: true });
    expect(report).not.toBeNull();
    expect(report!.done).toBeGreaterThanOrEqual(10);
    expect(report!.failed).toBe(0);

    const s = useStore.getState();
    expect(s.wb.tables.some(t => t.name === 'Orders')).toBe(true);
    expect(s.wb.tables.some(t => t.name === 'Calendar')).toBe(true);
    expect(s.wb.measures.map(m => m.name)).toEqual(expect.arrayContaining(['Total Sales', 'Total Profit', 'Profit Margin %', 'Order Count']));

    // Dashboards created
    const rep = s.wb.reports[0];
    expect(rep.pages.map(p => p.name)).toEqual(expect.arrayContaining(['Executive Overview', 'Regional Analytics']));

    // Verify PBIX export contains all tables, measures, and pages
    const out = buildPowerBiProject(s.wb, s.model, rep, ['#2A78D6', '#0284C7']);
    expect(out.tables).toBeGreaterThanOrEqual(2);
    expect(out.measures).toBeGreaterThanOrEqual(4);
    expect(out.pages).toBeGreaterThanOrEqual(2);
    expect(out.entries.some((e: { path: string }) => e.path === '[Content_Types].xml')).toBe(true);
    expect(out.entries.some((e: { path: string }) => e.path === 'DataModelSchema')).toBe(true);
  });

  it('understands decomposition tree requests in Ask without defaulting to bar chart', () => {
    expect(askedChart('Make a decomposite tree chart for segment')).toBe('decomposition');
    expect(askedChart('Make a decompose tree chart for segment')).toBe('decomposition');
    expect(askedChart('Make a decomposition tree for category')).toBe('decomposition');
    expect(askedChart('Make a chain tree chart for department')).toBe('decomposition');
    expect(chartNamed('Make a decomposite tree chart for segment')).toBe('decomposition');
    expect(chartNamed('Make a decompose tree chart for segment')).toBe('decomposition');
  });

  it('understands complex HR Workforce brief, derives fields, builds multi-page dashboard and exports to PBIX', () => {
    const hrRows = [
      ['EmployeeID', 'Department', 'JobRole', 'Attrition', 'Dateofjoining', 'Dateofliving', 'MonthlyIncome', 'PerformanceRating', 'JobSatisfaction', 'Gender', 'OverTime', 'SalarySlab'],
      ['E001', 'Sales', 'Sales Executive', 'Yes', serial(2021, 1, 15), serial(2023, 6, 30), 4500, 3, 2, 'Male', 'Yes', 'Low'],
      ['E002', 'Sales', 'Sales Rep', 'No', serial(2022, 3, 10), null, 3200, 4, 4, 'Female', 'No', 'Low'],
      ['E003', 'R&D', 'Research Scientist', 'No', serial(2019, 7, 1), null, 6800, 3, 3, 'Male', 'No', 'Medium'],
      ['E004', 'R&D', 'Laboratory Technician', 'Yes', serial(2020, 9, 20), serial(2022, 11, 15), 3900, 2, 1, 'Female', 'Yes', 'Low'],
      ['E005', 'HR', 'HR Specialist', 'No', serial(2018, 5, 4), null, 5500, 4, 4, 'Female', 'No', 'Medium'],
      ['E006', 'Sales', 'Sales Executive', 'Yes', serial(2022, 2, 1), serial(2023, 8, 12), 4800, 3, 2, 'Male', 'Yes', 'Low'],
    ];

    const wb = XLSX.utils.book_new();
    const ws = XLSX.utils.aoa_to_sheet(hrRows);
    XLSX.utils.book_append_sheet(wb, ws, 'Employees');
    useStore.getState().openWorkbook(mergeImport(createWorkbook('HR_Data'), importSpreadsheet(new Uint8Array(XLSX.write(wb, { type: 'array', bookType: 'xlsx' }))), true));

    const hrBrief = `1. Employee Attrition Risk Modeling
• Visualise attrition counts and rate by year (derived from Dateofjoining/Dateofliving).
• Segment attrition by department, job role, tenure, performance rating, and salary slab.
• Identify attrition risk segments: combinations of variables.
• Recommend targeted interventions for each high-risk segment.
2. Employee Engagement & Productivity Index
• Create a composite Engagement Index.
• Correlate this index with current productivity measures.
• Identify employees with high tenure but low engagement.
3. Diversity, Inclusion & Pay Equity
• Visualise gender and department diversity.
• Create a pay equity heatmap comparing performance vs salary across gender and job roles.
4. Performance, Career Progression & Compensation Alignment
5. Training & Development ROI
6. What-If Scenario Calculator (Stretch Goal)
• Build an interactive calculator: if attrition in Sales rises by 10%, projected cost impact based on $25,000 cost-per-departure assumption.
Deliverables
1. Interactive Dashboard: Multi-layered dashboard with drill-downs, filters, and labelled what-if calculator. Use at least 5 visualization types (heatmap, line/trend, decomposition tree, funnel, scatter, table).
2. Executive Visual Report
Step 1: Data Preparation
• Check for missing values, duplicates, and outliers.
• Create derived fields:
Tenure = Dateofliving - Dateofjoining / CurrentDate - Dateofjoining.
Engagement Index = average of JobSatisfaction + EnvironmentSatisfaction.
Attrition Risk Flag = based on combinations of current values.
Salary Band = categorize MonthlyIncome into slabs.`;

    const report = runPrepBrief(hrBrief, { addToReport: true, buildDashboard: true });
    expect(report).not.toBeNull();
    expect(report!.items.length).toBeGreaterThanOrEqual(1);
    expect(report!.failed).toBe(0);

    const s = useStore.getState();
    const rep = s.wb.reports[0];
    expect(rep.pages.map(p => p.name)).toEqual(expect.arrayContaining([
      'Attrition Risk Modeling',
      'Engagement & Diversity',
      'What-If Scenario & Executive Report'
    ]));

    // Check visuals across the 3 pages
    const allVisuals = rep.pages.flatMap(p => p.visuals);
    const types = new Set(allVisuals.map(v => v.type));
    expect(types.has('card')).toBe(true);
    expect(types.has('decomposition')).toBe(true);
    expect(types.has('heatmap')).toBe(true);
    expect(types.has('funnel')).toBe(true);
    expect(types.has('table')).toBe(true);

    // Export to PBIX
    const out = buildPowerBiProject(s.wb, s.model, rep, ['#2A78D6', '#0284C7']);
    expect(out.tables).toBeGreaterThanOrEqual(1);
    expect(out.measures).toBeGreaterThanOrEqual(2);
    expect(out.pages).toBeGreaterThanOrEqual(3);
  });
});
