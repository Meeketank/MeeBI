// The shared evaluation set: questions, charts and edits, read by the same interpreter against four
// unrelated datasets. Each meaning is said several ways (plain, shorthand, layman, misspelt, Indian
// English), and every case names what a careful analyst would do, including when they would ask.
//
// Written before the interpreter was tuned. A case is never edited to make the code pass: a wrong
// expectation is fixed only when the expectation itself was wrong, and the commit says so.

import type { DatasetName } from './datasets';

export type Expect =
  | { intent: 'question' | 'chart'; table?: string; metrics?: [string, string?][]; groupBy?: [string, string?][]; filters?: [string, string, string?][]; topN?: number; sort?: 'asc' | 'desc'; chart?: string }
  | { intent: 'edit'; actions: Record<string, unknown>[] }
  | { intent: 'ask'; options?: string[] };

export interface EvalCase { data: DatasetName; say: string; expect: Expect; note?: string }

const q = (data: DatasetName, say: string, e: Omit<Extract<Expect, { intent: 'question' | 'chart' }>, 'intent'>, intent: 'question' | 'chart' = 'question'): EvalCase => ({ data, say, expect: { intent, ...e } });
const c = (data: DatasetName, say: string, chart: string, e: Omit<Extract<Expect, { intent: 'question' | 'chart' }>, 'intent' | 'chart'>): EvalCase => q(data, say, { ...e, chart }, 'chart');
const ed = (data: DatasetName, say: string, ...actions: Record<string, unknown>[]): EvalCase => ({ data, say, expect: { intent: 'edit', actions } });
const ask = (data: DatasetName, say: string, options?: string[]): EvalCase => ({ data, say, expect: { intent: 'ask', options } });

export const CASES: EvalCase[] = [
  // ── totals: one number, many ways of asking ──
  q('retail', 'total sales', { metrics: [['Sales', 'sum']] }),
  q('retail', 'what are our total sales?', { metrics: [['Sales', 'sum']] }),
  q('retail', 'how much did we sell', { metrics: [['Sales', 'sum']] }),
  q('retail', 'sum of slaes', { metrics: [['Sales', 'sum']] }),
  q('retail', 'overall revenue', { metrics: [['Sales', 'sum']] }),
  q('retail', 'tot profit', { metrics: [['Profit', 'sum']] }),
  q('retail', 'how much profit did we make', { metrics: [['Profit', 'sum']] }),
  q('retail', 'total qty sold', { metrics: [['Quantity', 'sum']] }),
  q('retail', 'how many units did we sell', { metrics: [['Quantity', 'sum']] }),
  q('hr', 'total monthly income', { metrics: [['Monthly Income', 'sum']] }),
  q('hr', 'total payroll', { metrics: [['Monthly Income', 'sum']] }),
  q('clinic', 'total fees collected', { metrics: [['Fee', 'sum']] }),
  q('clinic', 'how much did insurance pay', { metrics: [['Insurance Paid', 'sum']] }),
  q('saas', 'total net revenue', { metrics: [['Net Revenue', 'sum']] }),
  q('saas', 'total net rev', { metrics: [['Net Revenue', 'sum']] }),
  q('saas', 'sum of gross profit', { metrics: [['Gross Profit', 'sum']] }),
  q('saas', 'gp total', { metrics: [['Gross Profit', 'sum']] }),
  q('saas', 'total support cost', { metrics: [['Support Cost', 'sum']] }),

  // ── averages, min, max, median ──
  q('hr', 'average salary', { metrics: [['Monthly Income', 'avg']] }),
  q('hr', 'avg monthly income', { metrics: [['Monthly Income', 'avg']] }),
  q('hr', 'what is the typical age of our staff', { metrics: [['Age', 'avg']] }),
  q('hr', 'mean tenure', { metrics: [['Years At Company', 'avg']] }),
  q('hr', 'oldest employee age', { metrics: [['Age', 'max']] }),
  q('hr', 'youngest age', { metrics: [['Age', 'min']] }),
  q('clinic', 'average wait time', { metrics: [['Wait Minutes', 'avg']] }),
  q('clinic', 'longest wait', { metrics: [['Wait Minutes', 'max']] }),
  q('clinic', 'median fee', { metrics: [['Fee', 'median']] }),
  q('saas', 'avg resolution hours', { metrics: [['Avg Resolution Hours', 'avg']] }),
  q('saas', 'average nps', { metrics: [['NPS Score', 'avg']] }),
  q('retail', 'average discount', { metrics: [['Discount', 'avg']] }),
  q('retail', 'biggest single sale', { metrics: [['Sales', 'max']] }),

  // ── counting things ──
  q('retail', 'how many orders', { metrics: [['Order ID', 'countDistinct']] }),
  q('retail', 'number of orders', { metrics: [['Order ID', 'countDistinct']] }),
  q('retail', 'no. of customers', { metrics: [['Customer Name', 'countDistinct']] }),
  q('retail', 'how many different products do we sell', { metrics: [['Product Name', 'countDistinct']] }),
  q('hr', 'how many employees', { metrics: [['Emp ID', 'countDistinct']] }),
  q('hr', 'headcount', { metrics: [['Emp ID', 'countDistinct']] }),
  q('hr', 'how many people work here', { metrics: [['Emp ID', 'countDistinct']] }),
  q('hr', 'how many people left', { metrics: [['Emp ID', 'countDistinct']], filters: [['Attrition', 'eq', 'Yes']] }),
  q('hr', 'how many employees work overtime', { metrics: [['Emp ID', 'countDistinct']], filters: [['OverTime', 'eq', 'Yes']] }),
  q('clinic', 'how many patients', { metrics: [['Patient ID', 'countDistinct']] }),
  q('clinic', 'how many visits', { metrics: [['Visit ID', 'countDistinct']] }),
  q('clinic', 'how many patients were readmitted', { metrics: [['Patient ID', 'countDistinct']], filters: [['Readmitted', 'eq', 'Yes']] }),
  q('saas', 'how many customers', { metrics: [['Customer ID', 'countDistinct']] }),
  q('saas', 'unique subscriptions', { metrics: [['Subscription ID', 'countDistinct']] }),
  q('saas', 'count of rows', { metrics: [['*', 'count']] }),
  q('saas', 'how many records are there', { metrics: [['*', 'count']] }),

  // ── breakdowns: by / per / each / wise / across ──
  q('retail', 'sales by region', { metrics: [['Sales', 'sum']], groupBy: [['Region']] }),
  q('retail', 'region wise sales', { metrics: [['Sales', 'sum']], groupBy: [['Region']] }),
  q('retail', 'region-wise sales', { metrics: [['Sales', 'sum']], groupBy: [['Region']] }),
  q('retail', 'sales for each region', { metrics: [['Sales', 'sum']], groupBy: [['Region']] }),
  q('retail', 'break down profit by category', { metrics: [['Profit', 'sum']], groupBy: [['Category']] }),
  q('retail', 'profit per sub category', { metrics: [['Profit', 'sum']], groupBy: [['Sub-Category']] }),
  q('retail', 'sales and profit by segment', { metrics: [['Sales', 'sum'], ['Profit', 'sum']], groupBy: [['Segment']] }),
  q('retail', 'qty by ship mode', { metrics: [['Quantity', 'sum']], groupBy: [['Ship Mode']] }),
  q('retail', 'sales by region and category', { metrics: [['Sales', 'sum']], groupBy: [['Region'], ['Category']] }),
  q('retail', 'avg discount per category', { metrics: [['Discount', 'avg']], groupBy: [['Category']] }),
  q('retail', 'orders per customer', { metrics: [['Order ID', 'countDistinct']], groupBy: [['Customer Name']] }),
  q('hr', 'average income by department', { metrics: [['Monthly Income', 'avg']], groupBy: [['Department']] }),
  q('hr', 'dept wise avg salary', { metrics: [['Monthly Income', 'avg']], groupBy: [['Department']] }),
  q('hr', 'headcount by gender', { metrics: [['Emp ID', 'countDistinct']], groupBy: [['Gender']] }),
  q('hr', 'employees per job role', { metrics: [['Emp ID', 'countDistinct']], groupBy: [['Job Role']] }),
  q('hr', 'how many people left in each department', { metrics: [['Emp ID', 'countDistinct']], groupBy: [['Department']], filters: [['Attrition', 'eq', 'Yes']] }),
  q('clinic', 'fees by doctor', { metrics: [['Fee', 'sum']], groupBy: [['Doctor']] }),
  q('clinic', 'average wait by specialty', { metrics: [['Wait Minutes', 'avg']], groupBy: [['Specialty']] }),
  q('clinic', 'visits per city', { metrics: [['Visit ID', 'countDistinct']], groupBy: [['City']] }),
  q('saas', 'net revenue by plan', { metrics: [['Net Revenue', 'sum']], groupBy: [['Plan']] }),
  q('saas', 'gross profit per region', { metrics: [['Gross Profit', 'sum']], groupBy: [['Region']] }),
  q('saas', 'customers by billing cycle', { metrics: [['Customer ID', 'countDistinct']], groupBy: [['Billing Cycle']] }),
  q('saas', 'tickets by plan', { metrics: [['Tickets', 'sum']], groupBy: [['Plan']] }),

  // ── time ──
  q('retail', 'sales by month', { metrics: [['Sales', 'sum']], groupBy: [['Order Date', 'month']] }),
  q('retail', 'monthly sales', { metrics: [['Sales', 'sum']], groupBy: [['Order Date', 'month']] }),
  q('retail', 'yearly profit', { metrics: [['Profit', 'sum']], groupBy: [['Order Date', 'year']] }),
  q('retail', 'profit by year', { metrics: [['Profit', 'sum']], groupBy: [['Order Date', 'year']] }),
  q('retail', 'quarterly sales', { metrics: [['Sales', 'sum']], groupBy: [['Order Date', 'quarter']] }),
  q('retail', 'sales in 2023', { metrics: [['Sales', 'sum']], filters: [['Order Date', 'between']] }),
  q('clinic', 'visits by month', { metrics: [['Visit ID', 'countDistinct']], groupBy: [['Visit Date', 'month']] }),
  q('saas', 'net revenue by month', { metrics: [['Net Revenue', 'sum']], groupBy: [['Period Date', 'month']] }),
  q('saas', 'net revenue in 2024', { metrics: [['Net Revenue', 'sum']], filters: [['Period Date', 'between']] }),
  q('hr', 'hires by year', { metrics: [['Emp ID', 'countDistinct']], groupBy: [['Hire Date', 'year']] }),

  // ── filters by value and by number ──
  q('retail', 'sales in the west', { metrics: [['Sales', 'sum']], filters: [['Region', 'in', 'West']] }),
  q('retail', 'furniture sales', { metrics: [['Sales', 'sum']], filters: [['Category', 'in', 'Furniture']] }),
  q('retail', 'profit from technology by region', { metrics: [['Profit', 'sum']], groupBy: [['Region']], filters: [['Category', 'in', 'Technology']] }),
  q('retail', 'sales for corporate customers', { metrics: [['Sales', 'sum']], filters: [['Segment', 'in', 'Corporate']] }),
  q('retail', 'how many orders went by same day shipping', { metrics: [['Order ID', 'countDistinct']], filters: [['Ship Mode', 'in', 'Same Day']] }),
  q('retail', 'orders with discount above 0.2', { metrics: [['Order ID', 'countDistinct']], filters: [['Discount', 'gt', '0.2']] }),
  q('hr', 'average income of managers', { metrics: [['Monthly Income', 'avg']], filters: [['Job Role', 'in', 'Manager']] }),
  q('hr', 'how many females in R&D', { metrics: [['Emp ID', 'countDistinct']], filters: [['Gender', 'in', 'Female'], ['Department', 'in', 'R&D']] }),
  q('hr', 'employees older than 50', { metrics: [['Emp ID', 'countDistinct']], filters: [['Age', 'gt', '50']] }),
  q('clinic', 'fees in pune', { metrics: [['Fee', 'sum']], filters: [['City', 'in', 'Pune']] }),
  q('clinic', 'how many cardiology visits', { metrics: [['Visit ID', 'countDistinct']], filters: [['Specialty', 'in', 'Cardiology']] }),
  q('clinic', 'visits with wait over 30 minutes', { metrics: [['Visit ID', 'countDistinct']], filters: [['Wait Minutes', 'gt', '30']] }),
  q('saas', 'net revenue for enterprise plan', { metrics: [['Net Revenue', 'sum']], filters: [['Plan', 'in', 'Enterprise']] }),
  q('saas', 'annual billing customers', { metrics: [['Customer ID', 'countDistinct']], filters: [['Billing Cycle', 'in', 'Annual']] }),

  // ── ranking ──
  q('retail', 'top 3 products by sales', { metrics: [['Sales', 'sum']], groupBy: [['Product Name']], topN: 3, sort: 'desc' }),
  q('retail', 'which region has the highest profit', { metrics: [['Profit', 'sum']], groupBy: [['Region']], topN: 1, sort: 'desc' }),
  q('retail', 'which category sells the most', { metrics: [['Sales', 'sum']], groupBy: [['Category']], topN: 1, sort: 'desc' }),
  q('retail', 'worst 2 sub categories by profit', { metrics: [['Profit', 'sum']], groupBy: [['Sub-Category']], topN: 2, sort: 'asc' }),
  q('retail', 'best customer', { metrics: [['Sales', 'sum']], groupBy: [['Customer Name']], topN: 1, sort: 'desc' }),
  q('retail', 'top five customers by revenue', { metrics: [['Sales', 'sum']], groupBy: [['Customer Name']], topN: 5, sort: 'desc' }),
  q('hr', 'which department pays the most', { metrics: [['Monthly Income', 'avg']], groupBy: [['Department']], topN: 1, sort: 'desc' }),
  q('hr', 'lowest paid job role', { metrics: [['Monthly Income', 'avg']], groupBy: [['Job Role']], topN: 1, sort: 'asc' }),
  q('clinic', 'which doctor earns the most fees', { metrics: [['Fee', 'sum']], groupBy: [['Doctor']], topN: 1, sort: 'desc' }),
  q('clinic', 'busiest city', { metrics: [['Visit ID', 'countDistinct']], groupBy: [['City']], topN: 1, sort: 'desc' }),
  q('saas', 'which plan brings the most net revenue', { metrics: [['Net Revenue', 'sum']], groupBy: [['Plan']], topN: 1, sort: 'desc' }),
  q('saas', 'bottom 3 subscriptions by gross profit', { metrics: [['Gross Profit', 'sum']], groupBy: [['Subscription ID']], topN: 3, sort: 'asc' }),

  // ── charts ──
  c('retail', 'bar chart of sales by region', 'bar', { metrics: [['Sales', 'sum']], groupBy: [['Region']] }),
  c('retail', 'show sales by category as a pie', 'pie', { metrics: [['Sales', 'sum']], groupBy: [['Category']] }),
  c('retail', 'plot monthly sales', 'line', { metrics: [['Sales', 'sum']], groupBy: [['Order Date', 'month']] }),
  c('retail', 'draw a line graph of profit over time', 'line', { metrics: [['Profit', 'sum']], groupBy: [['Order Date', 'month']] }),
  c('retail', 'make a column chart of qty by segment', 'column', { metrics: [['Quantity', 'sum']], groupBy: [['Segment']] }),
  c('retail', 'donut of profit share by category', 'donut', { metrics: [['Profit', 'sum']], groupBy: [['Category']] }),
  c('retail', 'visualise sales trend', 'line', { metrics: [['Sales', 'sum']], groupBy: [['Order Date', 'month']] }),
  c('retail', 'chart top 5 products by profit', 'bar', { metrics: [['Profit', 'sum']], groupBy: [['Product Name']], topN: 5, sort: 'desc' }),
  c('hr', 'graph headcount by department', 'column', { metrics: [['Emp ID', 'countDistinct']], groupBy: [['Department']] }),
  c('hr', 'pie chart of gender split', 'pie', { metrics: [['Emp ID', 'countDistinct']], groupBy: [['Gender']] }),
  c('hr', 'bar graph avg salary by job role', 'bar', { metrics: [['Monthly Income', 'avg']], groupBy: [['Job Role']] }),
  c('clinic', 'line chart of visits per month', 'line', { metrics: [['Visit ID', 'countDistinct']], groupBy: [['Visit Date', 'month']] }),
  c('clinic', 'chart fees by specialty', 'column', { metrics: [['Fee', 'sum']], groupBy: [['Specialty']] }),
  c('saas', 'line chart of net revenue by month', 'line', { metrics: [['Net Revenue', 'sum']], groupBy: [['Period Date', 'month']] }),
  c('saas', 'show me a bar chart of gp by plan', 'bar', { metrics: [['Gross Profit', 'sum']], groupBy: [['Plan']] }),
  c('saas', 'kpi card for total net revenue', 'card', { metrics: [['Net Revenue', 'sum']] }),
  c('saas', 'table of net revenue and gross profit by region', 'table', { metrics: [['Net Revenue', 'sum'], ['Gross Profit', 'sum']], groupBy: [['Region']] }),

  // ── edits ──
  ed('retail', 'rename the table to Sales Data', { kind: 'rename', from: 'Orders', to: 'Sales Data' }),
  ed('retail', 'change order date to date type', { kind: 'types', columns: 'Order Date', type: 'date' }),
  ed('retail', 'make quantity a whole number', { kind: 'types', columns: 'Quantity', type: 'whole' }),
  ed('retail', 'set discount as percentage', { kind: 'types', columns: 'Discount', type: 'percent' }),
  ed('retail', 'remove the ship mode column', { kind: 'remove', columns: ['Ship Mode'] }),
  ed('retail', 'delete duplicate rows', { kind: 'removeRows', what: 'duplicate' }),
  ed('retail', 'trim customer names', { kind: 'text', columns: ['Customer Name'], op: 'trim' }),
  ed('retail', "don't summarize order id", { kind: 'summarize', columns: ['Order ID'], how: 'none' }),
  ed('retail', 'create a measure Total Sales = SUM(Orders[Sales])', { kind: 'measure', name: 'Total Sales' }),
  ed('retail', 'Total Profit = SUM ( Orders[Profit] )', { kind: 'measure', name: 'Total Profit' }),
  ed('retail', 'build a date table on order date', { kind: 'calendar', on: 'Order Date' }),
  ed('hr', 'convert hire date to date', { kind: 'types', columns: 'Hire Date', type: 'date' }),
  ed('hr', 'make monthly income currency', { kind: 'types', columns: 'Monthly Income', type: 'currency' }),
  ed('hr', 'drop the name column', { kind: 'remove', columns: ['Name'] }),
  ed('hr', 'never sum emp id', { kind: 'summarize', columns: ['Emp ID'], how: 'none' }),
  ed('clinic', 'rename table to Appointments', { kind: 'rename', from: 'Visits', to: 'Appointments' }),
  ed('clinic', 'set fee and insurance paid to decimal', { kind: 'types', columns: 'Fee, Insurance Paid', type: 'decimal' }),
  ed('clinic', 'set dates to Date', { kind: 'types', columns: 'Visit Date', type: 'date' }),
  ed('saas', 'set amounts to decimal', { kind: 'types', columns: 'List Revenue, Net Revenue, Service Cost, Support Cost, Gross Profit', type: 'decimal' }),
  ed('saas', 'counts to whole number', { kind: 'types', columns: 'Tickets, Seats', type: 'whole' }),
  ed('saas', 'set all the date columns to Date', { kind: 'types', columns: 'Period Date, Signup Date, Churn Date', type: 'date' }),
  ed('saas', 'Do NOT sum Record ID', { kind: 'summarize', columns: ['Record ID'], how: 'none' }),
  ed('saas', 'preserve blanks in churn date', { kind: 'audit', mode: 'blanks', columns: ['Churn Date'] }),
  ed('saas', 'validate gross profit = net revenue - service cost - support cost', { kind: 'audit', mode: 'identity' }),
  ed('saas', 'create a hierarchy Region > Plan', { kind: 'hierarchy', levels: ['Region', 'Plan'] }),

  // ── when a careful analyst would ask ──
  ask('saas', 'total revenue', ['List Revenue', 'Net Revenue']),
  ask('saas', 'revenue by region', ['List Revenue', 'Net Revenue']),
  ask('saas', 'cost by plan', ['Service Cost', 'Support Cost']),
  ask('retail', 'sales by date', ['Order Date', 'Ship Date']),
  ask('saas', 'how much money did we make'),
  ask('retail', 'show me the flux capacitor readings'),
  ask('hr', 'rename the column'),
];
