// The semantic evaluation: negation, time periods, metric meaning, follow-ups, business
// definitions, table choice, requests MeeBI should refuse, and briefs given out of order.
//
// Written before any of the code it tests, and run once on the interpreter as it was (the first
// score is in the pull request). Each case is scored three ways, because they are not equally bad:
//   correct   → the reading a careful analyst would run, or a question back where one is needed
//   clarified → a question back where the request could have been run safely
//   wrong     → something ran that is not what was asked (the outcome to keep at zero)
// Cases are never edited to make the code pass; an expectation is fixed only when it was itself
// wrong, and the commit says so.

import type { BusinessDefinitions } from '../../definitions/types';
import type { DatasetName } from './datasets';
import type { SemanticDataset } from './semanticData';

type Data = DatasetName | SemanticDataset;
/** [column, op, value?, value2?]: dates as YYYY-MM-DD */
export type FilterWant = [string, string, string?, string?];
export type SemanticExpect =
  | { intent: 'question' | 'chart'; table?: string; metrics?: [string, string?][]; groupBy?: [string, string?][]; filters?: FilterWant[]; topN?: number; sort?: 'asc' | 'desc'; chart?: string; note?: RegExp }
  | { intent: 'edit'; order: string[]; table?: string }
  | { intent: 'ask'; options?: string[] };

export interface SemanticCase {
  data: Data;
  say: string;
  /** the request before this one, in the same conversation */
  after?: string;
  /** business definitions saved in the workbook (tables by name) */
  defs?: Omit<BusinessDefinitions, 'tables'> & { tables?: Record<string, NonNullable<BusinessDefinitions['tables']>[string]> };
  /** fiscal year start month */
  fiscal?: number;
  expect: SemanticExpect;
  /** other readings that are just as right */
  alts?: SemanticExpect[];
  topic: 'negation' | 'time' | 'metric' | 'followup' | 'definitions' | 'table' | 'refuse' | 'order';
}

type QE = Omit<Extract<SemanticExpect, { intent: 'question' | 'chart' }>, 'intent'>;
const q = (topic: SemanticCase['topic'], data: Data, say: string, e: QE, more: Partial<SemanticCase> = {}): SemanticCase => ({ topic, data, say, expect: { intent: e.chart ? 'chart' : 'question', ...e }, ...more });
const ask = (topic: SemanticCase['topic'], data: Data, say: string, options?: string[], more: Partial<SemanticCase> = {}): SemanticCase => ({ topic, data, say, expect: { intent: 'ask', options }, ...more });

const BILLED: [string, string?][] = [['Billed', 'sum']];
const RETAIL_SALES: [string, string?][] = [['Sales', 'sum']];
const INVOICE = { tables: { Billing: { reportingDate: 'Invoice Date' } } };

export const SEMANTIC: SemanticCase[] = [
  // ── negation and exclusions: the polarity must survive ──
  q('negation', 'billing', 'total billed except smb', { metrics: BILLED, filters: [['Segment', 'neq', 'SMB']] }),
  q('negation', 'billing', 'billed excluding enterprise and smb', { metrics: BILLED, filters: [['Segment', 'neq', 'Enterprise'], ['Segment', 'neq', 'SMB']] }),
  q('negation', 'billing', 'billed for all segments other than mid-market', { metrics: BILLED, filters: [['Segment', 'neq', 'Mid-Market']] }),
  q('negation', 'billing', 'billed by plan, not including starter', { metrics: BILLED, groupBy: [['Plan']], filters: [['Plan', 'neq', 'Starter']] }),
  q('negation', 'billing', 'how many accounts are not cancelled', { metrics: [['Account ID', 'countDistinct']], filters: [['Status', 'neq', 'Cancelled']] }, { alts: [{ intent: 'question', metrics: [['Account ID', 'countDistinct']], filters: [['Status', 'eq', 'Active']] }] }),
  q('negation', 'billing', 'total seats billed, exclude blank csat', { metrics: [['Seats', 'sum']], filters: [['CSAT', 'notBlank']] }),
  q('negation', 'billing', 'only enterprise billed', { metrics: BILLED, filters: [['Segment', 'eq', 'Enterprise']] }),
  q('negation', 'billing', 'billed unless the account is cancelled', { metrics: BILLED, filters: [['Status', 'neq', 'Cancelled']] }, { alts: [{ intent: 'question', metrics: BILLED, filters: [['Status', 'eq', 'Active']] }] }),
  q('negation', 'billing', "don't count cancelled accounts. how many accounts", { metrics: [['Account ID', 'countDistinct']], filters: [['Status', 'neq', 'Cancelled']] }, { alts: [{ intent: 'question', metrics: [['Account ID', 'countDistinct']], filters: [['Status', 'eq', 'Active']] }] }),
  q('negation', 'billing', 'billed by country without india', { metrics: BILLED, groupBy: [['Country']], filters: [['Country', 'neq', 'India']] }),
  q('negation', 'retail', 'sales outside the west region', { metrics: RETAIL_SALES, filters: [['Region', 'neq', 'West']] }),
  q('negation', 'retail', 'profit for everything but furniture', { metrics: [['Profit', 'sum']], filters: [['Category', 'neq', 'Furniture']] }),
  q('negation', 'retail', 'sales excluding technology and furniture', { metrics: RETAIL_SALES, filters: [['Category', 'neq', 'Technology'], ['Category', 'neq', 'Furniture']] }),
  q('negation', 'retail', 'orders not shipped same day', { metrics: [['Order ID', 'countDistinct']], filters: [['Ship Mode', 'neq', 'Same Day']] }),
  q('negation', 'hr', 'average salary excluding the sales department', { metrics: [['Monthly Income', 'avg']], filters: [['Department', 'neq', 'Sales']] }),
  q('negation', 'hr', 'employees who did not leave', { metrics: [['Emp ID', 'countDistinct']], filters: [['Attrition', 'neq', 'Yes']] }, { alts: [{ intent: 'question', metrics: [['Emp ID', 'countDistinct']], filters: [['Attrition', 'eq', 'No']] }] }),
  q('negation', 'hr', 'headcount without the overtime people', { metrics: [['Emp ID', 'countDistinct']], filters: [['OverTime', 'neq', 'Yes']] }, { alts: [{ intent: 'question', metrics: [['Emp ID', 'countDistinct']], filters: [['OverTime', 'eq', 'No']] }] }),
  q('negation', 'hr', 'avg age, leave out r&d', { metrics: [['Age', 'avg']], filters: [['Department', 'neq', 'R&D']] }),
  q('negation', 'hr', 'count employees except managers', { metrics: [['Emp ID', 'countDistinct']], filters: [['Job Role', 'neq', 'Manager']] }),
  q('negation', 'saas', 'net revenue for plans other than basic', { metrics: [['Net Revenue', 'sum']], filters: [['Plan', 'neq', 'Basic']] }),

  // ── time: periods anchored on the data, fiscal years, the date that was meant ──
  q('time', 'billing', 'billed last quarter', { metrics: BILLED, filters: [['Invoice Date', 'between', '2025-04-01', '2025-06-30']] }, { defs: INVOICE }),
  q('time', 'billing', 'billed in q1 2025', { metrics: BILLED, filters: [['Invoice Date', 'between', '2025-01-01', '2025-03-31']] }, { defs: INVOICE }),
  q('time', 'billing', 'billed in march 2025', { metrics: BILLED, filters: [['Invoice Date', 'between', '2025-03-01', '2025-03-31']] }, { defs: INVOICE }),
  q('time', 'billing', 'billed for the last 3 months', { metrics: BILLED, filters: [['Invoice Date', 'between', '2025-04-01', '2025-06-30']] }, { defs: INVOICE }),
  q('time', 'billing', 'monthly billed for the last 6 months', { metrics: BILLED, groupBy: [['Invoice Date', 'month']], filters: [['Invoice Date', 'between', '2025-01-01', '2025-06-30']] }, { defs: INVOICE }),
  q('time', 'billing', 'billed in fy2025', { metrics: BILLED, filters: [['Invoice Date', 'between', '2024-04-01', '2025-03-31']] }, { defs: INVOICE, fiscal: 4 }),
  q('time', 'billing', 'billed since april 2025', { metrics: BILLED, filters: [['Invoice Date', 'gte', '2025-04-01']] }, { defs: INVOICE }),
  q('time', 'billing', 'billed ytd', { metrics: BILLED, filters: [['Invoice Date', 'between', '2025-01-01', '2025-06-01']] }, { defs: INVOICE }),
  q('time', 'billing', 'accounts that signed up in 2024', { metrics: [['Account ID', 'countDistinct']], filters: [['Signup Date', 'between', '2024-01-01', '2024-12-31']] }),
  q('time', 'billing', 'how many accounts cancelled in 2025', { metrics: [['Account ID', 'countDistinct']], filters: [['Cancel Date', 'between', '2025-01-01', '2025-12-31']] }, { alts: [{ intent: 'question', metrics: [['Account ID', 'countDistinct']], filters: [['Status', 'eq', 'Cancelled'], ['Cancel Date', 'between', '2025-01-01', '2025-12-31']] }] }),
  q('time', 'retail', 'sales last year', { metrics: RETAIL_SALES, filters: [['Order Date', 'between', '2023-01-01', '2023-12-31']], note: /latest date/i }),
  q('time', 'retail', 'sales in h1 2024', { metrics: RETAIL_SALES, filters: [['Order Date', 'between', '2024-01-01', '2024-06-30']] }),
  q('time', 'retail', 'sales in fy24', { metrics: RETAIL_SALES, filters: [['Order Date', 'between', '2023-04-01', '2024-03-31']] }, { fiscal: 4 }),
  q('time', 'retail', 'sales between march and june 2024', { metrics: RETAIL_SALES, filters: [['Order Date', 'between', '2024-03-01', '2024-06-30']] }),
  q('time', 'retail', 'sales in the last 90 days', { metrics: RETAIL_SALES, filters: [['Order Date', 'between', '2024-09-23', '2024-12-21']] }),
  q('time', 'logistics', 'freight cost last month', { metrics: [['Freight Cost', 'sum']], filters: [['Dispatch Date', 'between', '2024-11-01', '2024-11-30']], note: /latest date/i }),
  ask('time', 'billing', 'billed in business days only'),
  ask('time', 'billing', 'billed by hour in pacific time'),

  // ── metric meaning: rates, ratios, weighted averages, distinct things ──
  ask('metric', 'billing', 'churn rate', ['starting']),
  q('metric', 'billing', 'churn rate', { metrics: [['Churn rate']] }, { defs: { metrics: [{ name: 'Churn rate', table: 'Billing', numerator: { agg: 'countDistinct', column: 'Account ID', filters: [{ column: 'Status', op: 'eq', value: 'Cancelled' }] }, denominator: { agg: 'countDistinct', column: 'Account ID' }, percent: true }] } }),
  q('metric', 'billing', 'logo churn by segment', { metrics: [['Churn rate']], groupBy: [['Segment']] }, { defs: { metrics: [{ name: 'Churn rate', aliases: ['logo churn'], table: 'Billing', numerator: { agg: 'countDistinct', column: 'Account ID', filters: [{ column: 'Status', op: 'eq', value: 'Cancelled' }] }, denominator: { agg: 'countDistinct', column: 'Account ID' }, percent: true }] } }),
  ask('metric', 'billing', 'average billed per account'),
  q('metric', 'billing', 'weighted average csat by seats', { metrics: [['Weighted average CSAT by Seats']] }),
  q('metric', 'billing', 'csat weighted by seats for each segment', { metrics: [['Weighted average CSAT by Seats']], groupBy: [['Segment']] }),
  ask('metric', 'retail', 'margin', ['ratio of totals', 'average of']),
  ask('metric', 'retail', 'profit margin by region', ['ratio of totals', 'average of']),
  q('metric', 'retail', 'average order value', { metrics: [['Average order value']] }),
  q('metric', 'billing', 'how many accounts', { metrics: [['Account ID', 'countDistinct']] }),
  q('metric', 'billing', 'number of active accounts', { metrics: [['Account ID', 'countDistinct']], filters: [['Status', 'eq', 'Active']] }),
  ask('metric', 'billing', 'total mrr'),
  q('metric', 'billing', 'mrr in march 2025', { metrics: [['MRR', 'sum']], filters: [['Invoice Date', 'between', '2025-03-01', '2025-03-31']] }, { defs: INVOICE }),
  q('metric', 'billing', 'mrr by month', { metrics: [['MRR', 'sum']], groupBy: [['Invoice Date', 'month']] }, { defs: INVOICE }),
  ask('metric', 'billing', 'total mrr for 2024', undefined, { defs: INVOICE }),
  ask('metric', 'hr', 'attrition rate trend', ['starting']),

  // ── conversation: the next request keeps what still applies ──
  q('followup', 'billing', 'same chart for enterprise only', { chart: 'bar', metrics: BILLED, groupBy: [['Plan']], filters: [['Segment', 'eq', 'Enterprise']] }, { after: 'billed by plan as a bar chart' }),
  q('followup', 'billing', 'same but last quarter', { chart: 'bar', metrics: BILLED, groupBy: [['Plan']], filters: [['Invoice Date', 'between', '2025-04-01', '2025-06-30']] }, { after: 'billed by plan as a bar chart', defs: INVOICE }),
  q('followup', 'billing', 'what about by country instead', { metrics: BILLED, groupBy: [['Country']] }, { after: 'billed by segment' }),
  q('followup', 'billing', 'and in 2025?', { metrics: BILLED, filters: [['Invoice Date', 'between', '2025-01-01', '2025-12-31']] }, { after: 'total billed in 2024', defs: INVOICE }),
  q('followup', 'billing', 'only enterprise customers, last quarter', { metrics: BILLED, groupBy: [['Plan']], filters: [['Segment', 'eq', 'Enterprise'], ['Invoice Date', 'between', '2025-04-01', '2025-06-30']] }, { after: 'billed by plan', defs: INVOICE }),
  q('followup', 'billing', 'now exclude starter', { metrics: BILLED, groupBy: [['Plan']], filters: [['Segment', 'eq', 'Enterprise'], ['Plan', 'neq', 'Starter']] }, { after: 'billed by plan for enterprise' }),
  q('followup', 'billing', 'for all segments', { metrics: BILLED, groupBy: [['Plan']] }, { after: 'billed by plan for enterprise' }),
  q('followup', 'billing', 'as a pie', { chart: 'pie', metrics: BILLED, groupBy: [['Segment']] }, { after: 'billed by segment' }),
  q('followup', 'retail', 'and profit?', { metrics: [['Profit', 'sum']], groupBy: [['Region']] }, { after: 'sales by region' }),

  // ── business definitions decide what words and scores mean ──
  ask('definitions', 'billing', 'which segment has the worst csat'),
  q('definitions', 'billing', 'which segment has the worst csat', { metrics: [['CSAT', 'avg']], groupBy: [['Segment']], topN: 1, sort: 'asc' }, { defs: { tables: { Billing: { columns: { CSAT: { direction: 'higher' } } } } } }),
  q('definitions', 'billing', 'which plan has the best support hours', { metrics: [['Support Hours', 'avg']], groupBy: [['Plan']], topN: 1, sort: 'asc' }, { defs: { tables: { Billing: { columns: { 'Support Hours': { direction: 'lower', aggregation: 'avg' } } } } } }),
  q('definitions', 'billing', 'highest csat by plan', { metrics: [['CSAT', 'avg']], groupBy: [['Plan']], sort: 'desc', topN: 1 }),
  q('definitions', 'billing', 'total bookings by plan', { metrics: BILLED, groupBy: [['Plan']] }, { defs: { terms: [{ phrase: 'bookings', means: 'Billed' }] } }),
  ask('definitions', 'billing', 'total bookings by plan'),
  q('definitions', 'billing', 'arr', { metrics: [['ARR']] }, { defs: { metrics: [{ name: 'ARR', table: 'Billing', numerator: { agg: 'sum', column: 'MRR' }, multiplier: 12, timeBasis: 'Invoice Date' }] } }),
  ask('definitions', 'billing', 'total seats', undefined, { defs: { tables: { Billing: { columns: { Seats: { aggregation: 'last' } } } } } }),
  q('definitions', 'billing', 'billed last quarter', { metrics: BILLED, filters: [['Invoice Date', 'between', '2025-04-01', '2025-06-30']] }, { defs: INVOICE }),
  ask('definitions', 'billing', 'billed by signup quarter vs invoice quarter'),

  // ── which table: asked, never the largest one picked silently ──
  ask('table', 'pair', 'total amount', ['Online Orders', 'Store Orders']),
  ask('table', 'pair', 'how many orders', ['Online Orders', 'Store Orders']),
  q('table', 'pair', 'amount by store', { table: 'Store Orders', metrics: [['Amount', 'sum']], groupBy: [['Store']] }),
  q('table', 'pair', 'online orders amount by region', { table: 'Online Orders', metrics: [['Amount', 'sum']], groupBy: [['Region']] }),
  q('table', 'pair', 'amount by channel', { table: 'Online Orders', metrics: [['Amount', 'sum']], groupBy: [['Channel']] }),
  q('table', 'pair', 'total amount in store orders', { table: 'Store Orders', metrics: [['Amount', 'sum']] }),

  // ── words MeeBI cannot act on safely: say so, never force a familiar calculation ──
  ask('refuse', 'billing', 'billed adjusted for inflation'),
  ask('refuse', 'billing', 'seasonally adjusted billed'),
  ask('refuse', 'billing', 'billed per capita by country'),
  ask('refuse', 'billing', 'billed net of refunds'),
  ask('refuse', 'billing', 'billed for accounts similar to acme'),
  ask('refuse', 'retail', 'sales excluding outliers'),
  ask('refuse', 'retail', 'compound annual growth of sales'),
  ask('refuse', 'hr', 'salary normalised for cost of living'),

  // ── briefs given out of order run in dependency order ──
  { topic: 'order', data: 'billing', say: 'set Invoice Date to date. load Billing', expect: { intent: 'edit', order: ['load', 'types'] } },
  { topic: 'order', data: 'billing', say: 'make a bar chart of billed by plan; rename table to Invoices', expect: { intent: 'edit', order: ['rename', 'chart'], table: 'Invoices' } },
  { topic: 'order', data: 'billing', say: 'chart billed by month as a line. before that set Billed to decimal', expect: { intent: 'edit', order: ['types', 'chart'] } },
];
