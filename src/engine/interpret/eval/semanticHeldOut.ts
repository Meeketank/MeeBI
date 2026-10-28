// The second semantic set, held out: written after the code passed semantic.ts, on a support-tickets
// workbook nothing was tuned on, with new wording for every topic. It was run once before any
// change made for it; that first score is kept below and in the pull request. Later fixes may make
// it pass, but the first score is the honest measure of how the reading carries over.
//
// First run: 41 correct, 0 clarified, 2 wrong of 43. The two wrong ones:
//   "tickets with no csat" read "no" as Reopened = No (should be: CSAT is blank)
//   "reopen rate" counted reopened tickets instead of asking for (or working out) a rate

import type { SemanticCase, SemanticExpect } from './semantic';

type QE = Omit<Extract<SemanticExpect, { intent: 'question' | 'chart' }>, 'intent'>;
const q = (topic: SemanticCase['topic'], data: SemanticCase['data'], say: string, e: QE, more: Partial<SemanticCase> = {}): SemanticCase => ({ topic, data, say, expect: { intent: e.chart ? 'chart' : 'question', ...e }, ...more });
const ask = (topic: SemanticCase['topic'], data: SemanticCase['data'], say: string, options?: string[], more: Partial<SemanticCase> = {}): SemanticCase => ({ topic, data, say, expect: { intent: 'ask', options }, ...more });

const TICKETS: [string, string?][] = [['Ticket ID', 'countDistinct']];
const COST: [string, string?][] = [['Cost', 'sum']];

export const SEMANTIC_HELD_OUT: SemanticCase[] = [
  q('negation', 'tickets', 'tickets except urgent ones', { metrics: TICKETS, filters: [['Priority', 'neq', 'Urgent']] }),
  q('negation', 'tickets', 'average resolution hours, not counting the tech team', { metrics: [['Resolution Hours', 'avg']], filters: [['Team', 'neq', 'Tech']] }),
  q('negation', 'tickets', 'cost outside emea', { metrics: COST, filters: [['Region', 'neq', 'EMEA']] }),
  q('negation', 'tickets', 'tickets that were not reopened', { metrics: TICKETS, filters: [['Reopened', 'neq', 'Yes']] }, { alts: [{ intent: 'question', metrics: TICKETS, filters: [['Reopened', 'eq', 'No']] }] }),
  q('negation', 'tickets', 'csat by channel without phone', { metrics: [['CSAT', 'avg']], groupBy: [['Channel']], filters: [['Channel', 'neq', 'Phone']] }),
  q('negation', 'tickets', 'tickets with no csat', { metrics: TICKETS, filters: [['CSAT', 'blank']] }),
  q('negation', 'clinic', 'fees excluding cardiology', { metrics: [['Fee', 'sum']], filters: [['Specialty', 'neq', 'Cardiology']] }),

  q('time', 'tickets', 'tickets opened last month', { metrics: TICKETS, filters: [['Opened Date', 'between', '2025-07-01', '2025-07-31']], note: /latest date/i }),
  q('time', 'tickets', 'cost in q2 2025', { metrics: COST, filters: [['Opened Date', 'between', '2025-04-01', '2025-06-30']] }),
  q('time', 'tickets', 'tickets closed in 2025', { metrics: TICKETS, filters: [['Closed Date', 'between', '2025-01-01', '2025-12-31']] }),
  q('time', 'tickets', 'cost for the last 2 quarters', { metrics: COST, filters: [['Opened Date', 'between', '2025-01-01', '2025-06-30']] }),
  q('time', 'tickets', 'cost this year', { metrics: COST, filters: [['Opened Date', 'between', '2025-01-01', '2025-12-31']] }),
  q('time', 'tickets', 'tickets in fy2025', { metrics: TICKETS, filters: [['Opened Date', 'between', '2024-04-01', '2025-03-31']] }, { fiscal: 4 }),
  q('time', 'tickets', 'monthly cost since march 2025', { metrics: COST, groupBy: [['Opened Date', 'month']], filters: [['Opened Date', 'gte', '2025-03-01']] }),
  q('time', 'tickets', 'tickets in the last 30 days', { metrics: TICKETS, filters: [['Opened Date', 'between', '2025-07-20', '2025-08-18']] }),
  ask('time', 'tickets', 'cost by week in central european time'),

  ask('metric', 'tickets', 'escalation rate'),
  ask('metric', 'tickets', 'reopen rate'),
  q('metric', 'tickets', 'weighted average csat by resolution hours', { metrics: [['Weighted average CSAT by Resolution Hours']] }),
  q('metric', 'tickets', 'average cost per agent', { metrics: [['Cost', 'avg']], groupBy: [['Agent']] }),
  ask('metric', 'tickets', 'customer churn rate', ['starting']),
  ask('metric', 'tickets', 'gross margin'),
  q('metric', 'tickets', 'how many customers', { metrics: [['Customer', 'countDistinct']] }),
  q('metric', 'tickets', 'number of tickets', { metrics: TICKETS }),

  ask('definitions', 'tickets', 'which team has the worst csat'),
  q('definitions', 'tickets', 'which team has the worst csat', { metrics: [['CSAT', 'avg']], groupBy: [['Team']], topN: 1, sort: 'asc' }, { defs: { tables: { Tickets: { columns: { CSAT: { direction: 'higher' } } } } } }),
  ask('definitions', 'tickets', 'which agent is best on resolution hours'),
  q('definitions', 'tickets', 'best channel by cost', { metrics: COST, groupBy: [['Channel']], topN: 1, sort: 'asc' }),
  q('definitions', 'tickets', 'total spend by team', { metrics: COST, groupBy: [['Team']] }, { defs: { terms: [{ phrase: 'spend', means: 'Cost' }] } }),
  q('definitions', 'tickets', 'bounce back rate by team', { metrics: [['Reopen rate']], groupBy: [['Team']] }, { defs: { metrics: [{ name: 'Reopen rate', aliases: ['bounce back rate'], table: 'Tickets', numerator: { agg: 'countDistinct', column: 'Ticket ID', filters: [{ column: 'Reopened', op: 'eq', value: 'Yes' }] }, denominator: { agg: 'countDistinct', column: 'Ticket ID' }, percent: true }] } }),
  q('definitions', 'tickets', 'cost in 2025', { metrics: COST, filters: [['Closed Date', 'between', '2025-01-01', '2025-12-31']] }, { defs: { tables: { Tickets: { reportingDate: 'Closed Date' } } } }),

  q('followup', 'tickets', 'just high priority', { chart: 'bar', metrics: COST, groupBy: [['Team']], filters: [['Priority', 'eq', 'High']] }, { after: 'cost by team as a bar chart' }),
  q('followup', 'tickets', 'and by region instead', { metrics: TICKETS, groupBy: [['Region']] }, { after: 'tickets by channel' }),
  q('followup', 'tickets', 'and q2?', { metrics: COST, filters: [['Opened Date', 'between', '2025-04-01', '2025-06-30']] }, { after: 'cost in q1 2025' }),
  q('followup', 'tickets', 'excluding apac', { metrics: [['CSAT', 'avg']], groupBy: [['Agent']], filters: [['Region', 'neq', 'APAC']] }, { after: 'average csat by agent' }),
  q('followup', 'tickets', 'all priorities', { metrics: COST, groupBy: [['Region']] }, { after: 'cost by region for urgent tickets' }),

  ask('table', 'pair', 'average amount', ['Online Orders', 'Store Orders']),
  q('table', 'pair', 'amount by channel for app orders', { table: 'Online Orders', metrics: [['Amount', 'sum']], groupBy: [['Channel']], filters: [['Channel', 'eq', 'App']] }),
  q('table', 'pair', 'store orders by region', { table: 'Store Orders', metrics: [['Order ID', 'countDistinct']], groupBy: [['Region']] }),

  ask('refuse', 'tickets', 'cost in real terms'),
  ask('refuse', 'tickets', 'tickets per capita'),
  ask('refuse', 'tickets', 'cost excluding the outliers'),

  { topic: 'order', data: 'tickets', say: 'chart cost by team; first remove the Customer column', expect: { intent: 'edit', order: ['remove', 'chart'] } },
];
