// Held-out cases: written after the interpreter passed CASES, and run once before any further
// tuning, so their first score says how well the reading carries over to new wording and to a
// dataset (logistics) it was never tuned on. The first-run score is recorded in the PR.

import type { EvalCase, Expect } from './cases';
import type { DatasetName } from './datasets';

const q = (data: DatasetName, say: string, e: Omit<Extract<Expect, { intent: 'question' | 'chart' }>, 'intent'>, intent: 'question' | 'chart' = 'question'): EvalCase => ({ data, say, expect: { intent, ...e } });
const c = (data: DatasetName, say: string, chart: string, e: Omit<Extract<Expect, { intent: 'question' | 'chart' }>, 'intent' | 'chart'>): EvalCase => q(data, say, { ...e, chart }, 'chart');
const ed = (data: DatasetName, say: string, ...actions: Record<string, unknown>[]): EvalCase => ({ data, say, expect: { intent: 'edit', actions } });
const ask = (data: DatasetName, say: string, options?: string[]): EvalCase => ({ data, say, expect: { intent: 'ask', options } });

export const HELD_OUT: EvalCase[] = [
  // a dataset never seen while tuning
  q('logistics', 'total freight cost', { metrics: [['Freight Cost', 'sum']] }),
  q('logistics', 'how many shipments', { metrics: [['Shipment No', 'countDistinct']] }),
  q('logistics', 'avg delivery days by carrier', { metrics: [['Delivery Days', 'avg']], groupBy: [['Carrier']] }),
  q('logistics', 'freight spend per destination', { metrics: [['Freight Cost', 'sum']], groupBy: [['Destination']] }),
  q('logistics', 'how many shipments were late', { metrics: [['Shipment No', 'countDistinct']], filters: [['Late', 'eq', 'Yes']] }),
  q('logistics', 'late shipments by carrier', { metrics: [['Shipment No', 'countDistinct']], groupBy: [['Carrier']], filters: [['Late', 'eq', 'Yes']] }),
  q('logistics', 'which carrier is the slowest', { metrics: [['Delivery Days', 'avg']], groupBy: [['Carrier']], topN: 1, sort: 'desc' }),
  q('logistics', 'total weight shipped from chennai', { metrics: [['Weight Kg', 'sum']], filters: [['Origin', 'in', 'Chennai']] }),
  q('logistics', 'freight cost for DHL in 2024', { metrics: [['Freight Cost', 'sum']], filters: [['Carrier', 'in', 'DHL'], ['Dispatch Date', 'between']] }),
  q('logistics', 'top 2 clients by freight', { metrics: [['Freight Cost', 'sum']], groupBy: [['Client']], topN: 2, sort: 'desc' }),
  q('logistics', 'shipments heavier than 50 kg', { metrics: [['Shipment No', 'countDistinct']], filters: [['Weight Kg', 'gt', '50']] }),
  q('logistics', 'monthly freight', { metrics: [['Freight Cost', 'sum']], groupBy: [['Dispatch Date', 'month']] }),
  c('logistics', 'pie of shipments by origin', 'pie', { metrics: [['Shipment No', 'countDistinct']], groupBy: [['Origin']] }),
  c('logistics', 'bar chart freight by client', 'bar', { metrics: [['Freight Cost', 'sum']], groupBy: [['Client']] }),
  ed('logistics', 'rename table to Freight', { kind: 'rename', from: 'Shipments', to: 'Freight' }),
  ed('logistics', 'set dispatch date to date', { kind: 'types', columns: 'Dispatch Date', type: 'date' }),
  ed('logistics', 'make weight kg decimal', { kind: 'types', columns: 'Weight Kg', type: 'decimal' }),
  ed('logistics', 'remove client column', { kind: 'remove', columns: ['Client'] }),
  // new wording on the tuned datasets
  q('retail', 'gimme the total profit pls', { metrics: [['Profit', 'sum']] }),
  q('retail', 'what did each segment sell', { metrics: [['Sales', 'sum']], groupBy: [['Segment']] }),
  q('retail', 'profit split by ship mode', { metrics: [['Profit', 'sum']], groupBy: [['Ship Mode']] }),
  q('retail', 'avg qty per order', { metrics: [['Quantity', 'avg']], groupBy: [['Order ID']] }),
  q('retail', 'lowest profit category', { metrics: [['Profit', 'sum']], groupBy: [['Category']], topN: 1, sort: 'asc' }),
  q('retail', 'sales of chairs', { metrics: [['Sales', 'sum']], filters: [['Sub-Category', 'in', 'Chairs']] }),
  q('hr', 'avg age per dept', { metrics: [['Age', 'avg']], groupBy: [['Department']] }),
  q('hr', 'number of men', { metrics: [['Emp ID', 'countDistinct']], filters: [['Gender', 'in', 'Male']] }),
  q('hr', 'attrition by job role', { metrics: [['Emp ID', 'countDistinct']], groupBy: [['Job Role']], filters: [['Attrition', 'eq', 'Yes']] }),
  q('hr', 'who earns the most', { metrics: [['Monthly Income', 'avg']], groupBy: [['Name']], topN: 1, sort: 'desc' }),
  q('clinic', 'patients per doctor', { metrics: [['Patient ID', 'countDistinct']], groupBy: [['Doctor']] }),
  q('clinic', 'avg fee in delhi', { metrics: [['Fee', 'avg']], filters: [['City', 'in', 'Delhi']] }),
  q('saas', 'seats by region', { metrics: [['Seats', 'sum']], groupBy: [['Region']] }),
  q('saas', 'pro plan customers', { metrics: [['Customer ID', 'countDistinct']], filters: [['Plan', 'in', 'Pro']] }),
  c('saas', 'trend of gross profit', 'line', { metrics: [['Gross Profit', 'sum']], groupBy: [['Period Date', 'month']] }),
  ed('saas', 'set percentages to percent', { kind: 'types', columns: 'Discount %', type: 'percent' }),
  ask('logistics', 'show the date breakdown'),
  ask('saas', 'revenue trend', ['List Revenue', 'Net Revenue']),
];
