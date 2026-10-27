import { describe, expect, it } from 'vitest';
import { resolveName, type NamedObject } from '../resolveNames';

// Shared resolution contract: a question, chart, or edit must never use list order
// to resolve the same phrase. Weak suggestions require a user choice.
const cases: { phrase: string; objects: NamedObject[]; expected?: string }[] = [
  { phrase: 'net revenue', objects: [{ name: 'net_revenue', kind: 'column' }], expected: 'net_revenue' },
  { phrase: 'OrderDate', objects: [{ name: 'Order Date', kind: 'column' }], expected: 'Order Date' },
  { phrase: 'Subscriptions', objects: [{ name: 'SaaS', aliases: ['Subscriptions'], kind: 'table' }], expected: 'SaaS' },
  { phrase: 'Revenue', objects: [{ name: 'Revenue', table: 'Sales', kind: 'column' }, { name: 'Revenue', table: 'Forecast', kind: 'column' }] },
  { phrase: 'Churn Rate', objects: [{ name: 'Churn Date', kind: 'column' }] },
  { phrase: 'Support Cost', objects: [{ name: 'Support Tickets', kind: 'column' }, { name: 'Service Cost', kind: 'column' }] },
];
describe('shared name resolution evaluation set', () => {
  for (const scenario of cases) {
    for (const order of [scenario.objects, [...scenario.objects].reverse()]) {
      it(scenario.phrase + ' is independent of candidate order', () => {
        const result = resolveName(scenario.phrase, order);
        expect(result.match?.name).toBe(scenario.expected);
      });
    }
  }
});
