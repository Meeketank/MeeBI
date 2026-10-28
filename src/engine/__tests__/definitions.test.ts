import { describe, expect, it } from 'vitest';
import { openSemantic } from '../interpret/eval/semanticData';
import { saveMetric, metricDax, applyTerms, describeMetric, setColumnDefinition, columnDefinition, removeMetric } from '../definitions';
import { useStore } from '../../store/store';
import { runQuery } from '../query';

describe('business definitions', () => {
  it('turns a metric definition into a measure every tool computes the same way', () => {
    openSemantic('billing');
    const def = { name: 'Churn rate', table: 'Billing', numerator: { agg: 'countDistinct' as const, column: 'Account ID', filters: [{ column: 'Status', op: 'eq' as const, value: 'Cancelled' }] }, denominator: { agg: 'countDistinct' as const, column: 'Account ID' }, percent: true };
    expect(metricDax(def)).toBe(`DIVIDE(CALCULATE(DISTINCTCOUNT('Billing'[Account ID]), 'Billing'[Status] = "Cancelled"), DISTINCTCOUNT('Billing'[Account ID]))`);
    expect(describeMetric(def)).toMatch(/number of different Account ID where Status is Cancelled divided by the number of different Account ID/);
    useStore.getState().openWorkbook(saveMetric(useStore.getState().wb, def));
    const { model, wb } = useStore.getState();
    const m = wb.measures.find(x => x.name === 'Churn rate')!;
    const r = runQuery(model, { category: [], values: [{ measure: m.id }], filters: [] });
    expect(r.totals[0]).toBeCloseTo(3 / 8, 6);
    // by segment: Enterprise has 1 of 3 cancelled
    const t = wb.tables[0];
    const by = runQuery(model, { category: [{ table: t.id, column: 'Segment' }], values: [{ measure: m.id }], filters: [] });
    expect(by.rows.find(x => x.keys[0].label === 'Enterprise')!.values[0]).toBeCloseTo(1 / 3, 6);
    // removing the definition removes the measure it made
    expect(removeMetric(wb, 'Churn rate').measures.some(x => x.name === 'Churn rate')).toBe(false);
  });

  it('never overwrites a measure a person wrote', () => {
    openSemantic('billing');
    const wb = useStore.getState().wb;
    const mine = { ...wb, measures: [{ id: 'm1', name: 'ARR', tableId: wb.tables[0].id, formula: 'SUM(Billing[MRR])*12' }] };
    expect(() => saveMetric(mine, { name: 'ARR', table: 'Billing', numerator: { agg: 'sum', column: 'MRR' }, multiplier: 12 })).toThrow(/already a measure/);
  });

  it('reads the workbook vocabulary as whole words, longest first', () => {
    const r = applyTerms('Net sales and sales by region', [{ phrase: 'sales', means: 'Revenue' }, { phrase: 'net sales', means: 'Net Revenue' }]);
    expect(r.text).toBe('Net Revenue and Revenue by region');
    expect(applyTerms('wholesale', [{ phrase: 'sale', means: 'X' }]).text).toBe('wholesale');
  });

  it('merges column definitions and removes cleared fields', () => {
    openSemantic('billing');
    let wb = setColumnDefinition(useStore.getState().wb, 'Billing', 'CSAT', { direction: 'higher', unit: 'score' });
    wb = setColumnDefinition(wb, 'billing', 'csat', { unit: undefined });
    expect(columnDefinition(wb, 'Billing', 'CSAT')).toEqual({ direction: 'higher' });
  });
});
