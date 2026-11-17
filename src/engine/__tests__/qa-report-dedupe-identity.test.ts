// QA release blocker: Auto-build's report de-duplication treated "Actuals by Region" and "Budget by
// Region" as one chart because both sum a column called Amount (in different tables). A chart is
// now known by the table its number comes from and the table its grouping comes from.

import { describe, it, expect } from 'vitest';
import { ReportMemory, dedupePage, visualMeaning } from '../reportDedupe';
import type { Visual, FieldRef } from '../types';

let n = 0;
const vis = (type: Visual['type'], category: FieldRef[], values: FieldRef[], title?: string): Visual => ({ id: `v${++n}`, type, title, category, values, filters: [], format: {}, layout: { x: 0, y: 0, w: 6, h: 6 } });
const M: Record<string, { name: string; formula: string }> = {
  act: { name: 'Total Amount', formula: 'SUM(Actuals[Amount])' },
  bud: { name: 'Total Amount 2', formula: 'SUM(Budget[Amount])' },
  act2: { name: 'Actual Amount', formula: "SUM('Actuals'[Amount])" },
};
const lookup = (id: string) => M[id];
const region = (table: string): FieldRef => ({ table, column: 'Region' });

describe('Auto-build keeps distinct charts that share column names (QA P1)', () => {
  it('Actuals by Region and Budget by Region (columns, both named Amount) both survive', () => {
    const actuals = vis('bar', [region('regions')], [{ table: 'actuals', column: 'Amount', agg: 'sum' }], 'Actuals by Region');
    const budget = vis('bar', [region('regions')], [{ table: 'budget', column: 'Amount', agg: 'sum' }], 'Budget by Region');
    const out = dedupePage([actuals, budget], new ReportMemory(lookup));
    expect(out.visuals.map(v => v.title)).toEqual(['Actuals by Region', 'Budget by Region']);
    expect(out.repeats).toEqual([]);
  });

  it('the same holds for measures that read Amount from different tables', () => {
    const out = dedupePage([vis('bar', [region('regions')], [{ measure: 'act' }]), vis('column', [region('regions')], [{ measure: 'bud' }])], new ReportMemory(lookup));
    expect(out.visuals).toHaveLength(2);
    // ... and across pages
    const mem = new ReportMemory(lookup);
    dedupePage([vis('bar', [region('regions')], [{ measure: 'act' }])], mem);
    expect(dedupePage([vis('bar', [region('regions')], [{ measure: 'bud' }])], mem).visuals).toHaveLength(1);
  });

  it('billing region and shipping region stay distinct', () => {
    const amt: FieldRef = { table: 'orders', column: 'Amount', agg: 'sum' };
    const billing = vis('bar', [region('billing_address')], [amt], 'Sales by billing region');
    const shipping = vis('bar', [region('shipping_address')], [amt], 'Sales by shipping region');
    expect(visualMeaning(billing, lookup)?.key).not.toBe(visualMeaning(shipping, lookup)?.key);
    const out = dedupePage([billing, shipping], new ReportMemory(lookup));
    expect(out.visuals.map(v => v.title)).toEqual(['Sales by billing region', 'Sales by shipping region']);
  });

  it('a genuine duplicate is still removed (same table and number, another chart type or measure name)', () => {
    const a = vis('bar', [region('regions')], [{ measure: 'act' }], 'Actuals by Region');
    const b = vis('funnel', [region('regions')], [{ measure: 'act2' }], 'Actual Amount by Region');
    const c = vis('column', [region('regions')], [{ table: 'actuals', column: 'Amount', agg: 'sum' }], 'Amount by Region');
    const out = dedupePage([a, b], new ReportMemory(lookup));
    expect(out.visuals.map(v => v.title)).toEqual(['Actuals by Region']);
    expect(out.repeats.map(v => v.title)).toEqual(['Actual Amount by Region']);
    // two plain column charts of the same column on the same table are one chart
    const d = { ...c, id: 'c-again', type: 'line' as const };
    expect(dedupePage([c, d], new ReportMemory(lookup)).visuals).toHaveLength(1);
  });
});

describe('a column chart and a measure chart of the same table and column are one chart', () => {
  it('compares the column\'s table by name with the table the formula reads', () => {
    const names = (id: string) => ({ tb_act: 'Actuals', tb_bud: 'Budget' } as Record<string, string>)[id];
    const mem = new ReportMemory(lookup, names);
    const col = vis('bar', [region('tb_reg')], [{ table: 'tb_act', column: 'Amount', agg: 'sum' }]);
    const meas = vis('column', [region('tb_reg')], [{ measure: 'act' }]);
    const bud = vis('column', [region('tb_reg')], [{ measure: 'bud' }]);
    expect(dedupePage([col, meas, bud], mem).visuals.map(v => v.id)).toEqual([col.id, bud.id]);
  });
});

describe('Auto-build keeps Top 3, Bottom 3 and All Regions (QA retest)', () => {
  const amt: FieldRef = { table: 'orders', column: 'Amount', agg: 'sum' };
  it('differ by ranking direction, limit and sort field', () => {
    const top = { ...vis('bar', [region('regions')], [amt], 'Top 3 Regions'), topN: 3, sort: { by: 'value' as const, dir: 'desc' as const } };
    const bottom = { ...vis('bar', [region('regions')], [amt], 'Bottom 3 Regions'), topN: 3, sort: { by: 'value' as const, dir: 'asc' as const } };
    const all = vis('bar', [region('regions')], [amt], 'All Regions');
    const out = dedupePage([top, bottom, all], new ReportMemory(lookup));
    expect(out.visuals.map(v => v.title)).toEqual(['Top 3 Regions', 'Bottom 3 Regions', 'All Regions']);
    expect(out.repeats).toEqual([]);
  });
  it('a genuine duplicate of Top 3 (another chart type, same ranking) is still removed', () => {
    const top = { ...vis('bar', [region('regions')], [amt], 'Top 3 Regions'), topN: 3, sort: { by: 'value' as const, dir: 'desc' as const } };
    const again = { ...vis('funnel', [region('regions')], [amt], 'Top 3 Regions again'), topN: 3, sort: { by: 'value' as const, dir: 'desc' as const } };
    const out = dedupePage([top, again], new ReportMemory(lookup));
    expect(out.visuals.map(v => v.title)).toEqual(['Top 3 Regions']);
  });
});
