import { describe, it, expect } from 'vitest';
import { useStore } from '../../store/store';
import { ecommerceWorkbook } from './fixtures/ecommerce';
import { relationshipsToAdd } from '../autoRelate';
import { readWorkbook, planPilotPages, buildPilotPage } from '../autopilotPlan';
import { measureMeaning, visualMeaning, ReportMemory, dedupePage } from '../reportDedupe';
import { applyPlansGently } from '../../ui/report/Recommend';
import type { Visual, FieldRef } from '../types';

const vis = (type: Visual['type'], category: FieldRef[], values: FieldRef[], extra: Partial<Visual> = {}): Visual => ({ id: Math.random().toString(36), type, category, values, filters: [], format: {}, layout: { x: 0, y: 0, w: 6, h: 6 }, ...extra });
const M: Record<string, { name: string; formula: string }> = {
  g1: { name: 'Total Gross_Item_Value_INR', formula: "SUM(Orders[Gross_Item_Value_INR])" },
  // the same sum over the same table, under another name: one number
  g2: { name: 'Total Gross_Item_Value_INR 2', formula: "SUM('Orders'[Gross_Item_Value_INR])" },
  n1: { name: 'Total Net_Item_Value_INR', formula: 'SUM(Orders[Net_Item_Value_INR])' },
  o1: { name: 'Orders', formula: 'COUNTROWS(Orders)' },
};
const lookup = (id: string) => M[id];
const region: FieldRef = { table: 'orders', column: 'Region' };

describe('the report knows what a chart means, not how it is drawn', () => {
  it('reads the number a measure gives from its formula', () => {
    expect(measureMeaning(M.g1)).toBe(measureMeaning(M.g2));
    expect(measureMeaning(M.g1)).not.toBe(measureMeaning(M.n1));
    expect(measureMeaning(M.o1)).toBe('rows orders');
  });

  it('a bar, a funnel and a donut of one number by one field are one chart', () => {
    const bar = visualMeaning(vis('bar', [region], [{ measure: 'g1' }]), lookup);
    const funnel = visualMeaning(vis('funnel', [region], [{ measure: 'g2' }], { sort: { by: 'value', dir: 'desc' } }), lookup);
    const donut = visualMeaning(vis('donut', [{ table: 'orders', column: 'region' }], [{ measure: 'g1' }]), lookup);
    expect(bar?.key).toBe(funnel?.key);
    expect(bar?.key).toBe(donut?.key);
    // another number, or another split, is another chart
    expect(visualMeaning(vis('waterfall', [region], [{ measure: 'n1' }]), lookup)?.key).not.toBe(bar?.key);
    expect(visualMeaning(vis('bar', [{ table: 'orders', column: 'State' }], [{ measure: 'g1' }]), lookup)?.key).not.toBe(bar?.key);
    // a decomposition tree answers another question than a bar of the same fields
    expect(visualMeaning(vis('decomposition', [region], [{ measure: 'g1' }]), lookup)?.key).not.toBe(bar?.key);
    // text is never a repeat
    expect(visualMeaning(vis('narrative', [], []), lookup)).toBeNull();
  });

  it('takes repeats off a page and off later pages, keeps cards per page, and fills freed places from spares', () => {
    const mem = new ReportMemory(lookup);
    const card = vis('card', [], [{ measure: 'g1' }]);
    const p1 = dedupePage([card, { ...card, id: 'c2' }, vis('bar', [region], [{ measure: 'g1' }]), vis('funnel', [region], [{ measure: 'g1' }])], mem);
    expect(p1.visuals.map(v => v.type)).toEqual(['card', 'bar']);
    expect(p1.repeats).toHaveLength(2);
    const spare = vis('bar', [{ table: 'orders', column: 'City_Tier' }], [{ measure: 'g1' }]);
    const p2 = dedupePage([{ ...card, id: 'c3' }, vis('donut', [region], [{ measure: 'g2' }])], mem, [vis('pie', [region], [{ measure: 'g1' }]), spare]);
    // the card may head another page; the donut repeats page 1's bar and the spare pie would too
    expect(p2.visuals.map(v => v.id)).toEqual(['c3', spare.id]);
    expect(p2.addsSomething).toBe(true);
    const p3 = dedupePage([{ ...card, id: 'c4' }, vis('column', [region], [{ measure: 'g1' }])], mem);
    expect(p3.addsSomething).toBe(false);
  });
});

describe('Autopilot on the e-commerce workbook (the report sent in) repeats no chart', () => {
  it('builds pages where every chart and table is shown once in the whole report', async () => {
    const st = useStore.getState();
    st.openWorkbook(ecommerceWorkbook({ orders: 1500 }));
    for (const r of relationshipsToAdd(useStore.getState().model)) useStore.getState().addRelationship(r);
    const s = useStore.getState();
    const { pages } = planPilotPages(readWorkbook(s.wb, s.model));
    const plans = pages.map(p => buildPilotPage(s.wb, s.model, p)).filter((p): p is NonNullable<typeof p> => !!p && p.visuals.length > 0);
    const made = await applyPlansGently(plans, async () => {});
    expect(made.length).toBeGreaterThanOrEqual(4);
    const wb = useStore.getState().wb;
    const rep = wb.reports.find(r => r.pages.some(p => p.id === made[0].id))!;
    const byId = new Map(wb.measures.map(m => [m.id, m]));
    const seen = new Map<string, string>();
    for (const page of rep.pages.filter(p => made.some(m => m.id === p.id))) {
      const onPage = new Set<string>();
      for (const v of page.visuals) {
        const m = visualMeaning(v, id => byId.get(id));
        if (!m) continue;
        expect(onPage.has(m.key), `${page.name}: "${v.title}" twice on the page`).toBe(false);
        onPage.add(m.key);
        if (m.scope !== 'report') continue;
        expect(seen.get(m.key), `"${v.title}" on ${page.name} repeats ${seen.get(m.key)}`).toBeUndefined();
        seen.set(m.key, page.name);
      }
      // every page still has charts, not only headline cards
      expect(page.visuals.some(v => !['card', 'slicer', 'narrative', 'text'].includes(v.type)), page.name).toBe(true);
    }
    // the regional page keeps its funnel by Region, now of another number of the same table
    const regional = rep.pages.find(p => /Regional/.test(p.name))!;
    expect(regional.visuals.some(v => v.type === 'funnel' && /Region/.test(v.category[0]?.column ?? ''))).toBe(true);
    // a changed chart's title names its new number, and only the number ("Tracking_Events: Events…" keeps its table)
    for (const p of rep.pages) for (const v of p.visuals) expect(v.title ?? '', p.name).not.toMatch(/_Total |Tracking_Total/);
    // every measure the dashboards made is used by a visual or another measure
    const used = new Set(rep.pages.flatMap(p => p.visuals.flatMap(v => [...v.values, ...(v.secondary ?? []), ...v.category, ...(v.size ? [v.size] : [])].map(f => f.measure))));
    const text = wb.measures.map(m => m.formula.toLowerCase()).join('\n');
    for (const m of wb.measures) expect(used.has(m.id) || text.includes(`[${m.name.toLowerCase()}]`), m.name).toBe(true);
  }, 60_000);
});
