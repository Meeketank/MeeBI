import { describe, it, expect } from 'vitest';
import { sampleWorkbook } from '../../io/sample';
import { CalcEngine } from '../calc';
import { Model } from '../model';
import { runQuery, resolveTopNFilters, isActiveFilter, distinctValues, runPivot } from '../query';
import type { FieldRef, Report, ReportPage, Visual, VisualFilter } from '../types';
import { effectiveFilters } from '../../ui/report/visualData';
import { visualDaxQuery, timeQuery, sortPerf, perfReport, totalMs, type PerfEntry } from '../perfAnalyzer';
import { autoMobileLayout, mobileSlots, placeVisual, moveVisual, removeFromMobile, resizeMobile, resetMobile, unplacedVisuals, defaultMobileHeight, isPhoneWidth, MOBILE_MAX_H, phoneRows } from '../mobileLayout';

const wb = sampleWorkbook();
const model = new Model(wb, new CalcEngine(wb));
const [S, C, P] = wb.tables;
const col = (table: string, column: string, extra: Partial<FieldRef> = {}): FieldRef => ({ table, column, ...extra });
const revenue = col(S.id, 'Revenue', { agg: 'sum' });
const region = col(C.id, 'Region');
const vis = (v: Partial<Visual> & Pick<Visual, 'type'>): Visual => ({ id: Math.random().toString(36).slice(2), category: [], values: [], filters: [], format: {}, layout: { x: 0, y: 0, w: 4, h: 4 }, ...v });
const page = (visuals: Visual[], filters: VisualFilter[] = []): ReportPage => ({ id: 'p1', name: 'Page 1', visuals, filters });

describe('report filters pane', () => {
  const byRegion = () => runQuery(model, { category: [region], values: [revenue], filters: [], sort: { by: 'value', dir: 'desc' } }).rows;

  it('keeps the top N values of a field ranked by another field', () => {
    const all = byRegion();
    expect(all.length).toBeGreaterThan(2);
    const [f] = resolveTopNFilters(model, [{ field: region, topN: { n: 2, by: revenue } }]);
    expect(f.values).toEqual(all.slice(0, 2).map(r => r.keys[0].key));
    expect(f.topN).toBeUndefined();
    const [b] = resolveTopNFilters(model, [{ field: region, topN: { n: 1, by: revenue, bottom: true } }]);
    expect(b.values).toEqual([all[all.length - 1].keys[0].key]);
  });

  it('ranks by a measure and under the other filters', () => {
    const totalRevenue: FieldRef = { measure: wb.measures.find(m => m.name === 'Total Revenue')!.id };
    const [m] = resolveTopNFilters(model, [{ field: region, topN: { n: 2, by: totalRevenue } }]);
    expect(m.values).toEqual(byRegion().slice(0, 2).map(r => r.keys[0].key));
    // with a page filter that keeps one product category, the top region is worked out within it
    const cat = col(P.id, 'Category');
    const one = distinctValues(model, cat)[0].key;
    const within = runQuery(model, { category: [region], values: [revenue], filters: [{ field: cat, values: [one] }], sort: { by: 'value', dir: 'desc' } }).rows[0].keys[0].key;
    const res = resolveTopNFilters(model, [{ field: cat, values: [one] }, { field: region, topN: { n: 1, by: revenue } }]);
    expect(res[1].values).toEqual([within]);
  });

  it('applies Top N in visual queries, pivots and filter pickers', () => {
    const top2: VisualFilter = { field: region, topN: { n: 2, by: revenue } };
    const res = runQuery(model, { category: [region], values: [revenue], filters: [top2] });
    expect(res.rows).toHaveLength(2);
    expect(distinctValues(model, region, [top2])).toHaveLength(2);
    const pv = runPivot(model, { id: 'pv', name: 'p', tableId: S.id, rows: [region], cols: [], values: [revenue], filters: [top2], showRowTotals: true, showColTotals: true, showSubtotals: false });
    expect(pv.rows.filter(r => r.kind === 'item')).toHaveLength(2);
  });

  it('counts a Top N filter as active only when it is complete', () => {
    expect(isActiveFilter({ field: region })).toBe(false);
    expect(isActiveFilter({ field: region, topN: { n: 3, by: revenue } })).toBe(true);
    expect(isActiveFilter({ field: region, topN: { n: 0, by: revenue } })).toBe(false);
    expect(isActiveFilter({ field: region, op: 'eq', value: 'East' })).toBe(true);
  });

  it('applies filters on all pages, on this page and on this visual', () => {
    const regions = distinctValues(model, region).map(k => k.key);
    const consumer = distinctValues(model, col(C.id, 'Segment'))[0].key;
    const v = vis({ type: 'column', category: [region], values: [revenue], filters: [{ field: col(C.id, 'Segment'), values: [consumer] }] });
    const p = page([v], [{ field: region, values: regions.slice(0, 2) }]);
    const report: Report = { id: 'r', name: 'R', pages: [p, page([])], filters: [{ field: col(P.id, 'Category'), op: 'notBlank' }, { field: region }] };
    const f = effectiveFilters(p, v, undefined, undefined, report);
    expect(f.map(x => x.field.column)).toEqual(['Category', 'Region', 'Segment']);   // the empty report filter is left out
    const rows = runQuery(model, { category: [region], values: [revenue], filters: f }).rows;
    expect(rows.length).toBeGreaterThan(0);
    expect(rows.every(r => regions.slice(0, 2).includes(r.keys[0].key))).toBe(true);
    // a report filter reaches a page that has no filters of its own
    const other = page([v]);
    const top1 = { ...report, filters: [{ field: region, topN: { n: 1, by: revenue } }] };
    const res = runQuery(model, { category: [region], values: [revenue], filters: effectiveFilters(other, { ...v, filters: [] }, undefined, undefined, top1) });
    expect(res.rows).toHaveLength(1);
  });
});

describe('performance analyzer', () => {
  it('writes a visual query as DAX', () => {
    const totalRevenue: FieldRef = { measure: wb.measures.find(m => m.name === 'Total Revenue')!.id };
    const dax = visualDaxQuery(model, {
      category: [region], values: [totalRevenue, col(S.id, 'Units', { agg: 'avg' })],
      filters: [{ field: col(P.id, 'Category'), values: [distinctValues(model, col(P.id, 'Category'))[0].key] }, { field: col(S.id, 'Units'), op: 'gt', value: '2' }, { field: col(C.id, 'Customer'), op: 'contains', value: 'Tra"ders' }],
      sort: { by: 'value', dir: 'desc' }, topN: 5,
    }, 'Revenue by region');
    expect(dax).toContain('// DAX query for "Revenue by region"');
    expect(dax).toContain(`VAR __Filter1 = TREATAS({"${distinctValues(model, col(P.id, 'Category'))[0].label}"}, Products[Category])`);
    expect(dax).toContain('VAR __Filter2 = FILTER(ALL(Sales[Units]), Sales[Units] > 2)');
    expect(dax).toContain('CONTAINSSTRING(Customers[Customer], "Tra""ders")');
    expect(dax).toMatch(/EVALUATE\n {2}TOPN\(\n {4}5,/);
    expect(dax).toContain('Customers[Region]');
    expect(dax).toContain('"Total Revenue", [Total Revenue]');
    expect(dax).toContain('AVERAGE(Sales[Units])');
    expect(dax).toContain('ORDER BY [Total Revenue] DESC');
  });

  it('writes a card query as one row, filtered', () => {
    const dax = visualDaxQuery(model, { category: [], values: [revenue], filters: [{ field: region, values: ['seast'] }, { field: col(S.id, 'Date', { dateLevel: 'year' }), values: ['y2024'] }] });
    expect(dax).toContain('TREATAS({"East"}, Customers[Region])');
    expect(dax).toContain('FILTER(ALL(Sales[Date]), YEAR(Sales[Date]) IN {2024})');
    expect(dax).toContain('CALCULATETABLE(ROW("Sum of Revenue", SUM(Sales[Revenue])), __Filter1, __Filter2)');
  });

  it('times the query without the cache', () => {
    let t = 0;
    const clock = () => (t += 7);
    const out = timeQuery(model, { category: [region], values: [revenue], filters: [] }, clock);
    expect(out.ms).toBe(7);
    expect(out.rows).toBeGreaterThan(0);
  });

  it('lists the slowest visuals first and exports them', () => {
    const e = (title: string, q: number | null, r: number | null): PerfEntry => ({ visualId: title, title, type: 'Bar chart', queryMs: q, renderMs: r, query: '', at: 0 });
    const list = [e('A', 5, 5), e('B', 40, 2), e('C', null, 30)];
    expect(sortPerf(list).map(x => x.title)).toEqual(['B', 'C', 'A']);
    expect(sortPerf(list, 'render').map(x => x.title)).toEqual(['C', 'A', 'B']);
    expect(totalMs(list[2])).toBe(30);
    expect(perfReport(list).split('\n')[0]).toBe('B (Bar chart)\tQuery 40 ms\tVisual display 2 ms\tTotal 42 ms');
    expect(perfReport(list)).toContain('Query -');
  });
});

describe('mobile layout', () => {
  const a = vis({ type: 'card', layout: { x: 6, y: 0, w: 3, h: 3 } });
  const b = vis({ type: 'column', layout: { x: 0, y: 0, w: 6, h: 8 } });
  const c = vis({ type: 'table', layout: { x: 0, y: 8, w: 12, h: 6 } });
  const p = page([a, b, c]);

  it('starts with every visual in reading order', () => {
    expect(autoMobileLayout(p).map(s => s.visualId)).toEqual([b.id, a.id, c.id]);
    expect(mobileSlots(p).map(s => s.h)).toEqual([defaultMobileHeight(b), 120, defaultMobileHeight(c)]);
    expect(unplacedVisuals(p)).toEqual([]);
  });

  it('places, moves, resizes and removes visuals in one column', () => {
    let q = removeFromMobile(p, a.id);
    expect(mobileSlots(q).map(s => s.visual.id)).toEqual([b.id, c.id]);
    expect(unplacedVisuals(q).map(v => v.id)).toEqual([a.id]);
    q = placeVisual(q, a.id, 0);
    expect(q.mobile!.map(s => s.visualId)).toEqual([a.id, b.id, c.id]);
    q = moveVisual(q, a.id, 1);
    expect(q.mobile!.map(s => s.visualId)).toEqual([b.id, a.id, c.id]);
    expect(moveVisual(q, b.id, -1)).toBe(q);   // already at the top
    q = placeVisual(q, b.id, 3);                 // drag to the end
    expect(q.mobile!.map(s => s.visualId)).toEqual([a.id, c.id, b.id]);
    q = resizeMobile(q, c.id, 5000);
    expect(q.mobile!.find(s => s.visualId === c.id)!.h).toBe(MOBILE_MAX_H);
    expect(resetMobile(q).mobile).toBeUndefined();
  });

  it('drops visuals that were deleted from the page', () => {
    const q = { ...placeVisual(p, c.id), visuals: [a, b] };
    expect(mobileSlots(q).map(s => s.visual.id)).toEqual([b.id, a.id]);
  });

  it('shows a phone page compactly: tile slicers on top, cards two to a row, charts full width', () => {
    const sl = vis({ type: 'slicer', format: { slicerStyle: 'buttons' }, layout: { x: 0, y: 0, w: 12, h: 2 } });
    const k1 = vis({ type: 'card', layout: { x: 0, y: 2, w: 3, h: 3 } });
    const k2 = vis({ type: 'kpi', layout: { x: 3, y: 2, w: 3, h: 3 } });
    const k3 = vis({ type: 'card', layout: { x: 6, y: 2, w: 3, h: 3 } });
    const ch = vis({ type: 'bar', layout: { x: 0, y: 5, w: 12, h: 6 } });
    const rows = phoneRows(page([ch, k3, k2, k1, sl]));
    expect(rows.map(r => r.items.map(i => i.visual.id))).toEqual([[sl.id], [k1.id, k2.id], [k3.id], [ch.id]]);
    expect(rows[0].items[0].visual.format.slicerStyle).toBe('horizontal');
    expect(rows[0].items[0].h).toBeLessThan(defaultMobileHeight(sl));
    // a page someone arranged for phones keeps their order and heights, one per row
    const own = placeVisual(page([k1, k2]), k2.id, 0);
    expect(phoneRows(own).map(r => r.items.length)).toEqual([1, 1]);
  });

  it('uses the phone layout on narrow screens', () => {
    expect(isPhoneWidth(390)).toBe(true);
    expect(isPhoneWidth(1280)).toBe(false);
  });
});
