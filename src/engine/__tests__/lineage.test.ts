import { describe, it, expect } from 'vitest';
import { sampleWorkbook } from '../../io/sample';
import { CalcEngine } from '../calc';
import { Model } from '../model';
import { buildLineage, upstream, downstream, columnImpact, impactSentence, nodeId } from '../lineage';

const setup = () => {
  const wb = sampleWorkbook();
  const model = new Model(wb, new CalcEngine(wb));
  const g = buildLineage(wb, id => model.dataset(id)?.headers);
  return { wb, g };
};

describe('lineage', () => {
  it('links tables to measures to visuals in the sample', () => {
    const { wb, g } = setup();
    const sales = wb.tables.find(t => t.name === 'Sales')!;
    const rev = wb.measures.find(m => /revenue/i.test(m.name))!;
    expect(g.edges.some(e => e.from === nodeId.table(sales.id) && e.to === nodeId.measure(rev.id))).toBe(true);
    const visual = g.nodes.find(n => n.kind === 'visual' && upstream(g, n.id).has(nodeId.measure(rev.id)))!;
    expect(visual).toBeTruthy();
    expect(upstream(g, visual.id).has(nodeId.table(sales.id))).toBe(true);
    expect(downstream(g, nodeId.table(sales.id)).has(visual.id)).toBe(true);
    expect(g.problems).toEqual([]);
    expect(impactSentence(g, nodeId.table(sales.id))).toMatch(/^Used by .*visual/);
  });

  it('finds what a column change would break', () => {
    const { wb, g } = setup();
    const sales = wb.tables.find(t => t.name === 'Sales')!;
    const imp = columnImpact(g, sales.id, 'Revenue');
    expect(imp.direct.length).toBeGreaterThan(0);
    expect(imp.all.some(id => id.startsWith('v:'))).toBe(true);
  });

  it('reports references to things that are gone', () => {
    const wb = sampleWorkbook();
    const model = new Model(wb, new CalcEngine(wb));
    const sales = wb.tables.find(t => t.name === 'Sales')!;
    wb.measures.push({ id: 'mx', name: 'Broken', tableId: sales.id, formula: 'SUM(Sales[NoSuchColumn]) + [Missing Measure]' });
    const v = wb.reports[0].pages[0].visuals[0];
    v.values = [...v.values, { measure: 'deleted-id' }];
    const g = buildLineage(wb, id => model.dataset(id)?.headers);
    const texts = g.problems.map(p => p.text).join('\n');
    expect(texts).toMatch(/no column NoSuchColumn/);
    expect(texts).toMatch(/\[Missing Measure\]/);
    expect(texts).toMatch(/measure that was deleted/);
    expect(g.unused).toContain(nodeId.measure('mx'));
  });
});
