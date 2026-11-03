import { describe, expect, it } from 'vitest';
import { LAB_MODULES, runLab, searchLabs } from '..';
import { linearProgram } from '../quant';
import { abcAnalysis, aggregatePlan, breakEven, goalProgram, investments, lotSize, mrp, mText, processLayout, simplexSteps, timeStudy, workSampling, type AggInput, type LotRule } from '../quant2';
import { anovaTwoWay, jarqueBera, kruskalWallis, mannWhitney, ranks, signTest, spearman, wilcoxonSigned } from '../statsPack2';

describe('MeeSimplex', () => {
  it('works the product mix tableau by tableau, as in the textbook', () => {
    const r = simplexSteps({ maximize: true, c: [45, 80], A: [[2, 4], [3, 2]], ops: ['<=', '<='], b: [100, 90] });
    expect(r.status).toBe('optimal');
    expect(r.tableaux).toHaveLength(3);
    // first pivot: X2 enters (Cj − Zj = 80), S1 leaves (ratio 25 against 45)
    expect(r.tableaux[0].cols[r.tableaux[0].enter!]).toBe('X2');
    expect(r.tableaux[0].ratios).toEqual([25, 45]);
    expect(r.tableaux[0].leave).toBe(0);
    expect(r.x).toEqual([20, 15]);
    expect(r.value).toBe(2100);
    expect(r.dual[0]).toBeCloseTo(18.75, 9);
    expect(r.dual[1]).toBeCloseTo(2.5, 9);
  });
  it('uses big M for >= rows and matches the solver', () => {
    const p = { maximize: false, c: [2, 3], A: [[1, 1], [1, 3]], ops: ['>=', '>='] as ('>=' | '<=')[], b: [4, 6] };
    const r = simplexSteps(p);
    expect(r.status).toBe('optimal');
    expect(r.value).toBe(9);
    expect(r.x).toEqual([3, 1]);
    expect(r.tableaux[0].cols).toEqual(['X1', 'X2', 'S1', 'S2', 'A1', 'A2']);
    expect(r.dual).toEqual([1.5, 0.5]);
    expect(mText(r.tableaux[0].zValue)).toBe('10M');
    const lp = linearProgram(p);
    r.dual.forEach((d, i) => expect(d).toBeCloseTo(lp.shadow[i]!, 6));
  });
  it('reports infeasible and unbounded models', () => {
    expect(simplexSteps({ maximize: true, c: [1], A: [[1], [1]], ops: ['<=', '>='], b: [2, 5] }).status).toBe('infeasible');
    expect(simplexSteps({ maximize: true, c: [1, 1], A: [[1, -1]], ops: ['<='], b: [2] }).status).toBe('unbounded');
  });
  it('writes big-M numbers the textbook way', () => {
    expect(mText({ a: 3, m: 2 })).toBe('2M + 3');
    expect(mText({ a: -5, m: -1 })).toBe('-M - 5');
    expect(mText({ a: 7, m: 0 })).toBe('7');
  });
});

describe('MeePlan', () => {
  const inp: AggInput = { demand: [900, 700, 800, 1200, 1500, 1100], regCap: [1000, 1000, 1000, 1000, 1000, 1000], otCap: [200, 200, 200, 200, 200, 200], regCost: 40, otCost: 50, subCost: 60, holdCost: 5, backCost: 20, hireCost: 10, fireCost: 15, startInv: 0, startRate: 1000, endInv: 0 };
  it('chase matches demand each period and level keeps output flat', () => {
    const chase = aggregatePlan(inp, 'chase');
    chase.periods.forEach(p => expect(p.regular + p.overtime + p.subcontract).toBeCloseTo(p.demand, 9));
    const level = aggregatePlan(inp, 'level');
    const out = level.periods.map(p => p.regular + p.overtime + p.subcontract);
    out.forEach(o => expect(o).toBeCloseTo(1033.333, 2));
    expect(level.periods[5].backorder).toBeCloseTo(0, 6);
  });
  it('the linear program is never worse than level or chase', () => {
    const best = aggregatePlan(inp, 'optimal');
    expect(best.feasible).toBe(true);
    expect(best.cost.total).toBeLessThanOrEqual(aggregatePlan(inp, 'level').cost.total + 1e-6);
    expect(best.cost.total).toBeLessThanOrEqual(aggregatePlan(inp, 'chase').cost.total + 1e-6);
    best.periods.forEach((p, t) => { expect(p.regular).toBeLessThanOrEqual(1000 + 1e-9); expect(p.overtime).toBeLessThanOrEqual(200 + 1e-9); expect(t >= 0).toBe(true); });
  });
});

describe('MeeLot', () => {
  const d = [35, 30, 40, 0, 10, 40, 30, 0, 30, 55];
  it('lot for lot orders each period with demand', () => {
    const p = lotSize(d, 100, 1, 'l4l');
    expect(p.setups).toBe(8);
    expect(p.total).toBe(800);
  });
  it('Wagner-Whitin is the true lowest cost (checked against every order pattern)', () => {
    const ww = lotSize(d, 100, 1, 'wagnerWhitin');
    let best = Infinity;
    for (let mask = 0; mask < 1 << d.length; mask++) {
      if (!(mask & 1)) continue;
      let cost = 0, inv = 0;
      const orders = new Array(d.length).fill(0);
      for (let t = 0; t < d.length; t++) if (mask & (1 << t)) { let j = t + 1; while (j < d.length && !(mask & (1 << j))) j++; orders[t] = d.slice(t, j).reduce((a, b) => a + b, 0); }
      for (let t = 0; t < d.length; t++) { if (orders[t]) cost += 100; inv += orders[t] - d[t]; cost += inv; }
      best = Math.min(best, cost);
    }
    expect(ww.total).toBe(best);
    for (const r of ['l4l', 'eoq', 'poq', 'ppb', 'luc', 'silverMeal'] as LotRule[]) {
      const p = lotSize(d, 100, 1, r);
      expect(p.shortage, r).toBe(false);
      expect(p.total, r).toBeGreaterThanOrEqual(best);
    }
  });
  it('periodic order quantity covers the right number of periods', () => {
    // EOQ = sqrt(2 × 27 × 100 / 1) ≈ 73.5, about 3 periods of demand
    const p = lotSize(d, 100, 1, 'poq');
    expect(p.orders[0]).toBe(105);
    expect(p.orders[3]).toBe(0);
    expect(p.orders[4]).toBe(50);
  });
});

describe('MeeMRP', () => {
  it('explodes a bill of materials with lead-time offsets and lot sizes', () => {
    const out = mrp([
      { name: 'Table', parents: [], lead: 1, onHand: 20, safety: 0, lot: 'L4L', receipts: {} },
      { name: 'Leg', parents: [{ name: 'Table', qty: 4 }], lead: 1, onHand: 60, safety: 0, lot: 'FOQ 200', receipts: { 2: 40 } },
      { name: 'Bolt', parents: [{ name: 'Leg', qty: 2 }, { name: 'Table', qty: 4 }], lead: 1, onHand: 300, safety: 50, lot: 'L4L', receipts: {} },
    ], { Table: [0, 0, 0, 50, 0, 60, 0, 80] }, 8);
    const [table, leg, bolt] = out;
    expect(table.net[3]).toBe(30);
    expect(table.plannedReleases).toEqual([0, 0, 30, 0, 60, 0, 80, 0]);
    expect(leg.gross).toEqual([0, 0, 120, 0, 240, 0, 320, 0]);
    // 60 on hand + 40 arriving in week 2 leaves 20 short in week 3, so one lot of 200 arrives; 180 left
    expect(leg.net[2]).toBe(20);
    expect(leg.plannedReceipts[2]).toBe(200);
    expect(leg.onHand[2]).toBe(180);
    expect(leg.plannedReleases).toEqual([0, 200, 0, 200, 0, 200, 0, 0]);
    expect(bolt.level).toBe(2);
    expect(bolt.gross[1]).toBe(400);
    expect(bolt.gross[3]).toBe(400);
    expect(bolt.gross[2]).toBe(120);
  });
  it('flags orders that should already have been placed, and loops in the bill', () => {
    const out = mrp([{ name: 'A', parents: [], lead: 3, onHand: 0, safety: 0, lot: 'L4L', receipts: {} }], { A: [10, 0, 0, 5] }, 4);
    expect(out[0].pastDue).toBe(10);
    expect(out[0].plannedReleases[0]).toBe(5);
    expect(() => mrp([{ name: 'A', parents: [{ name: 'B', qty: 1 }], lead: 0, onHand: 0, safety: 0, lot: '', receipts: {} }, { name: 'B', parents: [{ name: 'A', qty: 1 }], lead: 0, onHand: 0, safety: 0, lot: '', receipts: {} }], {}, 2)).toThrow(/loop/);
  });
});

describe('MeeGoal', () => {
  const goals = [
    { name: 'Carpentry', coef: [2, 4], sign: '<=' as const, target: 100, priority: 'hard' as const, weight: 1 },
    { name: 'Profit', coef: [45, 80], sign: '>=' as const, target: 2400, priority: 1, weight: 1 },
    { name: 'Painting', coef: [3, 2], sign: '<=' as const, target: 90, priority: 2, weight: 1 },
  ];
  it('preemptive: priority 1 is served first, even at the cost of priority 2', () => {
    const r = goalProgram(goals, 2, 'preemptive');
    expect(r.x).toEqual([50, 0]);
    expect(r.goals[1].under).toBe(150);
    expect(r.goals[2].over).toBe(60);
  });
  it('weighted: a heavy painting weight trades profit for less overtime', () => {
    const r = goalProgram(goals.map(g => (g.name === 'Painting' ? { ...g, weight: 100 } : g)), 2, 'weighted');
    expect(r.goals[2].over).toBe(0);
    expect(r.goals[1].achieved).toBe(2100);
  });
});

describe('MeeLayout, MeeTime, MeeBreakEven, MeeABC, MeeInvest', () => {
  it('finds the best layout by trying every placement', () => {
    const flow = [[0, 100, 0], [0, 0, 100], [0, 0, 0]], dist = [[0, 1, 2], [1, 0, 1], [2, 1, 0]];
    const r = processLayout([[0, 0, 100], [0, 0, 0], [0, 100, 0]], dist);
    expect(r.exact).toBe(true);
    expect(r.checked).toBe(6);
    expect(r.cost).toBe(200);
    expect(processLayout(flow, dist).cost).toBe(200);
    expect(r.startCost).toBe(300);
  });
  it('standard time from a time study', () => {
    const r = timeStudy([{ name: 'a', times: [0.48, 0.52, 0.5, 0.47, 0.53], rating: 1.1 }, { name: 'b', times: [1.2, 1.1, 1.3, 1.15, 1.25], rating: 1 }, { name: 'c', times: [0.3, 0.35, 0.28, 0.32, 0.3], rating: 0.95 }], 0.15);
    expect(r.normal).toBeCloseTo(0.55 + 1.2 + 0.31 * 0.95, 9);
    expect(r.standard).toBeCloseTo(r.normal / 0.85, 9);
    expect(workSampling(0.2, 0.05, 0.95).n).toBe(246);
  });
  it('break-even and crossover volumes', () => {
    const r = breakEven([{ name: 'Manual', fixed: 50000, variable: 18 }, { name: 'Semi', fixed: 120000, variable: 10 }], 30);
    expect(r.options[0].units).toBeCloseTo(4166.667, 3);
    expect(r.crossovers[0].volume).toBe(8750);
  });
  it('ABC classes on the textbook example', () => {
    const r = abcAnalysis([['#10286', 1000, 90], ['#11526', 500, 154], ['#12760', 1550, 17], ['#10867', 350, 42.86], ['#10500', 1000, 12.5], ['#12572', 600, 14.17], ['#14075', 2000, 0.6], ['#01036', 100, 8.5], ['#01307', 1200, 0.42], ['#10572', 250, 0.6]].map(([name, units, cost]) => ({ name: name as string, units: units as number, cost: cost as number })), 0.8, 0.95);
    expect(r.rows.filter(x => x.cls === 'A').map(x => x.name)).toEqual(['#10286', '#11526']);
    expect(r.summary[0].valueShare).toBeCloseTo(0.7197, 3);
  });
  it('NPV, IRR and payback', () => {
    const [p] = investments([{ name: 'A', flows: [-50000, 15000, 15000, 15000, 15000, 15000] }], 0.1);
    expect(p.npv).toBeCloseTo(6861.80, 1);
    expect(p.irr).toBeCloseTo(0.15238, 4);
    expect(p.payback).toBeCloseTo(3.3333, 4);
  });
});

describe('MeeStats Pack: two-way ANOVA and rank tests (checked against SciPy)', () => {
  it('two-way ANOVA with replication', () => {
    const r = anovaTwoWay([[[12, 13, 11], [14, 15, 16], [19, 18, 20]], [[15, 16, 14], [13, 12, 14], [17, 18, 16]]]);
    expect(r.replicated).toBe(true);
    const [A, B, AB, W] = r.rows;
    expect(A.ss).toBeCloseTo(0.5, 9); expect(A.p!).toBeCloseTo(0.493004, 5);
    expect(B.ss).toBeCloseTo(73, 9); expect(B.F!).toBeCloseTo(36.5, 9);
    expect(AB.ss).toBeCloseTo(25, 9); expect(AB.p!).toBeCloseTo(0.0011638, 6);
    expect(W.ss).toBeCloseTo(12, 9);
  });
  it('two-way ANOVA without replication', () => {
    const r = anovaTwoWay([[[1], [2], [4]], [[3], [5], [6]], [[2], [3], [5]]]);
    expect(r.replicated).toBe(false);
    const ss = r.rows.slice(0, 3).reduce((s, x) => s + x.ss, 0);
    expect(ss).toBeCloseTo(r.rows[3].ss, 9);
  });
  it('rank tests match SciPy', () => {
    expect(ranks([10, 20, 20, 30])).toEqual([1, 2.5, 2.5, 4]);
    const mw = mannWhitney([12, 15, 11, 18, 20, 14], [22, 25, 19, 17, 28, 24, 21]);
    expect(mw.stat).toBe(3); expect(mw.p).toBeCloseTo(0.0124193, 5);
    const w = wilcoxonSigned([72, 80, 65, 90, 77, 84, 69, 75, 88, 71], [68, 75, 66, 82, 71, 80, 70, 69, 83, 66]);
    expect(w.stat).toBe(3); expect(w.p).toBeCloseTo(0.0139907, 5);
    const kw = kruskalWallis([[23, 25, 21, 27, 24], [30, 28, 33, 31, 29, 32], [18, 21, 20, 17, 22]]);
    expect(kw.stat).toBeCloseTo(12.742268, 5); expect(kw.p).toBeCloseTo(0.0017102, 6);
    const sp = spearman([1, 2, 3, 4, 5, 6], [2, 1, 4, 3, 6, 5]);
    expect(sp.stat).toBeCloseTo(0.828571, 5); expect(sp.p).toBeCloseTo(0.0415627, 5);
    const jb = jarqueBera([3, 4, 4, 5, 5, 5, 6, 6, 6, 6, 7, 7, 7, 8, 8, 9, 12, 15]);
    expect(jb.stat).toBeCloseTo(8.310887, 5); expect(jb.p).toBeCloseTo(0.0156788, 6);
    // 8 pluses, 2 minuses out of 10: exact two-sided p = 2 × (1 + 10 + 45) / 1024
    expect(signTest([72, 80, 65, 90, 77, 84, 69, 75, 88, 71], [68, 75, 66, 82, 71, 80, 70, 69, 83, 66]).p).toBeCloseTo(112 / 1024, 9);
  });
});

describe('the new add-ins in the hub', () => {
  it('each runs its example and is found by search', () => {
    for (const id of ['simplex', 'aggregate', 'mrp', 'lot', 'goal', 'layout', 'worktime', 'productivity', 'breakeven', 'abc', 'invest', 'anova2', 'nonparametric', 'normality']) {
      const m = LAB_MODULES.find(x => x.id === id)!;
      expect(m, id).toBeDefined();
      const r = runLab(m, m.example());
      expect(r.error, id).toBeUndefined();
    }
    expect(searchLabs('wagner whitin').map(m => m.id)).toEqual(['lot']);
    expect(searchLabs('bill of materials').map(m => m.id)).toContain('mrp');
    expect(searchLabs('mann whitney').map(m => m.id)).toEqual(['nonparametric']);
    expect(searchLabs('tableau').map(m => m.id)).toContain('simplex');
  });
  it('every rank test and every plan option runs from the hub', () => {
    const rank = LAB_MODULES.find(x => x.id === 'nonparametric')!;
    for (const test of ['mann', 'wilcoxon', 'sign', 'kruskal', 'spearman']) expect(runLab(rank, { ...rank.example(), test }).error, test).toBeUndefined();
    const plan = LAB_MODULES.find(x => x.id === 'aggregate')!;
    for (const strategy of ['level', 'chase', 'optimal']) expect(runLab(plan, { ...plan.example(), strategy }).error, strategy).toBeUndefined();
    const lot = LAB_MODULES.find(x => x.id === 'lot')!;
    for (const rule of ['l4l', 'eoq', 'poq', 'ppb', 'luc', 'silverMeal', 'wagnerWhitin']) expect(runLab(lot, { ...lot.example(), rule }).error, rule).toBeUndefined();
    const t = LAB_MODULES.find(x => x.id === 'worktime')!;
    expect(runLab(t, { ...t.example(), mode: 'sampling' }).result!.headline).toMatch(/246/);
  });
});
