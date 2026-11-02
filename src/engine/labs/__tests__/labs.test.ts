import { describe, expect, it } from 'vitest';
import { LAB_MODULES, runLab, searchLabs } from '..';
import { assignment, decisionTable, eoq, learningCurve, lineBalance, linearProgram, markov, maxFlow, project, quantityDiscount, queue, reorderPoint, sequenceJobs, johnson, shortestPath, spanningTree, transportation, xbarR, zeroSumGame, forecastSeries, reliability } from '../quant';
import { anovaOneWay, chiSquareTest, describe as describeStats, fTest, regression, tTest, rankPercentile, sampleRows, randomNumbers } from '../statsPack';
import { fuzzyGroups, mailMerge, similarity } from '../kit';
import { code128Values, qrMatrix } from '../qr';
import { normCdf, normInv, tCrit } from '../math';
import { toNumber, gridFromText } from '../grid';

describe('every add-in', () => {
  it('runs its own example without an error', () => {
    for (const m of LAB_MODULES) {
      const r = runLab(m, m.example());
      expect(r.error, m.name).toBeUndefined();
      expect(r.result!.headline.length, m.name).toBeGreaterThan(5);
    }
  });
  it('has a unique id and MeeBI-style names for the QM and kit add-ins', () => {
    expect(new Set(LAB_MODULES.map(m => m.id)).size).toBe(LAB_MODULES.length);
    for (const m of LAB_MODULES.filter(x => x.group !== 'stats')) expect(m.name.startsWith('Mee'), m.name).toBe(true);
  });
  it('turns a typing mistake into a plain message, not a crash', () => {
    const m = LAB_MODULES.find(x => x.id === 'queue')!;
    expect(runLab(m, { ...m.example(), lambda: 'abc' }).error).toMatch(/number/);
    expect(runLab(m, { ...m.example(), model: 'MM1', lambda: '10', mu: '5' }).error).toMatch(/grows without end/);
  });
  it('is found by search words', () => {
    expect(searchLabs('critical path').map(m => m.id)).toContain('path');
    expect(searchLabs('hungarian').map(m => m.id)).toEqual(['match']);
    expect(searchLabs('qr code').map(m => m.id)).toContain('code');
  });
});

describe('MeeQuant Lab', () => {
  it('solves a product mix with shadow prices', () => {
    const r = linearProgram({ maximize: true, c: [45, 80], A: [[2, 4], [3, 2], [0, 1]], ops: ['<=', '<=', '>='], b: [100, 90, 10] });
    expect(r.value).toBe(2100);
    expect(r.x).toEqual([20, 15]);
    expect(r.shadow[0]).toBeCloseTo(18.75, 6);
    expect(r.shadow[1]).toBeCloseTo(2.5, 6);
    expect(r.slack[2]).toBe(5);
  });
  it('balances transportation with a dummy and finds the optimum', () => {
    const r = transportation([[4, 8, 8], [16, 24, 16], [8, 16, 24]], [76, 82, 77], [72, 102, 41], 'northwest');
    expect(r.dummy).toBe('destination');
    // 235 supply vs 215 demand: 20 units stay unshipped
    expect(r.plan.reduce((s, row) => s + row[3], 0)).toBe(20);
    expect(r.cost).toBeLessThanOrEqual(r.start.cost);
    expect(r.cost).toBe(2424);
  });
  it('assigns with the Hungarian method, including more rows than columns and profits', () => {
    expect(assignment([[9, 2, 7, 8], [6, 4, 3, 7], [5, 8, 1, 8], [7, 6, 9, 4]]).total).toBe(13);
    const r = assignment([[3, 1], [2, 2], [1, 3]]);
    expect(r.pick.filter(j => j >= 0).length).toBe(2);
    expect(r.total).toBe(2);
    expect(assignment([[3, 1], [1, 3]], true).total).toBe(6);
  });
  it('matches textbook queue results', () => {
    const a = queue({ model: 'MM1', lambda: 2, mu: 3 });
    expect(a.L).toBeCloseTo(2, 9); expect(a.Lq).toBeCloseTo(4 / 3, 9); expect(a.W).toBeCloseTo(1, 9); expect(a.Wq).toBeCloseTo(2 / 3, 9);
    const b = queue({ model: 'MMs', lambda: 2, mu: 3, servers: 2 });
    expect(b.P0).toBeCloseTo(0.5, 9); expect(b.Lq).toBeCloseTo(1 / 12, 9);
    const c = queue({ model: 'MD1', lambda: 8, mu: 12 });
    expect(c.Lq).toBeCloseTo(0.6667, 3);
    const d = queue({ model: 'MM1K', lambda: 3, mu: 3, capacity: 4 });
    expect(d.P0).toBeCloseTo(0.2, 9); expect(d.L).toBeCloseTo(2, 9);
    const e = queue({ model: 'MM1N', lambda: 0.05, mu: 0.5, population: 5 });
    expect(e.P0).toBeCloseTo(0.564, 3);
    expect(() => queue({ model: 'MM1', lambda: 4, mu: 4 })).toThrow(/grows without end/);
  });
  it('works out inventory policies', () => {
    expect(eoq({ demand: 1000, orderCost: 10, holdCost: 0.5 }).Q).toBeCloseTo(200, 6);
    expect(eoq({ demand: 1000, orderCost: 10, holdCost: 0.5, productionRate: 8, days: 250 }).Q).toBeCloseTo(282.84, 2);
    const qd = quantityDiscount({ demand: 5000, orderCost: 49, holdRate: 0.2, tiers: [{ minQty: 0, price: 5 }, { minQty: 1000, price: 4.8 }, { minQty: 2000, price: 4.75 }] });
    expect(qd.best.orderQty).toBe(1000);
    expect(qd.best.total).toBeCloseTo(24725, 0);
    expect(reorderPoint({ dailyDemand: 50, demandSd: 10, leadDays: 4, serviceLevel: 95 }).safetyStock).toBeCloseTo(32.9, 1);
  });
  it('finds the critical path, slack and the chance of finishing on time', () => {
    const r = project([{ id: 'A', preds: [], a: 1, m: 2, b: 3 }, { id: 'B', preds: [], a: 2, m: 3, b: 4 }, { id: 'C', preds: ['A'], a: 1, m: 2, b: 3 }, { id: 'D', preds: ['B'], a: 2, m: 4, b: 6 }, { id: 'E', preds: ['C'], a: 1, m: 4, b: 7 }, { id: 'F', preds: ['C'], a: 1, m: 2, b: 9 }, { id: 'G', preds: ['D', 'E'], a: 3, m: 4, b: 11 }, { id: 'H', preds: ['F', 'G'], a: 1, m: 2, b: 3 }], 16);
    expect(r.duration).toBe(15);
    expect(r.criticalPath).toEqual(['A', 'C', 'E', 'G', 'H']);
    expect(r.variance).toBeCloseTo(3.111, 3);
    expect(r.chance!.p).toBeCloseTo(0.714, 2);
    expect(() => project([{ id: 'A', preds: ['B'], m: 1 }, { id: 'B', preds: ['A'], m: 1 }])).toThrow(/loop/);
    expect(() => project([{ id: 'A', preds: ['Z'], m: 1 }])).toThrow(/not in the list/);
  });
  it('analyses a decision table', () => {
    const r = decisionTable(['Large', 'Small', 'None'], [[200000, -180000], [100000, -20000], [0, 0]], [0.5, 0.5], 0.8);
    expect(r.choice.maximax).toBe('Large'); expect(r.choice.maximin).toBe('None'); expect(r.choice.hurwicz).toBe('Large');
    expect(r.choice.equal).toBe('Small'); expect(r.choice.regret).toBe('Small'); expect(r.choice.emv).toBe('Small');
    expect(r.evpi).toBe(60000);
    expect(() => decisionTable(['a'], [[1, 2]], [0.5, 0.6])).toThrow(/add up/);
  });
  it('finds Markov steady states and absorbing probabilities', () => {
    expect(markov([[0.8, 0.2], [0.1, 0.9]], [1, 0], 1).steady!.map(x => +x.toFixed(4))).toEqual([0.3333, 0.6667]);
    const ab = markov([[1, 0, 0, 0], [0, 1, 0, 0], [0.6, 0, 0.2, 0.2], [0.4, 0.1, 0.3, 0.2]], [], 0);
    expect(ab.absorbing).toEqual([0, 1]);
    expect(ab.absorb!.B[0][0]).toBeCloseTo(0.9655, 3);
    expect(() => markov([[0.5, 0.4], [0.5, 0.5]], [], 1)).toThrow(/add up to 1/);
  });
  it('solves games with and without a saddle point', () => {
    expect(zeroSumGame([[3, 5], [1, 2]]).saddle).toEqual({ row: 0, col: 0 });
    const g = zeroSumGame([[4, 2], [1, 10]]);
    expect(g.saddle).toBeNull();
    expect(g.value).toBeCloseTo(38 / 11, 6);
    expect(g.rowMix[0]).toBeCloseTo(9 / 11, 6);
  });
  it('solves network questions', () => {
    const e = [{ from: 'A', to: 'B', w: 4 }, { from: 'A', to: 'C', w: 2 }, { from: 'B', to: 'C', w: 1 }, { from: 'B', to: 'D', w: 5 }, { from: 'C', to: 'D', w: 8 }];
    expect(shortestPath(e, 'A', 'D').path).toEqual(['A', 'C', 'B', 'D']);
    expect(spanningTree(e).total).toBe(8);
    const f = maxFlow([{ from: 's', to: 'a', w: 10 }, { from: 's', to: 'b', w: 5 }, { from: 'a', to: 'b', w: 15 }, { from: 'a', to: 't', w: 10 }, { from: 'b', to: 't', w: 10 }], 's', 't');
    expect(f.value).toBe(15);
    expect(f.cut.sort()).toEqual(['s → a', 's → b']);
  });
  it('forecasts with error measures', () => {
    const r = forecastSeries([10, 12, 13, 12, 15], 'moving', { n: 3 });
    expect(r.next).toBeCloseTo(13.3333, 4);
    expect(r.forecast.slice(0, 3)).toEqual([null, null, null]);
    expect(forecastSeries([10, 12, 14, 16], 'trendLine').next).toBeCloseTo(18, 9);
    expect(forecastSeries([100, 110], 'smoothing', { alpha: 0.5 }).next).toBe(105);
  });
  it('handles learning curves, control charts, reliability, line balancing and sequencing', () => {
    expect(learningCurve(100, 80, 8).rows[7].time).toBeCloseTo(51.2, 6);
    const x = xbarR([[1, 2, 3], [2, 3, 4], [10, 11, 12]]);
    expect(x.xbar.center).toBeCloseTo(5.3333, 3);
    expect(reliability([[0.9], [0.8, 0.8]]).system).toBeCloseTo(0.864, 9);
    const lb = lineBalance([{ id: 'A', time: 5, preds: [] }, { id: 'B', time: 3, preds: ['A'] }, { id: 'C', time: 4, preds: ['A'] }, { id: 'D', time: 3, preds: ['B', 'C'] }], 8);
    expect(lb.stations.length).toBe(2);
    expect(lb.stations[0].tasks).toEqual(['A', 'B']);
    expect(() => lineBalance([{ id: 'A', time: 9, preds: [] }], 8)).toThrow(/longer than the cycle/);
    expect(sequenceJobs([{ name: 'A', time: 6, due: 8 }, { name: 'B', time: 2, due: 6 }], 'SPT').order.map(o => o.name)).toEqual(['B', 'A']);
    expect(johnson([{ name: 'A', t1: 3, t2: 6 }, { name: 'B', t1: 7, t2: 2 }, { name: 'C', t1: 4, t2: 7 }]).order).toEqual(['A', 'C', 'B']);
  });
});

describe('MeeStats Pack', () => {
  const a = [72, 80, 65, 90, 77, 84, 69, 75, 88, 71], b = [68, 75, 66, 82, 71, 80, 70, 69, 83, 66];
  it('matches spreadsheet functions', () => {
    const d = describeStats([2, 4, 4, 4, 5, 5, 7, 9]);
    expect(d.mean).toBe(5); expect(d.median).toBe(4.5); expect(d.mode).toBe(4); expect(d.variance).toBeCloseTo(4.5714, 4);
    expect(d.skewness).toBeCloseTo(0.8185, 4); // SKEW
    expect(d.kurtosis).toBeCloseTo(0.9406, 4); // KURT
    expect(tTest(a, b, 'paired').pTwo).toBeCloseTo(0.00163, 4); // T.TEST(...,2,1)
    expect(tTest(a, b, 'equal').pTwo).toBeCloseTo(0.2361, 3); // T.TEST(...,2,2): t = 1.2257 on 18 df
    expect(fTest(a, b).F).toBeCloseTo(1.6085, 4);
    expect(tCrit(0.05, 9)).toBeCloseTo(2.2622, 4);
    expect(normInv(0.975)).toBeCloseTo(1.959964, 5);
    expect(normCdf(1.96)).toBeCloseTo(0.975, 4);
  });
  it('runs ANOVA, regression and chi-square', () => {
    const r = anovaOneWay([[1, 2, 3], [2, 3, 4], [5, 6, 7]]);
    expect(r.ssb).toBeCloseTo(26, 9); expect(r.ssw).toBeCloseTo(6, 9); expect(r.F).toBeCloseTo(13, 9);
    const reg = regression([3, 5, 7, 9, 11.5], [[1, 2, 3, 4, 5]], ['x']);
    expect(reg.coef[1].b).toBeCloseTo(2.1, 9); expect(reg.r2).toBeGreaterThan(0.99);
    expect(() => regression([1, 2, 3, 4], [[1, 2, 3, 4], [2, 4, 6, 8]], ['x', 'y'])).toThrow(/move together/);
    expect(chiSquareTest([[10, 20], [20, 10]]).stat).toBeCloseTo(6.6667, 4);
  });
  it('ranks, samples and draws random numbers repeatably', () => {
    expect(rankPercentile([3, 1, 2]).map(r => r.rank)).toEqual([1, 2, 3]);
    expect(sampleRows(10, 'periodic', 3)).toEqual([2, 5, 8]);
    expect(sampleRows(10, 'random', 4, 9)).toEqual(sampleRows(10, 'random', 4, 9));
    expect(new Set(sampleRows(10, 'random', 10, 2)).size).toBe(10);
    expect(randomNumbers('integers', 50, 1, 6, 5).every(x => x >= 1 && x <= 6 && Number.isInteger(x))).toBe(true);
  });
});

describe('MeeKit', () => {
  it('finds look-alike names', () => {
    expect(similarity('Jon Smith', 'John Smith')).toBeGreaterThan(0.85);
    expect(similarity('Smith, John', 'John Smith')).toBe(1);
    const g = fuzzyGroups(['Acme Ltd', 'ACME Limited', 'Acme Ltd', 'Zeta']);
    expect(g.groups).toHaveLength(1);
    expect(g.groups[0].keep).toBe('Acme Ltd');
  });
  it('fills a template per row and lists unknown fields', () => {
    const r = mailMerge('Hi {{Name}}, {{Missing}}', ['name'], [['Ana'], ['Bo']]);
    expect(r.docs).toEqual(['Hi Ana, {{Missing}}', 'Hi Bo, {{Missing}}']);
    expect(r.missing).toEqual(['Missing']);
  });
  it('builds QR codes and Code 128 values to the standard', () => {
    expect(qrMatrix('HELLO', 'M')).toHaveLength(21);
    expect(qrMatrix('x'.repeat(100), 'L')).toHaveLength(37); // version 5
    // finder pattern in the top-left corner
    expect(qrMatrix('A')[0].slice(0, 7).every(Boolean)).toBe(true);
    expect(code128Values('ABC')).toEqual([104, 33, 34, 35, (104 + 33 + 68 + 105) % 103, 106]);
    expect(code128Values('123456')).toEqual([105, 12, 34, 56, (105 + 12 + 68 + 168) % 103, 106]);
  });
});

describe('table input', () => {
  it('reads numbers people type', () => {
    expect(toNumber('1,250')).toBe(1250); expect(toNumber('30%')).toBeCloseTo(0.3, 12); expect(toNumber('(40)')).toBe(-40); expect(toNumber('$5')).toBe(5);
    expect(toNumber('abc')).toBeNaN(); expect(toNumber('')).toBeNaN();
  });
  it('reads pasted tables', () => {
    const g = gridFromText('Name\tA\tB\nx\t1\t2\ny\t3\t4', true)!;
    expect(g.cols).toEqual(['A', 'B']);
    expect(g.rows[1]).toEqual({ label: 'y', cells: ['3', '4'] });
  });
});
