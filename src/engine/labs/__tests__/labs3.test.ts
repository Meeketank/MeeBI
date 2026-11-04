import { describe, expect, it } from 'vitest';
import { LAB_MODULES, runLab, searchLabs } from '..';
import { goodnessOfFit, levene, logisticRegression, pca, powerMeans, proportionTest, ptukey, qtukey, sampleSizeMeans, sampleSizeProportions, tukeyHsd } from '../statsPack3';

const G = [[23, 25, 21, 27, 24], [30, 28, 33, 31, 29, 32], [18, 21, 20, 17, 22]];

describe('MeeStats Pack, third set (checked against SciPy and statsmodels)', () => {
  it('studentized range distribution', () => {
    expect(ptukey(3.5, 3, 12)).toBeCloseTo(0.9300045, 6);
    expect(ptukey(4.2, 5, 30)).toBeCloseTo(0.9572735, 6);
    expect(qtukey(0.95, 3, 12)).toBeCloseTo(3.772929, 4);
  });
  it("Tukey's HSD with unequal groups", () => {
    const r = tukeyHsd(G, ['a', 'b', 'c']);
    expect(r.pairs.map(p => [p.a, p.b])).toEqual([['a', 'b'], ['a', 'c'], ['b', 'c']]);
    expect(r.pairs[0].p).toBeCloseTo(4.4174e-4, 6);
    expect(r.pairs[1].p).toBeCloseTo(0.0124721, 5);
    expect(r.pairs[2].p).toBeCloseTo(2.2511e-6, 8);
    expect(r.pairs.every(p => p.significant)).toBe(true);
  });
  it("Levene's test, median and mean centred", () => {
    expect(levene(G).W).toBeCloseTo(0.0148628, 6);
    expect(levene(G).p).toBeCloseTo(0.9852638, 6);
    expect(levene(G, 'mean').W).toBeCloseTo(0.0407160, 6);
  });
  it('chi-square goodness of fit', () => {
    const r = goodnessOfFit([18, 22, 30, 30]);
    expect(r.stat).toBeCloseTo(4.32, 9);
    expect(r.p).toBeCloseTo(0.2289189, 6);
    // shares are scaled to the total
    expect(goodnessOfFit([18, 22, 30, 30], [0.25, 0.25, 0.25, 0.25]).stat).toBeCloseTo(4.32, 9);
  });
  it('logistic regression', () => {
    const x1 = [1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12, 13, 14, 15, 16], x2 = [3, 1, 4, 1, 5, 9, 2, 6, 5, 3, 5, 8, 9, 7, 9, 3];
    const r = logisticRegression([0, 1, 0, 0, 0, 1, 1, 0, 1, 0, 1, 0, 1, 1, 0, 1], [x1, x2], ['x1', 'x2']);
    [-0.7942284, 0.1624016, -0.1162467].forEach((b, i) => expect(r.coef[i]).toBeCloseTo(b, 5));
    [1.2216991, 0.1455913, 0.2395479].forEach((s, i) => expect(r.se[i]).toBeCloseTo(s, 5));
    expect(r.p[1]).toBeCloseTo(0.2646522, 5);
    expect(r.logLik).toBeCloseTo(-10.3663353, 6);
    expect(r.pseudoR2).toBeCloseTo(0.0652837, 6);
    expect(() => logisticRegression([0, 0, 0, 1, 1, 1], [[1, 2, 3, 4, 5, 6]], ['x'])).toThrow(/separates/);
  });
  it('principal components', () => {
    const X = [[2.5, 2.4, 1], [0.5, 0.7, 2], [2.2, 2.9, 1.5], [1.9, 2.2, 3], [3.1, 3.0, 2], [2.3, 2.7, 1], [2, 1.6, 2.5], [1, 1.1, 3], [1.5, 1.6, 1], [1.1, 0.9, 2]];
    const r = pca([0, 1, 2].map(j => X.map(row => row[j])), ['a', 'b', 'c']);
    [2.1261733, 0.8015581, 0.0722686].forEach((e, i) => expect(r.components[i].eigen).toBeCloseTo(e, 6));
    expect(r.components[2].cumulative).toBeCloseTo(1, 9);
  });
  it('proportions, power and sample size (textbook formulas)', () => {
    const t = proportionTest(120, 2400, 156, 2450);
    expect(t.z).toBeCloseTo(-2.0551127, 6);
    // n = 2 × ((1.96 + 0.8416) × 12 / 5)² = 90.4 → 91
    expect(sampleSizeMeans(5, 12)).toBe(91);
    expect(powerMeans(5, 12, 91)).toBeGreaterThan(0.8);
    expect(sampleSizeProportions(0.05, 0.06)).toBe(8158);
  });
  it('each add-in runs its example and is found by search', () => {
    for (const id of ['logistic', 'tukey', 'levene', 'goodness', 'proportions', 'power', 'pca']) {
      const m = LAB_MODULES.find(x => x.id === id)!;
      expect(m, id).toBeDefined();
      expect(runLab(m, m.example()).error, id).toBeUndefined();
    }
    const pw = LAB_MODULES.find(x => x.id === 'power')!;
    for (const kind of ['means', 'mean1']) expect(runLab(pw, { ...pw.example(), kind }).error, kind).toBeUndefined();
    expect(runLab(pw, { ...pw.example(), kind: 'means', have: '50' }).result!.headline).toMatch(/chance/);
    const pr = LAB_MODULES.find(x => x.id === 'proportions')!;
    expect(runLab(pr, { ...pr.example(), kind: 'one' }).error).toBeUndefined();
    expect(searchLabs('post hoc').map(m => m.id)).toContain('tukey');
    expect(searchLabs('odds ratio').map(m => m.id)).toContain('logistic');
    expect(searchLabs('a/b').map(m => m.id)).toContain('proportions');
  });
});
