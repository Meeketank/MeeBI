// MeeStats Pack add-ins for logistic regression, Tukey's HSD, Levene's test, goodness of fit,
// proportion tests, power and sample size, and principal components.

import { goodnessOfFit, levene, logisticRegression, pca, powerMeans, proportionTest, sampleSizeMeans, sampleSizeProportions, tukeyHsd } from './statsPack3';
import { LabError } from './quant';
import { columnNumbers, grid, isBlank, liveRows, maybe, mk, need, rowNames, str, toNumber } from './grid';
import { fmt } from './quantModules';
import { pText } from '../analyst/stats';
import type { GridValue, LabCell, LabModule, LabValues } from './types';

const pct = (x: number, dp = 1) => (Number.isFinite(x) ? `${Number((x * 100).toFixed(dp))}%` : 'n/a');
const is = (k: string, ...vals: string[]) => (v: LabValues) => vals.includes(str(v, k));
const share = (s: string, what: string, dflt?: number) => { const n = isBlank(s) && dflt !== undefined ? dflt : need(s, what); return n > 1 ? n / 100 : n; };
const filled = (g: GridValue) => g.cols.map((_, j) => j).filter(j => g.rows.some(r => !isBlank(r.cells[j])));

const logitMod: LabModule = {
  id: 'logistic', name: 'Predict yes or no', classic: 'Logistic regression', group: 'stats',
  blurb: 'Which factors raise the chance of a yes (a sale, a churn, a default), with odds ratios and how well the model sorts the rows.',
  words: 'logistic regression logit binary outcome odds ratio probability classification churn default yes no pseudo r squared likelihood',
  inputs: [
    { kind: 'text', key: 'outcome', label: 'Outcome column (two values, such as Yes and No)', placeholder: 'the first column' },
    { kind: 'text', key: 'yes', label: 'The value that counts as yes (optional)', placeholder: 'Yes, 1, True…' },
    { kind: 'grid', key: 'data', label: 'Outcome and predictor columns', rowNoun: 'row', colNoun: 'column', fromSheet: true, textCols: [] },
  ],
  example: () => ({ outcome: 'Churned', yes: 'Yes', data: mk(['Churned', 'Tenure (months)', 'Support calls'], [['No', 1, 3], ['Yes', 2, 1], ['No', 3, 4], ['No', 4, 1], ['No', 5, 5], ['Yes', 6, 9], ['Yes', 7, 2], ['No', 8, 6], ['Yes', 9, 5], ['No', 10, 3], ['Yes', 11, 5], ['No', 12, 8], ['Yes', 13, 9], ['Yes', 14, 7], ['No', 15, 9], ['Yes', 16, 3]]) }),
  run: v => {
    const g = grid(v, 'data');
    const idx = filled(g);
    if (idx.length < 2) throw new LabError('Fill in an outcome column and at least one predictor.');
    const want = str(v, 'outcome').trim().toLowerCase();
    const yj = want ? idx.find(j => g.cols[j].trim().toLowerCase() === want) : idx[0];
    if (yj === undefined) throw new LabError(`There is no column called "${str(v, 'outcome')}".`);
    const xj = idx.filter(j => j !== yj);
    const rows = liveRows(g).filter(r => [yj, ...xj].every(j => !isBlank(r.cells[j])));
    const labels = [...new Set(rows.map(r => r.cells[yj].trim()))];
    if (labels.length !== 2) throw new LabError(`The outcome needs exactly two values; "${g.cols[yj]}" has ${labels.length}.`);
    const yesWord = str(v, 'yes').trim().toLowerCase();
    const yes = labels.find(l => l.toLowerCase() === yesWord) ?? labels.find(l => /^(1|yes|y|true|won|churn(ed)?|default(ed)?)$/i.test(l)) ?? [...labels].sort()[1];
    const y = rows.map(r => (r.cells[yj].trim() === yes ? 1 : 0));
    const xs = xj.map(j => rows.map(r => need(r.cells[j], `${g.cols[j]}`)));
    const out = logisticRegression(y, xs, xj.map(j => g.cols[j]));
    const sigs = out.names.slice(1).filter((_, i) => out.p[i + 1] < 0.05);
    return {
      headline: sigs.length ? `${sigs.join(' and ')} clearly change${sigs.length === 1 ? 's' : ''} the chance of "${yes}" (model ${pText(out.lrP)}).` : `No predictor clearly changes the chance of "${yes}" at 0.05 (model ${pText(out.lrP)}).`,
      notes: [
        ...out.names.slice(1).map((n, i) => `Each extra unit of ${n} multiplies the odds of "${yes}" by ${fmt(out.odds[i + 1], 3)}.`),
        `The model sorts ${pct(out.accuracy)} of rows correctly at a 50% cut-off. McFadden pseudo R² is ${fmt(out.pseudoR2, 3)}.`,
      ],
      tables: [
        { title: 'Coefficients', headers: ['', 'Coefficient', 'Standard error', 'z', 'P-value', 'Odds ratio'], rows: out.names.map((n, i) => [n, out.coef[i], out.se[i], out.z[i], out.p[i], out.odds[i]]) },
        { title: 'Model', headers: ['Measure', 'Value'], rows: [['Rows', out.n], ['Log-likelihood', out.logLik], ['Null log-likelihood', out.nullLogLik], ['Likelihood-ratio chi-square', out.lrChi], ['P-value', out.lrP], ['McFadden pseudo R²', out.pseudoR2], ['AIC', out.aic], ['Iterations', out.iterations]] },
        { title: 'Classification at 50%', headers: ['', `Predicted ${yes}`, 'Predicted other'], rows: [[`Actual ${yes}`, out.confusion.tp, out.confusion.fn], ['Actual other', out.confusion.fp, out.confusion.tn]] },
      ],
    };
  },
};

const tukeyMod: LabModule = {
  id: 'tukey', name: 'Which groups differ', classic: "Tukey's HSD (post-hoc after ANOVA)", group: 'stats',
  blurb: 'After an ANOVA says the averages differ: which pairs of groups, with confidence intervals that allow for many comparisons.',
  words: 'tukey hsd honestly significant difference post hoc posthoc multiple comparisons pairwise tukey kramer studentized range anova',
  inputs: [{ kind: 'number', key: 'alpha', label: 'Significance level (alpha)' }, { kind: 'grid', key: 'data', label: 'One column per group', rowNoun: 'row', colNoun: 'group', fromSheet: true }],
  example: () => ({ alpha: '0.05', data: mk(['North', 'South', 'West'], [[23, 30, 18], [25, 28, 21], [21, 33, 20], [27, 31, 17], [24, 29, 22], ['', 32, '']]) }),
  run: v => {
    const g = grid(v, 'data'), idx = filled(g);
    const alpha = share(str(v, 'alpha'), 'the significance level', 0.05);
    const out = tukeyHsd(idx.map(j => columnNumbers(g, j)), idx.map(j => g.cols[j] || `Group ${j + 1}`), alpha);
    const sig = out.pairs.filter(p => p.significant);
    return {
      headline: sig.length ? `${sig.length} of ${out.pairs.length} pairs differ: ${sig.map(p => `${p.a} and ${p.b}`).join('; ')}.` : 'No pair of groups clearly differs.',
      notes: [`Critical q = ${fmt(out.qCrit, 4)} for ${idx.length} groups and ${out.df} error degrees of freedom. Unequal group sizes use the Tukey-Kramer adjustment.`],
      tables: [{ title: 'Pairwise comparisons', headers: ['Group A', 'Group B', 'Difference (B - A)', 'Lower', 'Upper', 'q', 'Adjusted p', 'Differ'], rows: out.pairs.map(p => [p.a, p.b, p.diff, p.lower, p.upper, p.q, p.p, p.significant ? 'Yes' : 'No']) }],
    };
  },
};

const leveneMod: LabModule = {
  id: 'levene', name: 'Equal spread', classic: "Levene's test for equal variances", group: 'stats',
  blurb: 'Do the groups spread out by the same amount? A check before ANOVA or a pooled t-test.',
  words: 'levene brown forsythe equal variances homogeneity homoscedasticity spread assumption anova',
  inputs: [
    { kind: 'select', key: 'center', label: 'Centre', options: [{ value: 'median', label: 'Median (Brown-Forsythe, robust)' }, { value: 'mean', label: 'Mean (original Levene)' }] },
    { kind: 'grid', key: 'data', label: 'One column per group', rowNoun: 'row', colNoun: 'group', fromSheet: true },
  ],
  example: () => ({ center: 'median', data: mk(['North', 'South', 'West'], [[23, 30, 18], [25, 28, 21], [21, 33, 20], [27, 31, 17], [24, 29, 22], ['', 32, '']]) }),
  run: v => {
    const g = grid(v, 'data'), idx = filled(g);
    const out = levene(idx.map(j => columnNumbers(g, j)), str(v, 'center') === 'mean' ? 'mean' : 'median');
    return { headline: `The spreads ${out.p < 0.05 ? 'differ' : 'do not clearly differ'} (W = ${fmt(out.W, 4)}, ${pText(out.p)}).`, notes: [out.p < 0.05 ? 'Use Welch\'s t-test or a rank test rather than one that assumes equal variances.' : 'Tests that assume equal variances are reasonable here.'], tables: [{ title: "Levene's test", headers: ['W', 'df1', 'df2', 'P-value'], rows: [[out.W, out.df1, out.df2, out.p]] }] };
  },
};

const gofMod: LabModule = {
  id: 'goodness', name: 'Fits the expected?', classic: 'Chi-square goodness of fit', group: 'stats',
  blurb: 'Do counts match the split you expected (equal, or shares you give)?',
  words: 'chi square goodness of fit expected observed frequencies distribution uniform shares categories',
  inputs: [{ kind: 'grid', key: 'data', label: 'Counts by category', rowLabel: 'Category', rowNoun: 'category', fixedCols: ['Observed', 'Expected (optional)'], hint: 'Expected can be counts or shares; leave it blank for an equal split.' }],
  example: () => ({ data: mk(['Observed', 'Expected (optional)'], [['Monday', 18, ''], ['Tuesday', 22, ''], ['Wednesday', 30, ''], ['Thursday', 30, '']], { labels: true }) }),
  run: v => {
    const g = grid(v, 'data'), names = rowNames(g, 'Category'), rows = liveRows(g);
    const obs = rows.map((r, i) => need(r.cells[0], `the count for ${names[i]}`));
    const anyExp = rows.some(r => !isBlank(r.cells[1]));
    const exp = anyExp ? rows.map((r, i) => need(r.cells[1], `the expected value for ${names[i]}`)) : undefined;
    const out = goodnessOfFit(obs, exp);
    return {
      headline: `The counts ${out.p < 0.05 ? 'do not fit' : 'fit'} the expected split (chi-square ${fmt(out.stat, 4)}, ${pText(out.p)}).`,
      notes: out.small ? [`${out.small} expected count${out.small === 1 ? ' is' : 's are'} below 5, so the p-value is rough.`] : [],
      tables: [{ title: 'Observed and expected', headers: ['Category', 'Observed', 'Expected', 'Contribution'], rows: names.map((n, i) => [n, obs[i], out.expected[i], Number(((obs[i] - out.expected[i]) ** 2 / out.expected[i]).toFixed(4))] as LabCell[]) }],
    };
  },
};

const propMod: LabModule = {
  id: 'proportions', name: 'Compare rates', classic: 'Proportion z-tests', group: 'stats',
  blurb: 'Is a conversion or defect rate different from a target, or from another group\'s rate?',
  words: 'proportion test z test one sample two sample rate conversion ab test a/b split test percentage confidence interval',
  inputs: [
    { kind: 'select', key: 'kind', label: 'Test', options: [{ value: 'two', label: 'Two groups (A/B test)' }, { value: 'one', label: 'One group against a target' }] },
    { kind: 'number', key: 'k1', label: 'Successes in group A' }, { kind: 'number', key: 'n1', label: 'Trials in group A' },
    { kind: 'number', key: 'k2', label: 'Successes in group B', showIf: is('kind', 'two') }, { kind: 'number', key: 'n2', label: 'Trials in group B', showIf: is('kind', 'two') },
    { kind: 'number', key: 'p0', label: 'Target rate (%)', showIf: is('kind', 'one') },
  ],
  example: () => ({ kind: 'two', k1: '120', n1: '2400', k2: '156', n2: '2450', p0: '5' }),
  run: v => {
    const k1 = need(str(v, 'k1'), 'the successes in A'), n1 = need(str(v, 'n1'), 'the trials in A');
    if (str(v, 'kind') === 'one') {
      const p0 = share(str(v, 'p0'), 'the target rate');
      const r = proportionTest(k1, n1, p0);
      return { headline: `${pct(r.p1, 2)} ${r.p < 0.05 ? 'differs from' : 'is not clearly different from'} the ${pct(p0, 2)} target (z = ${fmt(r.z, 3)}, ${pText(r.p)}).`, notes: [`95% confidence interval: ${pct(r.ci[0], 2)} to ${pct(r.ci[1], 2)}.`], tables: [{ title: 'One-proportion z-test', headers: ['Rate', 'Target', 'z', 'P-value', 'Lower 95%', 'Upper 95%'], rows: [[r.p1, p0, r.z, r.p, r.ci[0], r.ci[1]]] }] };
    }
    const r = proportionTest(k1, n1, need(str(v, 'k2'), 'the successes in B'), need(str(v, 'n2'), 'the trials in B'));
    return {
      headline: `A ${pct(r.p1, 2)} against B ${pct(r.p2!, 2)}: ${r.p < 0.05 ? 'a real difference' : 'not clearly different'} (z = ${fmt(r.z, 3)}, ${pText(r.p)}).`,
      notes: [`95% confidence interval for A - B: ${pct(r.ci[0], 2)} to ${pct(r.ci[1], 2)}.`, ...(r.p2 && r.p1 ? [`B is ${pct(r.p2 / r.p1 - 1)} ${r.p2 >= r.p1 ? 'higher' : 'lower'} than A in relative terms.`] : [])],
      tables: [{ title: 'Two-proportion z-test', headers: ['Rate A', 'Rate B', 'z', 'P-value', 'Lower 95% (A - B)', 'Upper 95% (A - B)'], rows: [[r.p1, r.p2!, r.z, r.p, r.ci[0], r.ci[1]]] }],
    };
  },
};

const powerMod: LabModule = {
  id: 'power', name: 'Sample size', classic: 'Power and sample size', group: 'stats',
  blurb: 'How many people or items a study needs to detect a difference, or how likely it is to find one with the numbers you have.',
  words: 'power analysis sample size how many observations study design effect size minimum detectable difference ab test',
  inputs: [
    { kind: 'select', key: 'kind', label: 'Comparing', options: [{ value: 'means', label: 'Averages (two groups)' }, { value: 'mean1', label: 'One average against a value' }, { value: 'props', label: 'Rates (two groups)' }] },
    { kind: 'number', key: 'diff', label: 'Smallest difference worth finding', showIf: is('kind', 'means', 'mean1') },
    { kind: 'number', key: 'sd', label: 'Standard deviation', showIf: is('kind', 'means', 'mean1') },
    { kind: 'number', key: 'p1', label: 'Rate now (%)', showIf: is('kind', 'props') },
    { kind: 'number', key: 'p2', label: 'Rate to detect (%)', showIf: is('kind', 'props') },
    { kind: 'number', key: 'alpha', label: 'Significance level (alpha)' },
    { kind: 'number', key: 'power', label: 'Power wanted (%)' },
    { kind: 'number', key: 'have', label: 'Or: the sample size you have, per group (gives the power)', showIf: is('kind', 'means', 'mean1') },
  ],
  example: () => ({ kind: 'props', diff: '5', sd: '12', p1: '5', p2: '6', alpha: '0.05', power: '80', have: '' }),
  run: v => {
    const alpha = share(str(v, 'alpha'), 'the significance level', 0.05), power = share(str(v, 'power'), 'the power', 0.8);
    const kind = str(v, 'kind') || 'means';
    if (kind === 'props') {
      const p1 = share(str(v, 'p1'), 'the rate now'), p2 = share(str(v, 'p2'), 'the rate to detect');
      const n = sampleSizeProportions(p1, p2, alpha, power);
      return { headline: `About ${n.toLocaleString('en-US')} per group (${(2 * n).toLocaleString('en-US')} in all).`, notes: [`That detects a move from ${pct(p1, 2)} to ${pct(p2, 2)} with ${pct(power, 0)} power at alpha ${alpha}.`], tables: [{ title: 'Sample size', headers: ['Rate now', 'Rate to detect', 'Alpha', 'Power', 'Per group'], rows: [[p1, p2, alpha, power, n]] }] };
    }
    const groups = kind === 'mean1' ? 1 : 2;
    const diff = need(str(v, 'diff'), 'the difference'), sd = need(str(v, 'sd'), 'the standard deviation');
    const have = maybe(str(v, 'have'), 'the sample size');
    if (have !== undefined) {
      const pw = powerMeans(diff, sd, have, alpha, groups);
      return { headline: `With ${have.toLocaleString('en-US')}${groups === 2 ? ' per group' : ''}, the chance of finding a difference of ${fmt(diff)} is ${pct(pw)}.`, notes: [], tables: [{ title: 'Power', headers: ['Difference', 'SD', 'n', 'Alpha', 'Power'], rows: [[diff, sd, have, alpha, pw]] }] };
    }
    const n = sampleSizeMeans(diff, sd, alpha, power, groups);
    return { headline: `About ${n.toLocaleString('en-US')}${groups === 2 ? ` per group (${(2 * n).toLocaleString('en-US')} in all)` : ''}.`, notes: [`Effect size d = ${fmt(diff / sd, 3)}. Uses the normal approximation; a t-based figure is one or two higher for small samples.`], tables: [{ title: 'Sample size', headers: ['Difference', 'SD', 'Alpha', 'Power', groups === 2 ? 'Per group' : 'n'], rows: [[diff, sd, alpha, power, n]] }] };
  },
};

const pcaMod: LabModule = {
  id: 'pca', name: 'Main patterns', classic: 'Principal component analysis (PCA)', group: 'stats',
  blurb: 'Boil many related columns down to a few components, and see which columns load on each.',
  words: 'pca principal component analysis factor dimension reduction eigenvalues loadings scree variance explained',
  inputs: [{ kind: 'grid', key: 'data', label: 'Number columns', rowNoun: 'row', colNoun: 'column', fromSheet: true }],
  example: () => ({ data: mk(['Price', 'Quality', 'Service'], [[2.5, 2.4, 1], [0.5, 0.7, 2], [2.2, 2.9, 1.5], [1.9, 2.2, 3], [3.1, 3.0, 2], [2.3, 2.7, 1], [2, 1.6, 2.5], [1, 1.1, 3], [1.5, 1.6, 1], [1.1, 0.9, 2]]) }),
  run: v => {
    const g = grid(v, 'data'), idx = filled(g);
    const rows = g.rows.filter(r => idx.every(j => !isBlank(r.cells[j])));
    const cols = idx.map(j => rows.map(r => { const x = toNumber(r.cells[j]); if (!Number.isFinite(x)) throw new LabError(`"${r.cells[j]}" in ${g.cols[j]} is not a number.`); return x; }));
    const names = idx.map(j => g.cols[j] || `Column ${j + 1}`);
    const out = pca(cols, names);
    const keep = out.components.filter(c => c.eigen >= 1).length || 1;
    return {
      headline: `${keep} component${keep === 1 ? '' : 's'} with eigenvalue 1 or more explain${keep === 1 ? 's' : ''} ${pct(out.components[keep - 1].cumulative)} of the variation.`,
      notes: ['Columns are standardised first (correlation matrix), so units do not matter. Loadings are correlations between each column and the component.'],
      tables: [
        { title: 'Variance explained', headers: ['Component', 'Eigenvalue', 'Share', 'Cumulative'], rows: out.components.map((c, i) => [`PC${i + 1}`, c.eigen, pct(c.share), pct(c.cumulative)]) },
        { title: 'Loadings', headers: ['Column', ...out.components.map((_, i) => `PC${i + 1}`)], rows: names.map((n, j) => [n, ...out.components.map(c => c.loadings[j])]) },
      ],
      chart: { kind: 'bar', title: 'Scree plot', labels: out.components.map((_, i) => `PC${i + 1}`), series: [{ name: 'Eigenvalue', values: out.components.map(c => c.eigen) }] },
    };
  },
};

export const STATS_MODULES_3: LabModule[] = [logitMod, tukeyMod, leveneMod, gofMod, propMod, powerMod, pcaMod];
