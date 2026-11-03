// The MeeStats Pack and MeeKit add-ins: inputs, a worked example and the answer in words.

import { anovaOneWay, chiSquareTest, correlationMatrix, covarianceMatrix, describe, fTest, randomNumbers, rankPercentile, regression, sampleRows, tTest, zTest, type Distribution, type TTestKind } from './statsPack';
import { LabError } from './quant';
import { columnNullable, columnNumbers, grid, isBlank, liveRows, matrix, maybe, mk, need, rowNames, str } from './grid';
import { fuzzyGroups, mailMerge, mergeToHtml } from './kit';
import { code128Svg, qrSvg, type Ecc } from './qr';
import { fmt } from './quantModules';
import { pText } from '../analyst/stats';
import type { LabCell, LabModule, LabValues } from './types';

const r4 = (x: number): LabCell => (Number.isFinite(x) ? Number(x.toFixed(6)) : null);
const is = (k: string, ...vals: string[]) => (v: LabValues) => vals.includes(str(v, k));
const alphaOf = (v: LabValues) => { const a = maybe(str(v, 'alpha'), 'the significance level') ?? 0.05; return a > 1 ? a / 100 : a; };
const sig = (p: number, a: number) => (p < a ? `significant at ${a}` : `not significant at ${a}`);

/** A column picked by name, or the first ones. */
function cols(v: LabValues, key: string, min: number): { names: string[]; idx: number[] } {
  const g = grid(v, key);
  const idx = g.cols.map((_, j) => j).filter(j => g.rows.some(r => !isBlank(r.cells[j])));
  if (idx.length < min) throw new LabError(`Fill in at least ${min} column${min > 1 ? 's' : ''} of numbers.`);
  return { names: idx.map(j => g.cols[j] || `Column ${j + 1}`), idx };
}

const sample = () => mk(['Before', 'After'], [[72, 68], [80, 75], [65, 66], [90, 82], [77, 71], [84, 80], [69, 70], [75, 69], [88, 83], [71, 66]]);

const describeMod: LabModule = {
  id: 'describe', name: 'Describe', classic: 'Descriptive statistics', group: 'stats',
  blurb: 'Mean, median, spread, skew, range and a confidence interval for each column.',
  words: 'descriptive statistics summary mean median mode standard deviation variance kurtosis skewness range confidence interval quartiles',
  inputs: [{ kind: 'number', key: 'level', label: 'Confidence level (%)' }, { kind: 'grid', key: 'data', label: 'Data', rowNoun: 'row', colNoun: 'column', fromSheet: true }],
  example: () => ({ level: '95', data: sample() }),
  run: v => {
    const g = grid(v, 'data'), { names, idx } = cols(v, 'data', 1);
    const lv = (maybe(str(v, 'level'), 'the confidence level') ?? 95);
    const level = lv > 1 ? lv / 100 : lv;
    const ds = idx.map(j => describe(columnNumbers(g, j), level));
    const rows: [string, (d: typeof ds[number]) => number | null][] = [['Mean', d => d.mean], ['Standard error', d => d.se], ['Median', d => d.median], ['Mode', d => d.mode], ['Standard deviation', d => d.sd], ['Sample variance', d => d.variance], ['Kurtosis', d => d.kurtosis], ['Skewness', d => d.skewness], ['Range', d => d.range], ['Minimum', d => d.min], ['First quartile', d => d.q1], ['Third quartile', d => d.q3], ['Maximum', d => d.max], ['Sum', d => d.sum], ['Count', d => d.count], [`Confidence level (${Math.round(level * 100)}%)`, d => d.confidence]];
    return {
      headline: names.map((n, i) => `${n}: mean ${fmt(ds[i].mean, 2)}, spread ${fmt(ds[i].sd, 2)}`).join('; ') + '.',
      notes: [`The mean is within ±${fmt(ds[0].confidence, 2)} of the true average with ${Math.round(level * 100)}% confidence (${names[0]}).`],
      tables: [{ title: 'Descriptive statistics', headers: ['', ...names], rows: rows.map(([l, f]) => [l, ...ds.map(d => { const x = f(d); return x === null ? null : r4(x); })]) }],
    };
  },
};

const meansMod: LabModule = {
  id: 'means', name: 'Compare means', classic: 't-test and z-test', group: 'stats',
  blurb: 'Is the difference between two averages real or chance? Paired, equal-variance and unequal-variance t-tests, and the z-test.',
  words: 't test ttest z test student paired two sample equal unequal variance welch hypothesis p value significance compare averages',
  inputs: [
    { kind: 'select', key: 'test', label: 'Test', options: [{ value: 'paired', label: 't-test: paired (before and after)' }, { value: 'equal', label: 't-test: two groups, equal spread' }, { value: 'unequal', label: 't-test: two groups, unequal spread' }, { value: 'z', label: 'z-test: known variances' }] },
    { kind: 'number', key: 'diff', label: 'Difference to test against' },
    { kind: 'number', key: 'alpha', label: 'Significance level (alpha)' },
    { kind: 'number', key: 'var1', label: 'Known variance of group 1', showIf: is('test', 'z') },
    { kind: 'number', key: 'var2', label: 'Known variance of group 2', showIf: is('test', 'z') },
    { kind: 'grid', key: 'data', label: 'Two columns of data', rowNoun: 'row', colNoun: 'column', fromSheet: true },
  ],
  example: () => ({ test: 'paired', diff: '0', alpha: '0.05', var1: '60', var2: '40', data: sample() }),
  run: v => {
    const g = grid(v, 'data'), { names, idx } = cols(v, 'data', 2);
    const a = columnNumbers(g, idx[0]), b = columnNumbers(g, idx[1]);
    const alpha = alphaOf(v), diff = maybe(str(v, 'diff'), 'the difference') ?? 0;
    const test = str(v, 'test') || 'paired';
    const r = test === 'z' ? zTest(a, b, need(str(v, 'var1'), 'the variance of group 1'), need(str(v, 'var2'), 'the variance of group 2'), diff, alpha) : tTest(a, b, test as TTestKind, diff, alpha);
    const label = test === 'z' ? 'z' : 't';
    return {
      headline: `The difference in averages (${fmt(r.mean1, 2)} vs ${fmt(r.mean2, 2)}) is ${sig(r.pTwo, alpha)} (two-tailed ${pText(r.pTwo)}).`,
      notes: [r.pTwo < alpha ? 'This gap is unlikely to be chance.' : 'A gap this size could easily be chance.'],
      tables: [{ title: test === 'z' ? 'z-test: two samples for means' : `t-test: ${test === 'paired' ? 'paired two sample for means' : test === 'equal' ? 'two samples assuming equal variances' : 'two samples assuming unequal variances'}`, headers: ['', names[0], names[1]], rows: [
        ['Mean', r.mean1, r.mean2], ['Variance', r.var1, r.var2], ['Observations', r.n1, r.n2],
        ...(r.pooled !== undefined ? [['Pooled variance', r.pooled, null] as LabCell[]] : []),
        ['Hypothesised mean difference', diff, null], ...(Number.isFinite(r.df) ? [['df', r4(r.df), null] as LabCell[]] : []),
        [`${label} Stat`, r.stat, null], [`P(${label}<=${label}) one-tail`, r.pOne, null], [`${label} Critical one-tail`, r.critOne, null], [`P(${label}<=${label}) two-tail`, r.pTwo, null], [`${label} Critical two-tail`, r.critTwo, null],
      ] }],
    };
  },
};

const spreadMod: LabModule = {
  id: 'spread', name: 'Compare spread', classic: 'F-test for two variances', group: 'stats',
  blurb: 'Is one group more variable than the other?',
  words: 'f test ftest two sample variances spread variability equal variance',
  inputs: [{ kind: 'number', key: 'alpha', label: 'Significance level (alpha)' }, { kind: 'grid', key: 'data', label: 'Two columns of data', rowNoun: 'row', colNoun: 'column', fromSheet: true }],
  example: () => ({ alpha: '0.05', data: sample() }),
  run: v => {
    const g = grid(v, 'data'), { names, idx } = cols(v, 'data', 2);
    const alpha = alphaOf(v);
    const r = fTest(columnNumbers(g, idx[0]), columnNumbers(g, idx[1]), alpha);
    return {
      headline: `The spreads differ by a factor of ${fmt(r.F, 3)}; ${sig(r.pOne, alpha)} (one-tailed ${pText(r.pOne)}).`, notes: [],
      tables: [{ title: 'F-test two-sample for variances', headers: ['', names[0], names[1]], rows: [['Variance', r.var1, r.var2], ['df', r.df1, r.df2], ['F', r.F, null], ['P(F<=f) one-tail', r.pOne, null], ['F Critical one-tail', r.crit, null]] }],
    };
  },
};

const anovaMod: LabModule = {
  id: 'anova', name: 'Compare groups', classic: 'One-way ANOVA', group: 'stats',
  blurb: 'Do three or more groups have different averages?',
  words: 'anova analysis of variance single factor one way groups f test between within',
  inputs: [{ kind: 'number', key: 'alpha', label: 'Significance level (alpha)' }, { kind: 'grid', key: 'data', label: 'One column per group', rowNoun: 'row', colNoun: 'group', fromSheet: true }],
  example: () => ({ alpha: '0.05', data: mk(['North', 'South', 'West'], [[23, 30, 18], [25, 28, 21], [21, 33, 20], [27, 31, 17], [24, 29, 22], ['', 32, '']]) }),
  run: v => {
    const g = grid(v, 'data'), { names, idx } = cols(v, 'data', 2);
    const alpha = alphaOf(v);
    const r = anovaOneWay(idx.map(j => columnNumbers(g, j)), alpha);
    return {
      headline: `The group averages ${r.p < alpha ? 'differ' : 'do not clearly differ'} (F = ${fmt(r.F, 3)}, ${pText(r.p)}).`, notes: [],
      tables: [
        { title: 'Summary', headers: ['Group', 'Count', 'Sum', 'Average', 'Variance'], rows: r.summary.map((s, i) => [names[i], s.n, s.sum, s.mean, s.variance]) },
        { title: 'ANOVA', headers: ['Source of variation', 'SS', 'df', 'MS', 'F', 'P-value', 'F crit'], rows: [['Between groups', r.ssb, r.dfb, r.msb, r.F, r.p, r.crit], ['Within groups', r.ssw, r.dfw, r.msw, null, null, null], ['Total', r4(r.ssb + r.ssw), r.dfb + r.dfw, null, null, null, null]] },
      ],
    };
  },
};

const relMod: LabModule = {
  id: 'relate', name: 'Relationships', classic: 'Correlation and covariance', group: 'stats',
  blurb: 'How strongly each pair of columns moves together.',
  words: 'correlation covariance matrix pearson r relationship association',
  inputs: [{ kind: 'select', key: 'kind', label: 'Show', options: [{ value: 'corr', label: 'Correlation' }, { value: 'cov', label: 'Covariance' }] }, { kind: 'grid', key: 'data', label: 'Data', rowNoun: 'row', colNoun: 'column', fromSheet: true }],
  example: () => ({ kind: 'corr', data: mk(['Ad spend', 'Visits', 'Sales'], [[10, 120, 32], [14, 150, 40], [8, 100, 25], [20, 210, 55], [16, 170, 46], [12, 140, 35], [18, 190, 50]]) }),
  run: v => {
    const g = grid(v, 'data'), { names, idx } = cols(v, 'data', 2);
    const cs = idx.map(j => columnNullable(g, j));
    const corr = str(v, 'kind') !== 'cov';
    const m = corr ? correlationMatrix(cs) : covarianceMatrix(cs);
    let best = { a: 0, b: 1, r: 0 };
    if (corr) for (let i = 0; i < m.length; i++) for (let j = i + 1; j < m.length; j++) if (Math.abs(m[i][j]) > Math.abs(best.r)) best = { a: i, b: j, r: m[i][j] };
    return {
      headline: corr ? `Strongest link: ${names[best.a]} and ${names[best.b]} (r = ${fmt(best.r, 3)}).` : 'Covariance of each pair of columns.',
      notes: corr ? ['r near 1 or -1 means the columns move closely together; near 0 means little straight-line link. A link is not proof of cause.'] : [],
      tables: [{ title: corr ? 'Correlation' : 'Covariance', headers: ['', ...names], rows: m.map((r, i) => [names[i], ...r.map((x, j) => (j > i ? null : r4(x)))]) }],
    };
  },
};

const regMod: LabModule = {
  id: 'regression', name: 'Explain a number', classic: 'Multiple regression', group: 'stats',
  blurb: 'How each input column moves the number you care about, with R squared, p-values and confidence ranges.',
  words: 'regression linear multiple ols least squares coefficients r squared adjusted p value residuals linest predict drivers',
  inputs: [{ kind: 'number', key: 'level', label: 'Confidence level (%)' }, { kind: 'grid', key: 'data', label: 'Data (first column is the number to explain)', rowNoun: 'row', colNoun: 'column', fromSheet: true }],
  example: () => ({ level: '95', data: mk(['Sales', 'Ad spend', 'Price'], [[32, 10, 9.5], [40, 14, 9.0], [25, 8, 10.0], [55, 20, 8.5], [46, 16, 8.8], [35, 12, 9.6], [50, 18, 9.1], [29, 9, 9.9]]) }),
  run: v => {
    const g = grid(v, 'data'), { names, idx } = cols(v, 'data', 2);
    const lv = maybe(str(v, 'level'), 'the confidence level') ?? 95;
    const level = lv > 1 ? lv / 100 : lv;
    const r = regression(columnNullable(g, idx[0]), idx.slice(1).map(j => columnNullable(g, j)), names.slice(1), level);
    const strong = r.coef.slice(1).filter(c => c.p < 0.05).map(c => `${c.name} (${c.b >= 0 ? '+' : ''}${fmt(c.b, 3)} each)`);
    return {
      headline: `The inputs explain ${fmt(r.r2 * 100, 1)}% of the change in ${names[0]} (${pText(r.pF)}).`,
      notes: [strong.length ? `Clear effects: ${strong.join(', ')}.` : 'No single input has a clear effect on its own at the 5% level.', `Equation: ${names[0]} = ${fmt(r.coef[0].b, 3)}${r.coef.slice(1).map(c => ` ${c.b < 0 ? '−' : '+'} ${fmt(Math.abs(c.b), 3)} × ${c.name}`).join('')}.`],
      tables: [
        { title: 'Regression statistics', headers: ['', 'Value'], rows: [['Multiple R', r.multipleR], ['R Square', r.r2], ['Adjusted R Square', r.adjR2], ['Standard Error', r.se], ['Observations', r.n]] },
        { title: 'ANOVA', headers: ['', 'df', 'SS', 'MS', 'F', 'Significance F'], rows: [['Regression', r.df.reg, r.ss.reg, r4(r.ss.reg / r.df.reg), r.F, r.pF], ['Residual', r.df.res, r.ss.res, r4(r.ss.res / r.df.res), null, null], ['Total', r.df.reg + r.df.res, r.ss.total, null, null, null]] },
        { title: 'Coefficients', headers: ['', 'Coefficient', 'Standard Error', 't Stat', 'P-value', `Lower ${Math.round(level * 100)}%`, `Upper ${Math.round(level * 100)}%`], rows: r.coef.map(c => [c.name, c.b, c.se, c.t, c.p, c.lower, c.upper]) },
        { title: 'Residuals', headers: ['Observation', `Predicted ${names[0]}`, 'Residual'], rows: r.fitted.slice(0, 1000).map((f, i) => [i + 1, f, r.residuals[i]]) },
      ],
    };
  },
};

const chiMod: LabModule = {
  id: 'chisq', name: 'Cross-tab test', classic: 'Chi-square test of independence', group: 'stats',
  blurb: 'Does the category in the rows depend on the category in the columns?',
  words: 'chi square chi-square test independence contingency table crosstab categories counts association',
  inputs: [{ kind: 'number', key: 'alpha', label: 'Significance level (alpha)' }, { kind: 'grid', key: 'table', label: 'Counts', rowLabel: 'Group', rowNoun: 'group', colNoun: 'category' }],
  example: () => ({ alpha: '0.05', table: mk(['Bought', 'Did not buy'], [['Email', 48, 152], ['Social', 30, 170], ['Search', 62, 138]], { labels: true }) }),
  run: v => {
    const g = grid(v, 'table');
    const names = rowNames(g, 'Group'), alpha = alphaOf(v);
    const r = chiSquareTest(matrix(g, 'the counts'), alpha);
    return {
      headline: `The rows and columns are ${r.p < alpha ? 'linked' : 'not clearly linked'} (chi-square ${fmt(r.stat, 3)}, df ${r.df}, ${pText(r.p)}).`,
      notes: r.smallExpected ? [`${r.smallExpected} cell${r.smallExpected > 1 ? 's have' : ' has'} an expected count under 5, so treat the result with care.`] : [],
      tables: [{ title: 'Expected counts if there is no link', headers: ['', ...g.cols], rows: r.expected.map((row, i) => [names[i], ...row.map(r4)]) }, { title: 'Test', headers: ['', 'Value'], rows: [['Chi-square', r.stat], ['df', r.df], ['P-value', r.p], ['Critical value', r.crit]] }],
    };
  },
};

const rankMod: LabModule = {
  id: 'rank', name: 'Rank', classic: 'Rank and percentile', group: 'stats',
  blurb: 'Rank every value from largest to smallest with its percentile.',
  words: 'rank percentile percent rank order position top',
  inputs: [{ kind: 'grid', key: 'data', label: 'Data', rowNoun: 'row', colNoun: 'column', fromSheet: true }],
  example: () => ({ data: mk(['Score'], [[72], [88], [65], [90], [77], [88], [59]]) }),
  run: v => {
    const g = grid(v, 'data'), { names, idx } = cols(v, 'data', 1);
    return {
      headline: `Ranked ${names.join(', ')}, largest first.`, notes: ['Ties share a rank. Percentile is the share of values below.'],
      tables: idx.map((j, k) => ({ title: names[k], headers: ['Point', names[k], 'Rank', 'Percent'], rows: rankPercentile(columnNumbers(g, j)).map(r => [r.point, r.value, r.rank, r.percent]) })),
    };
  },
};

const randomMod: LabModule = {
  id: 'random', name: 'Random numbers', classic: 'Random number generation', group: 'stats',
  blurb: 'Uniform, normal, yes/no, binomial, Poisson or whole numbers, repeatable with a seed.',
  words: 'random number generation generator uniform normal gaussian bernoulli binomial poisson integers seed sample data',
  inputs: [
    { kind: 'select', key: 'dist', label: 'Distribution', options: [{ value: 'uniform', label: 'Uniform (between two values)' }, { value: 'integers', label: 'Whole numbers (between two values)' }, { value: 'normal', label: 'Normal (bell curve)' }, { value: 'bernoulli', label: 'Yes/no (0 or 1)' }, { value: 'binomial', label: 'Binomial (successes in n tries)' }, { value: 'poisson', label: 'Poisson (counts)' }] },
    { kind: 'number', key: 'count', label: 'How many' },
    { kind: 'number', key: 'a', label: 'From / mean / chance / average' },
    { kind: 'number', key: 'b', label: 'To / standard deviation / tries', showIf: v => !['bernoulli', 'poisson'].includes(str(v, 'dist')) },
    { kind: 'number', key: 'seed', label: 'Seed' },
  ],
  example: () => ({ dist: 'normal', count: '20', a: '100', b: '15', seed: '42' }),
  run: v => {
    const dist = (str(v, 'dist') || 'uniform') as Distribution;
    const xs = randomNumbers(dist, need(str(v, 'count'), 'how many'), need(str(v, 'a'), 'the first value'), maybe(str(v, 'b'), 'the second value') ?? 0, maybe(str(v, 'seed'), 'the seed') ?? 1);
    const m = xs.reduce((a, b) => a + b, 0) / xs.length;
    return { headline: `${xs.length.toLocaleString('en-US')} numbers, averaging ${fmt(m, 3)}.`, notes: ['Send them to a sheet to use them.'], tables: [{ title: 'Random numbers', headers: ['#', 'Value'], rows: xs.slice(0, 100000).map((x, i) => [i + 1, x]) }] };
  },
};

const sampleMod: LabModule = {
  id: 'sample', name: 'Sample rows', classic: 'Sampling', group: 'stats',
  blurb: 'Take every n-th row, or a random set of rows without repeats.',
  words: 'sampling sample random periodic systematic subset audit',
  inputs: [
    { kind: 'select', key: 'how', label: 'How', options: [{ value: 'random', label: 'Random rows' }, { value: 'periodic', label: 'Every n-th row' }] },
    { kind: 'number', key: 'k', label: 'Rows to take / take every' },
    { kind: 'number', key: 'seed', label: 'Seed', showIf: is('how', 'random') },
    { kind: 'grid', key: 'data', label: 'Data', rowNoun: 'row', colNoun: 'column', textCols: ['*'], fromSheet: true },
  ],
  example: () => ({ how: 'random', k: '4', seed: '3', data: mk(['Invoice', 'Amount'], [['INV-101', 420], ['INV-102', 1280], ['INV-103', 75], ['INV-104', 960], ['INV-105', 310], ['INV-106', 2200], ['INV-107', 640], ['INV-108', 88], ['INV-109', 1500], ['INV-110', 270]]) }),
  run: v => {
    const g = grid(v, 'data');
    const rows = liveRows(g);
    const pick = sampleRows(rows.length, str(v, 'how') === 'periodic' ? 'periodic' : 'random', need(str(v, 'k'), 'the number of rows'), maybe(str(v, 'seed'), 'the seed') ?? 1);
    return { headline: `Picked ${pick.length} of ${rows.length} rows.`, notes: [], tables: [{ title: 'Sample', headers: ['Row', ...g.cols], rows: pick.map(i => [i + 1, ...rows[i].cells.slice(0, g.cols.length)]) }] };
  },
};

// ── MeeKit ──────────────────────────────────────────────────────────────

const twins: LabModule = {
  id: 'twins', name: 'MeeTwins', classic: 'Fuzzy duplicate finder', group: 'kit',
  blurb: 'Find values that mean the same thing but are written differently: typos, spacing, word order.',
  words: 'fuzzy duplicates near duplicates similar names typos misspellings dedupe match clean customer list',
  inputs: [{ kind: 'number', key: 'level', label: 'How alike (%)', hint: '85 catches typos; lower finds looser matches.' }, { kind: 'grid', key: 'data', label: 'Values', rowNoun: 'value', fixedCols: ['Value'], textCols: ['Value'], fromSheet: true }],
  example: () => ({ level: '85', data: mk(['Value'], [['Acme Corporation'], ['ACME Corp.'], ['Acme Corporaton'], ['Globex Ltd'], ['Globex Limited'], ['Initech'], ['Initech'], ['Corporation Acme'], ['Umbrella plc']]) }),
  run: v => {
    const g = grid(v, 'data');
    const lv = maybe(str(v, 'level'), 'how alike') ?? 85;
    const out = fuzzyGroups(g.rows.map(r => r.cells[0]), lv > 1 ? lv / 100 : lv);
    return {
      headline: out.groups.length ? `${out.groups.length} group${out.groups.length > 1 ? 's' : ''} of look-alike values.` : 'No look-alikes at this level.',
      notes: [...(out.truncated ? [`Checked the ${out.checked.toLocaleString('en-US')} most common values.`] : []), 'The most common spelling in each group is suggested as the one to keep.'],
      tables: [{ title: 'Look-alikes', headers: ['Group', 'Keep', 'Value', 'Times used', 'Alike'], rows: out.groups.flatMap((gr, i) => gr.members.map(m => [i + 1, gr.keep, m.value, m.count, m.score])) }],
    };
  },
};

const code: LabModule = {
  id: 'code', name: 'MeeCode', classic: 'QR code and barcode generator', group: 'kit',
  blurb: 'Make a QR code for a link or text, or a Code 128 barcode for a product or asset label.',
  words: 'qr code barcode code128 generator label product asset link url scan',
  inputs: [
    { kind: 'select', key: 'type', label: 'Type', options: [{ value: 'qr', label: 'QR code' }, { value: 'bar', label: 'Barcode (Code 128)' }] },
    { kind: 'select', key: 'ecc', label: 'Damage tolerance', options: [{ value: 'L', label: 'Low (7%)' }, { value: 'M', label: 'Medium (15%)' }, { value: 'Q', label: 'High (25%)' }, { value: 'H', label: 'Highest (30%)' }], showIf: is('type', 'qr') },
    { kind: 'textarea', key: 'text', label: 'Text or link', rows: 3 },
  ],
  example: () => ({ type: 'qr', ecc: 'M', text: 'https://meebi.app' }),
  run: v => {
    const text = str(v, 'text');
    if (!text.trim()) throw new LabError('Type the text or link to encode.');
    const qr = str(v, 'type') !== 'bar';
    const svg = qr ? qrSvg(text, (str(v, 'ecc') || 'M') as Ecc, 6) : code128Svg(text, 80, 2);
    return { headline: qr ? 'QR code ready. Save it as a picture or copy it.' : 'Barcode ready. Save it as a picture or copy it.', notes: [`${new TextEncoder().encode(text).length} bytes encoded.`], tables: [], svg, file: { name: qr ? 'qr-code.svg' : 'barcode.svg', mime: 'image/svg+xml', content: svg } };
  },
};

const merge: LabModule = {
  id: 'merge', name: 'MeeMerge', classic: 'Mail merge', group: 'kit',
  blurb: 'Write one letter, certificate or message with {{Field}} gaps and get a filled copy for every row.',
  words: 'mail merge letters template personalised personalized certificates bulk messages fields',
  inputs: [
    { kind: 'textarea', key: 'template', label: 'Template', rows: 6, hint: 'Put column names in double braces, e.g. {{Name}}.' },
    { kind: 'grid', key: 'data', label: 'Rows', rowNoun: 'row', colNoun: 'column', textCols: ['*'], fromSheet: true },
  ],
  example: () => ({ template: 'Dear {{Name}},\n\nThank you for your order of {{Amount}}. It will reach {{City}} by {{Date}}.\n\nRegards,\nThe MeeBI team', data: mk(['Name', 'Amount', 'City', 'Date'], [['Priya Shah', '₹4,200', 'Pune', '12 Nov'], ['Tom Reed', '₹1,150', 'Delhi', '14 Nov'], ['Ana Silva', '₹9,800', 'Goa', '15 Nov']]) }),
  run: v => {
    const g = grid(v, 'data');
    const rows = liveRows(g);
    if (!rows.length) throw new LabError('Add at least one row.');
    const out = mailMerge(str(v, 'template'), g.cols, rows.map(r => r.cells));
    return {
      headline: `${out.docs.length} cop${out.docs.length === 1 ? 'y' : 'ies'} ready.`,
      notes: out.missing.length ? [`No column called ${out.missing.map(m => `"${m}"`).join(', ')}, so those gaps were left as they are.`] : ['Save the letters as a page you can print, one letter per page.'],
      tables: [{ title: 'Letters', headers: ['#', 'Letter'], rows: out.docs.map((d, i) => [i + 1, d]) }],
      file: { name: 'letters.html', mime: 'text/html', content: mergeToHtml(out.docs) },
    };
  },
};

export const STATS_MODULES: LabModule[] = [describeMod, meansMod, spreadMod, anovaMod, relMod, regMod, chiMod, rankMod, randomMod, sampleMod];
export const KIT_MODULES: LabModule[] = [twins, code, merge];
