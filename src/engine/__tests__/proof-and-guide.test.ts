import { describe, it, expect, beforeAll } from 'vitest';
import * as XLSX from 'xlsx';
import { useStore } from '../../store/store';
import { createWorkbook } from '../workbook';
import { importSpreadsheet, mergeImport } from '../../io/importer';
import { analyze, intentsOf, type Analysis } from '../analyst';
import { chiSquareP, tP, fP, chiSquareRates, anova, correlationP } from '../analyst/stats';
import { fitVisual } from '../analyst/visuals';
import { converse } from '../assistant';
import { hrRows, storeRows } from './analystData';

const toBuf = (sheets: [string, unknown[][]][]) => { const wb = XLSX.utils.book_new(); for (const [n, r] of sheets) XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(r), n); return new Uint8Array(XLSX.write(wb, { type: 'array', bookType: 'xlsx' })); };
const open = (sheets: [string, unknown[][]][]) => { const res = importSpreadsheet(toBuf(sheets)); useStore.getState().openWorkbook(mergeImport(createWorkbook('Test'), res, true)); };
const ask = (q: string): Analysis => {
  const r = analyze(q, useStore.getState().model);
  expect(r, q).not.toBeNull();
  expect(r!.analyses.length, `${q}: ${JSON.stringify(r!.lacking)}`).toBeGreaterThan(0);
  return r!.analyses[0];
};
const row = (a: Analysis, title: string, col: string) => {
  const t = a.tables.find(x => x.title === title)!;
  return new Map(t.rows.map(r => [String(r[0]), r[t.headers.indexOf(col)]]));
};

describe('tests of chance match the textbook (and Excel)', () => {
  it('gives the right p-values', () => {
    expect(chiSquareP(3.841, 1)).toBeCloseTo(0.05, 3);          // CHISQ.DIST.RT(3.841,1)
    expect(chiSquareP(11.07, 5)).toBeCloseTo(0.05, 3);
    expect(tP(2.228, 10)).toBeCloseTo(0.05, 3);                  // T.DIST.2T(2.228,10)
    expect(fP(4.10, 2, 10)).toBeCloseTo(0.05, 2);                // F.DIST.RT(4.10,2,10)
    expect(correlationP(0.6319, 10)).toBeCloseTo(0.05, 2);
  });
  it('tests rates and averages across groups', () => {
    // 30 of 100 against 10 of 100: a clear difference
    const c = chiSquareRates([30, 10], [100, 100])!;
    expect(c.stat).toBeCloseTo(12.5, 1);
    expect(c.p).toBeLessThan(0.001);
    // the same rate everywhere: nothing to see
    expect(chiSquareRates([10, 10], [100, 100])!.p).toBeCloseTo(1, 5);
    const an = anova([[1, 2, 3], [4, 5, 6], [7, 8, 9]])!;
    expect(an.F).toBeCloseTo(27, 5);
    expect(an.p).toBeLessThan(0.002);
  });
});

describe('fitting charts', () => {
  it('uses a line for years, stacked bars for shares, bars either side of zero for gaps, and a heatmap for a grid', () => {
    expect(fitVisual({ title: 'By year', headers: ['Year', 'Rate'], rows: [['2019', 0.1], ['2020', 0.2], ['2021', 0.15]], formats: [undefined, '0.0%'] }).chart?.type).toBe('line');
    expect(fitVisual({ title: 'Mix', headers: ['Level', 'People', '% Female', '% Male'], rows: [['1', 10, 0.4, 0.6], ['2', 8, 0.5, 0.5], ['3', 5, 0.2, 0.8]], chart: { label: 0, value: 2, type: 'column' } }).chart?.type).toBe('stacked');
    expect(fitVisual({ title: 'Gap', headers: ['Role', 'Gap'], rows: [['A', -0.05], ['B', 0.03], ['C', 0.01]], chart: { label: 0, value: 1, type: 'column' } }).chart?.type).toBe('diverging');
    expect(fitVisual({ title: 'Grid', headers: ['Role', 'Pay (1)', 'Pay (2)', 'Pay (3)'], rows: [['A', 1, 2, 3], ['B', 2, 3, 4], ['C', 3, 4, 5]] }).chart?.type).toBe('heatmap');
    const t = fitVisual({ title: 'Cost', headers: ['Item', 'Value'], rows: [['People', 10], ['Cost', 5000]] });
    expect(t.chart).toBeUndefined();
    // every chart says why it was picked
    expect(fitVisual({ title: 'X', headers: ['Region', 'Sales'], rows: [['East', 5], ['West', 3]] }).chart?.why).toMatch(/Ranked bars/);
  });
});

describe('people data: understood, answered with fitting charts, and proven', () => {
  beforeAll(() => open([['HR', hrRows()]]));

  it('reads every column for type, part, purpose and meaning', () => {
    expect(intentsOf('Help me understand the data: what does each column mean and why is it there?')[0].id).toBe('guide');
    const a = ask('Help me understand the data: what does each column mean and why is it there?');
    expect(a.intent).toBe('guide');
    const dict = a.tables.find(t => t.title === 'Data dictionary')!;
    expect(dict.rows.length).toBe(hrRows(1)[0].length);
    const part = row(a, 'Data dictionary', 'Part it plays');
    expect(part.get('Attrition')).toBe('Outcome');
    expect(part.get('Gender')).toBe('Fairness group');
    expect(part.get('JobSatisfaction')).toBe('Score');
    expect(part.get('OverTime')).toBe('Lever');
    expect(part.get('EmployeeNumber')).toBe('Key');
    expect(part.get('Department')).toBe('Segment');
    const meaning = row(a, 'Data dictionary', 'What it means');
    expect(String(meaning.get('JobSatisfaction'))).toMatch(/1 to 4 scale: 4 is the best/);
    expect(String(meaning.get('Attrition'))).toMatch(/"Yes" on [\d,]+ of 1,200 rows/);
    expect(String(meaning.get('MonthlyIncome'))).toMatch(/typical \(median\)/);
  });

  it('offers only questions it has already answered and checked, each with a chart', () => {
    const a = ask('What business questions can this data answer?');
    const bank = a.tables.find(t => t.title === 'Questions this data can answer')!;
    expect(bank.rows.length).toBeGreaterThanOrEqual(6);
    for (const r of bank.rows) {
      expect(String(r[3]), String(r[0])).toMatch(/checks passed/);
      expect(String(r[2])).not.toBe('Table');
    }
    expect(a.asks!.length).toBe(bank.rows.length);
    // each offered question really gives that answer when asked
    for (const q of a.asks!.slice(0, 4)) expect(ask(q).proof!.failed, q).toBe(0);
  });

  it('proves the attrition answer: every number rechecked and the gaps tested for chance', () => {
    const a = ask('What combinations of variables (low tenure, high overtime, low satisfaction) define high-risk attrition segments?');
    const p = a.proof!;
    expect(p.failed).toBe(0);
    expect(p.passed).toBeGreaterThanOrEqual(3);
    // the headline's "x% (k of n)" is worked out again
    expect(p.checks.some(c => c.kind === 'claim' && c.ok)).toBe(true);
    // a rate table is worked out again from the raw rows by a separate route
    expect(p.checks.some(c => c.kind === 'recompute' && /rate/i.test(c.claim))).toBe(true);
    // the planted overtime effect is real; the test says so
    const ot = p.checks.find(c => c.kind === 'test' && /OverTime/.test(c.claim));
    expect(ot?.how).toMatch(/p < 0\.001/);
    // sentences no check covered are listed, and the verdict does not call them verified
    expect(p.verdict).toMatch(/^(Verified|Partly verified): \d+ checks passed/);
    if (p.notChecked?.length) expect(p.verdict).toMatch(/not checked/);
    // a number that names a group ("YearsAtCompany is 0 to 2") is a label, not an unchecked claim
    expect((p.notChecked ?? []).join(' ')).not.toMatch(/not checked: 2[,)]/);
  });

  it('gives diversity a stacked bar and pay equity a proof', () => {
    const a = ask('What is the diversity breakdown across job levels, and is there equitable compensation across genders and roles?');
    expect(a.tables.find(t => /^Diversity by/.test(t.title))?.chart?.type).toBe('stacked');
    expect(a.proof!.failed).toBe(0);
  });

  it('never states a number its own check cannot back up, on any people question', () => {
    for (const q of [
      'Build an engagement index and find quiet quitting among long-tenured staff',
      'Which departments have the largest mismatch between performance and rewards?',
      'What is the relationship between training and performance?',
      'If attrition in Sales rises by 10%, what is the projected headcount and cost impact?',
      'What drives attrition?',
    ]) {
      const a = ask(q);
      expect(a.proof, q).toBeDefined();
      expect(a.proof!.failed, `${q}: ${JSON.stringify(a.proof!.checks.filter(c => c.ok === false))}`).toBe(0);
      expect(a.tables.filter(t => t.chart).every(t => !!t.chart!.why), q).toBe(true);
    }
  });

  it('answers "explain this data" in the Ask box with the guide and its questions to ask next', () => {
    const r = converse('Explain this dataset to me', useStore.getState().model)!;
    expect(r.analyst?.analyses[0].intent).toBe('guide');
    expect(r.followUps.length).toBeGreaterThan(2);
  });
});

describe('sales data: the same, with nothing written for it', () => {
  beforeAll(() => open([['Orders', storeRows()]]));

  it('reads profit as the outcome and discount as a lever, and answers the money questions', () => {
    const a = ask('Describe the columns in this dataset');
    const part = row(a, 'Data dictionary', 'Part it plays');
    expect(part.get('Profit')).toBe('Outcome');
    expect(part.get('Discount')).toBe('Lever');
    expect(part.get('Order Date')).toBe('Time');
    const bank = a.tables.find(t => t.title === 'Questions this data can answer')!;
    expect(bank.rows.some(r => /losing money/.test(String(r[0])))).toBe(true);
    expect(bank.rows.every(r => /checks passed/.test(String(r[3])))).toBe(true);
  });

  it('proves money answers', () => {
    for (const q of ['Where is the company losing money and what discount policy should we set?', 'Which countries should receive growth investments?', 'Is the shipping model efficient?']) {
      const a = ask(q);
      expect(a.proof!.failed, `${q}: ${JSON.stringify(a.proof!.checks.filter(c => c.ok === false))}`).toBe(0);
    }
  });
});

describe('any other data', () => {
  beforeAll(() => {
    // a hospital table: nothing in it is HR or sales
    let s = 11;
    const rnd = () => { s = (s * 1103515245 + 12345) % 2147483648; return s / 2147483648; };
    const rows: unknown[][] = [['PatientID', 'Ward', 'Age', 'LengthOfStay', 'Readmitted', 'SatisfactionScore', 'TreatmentCost', 'Hospital']];
    for (let i = 0; i < 800; i++) {
      const ward = ['Cardiology', 'Oncology', 'General', 'Orthopaedics'][Math.floor(rnd() * 4)];
      const stay = 1 + Math.floor(rnd() * 12) + (ward === 'Oncology' ? 4 : 0);
      rows.push([`P${10000 + i}`, ward, 20 + Math.floor(rnd() * 70), stay, rnd() < 0.08 + (stay > 10 ? 0.2 : 0) ? 'Yes' : 'No', 1 + Math.floor(rnd() * 5), Math.round(stay * (800 + rnd() * 400)), 'City Hospital']);
    }
    open([['Admissions', rows]]);
  });

  it('understands the columns and finds questions that work', () => {
    const a = ask('Help me understand this data');
    const part = row(a, 'Data dictionary', 'Part it plays');
    expect(part.get('Readmitted')).toBe('Outcome');
    expect(part.get('Hospital')).toBe('Ignore');
    expect(part.get('SatisfactionScore')).toBe('Score');
    expect(part.get('Ward')).toBe('Segment');
    expect(part.get('PatientID')).toBe('Key');
    expect(a.findings.join(' ')).toMatch(/Leave out Hospital/);
    const bank = a.tables.find(t => t.title === 'Questions this data can answer');
    expect(bank?.rows.length ?? 0).toBeGreaterThan(0);
    const d = ask('What drives Readmitted?');
    expect(d.proof!.failed).toBe(0);
  });
});
