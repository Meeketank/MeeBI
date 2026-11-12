import { describe, it, expect } from 'vitest';
import { CalcEngine } from '../calc';
import { createWorkbook } from '../workbook';
import type { Sheet, Value, Workbook } from '../types';
import { isError } from '../types';
import { buildTemplate, TEMPLATES, type TemplateKind, type TemplateOptions } from '../finance/templates';
// treasury and the departments are add-ons; loading their code registers their sheets
import '../finance/toolkits';
import '../finance/departments';

function load(kind: TemplateKind, o: TemplateOptions = { example: true }) {
  const sheet = buildTemplate(kind, o);
  const wb: Workbook = { ...createWorkbook(), sheets: [sheet] };
  const e = new CalcEngine(wb);
  const at = (a1: string): Value => {
    const m = /^([A-Z]+)(\d+)$/.exec(a1)!;
    const c = m[1].split('').reduce((x, ch) => x * 26 + ch.charCodeAt(0) - 64, 0) - 1;
    return e.getValue(sheet.id, +m[2] - 1, c);
  };
  /** Value in column `col` of the first row whose column A label matches. */
  const by = (label: string | RegExp, col = 'B', from = 0) => {
    const r = sheet.rows.findIndex((row, i) => i >= from && typeof row?.[0] === 'string' && (typeof label === 'string' ? row[0] === label : label.test(row[0] as string)));
    if (r < 0) throw new Error(`no row ${label}`);
    return at(`${col}${r + 1}`);
  };
  const rowOf = (label: string) => sheet.rows.findIndex(row => row?.[0] === label);
  return { e, sheet, at, by, rowOf };
}
const n = (v: Value) => (typeof v === 'number' ? v : NaN);
const errorsIn = (e: CalcEngine, sheet: Sheet) => {
  const bad: string[] = [];
  sheet.rows.forEach((r, i) => r?.forEach((_, c) => { const v = e.getValue(sheet.id, i, c); if (isError(v)) bad.push(`${i + 1}:${c + 1} ${v.code}`); }));
  return bad;
};
const KINDS: TemplateKind[] = ['ratioAnalysis', 'breakEven', 'budgetVariance', 'gstSummary', 'receivablesAgeing', 'capitalBudgeting'];

describe('analysis templates', () => {
  it('are listed as analysis tools', () => {
    for (const k of KINDS) expect(TEMPLATES.find(t => t.kind === k)?.group).toBe('analysis');
  });

  for (const k of KINDS) it(`${k}: blank and example sheets have no error values and no long dashes`, () => {
    for (const o of [{}, { example: true }]) {
      const { e, sheet } = load(k, o);
      expect(errorsIn(e, sheet)).toEqual([]);
      const text = sheet.rows.flat().filter(v => typeof v === 'string').join(' ');
      expect(text).not.toMatch(/[–—]/);
    }
    const t = TEMPLATES.find(x => x.kind === k)!;
    expect(t.title + t.about + t.name).not.toMatch(/[–—]/);
  });

  it('blank templates show nothing where a result needs inputs', () => {
    expect(load('ratioAnalysis', {}).by('Current ratio')).toBe('');
    expect(load('breakEven', {}).by('Break-even point (units)')).toBe('');
    expect(load('capitalBudgeting', {}).by('Payback period (years)')).toBe('');
    expect(load('capitalBudgeting', {}).by('Decision at this discount rate')).toBe('');
    expect(load('budgetVariance', {}).by('Total revenue', 'G')).toBe('');
  });

  it('ratio analysis', () => {
    const { by } = load('ratioAnalysis');
    expect(n(by('Current ratio'))).toBeCloseTo(2200 / 1100, 10);
    expect(n(by('Current ratio', 'C'))).toBeCloseTo(2000 / 1050, 10);
    expect(n(by('Current ratio', 'D'))).toBeCloseTo(2 - 2000 / 1050, 10);
    expect(by('Current ratio', 'E')).toBe('Better');
    expect(n(by('Quick (acid-test) ratio'))).toBeCloseTo(1400 / 1100, 10);
    expect(n(by('Cash ratio'))).toBeCloseTo(400 / 1100, 10);
    expect(n(by('Gross profit margin'))).toBeCloseTo(0.4, 10);
    expect(n(by('Operating profit margin'))).toBeCloseTo(900 / 5000, 10);
    expect(n(by('Net profit margin'))).toBeCloseTo(0.12, 10);
    expect(n(by('Return on assets (ROA)'))).toBeCloseTo(0.1, 10);
    expect(n(by('Return on equity (ROE)'))).toBeCloseTo(600 / 3500, 10);
    expect(n(by('Return on capital employed (ROCE)'))).toBeCloseTo(900 / 5000, 10);
    expect(n(by('Debt to equity'))).toBeCloseTo(1500 / 3500, 10);
    expect(by('Debt to equity', 'E')).toBe('Better');   // 0.43 against 0.52 last year
    expect(n(by('Interest coverage'))).toBeCloseTo(9, 10);
    expect(n(by('Asset turnover'))).toBeCloseTo(5000 / 6000, 10);
    const inv = 800 / 3000 * 365, rec = 700 / 5000 * 365, pay = 500 / 3000 * 365;
    expect(n(by('Inventory days'))).toBeCloseTo(inv, 10);
    expect(n(by('Receivable days'))).toBeCloseTo(rec, 10);
    expect(n(by('Payable days'))).toBeCloseTo(pay, 10);
    expect(n(by('Cash conversion cycle (days)'))).toBeCloseTo(inv + rec - pay, 10);
    expect(n(by('Revenue from operations', 'D'))).toBeCloseTo(5000 / 4500 - 1, 10);
  });

  it('break-even and CVP', () => {
    const P = 650, V = 390, F = 520000, T = 130000, U = 2600;
    const { by, at, rowOf } = load('breakEven', { price: P, variableCost: V, fixedCosts: F, targetProfit: T, units: U });
    const be = F / (P - V);
    expect(n(by('Contribution per unit'))).toBeCloseTo(P - V, 10);
    expect(n(by('Contribution margin ratio'))).toBeCloseTo((P - V) / P, 10);
    expect(n(by('Break-even point (units)'))).toBeCloseTo(be, 10);
    expect(n(by('Break-even revenue'))).toBeCloseTo(be * P, 8);
    expect(n(by('Units for the target profit'))).toBeCloseTo((F + T) / (P - V), 10);
    expect(n(by('Expected profit'))).toBeCloseTo(U * (P - V) - F, 8);
    expect(n(by('Margin of safety (units)'))).toBeCloseTo(U - be, 10);
    expect(n(by('Margin of safety, % of expected sales'))).toBeCloseTo((U - be) / U, 10);
    expect(n(by('Degree of operating leverage'))).toBeCloseTo(U * (P - V) / (U * (P - V) - F), 10);
    // the profit table: zero at break-even, the expected profit at 100%
    expect(n(by('Break-even', 'G'))).toBeCloseTo(0, 6);
    const head = rowOf('Volume');
    const full = head + 1 + [0, 0.5, 0.75, 'x', 1].length;
    expect(n(at(`G${full}`))).toBeCloseTo(U * (P - V) - F, 8);
    expect(n(at(`G${head + 2}`))).toBeCloseTo(-F, 8);
  });

  it('budget vs actual flags favourable and adverse the right way round', () => {
    const { by } = load('budgetVariance');
    expect(n(by('Sales of products', 'E'))).toBe(65000);
    expect(n(by('Sales of products', 'F'))).toBeCloseTo(65000 / 1200000, 10);
    expect(by('Sales of products', 'G')).toBe('Favourable');      // more revenue
    expect(by('Sales of services', 'G')).toBe('Adverse');         // less revenue
    expect(by('Cost of materials', 'G')).toBe('Adverse');         // more cost
    expect(by('Direct labour', 'G')).toBe('Favourable');          // less cost
    expect(by('Rent', 'G')).toBe('On budget');
    expect(n(by('Total revenue', 'C'))).toBe(1520000);
    expect(n(by('Total revenue', 'D'))).toBe(1565500);
    expect(n(by('Total costs', 'C'))).toBe(1234000);
    expect(n(by('Total costs', 'D'))).toBe(1273800);
    expect(by('Total costs', 'G')).toBe('Adverse');
    expect(n(by('Net profit (revenue less costs)', 'E'))).toBe(291700 - 286000);
    expect(by('Net profit (revenue less costs)', 'G')).toBe('Favourable');
    expect(n(by('Lines with a favourable variance'))).toBe(4);
    expect(n(by('Lines with an adverse variance'))).toBe(4);
  });

  it('GST splits CGST and SGST within the state and charges IGST across states', () => {
    const { at, by, rowOf } = load('gstSummary');
    // row 8: 1,00,000 at 18% in the same state
    expect(n(at('H8'))).toBe(9000); expect(n(at('I8'))).toBe(9000); expect(n(at('J8'))).toBe(0); expect(n(at('L8'))).toBe(118000);
    // row 9: 50,000 at 12% to another state
    expect(n(at('H9'))).toBe(0); expect(n(at('J9'))).toBe(6000); expect(n(at('L9'))).toBe(56000);
    expect(at('M8')).toBe('');
    const tax = 9000 * 2 + 6000 + 625 * 2 + 22400 + 0 + 7200;
    expect(n(by('Total', 'K'))).toBeCloseTo(tax, 6);
    // rate-wise summary
    const head = rowOf('GST rate');
    const rate = (r: number, col: string) => n(at(`${col}${head + 2 + [0, 5, 12, 18, 28].indexOf(r)}`));
    expect(rate(18, 'B')).toBe(140000);
    expect(rate(18, 'C')).toBe(9000); expect(rate(18, 'E')).toBe(7200); expect(rate(18, 'F')).toBe(25200);
    expect(rate(18, 'G')).toBe(2);
    expect(rate(0, 'B')).toBe(12000); expect(rate(0, 'G')).toBe(1);
    expect(rate(28, 'E')).toBe(22400);
    expect(n(by('Total', 'F', head))).toBeCloseTo(tax, 6);
    expect(n(by(/^Intra-state/))).toBe(137000);
    expect(n(by(/^Inter-state/))).toBe(170000);
    expect(n(by(/^Check: summary/))).toBe(0);
  });

  it('receivables ageing puts each invoice in the right bucket', () => {
    const { at, by } = load('receivablesAgeing');
    expect(['I7', 'I8', 'I9', 'I10', 'I11', 'I12'].map(a => at(a))).toEqual(['Not due', '0-30', '31-60', '61-90', '90+', '']);
    expect(n(at('H8'))).toBe(10);
    expect(n(at('G8'))).toBe(60000);
    const total = 120000 + 60000 + 60000 + 30000 + 30000;
    expect(n(by('Total outstanding'))).toBe(total);
    expect(n(by('Not due'))).toBe(120000);
    expect(n(by('0-30'))).toBe(60000);
    expect(n(by('90+'))).toBe(30000);
    expect(n(by('31-60', 'C'))).toBeCloseTo(60000 / total, 10);
    expect(n(by('Total outstanding', 'C'))).toBeCloseTo(1, 10);
    expect(n(by('Total outstanding', 'D'))).toBe(5);
    expect(n(by('Overdue (more than 0 days)'))).toBe(total - 120000);
  });

  it('capital budgeting matches a hand calculation', () => {
    const { by } = load('capitalBudgeting');
    const flows = [-1_000_000, 300000, 350000, 400000, 250000, 200000], r = 0.1, rr = 0.08;
    const npvAt = (k: number) => flows.reduce((s, f, t) => s + f / (1 + k) ** t, 0);
    expect(n(by('Net present value (NPV)'))).toBeCloseTo(npvAt(r), 4);
    const irr = n(by('Internal rate of return (IRR)'));
    expect(npvAt(irr)).toBeCloseTo(0, 3);
    const fv = flows.slice(1).reduce((s, f, t) => s + f * (1 + rr) ** (5 - 1 - t), 0);
    expect(n(by('Modified IRR (MIRR)'))).toBeCloseTo((fv / 1_000_000) ** (1 / 5) - 1, 8);
    expect(n(by('Profitability index'))).toBeCloseTo((npvAt(r) + 1_000_000) / 1_000_000, 8);
    expect(n(by('Payback period (years)'))).toBeCloseTo(2 + 350000 / 400000, 10);
    // discounted payback: cumulative PV turns positive in year 4
    const pv = flows.map((f, t) => f / (1 + r) ** t);
    const c3 = pv[0] + pv[1] + pv[2] + pv[3];
    expect(n(by('Discounted payback period (years)'))).toBeCloseTo(3 - c3 / pv[4], 10);
    expect(by('Decision at this discount rate')).toBe('Accept: NPV is positive');
    expect(n(by('Project life used (years)'))).toBe(5);
  });

  it('capital budgeting reports a payback that never comes', () => {
    const { by } = load('capitalBudgeting', { example: true, investment: 5_000_000 });
    expect(by('Payback period (years)')).toBe('Not within 5 years');
    expect(by('Decision at this discount rate')).toBe('Reject: NPV is negative');
  });
});
