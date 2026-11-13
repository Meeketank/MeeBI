import { describe, it, expect } from 'vitest';
import { CalcEngine } from '../calc';
import { createWorkbook } from '../workbook';
import type { Sheet, Value, Workbook } from '../types';
import { isError } from '../types';
import { buildTemplate, TEMPLATES, TEMPLATE_GROUPS, type TemplateKind, type TemplateOptions } from '../finance/templates';
// treasury and the departments are add-ons; loading their code registers their sheets
import '../finance/toolkits';
import '../finance/departments';
import { translateEnglish } from '../../macros/english';

function load(kind: TemplateKind, o: TemplateOptions = { example: true }) {
  const sheet = buildTemplate(kind, o);
  const wb: Workbook = { ...createWorkbook(), sheets: [sheet] };
  const e = new CalcEngine(wb);
  const at = (a1: string): Value => {
    const m = /^([A-Z]+)(\d+)$/.exec(a1)!;
    const c = m[1].split('').reduce((x, ch) => x * 26 + ch.charCodeAt(0) - 64, 0) - 1;
    return e.getValue(sheet.id, +m[2] - 1, c);
  };
  /** Value in column `col` of the first row whose label in column `labelCol` matches. */
  const by = (label: string | RegExp, col = 'B', labelCol = 0) => {
    const r = sheet.rows.findIndex(row => typeof row?.[labelCol] === 'string' && (typeof label === 'string' ? row[labelCol] === label : label.test(row[labelCol] as string)));
    if (r < 0) throw new Error(`no row ${label}`);
    return at(`${col}${r + 1}`);
  };
  return { e, sheet, at, by };
}
const n = (v: Value) => (typeof v === 'number' ? v : NaN);
const errorsIn = (e: CalcEngine, sheet: Sheet) => {
  const bad: string[] = [];
  sheet.rows.forEach((r, i) => r?.forEach((_, c) => { const v = e.getValue(sheet.id, i, c); if (isError(v)) bad.push(`${i + 1}:${c + 1} ${v.code} ${v.detail ?? ''}`); }));
  return bad;
};
/** Formulas the blank-input wrapper had to quiet in the worked example would hide real mistakes. */
const wrapped = (sheet: Sheet) => sheet.rows.flatMap((r, i) => (r ?? []).map((v, c) => (typeof v === 'string' && /^=IFERROR\(/.test(v) ? `${i + 1}:${c + 1}` : ''))).filter(Boolean);

const NEW: TemplateKind[] = ['cashFlow13', 'bankReconciliation', 'payablesAgeing', 'leaseSchedule', 'monthEndClose', 'headcount', 'payroll', 'salesPipeline', 'commission', 'marketingRoi', 'saasMetrics', 'inventoryPlanning', 'vendorScorecard', 'projectTracker'];

describe('treasury and department templates', () => {
  it('every template belongs to a listed group', () => {
    for (const t of TEMPLATES) expect(TEMPLATE_GROUPS.some(g => g.group === t.group)).toBe(true);
    for (const k of NEW) expect(TEMPLATES.some(t => t.kind === k)).toBe(true);
  });

  for (const k of NEW) it(`${k}: blank and example sheets have no errors or long dashes`, () => {
    for (const o of [{}, { example: true }]) {
      const { e, sheet } = load(k, o);
      expect(errorsIn(e, sheet)).toEqual([]);
      expect(sheet.rows.flat().filter(v => typeof v === 'string').join(' ')).not.toMatch(/[–—]/);
    }
    const t = TEMPLATES.find(x => x.kind === k)!;
    expect(t.title + t.about + t.name).not.toMatch(/[–—]/);
  });

  it('13-week cash flow rolls closing cash forward and finds the funding need', () => {
    const { by, at } = load('cashFlow13');
    expect(n(by('Opening cash', 'B'))).toBe(250000);
    expect(n(by('Opening cash', 'C'))).toBe(n(by('Closing cash', 'B')));
    const net = n(by('Net cash flow', 'O'));
    expect(n(by('Closing cash after 13 weeks'))).toBeCloseTo(250000 + net, 6);
    const closes = 'BCDEFGHIJKLMN'.split('').map(c => n(by('Closing cash', c)));
    expect(n(by('Lowest closing cash'))).toBe(Math.min(...closes));
    expect(n(by('Largest funding need'))).toBe(Math.max(0, 100000 - Math.min(...closes)));
    expect(at('B10')).toBe(46328);
    expect(load('cashFlow13', {}).by('Lowest closing cash')).toBe('');
  });

  it('bank reconciliation balances in the worked example', () => {
    const { by } = load('bankReconciliation');
    expect(n(by(/^Add: deposits in transit/))).toBe(15000);
    expect(n(by(/^Less: payments not yet cleared/))).toBe(12400);
    expect(n(by(/^Add: bank credits/))).toBe(850);
    expect(n(by(/^Less: bank debits/))).toBe(350);
    expect(n(by('Difference (should be zero)'))).toBe(0);
    expect(by('Status')).toBe('Reconciled');
    expect(n(by('Bank items to record in the books'))).toBe(2);
    expect(load('bankReconciliation', {}).by('Status')).toBe('');
  });

  it('bank reconciliation matches repeated amounts one for one', () => {
    const sheet = buildTemplate('bankReconciliation');
    const rows = sheet.rows.map(r => [...r]);
    rows[25][3] = 500; rows[26][3] = 500; rows[25][9] = 500;   // two 500s in the books, one on the statement
    const s2 = { ...sheet, rows };
    const e = new CalcEngine({ ...createWorkbook(), sheets: [s2] });
    expect(e.getValue(s2.id, 25, 4)).toBe('Matched');
    expect(e.getValue(s2.id, 26, 4)).toBe('Not on statement');
    expect(e.getValue(s2.id, 25, 10)).toBe('Matched');
  });

  it('payables ageing buckets and plans payments', () => {
    const { by } = load('payablesAgeing');
    expect(n(by('Not due'))).toBe(132000);
    expect(n(by('0-30'))).toBe(50000);
    expect(n(by('31-60'))).toBe(28000);
    expect(n(by('90+'))).toBe(10000);
    expect(n(by('Overdue now: pay first'))).toBe(88000);
    expect(n(by('Falls due in the next 7 days'))).toBe(90000);
    expect(n(by('Falls due in 8 to 30 days'))).toBe(42000);
  });

  it('lease schedule runs the liability down to zero', () => {
    const { by, sheet, e } = load('leaseSchedule');
    const r = 0.09 / 12, pmt = 50000;
    const pv = pmt * (1 - (1 + r) ** -60) / r * (1 + r);
    expect(n(by('Lease liability (present value of payments)'))).toBeCloseTo(pv, 4);
    expect(n(by('Right-of-use asset'))).toBeCloseTo(pv, 4);
    const lastRow = sheet.rows.findIndex(row => row?.[0] === 'Total') - 1;
    expect(Math.abs(n(e.getValue(sheet.id, lastRow, 6)))).toBeLessThan(0.01);
    expect(n(e.getValue(sheet.id, lastRow, 8))).toBeCloseTo(0, 4);
    expect(n(by('Total interest over the lease'))).toBeCloseTo(pmt * 60 - pv, 4);
    const current = n(by(/^Current portion/)), nonCurrent = n(by('Non-current portion'));
    expect(current + nonCurrent).toBeCloseTo(pv, 4);
    let firstYear = 0;
    for (let i = 24; i < 36; i++) firstYear += n(e.getValue(sheet.id, i, 5));
    expect(current).toBeCloseTo(firstYear, 6);
  });

  it('lease in arrears accrues a full period of interest first', () => {
    const sheet = buildTemplate('leaseSchedule', { example: true });
    const rows = sheet.rows.map(r => [...r]); rows[7][1] = 'Arrears';
    const s2 = { ...sheet, rows };
    const e = new CalcEngine({ ...createWorkbook(), sheets: [s2] });
    const pv = 50000 * (1 - (1 + 0.0075) ** -60) / 0.0075;
    expect(n(e.getValue(s2.id, 14, 1))).toBeCloseTo(pv, 4);
    expect(n(e.getValue(s2.id, 24, 4))).toBeCloseTo(pv * 0.0075, 4);
  });

  it('month-end close counts progress and lateness', () => {
    const { by } = load('monthEndClose');
    expect(n(by('Tasks'))).toBe(22);
    expect(n(by('Done'))).toBe(8);
    expect(n(by('Blocked'))).toBe(1);
    expect(n(by('Close complete'))).toBeCloseTo(8 / 22, 10);
    // 31-10-2026 is a Saturday: working day 1 is Monday 2 November
    const { at } = load('monthEndClose');
    expect(at('F16')).toBe(46328);
    expect(n(by('Late (past due and not done)'))).toBeGreaterThan(0);
  });

  it('headcount and attrition', () => {
    const { by } = load('headcount');
    expect(n(by('Hires'))).toBe(62);
    expect(n(by('Leavers'))).toBe(41 + 8);
    expect(n(by('Closing headcount'))).toBe(240 + 62 - 49 + 2);
    const avg = n(by('Average headcount'));
    expect(n(by('Annualised attrition'))).toBeCloseTo(49 / avg, 10);
    expect(n(by('Estimated cost of attrition'))).toBeCloseTo(49 * 900000 * 0.3, 4);
  });

  it('payroll register', () => {
    const { at, by } = load('payroll');
    // Asha: 60000 + 24000 + 6h x 400 x 1.5 + 5000 bonus
    expect(n(at('J12'))).toBe(60000 + 24000 + 3600 + 5000);
    expect(n(at('K12'))).toBe(7200);
    expect(n(at('O12'))).toBe(92600 - 7200 - 9000 - 500);
    expect(n(at('P12'))).toBe(Math.round(60000 * 0.12 + 92600 * 0.0325));
    expect(n(by('Sales', 'C'))).toBe(92600);
    expect(n(by('Other or not set', 'B'))).toBe(0);
  });

  it('sales pipeline forecast', () => {
    const { by } = load('salesPipeline');
    expect(n(by('Closed won', 'H', 6))).toBe(2_000_000);
    expect(n(by('Open pipeline closing in the period', 'H', 6))).toBe(3_000_000);
    expect(n(by('Weighted open pipeline', 'H', 6))).toBeCloseTo(900_000 * 0.75 + 1_500_000 * 0.5 + 600_000 * 0.25, 6);
    expect(n(by('Forecast attainment', 'H', 6))).toBeCloseTo((2_000_000 + 1_575_000) / 5_000_000, 10);
    expect(n(by(/^Win rate \(won/, 'H', 6))).toBeCloseTo(2 / 3, 10);
    expect(n(by('Negotiation', 'C'))).toBe(1);
  });

  it('tiered commission', () => {
    const { at } = load('commission');
    // Meera: quota 4m, sales 6.5m: 4m at 5%, 2m at 8%, 0.5m at 12%
    expect(n(at('I15'))).toBeCloseTo(200000 + 160000 + 60000, 6);
    // Rohan below quota: 2.9m at 5%
    expect(n(at('I14'))).toBeCloseTo(145000, 6);
  });

  it('marketing ROI', () => {
    const { at, by } = load('marketingRoi');
    expect(n(at('N10'))).toBeCloseTo(250000 / 95, 6);
    expect(n(at('O10'))).toBeCloseTo(1_100_000 / 250000, 10);
    expect(n(at('P10'))).toBeCloseTo((1_100_000 * 0.6 - 250000) / 250000, 10);
    expect(n(by('Lifetime value (LTV)'))).toBeCloseTo(4000 * 0.6 / 0.03, 6);
    expect(n(by('Search', 'B'))).toBe(250000);
  });

  it('SaaS metrics', () => {
    const { by, at } = load('saasMetrics');
    expect(n(at('G11'))).toBe(1_000_000 + 60000 + 25000 - 8000 - 15000);
    expect(n(by('Months with data'))).toBe(6);
    const nrr = (1_000_000 + (25 + 30 + 20 + 35 + 28 + 40) * 1000 - (8 + 6 + 10 + 5 + 9 + 7) * 1000 - (15 + 12 + 20 + 10 + 14 + 16) * 1000) / 1_000_000;
    expect(n(by('Net revenue retention over the period'))).toBeCloseTo(nrr, 10);
    expect(n(at('P11'))).toBeCloseTo(85 / 23, 10);
  });

  it('inventory planning', () => {
    const { at, by } = load('inventoryPlanning');
    // steel bolts: D=36500, S=800, H=25% of 12
    expect(n(at('K11'))).toBeCloseTo(Math.sqrt(2 * 36500 * 800 / 3), 6);
    expect(n(at('B7'))).toBeCloseTo(1.6449, 3);
    const rop = 100 * 7 + n(at('B7')) * 25 * Math.sqrt(7);
    expect(n(at('M11'))).toBeCloseTo(rop, 6);
    expect(String(at('N11'))).toMatch(/^OK|^Order/);
    expect(n(by('A items')) + n(by('B items')) + n(by('C items'))).toBe(5);
    expect(at('Q13')).toBe('A');   // control boards: the biggest annual value
  });

  it('vendor scorecard', () => {
    const { at, by } = load('vendorScorecard');
    expect(n(at('I9'))).toBeCloseTo(4.2, 10);
    expect(at('J9')).toBe('Approved');
    expect(at('K9')).toBe(1);
    expect(at('J12')).toBe('Replace');
    expect(n(by('Spend at risk (Watch and Replace)'))).toBe(900_000 + 2_600_000);
  });

  it('project tracker earned value', () => {
    const { by } = load('projectTracker');
    const ev = 300000 + 600000 + 2_400_000 * 0.55 + 500000 * 0.1;
    const ac = 320000 + 560000 + 1_500_000 + 40000;
    expect(n(by('Earned value to date (EV)'))).toBeCloseTo(ev, 6);
    expect(n(by('Cost performance index (CPI)'))).toBeCloseTo(ev / ac, 10);
    expect(n(by('Estimate at completion (EAC = BAC / CPI)'))).toBeCloseTo(4_000_000 / (ev / ac), 4);
  });

  it('worked examples need no error hiding', () => {
    expect(NEW.map(k => [k, wrapped(load(k).sheet)]).filter(([, w]) => w.length)).toEqual([]);
  });
});

describe('department toolkits in plain English', () => {
  const kind = (s: string) => /template\("(\w+)", (.*)\);/.exec(translateEnglish(s).code)?.slice(1) ?? null;
  it('makes each toolkit from a sentence', () => {
    expect(kind('make a 13-week cash flow forecast with opening cash of 5 lakh')).toEqual(['cashFlow13', '{"opening":500000}']);
    expect(kind('create a bank reconciliation')?.[0]).toBe('bankReconciliation');
    expect(kind('build a payables ageing report')?.[0]).toBe('payablesAgeing');
    expect(kind('make an IFRS 16 lease schedule paying 50000 for 5 years at 9%')).toEqual(['leaseSchedule', '{"payment":50000,"termMonths":60,"rate":0.09}']);
    expect(kind('set up a month-end close checklist')?.[0]).toBe('monthEndClose');
    expect(kind('make an attrition tracker')?.[0]).toBe('headcount');
    expect(kind('create a payroll register')?.[0]).toBe('payroll');
    expect(kind('build a sales pipeline tracker with a quota of 50 lakh')).toEqual(['salesPipeline', '{"quota":5000000}']);
    expect(kind('make a commission calculator')?.[0]).toBe('commission');
    expect(kind('create a SaaS metrics sheet')?.[0]).toBe('saasMetrics');
    expect(kind('make a marketing ROI tracker')?.[0]).toBe('marketingRoi');
    expect(kind('make an inventory planning sheet at 98% service level')).toEqual(['inventoryPlanning', '{"serviceLevel":0.98}']);
    expect(kind('create a vendor scorecard')?.[0]).toBe('vendorScorecard');
    expect(kind('make a project tracker with earned value')?.[0]).toBe('projectTracker');
  });
  it('leaves charts and pivots of open data alone', () => {
    expect(kind('make a chart of pipeline by stage')).toBeNull();
    expect(kind('make a pivot of payroll by department')).toBeNull();
  });
});
