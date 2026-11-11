// Ready-made financial models, built as ordinary sheets of live formulas:
// change any blue input and everything downstream recalculates.
//
//   loan            loan amortization schedule, principal and interest split
//   dcf             discounted cash flow valuation with WACC, terminal value,
//                   Bear / Base / Bull scenario switch and a sensitivity table
//   depreciation    straight-line, declining balance, double declining,
//                   sum-of-years' digits and MACRS side by side
//   threeStatement  income statement, balance sheet and cash flow, linked and balancing
//   capTable        cap table with seed and Series A rounds, and an exit waterfall
//
// Analysis tools for accountants, company secretaries and analysts:
//
//   ratioAnalysis      liquidity, profitability, leverage and efficiency ratios, two years
//   breakEven          break-even and cost-volume-profit analysis with a profit table
//   budgetVariance     budget against actual with favourable / adverse flags
//   gstSummary         GST invoice register (India) with CGST, SGST, IGST and a rate-wise summary
//   receivablesAgeing  receivables ageing into Not due, 0-30, 31-60, 61-90 and 90+ day buckets
//   capitalBudgeting   NPV, IRR, MIRR, profitability index and payback periods
//
// Inputs follow the usual modelling colours: blue text on a light yellow fill.
// Templates start blank: an input cell holds a number only when the person
// gave it (in the dialog, an English command or a macro). Nothing is made up.
// Formulas that cannot work out yet show nothing instead of an error.
// `example: true` fills a worked example, used by the tests.

import type { CellStyle, Raw, Sheet } from '../types';
import { newId } from '../address';
import { Builder, A, pick, TITLE, NOTE, SECTION, HEAD, TOTAL, SUBTOTAL, NUM, NUM2, PCT, DATE, MULT } from './builder';
import { cashFlow13Template, bankReconciliationTemplate, payablesAgeingTemplate, leaseScheduleTemplate, monthEndCloseTemplate, type CashFlow13Options, type LeaseOptions, type MonthEndCloseOptions } from './toolkits';
import { headcountTemplate, payrollTemplate, salesPipelineTemplate, commissionTemplate, marketingRoiTemplate, saasMetricsTemplate, inventoryPlanningTemplate, vendorScorecardTemplate, projectTrackerTemplate, type HeadcountOptions, type SalesPipelineOptions, type SaasMetricsOptions, type InventoryPlanningOptions, type ProjectTrackerOptions } from './departments';
export { NUM, NUM2 } from './builder';

export type TemplateKind = 'loan' | 'dcf' | 'depreciation' | 'threeStatement' | 'capTable'
  | 'ratioAnalysis' | 'breakEven' | 'budgetVariance' | 'gstSummary' | 'receivablesAgeing' | 'capitalBudgeting'
  | 'cashFlow13' | 'bankReconciliation' | 'payablesAgeing' | 'leaseSchedule' | 'monthEndClose'
  | 'headcount' | 'payroll' | 'salesPipeline' | 'commission' | 'marketingRoi' | 'saasMetrics' | 'inventoryPlanning' | 'vendorScorecard' | 'projectTracker';

/**
 * `model`: a financial model; `analysis`: an everyday analysis tool (ratios, GST, ageing and so on);
 * `treasury`: cash, bank and month-end close; the rest are the other departments' toolkits.
 */
export type TemplateGroup = 'model' | 'analysis' | 'treasury' | 'hr' | 'sales' | 'marketing' | 'operations' | 'projects';
export const TEMPLATE_GROUPS: { group: TemplateGroup; label: string; finance: boolean }[] = [
  { group: 'model', label: 'Financial models', finance: true },
  { group: 'analysis', label: 'Analysis tools', finance: true },
  { group: 'treasury', label: 'Treasury and close', finance: true },
  { group: 'hr', label: 'HR and people', finance: false },
  { group: 'sales', label: 'Sales and revenue', finance: false },
  { group: 'marketing', label: 'Marketing', finance: false },
  { group: 'operations', label: 'Operations and procurement', finance: false },
  { group: 'projects', label: 'Projects', finance: false },
];

export const TEMPLATES: { kind: TemplateKind; name: string; title: string; about: string; group: TemplateGroup }[] = [
  { kind: 'threeStatement', name: '3-Statement Model', title: '3-statement financial model', about: 'Income statement, balance sheet and cash flow for five years, linked so the balance sheet always balances.', group: 'model' },
  { kind: 'dcf', name: 'DCF Valuation', title: 'DCF valuation', about: 'Free cash flow, WACC, terminal value and value per share, with a Bear, Base and Bull switch and a WACC by growth sensitivity table.', group: 'model' },
  { kind: 'loan', name: 'Loan Schedule', title: 'Loan amortization schedule', about: 'Every payment split into principal and interest, with dates, extra payments and totals.', group: 'model' },
  { kind: 'depreciation', name: 'Depreciation', title: 'Fixed asset depreciation', about: 'Straight-line, declining balance, double declining balance, sum-of-years\' digits and MACRS side by side.', group: 'model' },
  { kind: 'capTable', name: 'Cap Table', title: 'Cap table and exit waterfall', about: 'Ownership after seed and Series A rounds, and who gets what at an exit with 1x preferences.', group: 'model' },
  { kind: 'ratioAnalysis', name: 'Ratio Analysis', title: 'Financial ratio analysis', about: 'Liquidity, profitability, leverage and efficiency ratios for this year and last, with the change and whether it got better or worse.', group: 'analysis' },
  { kind: 'breakEven', name: 'Break-even', title: 'Break-even and CVP analysis', about: 'Contribution, break-even units and revenue, units for a target profit, margin of safety, operating leverage and a profit table.', group: 'analysis' },
  { kind: 'budgetVariance', name: 'Budget vs Actual', title: 'Budget vs actual variance', about: 'Revenue and cost lines with budget, actual, variance, variance % and a favourable or adverse flag, with totals.', group: 'analysis' },
  { kind: 'gstSummary', name: 'GST Summary', title: 'GST invoice summary (India)', about: 'An invoice register that splits GST into CGST and SGST (same state) or IGST (other state), with a rate-wise summary like GSTR-1 and GSTR-3B.', group: 'analysis' },
  { kind: 'receivablesAgeing', name: 'Receivables Ageing', title: 'Receivables ageing', about: 'Outstanding invoices aged as of a date into Not due, 0-30, 31-60, 61-90 and 90+ days overdue, with a bucket summary.', group: 'analysis' },
  { kind: 'capitalBudgeting', name: 'Capital Budgeting', title: 'Capital budgeting (NPV / IRR / payback)', about: 'NPV, IRR, MIRR, profitability index, simple and discounted payback for a project with up to 10 years of cash flows.', group: 'analysis' },
  { kind: 'cashFlow13', name: '13-Week Cash Flow', title: '13-week cash flow forecast', about: 'Weekly receipts and payments for a quarter, closing cash against a minimum buffer, the funding needed and whether the credit line covers it.', group: 'treasury' },
  { kind: 'bankReconciliation', name: 'Bank Reconciliation', title: 'Bank reconciliation', about: 'The cash book and the bank statement side by side, matched by amount, with deposits in transit, uncleared payments, bank-only items and the difference.', group: 'treasury' },
  { kind: 'payablesAgeing', name: 'Payables Ageing', title: 'Payables ageing and payment plan', about: 'Supplier bills aged into Not due, 0-30, 31-60, 61-90 and 90+ days, and the cash needed for what falls due in the next 7 and 30 days.', group: 'treasury' },
  { kind: 'leaseSchedule', name: 'Lease Schedule', title: 'Lease accounting (IFRS 16 / ASC 842)', about: 'Lease liability at present value, right-of-use asset, interest, depreciation, the current and non-current split, and the journal entries.', group: 'treasury' },
  { kind: 'monthEndClose', name: 'Month-End Close', title: 'Month-end close checklist', about: 'The usual close tasks with owners, reviewers, working-day deadlines, status, days late and progress by area.', group: 'treasury' },
  { kind: 'headcount', name: 'Headcount & Attrition', title: 'Headcount and attrition', about: 'Monthly headcount bridge with hires and leavers, attrition, voluntary attrition, hire rate, retention and the cost of attrition.', group: 'hr' },
  { kind: 'payroll', name: 'Payroll Register', title: 'Payroll register', about: 'Basic pay, allowances, overtime and bonus to gross pay, pension and tax deductions, net pay, employer cost and a cost by department.', group: 'hr' },
  { kind: 'salesPipeline', name: 'Sales Pipeline', title: 'Sales pipeline and forecast', about: 'Deals by stage weighted by win rate, the forecast for the period, attainment against quota, the gap, pipeline coverage and win rate.', group: 'sales' },
  { kind: 'commission', name: 'Sales Commission', title: 'Sales commission calculator', about: 'Tiered commission with accelerators above quota, an optional cap, attainment, effective rate and total pay per person.', group: 'sales' },
  { kind: 'saasMetrics', name: 'SaaS Metrics', title: 'SaaS metrics (MRR, churn, NRR)', about: 'MRR bridge with new, expansion, contraction and churn, ARR, customer churn, net and gross revenue retention, quick ratio, CAC and LTV.', group: 'sales' },
  { kind: 'marketingRoi', name: 'Marketing ROI', title: 'Marketing campaign ROI', about: 'Campaign funnel from impressions to customers, cost per lead, CAC, ROAS and ROI by campaign and channel, with LTV to CAC and payback.', group: 'marketing' },
  { kind: 'inventoryPlanning', name: 'Inventory Planning', title: 'Inventory planning (EOQ and reorder points)', about: 'Economic order quantity, safety stock for a service level, reorder points with what to order now, days of cover and ABC classes.', group: 'operations' },
  { kind: 'vendorScorecard', name: 'Vendor Scorecard', title: 'Vendor scorecard', about: 'Weighted supplier scores for quality, delivery, price, responsiveness and risk, with ratings, ranks and spend at risk.', group: 'operations' },
  { kind: 'projectTracker', name: 'Project Tracker', title: 'Project tracker (earned value)', about: 'Tasks with dates, budget, % complete and actual cost, planned and earned value, SPI, CPI, estimate at completion and overdue tasks.', group: 'projects' },
];

/** Fill a worked example instead of leaving inputs blank (tests and demos only). */
interface Example { example?: boolean }
export interface LoanOptions extends Example { amount?: number; rate?: number; years?: number; perYear?: number; start?: number; extra?: number }
export interface DcfOptions extends Example { revenue?: number; growth?: number; margin?: number; wacc?: number; terminalGrowth?: number; netDebt?: number; shares?: number }
export interface DepreciationOptions extends Example { cost?: number; salvage?: number; life?: number; macrsClass?: 3 | 5 | 7 | 10 | 15 | 20 }
export interface ThreeStatementOptions extends Example { revenue?: number; growth?: number }
export interface CapTableOptions extends Example { exit?: number }
export type RatioAnalysisOptions = Example;
export interface BreakEvenOptions extends Example { price?: number; variableCost?: number; fixedCosts?: number; targetProfit?: number; units?: number }
export type BudgetVarianceOptions = Example;
export type GstSummaryOptions = Example;
export interface ReceivablesAgeingOptions extends Example { asOf?: number }
export interface CapitalBudgetingOptions extends Example { investment?: number; discountRate?: number; reinvestRate?: number }
export type TemplateOptions = LoanOptions & DcfOptions & DepreciationOptions & ThreeStatementOptions & CapTableOptions
  & BreakEvenOptions & ReceivablesAgeingOptions & CapitalBudgetingOptions
  & CashFlow13Options & LeaseOptions & MonthEndCloseOptions & HeadcountOptions & SalesPipelineOptions & SaasMetricsOptions
  & InventoryPlanningOptions & ProjectTrackerOptions;


// ── loan amortization ───────────────────────────────────────────────────

export function loanTemplate(o: LoanOptions = {}, name = 'Loan Schedule'): Sheet {
  const b = new Builder();
  const amount = pick(o.amount, 5_000_000, o), rate = pick(o.rate, 0.085, o), years = pick(o.years, 20, o);
  // monthly is the norm once a loan has been described; a blank template leaves it to the person
  const perYear = o.perYear ?? (o.example || amount !== null || rate !== null || years !== null ? 12 : null);
  const start = pick(o.start, 46113, o);   // 01-04-2026
  b.put(0, 0, 'Loan amortization schedule', TITLE);
  b.put(1, 0, 'Fill in the blue cells. Every other number is a formula.', NOTE);
  const L = ['Loan amount', 'Annual interest rate', 'Term (years)', 'Payments per year', 'First payment date', 'Extra payment each period'];
  const V: [number | null, string][] = [[amount, NUM], [rate, '0.00%'], [years, '0'], [perYear, '0'], [start, DATE], [o.extra ?? null, NUM]];
  L.forEach((l, i) => { b.put(3 + i, 0, l); b.input(3 + i, 1, V[i][0], V[i][1]); });
  const [AMT, RATE, YRS, PPY, START, EXTRA] = [3, 4, 5, 6, 7, 8].map(r => A(r, 1, true));
  b.put(3, 3, 'Number of payments'); b.put(3, 4, `=${YRS}*${PPY}`, { nf: '0' });
  b.put(4, 3, 'Scheduled payment'); b.put(4, 4, `=PMT(${RATE}/${PPY},${YRS}*${PPY},-${AMT})`, { nf: NUM2, b: true });
  b.put(5, 3, 'Total interest'); b.put(6, 3, 'Total paid'); b.put(7, 3, 'Last payment date'); b.put(8, 3, 'Interest saved by extra payments');
  const head = 10, first = 11;
  // without a term yet, leave room for 30 years of monthly payments
  const n = years !== null && perYear !== null ? Math.max(1, Math.min(1200, Math.round(years * perYear))) : 360;
  const rowsWanted = Math.max(n, 12);
  const last = first + rowsWanted - 1;
  ['Period', 'Payment date', 'Opening balance', 'Payment', 'Interest', 'Principal', 'Extra payment', 'Closing balance', 'Cumulative interest'].forEach((h, c) => b.put(head, c, h, { ...HEAD, ha: c < 2 ? 'left' : 'right' }));
  for (let r = first; r <= last; r++) {
    const p = A(r, 0), prevClose = r === first ? AMT : A(r - 1, 7);
    const live = `AND(${p}<=${YRS}*${PPY},${prevClose}>0.005)`;
    b.put(r, 0, r === first ? 1 : `=${A(r - 1, 0)}+1`, { nf: '0', ha: 'left' });
    b.put(r, 1, `=IF(AND(${live},${START}<>""),IF(MOD(12,${PPY})=0,EDATE(${START},(${p}-1)*12/${PPY}),${START}+ROUND((${p}-1)*365/${PPY},0)),"")`, { nf: DATE });
    b.put(r, 2, `=IF(${live},${prevClose},0)`, { nf: NUM2 });
    b.put(r, 3, `=IF(${live},MIN(${A(4, 4, true)},${A(r, 2)}+${A(r, 4)}),0)`, { nf: NUM2 });
    b.put(r, 4, `=IF(${live},${A(r, 2)}*${RATE}/${PPY},0)`, { nf: NUM2 });
    b.put(r, 5, `=IF(${live},${A(r, 3)}-${A(r, 4)},0)`, { nf: NUM2 });
    b.put(r, 6, `=IF(${live},MIN(N(${EXTRA}),${A(r, 2)}-${A(r, 5)}),0)`, { nf: NUM2 });
    b.put(r, 7, `=IF(${live},${A(r, 2)}-${A(r, 5)}-${A(r, 6)},${r === first ? AMT : A(r - 1, 7)})`, { nf: NUM2 });
    b.put(r, 8, r === first ? `=${A(r, 4)}` : `=${A(r - 1, 8)}+${A(r, 4)}`, { nf: NUM2 });
  }
  b.put(5, 4, `=SUM(${A(first, 4)}:${A(last, 4)})`, { nf: NUM2 });
  b.put(6, 4, `=SUM(${A(first, 3)}:${A(last, 3)})+SUM(${A(first, 6)}:${A(last, 6)})`, { nf: NUM2 });
  b.put(7, 4, `=IF(COUNT(${A(first, 1)}:${A(last, 1)})=0,"",MAX(${A(first, 1)}:${A(last, 1)}))`, { nf: DATE });
  b.put(8, 4, `=MAX(0,${A(4, 4, true)}*${YRS}*${PPY}-${AMT}-${A(5, 4)})`, { nf: NUM2 });
  const tot = last + 1;
  b.put(tot, 0, 'Total');
  b.put(tot, 3, `=SUM(${A(first, 3)}:${A(last, 3)})`, { nf: NUM2 });
  b.put(tot, 4, `=SUM(${A(first, 4)}:${A(last, 4)})`, { nf: NUM2 });
  b.put(tot, 5, `=SUM(${A(first, 5)}:${A(last, 5)})`, { nf: NUM2 });
  b.put(tot, 6, `=SUM(${A(first, 6)}:${A(last, 6)})`, { nf: NUM2 });
  b.styleRow(tot, 0, 8, TOTAL);
  b.put(tot + 2, 0, `Rows cover ${rowsWanted} payments. Shorter terms and extra payments end the schedule early; for a longer term, build the template again.`, NOTE);
  return b.sheet(name, { 0: 150, 1: 110, 2: 130, 3: 150, 4: 120, 5: 120, 6: 120, 7: 130, 8: 140 });
}

// ── DCF ─────────────────────────────────────────────────────────────────

export function dcfTemplate(o: DcfOptions = {}, name = 'DCF Valuation'): Sheet {
  const b = new Builder();
  b.put(0, 0, 'Discounted cash flow (DCF) valuation', TITLE);
  b.put(1, 0, 'Fill in the blue cells. Pick a scenario in B4; the selected column feeds the model.', NOTE);
  b.put(3, 0, 'Scenario', { b: true });
  b.input(3, 1, 'Base');
  b.validations.push({ id: newId('dv'), range: { r1: 3, c1: 1, r2: 3, c2: 1 }, rule: { kind: 'list', source: 'Bear,Base,Bull' }, allowBlank: false, strict: true, inputMessage: 'Pick Bear, Base or Bull' });
  b.put(5, 0, 'Operating assumptions', HEAD); ['Selected', 'Bear', 'Base', 'Bull'].forEach((h, i) => b.put(5, 1 + i, h, HEAD));
  // only the base case takes what was given; bear and bull stay for the person to set
  const g = pick(o.growth, 0.08, o), m = pick(o.margin, 0.22, o);
  const ex = (v: number[]) => (o.example ? v : [null, null, null]);
  const ops: [string, (number | null)[], string][] = [
    ['Revenue growth', o.example ? [0.04, 0.08, 0.12] : [null, g, null], PCT],
    ['EBITDA margin', o.example ? [0.18, 0.22, 0.25] : [null, m, null], PCT],
    ['D&A, % of revenue', ex([0.04, 0.04, 0.04]), PCT],
    ['Capex, % of revenue', ex([0.06, 0.05, 0.05]), PCT],
    ['Working capital, % of revenue growth', ex([0.12, 0.1, 0.08]), PCT],
    ['Tax rate', ex([0.25, 0.25, 0.25]), PCT],
  ];
  ops.forEach(([l, vals, nf], i) => {
    const r = 6 + i;
    b.put(r, 0, l);
    vals.forEach((v, j) => b.input(r, 2 + j, v, nf));
    b.put(r, 1, `=INDEX(${A(r, 2)}:${A(r, 4)},MATCH($B$4,$C$6:$E$6,0))`, { nf, b: true });
  });
  const [GROW, MARGIN, DA, CAPEX, NWC, TAX] = [6, 7, 8, 9, 10, 11].map(r => A(r, 1, true));
  b.put(13, 0, 'Discount rate (WACC)', HEAD); b.styleRow(13, 1, 4, HEAD);
  const wacc: [string, Raw, string, boolean][] = [
    ['Risk-free rate', pick(undefined, 0.07, o), PCT, true],
    ['Beta', pick(undefined, 1.1, o), '0.00', true],
    ['Equity risk premium', pick(undefined, 0.06, o), PCT, true],
    ['Cost of equity', '=B15+B16*B17', PCT, false],
    ['Pre-tax cost of debt', pick(undefined, 0.09, o), PCT, true],
    ['After-tax cost of debt', `=B19*(1-${TAX})`, PCT, false],
    ['Debt, % of capital', pick(undefined, 0.3, o), PCT, true],
    ['WACC', '=B18*(1-B21)+B20*B21', '0.00%', false],
  ];
  wacc.forEach(([l, v, nf, isIn], i) => { b.put(14 + i, 0, l); if (isIn) b.input(14 + i, 1, v, nf); else b.put(14 + i, 1, v, { nf, b: l === 'WACC' }); });
  if (o.wacc !== undefined) { b.input(21, 1, o.wacc, '0.00%'); b.notes['21:1'] = 'Typed in. Clear this cell and enter =B18*(1-B21)+B20*B21 to build WACC from its parts.'; }
  b.put(23, 0, 'Valuation inputs', HEAD); b.styleRow(23, 1, 4, HEAD);
  const vin: [string, number | null, string][] = [['Terminal growth rate', pick(o.terminalGrowth, 0.04, o), PCT], ['Base year revenue', pick(o.revenue, 1000, o), NUM], ['Net debt', pick(o.netDebt, 300, o), NUM], ['Shares outstanding', pick(o.shares, 100, o), NUM]];
  vin.forEach(([l, v, nf], i) => { b.put(24 + i, 0, l); b.input(24 + i, 1, v, nf); });
  const [TG, REV0, NETDEBT, SHARES, WACC] = ['$B$25', '$B$26', '$B$27', '$B$28', '$B$22'];
  // projection
  const H = 30, Y0 = 1, Y5 = 6;
  b.put(H, 0, 'Free cash flow', HEAD);
  for (let c = Y0; c <= Y5; c++) b.put(H, c, c - 1, { ...HEAD, nf: c === Y0 ? '"Base year"' : '"Year "0' });
  const L = ['Revenue', 'EBITDA', 'Depreciation and amortisation', 'EBIT', 'Tax on EBIT', 'NOPAT', 'Add back D&A', 'Less capex', 'Less increase in working capital', 'Free cash flow', 'Discount factor', 'Present value of FCF'];
  L.forEach((l, i) => b.put(H + 1 + i, 0, l));
  const R = (i: number) => H + 1 + i;   // row of line i
  for (let c = Y0; c <= Y5; c++) {
    const col = (i: number) => A(R(i), c), prev = (i: number) => A(R(i), c - 1);
    b.put(R(0), c, c === Y0 ? `=${REV0}` : `=${prev(0)}*(1+${GROW})`, { nf: NUM });
    b.put(R(1), c, `=${col(0)}*${MARGIN}`, { nf: NUM });
    b.put(R(2), c, `=${col(0)}*${DA}`, { nf: NUM });
    b.put(R(3), c, `=${col(1)}-${col(2)}`, { nf: NUM, ...SUBTOTAL });
    if (c === Y0) continue;
    b.put(R(4), c, `=MAX(0,${col(3)})*${TAX}`, { nf: NUM });
    b.put(R(5), c, `=${col(3)}-${col(4)}`, { nf: NUM, ...SUBTOTAL });
    b.put(R(6), c, `=${col(2)}`, { nf: NUM });
    b.put(R(7), c, `=${col(0)}*${CAPEX}`, { nf: NUM });
    b.put(R(8), c, `=(${col(0)}-${prev(0)})*${NWC}`, { nf: NUM });
    b.put(R(9), c, `=${col(5)}+${col(6)}-${col(7)}-${col(8)}`, { nf: NUM, ...TOTAL });
    b.put(R(10), c, `=1/(1+${WACC})^${A(H, c)}`, { nf: '0.0000' });
    b.put(R(11), c, `=${col(9)}*${col(10)}`, { nf: NUM });
  }
  const V0 = R(12) + 1;
  b.put(V0, 0, 'Valuation', HEAD); b.styleRow(V0, 1, 2, HEAD);
  const val: [string, string, string, CellStyle?][] = [
    ['Sum of PV of free cash flow', `=SUM(${A(R(11), 2)}:${A(R(11), Y5)})`, NUM],
    ['Terminal value (Gordon growth)', `=${A(R(9), Y5)}*(1+${TG})/(${WACC}-${TG})`, NUM],
    ['PV of terminal value', `=${A(V0 + 2, 1)}*${A(R(10), Y5)}`, NUM],
    ['Enterprise value', `=${A(V0 + 1, 1)}+${A(V0 + 3, 1)}`, NUM, SUBTOTAL],
    ['Less net debt', `=${NETDEBT}`, NUM],
    ['Equity value', `=${A(V0 + 4, 1)}-${A(V0 + 5, 1)}`, NUM, SUBTOTAL],
    ['Value per share', `=${A(V0 + 6, 1)}/${SHARES}`, NUM2, TOTAL],
    ['Terminal value, % of enterprise value', `=${A(V0 + 3, 1)}/${A(V0 + 4, 1)}`, PCT],
    ['Implied EV / EBITDA (year 1)', `=${A(V0 + 4, 1)}/${A(R(1), 2)}`, MULT],
  ];
  val.forEach(([l, f, nf, st], i) => { b.put(V0 + 1 + i, 0, l); b.put(V0 + 1 + i, 1, f, { nf, ...(st ?? {}) }); });
  const PER_SHARE = A(V0 + 7, 1);
  // sensitivity: value per share by WACC (down) and terminal growth (across)
  const S = V0 + 11;
  b.put(S, 0, 'Sensitivity: value per share', HEAD); b.styleRow(S, 1, 6, HEAD);
  b.put(S + 1, 0, 'WACC down, terminal growth across', NOTE);
  b.put(S + 1, 1, `=${PER_SHARE}`, { nf: NUM2, fc: '#94a3b8' });
  [0.03, 0.035, 0.04, 0.045, 0.05].forEach((v, j) => b.input(S + 1, 2 + j, pick(undefined, v, o), PCT));
  [0.09, 0.1, 0.11, 0.12, 0.13].forEach((v, i) => b.input(S + 2 + i, 1, pick(undefined, v, o), PCT));
  b.put(S + 2, 2, `=TABLE(${A(24, 1)},${A(21, 1)})`, { nf: NUM2 });
  for (let i = 0; i < 5; i++) for (let j = 0; j < 5; j++) if (i || j) b.style(S + 2 + i, 2 + j, { nf: NUM2 });
  b.put(S + 8, 0, 'The table is a live =TABLE() data table. Type the growth rates across and the WACC values down, and it fills in.', NOTE);
  return b.sheet(name, { 0: 260, 1: 110, 2: 100, 3: 100, 4: 100, 5: 100, 6: 100 });
}

// ── depreciation ────────────────────────────────────────────────────────

const MACRS: Record<number, number[]> = {
  3: [33.33, 44.45, 14.81, 7.41],
  5: [20, 32, 19.2, 11.52, 11.52, 5.76],
  7: [14.29, 24.49, 17.49, 12.49, 8.93, 8.92, 8.93, 4.46],
  10: [10, 18, 14.4, 11.52, 9.22, 7.37, 6.55, 6.55, 6.56, 6.55, 3.28],
  15: [5, 9.5, 8.55, 7.7, 6.93, 6.23, 5.9, 5.9, 5.91, 5.9, 5.91, 5.9, 5.91, 5.9, 5.91, 2.95],
  20: [3.75, 7.219, 6.677, 6.177, 5.713, 5.285, 4.888, 4.522, 4.462, 4.461, 4.462, 4.461, 4.462, 4.461, 4.462, 4.461, 4.462, 4.461, 4.462, 4.461, 2.231],
};

export function depreciationTemplate(o: DepreciationOptions = {}, name = 'Depreciation'): Sheet {
  const b = new Builder();
  const given = pick(o.life, 5, o);
  const life = given === null ? null : Math.max(1, Math.min(50, Math.round(given)));
  const cls = pick(o.macrsClass, 5, o);
  b.put(0, 0, 'Fixed asset depreciation schedule', TITLE);
  b.put(1, 0, 'Fill in the blue cells. MACRS uses the IRS half-year table and ignores salvage value. A factor of 2 is double declining balance.', NOTE);
  const ins: [string, number | null, string][] = [['Asset cost', pick(o.cost, 100000, o), NUM], ['Salvage value', pick(o.salvage, 10000, o), NUM], ['Useful life (years)', life, '0'], ['Declining balance factor', 2, '0.0'], ['MACRS class (3, 5, 7, 10, 15 or 20)', cls, '0']];
  ins.forEach(([l, v, nf], i) => { b.put(3 + i, 0, l); b.input(3 + i, 1, v, nf); });
  b.validations.push({ id: newId('dv'), range: { r1: 7, c1: 1, r2: 7, c2: 1 }, rule: { kind: 'list', source: '3,5,7,10,15,20' }, allowBlank: false, strict: true });
  const [COST, SALV, LIFE, FACTOR, CLASS] = ['$B$4', '$B$5', '$B$6', '$B$7', '$B$8'];
  const H = 10, first = 11;
  // without a life or class yet, leave room for the longest MACRS class
  const years = life === null && cls === null ? 21 : Math.max(life ?? 0, (cls ?? 0) + 1, 6);
  const last = first + years - 1;
  ['Year', 'Straight-line', 'Declining balance', 'Double declining (to SL)', 'Sum-of-years\' digits', 'MACRS rate', 'MACRS', 'Book value (SL)', 'Book value (DDB)'].forEach((h, c) => b.put(H, c, h, { ...HEAD, ha: c ? 'right' : 'left', wrap: true }));
  // MACRS rate table off to the right, for INDEX/MATCH
  const T = 11;   // column L
  b.put(H, T, 'MACRS table (% of cost)', { ...HEAD, ha: 'left' });
  const classes = [3, 5, 7, 10, 15, 20];
  classes.forEach((k, j) => b.put(H + 1, T + 1 + j, k, { ...HEAD, nf: '0"-yr"' }));
  for (let y = 1; y <= 21; y++) {
    b.put(H + 1 + y, T, y, { nf: '"Year "0' });
    classes.forEach((k, j) => { const v = MACRS[k][y - 1]; if (v !== undefined) b.put(H + 1 + y, T + 1 + j, v, { nf: '0.000' }); });
  }
  const TBL = `${A(H + 2, T + 1, true)}:${A(H + 22, T + 6, true)}`, CLS = `${A(H + 1, T + 1, true)}:${A(H + 1, T + 6, true)}`;
  for (let r = first; r <= last; r++) {
    const y = A(r, 0);
    b.put(r, 0, r === first ? 1 : `=${A(r - 1, 0)}+1`, { nf: '0', ha: 'left' });
    b.put(r, 1, `=IF(${y}<=${LIFE},SLN(${COST},${SALV},${LIFE}),0)`, { nf: NUM });
    b.put(r, 2, `=IF(${y}<=${LIFE},DB(${COST},${SALV},${LIFE},${y}),0)`, { nf: NUM });
    b.put(r, 3, `=IF(${y}<=${LIFE},VDB(${COST},${SALV},${LIFE},${y}-1,${y},${FACTOR}),0)`, { nf: NUM });
    b.put(r, 4, `=IF(${y}<=${LIFE},SYD(${COST},${SALV},${LIFE},${y}),0)`, { nf: NUM });
    b.put(r, 5, `=IFERROR(INDEX(${TBL},${y},MATCH(${CLASS},${CLS},0))/100,0)`, { nf: '0.00%' });
    b.put(r, 6, `=${COST}*${A(r, 5)}`, { nf: NUM });
    b.put(r, 7, `=${COST}-SUM($B$${first + 1}:${A(r, 1)})`, { nf: NUM });
    b.put(r, 8, `=${COST}-SUM($D$${first + 1}:${A(r, 3)})`, { nf: NUM });
  }
  const tot = last + 1;
  b.put(tot, 0, 'Total');
  for (const c of [1, 2, 3, 4, 6]) b.put(tot, c, `=SUM(${A(first, c)}:${A(last, c)})`, { nf: NUM });
  b.put(tot, 5, `=SUM(${A(first, 5)}:${A(last, 5)})`, { nf: '0.00%' });
  b.styleRow(tot, 0, 8, TOTAL);
  b.put(tot + 1, 0, 'Should equal cost less salvage (MACRS: cost)', NOTE);
  b.put(tot + 1, 1, `=${COST}-${SALV}`, { nf: NUM, ...NOTE });
  return b.sheet(name, { 0: 230, 1: 110, 2: 120, 3: 140, 4: 130, 5: 90, 6: 110, 7: 120, 8: 120, 9: 30, 10: 30, 11: 150 });
}

// ── 3-statement model ───────────────────────────────────────────────────

export function threeStatementTemplate(o: ThreeStatementOptions = {}, name = '3-Statement Model'): Sheet {
  const b = new Builder();
  b.put(0, 0, 'Three-statement financial model', TITLE);
  b.put(1, 0, 'Fill in the blue cells. The income statement, balance sheet and cash flow are linked; the check row stays at zero.', NOTE);
  const C0 = 2, CN = 7;   // Year 0 (actual) in column C, years 1 to 5 in D to H
  const yearHead = (r: number, label: string) => {
    b.put(r, 0, label, SECTION); b.styleRow(r, 1, CN, SECTION);
    for (let c = C0; c <= CN; c++) b.put(r, c, c - C0, { ...SECTION, ha: 'right', nf: c === C0 ? '"Actual"' : '"Year "0' });
  };
  // assumptions
  b.put(3, 0, 'Assumptions', SECTION); b.styleRow(3, 1, CN, SECTION);
  const X = (v: number) => pick(undefined, v, o);
  const asm: [string, number | null, string][] = [
    ['Revenue growth', pick(o.growth, 0.1, o), PCT], ['Cost of sales, % of revenue', X(0.55), PCT], ['Operating expenses, % of revenue', X(0.2), PCT],
    ['Depreciation, % of opening PP&E', X(0.1), PCT], ['Capex, % of revenue', X(0.08), PCT], ['Tax rate', X(0.25), PCT],
    ['Receivable days', X(45), '0'], ['Inventory days', X(60), '0'], ['Payable days', X(40), '0'],
    ['Interest rate on debt', X(0.09), PCT], ['Debt repaid each year', X(50), NUM], ['Dividend payout, % of profit', X(0.3), PCT],
    ['Interest rate on cash', X(0.04), PCT], ['Interest on average balances (1 yes, 0 opening)', 0, '0'],
  ];
  asm.forEach(([l, v, nf], i) => { b.put(4 + i, 0, l); b.input(4 + i, 1, v, nf); });
  b.notes[`${4 + 13}:1`] = 'Set to 1 to charge interest on average debt and earn it on average cash. Interest on average cash is circular, so turn on iterative calculation (Finance tab, Iterative calculation) first.';
  const [GR, COGS, OPEX, DEP, CAPEX, TAX, ARD, INVD, APD, IRD, REPAY, PAYOUT, IRC, AVG] = Array.from({ length: 14 }, (_, i) => `$B$${5 + i}`);
  // income statement
  const IS = 19;
  yearHead(IS, 'Income statement');
  const isL = ['Revenue', 'Cost of sales', 'Gross profit', 'Operating expenses', 'EBITDA', 'Depreciation', 'EBIT', 'Interest expense', 'Interest income', 'Profit before tax', 'Tax', 'Net income'];
  isL.forEach((l, i) => b.put(IS + 1 + i, 0, l));
  const ir = (i: number) => IS + 1 + i;
  // balance sheet
  const BS = ir(isL.length) + 1;
  yearHead(BS, 'Balance sheet');
  const bsL = ['Cash', 'Receivables', 'Inventory', 'Property, plant and equipment', 'Total assets', 'Payables', 'Debt', 'Share capital', 'Retained earnings', 'Total liabilities and equity', 'Check (should be zero)'];
  bsL.forEach((l, i) => b.put(BS + 1 + i, 0, l));
  const br = (i: number) => BS + 1 + i;
  // cash flow
  const CF = br(bsL.length) + 1;
  yearHead(CF, 'Cash flow statement');
  const cfL = ['Net income', 'Add depreciation', 'Change in receivables', 'Change in inventory', 'Change in payables', 'Cash from operations', 'Capex', 'Cash from investing', 'Debt repaid', 'Dividends', 'Cash from financing', 'Net change in cash', 'Opening cash', 'Closing cash'];
  cfL.forEach((l, i) => b.put(CF + 1 + i, 0, l));
  const cr = (i: number) => CF + 1 + i;
  // year 0 actuals
  b.input(ir(0), C0, pick(o.revenue, 1000, o), NUM);
  b.put(ir(1), C0, `=${A(ir(0), C0)}*${COGS}`, { nf: NUM });
  const open: [number, number][] = [[0, 200], [1, 150], [2, 120], [3, 800], [5, 100], [6, 500], [7, 400]];
  open.forEach(([i, v]) => b.input(br(i), C0, X(v), NUM));
  b.put(br(8), C0, `=${A(br(4), C0)}-${A(br(5), C0)}-${A(br(6), C0)}-${A(br(7), C0)}`, { nf: NUM });
  b.put(br(4), C0, `=SUM(${A(br(0), C0)}:${A(br(3), C0)})`, { nf: NUM, ...SUBTOTAL });
  b.put(br(9), C0, `=SUM(${A(br(5), C0)}:${A(br(8), C0)})`, { nf: NUM, ...SUBTOTAL });
  b.put(br(10), C0, `=ROUND(${A(br(4), C0)}-${A(br(9), C0)},6)`, { nf: NUM, fc: '#16a34a' });
  b.put(ir(2), C0, `=${A(ir(0), C0)}-${A(ir(1), C0)}`, { nf: NUM, ...SUBTOTAL });
  for (let c = C0 + 1; c <= CN; c++) {
    const I = (i: number) => A(ir(i), c), B = (i: number) => A(br(i), c), Bp = (i: number) => A(br(i), c - 1), F = (i: number) => A(cr(i), c);
    // income statement
    b.put(ir(0), c, `=${A(ir(0), c - 1)}*(1+${GR})`, { nf: NUM });
    b.put(ir(1), c, `=${I(0)}*${COGS}`, { nf: NUM });
    b.put(ir(2), c, `=${I(0)}-${I(1)}`, { nf: NUM, ...SUBTOTAL });
    b.put(ir(3), c, `=${I(0)}*${OPEX}`, { nf: NUM });
    b.put(ir(4), c, `=${I(2)}-${I(3)}`, { nf: NUM, ...SUBTOTAL });
    b.put(ir(5), c, `=${Bp(3)}*${DEP}`, { nf: NUM });
    b.put(ir(6), c, `=${I(4)}-${I(5)}`, { nf: NUM, ...SUBTOTAL });
    b.put(ir(7), c, `=${IRD}*IF(${AVG}=1,(${Bp(6)}+${B(6)})/2,${Bp(6)})`, { nf: NUM });
    b.put(ir(8), c, `=${IRC}*IF(${AVG}=1,(${Bp(0)}+${B(0)})/2,${Bp(0)})`, { nf: NUM });
    b.put(ir(9), c, `=${I(6)}-${I(7)}+${I(8)}`, { nf: NUM, ...SUBTOTAL });
    b.put(ir(10), c, `=MAX(0,${I(9)})*${TAX}`, { nf: NUM });
    b.put(ir(11), c, `=${I(9)}-${I(10)}`, { nf: NUM, ...TOTAL });
    // balance sheet
    b.put(br(0), c, `=${F(13)}`, { nf: NUM });
    b.put(br(1), c, `=${I(0)}*${ARD}/365`, { nf: NUM });
    b.put(br(2), c, `=${I(1)}*${INVD}/365`, { nf: NUM });
    b.put(br(3), c, `=${Bp(3)}+${I(0)}*${CAPEX}-${I(5)}`, { nf: NUM });
    b.put(br(4), c, `=SUM(${B(0)}:${B(3)})`, { nf: NUM, ...SUBTOTAL });
    b.put(br(5), c, `=${I(1)}*${APD}/365`, { nf: NUM });
    b.put(br(6), c, `=MAX(0,${Bp(6)}-${REPAY})`, { nf: NUM });
    b.put(br(7), c, `=${Bp(7)}`, { nf: NUM });
    b.put(br(8), c, `=${Bp(8)}+${I(11)}+${F(9)}`, { nf: NUM });
    b.put(br(9), c, `=SUM(${B(5)}:${B(8)})`, { nf: NUM, ...SUBTOTAL });
    b.put(br(10), c, `=ROUND(${B(4)}-${B(9)},6)`, { nf: NUM, fc: '#16a34a' });
    // cash flow
    b.put(cr(0), c, `=${I(11)}`, { nf: NUM });
    b.put(cr(1), c, `=${I(5)}`, { nf: NUM });
    b.put(cr(2), c, `=${Bp(1)}-${B(1)}`, { nf: NUM });
    b.put(cr(3), c, `=${Bp(2)}-${B(2)}`, { nf: NUM });
    b.put(cr(4), c, `=${B(5)}-${Bp(5)}`, { nf: NUM });
    b.put(cr(5), c, `=SUM(${F(0)}:${F(4)})`, { nf: NUM, ...SUBTOTAL });
    b.put(cr(6), c, `=-${I(0)}*${CAPEX}`, { nf: NUM });
    b.put(cr(7), c, `=${F(6)}`, { nf: NUM, ...SUBTOTAL });
    b.put(cr(8), c, `=${B(6)}-${Bp(6)}`, { nf: NUM });
    b.put(cr(9), c, `=-MAX(0,${I(11)})*${PAYOUT}`, { nf: NUM });
    b.put(cr(10), c, `=${F(8)}+${F(9)}`, { nf: NUM, ...SUBTOTAL });
    b.put(cr(11), c, `=${F(5)}+${F(7)}+${F(10)}`, { nf: NUM, ...SUBTOTAL });
    b.put(cr(12), c, `=${Bp(0)}`, { nf: NUM });
    b.put(cr(13), c, `=${F(12)}+${F(11)}`, { nf: NUM, ...TOTAL });
  }
  b.styleRow(br(9), 0, 0, { b: true }); b.styleRow(br(4), 0, 0, { b: true }); b.styleRow(ir(11), 0, 0, { b: true }); b.styleRow(cr(13), 0, 0, { b: true });
  return b.sheet(name, { 0: 300, 1: 90, 2: 100, 3: 100, 4: 100, 5: 100, 6: 100, 7: 100 });
}

// ── cap table and waterfall ─────────────────────────────────────────────

export function capTableTemplate(o: CapTableOptions = {}, name = 'Cap Table'): Sheet {
  const b = new Builder();
  b.put(0, 0, 'Cap table and exit waterfall', TITLE);
  b.put(1, 0, 'Fill in the blue cells. Preferred shares take the larger of their 1x preference and converting to common; Series A is paid before Seed.', NOTE);
  b.put(3, 0, 'Rounds', SECTION); b.styleRow(3, 1, 3, SECTION);
  ['', 'Seed', 'Series A'].forEach((h, i) => i && b.put(3, i, h, { ...SECTION, ha: 'right' }));
  const X = (v: number) => pick(undefined, v, o);
  b.put(4, 0, 'Pre-money valuation'); b.input(4, 1, X(4_000_000), NUM); b.input(4, 2, X(20_000_000), NUM);
  b.put(5, 0, 'Amount invested'); b.input(5, 1, X(1_000_000), NUM); b.input(5, 2, X(5_000_000), NUM);
  b.put(6, 0, 'Liquidation preference (x)'); b.input(6, 1, X(1), MULT); b.input(6, 2, X(1), MULT);
  b.put(7, 0, 'Shares before the round'); b.put(7, 1, '=SUM(C13:C15)', { nf: NUM }); b.put(7, 2, '=SUM(C13:C16)', { nf: NUM });
  b.put(8, 0, 'Price per share'); b.put(8, 1, '=B5/B8', { nf: '#,##0.0000' }); b.put(8, 2, '=C5/C8', { nf: '#,##0.0000' });
  b.put(9, 0, 'Post-money valuation'); b.put(9, 1, '=B5+B6', { nf: NUM }); b.put(9, 2, '=C5+C6', { nf: NUM });
  // ownership
  b.put(11, 0, 'Holder', HEAD); ['Class', 'Shares', 'Ownership', 'Invested', 'Preference'].forEach((h, i) => b.put(11, 1 + i, h, HEAD));
  const holders: [string, string, Raw, Raw, Raw][] = [
    ['Founder A', 'Common', X(4_000_000), 0, 0],
    ['Founder B', 'Common', X(3_000_000), 0, 0],
    ['Employee option pool', 'Common', X(1_000_000), 0, 0],
    ['Seed investors', 'Preferred', '=ROUND(B6/B9,0)', '=B6', '=B6*B7'],
    ['Series A investors', 'Preferred', '=ROUND(C6/C9,0)', '=C6', '=C6*C7'],
  ];
  holders.forEach(([h, cls, sh, inv, pref], i) => {
    const r = 12 + i;
    b.put(r, 0, h); b.put(r, 1, cls);
    if (typeof sh === 'string') b.put(r, 2, sh, { nf: NUM }); else b.input(r, 2, sh, NUM);
    b.put(r, 3, `=C${r + 1}/$C$18`, { nf: PCT });
    b.put(r, 4, inv, { nf: NUM }); b.put(r, 5, pref, { nf: NUM });
  });
  b.put(17, 0, 'Total'); b.put(17, 2, '=SUM(C13:C17)', { nf: NUM }); b.put(17, 3, '=SUM(D13:D17)', { nf: PCT }); b.put(17, 4, '=SUM(E13:E17)', { nf: NUM }); b.put(17, 5, '=SUM(F13:F17)', { nf: NUM });
  b.styleRow(17, 0, 5, TOTAL);
  // waterfall
  b.put(19, 0, 'Exit waterfall', SECTION); b.styleRow(19, 1, 5, SECTION);
  b.put(20, 0, 'Exit value (equity)'); b.input(20, 1, pick(o.exit, 30_000_000, o), NUM);
  b.put(21, 0, 'Series A converts to common?'); b.put(21, 1, '=D17*B21>F17', { ha: 'right' });
  b.put(22, 0, 'Series A preference paid'); b.put(22, 1, '=IF(B22,0,MIN(F17,B21))', { nf: NUM });
  b.put(23, 0, 'Seed converts to common?'); b.put(23, 1, '=D16*B21>F16', { ha: 'right' });
  b.put(24, 0, 'Seed preference paid'); b.put(24, 1, '=IF(B24,0,MIN(F16,B21-B23))', { nf: NUM });
  b.put(25, 0, 'Left for common and converted shares'); b.put(25, 1, '=B21-B23-B25', { nf: NUM });
  b.put(26, 0, 'Shares sharing what is left'); b.put(26, 1, '=SUM(C13:C15)+IF(B22,C17,0)+IF(B24,C16,0)', { nf: NUM });
  b.put(28, 0, 'Holder', HEAD); ['Payout', 'Share of exit', 'Multiple on investment'].forEach((h, i) => b.put(28, 1 + i, h, HEAD));
  const payout = [
    '=B26*C13/B27', '=B26*C14/B27', '=B26*C15/B27',
    '=IF(B24,B26*C16/B27,B25)', '=IF(B22,B26*C17/B27,B23)',
  ];
  holders.forEach(([h], i) => {
    const r = 29 + i;
    b.put(r, 0, h);
    b.put(r, 1, payout[i], { nf: NUM });
    b.put(r, 2, `=B${r + 1}/$B$21`, { nf: PCT });
    b.put(r, 3, i >= 3 ? `=IFERROR(B${r + 1}/E${13 + i},0)` : '', { nf: MULT });
  });
  b.put(34, 0, 'Total'); b.put(34, 1, '=SUM(B30:B34)', { nf: NUM }); b.put(34, 2, '=SUM(C30:C34)', { nf: PCT });
  b.styleRow(34, 0, 3, TOTAL);
  // payout at different exits, as a live one-input data table
  b.put(36, 0, 'Payout by exit value (live data table)', SECTION); b.styleRow(36, 1, 5, SECTION);
  // a one-input table: the payout formulas sit in the row above the first result, exit values run down column A
  holders.forEach(([h], j) => b.put(37, 1 + j, h, { ...HEAD, wrap: true }));
  b.put(38, 0, 'Exit value', { b: true });
  holders.forEach((_, j) => b.put(38, 1 + j, `=B${30 + j}`, { nf: NUM, fc: '#94a3b8' }));
  const exits = [5e6, 1e7, 2e7, 3e7, 5e7, 1e8];
  exits.forEach((v, i) => b.input(39 + i, 0, X(v), NUM));
  b.put(39, 1, '=TABLE(,B21)', { nf: NUM });
  for (let i = 0; i < exits.length; i++) for (let j = 0; j < holders.length; j++) if (i || j) b.style(39 + i, 1 + j, { nf: NUM });
  return b.sheet(name, { 0: 260, 1: 130, 2: 130, 3: 130, 4: 130, 5: 130 });
}

// ── ratio analysis ──────────────────────────────────────────────────────

export function ratioAnalysisTemplate(o: RatioAnalysisOptions = {}, name = 'Ratio Analysis'): Sheet {
  const b = new Builder();
  b.put(0, 0, 'Financial ratio analysis', TITLE);
  b.put(1, 0, 'Fill in the blue cells from the financial statements for this year and last. Balance sheet ratios use closing balances.', NOTE);
  // [key, label, this year, last year] (example figures in lakhs)
  const lines: [string, string, number, number][] = [
    ['rev', 'Revenue from operations', 5000, 4500],
    ['cogs', 'Cost of goods sold', 3000, 2800],
    ['opex', 'Operating expenses (excluding depreciation)', 900, 850],
    ['dep', 'Depreciation and amortisation', 200, 180],
    ['int', 'Interest (finance costs)', 100, 110],
    ['tax', 'Tax expense', 200, 140],
    ['np', 'Net profit after tax', 600, 420],
    ['ca', 'Current assets', 2200, 2000],
    ['inv', 'Inventory', 800, 750],
    ['rec', 'Trade receivables', 700, 650],
    ['cash', 'Cash and bank balances', 400, 300],
    ['cl', 'Current liabilities', 1100, 1050],
    ['pay', 'Trade payables', 500, 480],
    ['ta', 'Total assets', 6000, 5600],
    ['te', 'Total equity (net worth)', 3500, 3100],
    ['td', 'Total debt (borrowings)', 1500, 1600],
    ['ocf', 'Cash flow from operating activities', 750, 600],
  ];
  const H = 3;
  b.put(H, 0, 'Statement figures', SECTION); ['This year', 'Last year', 'Change'].forEach((h, i) => b.put(H, 1 + i, h, { ...SECTION, ha: 'right' }));
  const at: Record<string, number> = {};
  lines.forEach(([k, l, cur, prev], i) => {
    const r = H + 1 + i; at[k] = r;
    b.put(r, 0, l);
    b.input(r, 1, pick(undefined, cur, o), NUM); b.input(r, 2, pick(undefined, prev, o), NUM);
    b.put(r, 3, `=IF(OR(${A(r, 1)}="",N(${A(r, 2)})=0),"",${A(r, 1)}/${A(r, 2)}-1)`, { nf: PCT });
  });
  // worked lines
  const D0 = H + lines.length + 2;
  b.put(D0, 0, 'Worked from the figures', HEAD); b.styleRow(D0, 1, 3, HEAD);
  const derived: [string, string, (c: string) => string][] = [
    ['gp', 'Gross profit', c => `=${c}${at.rev + 1}-${c}${at.cogs + 1}`],
    ['ebitda', 'EBITDA', c => `=${c}${D0 + 2}-${c}${at.opex + 1}`],
    ['ebit', 'EBIT (operating profit)', c => `=${c}${D0 + 3}-${c}${at.dep + 1}`],
    ['ce', 'Capital employed (equity plus debt)', c => `=${c}${at.te + 1}+${c}${at.td + 1}`],
  ];
  derived.forEach(([k, l, f], i) => {
    const r = D0 + 1 + i; at[k] = r;
    b.put(r, 0, l);
    b.put(r, 1, f('B'), { nf: NUM }); b.put(r, 2, f('C'), { nf: NUM });
    b.put(r, 3, `=IF(N(${A(r, 2)})=0,"",${A(r, 1)}/${A(r, 2)}-1)`, { nf: PCT });
  });
  // ratios: [label, formula of a column letter, number format, higher is better (null: neither), how it is worked out]
  const v = (k: string) => (c: string) => `${c}${at[k] + 1}`;
  const [rev, cogs, np, ca, inv, rec, cash, cl, pay, ta, te, td, ocf, gp, ebit, ce, int] = ['rev', 'cogs', 'np', 'ca', 'inv', 'rec', 'cash', 'cl', 'pay', 'ta', 'te', 'td', 'ocf', 'gp', 'ebit', 'ce', 'int'].map(v);
  type Ratio = [string, (c: string) => string, string, boolean | null, string];
  const DAYS = '0.0';
  const groups: [string, Ratio[]][] = [
    ['Liquidity', [
      ['Current ratio', c => `=${ca(c)}/${cl(c)}`, MULT, true, 'Current assets / current liabilities'],
      ['Quick (acid-test) ratio', c => `=(${ca(c)}-${inv(c)})/${cl(c)}`, MULT, true, '(Current assets - inventory) / current liabilities'],
      ['Cash ratio', c => `=${cash(c)}/${cl(c)}`, MULT, true, 'Cash and bank / current liabilities'],
      ['Operating cash flow ratio', c => `=${ocf(c)}/${cl(c)}`, MULT, true, 'Operating cash flow / current liabilities'],
    ]],
    ['Profitability', [
      ['Gross profit margin', c => `=${gp(c)}/${rev(c)}`, PCT, true, 'Gross profit / revenue'],
      ['Operating profit margin', c => `=${ebit(c)}/${rev(c)}`, PCT, true, 'EBIT / revenue'],
      ['Net profit margin', c => `=${np(c)}/${rev(c)}`, PCT, true, 'Net profit / revenue'],
      ['Return on assets (ROA)', c => `=${np(c)}/${ta(c)}`, PCT, true, 'Net profit / total assets'],
      ['Return on equity (ROE)', c => `=${np(c)}/${te(c)}`, PCT, true, 'Net profit / total equity'],
      ['Return on capital employed (ROCE)', c => `=${ebit(c)}/${ce(c)}`, PCT, true, 'EBIT / (equity + debt)'],
    ]],
    ['Leverage and coverage', [
      ['Debt to equity', c => `=${td(c)}/${te(c)}`, MULT, false, 'Total debt / total equity'],
      ['Debt to total assets', c => `=${td(c)}/${ta(c)}`, PCT, false, 'Total debt / total assets'],
      ['Interest coverage', c => `=${ebit(c)}/${int(c)}`, MULT, true, 'EBIT / interest'],
      ['Operating cash flow to debt', c => `=${ocf(c)}/${td(c)}`, MULT, true, 'Operating cash flow / total debt'],
    ]],
    ['Efficiency (working capital)', [
      ['Asset turnover', c => `=${rev(c)}/${ta(c)}`, MULT, true, 'Revenue / total assets'],
      ['Inventory days', c => `=${inv(c)}/${cogs(c)}*365`, DAYS, false, 'Inventory / cost of goods sold x 365'],
      ['Receivable days', c => `=${rec(c)}/${rev(c)}*365`, DAYS, false, 'Trade receivables / revenue x 365'],
      ['Payable days', c => `=${pay(c)}/${cogs(c)}*365`, DAYS, null, 'Trade payables / cost of goods sold x 365'],
      ['Cash conversion cycle (days)', c => `=CCC`, DAYS, false, 'Inventory days + receivable days - payable days'],
    ]],
  ];
  let r = D0 + derived.length + 2;
  b.put(r, 0, 'Ratios', SECTION); ['This year', 'Last year', 'Change', 'Better or worse', 'How it is worked out'].forEach((h, i) => b.put(r, 1 + i, h, { ...SECTION, ha: i < 4 ? 'right' : 'left' }));
  r++;
  for (const [g, ratios] of groups) {
    b.put(r, 0, g, HEAD); b.styleRow(r, 1, 5, HEAD); r++;
    ratios.forEach(([l, f, nf, up, how]) => {
      b.put(r, 0, l);
      for (const [c, col] of [[1, 'B'], [2, 'C']] as const) {
        // the cycle reads the three day counts just above it
        const formula = f(col) === '=CCC' ? `=IF(OR(${col}${r - 2}="",${col}${r - 1}="",${col}${r}=""),"",${col}${r - 2}+${col}${r - 1}-${col}${r})` : f(col);
        b.put(r, c, formula, { nf });
      }
      b.put(r, 3, `=IF(OR(${A(r, 1)}="",${A(r, 2)}=""),"",${A(r, 1)}-${A(r, 2)})`, { nf });
      b.put(r, 4, up === null ? '' : `=IF(${A(r, 3)}="","",IF(ABS(${A(r, 3)})<0.00005,"Same",IF((${A(r, 3)}>0)=${up ? 'TRUE' : 'FALSE'},"Better","Worse")))`, { ha: 'right' });
      b.put(r, 5, how, NOTE);
      r++;
    });
  }
  b.put(r + 1, 0, 'Change is this year less last year (in percentage points for margins and returns). Payable days has no better or worse: longer means more supplier credit but may strain suppliers.', NOTE);
  return b.sheet(name, { 0: 300, 1: 110, 2: 110, 3: 100, 4: 120, 5: 330 });
}

// ── break-even and CVP ──────────────────────────────────────────────────

export function breakEvenTemplate(o: BreakEvenOptions = {}, name = 'Break-even'): Sheet {
  const b = new Builder();
  b.put(0, 0, 'Break-even and cost-volume-profit (CVP) analysis', TITLE);
  b.put(1, 0, 'Fill in the blue cells. Contribution is price less variable cost; it pays the fixed costs first, then makes profit.', NOTE);
  const ins: [string, number | null, string][] = [
    ['Selling price per unit', pick(o.price, 500, o), NUM2],
    ['Variable cost per unit', pick(o.variableCost, 300, o), NUM2],
    ['Fixed costs for the period', pick(o.fixedCosts, 200000, o), NUM],
    ['Target profit', pick(o.targetProfit, 100000, o), NUM],
    ['Expected sales (units)', pick(o.units, 1500, o), NUM],
  ];
  ins.forEach(([l, val, nf], i) => { b.put(3 + i, 0, l); b.input(3 + i, 1, val, nf); });
  const [P, V, F, T, U] = [3, 4, 5, 6, 7].map(r => A(r, 1, true));
  b.put(9, 0, 'Results', SECTION); b.styleRow(9, 1, 2, SECTION);
  const res: [string, string, string, CellStyle?][] = [
    ['Contribution per unit', `=${P}-${V}`, NUM2],
    ['Contribution margin ratio', `=(${P}-${V})/${P}`, PCT],
    ['Break-even point (units)', `=${F}/(${P}-${V})`, NUM2, { b: true }],
    ['Break-even units, rounded up', `=ROUNDUP(B13,0)`, NUM],
    ['Break-even revenue', `=B13*${P}`, NUM, { b: true }],
    ['Units for the target profit', `=(${F}+${T})/(${P}-${V})`, NUM2],
    ['Revenue for the target profit', `=B16*${P}`, NUM],
    ['Expected revenue', `=${U}*${P}`, NUM],
    ['Expected contribution', `=${U}*(${P}-${V})`, NUM],
    ['Expected profit', `=B19-${F}`, NUM, SUBTOTAL],
    ['Margin of safety (units)', `=${U}-B13`, NUM2],
    ['Margin of safety (revenue)', `=B21*${P}`, NUM],
    ['Margin of safety, % of expected sales', `=B21/${U}`, PCT],
    ['Degree of operating leverage', `=B19/B20`, MULT],
  ];
  res.forEach(([l, f, nf, st], i) => { b.put(10 + i, 0, l); b.put(10 + i, 1, f, { nf, ...(st ?? {}) }); });
  b.put(10 + 13, 2, 'A 1% change in sales changes profit by this many %', NOTE);
  // profit at different volumes
  const S = 26;
  b.put(S, 0, 'Profit at different volumes', SECTION); b.styleRow(S, 1, 6, SECTION);
  ['Volume', 'Units', 'Revenue', 'Variable costs', 'Contribution', 'Fixed costs', 'Profit'].forEach((h, i) => b.put(S + 1, i, h, { ...HEAD, ha: i ? 'right' : 'left' }));
  const steps: Raw[] = [0, 0.5, 0.75, 'Break-even', 1, 1.25, 1.5];
  steps.forEach((st, i) => {
    const r = S + 2 + i;
    if (typeof st === 'number') { b.put(r, 0, st, { nf: '0%" of expected"' }); b.put(r, 1, `=ROUND(${U}*${A(r, 0)},0)`, { nf: NUM }); }
    else { b.put(r, 0, st, { b: true }); b.put(r, 1, '=B13', { nf: NUM2, b: true }); }
    b.put(r, 2, `=${A(r, 1)}*${P}`, { nf: NUM });
    b.put(r, 3, `=${A(r, 1)}*${V}`, { nf: NUM });
    b.put(r, 4, `=${A(r, 2)}-${A(r, 3)}`, { nf: NUM });
    b.put(r, 5, `=${F}`, { nf: NUM });
    b.put(r, 6, `=${A(r, 4)}-${A(r, 5)}`, { nf: NUM, b: true });
  });
  return b.sheet(name, { 0: 290, 1: 120, 2: 120, 3: 120, 4: 120, 5: 120, 6: 120 });
}

// ── budget vs actual ────────────────────────────────────────────────────

export function budgetVarianceTemplate(o: BudgetVarianceOptions = {}, name = 'Budget vs Actual'): Sheet {
  const b = new Builder();
  b.put(0, 0, 'Budget vs actual variance', TITLE);
  b.put(1, 0, 'Fill in the blue cells. Rename the lines and set each Type to Revenue or Cost to suit your accounts. More revenue or less cost than budget is favourable.', NOTE);
  b.put(3, 0, 'Period'); b.input(3, 1, null);
  const H = 5, first = 6;
  ['Line item', 'Type', 'Budget', 'Actual', 'Variance', 'Variance %', 'Favourable / Adverse'].forEach((h, c) => b.put(H, c, h, { ...HEAD, ha: c < 2 ? 'left' : 'right' }));
  // [line, type, example budget, example actual]
  const lines: [string, string, number, number][] = [
    ['Sales of products', 'Revenue', 1200000, 1265000],
    ['Sales of services', 'Revenue', 300000, 276000],
    ['Other income', 'Revenue', 20000, 24500],
    ['Cost of materials', 'Cost', 540000, 581000],
    ['Direct labour', 'Cost', 180000, 172500],
    ['Salaries and wages', 'Cost', 240000, 240000],
    ['Rent', 'Cost', 60000, 60000],
    ['Power and utilities', 'Cost', 36000, 41200],
    ['Marketing and advertising', 'Cost', 75000, 68300],
    ['Travel and conveyance', 'Cost', 30000, 37800],
    ['Professional and audit fees', 'Cost', 25000, 25000],
    ['Depreciation', 'Cost', 48000, 48000],
  ];
  const spare = 3, last = first + lines.length + spare - 1;
  for (let r = first; r <= last; r++) {
    const ln = lines[r - first];
    if (ln) { b.put(r, 0, ln[0]); b.put(r, 1, ln[1]); }
    b.input(r, 2, ln ? pick(undefined, ln[2], o) : null, NUM); b.input(r, 3, ln ? pick(undefined, ln[3], o) : null, NUM);
    const [bud, act, typ, vr] = [A(r, 2), A(r, 3), A(r, 1), A(r, 4)];
    b.put(r, 4, `=IF(OR(${bud}="",${act}=""),"",${act}-${bud})`, { nf: NUM });
    b.put(r, 5, `=IF(OR(${vr}="",N(${bud})=0),"",${vr}/ABS(${bud}))`, { nf: PCT });
    b.put(r, 6, `=IF(${vr}="","",IF(${vr}=0,"On budget",IF((${vr}>0)=(${typ}="Revenue"),"Favourable","Adverse")))`, { ha: 'right' });
  }
  b.validations.push({ id: newId('dv'), range: { r1: first, c1: 1, r2: last, c2: 1 }, rule: { kind: 'list', source: 'Revenue,Cost' }, allowBlank: true, strict: true, inputMessage: 'Revenue or Cost' });
  const T = last + 2;
  const rng = (c: number) => `${A(first, c, true)}:${A(last, c, true)}`;
  const anyActual = `COUNT(${rng(3)})=0`;
  const tots: [string, (c: number) => string, boolean][] = [
    ['Total revenue', c => `=SUMIFS(${rng(c)},${rng(1)},"Revenue")`, true],
    ['Total costs', c => `=SUMIFS(${rng(c)},${rng(1)},"Cost")`, false],
    ['Net profit (revenue less costs)', c => `=${A(T, c)}-${A(T + 1, c)}`, true],
  ];
  tots.forEach(([l, f, up], i) => {
    const r = T + i, vr = A(r, 4);
    b.put(r, 0, l);
    b.put(r, 2, f(2), { nf: NUM }); b.put(r, 3, f(3), { nf: NUM });
    b.put(r, 4, `=IF(${anyActual},"",${A(r, 3)}-${A(r, 2)})`, { nf: NUM });
    b.put(r, 5, `=IF(OR(${vr}="",N(${A(r, 2)})=0),"",${vr}/ABS(${A(r, 2)}))`, { nf: PCT });
    b.put(r, 6, `=IF(${vr}="","",IF(${vr}=0,"On budget",IF((${vr}>0)=${up ? 'TRUE' : 'FALSE'},"Favourable","Adverse")))`, { ha: 'right' });
    b.styleRow(r, 0, 6, i === 2 ? TOTAL : SUBTOTAL);
  });
  b.put(T + 4, 0, 'Lines with a favourable variance'); b.put(T + 4, 1, `=COUNTIF(${rng(6)},"Favourable")`, { nf: '0' });
  b.put(T + 5, 0, 'Lines with an adverse variance'); b.put(T + 5, 1, `=COUNTIF(${rng(6)},"Adverse")`, { nf: '0' });
  return b.sheet(name, { 0: 270, 1: 100, 2: 120, 3: 120, 4: 120, 5: 100, 6: 150 });
}

// ── GST invoice summary (India) ─────────────────────────────────────────

const GST_RATES = [0, 5, 12, 18, 28];

export function gstSummaryTemplate(o: GstSummaryOptions = {}, name = 'GST Summary'): Sheet {
  const b = new Builder();
  b.put(0, 0, 'GST invoice summary (India)', TITLE);
  b.put(1, 0, 'Fill in the blue cells. Same state (Yes) splits GST equally into CGST and SGST; another state (No) is IGST. Pick the rate from the list.', NOTE);
  b.put(3, 0, 'Your GSTIN'); b.input(3, 1, null);
  b.put(4, 0, 'Return period'); b.input(4, 1, null);
  const H = 6, first = 7, rows = 30, last = first + rows - 1;
  ['Invoice date', 'Invoice no', 'Party name', 'Party GSTIN', 'Same state?', 'Taxable value', 'GST rate (%)', 'CGST', 'SGST', 'IGST', 'Total GST', 'Invoice total', 'Check'].forEach((h, c) => b.put(H, c, h, { ...HEAD, ha: c < 5 || c === 12 ? 'left' : 'right', wrap: true }));
  // [date, invoice no, party, GSTIN, same state, taxable value, rate]
  const ex: [number, string, string, string, string, number, number][] = [
    [46115, 'INV-001', 'Sharma Traders', '27AAACS1234F1Z5', 'Yes', 100000, 18],
    [46119, 'INV-002', 'Patel Industries', '24AABCP5678G1Z2', 'No', 50000, 12],
    [46123, 'INV-003', 'Mehta and Sons', '27AAFCM9012H1Z8', 'Yes', 25000, 5],
    [46128, 'INV-004', 'Rao Electronics', '29AAGCR3456J1Z1', 'No', 80000, 28],
    [46132, 'INV-005', 'Iyer Foods', '27AAHCI7890K1Z4', 'Yes', 12000, 0],
    [46138, 'INV-006', 'Gupta Logistics', '07AAJCG2345L1Z6', 'No', 40000, 18],
  ];
  for (let r = first; r <= last; r++) {
    const e = o.example ? ex[r - first] : undefined;
    b.input(r, 0, e ? e[0] : null, DATE); b.input(r, 1, e ? e[1] : null); b.input(r, 2, e ? e[2] : null); b.input(r, 3, e ? e[3] : null);
    b.input(r, 4, e ? e[4] : null); b.input(r, 5, e ? e[5] : null, NUM2); b.input(r, 6, e ? e[6] : null, '0');
    const [same, tv, rate] = [A(r, 4), A(r, 5), A(r, 6)];
    const has = `N(${tv})<>0,${rate}<>""`;
    b.put(r, 7, `=IF(AND(${has},${same}="Yes"),ROUND(${tv}*${rate}/200,2),0)`, { nf: NUM2 });
    b.put(r, 8, `=IF(AND(${has},${same}="Yes"),ROUND(${tv}*${rate}/200,2),0)`, { nf: NUM2 });
    b.put(r, 9, `=IF(AND(${has},${same}="No"),ROUND(${tv}*${rate}/100,2),0)`, { nf: NUM2 });
    b.put(r, 10, `=${A(r, 7)}+${A(r, 8)}+${A(r, 9)}`, { nf: NUM2 });
    b.put(r, 11, `=N(${tv})+${A(r, 10)}`, { nf: NUM2 });
    b.put(r, 12, `=IF(N(${tv})=0,"",IF(${rate}="","Pick the GST rate",IF(AND(${same}<>"Yes",${same}<>"No"),"Say Yes or No for same state","")))`, { fc: '#b91c1c' });
  }
  b.validations.push({ id: newId('dv'), range: { r1: first, c1: 4, r2: last, c2: 4 }, rule: { kind: 'list', source: 'Yes,No' }, allowBlank: true, strict: true, inputMessage: 'Yes if the place of supply is in your own state (CGST + SGST), No for another state (IGST)' });
  b.validations.push({ id: newId('dv'), range: { r1: first, c1: 6, r2: last, c2: 6 }, rule: { kind: 'list', source: GST_RATES.join(',') }, allowBlank: true, strict: true, inputMessage: 'GST rate in %: 0, 5, 12, 18 or 28' });
  const tot = last + 1, rng = (c: number) => `${A(first, c, true)}:${A(last, c, true)}`;
  b.put(tot, 0, 'Total');
  for (const c of [5, 7, 8, 9, 10, 11]) b.put(tot, c, `=SUM(${rng(c)})`, { nf: NUM2 });
  b.styleRow(tot, 0, 12, TOTAL);
  // rate-wise summary
  const S = tot + 2;
  b.put(S, 0, 'Rate-wise summary (as in GSTR-1 and GSTR-3B)', SECTION); b.styleRow(S, 1, 6, SECTION);
  ['GST rate', 'Taxable value', 'CGST', 'SGST', 'IGST', 'Total GST', 'Invoices'].forEach((h, c) => b.put(S + 1, c, h, { ...HEAD, ha: c ? 'right' : 'left' }));
  GST_RATES.forEach((rate, i) => {
    const r = S + 2 + i, key = A(r, 0);
    b.put(r, 0, rate, { nf: '0"%"', ha: 'left' });
    [5, 7, 8, 9, 10].forEach((c, j) => b.put(r, 1 + j, `=SUMIFS(${rng(c)},${rng(6)},${key})`, { nf: NUM2 }));
    b.put(r, 6, `=COUNTIFS(${rng(6)},${key},${rng(5)},"<>")`, { nf: '0' });
  });
  const st = S + 2 + GST_RATES.length;
  b.put(st, 0, 'Total');
  for (let c = 1; c <= 6; c++) b.put(st, c, `=SUM(${A(S + 2, c)}:${A(st - 1, c)})`, { nf: c === 6 ? '0' : NUM2 });
  b.styleRow(st, 0, 6, TOTAL);
  b.put(st + 2, 0, 'Intra-state supplies (CGST + SGST), taxable value'); b.put(st + 2, 1, `=SUMIFS(${rng(5)},${rng(4)},"Yes")`, { nf: NUM2 });
  b.put(st + 3, 0, 'Inter-state supplies (IGST), taxable value'); b.put(st + 3, 1, `=SUMIFS(${rng(5)},${rng(4)},"No")`, { nf: NUM2 });
  b.put(st + 4, 0, 'Check: summary GST less invoice GST (should be zero)'); b.put(st + 4, 1, `=ROUND(${A(st, 5)}-${A(tot, 10)},2)`, { nf: NUM2, fc: '#16a34a' });
  return b.sheet(name, { 0: 110, 1: 110, 2: 170, 3: 150, 4: 80, 5: 120, 6: 80, 7: 100, 8: 100, 9: 100, 10: 110, 11: 120, 12: 190 });
}

// ── receivables ageing ──────────────────────────────────────────────────

const BUCKETS = ['Not due', '0-30', '31-60', '61-90', '90+'];

export function receivablesAgeingTemplate(o: ReceivablesAgeingOptions = {}, name = 'Receivables Ageing'): Sheet {
  const b = new Builder();
  b.put(0, 0, 'Receivables ageing', TITLE);
  b.put(1, 0, 'Fill in the blue cells. Invoices are aged by days past the due date (or the invoice date when there is no due date) as of the date in B4.', NOTE);
  b.put(3, 0, 'Ageing as of', { b: true }); b.input(3, 1, pick(o.asOf, 46295, o), DATE);   // 30-09-2026
  const ASOF = A(3, 1, true);
  const H = 5, first = 6, rows = 40, last = first + rows - 1;
  ['Customer', 'Invoice no', 'Invoice date', 'Due date', 'Invoice amount', 'Received', 'Outstanding', 'Days overdue', 'Bucket'].forEach((h, c) => b.put(H, c, h, { ...HEAD, ha: c < 2 || c === 8 ? 'left' : 'right' }));
  // [customer, invoice, invoice date, due date, amount, received]; as of 30-09-2026
  const ex: [string, string, number, number, number, number][] = [
    ['Sharma Traders', 'INV-101', 46265, 46295 + 15, 120000, 0],        // not due
    ['Patel Industries', 'INV-102', 46240, 46295 - 10, 85000, 25000],   // 10 days: 0-30
    ['Mehta and Sons', 'INV-103', 46200, 46295 - 45, 60000, 0],         // 45 days: 31-60
    ['Rao Electronics', 'INV-104', 46170, 46295 - 75, 40000, 10000],    // 75 days: 61-90
    ['Iyer Foods', 'INV-105', 46100, 46295 - 130, 30000, 0],            // 130 days: 90+
    ['Gupta Logistics', 'INV-106', 46230, 46295 - 20, 50000, 50000],    // paid in full
  ];
  for (let r = first; r <= last; r++) {
    const e = o.example ? ex[r - first] : undefined;
    b.input(r, 0, e ? e[0] : null); b.input(r, 1, e ? e[1] : null);
    b.input(r, 2, e ? e[2] : null, DATE); b.input(r, 3, e ? e[3] : null, DATE);
    b.input(r, 4, e ? e[4] : null, NUM2); b.input(r, 5, e ? e[5] : null, NUM2);
    const [inv, due, amt, rec, out, days] = [A(r, 2), A(r, 3), A(r, 4), A(r, 5), A(r, 6), A(r, 7)];
    b.put(r, 6, `=IF(${amt}="","",${amt}-N(${rec}))`, { nf: NUM2 });
    b.put(r, 7, `=IF(OR(${out}="",${ASOF}="",AND(${inv}="",${due}="")),"",IF(${out}<=0,"",${ASOF}-IF(${due}<>"",${due},${inv})))`, { nf: '0' });
    b.put(r, 8, `=IF(${days}="","",IF(${days}<=0,"Not due",IF(${days}<=30,"0-30",IF(${days}<=60,"31-60",IF(${days}<=90,"61-90","90+")))))`);
  }
  const tot = last + 1, rng = (c: number) => `${A(first, c, true)}:${A(last, c, true)}`;
  b.put(tot, 0, 'Total');
  for (const c of [4, 5, 6]) b.put(tot, c, `=SUM(${rng(c)})`, { nf: NUM2 });
  b.styleRow(tot, 0, 8, TOTAL);
  const S = tot + 2;
  b.put(S, 0, 'Ageing summary', SECTION); b.styleRow(S, 1, 3, SECTION);
  ['Bucket (days overdue)', 'Outstanding', '% of total', 'Invoices'].forEach((h, c) => b.put(S + 1, c, h, { ...HEAD, ha: c ? 'right' : 'left' }));
  BUCKETS.forEach((k, i) => {
    const r = S + 2 + i;
    b.put(r, 0, k);
    b.put(r, 1, `=SUMIFS(${rng(6)},${rng(8)},${A(r, 0)})`, { nf: NUM2 });
    b.put(r, 2, `=${A(r, 1)}/${A(S + 2 + BUCKETS.length, 1, true)}`, { nf: PCT });
    b.put(r, 3, `=COUNTIF(${rng(8)},${A(r, 0)})`, { nf: '0' });
  });
  const st = S + 2 + BUCKETS.length;
  b.put(st, 0, 'Total outstanding');
  b.put(st, 1, `=SUM(${A(S + 2, 1)}:${A(st - 1, 1)})`, { nf: NUM2 }); b.put(st, 2, `=SUM(${A(S + 2, 2)}:${A(st - 1, 2)})`, { nf: PCT }); b.put(st, 3, `=SUM(${A(S + 2, 3)}:${A(st - 1, 3)})`, { nf: '0' });
  b.styleRow(st, 0, 3, TOTAL);
  b.put(st + 1, 0, 'Overdue (more than 0 days)'); b.put(st + 1, 1, `=${A(st, 1)}-${A(S + 2, 1)}`, { nf: NUM2 }); b.put(st + 1, 2, `=${A(st + 1, 1)}/${A(st, 1)}`, { nf: PCT });
  return b.sheet(name, { 0: 200, 1: 110, 2: 110, 3: 110, 4: 120, 5: 120, 6: 120, 7: 100, 8: 90 });
}

// ── capital budgeting ───────────────────────────────────────────────────

export function capitalBudgetingTemplate(o: CapitalBudgetingOptions = {}, name = 'Capital Budgeting'): Sheet {
  const b = new Builder();
  b.put(0, 0, 'Capital budgeting: NPV, IRR and payback', TITLE);
  b.put(1, 0, 'Fill in the blue cells. Cash flows are at the end of each year; leave later years blank for a shorter project. MIRR finances outflows at the discount rate.', NOTE);
  const ins: [string, number | null, string][] = [
    ['Initial investment (year 0)', pick(o.investment, 1_000_000, o), NUM],
    ['Discount rate (cost of capital)', pick(o.discountRate, 0.1, o), '0.00%'],
    ['Reinvestment rate (for MIRR)', pick(o.reinvestRate, 0.08, o), '0.00%'],
  ];
  ins.forEach(([l, v, nf], i) => { b.put(3 + i, 0, l); b.input(3 + i, 1, v, nf); });
  const [INV, RATE, REINV] = [3, 4, 5].map(r => A(r, 1, true));
  const H = 20, y0 = 21, yN = y0 + 10;
  b.put(H - 1, 0, 'Cash flows', SECTION); b.styleRow(H - 1, 1, 8, SECTION);
  ['Year', 'Cash flow', 'Net cash flow', 'Discount factor', 'Present value', 'Cumulative cash flow', 'Cumulative discounted', 'Payback falls in year', 'Discounted payback in year'].forEach((h, c) => b.put(H, c, h, { ...HEAD, ha: c ? 'right' : 'left', wrap: true }));
  const ex = [300000, 350000, 400000, 250000, 200000];
  for (let r = y0; r <= yN; r++) {
    const y = r - y0;
    b.put(r, 0, y, { nf: '0', ha: 'left' });
    if (y === 0) b.put(r, 1, `=-N(${INV})`, { nf: NUM });
    else b.input(r, 1, o.example ? ex[y - 1] ?? null : null, NUM);
    b.put(r, 2, `=N(${A(r, 1)})`, { nf: NUM });
    b.put(r, 3, `=1/(1+N(${RATE}))^${A(r, 0)}`, { nf: '0.0000' });
    b.put(r, 4, `=${A(r, 2)}*${A(r, 3)}`, { nf: NUM });
    b.put(r, 5, y === 0 ? `=${A(r, 2)}` : `=${A(r - 1, 5)}+${A(r, 2)}`, { nf: NUM });
    b.put(r, 6, y === 0 ? `=${A(r, 4)}` : `=${A(r - 1, 6)}+${A(r, 4)}`, { nf: NUM });
    if (y > 0) {
      b.put(r, 7, `=IF(AND(${A(r - 1, 5)}<0,${A(r, 5)}>=0),${A(r - 1, 0)}-${A(r - 1, 5)}/${A(r, 2)},"")`, { nf: '0.00', fc: '#64748b' });
      b.put(r, 8, `=IF(AND(${A(r - 1, 6)}<0,${A(r, 6)}>=0),${A(r - 1, 0)}-${A(r - 1, 6)}/${A(r, 4)},"")`, { nf: '0.00', fc: '#64748b' });
    }
  }
  const tot = yN + 1;
  b.put(tot, 0, 'Total'); b.put(tot, 2, `=SUM(${A(y0, 2)}:${A(yN, 2)})`, { nf: NUM }); b.put(tot, 4, `=SUM(${A(y0, 4)}:${A(yN, 4)})`, { nf: NUM });
  b.styleRow(tot, 0, 8, TOTAL);
  const later = `${A(y0 + 1, 2, true)}:${A(yN, 2, true)}`;
  const LIFE = A(16, 1, true);
  const used = `OFFSET(${A(y0, 2, true)},0,0,${LIFE}+1,1)`;
  b.put(7, 0, 'Results', SECTION); b.styleRow(7, 1, 2, SECTION);
  const res: [string, string, string, CellStyle?][] = [
    ['Net present value (NPV)', `=NPV(${RATE},${later})+${A(y0, 2, true)}`, NUM, { b: true }],
    ['Internal rate of return (IRR)', `=IRR(${used})`, '0.00%', { b: true }],
    ['Modified IRR (MIRR)', `=MIRR(${used},${RATE},${REINV})`, '0.00%'],
    ['Profitability index', `=(B9+${INV})/${INV}`, '0.00'],
    ['Payback period (years)', `=IF(N(${INV})=0,"",IF(COUNT(${A(y0 + 1, 7, true)}:${A(yN, 7, true)})=0,"Not within "&${LIFE}&" years",MIN(${A(y0 + 1, 7, true)}:${A(yN, 7, true)})))`, '0.00', { ha: 'right' }],
    ['Discounted payback period (years)', `=IF(N(${INV})=0,"",IF(COUNT(${A(y0 + 1, 8, true)}:${A(yN, 8, true)})=0,"Not within "&${LIFE}&" years",MIN(${A(y0 + 1, 8, true)}:${A(yN, 8, true)})))`, '0.00', { ha: 'right' }],
    ['Decision at this discount rate', `=IF(OR(N(${INV})=0,COUNT(${later})=0),"",IF(ROUND(B9,2)>0,"Accept: NPV is positive",IF(ROUND(B9,2)<0,"Reject: NPV is negative","Indifferent: NPV is zero")))`, NUM, { ha: 'right' }],
    ['Present value of inflows', `=SUM(${A(y0 + 1, 4, true)}:${A(yN, 4, true)})`, NUM],
    ['Project life used (years)', `=MAXIFS(${A(y0 + 1, 0, true)}:${A(yN, 0, true)},${A(y0 + 1, 1, true)}:${A(yN, 1, true)},"<>")`, '0'],
  ];
  res.forEach(([l, f, nf, st], i) => { b.put(8 + i, 0, l); b.put(8 + i, 1, f, { nf, ...(st ?? {}) }); });
  b.put(8, 2, 'Equals the sum of the present values below', NOTE);
  b.put(11, 2, 'PV of inflows / investment; above 1 adds value', NOTE);
  return b.sheet(name, { 0: 260, 1: 140, 2: 120, 3: 110, 4: 120, 5: 130, 6: 130, 7: 110, 8: 120 });
}

export function buildTemplate(kind: TemplateKind, o: TemplateOptions = {}, name?: string): Sheet {
  const def = TEMPLATES.find(t => t.kind === kind)!;
  switch (kind) {
    case 'loan': return loanTemplate(o, name ?? def.name);
    case 'dcf': return dcfTemplate(o, name ?? def.name);
    case 'depreciation': return depreciationTemplate(o, name ?? def.name);
    case 'threeStatement': return threeStatementTemplate(o, name ?? def.name);
    case 'capTable': return capTableTemplate(o, name ?? def.name);
    case 'ratioAnalysis': return ratioAnalysisTemplate(o, name ?? def.name);
    case 'breakEven': return breakEvenTemplate(o, name ?? def.name);
    case 'budgetVariance': return budgetVarianceTemplate(o, name ?? def.name);
    case 'gstSummary': return gstSummaryTemplate(o, name ?? def.name);
    case 'receivablesAgeing': return receivablesAgeingTemplate(o, name ?? def.name);
    case 'capitalBudgeting': return capitalBudgetingTemplate(o, name ?? def.name);
    case 'cashFlow13': return cashFlow13Template(o, name ?? def.name);
    case 'bankReconciliation': return bankReconciliationTemplate(o, name ?? def.name);
    case 'payablesAgeing': return payablesAgeingTemplate(o, name ?? def.name);
    case 'leaseSchedule': return leaseScheduleTemplate(o, name ?? def.name);
    case 'monthEndClose': return monthEndCloseTemplate(o, name ?? def.name);
    case 'headcount': return headcountTemplate(o, name ?? def.name);
    case 'payroll': return payrollTemplate(o, name ?? def.name);
    case 'salesPipeline': return salesPipelineTemplate(o, name ?? def.name);
    case 'commission': return commissionTemplate(o, name ?? def.name);
    case 'marketingRoi': return marketingRoiTemplate(o, name ?? def.name);
    case 'saasMetrics': return saasMetricsTemplate(o, name ?? def.name);
    case 'inventoryPlanning': return inventoryPlanningTemplate(o, name ?? def.name);
    case 'vendorScorecard': return vendorScorecardTemplate(o, name ?? def.name);
    case 'projectTracker': return projectTrackerTemplate(o, name ?? def.name);
  }
}
