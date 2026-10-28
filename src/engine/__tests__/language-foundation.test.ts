import { describe, expect, it } from 'vitest';
import { normalizeLanguage, unresolvedReportRequirements } from '../languageInput';
import { planBrief } from '../prepBrief';
import { parseArithmetic, evaluateArithmetic } from '../taskPlan/arithmetic';
import { specLines, answerSpec } from '../assistant/pageSpec';
import { createWorkbook, createSheet, createTable } from '../workbook';
import { useStore } from '../../store/store';
import { runPrepBrief } from '../../store/prepBrief';
import { translateEnglish } from '../../macros/english';

const prep = `Mandatory Data Preparation
• Load Subscriptions; rename table SaaS. Set dates to Date, amounts to Decimal, counts to Whole Number, and Discount % to Decimal/Percentage.
• Verify grain and duplicates. Do NOT sum Record ID or DISTINCTCOUNT Customer ID to count billed subscription-months.
• Create a Calendar table covering Jan 2023–Dec 2025; mark as date table and relate Calendar[Date] to SaaS[Period Date].
• Preserve blanks in Churn Date and Avg Resolution Hours; explain why zero-filling would distort results.
• Validate Net Revenue = List Revenue × (1 − Discount %) and Gross Profit = Net Revenue − Service Cost − Support Cost, allowing rounding differences.
Base DAX (create separately in Model view)
Total Revenue = SUM ( SaaS[Net Revenue] )
Gross Profit = SUM ( SaaS[Gross Profit] )
Gross Margin % = DIVIDE ( [Gross Profit], [Total Revenue] )
Subscription Months = COUNTROWS ( SaaS )
Unique Subscriptions = DISTINCTCOUNT ( SaaS[Subscription ID] )
Unique Customers = DISTINCTCOUNT ( SaaS[Customer ID] )
Calendar = ADDCOLUMNS ( CALENDAR ( DATE ( 2023, 1, 1 ), DATE ( 2025, 12, 31 ) ), "Year", YEAR ( [Date] ), "Month No", MONTH ( [Date] ), "Month", FORMAT ( [Date], "MMM" ) )`;
const dashboard = `Dashboard Requirements — Page 1: Revenue & Growth
• KPI cards: Total Revenue, Gross Profit, Gross Margin %, Unique Customers, Revenue YoY %.
• Line and clustered column chart: monthly Total Revenue (columns) and Gross Margin % (line).
• Matrix: Region → Country by Plan, showing Total Revenue and Gross Margin %.
• 100% stacked bar: Revenue mix by Plan and Billing Cycle.
• Slicers: Calendar Year, Region, Plan, Acquisition Channel.
Dashboard Requirements — Page 2: Retention & Customer Quality
• KPI cards: Churned Subscriptions, Churn Event Rate %, Revenue at Churn, Avg NPS Score.
• Monthly line: churn events by Period Date; compare with active subscription counts.
• Cohort heatmap: signup cohort month × months since signup, showing retention of subscriptions (advanced; avoid double-counting).
• Bar: churn event rate by Acquisition Channel, with minimum sample size clearly stated.
• Scatter: Avg NPS Score versus SLA Breach Rate by Plan, bubble size = Total Revenue.
Dashboard Requirements — Page 3: Service & Unit Economics
• KPI cards: Support Cost, Support Cost % of Revenue, SLA Breach Rate, Ticket Resolution Rate.
• Matrix heatmap: Region → Country × Plan showing Gross Margin %.
• Combo chart: Tickets and Avg Resolution Hours by month; exclude ticketless rows from resolution-time average.
• Bar: bottom 10 subscription IDs by Gross Profit; add customer drillthrough showing revenue, costs, churn and tickets.
• Table: Plan, Billing Cycle, Total Revenue, Gross Profit, SLA Breach Rate, Avg NPS Score, conditional formatting on margins.
Churn Event Rate %: define as churn events / subscriptions present in the same period, using a distinct subscription denominator. Explicitly distinguish this event rate from a true starting-cohort churn rate.`;

function open() {
  let wb = createWorkbook('Language checks');
  const sheet = createSheet('Ledger', [['List Revenue', 'Discount %', 'Net Revenue', 'Churn Date'], [100, 0.1, 90, null], [100, 0.2, 79, null], [null, 0.1, null, null]]);
  wb = { ...wb, sheets: [sheet], tables: [] };
  wb = createTable(wb, sheet.id, { r1: 0, c1: 0, r2: 3, c2: 3 }, 'Ledger').wb;
  useStore.getState().openWorkbook(wb);
  return useStore.getState().model;
}
describe('shared English foundation', () => {
  it('normalizes polite commands without rewriting quoted values or references', () => {
    expect(normalizeLanguage('pls filter [please] = "please"')).toBe('filter [please] = "please"');
    expect(normalizeLanguage('please filter Name = “pls rename me”')).toBe('filter Name = “pls rename me”');
  });
  it.each(['Subscriptions', 'Orders', 'Invoice Lines'])('reads audit instructions independently of dataset names: %s', name => {
    const plan = planBrief(prep.replaceAll('Subscriptions', name))!;
    expect(plan.steps.filter(s => s.action.kind === 'audit')).toHaveLength(4);
    expect(plan.steps.find(s => s.action.kind === 'audit' && s.action.mode === 'identity')?.action).toMatchObject({ expression: 'Net Revenue = List Revenue × (1 − Discount %)' });
    expect(plan.steps.filter(s => ['measure', 'table'].includes(s.action.kind))).toHaveLength(7);
  });
  it('honours arithmetic precedence, missing values, and unknown references', () => {
    const expr = parseArithmetic('List Revenue × (1 − Discount %)', ['List Revenue', 'Discount %']);
    expect(evaluateArithmetic(expr, n => n === 'List Revenue' ? 100 : 0.2)).toBe(80);
    expect(evaluateArithmetic(expr, () => null)).toBeNull();
    expect(() => parseArithmetic('Revenue + Missing', ['Revenue'])).toThrow();
    expect(() => parseArithmetic('fetch("url")', [])).toThrow();
  });
  it('checks real row values and preserves blanks through the shared preparation executor', () => {
    open();
    const report = runPrepBrief('Load Ledger; rename table Billing.\nVerify grain and duplicates.\nPreserve blanks in Churn Date.\nValidate Net Revenue = List Revenue × (1 − Discount %), allowing rounding differences.', { addToReport: false, buildDashboard: false })!;
    expect(report.failed).toBe(0);
    expect(report.lines.join(' ')).toContain('1 mismatches of 2 numeric rows; 1 rows skipped');
    expect(report.lines.join(' ')).toContain('3 blanks');
    expect(useStore.getState().model.dataset(useStore.getState().wb.tables[0].id)!.cols[3]).toEqual([null, null, null]);
  });
  it('uses the same preparation grammar from English macros', () => {
    const program = translateEnglish('Please load Ledger; rename table Billing.\nVerify grain and duplicates.\nPreserve blanks in Churn Date.\nTotal = SUM ( Billing[Net Revenue] )');
    expect(program.code).toContain('wb.prepare');
    expect(program.steps.some(s => s.say.includes('duplicate'))).toBe(true);
  });
  it('keeps three dashboard requirement headings as three pages', () => {
    const spec = specLines(dashboard)!;
    expect(spec.pages.map(p => p.page)).toEqual(['Revenue & Growth', 'Retention & Customer Quality', 'Service & Unit Economics']);
    expect(spec.pages.every(p => p.lines.length === 5)).toBe(true);
  });
  it('does not turn advanced analytical constraints into an ordinary chart and claim completion', () => {
    expect(unresolvedReportRequirements(dashboard)).toHaveLength(4);
    const reply = answerSpec(dashboard, open())!;
    expect(reply.build).toBeUndefined();
    expect(reply.points).toHaveLength(4);
  });
});
