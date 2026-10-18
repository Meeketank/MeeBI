import { describe, it, expect } from 'vitest';
import { translateEnglish } from '../../macros/english';
import { translateFinance, parseAmount, seriesOf } from '../../macros/finance-english';

const code = (s: string) => translateEnglish(s).code.split('\n').filter(l => l && !l.startsWith('//')).join('\n');

describe('finance in plain English', () => {
  it('reads amounts and series', () => {
    expect(parseAmount('5 million')).toBe(5e6);
    expect(parseAmount('50 lakh')).toBe(5e6);
    expect(parseAmount('2 crore')).toBe(2e7);
    expect(parseAmount('8.5%')).toBe(0.085);
    expect(parseAmount('₹1,25,000')).toBe(125000);
    expect(seriesOf('8% to 12% step 1%')).toEqual([0.08, 0.09, 0.1, 0.11, 0.12]);
    expect(seriesOf('8% to 12% step 1')).toEqual([0.08, 0.09, 0.1, 0.11, 0.12]);
    expect(seriesOf('3%, 4% and 5%')).toEqual([0.03, 0.04, 0.05]);
  });
  it('goal seek', () => {
    expect(code('set B10 to 5 million by changing B2')).toBe('wb.finance.goalSeek("B10", 5000000, "B2");');
    expect(code('goal seek b10 = 0 by changing b3')).toBe('wb.finance.goalSeek("B10", 0, "B3");');
    expect(code('what value of B2 makes B10 equal to 1000?')).toBe('wb.finance.goalSeek("B10", 1000, "B2");');
  });
  it('solver', () => {
    const c = code('maximise D10 by changing B2:C2 subject to D11 <= 120, D12 <= E12 and B2:C2 whole numbers');
    expect(c).toContain('wb.finance.solve(');
    const spec = JSON.parse(/solve\((.*)\);/.exec(c)![1]);
    expect(spec.goal).toBe('max');
    expect(spec.objective).toBe('D10');
    expect(spec.vars).toBe('B2:C2');
    expect(spec.constraints).toEqual([{ lhs: 'D11', op: '<=', rhs: '120' }, { lhs: 'D12', op: '<=', rhs: 'E12' }, { lhs: 'B2:C2', op: 'int' }]);
    expect(JSON.parse(/solve\((.*)\);/.exec(code('minimize the cost in B9 by changing C2:C4 with C5 = 1'))![1]).goal).toBe('min');
  });
  it('data tables', () => {
    const one = JSON.parse(/dataTable\((.*)\);/.exec(code('data table for B20 with B5 from 8% to 12% step 1%'))![1]);
    expect(one).toEqual({ outputs: ['B20'], colInput: 'B5', colValues: [0.08, 0.09, 0.1, 0.11, 0.12] });
    const two = JSON.parse(/dataTable\((.*)\);/.exec(code('sensitivity of B49 to B22 from 9% to 13% and B25 from 3% to 5% step 1%'))![1]);
    expect(two.colInput).toBe('B22');
    expect(two.rowInput).toBe('B25');
    expect(two.rowValues).toEqual([0.03, 0.04, 0.05]);
  });
  it('scenarios', () => {
    expect(code('create scenario Bull with B3 = 12% and B4 = 25%')).toBe('wb.finance.addScenario("Bull", "B3, B4", [0.12,0.25]);');
    expect(code('save scenario Base for B3:B4')).toBe('wb.finance.addScenario("Base", "B3:B4");');
    expect(code('show the bear case')).toBe('wb.finance.showScenario("bear");');
    expect(code('switch to scenario Bull')).toBe('wb.finance.showScenario("Bull");');
    expect(code('scenario summary for B20, B24')).toBe('wb.finance.scenarioSummary("B20, B24");');
  });
  it('number display', () => {
    expect(code('show in lakhs')).toBe('wb.finance.scale("L");');
    expect(code('display the numbers in ₹ crores')).toBe('wb.finance.scale("Cr");');
    expect(code('show B2:D9 in millions')).toBe('wb.finance.scale("M", "B2:D9");');
    expect(code('show values in thousands, then show negatives in red brackets')).toBe('wb.finance.scale("K");\nwb.finance.negatives("redParens", false);');
    expect(code('show negative numbers in brackets and zeros as dashes')).toBe('wb.finance.negatives("parens", true);');
    expect(code('apply accounting format')).toBe('wb.finance.accounting();');
    expect(code('back to full numbers')).not.toContain('scale');
    expect(code('show actual numbers in units')).toBe('wb.finance.scale("units");');
  });
  it('statement lines and auditing', () => {
    expect(code('add a total line to B20:F20')).toBe('wb.finance.line("total", "B20:F20");');
    expect(code('put a double underline under row 20')).toBe('wb.finance.line("double", "20:20");');
    expect(code('add a single top border to B19:F19')).toBe('wb.finance.line("top", "B19:F19");');
    expect(code('trace precedents of B10')).toBe('wb.finance.trace("pre", "B10");');
    expect(code('show what feeds B10')).toBe('wb.finance.trace("pre", "B10");');
    expect(code('trace dependents')).toBe('wb.finance.trace("dep");');
    expect(code('remove arrows')).toBe('wb.finance.clearArrows();');
  });
  it('settings', () => {
    expect(code('turn on iterative calculation with 200 iterations')).toBe('wb.finance.iterative(true, 200, 0.001);');
    expect(code('turn off iterative calculation')).toBe('wb.finance.iterative(false);');
    expect(code('set the fiscal year to start in April')).toBe('wb.finance.fiscalYear(4);');
    expect(code('use the Australian financial year')).toBe('wb.finance.fiscalYear(7);');
    expect(code('our fiscal year runs October to September')).toBe('wb.finance.fiscalYear(10);');
    expect(code('our financial year ends in March')).toBe('wb.finance.fiscalYear(4);');
  });
  it('templates', () => {
    expect(code('make a loan schedule for 50 lakh at 8.5% for 20 years')).toBe('wb.finance.template("loan", {"amount":5000000,"rate":0.085,"years":20});');
    expect(code('create an EMI table for 10 lakh at 9% for 60 months')).toBe('wb.finance.template("loan", {"amount":1000000,"rate":0.09,"years":5});');
    expect(code('build a DCF valuation')).toBe('wb.finance.template("dcf", {});');
    expect(code('make a 3 statement model')).toBe('wb.finance.template("threeStatement", {});');
    expect(code('depreciation schedule for 2 lakh over 7 years with salvage 20000')).toBe('wb.finance.template("depreciation", {"cost":200000,"salvage":20000,"life":7});');
    expect(code('create a cap table with an exit of 50 million')).toBe('wb.finance.template("capTable", {"exit":50000000});');
  });
  it('analysis templates', () => {
    expect(code('make a ratio analysis')).toBe('wb.finance.template("ratioAnalysis", {});');
    expect(code('create a sheet of key financial ratios')).toBe('wb.finance.template("ratioAnalysis", {});');
    expect(code('break even analysis for price 500 variable cost 300 fixed costs 2 lakh')).toBe('wb.finance.template("breakEven", {"price":500,"variableCost":300,"fixedCosts":200000});');
    expect(code('make a CVP analysis')).toBe('wb.finance.template("breakEven", {});');
    expect(code('create a budget vs actual variance report')).toBe('wb.finance.template("budgetVariance", {});');
    expect(code('make a GST summary')).toBe('wb.finance.template("gstSummary", {});');
    expect(code('prepare GSTR-1 workings')).toBe('wb.finance.template("gstSummary", {});');
    expect(code('make a receivables ageing report')).toBe('wb.finance.template("receivablesAgeing", {});');
    expect(code('debtors aging')).toBe('wb.finance.template("receivablesAgeing", {});');
    expect(code('create a capital budgeting sheet for an investment of 10 lakh at 12%')).toBe('wb.finance.template("capitalBudgeting", {"investment":1000000,"discountRate":0.12});');
    expect(code('make an NPV and IRR analysis for a project')).toBe('wb.finance.template("capitalBudgeting", {});');
  });
  it('leaves analysis-like formula requests alone', () => {
    for (const s of ['add a GST column at 18%', 'make a variance formula for B2:B10', 'create npv of B2:B6 at 10%'])
      expect(translateFinance(s)).toBeNull();
  });
  it('leaves other commands alone', () => {
    for (const s of ['show me only Pune rows', 'filter Amount greater than 1000 then copy the rows to a new sheet called Big deals', 'delete rows where Qty is empty, then add a total row', 'format column Amount as currency in USD', 'make the header bold', 'sort by Amount descending'])
      expect(translateFinance(s)).toBeNull();
  });
});
