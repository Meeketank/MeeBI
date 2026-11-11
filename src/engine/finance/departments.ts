// Ready-made sheets for the other departments, in the same live-formula style
// as the finance models:
//
//   headcount         HR: monthly headcount, hires, leavers, attrition and its cost
//   payroll           HR: payroll register with overtime, deductions, net pay and employer cost
//   salesPipeline     Sales: deals by stage, weighted forecast, quota attainment and coverage
//   commission        Sales: tiered commission with accelerators above quota
//   marketingRoi      Marketing: campaign funnel, CPL, CAC, ROAS, ROI and LTV to CAC
//   saasMetrics       Sales / finance: MRR bridge, churn, net revenue retention, quick ratio
//   inventoryPlanning Operations: EOQ, safety stock, reorder points and ABC classes
//   vendorScorecard   Procurement: weighted supplier scores, ratings and spend at risk
//   projectTracker    Projects (PMO): earned value with SPI, CPI and forecast cost at completion
//
// Inputs start blank; `example: true` fills a worked example for tests and demos.

import type { CellStyle, Sheet } from '../types';
import { newId } from '../address';
import { Builder, A, pick, TITLE, NOTE, HEAD, TOTAL, SUBTOTAL, NUM, NUM2, PCT, DATE, MULT } from './builder';

interface Example { example?: boolean }
export interface HeadcountOptions extends Example { opening?: number; start?: number }
export type PayrollOptions = Example;
export interface SalesPipelineOptions extends Example { quota?: number }
export type CommissionOptions = Example;
export type MarketingRoiOptions = Example;
export interface SaasMetricsOptions extends Example { mrr?: number; customers?: number; start?: number }
export interface InventoryPlanningOptions extends Example { serviceLevel?: number }
export type VendorScorecardOptions = Example;
export interface ProjectTrackerOptions extends Example { statusDate?: number }

const BAD: CellStyle = { fc: '#b91c1c', b: true };
const GOOD: CellStyle = { fc: '#15803d', b: true };
const range = (r1: number, r2: number) => (c: number) => `${A(r1, c, true)}:${A(r2, c, true)}`;
const head = (b: Builder, r: number, labels: string[], left: number[] = [0]) => labels.forEach((h, c) => b.put(r, c, h, { ...HEAD, ha: left.includes(c) ? 'left' : 'right', wrap: true }));
const results = (b: Builder, r0: number, rows: [string, string, string, CellStyle?][], col = 1) => rows.forEach(([l, f, nf, sty], i) => { b.put(r0 + i, col - 1, l); b.put(r0 + i, col, f, { nf, ...(sty ?? {}) }); });

// ── HR: headcount and attrition ─────────────────────────────────────────

export function headcountTemplate(o: HeadcountOptions = {}, name = 'Headcount & Attrition'): Sheet {
  const b = new Builder();
  b.put(0, 0, 'Headcount and attrition', TITLE);
  b.put(1, 0, 'Fill in the blue cells month by month. Attrition is leavers over average headcount; the annual figure scales the months filled in so far to a year.', NOTE);
  b.put(3, 0, 'Opening headcount'); b.input(3, 1, pick(o.opening, 240, o), '0');
  b.put(4, 0, 'First month'); b.input(4, 1, pick(o.start, 46113, o), 'mmm yyyy');
  b.put(5, 0, 'Average annual salary (for the cost of attrition)'); b.input(5, 1, pick(undefined, 900000, o), NUM);
  b.put(6, 0, 'Cost to replace a leaver, % of salary'); b.input(6, 1, pick(undefined, 0.3, o), PCT);
  const [OPEN, START, SAL, REPL] = [3, 4, 5, 6].map(r => A(r, 1, true));
  const H = 8, first = 9, last = first + 11;
  head(b, H, ['Month', 'Opening', 'Hires', 'Voluntary leavers', 'Involuntary leavers', 'Transfers in less out', 'Closing', 'Average', 'Attrition %', 'Voluntary attrition %', 'Hire rate %', 'Has data']);
  const ex = [[6, 3, 1, 0], [4, 2, 0, 1], [8, 4, 1, 0], [5, 5, 2, 0], [3, 2, 0, -1], [7, 3, 1, 0], [6, 4, 0, 0], [5, 6, 1, 0], [4, 2, 0, 0], [9, 3, 1, 2], [3, 4, 0, 0], [2, 3, 1, 0]];
  for (let r = first; r <= last; r++) {
    const i = r - first;
    b.put(r, 0, `=IF(${START}="","",EDATE(${START},${i}))`, { nf: 'mmm yyyy', ha: 'left' });
    b.put(r, 1, i === 0 ? `=IF(${OPEN}="","",${OPEN})` : `=${A(r - 1, 6)}`, { nf: '0' });
    for (let c = 2; c <= 5; c++) b.input(r, c, o.example ? ex[i][c - 2] : null, '0');
    const [op, hi, vo, inv, tr, cl, av] = [1, 2, 3, 4, 5, 6, 7].map(c => A(r, c));
    b.put(r, 6, `=IF(${op}="","",${op}+N(${hi})-N(${vo})-N(${inv})+N(${tr}))`, { nf: '0', b: true });
    b.put(r, 7, `=IF(${cl}="","",(${op}+${cl})/2)`, { nf: '0.0' });
    b.put(r, 8, `=IF(OR(${av}="",${A(r, 11)}=0),"",(N(${vo})+N(${inv}))/${av})`, { nf: '0.00%' });
    b.put(r, 9, `=IF(OR(${av}="",${A(r, 11)}=0),"",N(${vo})/${av})`, { nf: '0.00%' });
    b.put(r, 10, `=IF(OR(${av}="",${A(r, 11)}=0),"",N(${hi})/${av})`, { nf: '0.00%' });
    b.put(r, 11, `=IF(COUNT(${hi}:${tr})>0,1,0)`, { nf: '0', ...NOTE });
  }
  const rng = range(first, last), S = last + 2;
  b.section(S, 'Year so far', 2);
  const months = `SUM(${rng(11)})`;
  results(b, S + 1, [
    ['Months with data', `=${months}`, '0'],
    ['Hires', `=SUM(${rng(2)})`, '0'],
    ['Leavers', `=SUM(${rng(3)})+SUM(${rng(4)})`, '0'],
    ['Voluntary leavers', `=SUM(${rng(3)})`, '0'],
    ['Closing headcount', `=IF(${months}=0,"",INDEX(${rng(6)},${months}))`, '0', { b: true }],
    ['Average headcount', `=IF(${months}=0,"",SUMIFS(${rng(7)},${rng(11)},1)/${months})`, '0.0'],
    ['Attrition so far', `=IF(B${S + 7}="","",B${S + 4}/B${S + 7})`, PCT],
    ['Annualised attrition', `=IF(B${S + 8}="","",B${S + 8}*12/${months})`, PCT, { b: true }],
    ['Annualised voluntary attrition', `=IF(B${S + 7}="","",B${S + 5}/B${S + 7}*12/${months})`, PCT],
    ['Retention (1 less annualised attrition)', `=IF(B${S + 9}="","",1-B${S + 9})`, PCT],
    ['Headcount growth', `=IF(OR(B${S + 6}="",N(${OPEN})=0),"",B${S + 6}/${OPEN}-1)`, PCT],
    ['Estimated cost of attrition', `=IF(OR(${SAL}="",${REPL}=""),"",B${S + 4}*${SAL}*${REPL})`, NUM, TOTAL],
  ]);
  b.put(S + 14, 0, 'For attrition by department, put a Department column in your people list and use Insert > PivotTable.', NOTE);
  return b.sheet(name, { 0: 330, 1: 90, 2: 80, 3: 100, 4: 100, 5: 100, 6: 80, 7: 80, 8: 90, 9: 100, 10: 90, 11: 70 });
}

// ── HR: payroll register ────────────────────────────────────────────────

const DEPTS = ['Sales', 'Marketing', 'Finance', 'HR', 'Operations', 'Engineering', 'Customer support', 'Administration'];

export function payrollTemplate(o: PayrollOptions = {}, name = 'Payroll Register'): Sheet {
  const b = new Builder();
  b.put(0, 0, 'Payroll register', TITLE);
  b.put(1, 0, 'Fill in the blue cells. Rates apply to every employee; income tax is typed per person because it depends on local rules.', NOTE);
  const ins: [string, string | number | null, string][] = [
    ['Pay period', o.example ? 'October 2026' : null, ''],
    ['Employee pension / provident fund, % of basic', pick(undefined, 0.12, o), '0.00%'],
    ['Employer pension / provident fund, % of basic', pick(undefined, 0.12, o), '0.00%'],
    ['Employer social security and insurance, % of gross', pick(undefined, 0.0325, o), '0.00%'],
    ['Overtime pay factor', 1.5, '0.00'],
  ];
  ins.forEach(([l, v, nf], i) => { b.put(3 + i, 0, l); b.input(3 + i, 1, v, nf); });
  const [EEP, ERP, ERS, OTF] = [4, 5, 6, 7].map(r => A(r, 1, true));
  const H = 10, first = 11, rows = 40, last = first + rows - 1;
  head(b, H, ['Employee ID', 'Name', 'Department', 'Basic pay', 'Allowances', 'Overtime hours', 'Hourly rate', 'Overtime pay', 'Bonus', 'Gross pay', 'Pension / PF', 'Income tax withheld', 'Other deductions', 'Total deductions', 'Net pay', 'Employer contributions', 'Total employer cost'], [0, 1, 2]);
  const ex: [string, string, string, number, number, number, number, number, number, number][] = [
    ['E001', 'Asha Rao', 'Sales', 60000, 24000, 6, 400, 5000, 9000, 500],
    ['E002', 'Vikram Shah', 'Engineering', 90000, 36000, 0, 0, 0, 16000, 500],
    ['E003', 'Meera Iyer', 'Finance', 70000, 28000, 4, 450, 0, 11000, 500],
    ['E004', 'Rohan Das', 'Operations', 45000, 18000, 12, 300, 2000, 4500, 200],
  ];
  for (let r = first; r <= last; r++) {
    const e = o.example ? ex[r - first] : undefined;
    b.input(r, 0, e?.[0] ?? null); b.input(r, 1, e?.[1] ?? null); b.input(r, 2, e?.[2] ?? null);
    b.input(r, 3, e?.[3] ?? null, NUM); b.input(r, 4, e?.[4] ?? null, NUM); b.input(r, 5, e?.[5] ?? null, '0.0'); b.input(r, 6, e?.[6] ?? null, NUM2);
    b.input(r, 8, e?.[7] ?? null, NUM); b.input(r, 11, e?.[8] ?? null, NUM); b.input(r, 12, e?.[9] ?? null, NUM);
    const [basic, allow, hrs, rate, ot, bonus, gross, pf, tax, other, ded] = [3, 4, 5, 6, 7, 8, 9, 10, 11, 12, 13].map(c => A(r, c));
    const has = `COUNT(${basic},${allow},${hrs},${bonus})=0`;
    b.put(r, 7, `=N(${hrs})*N(${rate})*N(${OTF})`, { nf: NUM });
    b.put(r, 9, `=IF(${has},"",N(${basic})+N(${allow})+${ot}+N(${bonus}))`, { nf: NUM, b: true });
    b.put(r, 10, `=IF(${gross}="","",ROUND(N(${basic})*N(${EEP}),0))`, { nf: NUM });
    b.put(r, 13, `=IF(${gross}="","",${pf}+N(${tax})+N(${other}))`, { nf: NUM });
    b.put(r, 14, `=IF(${gross}="","",${gross}-${ded})`, { nf: NUM, b: true });
    b.put(r, 15, `=IF(${gross}="","",ROUND(N(${basic})*N(${ERP})+${gross}*N(${ERS}),0))`, { nf: NUM });
    b.put(r, 16, `=IF(${gross}="","",${gross}+${A(r, 15)})`, { nf: NUM });
  }
  b.validations.push({ id: newId('dv'), range: { r1: first, c1: 2, r2: last, c2: 2 }, rule: { kind: 'list', source: DEPTS.join(',') }, allowBlank: true, strict: false, errorStyle: 'information', inputMessage: 'Pick a department or type your own' });
  const rng = range(first, last), tot = last + 1;
  b.put(tot, 0, 'Total');
  b.put(tot, 1, `=COUNTA(${rng(1)})&" employees"`);
  for (const c of [3, 4, 7, 8, 9, 10, 11, 12, 13, 14, 15, 16]) b.put(tot, c, `=SUM(${rng(c)})`, { nf: NUM });
  b.styleRow(tot, 0, 16, TOTAL);
  const S = tot + 2;
  b.section(S, 'Cost by department', 5);
  head(b, S + 1, ['Department', 'Employees', 'Gross pay', 'Net pay', 'Employer cost', '% of total cost']);
  [...DEPTS, 'Other or not set'].forEach((d, i) => {
    const r = S + 2 + i, key = A(r, 0), other = i === DEPTS.length;
    b.put(r, 0, d);
    const sumOf = (c: number) => `=SUMIFS(${rng(c)},${rng(2)},${key})`;
    b.put(r, 1, other ? `=COUNTA(${rng(1)})-SUM(${A(S + 2, 1)}:${A(r - 1, 1)})` : `=COUNTIFS(${rng(2)},${key},${rng(1)},"<>")`, { nf: '0' });
    b.put(r, 2, other ? `=${A(tot, 9, true)}-SUM(${A(S + 2, 2)}:${A(r - 1, 2)})` : sumOf(9), { nf: NUM });
    b.put(r, 3, other ? `=${A(tot, 14, true)}-SUM(${A(S + 2, 3)}:${A(r - 1, 3)})` : sumOf(14), { nf: NUM });
    b.put(r, 4, other ? `=${A(tot, 16, true)}-SUM(${A(S + 2, 4)}:${A(r - 1, 4)})` : sumOf(16), { nf: NUM });
    b.put(r, 5, `=${A(r, 4)}/${A(tot, 16, true)}`, { nf: PCT });
  });
  return b.sheet(name, { 0: 330, 1: 150, 2: 130, 3: 100, 4: 100, 5: 80, 6: 90, 7: 100, 8: 90, 9: 110, 10: 100, 11: 110, 12: 100, 13: 110, 14: 110, 15: 110, 16: 120 });
}

// ── Sales: pipeline and forecast ────────────────────────────────────────

const STAGES = ['Prospecting', 'Qualified', 'Proposal', 'Negotiation', 'Closed won', 'Closed lost'];

export function salesPipelineTemplate(o: SalesPipelineOptions = {}, name = 'Sales Pipeline'): Sheet {
  const b = new Builder();
  b.put(0, 0, 'Sales pipeline and forecast', TITLE);
  b.put(1, 0, 'Fill in the blue cells: your quota, the forecast period, a win rate for each open stage, and the deals. The forecast is closed won plus open deals weighted by stage.', NOTE);
  b.put(3, 0, 'Quota for the period'); b.input(3, 1, pick(o.quota, 5_000_000, o), NUM);
  b.put(4, 0, 'Period starts'); b.input(4, 1, pick(undefined, 46296, o), DATE);
  b.put(5, 0, 'Period ends'); b.input(5, 1, pick(undefined, 46387, o), DATE);
  const [QUOTA, PS, PE] = ['$B$4', '$B$5', '$B$6'];
  // stage win rates: open stages are the person's own; won and lost are fixed by definition
  b.section(7, 'Win rate by stage', 4);
  head(b, 8, ['Stage', 'Win rate', 'Deals', 'Value', 'Weighted value']);
  const exRate = [0.1, 0.25, 0.5, 0.75];
  STAGES.forEach((s, i) => {
    const r = 9 + i;
    b.put(r, 0, s);
    if (i < 4) b.input(r, 1, o.example ? exRate[i] : null, '0%');
    else b.put(r, 1, i === 4 ? 1 : 0, { nf: '0%' });
  });
  const STAGE_T = '$A$10:$B$15';
  const H = 24, first = 25, rows = 60, last = first + rows - 1;
  head(b, H, ['Deal', 'Account', 'Owner', 'Stage', 'Value', 'Expected close', 'Win rate', 'Weighted value', 'In the period?', 'Next step'], [0, 1, 2, 3, 8, 9]);
  const ex: [string, string, string, string, number, number][] = [
    ['Annual licence', 'Sharma Traders', 'Asha', 'Closed won', 1_200_000, 46310],
    ['Expansion', 'Patel Industries', 'Asha', 'Negotiation', 900_000, 46340],
    ['New logo', 'Mehta and Sons', 'Rohan', 'Proposal', 1_500_000, 46360],
    ['Pilot', 'Rao Electronics', 'Rohan', 'Qualified', 600_000, 46375],
    ['Renewal', 'Iyer Foods', 'Meera', 'Closed won', 800_000, 46320],
    ['Upsell', 'Gupta Logistics', 'Meera', 'Prospecting', 400_000, 46420],
    ['Platform', 'Kapoor Retail', 'Asha', 'Closed lost', 700_000, 46330],
  ];
  for (let r = first; r <= last; r++) {
    const e = o.example ? ex[r - first] : undefined;
    for (let c = 0; c <= 3; c++) b.input(r, c, e?.[c] ?? null);
    b.input(r, 4, e?.[4] ?? null, NUM); b.input(r, 5, e?.[5] ?? null, DATE); b.input(r, 9, null);
    const [stage, val, close, rate] = [A(r, 3), A(r, 4), A(r, 5), A(r, 6)];
    b.put(r, 6, `=IF(${stage}="","",IFERROR(VLOOKUP(${stage},${STAGE_T},2,FALSE),""))`, { nf: '0%' });
    b.put(r, 7, `=IF(OR(${val}="",${rate}=""),"",${val}*${rate})`, { nf: NUM });
    b.put(r, 8, `=IF(OR(${close}="",${PS}="",${PE}=""),"",IF(AND(${close}>=${PS},${close}<=${PE}),"Yes","No"))`);
  }
  b.validations.push({ id: newId('dv'), range: { r1: first, c1: 3, r2: last, c2: 3 }, rule: { kind: 'list', source: STAGES.join(',') }, allowBlank: true, strict: true, inputMessage: 'Pick the deal stage' });
  const rng = range(first, last);
  STAGES.forEach((_, i) => {
    const r = 9 + i, key = A(r, 0);
    b.put(r, 2, `=COUNTIFS(${rng(3)},${key})`, { nf: '0' });
    b.put(r, 3, `=SUMIFS(${rng(4)},${rng(3)},${key})`, { nf: NUM });
    b.put(r, 4, `=SUMIFS(${rng(7)},${rng(3)},${key})`, { nf: NUM });
  });
  // forecast for the period, to the right of the stage table
  const open = (c: number) => `SUMIFS(${rng(c)},${rng(8)},"Yes",${rng(3)},"<>Closed won",${rng(3)},"<>Closed lost")`;
  b.put(3, 6, 'Forecast for the period', { ...HEAD, ha: 'left' }); b.styleRow(3, 7, 7, HEAD);
  results(b, 4, [
    ['Closed won', `=SUMIFS(${rng(4)},${rng(8)},"Yes",${rng(3)},"Closed won")`, NUM, GOOD],
    ['Open pipeline closing in the period', `=${open(4)}`, NUM],
    ['Weighted open pipeline', `=${open(7)}`, NUM],
    ['Forecast (won plus weighted open)', '=H5+H7', NUM, SUBTOTAL],
    ['Attainment so far', `=IF(N(${QUOTA})=0,"",H5/${QUOTA})`, PCT, { b: true }],
    ['Forecast attainment', `=IF(N(${QUOTA})=0,"",H8/${QUOTA})`, PCT],
    ['Gap to quota', `=IF(${QUOTA}="","",MAX(0,${QUOTA}-H8))`, NUM, BAD],
    ['Pipeline coverage of what is left', `=IF(OR(${QUOTA}="",${QUOTA}-H5<=0),"",H6/(${QUOTA}-H5))`, MULT],
    ['Win rate (won deals of all closed)', `=IF(COUNTIF(${rng(3)},"Closed*")=0,"",COUNTIF(${rng(3)},"Closed won")/COUNTIF(${rng(3)},"Closed*"))`, PCT],
    ['Average won deal', `=IF(COUNTIF(${rng(3)},"Closed won")=0,"",AVERAGEIFS(${rng(4)},${rng(3)},"Closed won"))`, NUM],
  ], 7);
  b.put(16, 6, 'Coverage of 3x or more is the usual rule of thumb.', NOTE);
  b.put(last + 2, 0, 'For a forecast by owner or month, select the deals and use Insert > PivotTable.', NOTE);
  return b.sheet(name, { 0: 200, 1: 150, 2: 110, 3: 110, 4: 120, 5: 110, 6: 260, 7: 130, 8: 110, 9: 200 });
}

// ── Sales: commission ───────────────────────────────────────────────────

export function commissionTemplate(o: CommissionOptions = {}, name = 'Sales Commission'): Sheet {
  const b = new Builder();
  b.put(0, 0, 'Sales commission calculator', TITLE);
  b.put(1, 0, 'Fill in the blue cells. Each tier pays its rate only on the sales that fall inside it, so pay rises smoothly with sales (accelerators above quota).', NOTE);
  b.section(3, 'Commission plan', 2);
  head(b, 4, ['Tier', 'Up to attainment of', 'Rate on sales in the tier']);
  const ex = [[1, 0.05], [1.5, 0.08], [null, 0.12]];
  ['Tier 1 (up to quota)', 'Tier 2 (accelerator)', 'Tier 3 (above tier 2)'].forEach((t, i) => {
    b.put(5 + i, 0, t);
    if (i < 2) b.input(5 + i, 1, o.example ? ex[i][0] : null, '0%'); else b.put(5 + i, 1, 'No limit', { ha: 'right', ...NOTE });
    b.input(5 + i, 2, o.example ? ex[i][1] : null, '0.00%');
  });
  b.put(8, 0, 'Cap on commission per person (blank for none)'); b.input(8, 1, null, NUM);
  const [T1, T2, R1, R2, R3, CAP] = ['$B$6', '$B$7', '$C$6', '$C$7', '$C$8', '$B$9'];
  const H = 11, first = 12, rows = 30, last = first + rows - 1;
  head(b, H, ['Sales person', 'Team', 'Quota', 'Actual sales', 'Attainment', 'Sales in tier 1', 'Sales in tier 2', 'Sales in tier 3', 'Commission', 'Effective rate', 'Base pay', 'Total pay'], [0, 1]);
  const exR: [string, string, number, number, number][] = [
    ['Asha', 'North', 4_000_000, 4_600_000, 600_000], ['Rohan', 'North', 3_500_000, 2_900_000, 550_000],
    ['Meera', 'South', 4_000_000, 6_500_000, 650_000], ['Vikram', 'South', 3_000_000, 3_000_000, 500_000],
  ];
  for (let r = first; r <= last; r++) {
    const e = o.example ? exR[r - first] : undefined;
    b.input(r, 0, e?.[0] ?? null); b.input(r, 1, e?.[1] ?? null); b.input(r, 2, e?.[2] ?? null, NUM); b.input(r, 3, e?.[3] ?? null, NUM); b.input(r, 10, e?.[4] ?? null, NUM);
    const [q, act, t1, t2, t3, com] = [2, 3, 5, 6, 7, 8].map(c => A(r, c));
    const live = `OR(${q}="",${act}="")`;
    b.put(r, 4, `=IF(OR(${live},N(${q})=0),"",${act}/${q})`, { nf: PCT, b: true });
    b.put(r, 5, `=IF(${live},"",MIN(${act},${q}*${T1}))`, { nf: NUM });
    b.put(r, 6, `=IF(${live},"",MAX(0,MIN(${act},${q}*${T2})-${q}*${T1}))`, { nf: NUM });
    b.put(r, 7, `=IF(${live},"",MAX(0,${act}-${q}*${T2}))`, { nf: NUM });
    b.put(r, 8, `=IF(${live},"",IF(${CAP}="",${t1}*N(${R1})+${t2}*N(${R2})+${t3}*N(${R3}),MIN(${CAP},${t1}*N(${R1})+${t2}*N(${R2})+${t3}*N(${R3}))))`, { nf: NUM, b: true });
    b.put(r, 9, `=IF(OR(${com}="",N(${act})=0),"",${com}/${act})`, { nf: '0.00%' });
    b.put(r, 11, `=IF(AND(${com}="",${A(r, 10)}=""),"",N(${com})+N(${A(r, 10)}))`, { nf: NUM });
  }
  const rng = range(first, last), tot = last + 1;
  b.put(tot, 0, 'Total');
  for (const c of [2, 3, 5, 6, 7, 8, 10, 11]) b.put(tot, c, `=SUM(${rng(c)})`, { nf: NUM });
  b.put(tot, 4, `=IF(N(${A(tot, 2)})=0,"",${A(tot, 3)}/${A(tot, 2)})`, { nf: PCT });
  b.put(tot, 9, `=IF(N(${A(tot, 3)})=0,"",${A(tot, 8)}/${A(tot, 3)})`, { nf: '0.00%' });
  b.styleRow(tot, 0, 11, TOTAL);
  b.put(tot + 2, 0, 'People at or over quota'); b.put(tot + 2, 1, `=COUNTIF(${rng(4)},">=1")`, { nf: '0' });
  b.put(tot + 3, 0, 'Commission as % of sales'); b.put(tot + 3, 1, `=${A(tot, 9)}`, { nf: '0.00%' });
  return b.sheet(name, { 0: 300, 1: 130, 2: 120, 3: 120, 4: 100, 5: 120, 6: 120, 7: 120, 8: 120, 9: 100, 10: 110, 11: 120 });
}

// ── Marketing: campaign ROI and unit economics ──────────────────────────

const CHANNELS = ['Search', 'Social', 'Display', 'Email', 'Events', 'Content and SEO', 'Partners and affiliates', 'Other'];

export function marketingRoiTemplate(o: MarketingRoiOptions = {}, name = 'Marketing ROI'): Sheet {
  const b = new Builder();
  b.put(0, 0, 'Marketing campaign ROI', TITLE);
  b.put(1, 0, 'Fill in the blue cells for each campaign. The funnel rates, cost per lead, CAC, ROAS and ROI work themselves out, by campaign and by channel.', NOTE);
  b.put(3, 0, 'Gross margin, % of revenue (for ROI and LTV)'); b.input(3, 1, pick(undefined, 0.6, o), PCT);
  b.put(4, 0, 'Average revenue per customer per month'); b.input(4, 1, pick(undefined, 4000, o), NUM);
  b.put(5, 0, 'Monthly customer churn'); b.input(5, 1, pick(undefined, 0.03, o), '0.00%');
  const [GM, ARPU, CHURN] = ['$B$4', '$B$5', '$B$6'];
  const H = 8, first = 9, rows = 30, last = first + rows - 1;
  head(b, H, ['Campaign', 'Channel', 'Spend', 'Impressions', 'Clicks', 'Leads', 'Customers won', 'Revenue', 'Click-through rate', 'Cost per click', 'Click to lead', 'Cost per lead', 'Lead to customer', 'CAC', 'ROAS', 'ROI'], [0, 1]);
  const ex: [string, string, number, number, number, number, number, number][] = [
    ['Diwali search', 'Search', 250000, 900000, 27000, 1350, 95, 1_100_000],
    ['Instagram reels', 'Social', 180000, 1_500_000, 22500, 900, 40, 420000],
    ['Newsletter', 'Email', 20000, 60000, 4800, 380, 30, 260000],
    ['Trade fair', 'Events', 300000, 0, 0, 220, 18, 650000],
  ];
  for (let r = first; r <= last; r++) {
    const e = o.example ? ex[r - first] : undefined;
    b.input(r, 0, e?.[0] ?? null); b.input(r, 1, e?.[1] ?? null);
    for (let c = 2; c <= 7; c++) b.input(r, c, e?.[c] ?? null, NUM);
    ratios(b, r);
  }
  b.validations.push({ id: newId('dv'), range: { r1: first, c1: 1, r2: last, c2: 1 }, rule: { kind: 'list', source: CHANNELS.join(',') }, allowBlank: true, strict: false, errorStyle: 'information', inputMessage: 'Pick a channel or type your own' });
  const rng = range(first, last), tot = last + 1;
  b.put(tot, 0, 'Total');
  for (let c = 2; c <= 7; c++) b.put(tot, c, `=SUM(${rng(c)})`, { nf: NUM });
  ratios(b, tot);
  b.styleRow(tot, 0, 15, TOTAL);
  function ratios(bb: Builder, r: number) {
    const [sp, imp, cl, ld, cu, rev] = [2, 3, 4, 5, 6, 7].map(c => A(r, c));
    const div = (x: string, y: string, nf: string, c: number) => bb.put(r, c, `=IF(N(${y})=0,"",${x}/${y})`, { nf });
    div(cl, imp, '0.00%', 8); div(sp, cl, NUM2, 9); div(ld, cl, '0.0%', 10); div(sp, ld, NUM2, 11); div(cu, ld, '0.0%', 12); div(sp, cu, NUM, 13);
    bb.put(r, 14, `=IF(N(${sp})=0,"",${rev}/${sp})`, { nf: MULT, b: true });
    bb.put(r, 15, `=IF(OR(N(${sp})=0,${GM}=""),"",(${rev}*${GM}-${sp})/${sp})`, { nf: PCT, b: true });
  }
  const S = tot + 2;
  b.section(S, 'By channel', 6);
  head(b, S + 1, ['Channel', 'Spend', 'Leads', 'Customers', 'Revenue', 'CAC', 'ROAS']);
  [...CHANNELS].forEach((ch, i) => {
    const r = S + 2 + i, key = A(r, 0);
    b.put(r, 0, ch);
    [[1, 2], [2, 5], [3, 6], [4, 7]].forEach(([c, src]) => b.put(r, c, `=SUMIFS(${rng(src)},${rng(1)},${key})`, { nf: NUM }));
    b.put(r, 5, `=IF(${A(r, 3)}=0,"",${A(r, 1)}/${A(r, 3)})`, { nf: NUM });
    b.put(r, 6, `=IF(${A(r, 1)}=0,"",${A(r, 4)}/${A(r, 1)})`, { nf: MULT });
  });
  const U = S + 3 + CHANNELS.length;
  b.section(U, 'Unit economics', 1);
  const CAC = A(tot, 13, true);
  results(b, U + 1, [
    ['Blended CAC', `=${CAC}`, NUM],
    ['Customer lifetime (months)', `=IF(N(${CHURN})=0,"",1/${CHURN})`, '0.0'],
    ['Lifetime value (LTV)', `=IF(OR(N(${CHURN})=0,${ARPU}="",${GM}=""),"",${ARPU}*${GM}/${CHURN})`, NUM, { b: true }],
    ['LTV to CAC', `=IF(OR(B${U + 4}="",N(B${U + 2})=0),"",B${U + 4}/B${U + 2})`, MULT, SUBTOTAL],
    ['CAC payback (months)', `=IF(OR(N(B${U + 2})=0,N(${ARPU})=0,N(${GM})=0),"",B${U + 2}/(${ARPU}*${GM}))`, '0.0'],
  ]);
  b.put(U + 4, 2, 'Above 3x is healthy; below 1x loses money on each customer.', NOTE);
  return b.sheet(name, { 0: 290, 1: 130, 2: 110, 3: 110, 4: 90, 5: 80, 6: 90, 7: 120, 8: 90, 9: 90, 10: 90, 11: 90, 12: 90, 13: 100, 14: 80, 15: 80 });
}

// ── SaaS metrics ────────────────────────────────────────────────────────

export function saasMetricsTemplate(o: SaasMetricsOptions = {}, name = 'SaaS Metrics'): Sheet {
  const b = new Builder();
  b.put(0, 0, 'SaaS metrics: MRR, churn and retention', TITLE);
  b.put(1, 0, 'Fill in the blue cells month by month. The MRR bridge, churn rates, net revenue retention, quick ratio and CAC work themselves out.', NOTE);
  b.put(3, 0, 'Opening MRR'); b.input(3, 1, pick(o.mrr, 1_000_000, o), NUM);
  b.put(4, 0, 'Opening customers'); b.input(4, 1, pick(o.customers, 400, o), '0');
  b.put(5, 0, 'First month'); b.input(5, 1, pick(o.start, 46113, o), 'mmm yyyy');
  b.put(6, 0, 'Gross margin, % of revenue'); b.input(6, 1, pick(undefined, 0.78, o), PCT);
  const [MRR0, CUST0, START, GM] = ['$B$4', '$B$5', '$B$6', '$B$7'];
  const H = 9, first = 10, last = first + 11;
  head(b, H, ['Month', 'Opening MRR', 'New MRR', 'Expansion', 'Contraction', 'Churned MRR', 'Closing MRR', 'MRR growth', 'New customers', 'Lost customers', 'Customers', 'ARPA', 'Customer churn', 'Gross MRR churn', 'Net revenue retention', 'Quick ratio', 'Sales and marketing spend', 'CAC']);
  const ex = [[60, 25, 8, 15, 22, 9, 450], [70, 30, 6, 12, 25, 7, 480], [55, 20, 10, 20, 18, 11, 430], [80, 35, 5, 10, 28, 6, 520], [65, 28, 9, 14, 21, 8, 470], [90, 40, 7, 16, 30, 9, 560]];
  for (let r = first; r <= last; r++) {
    const i = r - first, e = o.example ? ex[i] : undefined;
    b.put(r, 0, `=IF(${START}="","",EDATE(${START},${i}))`, { nf: 'mmm yyyy', ha: 'left' });
    b.put(r, 1, i === 0 ? `=IF(${MRR0}="","",${MRR0})` : `=${A(r - 1, 6)}`, { nf: NUM });
    for (let c = 2; c <= 5; c++) b.input(r, c, e ? e[c - 2] * 1000 : null, NUM);
    b.input(r, 8, e?.[4] ?? null, '0'); b.input(r, 9, e?.[5] ?? null, '0'); b.input(r, 16, e ? e[6] * 1000 : null, NUM);
    const [op, nw, ex2, co, ch, cl, nc, lc, cu] = [1, 2, 3, 4, 5, 6, 8, 9, 10].map(c => A(r, c));
    const has = `COUNT(${nw}:${ch})>0`;
    b.put(r, 6, `=IF(${op}="","",${op}+N(${nw})+N(${ex2})-N(${co})-N(${ch}))`, { nf: NUM, b: true });
    b.put(r, 7, `=IF(OR(${cl}="",N(${op})=0,NOT(${has})),"",${cl}/${op}-1)`, { nf: PCT });
    const prevCust = i === 0 ? `IF(${CUST0}="","",${CUST0})` : A(r - 1, 10);
    b.put(r, 10, `=IF(${prevCust}="","",${prevCust}+N(${nc})-N(${lc}))`, { nf: '0' });
    b.put(r, 11, `=IF(OR(${cl}="",N(${cu})=0),"",${cl}/${cu})`, { nf: NUM });
    b.put(r, 12, `=IF(OR(${lc}="",N(${prevCust})=0),"",${lc}/${prevCust})`, { nf: '0.00%' });
    b.put(r, 13, `=IF(OR(NOT(${has}),N(${op})=0),"",(N(${co})+N(${ch}))/${op})`, { nf: '0.00%' });
    b.put(r, 14, `=IF(OR(NOT(${has}),N(${op})=0),"",(${op}+N(${ex2})-N(${co})-N(${ch}))/${op})`, { nf: '0.0%' });
    b.put(r, 15, `=IF(OR(NOT(${has}),N(${co})+N(${ch})=0),"",(N(${nw})+N(${ex2}))/(N(${co})+N(${ch})))`, { nf: MULT });
    b.put(r, 17, `=IF(OR(${A(r, 16)}="",N(${nc})=0),"",${A(r, 16)}/${nc})`, { nf: NUM });
  }
  const rng = range(first, last), S = last + 2;
  const months = `COUNT(${rng(2)})`;
  b.section(S, 'Summary', 2);
  results(b, S + 1, [
    ['Months with data', `=${months}`, '0'],
    ['Latest MRR', `=IF(${months}=0,"",INDEX(${rng(6)},${months}))`, NUM, { b: true }],
    ['Annual recurring revenue (ARR)', `=IF(B${S + 3}="","",B${S + 3}*12)`, NUM, SUBTOTAL],
    ['Net revenue retention over the period', `=IF(OR(${months}=0,N(${MRR0})=0),"",(${MRR0}+SUM(${rng(3)})-SUM(${rng(4)})-SUM(${rng(5)}))/${MRR0})`, '0.0%'],
    ['Gross revenue retention over the period', `=IF(OR(${months}=0,N(${MRR0})=0),"",(${MRR0}-SUM(${rng(4)})-SUM(${rng(5)}))/${MRR0})`, '0.0%'],
    ['Average monthly customer churn', `=IF(COUNT(${rng(12)})=0,"",AVERAGE(${rng(12)}))`, '0.00%'],
    ['Average CAC', `=IF(SUM(${rng(8)})=0,"",SUM(${rng(16)})/SUM(${rng(8)}))`, NUM],
    ['Lifetime value (ARPA x margin / churn)', `=IF(OR(B${S + 7}="",N(B${S + 7})=0,${GM}=""),"",INDEX(${rng(11)},${months})*${GM}/B${S + 7})`, NUM],
    ['LTV to CAC', `=IF(OR(B${S + 9}="",N(B${S + 8})=0),"",B${S + 9}/B${S + 8})`, MULT, { b: true }],
    ['CAC payback (months)', `=IF(OR(B${S + 8}="",${GM}="",${months}=0),"",B${S + 8}/(INDEX(${rng(11)},${months})*${GM}))`, '0.0'],
  ]);
  b.put(S + 12, 0, 'Net revenue retention above 100% means existing customers grow faster than they churn. A quick ratio above 4x is strong.', NOTE);
  return b.sheet(name, { 0: 290, 1: 110, 2: 100, 3: 100, 4: 100, 5: 100, 6: 110, 7: 90, 8: 90, 9: 90, 10: 90, 11: 90, 12: 90, 13: 90, 14: 100, 15: 80, 16: 110, 17: 90 });
}

// ── Operations: inventory planning ──────────────────────────────────────

export function inventoryPlanningTemplate(o: InventoryPlanningOptions = {}, name = 'Inventory Planning'): Sheet {
  const b = new Builder();
  b.put(0, 0, 'Inventory planning: EOQ, safety stock and reorder points', TITLE);
  b.put(1, 0, 'Fill in the blue cells for each item. Items at or below their reorder point are flagged with how much to order; ABC classes rank items by annual value (A: top 80%, B: next 15%, C: the rest).', NOTE);
  b.put(3, 0, 'Service level (chance of not running out)'); b.input(3, 1, pick(o.serviceLevel, 0.95, o), '0.0%');
  b.put(4, 0, 'Holding cost per year, % of unit cost'); b.input(4, 1, pick(undefined, 0.25, o), PCT);
  b.put(5, 0, 'Days in the year'); b.input(5, 1, pick(undefined, 365, o), '0');
  const [SL, HOLD, DAYS] = ['$B$4', '$B$5', '$B$6'];
  b.put(6, 0, 'Safety factor (z)'); b.put(6, 1, `=IF(OR(${SL}="",${SL}<=0,${SL}>=1),"",NORM.S.INV(${SL}))`, { nf: '0.00' });
  const Z = '$B$7';
  const H = 9, first = 10, rows = 50, last = first + rows - 1;
  head(b, H, ['SKU', 'Item', 'Unit cost', 'Annual demand (units)', 'Cost per order', 'Lead time (days)', 'Daily demand std dev', 'On hand', 'On order', 'Daily demand', 'EOQ', 'Safety stock', 'Reorder point', 'Action', 'Days of cover', 'Annual value', 'ABC class', 'Stock value'], [0, 1, 13, 16]);
  const ex: [string, string, number, number, number, number, number, number, number][] = [
    ['SKU-01', 'Steel bolts', 12, 36500, 800, 7, 25, 900, 0],
    ['SKU-02', 'Copper wire', 450, 4000, 1500, 14, 4, 200, 0],
    ['SKU-03', 'Control boards', 2800, 1200, 2500, 30, 1.5, 150, 50],
    ['SKU-04', 'Packing boxes', 18, 20000, 600, 5, 15, 1200, 0],
    ['SKU-05', 'Motors', 5200, 600, 3000, 21, 0.8, 20, 0],
  ];
  for (let r = first; r <= last; r++) {
    const e = o.example ? ex[r - first] : undefined;
    b.input(r, 0, e?.[0] ?? null); b.input(r, 1, e?.[1] ?? null);
    [2, 3, 4, 5, 6, 7, 8].forEach((c, j) => b.input(r, c, e?.[2 + j] ?? null, c === 2 || c === 4 ? NUM2 : c === 6 ? '0.0' : NUM));
    const [cost, dem, ordc, lt, sd, oh, oo, dd, eoq, ss, rop, val] = [2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12, 15].map(c => A(r, c));
    b.put(r, 9, `=IF(OR(${dem}="",N(${DAYS})=0),"",${dem}/${DAYS})`, { nf: '0.0' });
    b.put(r, 10, `=IF(OR(${dem}="",${ordc}="",N(${cost})=0,N(${HOLD})=0),"",SQRT(2*${dem}*${ordc}/(${HOLD}*${cost})))`, { nf: NUM });
    b.put(r, 11, `=IF(OR(${dd}="",${lt}="",${Z}=""),"",${Z}*N(${sd})*SQRT(${lt}))`, { nf: NUM });
    b.put(r, 12, `=IF(OR(${dd}="",${lt}="",${ss}=""),"",${dd}*${lt}+${ss})`, { nf: NUM, b: true });
    b.put(r, 13, `=IF(OR(${rop}="",${oh}=""),"",IF(N(${oh})+N(${oo})<=${rop},"Order "&TEXT(IF(${eoq}="",${rop}-${oh}-N(${oo}),ROUNDUP(${eoq},0)),"#,##0"),"OK"))`);
    b.put(r, 14, `=IF(OR(${oh}="",N(${dd})=0),"",${oh}/${dd})`, { nf: '0' });
    b.put(r, 15, `=IF(OR(${cost}="",${dem}=""),"",${cost}*${dem})`, { nf: NUM });
    b.put(r, 16, `=IF(${val}="","",IF(SUMIF(${A(first, 15, true)}:${A(last, 15, true)},">"&${val})/SUM(${A(first, 15, true)}:${A(last, 15, true)})<0.8,"A",IF(SUMIF(${A(first, 15, true)}:${A(last, 15, true)},">"&${val})/SUM(${A(first, 15, true)}:${A(last, 15, true)})<0.95,"B","C")))`, { ha: 'left' });
    b.put(r, 17, `=IF(OR(${oh}="",${cost}=""),"",${oh}*${cost})`, { nf: NUM });
  }
  const rng = range(first, last), S = last + 2;
  b.section(S, 'Summary', 2);
  results(b, S + 1, [
    ['Items to reorder now', `=COUNTIF(${rng(13)},"Order*")`, '0', BAD],
    ['Stock value on hand', `=SUM(${rng(17)})`, NUM, { b: true }],
    ['Annual value of demand', `=SUM(${rng(15)})`, NUM],
    ['Inventory turns (annual value / stock value)', `=IF(B${S + 3}=0,"",B${S + 4}/B${S + 3})`, MULT],
    ['A items', `=COUNTIF(${rng(16)},"A")`, '0'],
    ['B items', `=COUNTIF(${rng(16)},"B")`, '0'],
    ['C items', `=COUNTIF(${rng(16)},"C")`, '0'],
  ]);
  b.put(S + 9, 0, 'Count A items often and keep them tight; C items can be ordered in bulk with simple rules.', NOTE);
  return b.sheet(name, { 0: 290, 1: 150, 2: 100, 3: 110, 4: 100, 5: 90, 6: 100, 7: 90, 8: 90, 9: 90, 10: 90, 11: 90, 12: 100, 13: 120, 14: 90, 15: 120, 16: 70, 17: 120 });
}

// ── Procurement: vendor scorecard ───────────────────────────────────────

const CRITERIA = ['Quality', 'On-time delivery', 'Price', 'Responsiveness', 'Compliance and risk'];

export function vendorScorecardTemplate(o: VendorScorecardOptions = {}, name = 'Vendor Scorecard'): Sheet {
  const b = new Builder();
  b.put(0, 0, 'Vendor scorecard', TITLE);
  b.put(1, 0, 'Fill in the blue cells: a weight for each criterion and a score from 1 (poor) to 5 (excellent) for each vendor. Ratings: Preferred 4.5+, Approved 3.5+, Watch 2.5+, else Replace.', NOTE);
  const W = 4, H = 7, first = 8, rows = 30, last = first + rows - 1;
  const C0 = 3, C1 = C0 + CRITERIA.length - 1;   // score columns D:H
  b.put(W, 0, 'Weight of each criterion', { b: true });
  const exW = [0.3, 0.25, 0.2, 0.15, 0.1];
  CRITERIA.forEach((c, i) => { b.put(W - 1, C0 + i, c, { ...HEAD }); b.input(W, C0 + i, o.example ? exW[i] : null, '0%'); });
  b.put(W, C1 + 1, `=SUM(${A(W, C0)}:${A(W, C1)})`, { nf: '0%', b: true });
  b.put(W, C1 + 2, `=IF(${A(W, C1 + 1)}=0,"",IF(ROUND(${A(W, C1 + 1)},4)=1,"Weights add up to 100%","Weights add up to "&TEXT(${A(W, C1 + 1)},"0%")&"; scores are scaled to match"))`, NOTE);
  head(b, H, ['Vendor', 'Category', 'Annual spend', ...CRITERIA, 'Weighted score', 'Rating', 'Rank', 'Spend x score'], [0, 1, 9]);
  const ex: [string, string, number, number[]][] = [
    ['Patel Industries', 'Raw materials', 4_200_000, [5, 4, 3, 4, 5]], ['Gupta Logistics', 'Freight', 1_800_000, [4, 3, 4, 3, 4]],
    ['Rao Electronics', 'Components', 2_600_000, [3, 2, 4, 2, 3]], ['Mehta Packaging', 'Packaging', 900_000, [2, 2, 3, 2, 2]],
  ];
  const WROW = `${A(W, C0, true)}:${A(W, C1, true)}`;
  for (let r = first; r <= last; r++) {
    const e = o.example ? ex[r - first] : undefined;
    b.input(r, 0, e?.[0] ?? null); b.input(r, 1, e?.[1] ?? null); b.input(r, 2, e?.[2] ?? null, NUM);
    CRITERIA.forEach((_, i) => b.input(r, C0 + i, e?.[3][i] ?? null, '0'));
    const sc = `${A(r, C0)}:${A(r, C1)}`, ws = A(r, C1 + 1);
    b.put(r, C1 + 1, `=IF(OR(COUNT(${sc})=0,SUM(${WROW})=0),"",SUMPRODUCT(${WROW},${sc})/SUMIFS(${WROW},${sc},"<>"))`, { nf: '0.00', b: true });
    b.put(r, C1 + 2, `=IF(${ws}="","",IF(${ws}>=4.5,"Preferred",IF(${ws}>=3.5,"Approved",IF(${ws}>=2.5,"Watch","Replace"))))`);
    b.put(r, C1 + 3, `=IF(${ws}="","",COUNTIF(${A(first, C1 + 1, true)}:${A(last, C1 + 1, true)},">"&${ws})+1)`, { nf: '0' });
    b.put(r, C1 + 4, `=IF(${ws}="",0,N(${A(r, 2)})*${ws})`, { nf: NUM, ...NOTE });
  }
  b.validations.push({ id: newId('dv'), range: { r1: first, c1: C0, r2: last, c2: C1 }, rule: { kind: 'whole', op: 'between', v1: '1', v2: '5' }, allowBlank: true, strict: true, inputMessage: 'Score 1 (poor) to 5 (excellent)', errorMessage: 'Scores run from 1 to 5.' });
  const rng = range(first, last), S = last + 2;
  b.section(S, 'Spend by rating', 3);
  head(b, S + 1, ['Rating', 'Vendors', 'Annual spend', '% of spend']);
  ['Preferred', 'Approved', 'Watch', 'Replace'].forEach((k, i) => {
    const r = S + 2 + i;
    b.put(r, 0, k);
    b.put(r, 1, `=COUNTIF(${rng(C1 + 2)},${A(r, 0)})`, { nf: '0' });
    b.put(r, 2, `=SUMIFS(${rng(2)},${rng(C1 + 2)},${A(r, 0)})`, { nf: NUM });
    b.put(r, 3, `=IF(SUM(${rng(2)})=0,"",${A(r, 2)}/SUM(${rng(2)}))`, { nf: PCT });
  });
  const t = S + 6;
  b.put(t, 0, 'Spend-weighted average score'); b.put(t, 1, `=IF(SUMIFS(${rng(2)},${rng(C1 + 1)},"<>")=0,"",SUM(${rng(C1 + 4)})/SUMIFS(${rng(2)},${rng(C1 + 1)},"<>"))`, { nf: '0.00', b: true });
  b.put(t + 1, 0, 'Spend at risk (Watch and Replace)'); b.put(t + 1, 1, `=${A(S + 4, 2)}+${A(S + 5, 2)}`, { nf: NUM, ...BAD });
  return b.sheet(name, { 0: 260, 1: 140, 2: 120, 3: 90, 4: 110, 5: 90, 6: 120, 7: 130, 8: 110, 9: 100, 10: 70, 11: 120 });
}

// ── Projects: earned value tracker ──────────────────────────────────────

export function projectTrackerTemplate(o: ProjectTrackerOptions = {}, name = 'Project Tracker'): Sheet {
  const b = new Builder();
  b.put(0, 0, 'Project tracker with earned value', TITLE);
  b.put(1, 0, 'Fill in the blue cells. Planned value assumes each task\'s budget is spent evenly from start to finish; earned value is budget times % complete.', NOTE);
  b.put(3, 0, 'Project'); b.input(3, 1, o.example ? 'Warehouse automation' : null);
  b.put(4, 0, 'Status date'); b.input(4, 1, pick(o.statusDate, 46330, o), DATE);
  const SD = '$B$5';
  const H = 22, first = 23, rows = 40, last = first + rows - 1;
  head(b, H, ['Task', 'Owner', 'Start', 'Finish', 'Working days', 'Budget', '% complete', 'Actual cost', 'Planned %', 'Planned value (PV)', 'Earned value (EV)', 'Schedule variance', 'Cost variance', 'SPI', 'CPI', 'Status'], [0, 1, 15]);
  const ex: [string, string, number, number, number, number, number][] = [
    ['Requirements', 'Meera', 46204, 46225, 300000, 1, 320000],
    ['Design', 'Vikram', 46226, 46265, 600000, 1, 560000],
    ['Build', 'Rohan', 46266, 46355, 2_400_000, 0.55, 1_500_000],
    ['Testing', 'Asha', 46330, 46385, 500000, 0.1, 40000],
    ['Go-live and training', 'Meera', 46386, 46400, 200000, 0, 0],
  ];
  for (let r = first; r <= last; r++) {
    const e = o.example ? ex[r - first] : undefined;
    b.input(r, 0, e?.[0] ?? null); b.input(r, 1, e?.[1] ?? null); b.input(r, 2, e?.[2] ?? null, DATE); b.input(r, 3, e?.[3] ?? null, DATE);
    b.input(r, 5, e?.[4] ?? null, NUM); b.input(r, 6, e?.[5] ?? null, '0%'); b.input(r, 7, e?.[6] ?? null, NUM);
    const [st, fi, bud, pc, ac, pp, pv, ev, spi] = [2, 3, 5, 6, 7, 8, 9, 10, 13].map(c => A(r, c));
    b.put(r, 4, `=IF(OR(${st}="",${fi}=""),"",NETWORKDAYS(${st},${fi}))`, { nf: '0' });
    b.put(r, 8, `=IF(OR(${st}="",${fi}="",${SD}=""),"",IF(${SD}<${st},0,IF(${SD}>=${fi},1,(${SD}-${st})/(${fi}-${st}))))`, { nf: '0%' });
    b.put(r, 9, `=IF(OR(${pp}="",${bud}=""),"",${bud}*${pp})`, { nf: NUM });
    b.put(r, 10, `=IF(${bud}="","",${bud}*N(${pc}))`, { nf: NUM });
    b.put(r, 11, `=IF(OR(${ev}="",${pv}=""),"",${ev}-${pv})`, { nf: NUM });
    b.put(r, 12, `=IF(OR(${ev}="",${ac}=""),"",${ev}-${ac})`, { nf: NUM });
    b.put(r, 13, `=IF(OR(${ev}="",N(${pv})=0),"",${ev}/${pv})`, { nf: '0.00' });
    b.put(r, 14, `=IF(OR(${ev}="",N(${ac})=0),"",${ev}/${ac})`, { nf: '0.00' });
    b.put(r, 15, `=IF(${A(r, 0)}="","",IF(N(${pc})>=1,"Done",IF(AND(${fi}<>"",${SD}<>"",${SD}>${fi}),"Overdue",IF(AND(${spi}<>"",N(${spi})<0.9),"Behind",IF(N(${pp})=0,"Not started","On track")))))`);
  }
  b.validations.push({ id: newId('dv'), range: { r1: first, c1: 6, r2: last, c2: 6 }, rule: { kind: 'decimal', op: 'between', v1: '0', v2: '1' }, allowBlank: true, strict: true, inputMessage: '0% to 100%', errorMessage: '% complete runs from 0% to 100%.' });
  const rng = range(first, last);
  b.section(6, 'Earned value summary', 2);
  const s = (c: number) => `SUM(${rng(c)})`;
  results(b, 7, [
    ['Budget at completion (BAC)', `=${s(5)}`, NUM, { b: true }],
    ['Planned value to date (PV)', `=${s(9)}`, NUM],
    ['Earned value to date (EV)', `=${s(10)}`, NUM],
    ['Actual cost to date (AC)', `=${s(7)}`, NUM],
    ['Schedule variance (EV less PV)', '=B10-B9', NUM],
    ['Cost variance (EV less AC)', '=B10-B11', NUM],
    ['Schedule performance index (SPI)', '=IF(B9=0,"",B10/B9)', '0.00', { b: true }],
    ['Cost performance index (CPI)', '=IF(B11=0,"",B10/B11)', '0.00', { b: true }],
    ['Estimate at completion (EAC = BAC / CPI)', '=IF(OR(B15="",N(B15)=0),"",B8/B15)', NUM, SUBTOTAL],
    ['Estimate to complete (EAC less AC)', '=IF(B16="","",B16-B11)', NUM],
    ['Variance at completion (BAC less EAC)', '=IF(B16="","",B8-B16)', NUM],
    ['Cost efficiency needed for the rest (TCPI)', '=IF(OR(B8=0,B8-B11=0),"",(B8-B10)/(B8-B11))', '0.00'],
    ['Overall % complete', '=IF(B8=0,"",B10/B8)', PCT],
    ['Tasks overdue or behind', `=COUNTIF(${rng(15)},"Overdue")+COUNTIF(${rng(15)},"Behind")`, '0', BAD],
  ]);
  b.put(13, 2, 'Below 1: behind schedule', NOTE); b.put(14, 2, 'Below 1: over budget', NOTE);
  return b.sheet(name, { 0: 300, 1: 110, 2: 100, 3: 100, 4: 90, 5: 110, 6: 90, 7: 110, 8: 80, 9: 120, 10: 120, 11: 110, 12: 110, 13: 70, 14: 70, 15: 100 });
}

