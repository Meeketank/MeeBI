// Department add-on. Sales and revenue: pipeline and forecast, commission, and SaaS metrics.
// Loaded only once the add-on is installed; it registers its sheets with the add-on registry.

import type { Sheet } from '../../types';
import { newId } from '../../address';
import { Builder, A, pick, TITLE, NOTE, HEAD, TOTAL, SUBTOTAL, NUM, PCT, DATE, MULT } from '../builder';
import { BAD, GOOD, range, head, results } from './shared';
import type { SalesPipelineOptions, CommissionOptions, SaasMetricsOptions } from './shared';
import { registerBuilders } from '../addonRegistry';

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

registerBuilders({ salesPipeline: salesPipelineTemplate, commission: commissionTemplate, saasMetrics: saasMetricsTemplate } as never);
