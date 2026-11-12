// Department add-on. Marketing: campaign ROI and unit economics.
// Loaded only once the add-on is installed; it registers its sheets with the add-on registry.

import type { Sheet } from '../../types';
import { newId } from '../../address';
import { Builder, A, pick, TITLE, NOTE, TOTAL, SUBTOTAL, NUM, NUM2, PCT, MULT } from '../builder';
import { range, head, results } from './shared';
import type { MarketingRoiOptions } from './shared';
import { registerBuilders } from '../addonRegistry';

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

registerBuilders({ marketingRoi: marketingRoiTemplate } as never);
