// Department add-on. Operations and procurement: inventory planning and the vendor scorecard.
// Loaded only once the add-on is installed; it registers its sheets with the add-on registry.

import type { Sheet } from '../../types';
import { newId } from '../../address';
import { Builder, A, pick, TITLE, NOTE, HEAD, NUM, NUM2, PCT, MULT } from '../builder';
import { BAD, range, head, results } from './shared';
import type { InventoryPlanningOptions, VendorScorecardOptions } from './shared';
import { registerBuilders } from '../addonRegistry';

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

registerBuilders({ inventoryPlanning: inventoryPlanningTemplate, vendorScorecard: vendorScorecardTemplate } as never);
