// Ask answers like an analyst, not with one total: a relationship is tested (strength, shape,
// break-even, whether it holds inside each group), a split says why the leader leads and where
// the weak spot is, and every deep answer carries what to do and the caveats. The tables are
// made up with planted patterns and their own column names; nothing in Ask knows them.

import { describe, it, expect, beforeAll } from 'vitest';
import * as XLSX from 'xlsx';
import { useStore } from '../../store/store';
import { createWorkbook } from '../workbook';
import { importSpreadsheet, mergeImport } from '../../io/importer';
import { converse, type Reply } from '../assistant';
import { globalSuperstore } from './fixtures/globalSuperstore';

const DASH = new RegExp(`[${String.fromCharCode(8211, 8212)}]`);
const all = (r: Reply) => [r.text, ...r.points, ...(r.actions ?? []), ...(r.caveats ?? [])].join(' ');

let seed = 7;
const rnd = () => { seed = (seed * 1103515245 + 12345) % 2147483648; return seed / 2147483648; };
const pick = <T,>(a: T[]) => a[Math.floor(rnd() * a.length)];

/** Shaped like a class storytelling file: deep discounts in one category and region, returns planted online. */
function storyRows(n = 1200): unknown[][] {
  const rows: unknown[][] = [['Order_ID', 'Region', 'Product_Category', 'Sales_Channel', 'Customer_Segment', 'Sales_INR', 'Profit_INR', 'Discount_Rate', 'Returns', 'Customer_Satisfaction']];
  for (let i = 0; i < n; i++) {
    const cat = pick(['Electronics', 'Furniture', 'Furniture', 'Apparel', 'Grocery']);
    const reg = pick(['North', 'South', 'East', 'West']);
    const ch = pick(['Online', 'Retail Store', 'Distributor']);
    const disc = Math.min(0.45, pick([0, 0.05, 0.1, 0.15, 0.2]) + (reg === 'East' ? 0.05 : 0) + (cat === 'Furniture' ? 0.1 : 0));
    const s = Math.round(2000 + rnd() * 60000);
    const p = Math.round(s * (0.28 - disc + (rnd() - 0.5) * 0.1));
    const ret = rnd() < (ch === 'Online' ? 0.18 : 0.06) + disc * 0.3 ? 1 : 0;
    const sat = Math.max(1, Math.min(5, Math.round(4.2 - ret * 1.2 - disc * 2 + (rnd() - 0.5) * 1.5)));
    rows.push([`O-${1000 + i}`, reg, cat, ch, pick(['Consumer', 'Corporate', 'SME']), s, p, disc, ret, sat]);
  }
  return rows;
}

function open(rows: unknown[][], dates: number[] = []) {
  const wb = XLSX.utils.book_new();
  const ws = XLSX.utils.aoa_to_sheet(rows);
  for (let r = 1; r < rows.length; r++) for (const c of dates) ws[XLSX.utils.encode_cell({ r, c })].z = 'dd-mm-yyyy';
  XLSX.utils.book_append_sheet(wb, ws, 'Sheet1');
  useStore.getState().openWorkbook(mergeImport(createWorkbook('T'), importSpreadsheet(new Uint8Array(XLSX.write(wb, { type: 'array', bookType: 'xlsx' }))), true));
}
const ask = (q: string) => { const r = converse(q, useStore.getState().model); expect(r, q).not.toBeNull(); expect(all(r!), q).not.toMatch(DASH); return r!; };

describe('deep answers on a storytelling file', () => {
  beforeAll(() => open(storyRows()));

  it('tests whether higher discount goes with lower profitability, instead of quoting two totals', () => {
    const r = ask('Is higher discount associated with lower profitability?');
    expect(r.text).toMatch(/^Yes\. Discount_Rate and Profit margin have a (strong|very strong) negative relationship/);
    expect(r.text).toMatch(/Profit margin goes from .*% at None \(0%\) to -.*%/);
    const p = r.points.join(' ');
    expect(p).toMatch(/Break-even point: from \d+% onward the business loses money/);
    expect(p).toMatch(/not a mix effect: the link holds inside every/);
    expect(p).toMatch(/Rule of thumb: every 5 more points of Discount_Rate/);
    expect(r.actions![0]).toMatch(/^Cap Discount_Rate at the top of the \d+% band.*worth about/);
    expect(r.caveats!.join(' ')).toMatch(/not that one causes the other/);
    expect(r.analyst!.analyses.some(a => a.intent === 'relation' && a.tables[0].rows.length >= 4)).toBe(true);
  });

  it('reads Sales vs Profit by Region like an analyst: why the leader leads, the margin, the leak', () => {
    const r = ask('Sales vs. Profit by Region');
    const p = r.points.join(' ');
    expect(p).toMatch(/Sales_INR and Profit_INR move/);
    expect(p).toMatch(/Why \w+ leads:/);
    expect(p).toMatch(/On profit, the order changes/);
    expect(p).toMatch(/East brings \d+% of Sales_INR but only \d+% of Profit_INR/);
    expect(r.actions!.join(' ')).toMatch(/Raise East's margin/);
  });

  it('a yes or no outcome reads as two rates and says whether the gap is chance', () => {
    const r = ask('Does discount affect returns?');
    expect(r.text).toMatch(/Returns rate: .*% above .* against .*% at or below it/);
    expect(r.text).toMatch(/\(z about \d/);
  });

  it('one group against the rest, checked inside another split', () => {
    const r = ask('Do online orders get returned more?');
    expect(r.text).toMatch(/^Yes\. Online \(Sales_Channel\) has a Returns rate of .* times as much, a gap too big to be chance/);
    expect(r.points.join(' ')).toMatch(/holds inside every Region|does not hold everywhere/);
  });

  it('what drives profit goes on to the strongest lever and what it is worth', () => {
    const r = ask('What drives profit?');
    expect(r.text).toMatch(/explains Profit_INR best/);
    expect(r.points.join(' ')).toMatch(/Looking closer at Discount_Rate/);
    expect(r.actions!.join(' ')).toMatch(/Cap Discount_Rate/);
  });

  it('a margin by region answer finds the weak spot inside the weakest region', () => {
    const r = ask('Which region has the lowest profit margin?');
    expect(r.text).toMatch(/East/);
    expect(r.points.join(' ')).toMatch(/Inside East, the weak spot is \w+ \(Product_Category\)/);
  });
});

describe('deep answers on Global Superstore', () => {
  beforeAll(() => open(globalSuperstore(1500), [2, 3, 4]));

  it('does not mistake size for a lever: shipping cost grows with the sale, not the margin', () => {
    const r = ask('Does shipping cost affect profit?');
    expect(r.text).toMatch(/^Not on margin\. Shipping Cost and Profit rise together .* bigger sales carry more of both/);
  });

  it('the mock test discount question keeps its answer and adds the analysis', () => {
    const r = ask('How does discount level affect profit margin? At which discount band does the business start losing money?');
    expect(r.text).toMatch(/starts losing money in the 21-40% discount band/);
    expect(r.points.join(' ')).toMatch(/Break-even point/);
    expect(r.actions!.length).toBeGreaterThan(0);
  });

  it('a split by a number the question did not name is left as it is', () => {
    const r = ask('Is late delivery related to ship mode?');
    expect(all(r)).not.toMatch(/holds \d+% of Sales/);
  });

  it('a loss-making group is not told to grow', () => {
    const r = ask('total profit by category');
    expect(r.actions!.join(' ')).toMatch(/Fix or exit Furniture/);
    expect(r.points.join(' ')).toMatch(/Inside Furniture, the weak spot is Tables/);
  });
});
