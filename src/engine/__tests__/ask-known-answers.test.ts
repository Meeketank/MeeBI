// QA P2 (Ask reliability) on a known-answer workbook: every figure Ask gives is compared with the
// same figure worked out independently from the raw rows here (no MeeBI calculation involved).
// Totals and counts come from the built-in reader with the calculation shown, ambiguous questions
// ask which column, and the Sales revenue question returns ₹44,949,265 with no second reading.

import { describe, it, expect, beforeAll } from 'vitest';
import { useStore } from '../../store/store';
import { sampleOf } from '../../io/samples';
import { converse } from '../assistant';
import { answeredLocally } from '../../store/brain';
import type { Model } from '../model';
import { serialToParts } from '../values';

let model: Model;
let rows: Record<string, unknown>[];
const inr = (n: number) => `₹${Math.round(n).toLocaleString('en-US')}`;

beforeAll(() => {
  const wb = sampleOf('sales');
  useStore.getState().openWorkbook(wb);
  model = useStore.getState().model;
  // the answers below are worked out here from the raw cells: Revenue is a formula in the sheet
  // (Units x the product's Unit Price x (1 - Discount)), so it is recomputed by hand, and Region
  // comes from the Customers sheet through CustomerID
  const grid = (name: string) => { const [h, ...rs] = wb.sheets.find(x => x.name === name)!.rows.filter(Boolean) as unknown[][]; return rs.filter(r => r.length && r[0] != null).map(r => Object.fromEntries((h as string[]).map((k, i) => [k, r[i]]))); };
  const price = new Map(grid('Products').map(p => [p.Product, Number(p['Unit Price'])]));
  const region = new Map(grid('Customers').map(c => [c.CustomerID, c.Region]));
  rows = grid('Sales').map(r => ({ ...r, Revenue: Number(r.Units) * price.get(r.Product)! * (1 - Number(r.Discount)), Region: region.get(r.CustomerID) }));
});

const yearOf = (v: unknown) => serialToParts(Number(v)).y;
const sum = (xs: Record<string, unknown>[], col: string) => xs.reduce((n, r) => n + (Number(r[col]) || 0), 0);
const ask = (q: string, history: { question: string; reply: NonNullable<ReturnType<typeof converse>> }[] = []) => converse(q, model, { history })!;

describe('known answers on the Sales workbook', () => {
  it('total revenue: ₹44,949,265, checked a second way, with the calculation shown, no planner needed', () => {
    const want = sum(rows, 'Revenue');
    expect(want).toBe(44_949_265);
    const r = ask('What is the total revenue?');
    expect(r.text).toContain(inr(want));
    expect(r.verification?.passed.length).toBeGreaterThan(0);
    expect(r.verification?.failed).toEqual([]);
    expect(r.evidence?.join(' ')).toMatch(/sum of Revenue over 600/);
    expect(answeredLocally('What is the total revenue?', r)).toBe(true);
  });

  it('counts: orders and distinct customers and products', () => {
    expect(ask('how many orders').text).toContain(`${rows.length} orders`);
    // customers are counted by CustomerID (some customer names repeat): 40 customers, 34 different names
    expect(ask('how many customers').text).toContain(`${new Set(rows.map(r => r.CustomerID)).size} different CustomerIDs`);
    expect(ask('how many customers in North').text).toContain(`${new Set(rows.filter(r => r.Region === 'North').map(r => r.CustomerID)).size} different CustomerIDs`);
    expect(ask('count of products').text).toContain(`${new Set(rows.map(r => r.Product)).size} different Products`);
  });

  it('date filters and a follow-up', () => {
    const y24 = rows.filter(r => yearOf(r.Date) === 2024);
    const y25 = rows.filter(r => yearOf(r.Date) === 2025);
    expect(y24.length + y25.length).toBe(rows.length);
    const first = ask('total revenue in 2024');
    expect(first.text).toContain(inr(sum(y24, 'Revenue')));
    expect(ask('what about 2025?', [{ question: 'total revenue in 2024', reply: first }]).text).toContain(inr(sum(y25, 'Revenue')));
    expect(ask('how many orders in 2025').text).toContain(`${y25.length} orders`);
  });

  it('average is the average, not the total (was answered with Total Revenue)', () => {
    const r = ask('average revenue');
    expect(r.text).toContain(inr(sum(rows, 'Revenue') / rows.length));
    const byRegion = new Map<string, number[]>();
    for (const x of rows) byRegion.set(String(x.Region), [...(byRegion.get(String(x.Region)) ?? []), Number(x.Revenue)]);
    const [best, vals] = [...byRegion].map(([k, v]) => [k, v.reduce((a, b) => a + b, 0) / v.length] as const).sort((a, b) => b[1] - a[1])[0];
    const rr = ask('average revenue by region');
    expect(rr.text).toContain(best);
    expect(rr.text).toContain(inr(vals));
  });

  it('a number the question does not name: asks which column instead of guessing', () => {
    for (const q of ['what is the total amount', 'total']) {
      const r = ask(q);
      expect(r.choices?.map(c => c.label).sort()).toEqual(['Discount', 'Revenue', 'Units']);
      expect(r.text).toMatch(/^Which number do you mean\?/);
      expect(answeredLocally(q, r)).toBe(false);
    }
  });
});
