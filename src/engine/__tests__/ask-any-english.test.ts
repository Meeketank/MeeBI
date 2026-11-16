import { describe, it, expect, beforeAll } from 'vitest';
import * as XLSX from 'xlsx';
import { useStore } from '../../store/store';
import { createWorkbook } from '../workbook';
import { importSpreadsheet, mergeImport } from '../../io/importer';
import { converse, type Turn, type Reply } from '../assistant';
import { simplifySentence } from '../assistant/sentence';
import { PARAPHRASES } from './cefr-corpus';
import { HELD_OUT } from './cefr-heldout';
import { PARAPHRASES_2 } from './cefr-corpus2';
import { HELD_OUT_2 } from './cefr-heldout2';

let seed = 7;
const rnd = () => { seed = (seed * 1103515245 + 12345) % 2147483648; return seed / 2147483648; };
const pick = <T,>(a: T[]) => a[Math.floor(rnd() * a.length)];
const serial = (y: number, m: number, d: number) => Math.round((Date.UTC(y, m - 1, d) - Date.UTC(1899, 11, 30)) / 86400000);

// The same question asked at every level of English, A1 to C2, must get the same answer.
// A chart question matches when the same kind of chart is drawn of the same split; any other question
// matches when its first sentence is the same.
describe('Ask reads a question however it is worded', () => {
  beforeAll(() => {
    const rows: unknown[][] = [['Order ID', 'Order Date', 'Region', 'Category', 'Product', 'Customer', 'Sales', 'Quantity', 'Profit', 'Discount']];
    for (let i = 0; i < 1500; i++) {
      const y = 2023 + (i % 2), m = 1 + Math.floor(rnd() * 12);
      const cat = pick(['Furniture', 'Technology', 'Office Supplies']);
      const prod = pick({ Furniture: ['Chair', 'Table', 'Bookcase'], Technology: ['Phone', 'Laptop', 'Printer'], 'Office Supplies': ['Paper', 'Binder', 'Pens'] }[cat]!);
      const sales = Math.round(20 + rnd() * 900);
      rows.push([`O-${1000 + i}`, serial(y, m, 1 + Math.floor(rnd() * 27)), pick(['East', 'West', 'North', 'South']), cat, prod, `Customer ${1 + Math.floor(rnd() * 40)}`, sales, 1 + Math.floor(rnd() * 9), Math.round(sales * (rnd() * 0.5 - 0.1)), Math.round(rnd() * 30) / 100]);
    }
    const wb = XLSX.utils.book_new();
    const ws = XLSX.utils.aoa_to_sheet(rows);
    for (let r = 1; r < rows.length; r++) ws[XLSX.utils.encode_cell({ r, c: 1 })].z = 'yyyy-mm-dd';
    XLSX.utils.book_append_sheet(wb, ws, 'Sales');
    useStore.getState().openWorkbook(mergeImport(createWorkbook('T'), importSpreadsheet(new Uint8Array(XLSX.write(wb, { type: 'array', bookType: 'xlsx' }))), true));
  });
  const ask = (q: string) => converse(q, useStore.getState().model, { history: [] as Turn[] });
  const key = (canon: string, r: Reply | null) => {
    if (/chart$/.test(canon)) {
      const v = r?.visual ?? r?.build?.visuals[0];
      return v ? `${v.type}|${v.category.map(f => f.column).join(',')}` : 'NO CHART';
    }
    return (r?.text ?? 'NULL').split(/(?<=\.)\s/)[0];
  };
  const score = (set: Record<string, string[]>) => {
    let ok = 0, n = 0; const missed: string[] = [];
    for (const [canon, list] of Object.entries(set)) {
      const want = key(canon, ask(canon));
      for (const q of list) { n++; const got = key(canon, ask(q)); if (got === want) ok++; else missed.push(`${q} | want ${want} | got ${got}`); }
    }
    return { ok, n, missed };
  };

  it('answers the paraphrases it was built on', () => {
    const { ok, n, missed } = score(PARAPHRASES);
    expect(ok / n, missed.join('\n')).toBeGreaterThanOrEqual(0.95);
  });
  it('answers paraphrases it was never tuned on', () => {
    const { ok, n, missed } = score(HELD_OUT);
    expect(ok / n, missed.join('\n')).toBeGreaterThanOrEqual(0.88);
  });
  it('answers conditions, periods, counts and two splits however they are worded', () => {
    const { ok, n, missed } = score(PARAPHRASES_2);
    expect(ok / n, missed.join('\n')).toBeGreaterThanOrEqual(0.94);
  });
  it('answers wordings of those it was never tuned on', () => {
    const { ok, n, missed } = score(HELD_OUT_2);
    expect(ok / n, missed.join('\n')).toBeGreaterThanOrEqual(0.93);
  });
  it('reads a year after a split as the period, not as a value of the split', () => {
    expect(ask('sales by region in 2023')?.text).toMatch(/^West has the highest total Sales, at 92,509/);
    expect(ask('average sales by region in 2023')?.text).toMatch(/highest average Sales.* in 2023/);
    { const r = ask('how many customers are there in 2024'); expect(r?.text).toMatch(/^There are 40 customers in 2024/); expect(r?.points.join(' ')).toMatch(/different Customers/); }
  });
  it('restates a long, courteous sentence plainly', () => {
    const m = useStore.getState().model;
    expect(simplifySentence('I would be grateful if you could tell me the aggregate value of all sales recorded in this dataset.', m)).toBe('total Sales');
    expect(simplifySentence("I'm curious which region turns out to be the strongest performer in terms of sales.", m)).toBe('which region has the highest Sales');
    expect(simplifySentence('Who are our five largest customers by sales?', m)).toBe('top 5 customers by Sales');
    expect(simplifySentence('What product is dragging profit down the most?', m)).toBe('which product has the lowest Profit');
  });
  it('steps aside when a word could change the answer', () => {
    const m = useStore.getState().model;
    for (const q of ['how much did customer 5 spend in total', 'is sales going up or down this year', 'which customers never bought technology at all', 'total profit from jan to mar 2024 please', 'why is profit lower in the south region', 'make a waterfall chart of profit by region please'])
      expect(simplifySentence(q, m), q).toBeNull();
  });
});
