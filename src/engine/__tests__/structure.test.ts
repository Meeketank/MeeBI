import { describe, it, expect, beforeAll } from 'vitest';
import * as XLSX from 'xlsx';
import { useStore } from '../../store/store';
import { createWorkbook } from '../workbook';
import { importSpreadsheet, importBigSpreadsheet, mergeImport } from '../../io/importer';
import { analyze, type Analysis } from '../analyst';
import { loadDictionary, tidyQuestion, isEnglishWord } from '../english';

// A made-up order book. None of these headings appear anywhere in the analyst,
// so every answer has to come from what the columns mean. Problems are planted
// on purpose: one client code with two tiers, a padded name, codes typed two ways,
// a postcode filled only for one territory.
let seed = 7;
const rnd = () => { seed = (seed * 1103515245 + 12345) % 2147483648; return seed / 2147483648; };
const pick = <T,>(a: T[]) => a[Math.floor(rnd() * a.length)];
const day = (y: number, m: number, d: number) => Date.UTC(y, m - 1, d);
const when = (t: number) => new Date(t);

function bookRows(bad: boolean): unknown[][] {
  const rows: unknown[][] = [['Line No', 'Invoice Ref', 'Booked Date', 'Dispatch Date', 'Arrival Date', 'Courier Plan', 'Client Ref', 'Client', 'Tier', 'Territory', 'Postcode', 'Item Code', 'Item Title', 'Revenue', 'Units', 'Markdown', 'Net Earnings', 'Freight Cost']];
  const clients = Array.from({ length: 40 }, (_, i) => ({ ref: `CL-${100 + i}`, name: `Client ${String.fromCharCode(65 + (i % 26))}${i}`, tier: pick(['Gold', 'Silver', 'Bronze']), terr: pick(['North', 'South', 'Overseas']) }));
  const items = Array.from({ length: 30 }, (_, i) => ({ code: `IT-${2000 + i}`, title: `Widget model ${i}` }));
  let line = 1;
  for (let o = 0; o < 300; o++) {
    const c = pick(clients);
    const year = o < 140 ? 2024 : 2025;
    const booked = day(year, 1 + Math.floor(rnd() * 12), 1 + Math.floor(rnd() * 27));
    const plan = pick(['Express', 'Standard', 'Economy']);
    const gap = plan === 'Express' ? 1 : plan === 'Standard' ? 4 : 7;
    const ref = `INV-${year}-${10000 + o}`;
    const n = 1 + Math.floor(rnd() * 3);
    for (let k = 0; k < n; k++) {
      const it = pick(items);
      const units = 1 + Math.floor(rnd() * 5);
      const disc = pick([0, 0.1, 0.2, 0.4]);
      const rev = Math.round(units * 120 * (1 - disc) * (year === 2025 ? 1.3 : 1));
      const earn = Math.round(rev * (0.25 - disc * 0.7));
      rows.push([line++, ref, when(booked), when(booked + gap * 864e5), when(booked + (gap + 2) * 864e5), plan, c.ref, c.name, c.tier, c.terr, c.terr === 'North' ? 40000 + line : null, it.code, it.title, rev, units, disc, earn, Math.round(units * 6)]);
    }
  }
  if (bad) {
    rows[5][8] = rows[5][8] === 'Gold' ? 'Silver' : 'Gold';
    rows[7][12] = `${rows[7][12]}  `;
    rows[9][1] = String(rows[9][1]).replace('INV-', 'INV');
  }
  return rows;
}

const toBuf = (rows: unknown[][]) => { const wb = XLSX.utils.book_new(); XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(rows, { dateNF: 'dd-mm-yyyy' }), 'Book'); return new Uint8Array(XLSX.write(wb, { type: 'array', bookType: 'xlsx' })); };
const open = (rows: unknown[][]) => useStore.getState().openWorkbook(mergeImport(createWorkbook('Test'), importSpreadsheet(toBuf(rows)), true));
const ask = (q: string): Analysis => {
  const r = analyze(q, useStore.getState().model);
  expect(r, q).not.toBeNull();
  expect(r!.analyses.length, q).toBeGreaterThan(0);
  const a = r!.analyses[0];
  for (const s of [a.headline, ...a.findings, ...a.actions, ...a.assumptions, ...a.gaps]) expect(s, q).not.toMatch(/[—–→⇒➜]/);
  return a;
};
const all = (a: Analysis) => [a.headline, ...a.findings, ...a.assumptions].join(' \n ');

beforeAll(async () => { await loadDictionary(); });

describe('checking how the data is built', () => {
  it('says yes when every client stays in one tier, and splits the clients by tier', () => {
    open(bookRows(false));
    const a = ask('is a client ordering in 2 different tiers?');
    expect(a.intent).toBe('check');
    expect(a.headline).toMatch(/^No\b/);
    expect(all(a)).toMatch(/Gold|Silver|Bronze/);
  });

  it('finds the planted client with two tiers', () => {
    open(bookRows(true));
    const a = ask('does every client belong to one tier only?');
    expect(a.intent).toBe('check');
    expect(a.headline).toMatch(/^No\b/);
    expect(all(a)).toMatch(/Client [A-Z]\d+ has (Gold|Silver|Bronze)/);
  });

  it('spots the padded title and the code typed two ways', () => {
    open(bookRows(true));
    const a = ask('are there any extra spaces or inconsistent codes in the text?');
    expect(a.intent).toBe('check');
    const text = all(a);
    expect(text).toMatch(/Item Title/);
    expect(text).toMatch(/Invoice Ref/);
  });

  it('explains where the postcode is blank', () => {
    open(bookRows(false));
    const a = ask('which columns have blanks?');
    expect(a.intent).toBe('check');
    expect(all(a)).toMatch(/Postcode/);
    expect(all(a)).toMatch(/North/);
  });

  it('confirms the dates run in order', () => {
    open(bookRows(false));
    const a = ask('is dispatch date always after booked date?');
    expect(a.intent).toBe('check');
    expect(a.headline).toMatch(/^Yes\b/);
  });

  it('works out growth between years', () => {
    open(bookRows(false));
    const a = ask('how much did revenue grow from 2024 to 2025?');
    expect(all(a)).toMatch(/2024/);
    expect(all(a)).toMatch(/2025/);
    expect(all(a)).toMatch(/%/);
  });
});

describe('measures built from other columns', () => {
  it('answers margin, order value and weighted discount as ratios of totals', () => {
    open(bookRows(false));
    expect(all(ask('what is the overall profit margin?'))).toMatch(/%/);
    expect(ask('what is the average order value?').headline).toMatch(/^Average order value is [\d,]+\./);
    expect(all(ask('what is the weighted average discount?'))).toMatch(/%/);
  });

  it('splits a worked-out measure by a group even when its name holds the word order', () => {
    open(bookRows(false));
    const a = ask('what is the average order value by tier?');
    expect(a.headline).toMatch(/^Average order value is [\d,]+\. By tier, (Gold|Silver|Bronze) is highest/);
  });

  it('reads a heading word said twice, as in client ref and client', () => {
    open(bookRows(false));
    const a = ask('does every client ref belong to only one client?');
    expect(a.intent).toBe('check');
    expect(a.headline).toMatch(/^Yes\b/);
  });

  it('answers whether a name column is a safe key', () => {
    open(bookRows(false));
    const a = ask('is client a reliable key or should we use client ref?');
    expect(a.intent).toBe('check');
  });

  it('finds the fastest courier plan from the day gaps', () => {
    open(bookRows(false));
    expect(ask('which courier plan is fastest to dispatch?').headline).toMatch(/Express/);
  });

  it('counts distinct clients, not lines', () => {
    open(bookRows(false));
    const a = ask('which tier has the most clients?');
    expect(a.headline).toMatch(/Gold|Silver|Bronze/);
  });
});

describe('quick reader for big spreadsheets', () => {
  it('reads the same values as the full reader and reports progress', async () => {
    const buf = toBuf(bookRows(true));
    const seen: number[] = [];
    const fast = await importBigSpreadsheet(buf, 'dmy', p => { seen.push(p); });
    const slow = importSpreadsheet(buf);
    expect(fast).not.toBeNull();
    const a = fast!.sheets[0], b = slow.sheets[0];
    expect(a.rows.length).toBe(b.rows.length);
    for (let r = 0; r < b.rows.length; r++) for (let c = 0; c < 18; c++) expect(a.rows[r]?.[c] ?? null, `${r},${c}`).toEqual(b.rows[r]?.[c] ?? null);
    expect(seen.length).toBeGreaterThan(0);
    expect(seen[seen.length - 1]).toBeLessThanOrEqual(1);
  });
});

describe('full English dictionary', () => {
  it('knows ordinary words', () => {
    for (const w of ['text', 'spaces', 'blanks', 'whereas', 'thoroughly']) expect(isEnglishWord(w), w).toBe(true);
  });
  it('leaves real words alone and still fixes typos', () => {
    expect(tidyQuestion('are there trailing spaces in the text').text).toBe('are there trailing spaces in the text');
    expect(tidyQuestion('whihc departmnt has highst attrition').text).toBe('which department has highest attrition');
  });
});
