import { describe, it, expect, beforeAll } from 'vitest';
import * as XLSX from 'xlsx';
import { useStore } from '../../store/store';
import { createWorkbook } from '../workbook';
import { importSpreadsheet, mergeImport } from '../../io/importer';
import { converse, type Turn, type Reply } from '../assistant';
import { runQuery } from '../query';
import type { Visual } from '../types';

let seed = 11;
const rnd = () => { seed = (seed * 1103515245 + 12345) % 2147483648; return seed / 2147483648; };
const pick = <T,>(a: T[]) => a[Math.floor(rnd() * a.length)];
const serial = (y: number, m: number, d: number) => Math.round((Date.UTC(y, m - 1, d) - Date.UTC(1899, 11, 30)) / 86400000);

/** Headings nobody would guess; the assistant must work from what the columns hold. */
function ledger(): unknown[][] {
  const rows: unknown[][] = [['txn_ref', 'booked_on', 'zone', 'product_line', 'client', 'gross_amt', 'net_gain', 'rebate_pct']];
  for (let i = 0; i < 1200; i++) {
    const y = 2022 + (i % 3), m = 1 + Math.floor(rnd() * 12);
    const zone = pick(['Kestrel', 'Osprey', 'Harrier', 'Merlin']);
    const client = `Client ${String.fromCharCode(65 + (i % 20))}`;
    const gross = Math.round((50 + rnd() * 500) * (y === 2024 ? 1.5 : 1) * (zone === 'Kestrel' ? 2 : 1));
    const rebate = client === 'Client Q' ? 0.6 : Math.round(rnd() * 20) / 100;
    rows.push([`T${10000 + i}`, serial(y, m, 1 + Math.floor(rnd() * 27)), zone, pick(['Alpha', 'Beta', 'Gamma']), client, gross, Math.round(gross * (0.25 - rebate)), rebate]);
  }
  return rows;
}

let ask: (q: string, reset?: boolean) => Reply;
beforeAll(() => {
  const wb = XLSX.utils.book_new();
  const ws = XLSX.utils.aoa_to_sheet(ledger());
  // the date column as dates
  for (let r = 1; r <= 1200; r++) { const c = ws[XLSX.utils.encode_cell({ r, c: 1 })]; c.z = 'dd-mm-yyyy'; }
  XLSX.utils.book_append_sheet(wb, ws, 'Ledger');
  const res = importSpreadsheet(new Uint8Array(XLSX.write(wb, { type: 'array', bookType: 'xlsx' })));
  useStore.getState().openWorkbook(mergeImport(createWorkbook('T'), res, true));
  const history: Turn[] = [];
  ask = (q, reset) => {
    if (reset) history.length = 0;
    const r = converse(q, useStore.getState().model, { history });
    expect(r, q).not.toBeNull();
    history.push({ question: q, reply: r! });
    return r!;
  };
});

const DASH = new RegExp(`[${String.fromCharCode(8211, 8212)}]`);
const all = (r: Reply) => [r.text, ...r.points].join(' ');

describe('the assistant', () => {
  it('answers a total for a year, with the year before for context', () => {
    const r = ask('what was the total gross amt in 2024', true);
    expect(r.text).toMatch(/2024/);
    expect(all(r)).toMatch(/up .*% on 2023/);
    expect(all(r)).not.toMatch(DASH);
  });

  it('carries on from the last answer for a follow-up', () => {
    const r = ask('and in 2023?');
    expect(r.text).toMatch(/2023/);
    expect(r.text).not.toMatch(/2024/);
  });

  it('names the highest group and explains it on "why?"', () => {
    expect(ask('which zone has the highest gross amt', true).text).toMatch(/^Kestrel/);
    const w = ask('why?');
    expect(w.text).toMatch(/Kestrel/);
  });

  it('lists the groups that lose money and finds the reason', () => {
    const r = ask('which clients lose money', true);
    expect(r.text).toMatch(/Client Q/);
    const w = ask('why is Client Q losing money?');
    expect(all(w)).toMatch(/rebate/i);
  });

  it('describes a trend over time', () => {
    const r = ask('gross amt trend', true);
    expect(r.text).toMatch(/rose|fell|level/);
    expect(r.visual?.type).toBe('line');
  });

  it('reads a chart on the page', () => {
    const m = useStore.getState().model;
    const t = useStore.getState().wb.tables[0];
    const v: Visual = { id: 'v1', type: 'column', title: 'Gross by zone', category: [{ table: t.id, column: 'zone' }], values: [{ table: t.id, column: 'gross_amt', agg: 'sum' }], filters: [], format: {}, layout: { x: 0, y: 0, w: 6, h: 6 } };
    const res = runQuery(m, { category: v.category, values: v.values, filters: [], sort: { by: 'value', dir: 'desc' } });
    const r = converse('what does this chart show?', m, { page: { name: 'P', visuals: [{ v, res, filters: [] }], selectedId: 'v1' } });
    expect(r?.text).toMatch(/Kestrel/);
    const lo = converse('which is the lowest in the gross by zone chart', m, { page: { name: 'P', visuals: [{ v, res, filters: [] }] } });
    expect(lo?.text).toMatch(/lowest/);
    const named = converse('what does the total gross by zone chart show?', m, { page: { name: 'P', visuals: [{ v: { ...v, title: 'Total gross by zone' }, res, filters: [] }] } });
    expect(named?.text).toMatch(/Kestrel/);
    // a card titled with a column name does not swallow ordinary questions about that column
    const card: Visual = { ...v, id: 'v2', type: 'card', title: 'Total gross amt', category: [] };
    const tr = converse('gross amt trend', m, { page: { name: 'P', visuals: [{ v: card, res: runQuery(m, { category: [], values: v.values, filters: [] }), filters: [] }] } });
    expect(tr?.visual?.type).toBe('line');
  });

  it('summarises the data when asked how things are going', () => {
    const r = ask('how are we doing?', true);
    expect(r.text).toMatch(/1,200/);
    expect(r.points.some(p => /By year/.test(p))).toBe(true);
  });
});
