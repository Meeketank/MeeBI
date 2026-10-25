import { describe, it, expect, beforeAll } from 'vitest';
import * as XLSX from 'xlsx';
import { useStore } from '../../store/store';
import { createWorkbook } from '../workbook';
import { importSpreadsheet, mergeImport } from '../../io/importer';
import { analyze, type Analysis } from '../analyst';
import { framesOf } from '../analyst/frame';
import { blankMeanings, type BlankMeaning } from '../analyst/blanks';
import { loadDictionary } from '../english';

// Made-up staff and order lists with blanks that each mean something different.
let seed = 11;
const rnd = () => { seed = (seed * 1103515245 + 12345) % 2147483648; return seed / 2147483648; };
const pick = <T,>(a: T[]) => a[Math.floor(rnd() * a.length)];
const day = (y: number, m: number, d: number) => new Date(Date.UTC(y, m - 1, d));

function staff(): unknown[][] {
  const rows: unknown[][] = [['Emp Code', 'Full Name', 'Middle Name', 'Department', 'Reports To', 'Date of Joining', 'Date of Leaving', 'Exit Reason', 'Employment Status', 'Bonus', 'Performance Rating', 'Promoted', 'Mobile', 'Salary']];
  for (let i = 0; i < 300; i++) {
    const joined = day(2016 + Math.floor(rnd() * 9), 1 + Math.floor(rnd() * 12), 1 + Math.floor(rnd() * 27));
    const recent = joined.getTime() >= Date.UTC(2024, 6, 1);
    const left = !recent && rnd() < 0.35;
    const leftOn = left ? new Date(joined.getTime() + (200 + Math.floor(rnd() * 1500)) * 864e5) : null;
    const bonus = rnd() < 0.4 ? 1000 + Math.floor(rnd() * 9000) : null;
    rows.push([
      `E${1000 + i}`, `Person ${i}`, rnd() < 0.3 ? pick(['Kumar', 'Lee', 'Ann']) : null, pick(['Sales', 'Ops', 'Tech', 'HR']),
      i === 0 ? null : `Person ${Math.floor(rnd() * Math.min(i, 20))}`,
      joined, leftOn, left ? pick(['Better pay', 'Relocation', 'Higher studies']) : null,
      left ? pick(['Resigned', 'Terminated']) : 'Active',
      bonus, recent ? null : 1 + Math.floor(rnd() * 5), rnd() < 0.2 ? 'Yes' : null,
      rnd() < 0.08 ? null : `98${Math.floor(10000000 + rnd() * 89999999)}`, 30000 + Math.floor(rnd() * 70000),
    ]);
  }
  return rows;
}

const toBuf = (rows: unknown[][]) => { const wb = XLSX.utils.book_new(); XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(rows, { dateNF: 'dd-mm-yyyy' }), 'Staff'); return new Uint8Array(XLSX.write(wb, { type: 'array', bookType: 'xlsx' })); };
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
const byName = (ms: BlankMeaning[], n: string) => ms.find(m => m.column === n);

beforeAll(async () => { await loadDictionary(); });

describe('what blank cells mean', () => {
  it('reads each column of a staff list', () => {
    open(staff());
    const f = framesOf(useStore.getState().model)[0];
    const ms = blankMeanings(f);
    const dol = byName(ms, 'Date of Leaving')!;
    expect(dol.kind).toBe('ongoing');
    expect(dol.meaning).toMatch(/still working/);
    expect(dol.confidence).toBe('high');
    expect(dol.evidence.join(' ')).toMatch(/Date of Joining/);
    expect(dol.evidence.join(' ')).toMatch(/Employment Status agrees/);
    expect(byName(ms, 'Exit Reason')!.meaning).toMatch(/not applicable|still working/);
    expect(byName(ms, 'Reports To')!.kind).toBe('topLevel');
    expect(byName(ms, 'Bonus')!.kind).toBe('zero');
    expect(byName(ms, 'Performance Rating')!.kind).toBe('tooRecent');
    expect(byName(ms, 'Promoted')!.kind).toBe('no');
    expect(byName(ms, 'Middle Name')!.kind).toBe('notGiven');
    expect(byName(ms, 'Mobile')!.kind).toBe('missing');
    expect(byName(ms, 'Salary')).toBeUndefined();
  });

  it('explains a blank leaving date when asked', () => {
    open(staff());
    const a = ask('why is date of leaving blank for some employees?');
    expect(a.headline).toMatch(/Date of Leaving is blank on/);
    expect(a.headline).toMatch(/still working/);
    expect(all(a)).toMatch(/Active/);
  });

  it('lists what every blank means', () => {
    open(staff());
    const a = ask('what do the blank cells mean?');
    expect(a.intent).toBe('check');
    const t = a.tables.find(x => x.title === 'What the blanks mean')!;
    expect(t).toBeTruthy();
    const cols = t.rows.map(r => r[0]);
    expect(cols).toEqual(expect.arrayContaining(['Date of Leaving', 'Bonus', 'Reports To', 'Mobile']));
    expect(all(a)).toMatch(/Bonus: 0 \(no bonus\)/);
  });

  it('counts the people a blank describes', () => {
    open(staff());
    const f = framesOf(useStore.getState().model)[0];
    const dol = byName(blankMeanings(f), 'Date of Leaving')!;
    const a = ask('how many employees are still working?');
    expect(a.headline).toMatch(new RegExp(`^${dol.blanks.toLocaleString('en-US')} of 300 employees`));
    expect(a.tables[0]?.title).toMatch(/by Department|by Employment Status|by Promoted/);
  });

  it('reads a report that writes each label once', () => {
    const rows: unknown[][] = [['Region', 'Product', 'Units']];
    for (const r of ['North', 'South', 'East', 'West']) for (let k = 0; k < 6; k++) rows.push([k === 0 ? r : null, `P${k}`, 10 + k]);
    open(rows);
    const f = framesOf(useStore.getState().model)[0];
    expect(byName(blankMeanings(f), 'Region')!.kind).toBe('sameAsAbove');
  });

  it('reads blank shipping dates as not shipped yet', () => {
    const rows: unknown[][] = [['Order ID', 'Order Date', 'Ship Date', 'Sales']];
    for (let i = 0; i < 80; i++) { const o = day(2025, 1 + (i % 12), 1 + (i % 27)); rows.push([`O-${i}`, o, i % 5 === 0 ? null : new Date(o.getTime() + 3 * 864e5), 100 + i]); }
    open(rows);
    const f = framesOf(useStore.getState().model)[0];
    const m = byName(blankMeanings(f), 'Ship Date')!;
    expect(m.kind).toBe('ongoing');
    expect(m.meaning).toMatch(/not shipped yet/);
    const a = ask('how many orders are not shipped yet?');
    expect(a.headline).toMatch(/^16 of 80/);
  });
});
