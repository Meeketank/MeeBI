// Exam-style case questions on generated data shaped like the course files: two casinos with
// sections, models, denominations and a month column (revenue per machine), and a store file
// whose months are text ("10.2016") with a month of "#NV" areas. Nothing is written for one
// file's headings: the roles are read from the data, and every rate is a ratio of totals.

import { describe, it, expect, beforeAll } from 'vitest';
import * as XLSX from 'xlsx';
import { useStore } from '../../store/store';
import { createWorkbook } from '../workbook';
import { importSpreadsheet, mergeImport } from '../../io/importer';
import { converse, type Reply } from '../assistant';
import { caseStudy, caseParts, readShape } from '../analyst/casebook';
import { framesOf } from '../analyst/frame';
import { profileWorkbook, naturalCompare, periodKey } from '../understand';

function rnd(seed: number) { let s = seed; return () => (s = (s * 16807) % 2147483647) / 2147483647; }
const open = (rows: unknown[][], name = 'Results') => {
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(rows), name);
  useStore.getState().openWorkbook(mergeImport(createWorkbook('Case'), importSpreadsheet(new Uint8Array(XLSX.write(wb, { type: 'array', bookType: 'xlsx' }))), true));
  return useStore.getState().model;
};

// two casinos; Aries makes more per play, Libra gets more plays per machine; Hotspur does far better at Libra
function casinoRows(): unknown[][] {
  const r = rnd(7);
  const rows: unknown[][] = [['Casino', 'Denomination', 'FcstLower', 'Diff_w_Upper', 'GrossRevenue', 'GrossRevenuePerMachine', 'MachineType', 'Model', 'Month', 'NoMachines', 'Plays', 'PlaysPerMachine', 'Section']];
  const models = ['Hotspur', 'Vicennial', 'Lantana', 'Mirier', 'Filum', 'Tegmen'];
  const sections = ['Interior', 'Boundary', 'Entrance', 'RestaurantPlaza'];
  for (let m = 0; m < 12; m++) {
    const month = new Date(Date.UTC(2013, 8 + m, 1));
    for (const casino of ['Aries', 'Libra']) for (const sec of sections) for (const model of models) {
      const machines = casino === 'Aries' ? 4 : 1 + (model.length % 2);
      const ppm = (casino === 'Libra' ? 120000 : 100000) * (sec === 'Interior' && casino === 'Libra' ? 1.6 : 1) * (0.9 + r() * 0.2);
      const rpp = (casino === 'Aries' ? 0.1 : 0.08) * (model === 'Hotspur' ? (casino === 'Libra' ? 2 : 0.8) : 1);
      const plays = Math.round(ppm * machines), rev = Math.round(plays * rpp);
      rows.push([casino, [0.01, 0.25, 1, 2][(model.length + sec.length) % 4], rev - 500, 30 + (rev % 7), rev, rev / machines, model === 'Tegmen' ? 'reel' : 'video', model, month, machines, plays, plays / machines, sec]);
    }
  }
  return rows;
}

describe('reading a casino performance file', () => {
  let ask: (q: string) => Reply;
  beforeAll(() => {
    open(casinoRows());
    ask = q => { const r = converse(q, useStore.getState().model); expect(r, q).not.toBeNull(); return r!; };
  });

  it('knows the columns: casino is a place, denomination a group, per-machine columns are rates, forecasts are not profit', () => {
    const p = profileWorkbook(useStore.getState().model)[0];
    const role = (n: string) => p.columns.find(c => c.name === n)!;
    expect(role('Casino').role).toBe('category');
    expect(role('Denomination').role).toBe('category');
    expect(role('GrossRevenuePerMachine').agg).toBe('avg');
    expect(role('Diff_w_Upper').agg).toBe('sum');   // "Upper" holds "per" but is not a rate
    const s = readShape(framesOf(useStore.getState().model)[0])!;
    expect([s.unit.name, s.outcome.name, s.capacity?.name, s.activity?.name, s.area?.name, s.item?.name]).toEqual(['Casino', 'GrossRevenue', 'NoMachines', 'Plays', 'Section', 'Model']);
    expect(s.derived.join(' ')).toMatch(/GrossRevenuePerMachine is GrossRevenue \/ NoMachines/);
  });

  it('Q1: revenue per machine is total revenue over machine-months, split into plays per machine and revenue per play', () => {
    const rows = casinoRows().slice(1) as (string | number)[][];
    const tot = (c: string, i: number) => rows.filter(x => x[0] === c).reduce((t, x) => t + (x[i] as number), 0);
    const aries = tot('Aries', 4) / tot('Aries', 9), libra = tot('Libra', 4) / tot('Libra', 9);
    const r = ask('Which casino earns more revenue per machine overall? Is the difference driven by plays per machine or by revenue per play?');
    const lead = aries > libra ? 'Aries' : 'Libra';
    expect(r.text).toContain(`${lead} earns ${Math.max(aries, libra).toLocaleString('en-US', { minimumFractionDigits: 2, maximumFractionDigits: 2 })} per machine per month`);
    expect(r.points.join(' ')).toMatch(/Plays per machine: .* GrossRevenue per play:/);
    expect(r.build!.measures.map(m => m.formula)).toContain('DIVIDE([Total GrossRevenue], [Machine months])');
    expect(r.build!.measures.find(m => m.name === 'Avg machines per month')!.formula).toMatch(/^AVERAGEX\(VALUES\(Results\[Month\]\)/);
  });

  it('Q2 and Q3: the same section and the same model across casinos', () => {
    expect(ask('Compare the same section across the two casinos. Which sections perform very differently?').points.join(' ')).toMatch(/Interior/);
    const r = ask('For models installed in both casinos, which perform much better in one property? Should any be moved?');
    expect(r.text).toMatch(/Hotspur earns [\d.]+% (more at Libra|less at Aries)/);
    expect(r.actions!.join(' ')).toMatch(/Hotspur machines .*Libra|Hotspur: keep it at Libra/);
  });

  it('Q4 to Q6: mix, monthly stability in date order, and where 50 new machines go', () => {
    expect(ask('Do the two casinos have a different denomination and machine-type mix? Does that explain the gap?').text).toMatch(/mix explains .* of the .* gap/);
    const st = ask('How stable is monthly revenue in each casino? Identify any peak or weak months.');
    expect(st.text).toMatch(/month to month/);
    const t = st.analyst!.analyses[0].tables[0];
    expect(t.rows[0][0]).toBe('Sep 2013');
    const al = ask('Recommend how to allocate the next 50 new machines between casinos and sections, with the expected revenue impact.');
    expect(al.text).toMatch(/^Put \d+ in /);
    const total = al.analyst!.analyses[0].tables[0].rows.at(-1)!;
    expect(total[1]).toBe(50);
  });

  it('the whole case at once, with pages to build', () => {
    const res = caseStudy('Answer all the case study questions', useStore.getState().model)!;
    expect(res.analyses.map(a => a.intent)).toEqual(['case-brief', 'case-overall', 'case-section', 'case-like', 'case-mix', 'case-stability', 'case-allocate']);
    expect(res.build.pages!.map(p => p.name)).toEqual(['Like for like comparison', 'Section drilldown']);
  });
});

describe('a store file with text months and missing areas', () => {
  beforeAll(() => {
    const r = rnd(3);
    const rows: unknown[][] = [['MonthYear', 'Time index', 'Country', 'StoreID', 'Dept_ID', 'Dept. Name', 'HoursOwn', 'Sales units', 'Turnover', 'Area (m2)']];
    const months = ['10.2016', '11.2016', '12.2016', '01.2017', '02.2017', '03.2017'];
    months.forEach((mo, k) => {
      for (const [country, store] of [['Sweden', 1], ['Sweden', 2], ['Denmark', 3], ['Poland', 4]] as [string, number][]) for (const [d, dept] of ['Dry', 'Frozen', 'Fish'].entries()) {
        const area = 900 + d * 100 + store * 10;
        const units = Math.round(area * (country === 'Sweden' ? 160 : 120) * (0.9 + r() * 0.2));
        rows.push([mo, k + 1, country, store, d + 1, dept, 1500 + d, units, Math.round(units * (dept === 'Fish' ? 4 : 3)), k === 5 ? '#NV' : area]);
      }
    });
    open(rows, 'sales_figures');
  });

  it('reads the columns the way an analyst would', () => {
    const p = profileWorkbook(useStore.getState().model)[0];
    const col = (n: string) => p.columns.find(c => c.name === n)!;
    expect(col('Dept_ID').role).toBe('id');
    expect(col('Time index').role).toBe('category');
    expect(col('Sales units').kind).toBe('quantity');
    expect(col('HoursOwn').agg).toBe('sum');
    expect(col('MonthYear').note).toMatch(/months written as text \(10\.2016 to 03\.2017\)/);
  });

  it('puts text months in date order and leaves rows with no area out of the per-m2 rate', () => {
    expect(['1.2017', '10.2016', '12.2016'].sort(naturalCompare)).toEqual(['10.2016', '12.2016', '1.2017']);
    expect(periodKey('Oct 2016')).toBe(periodKey('10.2016'));
    const res = caseStudy('Which country earns more turnover per m2, and is it driven by sales units?', useStore.getState().model)!;
    const brief = caseStudy('understand this data', useStore.getState().model)!.analyses[0];
    expect(brief.findings.join(' ')).toMatch(/Area \(m2\) is blank or not a number on 12 rows that have Turnover \(Mar 2017\)/);
    expect(res.analyses[0].headline).toMatch(/^Sweden is highest on Turnover per m2 per month/);
  });

  it('knows which questions are case questions', () => {
    expect(caseParts('Which casino earns more revenue per machine?')).toEqual(['overall']);
    expect(caseParts('what is the total sales')).toEqual([]);
  });
});
