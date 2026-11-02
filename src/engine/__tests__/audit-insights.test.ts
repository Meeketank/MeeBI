// Regression tests for the automatic-insight problems found in the failure-point audit (N1–N10).
import { describe, it, expect } from 'vitest';
import { useStore } from '../../store/store';
import { createWorkbook } from '../workbook';
import { importCsv, mergeImport } from '../../io/importer';
import { findInsights } from '../insights';
import { scanAnomalies, levelShift } from '../anomaly';
import { recommendDashboards } from '../recommend';

const open = (label: string, csv: string) => { useStore.getState().openWorkbook(mergeImport(createWorkbook(label), importCsv(csv, label, 'dmy'), true)); return useStore.getState(); };
const insights = (label: string, csv: string) => { const s = open(label, csv); return findInsights(s.wb, s.model).map(i => `${i.title} | ${i.detail}`); };
const dashboards = (label: string, csv: string) => { const s = open(label, csv); return recommendDashboards(s.wb, s.model); };
const titles = (label: string, csv: string) => dashboards(label, csv).flatMap(p => p.visuals.map(v => `${v.type}:${v.title ?? ''}`));

describe('audit: automatic insights', () => {
  it('never adds up or averages a postcode (N1)', () => {
    const csv = 'Employee ID,Zip,Phone,Age,Salary\n101,10001,5551234,30,5000\n102,10002,5551235,40,6000\n103,90210,5551236,50,7000\n104,10001,5551237,25,4000\n';
    expect(insights('staff', csv).join('\n')).not.toMatch(/Zip varies|Total Zip|Average Zip/);
    expect(titles('staff', csv).join('\n')).not.toMatch(/Total Zip|Average Zip/);
  });
  it('treats a Year column as years, not January dates (N2)', () => {
    const csv = 'Year,Revenue\n2019,10\n2020,20\n2021,30\n2022,40\n';
    expect(insights('revenue', csv).join('\n')).not.toMatch(/Jan 2022|so far/);
    const s = open('revenue', csv);
    expect(scanAnomalies(s.model).map(a => a.title).join('\n')).not.toMatch(/peaks in Jan/);
    const t = titles('revenue', csv).join('\n');
    expect(t).not.toMatch(/by month|quarter|Seasonality|Year to date/);
    expect(t).toMatch(/by year/);
  });
  it('does not call a few extreme rows a new level (N3)', () => {
    const ys = [99999, 100, 99999, ...Array(25).fill(100), 99999, 99999, ...Array(25).fill(100), 99999, 99999, 100, 100, 100];
    expect(levelShift(ys)).toBeNull();
    expect(levelShift([...Array(10).fill(100), ...Array(10).fill(200)])).not.toBeNull();
  });
  it('says nothing about spread, and suggests no dashboard, for one row (N4)', () => {
    expect(insights('one', 'Name,Score\nA,10\n').join('\n')).not.toMatch(/varies the most/);
    expect(dashboards('one', 'Name,Score\nA,10\n')).toEqual([]);
  });
  it('names a number that never changes instead of dropping it silently (N5)', () => {
    expect(insights('flat', 'Month,Sales\n01/01/2024,5\n01/02/2024,5\n01/03/2024,5\n01/04/2024,5\n').join('\n')).toMatch(/Sales is 5 on every/);
  });
  it('draws no funnel or waterfall of plain counts (N6) and no map of codes (N7)', () => {
    expect(titles('codes', 'Region,Sales\nE,1\nW,2\nE,3\nW,4\nE,5\n').join('\n')).not.toMatch(/filledMap/);
    const t = titles('text', 'A,B\nx,y\nz,w\nq,y\nr,w\n').join('\n');
    expect(t).not.toMatch(/^(funnel|waterfall):/m);
  });
  it('does not make a row noun out of any file name (N8)', () => {
    expect(insights('tiny', 'Name,Score\nA,10\nB,20\nC,30\n').join('\n')).not.toMatch(/tinies/i);
    expect(insights('orders', 'Order ID,Sales\n1,10\n2,20\n3,30\n').join('\n')).toMatch(/orders/);
  });
  it('does not rank "N/A" as the top group (N9)', () => {
    const r = insights('regions', 'Region,Sales\nN/A,500\nEast,100\nWest,120\nN/A,400\nEast,90\n').join('\n');
    expect(r).not.toMatch(/N\/A has/);
    expect(r).toMatch(/"N\/A" is a missing value/);
  });
  it('does not compare a month the data stops part-way through, in a past file (N10)', () => {
    let csv = 'Date,Region,Sales\n';
    for (let r = 0; r < 800; r++) { const d = Math.floor(r / 5), t = new Date(Date.UTC(2023, 0, 1 + d)); csv += `${String(t.getUTCDate()).padStart(2, '0')}/${String(t.getUTCMonth() + 1).padStart(2, '0')}/2023,${['East', 'West'][r % 2]},${100 + (d % 7)}\n`; }
    const r = insights('orders', csv).join('\n');
    expect(r).not.toMatch(/declining|Dip in/);
    expect(r).toMatch(/The data stops on 9 Jun 2023/);
  });
});
