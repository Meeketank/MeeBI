// Auto analytics must read any sheet from its values, never from names it was taught.
// Each shape below uses headings no dictionary knows (or none), and the same checks run on all.
import { describe, it, expect } from 'vitest';
import * as XLSX from 'xlsx';
import { useStore } from '../../store/store';
import { createWorkbook } from '../workbook';
import { importSpreadsheet, mergeImport } from '../../io/importer';
import { profileWorkbook } from '../understand';
import { recommendDashboards } from '../recommend';
import { findInsights } from '../insights';
import { looseNumber, loosePeriod, inferColumn } from '../infer';

let seed = 7; const rnd = () => { seed = (seed * 1103515245 + 12345) % 2147483648; return seed / 2147483648; };
const pick = <T,>(a: T[]) => a[Math.floor(rnd() * a.length)];
const buf = (rows: unknown[][]) => { const wb = XLSX.utils.book_new(); XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(rows), 'Sheet1'); return new Uint8Array(XLSX.write(wb, { type: 'array', bookType: 'xlsx' })); };
function load(rows: unknown[][]) {
  useStore.getState().openWorkbook(mergeImport(createWorkbook('T'), importSpreadsheet(buf(rows)), true));
  const s = useStore.getState();
  const P = profileWorkbook(s.model)[0];
  return { P, plans: recommendDashboards(s.wb, s.model), insights: findInsights(s.wb, s.model), col: (n: string) => P.columns.find(c => c.name === n)! };
}

/** The user's sheet: 'YYYY-MM' text, ₹ and thousands separators as text, tickers as headings. */
function macro(asText: boolean) {
  const H = ['Date', 'FFR', 'INR', 'JPY', 'KRW', 'CNY', 'SGD', 'NIKKEI', 'SENSEX', 'KOSPI', 'SSE', 'HSI', 'STI', 'SPX', 'VIX'];
  const v = [4.29, 44.2, 115.48, 981.43, 8.07, 1.63, 16085.51, 9919.89, 1399.89, 1258.05, 15753.14, 2412.08, 1280.08, 12.95];
  const rows: unknown[][] = [H];
  for (let i = 0; i < 228; i++) {
    v.forEach((x, j) => { v[j] = +(x * (1 + (rnd() - 0.48) * 0.05)).toFixed(2); });
    rows.push([`${2006 + Math.floor(i / 12)}-${String(i % 12 + 1).padStart(2, '0')}`, ...v.map((x, j) => (asText ? (j === 1 ? `₹${x.toFixed(2)}` : x.toLocaleString('en-US', { minimumFractionDigits: 2 })) : x))]);
  }
  return rows;
}

describe('reading values, not names', () => {
  it('reads numbers written any way', () => {
    expect(looseNumber('₹44.20')).toMatchObject({ n: 44.2, unit: '₹' });
    expect(looseNumber('16,085.51')?.n).toBe(16085.51);
    expect(looseNumber('1.234,56 €')).toMatchObject({ n: 1234.56, unit: '€' });
    expect(looseNumber('(1,200)')?.n).toBe(-1200);
    expect(looseNumber('12.5%')).toMatchObject({ n: 0.125, percent: true });
    expect(looseNumber('3.2M')?.n).toBe(3_200_000);
    expect(looseNumber('12,34,567')?.n).toBe(1234567);
    expect(looseNumber('₩ 981.43')?.n).toBe(981.43);
    expect(looseNumber('00123')).toBeNull();      // a code, not an amount
    expect(looseNumber('A12')).toBeNull();
  });
  it('reads periods written any way', () => {
    for (const s of ['2006-01', '01/2006', '2006 Q1', 'Q1-06', "Jan'06", 'January 2006', '2006-W05', 'FY2006', '2006-01-15']) expect(loosePeriod(s), s).not.toBeNull();
    expect(loosePeriod('2006-01')?.grain).toBe('month');
    expect(loosePeriod('Marketing')).toBeNull();
    expect(loosePeriod('2006-13')).toBeNull();
  });
  it('leaves labels and codes alone', () => {
    expect(inferColumn(Array.from({ length: 30 }, (_, i) => `Item ${i}`), 'text')).toBeNull();
    expect(inferColumn(Array.from({ length: 30 }, (_, i) => `A${i}`), 'text')).toBeNull();
    expect(inferColumn(['USD 1.5', 'EUR 2.5', 'USD 3.5', 'USD 4.5'], 'text')).toBeNull();   // mixed currencies are not added
  });
});

describe('a wide monthly sheet (the reported one)', () => {
  for (const asText of [false, true]) {
    it(`${asText ? 'with numbers stored as text' : 'with real numbers'}: dates, readings, charts and findings`, () => {
      const { P, plans, insights, col } = load(macro(asText));
      expect(col('Date').type).toBe('date');
      expect(P.timeSeries?.grain).toBe('month');
      expect(P.timeSeries?.series.length).toBe(14);
      for (const n of ['INR', 'NIKKEI', 'SPX', 'VIX']) { expect(col(n).type).toBe('number'); expect(col(n).agg).toBe('avg'); expect(col(n).level).toBe(true); }
      expect(plans[0].title).toBe('Series over time');
      const types = plans[0].visuals.map(v => v.type);
      expect(types).toContain('line');
      expect(types.filter(t => t === 'card').length).toBe(4);
      const kinds = insights.map(i => i.kind);
      expect(kinds).toEqual(expect.arrayContaining(['summary', 'rising', 'falling']));
      expect(insights[0].title).toMatch(/14 series over 228 months/);
      expect(insights.some(i => /swings the most/.test(i.title))).toBe(true);
    });
  }
});

describe('other shapes, same engine', () => {
  it('HR: rows of people dated by a joining day are not a time series', () => {
    const rows: unknown[][] = [['Emp Code', 'Dept', 'Joining', 'Salary', 'Rating', 'Left']];
    for (let i = 0; i < 150; i++) rows.push([`E${1000 + i}`, pick(['Ops', 'Tech', 'Sales']), `${1 + Math.floor(rnd() * 28)}/${1 + Math.floor(rnd() * 12)}/20${10 + Math.floor(rnd() * 14)}`, Math.round(30000 + rnd() * 90000), 1 + Math.floor(rnd() * 5), rnd() < 0.2 ? 'Yes' : 'No']);
    const { P, plans, col } = load(rows);
    expect(P.timeSeries).toBeUndefined();
    expect(col('Salary').agg).toBe('sum');
    expect(plans[0].title).toBe('Executive overview');
  });
  it('sales: text dollars and ISO dates are read, amounts still add up', () => {
    const rows: unknown[][] = [['Order', 'Placed', 'Zone', 'Sku', 'Units', 'Take']];
    for (let i = 0; i < 300; i++) rows.push([`SO-${5000 + i}`, `2024-${String(1 + Math.floor(rnd() * 12)).padStart(2, '0')}-${String(1 + Math.floor(rnd() * 28)).padStart(2, '0')}`, pick(['N', 'S', 'E', 'W']), pick(['a1', 'b2', 'c3', 'd4']), 1 + Math.floor(rnd() * 9), `$${(rnd() * 2000).toFixed(2)}`]);
    const { P, col, plans } = load(rows);
    expect(col('Placed').type).toBe('date');
    expect(col('Take').type).toBe('number');
    expect(col('Take').agg).toBe('sum');
    expect(P.timeSeries).toBeUndefined();
    expect(plans.some(p => p.title === 'Trends over time' || p.title === 'Trends & growth')).toBe(true);
  });
  it('sensor: hourly readings are series; drifting ones are averaged', () => {
    const rows: unknown[][] = [['ts', 't1', 'h1', 'p1']];
    let temp = 20, pres = 1013;
    for (let i = 0; i < 500; i++) { temp += (rnd() - 0.5) * 0.4; pres += (rnd() - 0.5) * 0.8; rows.push([new Date(Date.UTC(2025, 0, 1) + i * 3600e3).toISOString().slice(0, 16).replace('T', ' '), +temp.toFixed(2), +(40 + rnd() * 30).toFixed(1), +pres.toFixed(1)]); }
    const { P, col, plans } = load(rows);
    expect(P.timeSeries?.grain).toBe('hour');
    expect(col('t1').agg).toBe('avg');
    expect(col('p1').level).toBe(true);
    expect(plans[0].title).toBe('Series over time');
    expect(P.doubts.length).toBeGreaterThan(0);   // h1 is noisy: it asks instead of guessing silently
  });
  it('survey: scores and answer groups, no dates', () => {
    const lik = ['Strongly disagree', 'Disagree', 'Neutral', 'Agree', 'Strongly agree'];
    const rows: unknown[][] = [['Respondent', 'Q1', 'Q2', 'Satisfaction', 'Segment']];
    for (let i = 0; i < 120; i++) rows.push([i + 1, pick(lik), pick(lik), 1 + Math.floor(rnd() * 10), pick(['A', 'B', 'C'])]);
    const { P, col, plans } = load(rows);
    expect(col('Respondent').role).toBe('id');
    expect(col('Satisfaction').agg).toBe('avg');
    expect(P.timeSeries).toBeUndefined();
    expect(plans[0].visuals.some(v => v.type === 'bar')).toBe(true);
  });
  it('quarterly KPIs in German formats: "Q1 2016", "1.234.567 €", "12,5%"', () => {
    const rows: unknown[][] = [['Periode', 'Umsatz', 'Marge', 'Kunden']];
    let u = 1200000;
    for (let y = 2016; y < 2025; y++) for (let k = 1; k <= 4; k++) { u *= 1 + (rnd() - 0.3) * 0.1; rows.push([`Q${k} ${y}`, `${Math.round(u).toLocaleString('de-DE')} €`, `${(10 + rnd() * 5).toFixed(1).replace('.', ',')}%`, Math.round(500 + rnd() * 300)]); }
    const { P, col } = load(rows);
    expect(P.timeSeries?.grain).toBe('quarter');
    expect(col('Umsatz').type).toBe('number');
    expect(col('Marge').kind).toBe('percent');
  });
  it('yearly: a run of years is the time axis, not a number to add up', () => {
    const rows: unknown[][] = [['Year', 'Population', 'GDP']];
    let pop = 50, g = 100; for (let y = 1980; y < 2024; y++) { pop *= 1.01 + rnd() * 0.01; g *= 1 + (rnd() - 0.2) * 0.08; rows.push([y, +pop.toFixed(2), +g.toFixed(1)]); }
    const { P, col } = load(rows);
    expect(col('Year').type).toBe('date');
    expect(P.timeSeries?.grain).toBe('year');
  });
  it('only numbers: spread and relationships instead of a failure', () => {
    const rows: unknown[][] = [['a', 'b', 'c']];
    for (let i = 0; i < 80; i++) { const x = rnd() * 10; rows.push([+x.toFixed(2), +(2 * x + rnd()).toFixed(2), +(rnd() * 100).toFixed(1)]); }
    const { plans, insights } = load(rows);
    expect(plans[0].title).toBe('Numbers at a glance');
    expect(insights.some(i => i.kind === 'correlation')).toBe(true);
    expect(insights.some(i => i.title === 'Check this')).toBe(true);   // says what it could not tell
  });
});
