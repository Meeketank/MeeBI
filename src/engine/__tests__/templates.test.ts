import { describe, it, expect } from 'vitest';
import { CalcEngine } from '../calc';
import { createWorkbook } from '../workbook';
import type { Sheet, Value, Workbook } from '../types';
import { isError } from '../types';
import { buildTemplate, TEMPLATES, type TemplateKind, type TemplateOptions } from '../finance/templates';
// treasury and the departments are add-ons; loading their code registers their sheets
import '../finance/toolkits';
import '../finance/departments';

function load(kind: TemplateKind, o: TemplateOptions = {}, settings: Partial<Workbook['settings']> = {}) {
  const wb = createWorkbook();
  const sheet = buildTemplate(kind, { example: true, ...o });
  const next: Workbook = { ...wb, settings: { ...wb.settings, ...settings }, sheets: [sheet] };
  const e = new CalcEngine(next);
  const at = (a1: string): Value => {
    const m = /^([A-Z]+)(\d+)$/.exec(a1)!;
    const c = m[1].split('').reduce((x, ch) => x * 26 + ch.charCodeAt(0) - 64, 0) - 1;
    return e.getValue(sheet.id, +m[2] - 1, c);
  };
  return { e, sheet, at, wb: next };
}
/** Find the row whose column A label matches, and read a column. */
const row = (sheet: Sheet, label: string | RegExp, from = 0) => sheet.rows.findIndex((r, i) => i >= from && r && typeof r[0] === 'string' && (typeof label === 'string' ? r[0] === label : label.test(r[0] as string)));
const n = (v: Value) => (typeof v === 'number' ? v : NaN);
const errorsIn = (e: CalcEngine, sheet: Sheet) => {
  const bad: string[] = [];
  sheet.rows.forEach((r, i) => r?.forEach((_, c) => { const v = e.getValue(sheet.id, i, c); if (isError(v)) bad.push(`${i + 1}:${c + 1} ${v.code} ${v.detail ?? ''}`); }));
  return bad;
};

describe('finance templates', () => {
  for (const t of TEMPLATES) it(`${t.title} calculates without errors`, () => {
    const { e, sheet } = load(t.kind);
    expect(errorsIn(e, sheet)).toEqual([]);
  });

  for (const t of TEMPLATES) it(`${t.title} starts blank: no made-up inputs, no errors, no frozen rows`, () => {
    const sheet = buildTemplate(t.kind);
    const wb: Workbook = { ...createWorkbook(), sheets: [sheet] };
    const e = new CalcEngine(wb);
    expect(errorsIn(e, sheet)).toEqual([]);
    expect(sheet.freeze).toEqual({ rows: 0, cols: 0 });
    // every blue input cell is empty, except switches that are part of the method itself
    const filled = Object.entries(sheet.styles ?? {}).filter(([k, st]) => st.bg === '#fef9c3' && st.fc === '#1d4ed8').map(([k]) => k.split(':').map(Number)).filter(([r, c]) => sheet.rows[r]?.[c] != null);
    const allowed = filled.filter(([r, c]) => !/factor|average balances|^Scenario/i.test(String(sheet.rows[r][0] ?? '')) && !(t.kind === 'dcf' && r === 3 && c === 1));
    expect(allowed.map(([r, c]) => `${r + 1}:${c + 1}=${sheet.rows[r][c]}`)).toEqual([]);
  });

  it('a template fills only the inputs it was given', () => {
    const sheet = buildTemplate('loan', { amount: 250000 });
    expect(sheet.rows[3][1]).toBe(250000);
    expect(sheet.rows[4][1]).toBeNull();     // rate not given, left blank
    expect(sheet.rows[6][1]).toBe(12);       // a described loan is paid monthly unless told otherwise
    const e = new CalcEngine({ ...createWorkbook(), sheets: [sheet] });
    expect(errorsIn(e, sheet)).toEqual([]);
  });

  it('loan schedule pays the loan off exactly', () => {
    const { at, sheet, e } = load('loan', { amount: 5_000_000, rate: 0.085, years: 20, perYear: 12 });
    const r = 0.085 / 12, pmt = 5_000_000 * r / (1 - (1 + r) ** -240);
    expect(n(at('E5'))).toBeCloseTo(pmt, 6);
    expect(n(at('E6'))).toBeCloseTo(pmt * 240 - 5_000_000, 2);
    const first = 11, last = first + 239;
    expect(n(e.getValue(sheet.id, last, 7))).toBeCloseTo(0, 4);
    expect(n(e.getValue(sheet.id, first, 4))).toBeCloseTo(5_000_000 * r, 6);
    expect(at('B12')).toBe(46113);   // 01-04-2026
    expect(n(at('B13'))).toBe(46143); // 01-05-2026
  });

  it('extra payments end the loan early and save interest', () => {
    const { at } = load('loan', { amount: 100000, rate: 0.12, years: 5, perYear: 12, extra: 1000 });
    expect(n(at('E9'))).toBeGreaterThan(0);
    expect(n(at('E8'))).toBeLessThan(n(at('B12')) + 5 * 366);
  });

  it('DCF matches a hand calculation', () => {
    const { at, sheet } = load('dcf');
    // base case by hand
    const g = 0.08, m = 0.22, da = 0.04, capex = 0.05, nwc = 0.1, tax = 0.25, tg = 0.04;
    const coe = 0.07 + 1.1 * 0.06, kd = 0.09 * (1 - tax), wacc = coe * 0.7 + kd * 0.3;
    let rev = 1000, pv = 0, fcf = 0;
    for (let y = 1; y <= 5; y++) {
      const prev = rev; rev *= 1 + g;
      const ebit = rev * (m - da);
      fcf = ebit * (1 - tax) + rev * da - rev * capex - (rev - prev) * nwc;
      pv += fcf / (1 + wacc) ** y;
    }
    const tv = fcf * (1 + tg) / (wacc - tg);
    const ev = pv + tv / (1 + wacc) ** 5;
    const perShare = (ev - 300) / 100;
    expect(n(at('B22'))).toBeCloseTo(wacc, 10);
    const r = row(sheet, 'Value per share');
    expect(n(at(`B${r + 1}`))).toBeCloseTo(perShare, 6);
    // the sensitivity table's cell at 12% WACC and 4% growth matches the model with those inputs
    const s = row(sheet, /^Sensitivity/);
    const cell = at(`E${s + 2 + 3 + 1}`);
    const w2 = 0.12;
    let pv2 = 0; rev = 1000;
    for (let y = 1; y <= 5; y++) { const prev = rev; rev *= 1 + g; fcf = rev * (m - da) * (1 - tax) + rev * da - rev * capex - (rev - prev) * nwc; pv2 += fcf / (1 + w2) ** y; }
    const per2 = (pv2 + fcf * 1.04 / (w2 - 0.04) / (1 + w2) ** 5 - 300) / 100;
    expect(n(cell)).toBeCloseTo(per2, 6);
  });

  it('DCF scenario switch changes the inputs that feed the model', () => {
    const { sheet, e, wb } = load('dcf');
    const before = e.getValue(sheet.id, 6, 1);
    const rows = sheet.rows.map((r, i) => (i === 3 ? ['Scenario', 'Bull', r[2]] : r));
    e.update({ ...wb, sheets: [{ ...sheet, rows }] });
    expect(n(e.getValue(sheet.id, 6, 1))).toBeCloseTo(n(before) + 0.04, 10);
  });

  it('depreciation methods each write off cost less salvage', () => {
    const { at, sheet } = load('depreciation', { cost: 100000, salvage: 10000, life: 5, macrsClass: 5 });
    const t = row(sheet, 'Total') + 1;
    expect(n(at(`B${t}`))).toBeCloseTo(90000, 6);
    expect(n(at(`C${t}`))).toBeCloseTo(90000, -2);   // DB rounds its rate to 3 places, like Excel
    expect(n(at(`D${t}`))).toBeCloseTo(90000, 6);
    expect(n(at(`E${t}`))).toBeCloseTo(90000, 6);
    expect(n(at(`G${t}`))).toBeCloseTo(100000, 6);
    expect(n(at('C12'))).toBeCloseTo(36900, 6);      // DB(100000,10000,5,1)
    expect(n(at('G13'))).toBeCloseTo(32000, 6);      // MACRS 5-year, year 2: 32%
  });

  it('3-statement model balances every year', () => {
    const { at, sheet } = load('threeStatement');
    const r = row(sheet, 'Check (should be zero)') + 1;
    for (const c of ['C', 'D', 'E', 'F', 'G', 'H']) expect(at(`${c}${r}`)).toBe(0);
    const cash = row(sheet, 'Closing cash') + 1, bsCash = row(sheet, 'Cash') + 1;
    expect(n(at(`H${cash}`))).toBeCloseTo(n(at(`H${bsCash}`)), 9);
  });

  it('3-statement model with interest on average balances needs and settles with iteration', () => {
    const { sheet, e, wb } = load('threeStatement', {}, { calc: { iterate: true, maxIterations: 200, maxChange: 1e-9 } });
    const flag = row(sheet, /^Interest on average balances/);
    const rows = sheet.rows.map((r, i) => (i === flag ? [r[0], 1] : r));
    e.update({ ...wb, sheets: [{ ...sheet, rows }] });
    const chk = row(sheet, 'Check (should be zero)');
    for (let c = 2; c <= 7; c++) expect(e.getValue(sheet.id, chk, c)).toBe(0);
    expect(errorsIn(e, { ...sheet, rows })).toEqual([]);
  });

  it('cap table pays out exactly the exit value', () => {
    const { at, sheet, e } = load('capTable', { exit: 30_000_000 });
    expect(n(at('B35'))).toBeCloseTo(30_000_000, 4);
    expect(n(at('D18'))).toBeCloseTo(1, 10);
    expect(n(at('B9'))).toBeCloseTo(0.5, 10);   // seed price: 4m / 8m shares
    // every row of the exit table adds up to its exit value
    for (let i = 0; i < 6; i++) {
      const exit = n(e.getValue(sheet.id, 39 + i, 0));
      let sum = 0; for (let j = 1; j <= 5; j++) sum += n(e.getValue(sheet.id, 39 + i, j));
      expect(sum).toBeCloseTo(exit, 4);
    }
    // a small exit goes to the preferences first
    expect(n(e.getValue(sheet.id, 39, 5))).toBeCloseTo(5_000_000, 4);
  });
});
