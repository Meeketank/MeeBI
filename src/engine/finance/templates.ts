// Ready-made financial models, built as ordinary sheets of live formulas:
// change any blue input and everything downstream recalculates.
//
//   loan            loan amortization schedule, principal and interest split
//   dcf             discounted cash flow valuation with WACC, terminal value,
//                   Bear / Base / Bull scenario switch and a sensitivity table
//   depreciation    straight-line, declining balance, double declining,
//                   sum-of-years' digits and MACRS side by side
//   threeStatement  income statement, balance sheet and cash flow, linked and balancing
//   capTable        cap table with seed and Series A rounds, and an exit waterfall
//
// Inputs follow the usual modelling colours: blue text on a light yellow fill.
// Templates start blank: an input cell holds a number only when the person
// gave it (in the dialog, an English command or a macro). Nothing is made up.
// Formulas that cannot work out yet show nothing instead of an error.
// `example: true` fills a worked example, used by the tests.

import type { CellStyle, DataValidation, Raw, Sheet, Workbook } from '../types';
import { isError } from '../types';
import { createSheet, createWorkbook } from '../workbook';
import { CalcEngine } from '../calc';
import { colToLetters, newId } from '../address';

export type TemplateKind = 'loan' | 'dcf' | 'depreciation' | 'threeStatement' | 'capTable';

export const TEMPLATES: { kind: TemplateKind; name: string; title: string; about: string }[] = [
  { kind: 'threeStatement', name: '3-Statement Model', title: '3-statement financial model', about: 'Income statement, balance sheet and cash flow for five years, linked so the balance sheet always balances.' },
  { kind: 'dcf', name: 'DCF Valuation', title: 'DCF valuation', about: 'Free cash flow, WACC, terminal value and value per share, with a Bear, Base and Bull switch and a WACC by growth sensitivity table.' },
  { kind: 'loan', name: 'Loan Schedule', title: 'Loan amortization schedule', about: 'Every payment split into principal and interest, with dates, extra payments and totals.' },
  { kind: 'depreciation', name: 'Depreciation', title: 'Fixed asset depreciation', about: 'Straight-line, declining balance, double declining balance, sum-of-years\' digits and MACRS side by side.' },
  { kind: 'capTable', name: 'Cap Table', title: 'Cap table and exit waterfall', about: 'Ownership after seed and Series A rounds, and who gets what at an exit with 1x preferences.' },
];

/** Fill a worked example instead of leaving inputs blank (tests and demos only). */
interface Example { example?: boolean }
export interface LoanOptions extends Example { amount?: number; rate?: number; years?: number; perYear?: number; start?: number; extra?: number }
export interface DcfOptions extends Example { revenue?: number; growth?: number; margin?: number; wacc?: number; terminalGrowth?: number; netDebt?: number; shares?: number }
export interface DepreciationOptions extends Example { cost?: number; salvage?: number; life?: number; macrsClass?: 3 | 5 | 7 | 10 | 15 | 20 }
export interface ThreeStatementOptions extends Example { revenue?: number; growth?: number }
export interface CapTableOptions extends Example { exit?: number }
export type TemplateOptions = LoanOptions & DcfOptions & DepreciationOptions & ThreeStatementOptions & CapTableOptions;

/** The value given, else the worked example's when asked for one, else blank. */
const pick = <T extends Raw>(given: T | undefined, example: T, o: { example?: boolean }): T | null => given ?? (o.example ? example : null);

// ── styles ──────────────────────────────────────────────────────────────

const INPUT: CellStyle = { fc: '#1d4ed8', bg: '#fef9c3' };
const TITLE: CellStyle = { b: true, fs: 16, fc: '#0f172a' };
const NOTE: CellStyle = { i: true, fc: '#64748b' };
const SECTION: CellStyle = { b: true, fc: '#ffffff', bg: '#1e3a8a' };
const HEAD: CellStyle = { b: true, bg: '#e2e8f0', ha: 'right' };
const TOTAL: CellStyle = { b: true, bd: { t: '#0f172a', b: '#0f172a' }, bds: { t: 'thin', b: 'double' } };
const SUBTOTAL: CellStyle = { b: true, bd: { t: '#0f172a' }, bds: { t: 'thin' } };
export const NUM = '#,##0_);(#,##0);"-"_)';
export const NUM2 = '#,##0.00_);(#,##0.00);"-"_)';
const PCT = '0.0%';
const DATE = 'dd-mm-yyyy';
const MULT = '0.00"x"';

/** Builds a sheet cell by cell; rows and columns are 0-based. */
class Builder {
  rows: Raw[][] = [];
  styles: Record<string, CellStyle> = {};
  validations: DataValidation[] = [];
  notes: Record<string, string> = {};
  put(r: number, c: number, v: Raw, st?: CellStyle) {
    (this.rows[r] ??= [])[c] = v;
    if (c === 0 && st?.ha === 'right') st = { ...st, ha: undefined };
    if (st) this.style(r, c, st);
    return this;
  }
  style(r: number, c: number, st: CellStyle) { const k = `${r}:${c}`; this.styles[k] = { ...this.styles[k], ...st }; return this; }
  styleRow(r: number, c1: number, c2: number, st: CellStyle) { for (let c = c1; c <= c2; c++) this.style(r, c, st); return this; }
  input(r: number, c: number, v: Raw, nf?: string) { return this.put(r, c, v, { ...INPUT, ...(nf ? { nf } : {}) }); }
  section(r: number, text: string, c2: number) { this.put(r, 0, text); return this.styleRow(r, 0, c2, SECTION); }
  sheet(name: string, widths: Record<number, number>, freeze?: { rows: number; cols: number }): Sheet {
    for (let i = 0; i < this.rows.length; i++) { const row = this.rows[i] ?? []; for (let j = 0; j < row.length; j++) if (row[j] === undefined) row[j] = null; this.rows[i] = row; }
    const sh = createSheet(name, this.rows);
    return quietBlanks({ ...sh, styles: this.styles, colWidths: widths, rowHeights: { 0: 32 }, freeze: freeze ?? { rows: 0, cols: 0 }, validations: this.validations.length ? this.validations : undefined, notes: Object.keys(this.notes).length ? this.notes : undefined, showGridlines: false });
  }
}

/**
 * With inputs left blank some formulas divide by zero or work on an empty
 * cell. Wrap just those in IFERROR(...,"") so a fresh template shows empty
 * cells, not a page of #DIV/0!. Data tables (=TABLE) are left alone. Repeats
 * because an emptied cell can make the cells that use it fail in turn.
 */
function quietBlanks(sheet: Sheet): Sheet {
  let rows = sheet.rows;
  for (let pass = 0; pass < 12; pass++) {
    const wb: Workbook = { ...createWorkbook(), sheets: [{ ...sheet, rows }] };
    const e = new CalcEngine(wb);
    let changed = false;
    const next = rows.map((row, r) => row.map((v, c) => {
      if (typeof v !== 'string' || v[0] !== '=' || /^=TABLE\(/i.test(v) || /^=IFERROR\(/i.test(v)) return v;
      if (!isError(e.getValue(sheet.id, r, c))) return v;
      changed = true;
      return `=IFERROR(${v.slice(1)},"")`;
    }));
    if (!changed) break;
    rows = next;
  }
  return rows === sheet.rows ? sheet : { ...sheet, rows };
}

/** A1 reference; abs adds $ signs. */
const A = (r: number, c: number, abs = false) => (abs ? `$${colToLetters(c)}$${r + 1}` : `${colToLetters(c)}${r + 1}`);

// ── loan amortization ───────────────────────────────────────────────────

export function loanTemplate(o: LoanOptions = {}, name = 'Loan Schedule'): Sheet {
  const b = new Builder();
  const amount = pick(o.amount, 5_000_000, o), rate = pick(o.rate, 0.085, o), years = pick(o.years, 20, o);
  // monthly is the norm once a loan has been described; a blank template leaves it to the person
  const perYear = o.perYear ?? (o.example || amount !== null || rate !== null || years !== null ? 12 : null);
  const start = pick(o.start, 46113, o);   // 01-04-2026
  b.put(0, 0, 'Loan amortization schedule', TITLE);
  b.put(1, 0, 'Fill in the blue cells. Every other number is a formula.', NOTE);
  const L = ['Loan amount', 'Annual interest rate', 'Term (years)', 'Payments per year', 'First payment date', 'Extra payment each period'];
  const V: [number | null, string][] = [[amount, NUM], [rate, '0.00%'], [years, '0'], [perYear, '0'], [start, DATE], [o.extra ?? null, NUM]];
  L.forEach((l, i) => { b.put(3 + i, 0, l); b.input(3 + i, 1, V[i][0], V[i][1]); });
  const [AMT, RATE, YRS, PPY, START, EXTRA] = [3, 4, 5, 6, 7, 8].map(r => A(r, 1, true));
  b.put(3, 3, 'Number of payments'); b.put(3, 4, `=${YRS}*${PPY}`, { nf: '0' });
  b.put(4, 3, 'Scheduled payment'); b.put(4, 4, `=PMT(${RATE}/${PPY},${YRS}*${PPY},-${AMT})`, { nf: NUM2, b: true });
  b.put(5, 3, 'Total interest'); b.put(6, 3, 'Total paid'); b.put(7, 3, 'Last payment date'); b.put(8, 3, 'Interest saved by extra payments');
  const head = 10, first = 11;
  // without a term yet, leave room for 30 years of monthly payments
  const n = years !== null && perYear !== null ? Math.max(1, Math.min(1200, Math.round(years * perYear))) : 360;
  const rowsWanted = Math.max(n, 12);
  const last = first + rowsWanted - 1;
  ['Period', 'Payment date', 'Opening balance', 'Payment', 'Interest', 'Principal', 'Extra payment', 'Closing balance', 'Cumulative interest'].forEach((h, c) => b.put(head, c, h, { ...HEAD, ha: c < 2 ? 'left' : 'right' }));
  for (let r = first; r <= last; r++) {
    const p = A(r, 0), prevClose = r === first ? AMT : A(r - 1, 7);
    const live = `AND(${p}<=${YRS}*${PPY},${prevClose}>0.005)`;
    b.put(r, 0, r === first ? 1 : `=${A(r - 1, 0)}+1`, { nf: '0', ha: 'left' });
    b.put(r, 1, `=IF(AND(${live},${START}<>""),IF(MOD(12,${PPY})=0,EDATE(${START},(${p}-1)*12/${PPY}),${START}+ROUND((${p}-1)*365/${PPY},0)),"")`, { nf: DATE });
    b.put(r, 2, `=IF(${live},${prevClose},0)`, { nf: NUM2 });
    b.put(r, 3, `=IF(${live},MIN(${A(4, 4, true)},${A(r, 2)}+${A(r, 4)}),0)`, { nf: NUM2 });
    b.put(r, 4, `=IF(${live},${A(r, 2)}*${RATE}/${PPY},0)`, { nf: NUM2 });
    b.put(r, 5, `=IF(${live},${A(r, 3)}-${A(r, 4)},0)`, { nf: NUM2 });
    b.put(r, 6, `=IF(${live},MIN(N(${EXTRA}),${A(r, 2)}-${A(r, 5)}),0)`, { nf: NUM2 });
    b.put(r, 7, `=IF(${live},${A(r, 2)}-${A(r, 5)}-${A(r, 6)},${r === first ? AMT : A(r - 1, 7)})`, { nf: NUM2 });
    b.put(r, 8, r === first ? `=${A(r, 4)}` : `=${A(r - 1, 8)}+${A(r, 4)}`, { nf: NUM2 });
  }
  b.put(5, 4, `=SUM(${A(first, 4)}:${A(last, 4)})`, { nf: NUM2 });
  b.put(6, 4, `=SUM(${A(first, 3)}:${A(last, 3)})+SUM(${A(first, 6)}:${A(last, 6)})`, { nf: NUM2 });
  b.put(7, 4, `=IF(COUNT(${A(first, 1)}:${A(last, 1)})=0,"",MAX(${A(first, 1)}:${A(last, 1)}))`, { nf: DATE });
  b.put(8, 4, `=MAX(0,${A(4, 4, true)}*${YRS}*${PPY}-${AMT}-${A(5, 4)})`, { nf: NUM2 });
  const tot = last + 1;
  b.put(tot, 0, 'Total');
  b.put(tot, 3, `=SUM(${A(first, 3)}:${A(last, 3)})`, { nf: NUM2 });
  b.put(tot, 4, `=SUM(${A(first, 4)}:${A(last, 4)})`, { nf: NUM2 });
  b.put(tot, 5, `=SUM(${A(first, 5)}:${A(last, 5)})`, { nf: NUM2 });
  b.put(tot, 6, `=SUM(${A(first, 6)}:${A(last, 6)})`, { nf: NUM2 });
  b.styleRow(tot, 0, 8, TOTAL);
  b.put(tot + 2, 0, `Rows cover ${rowsWanted} payments. Shorter terms and extra payments end the schedule early; for a longer term, build the template again.`, NOTE);
  return b.sheet(name, { 0: 150, 1: 110, 2: 130, 3: 150, 4: 120, 5: 120, 6: 120, 7: 130, 8: 140 });
}

// ── DCF ─────────────────────────────────────────────────────────────────

export function dcfTemplate(o: DcfOptions = {}, name = 'DCF Valuation'): Sheet {
  const b = new Builder();
  b.put(0, 0, 'Discounted cash flow (DCF) valuation', TITLE);
  b.put(1, 0, 'Fill in the blue cells. Pick a scenario in B4; the selected column feeds the model.', NOTE);
  b.put(3, 0, 'Scenario', { b: true });
  b.input(3, 1, 'Base');
  b.validations.push({ id: newId('dv'), range: { r1: 3, c1: 1, r2: 3, c2: 1 }, rule: { kind: 'list', source: 'Bear,Base,Bull' }, allowBlank: false, strict: true, inputMessage: 'Pick Bear, Base or Bull' });
  b.put(5, 0, 'Operating assumptions', HEAD); ['Selected', 'Bear', 'Base', 'Bull'].forEach((h, i) => b.put(5, 1 + i, h, HEAD));
  // only the base case takes what was given; bear and bull stay for the person to set
  const g = pick(o.growth, 0.08, o), m = pick(o.margin, 0.22, o);
  const ex = (v: number[]) => (o.example ? v : [null, null, null]);
  const ops: [string, (number | null)[], string][] = [
    ['Revenue growth', o.example ? [0.04, 0.08, 0.12] : [null, g, null], PCT],
    ['EBITDA margin', o.example ? [0.18, 0.22, 0.25] : [null, m, null], PCT],
    ['D&A, % of revenue', ex([0.04, 0.04, 0.04]), PCT],
    ['Capex, % of revenue', ex([0.06, 0.05, 0.05]), PCT],
    ['Working capital, % of revenue growth', ex([0.12, 0.1, 0.08]), PCT],
    ['Tax rate', ex([0.25, 0.25, 0.25]), PCT],
  ];
  ops.forEach(([l, vals, nf], i) => {
    const r = 6 + i;
    b.put(r, 0, l);
    vals.forEach((v, j) => b.input(r, 2 + j, v, nf));
    b.put(r, 1, `=INDEX(${A(r, 2)}:${A(r, 4)},MATCH($B$4,$C$6:$E$6,0))`, { nf, b: true });
  });
  const [GROW, MARGIN, DA, CAPEX, NWC, TAX] = [6, 7, 8, 9, 10, 11].map(r => A(r, 1, true));
  b.put(13, 0, 'Discount rate (WACC)', HEAD); b.styleRow(13, 1, 4, HEAD);
  const wacc: [string, Raw, string, boolean][] = [
    ['Risk-free rate', pick(undefined, 0.07, o), PCT, true],
    ['Beta', pick(undefined, 1.1, o), '0.00', true],
    ['Equity risk premium', pick(undefined, 0.06, o), PCT, true],
    ['Cost of equity', '=B15+B16*B17', PCT, false],
    ['Pre-tax cost of debt', pick(undefined, 0.09, o), PCT, true],
    ['After-tax cost of debt', `=B19*(1-${TAX})`, PCT, false],
    ['Debt, % of capital', pick(undefined, 0.3, o), PCT, true],
    ['WACC', '=B18*(1-B21)+B20*B21', '0.00%', false],
  ];
  wacc.forEach(([l, v, nf, isIn], i) => { b.put(14 + i, 0, l); if (isIn) b.input(14 + i, 1, v, nf); else b.put(14 + i, 1, v, { nf, b: l === 'WACC' }); });
  if (o.wacc !== undefined) { b.input(21, 1, o.wacc, '0.00%'); b.notes['21:1'] = 'Typed in. Clear this cell and enter =B18*(1-B21)+B20*B21 to build WACC from its parts.'; }
  b.put(23, 0, 'Valuation inputs', HEAD); b.styleRow(23, 1, 4, HEAD);
  const vin: [string, number | null, string][] = [['Terminal growth rate', pick(o.terminalGrowth, 0.04, o), PCT], ['Base year revenue', pick(o.revenue, 1000, o), NUM], ['Net debt', pick(o.netDebt, 300, o), NUM], ['Shares outstanding', pick(o.shares, 100, o), NUM]];
  vin.forEach(([l, v, nf], i) => { b.put(24 + i, 0, l); b.input(24 + i, 1, v, nf); });
  const [TG, REV0, NETDEBT, SHARES, WACC] = ['$B$25', '$B$26', '$B$27', '$B$28', '$B$22'];
  // projection
  const H = 30, Y0 = 1, Y5 = 6;
  b.put(H, 0, 'Free cash flow', HEAD);
  for (let c = Y0; c <= Y5; c++) b.put(H, c, c - 1, { ...HEAD, nf: c === Y0 ? '"Base year"' : '"Year "0' });
  const L = ['Revenue', 'EBITDA', 'Depreciation and amortisation', 'EBIT', 'Tax on EBIT', 'NOPAT', 'Add back D&A', 'Less capex', 'Less increase in working capital', 'Free cash flow', 'Discount factor', 'Present value of FCF'];
  L.forEach((l, i) => b.put(H + 1 + i, 0, l));
  const R = (i: number) => H + 1 + i;   // row of line i
  for (let c = Y0; c <= Y5; c++) {
    const col = (i: number) => A(R(i), c), prev = (i: number) => A(R(i), c - 1);
    b.put(R(0), c, c === Y0 ? `=${REV0}` : `=${prev(0)}*(1+${GROW})`, { nf: NUM });
    b.put(R(1), c, `=${col(0)}*${MARGIN}`, { nf: NUM });
    b.put(R(2), c, `=${col(0)}*${DA}`, { nf: NUM });
    b.put(R(3), c, `=${col(1)}-${col(2)}`, { nf: NUM, ...SUBTOTAL });
    if (c === Y0) continue;
    b.put(R(4), c, `=MAX(0,${col(3)})*${TAX}`, { nf: NUM });
    b.put(R(5), c, `=${col(3)}-${col(4)}`, { nf: NUM, ...SUBTOTAL });
    b.put(R(6), c, `=${col(2)}`, { nf: NUM });
    b.put(R(7), c, `=${col(0)}*${CAPEX}`, { nf: NUM });
    b.put(R(8), c, `=(${col(0)}-${prev(0)})*${NWC}`, { nf: NUM });
    b.put(R(9), c, `=${col(5)}+${col(6)}-${col(7)}-${col(8)}`, { nf: NUM, ...TOTAL });
    b.put(R(10), c, `=1/(1+${WACC})^${A(H, c)}`, { nf: '0.0000' });
    b.put(R(11), c, `=${col(9)}*${col(10)}`, { nf: NUM });
  }
  const V0 = R(12) + 1;
  b.put(V0, 0, 'Valuation', HEAD); b.styleRow(V0, 1, 2, HEAD);
  const val: [string, string, string, CellStyle?][] = [
    ['Sum of PV of free cash flow', `=SUM(${A(R(11), 2)}:${A(R(11), Y5)})`, NUM],
    ['Terminal value (Gordon growth)', `=${A(R(9), Y5)}*(1+${TG})/(${WACC}-${TG})`, NUM],
    ['PV of terminal value', `=${A(V0 + 2, 1)}*${A(R(10), Y5)}`, NUM],
    ['Enterprise value', `=${A(V0 + 1, 1)}+${A(V0 + 3, 1)}`, NUM, SUBTOTAL],
    ['Less net debt', `=${NETDEBT}`, NUM],
    ['Equity value', `=${A(V0 + 4, 1)}-${A(V0 + 5, 1)}`, NUM, SUBTOTAL],
    ['Value per share', `=${A(V0 + 6, 1)}/${SHARES}`, NUM2, TOTAL],
    ['Terminal value, % of enterprise value', `=${A(V0 + 3, 1)}/${A(V0 + 4, 1)}`, PCT],
    ['Implied EV / EBITDA (year 1)', `=${A(V0 + 4, 1)}/${A(R(1), 2)}`, MULT],
  ];
  val.forEach(([l, f, nf, st], i) => { b.put(V0 + 1 + i, 0, l); b.put(V0 + 1 + i, 1, f, { nf, ...(st ?? {}) }); });
  const PER_SHARE = A(V0 + 7, 1);
  // sensitivity: value per share by WACC (down) and terminal growth (across)
  const S = V0 + 11;
  b.put(S, 0, 'Sensitivity: value per share', HEAD); b.styleRow(S, 1, 6, HEAD);
  b.put(S + 1, 0, 'WACC down, terminal growth across', NOTE);
  b.put(S + 1, 1, `=${PER_SHARE}`, { nf: NUM2, fc: '#94a3b8' });
  [0.03, 0.035, 0.04, 0.045, 0.05].forEach((v, j) => b.input(S + 1, 2 + j, pick(undefined, v, o), PCT));
  [0.09, 0.1, 0.11, 0.12, 0.13].forEach((v, i) => b.input(S + 2 + i, 1, pick(undefined, v, o), PCT));
  b.put(S + 2, 2, `=TABLE(${A(24, 1)},${A(21, 1)})`, { nf: NUM2 });
  for (let i = 0; i < 5; i++) for (let j = 0; j < 5; j++) if (i || j) b.style(S + 2 + i, 2 + j, { nf: NUM2 });
  b.put(S + 8, 0, 'The table is a live =TABLE() data table. Type the growth rates across and the WACC values down, and it fills in.', NOTE);
  return b.sheet(name, { 0: 260, 1: 110, 2: 100, 3: 100, 4: 100, 5: 100, 6: 100 });
}

// ── depreciation ────────────────────────────────────────────────────────

const MACRS: Record<number, number[]> = {
  3: [33.33, 44.45, 14.81, 7.41],
  5: [20, 32, 19.2, 11.52, 11.52, 5.76],
  7: [14.29, 24.49, 17.49, 12.49, 8.93, 8.92, 8.93, 4.46],
  10: [10, 18, 14.4, 11.52, 9.22, 7.37, 6.55, 6.55, 6.56, 6.55, 3.28],
  15: [5, 9.5, 8.55, 7.7, 6.93, 6.23, 5.9, 5.9, 5.91, 5.9, 5.91, 5.9, 5.91, 5.9, 5.91, 2.95],
  20: [3.75, 7.219, 6.677, 6.177, 5.713, 5.285, 4.888, 4.522, 4.462, 4.461, 4.462, 4.461, 4.462, 4.461, 4.462, 4.461, 4.462, 4.461, 4.462, 4.461, 2.231],
};

export function depreciationTemplate(o: DepreciationOptions = {}, name = 'Depreciation'): Sheet {
  const b = new Builder();
  const given = pick(o.life, 5, o);
  const life = given === null ? null : Math.max(1, Math.min(50, Math.round(given)));
  const cls = pick(o.macrsClass, 5, o);
  b.put(0, 0, 'Fixed asset depreciation schedule', TITLE);
  b.put(1, 0, 'Fill in the blue cells. MACRS uses the IRS half-year table and ignores salvage value. A factor of 2 is double declining balance.', NOTE);
  const ins: [string, number | null, string][] = [['Asset cost', pick(o.cost, 100000, o), NUM], ['Salvage value', pick(o.salvage, 10000, o), NUM], ['Useful life (years)', life, '0'], ['Declining balance factor', 2, '0.0'], ['MACRS class (3, 5, 7, 10, 15 or 20)', cls, '0']];
  ins.forEach(([l, v, nf], i) => { b.put(3 + i, 0, l); b.input(3 + i, 1, v, nf); });
  b.validations.push({ id: newId('dv'), range: { r1: 7, c1: 1, r2: 7, c2: 1 }, rule: { kind: 'list', source: '3,5,7,10,15,20' }, allowBlank: false, strict: true });
  const [COST, SALV, LIFE, FACTOR, CLASS] = ['$B$4', '$B$5', '$B$6', '$B$7', '$B$8'];
  const H = 10, first = 11;
  // without a life or class yet, leave room for the longest MACRS class
  const years = life === null && cls === null ? 21 : Math.max(life ?? 0, (cls ?? 0) + 1, 6);
  const last = first + years - 1;
  ['Year', 'Straight-line', 'Declining balance', 'Double declining (to SL)', 'Sum-of-years\' digits', 'MACRS rate', 'MACRS', 'Book value (SL)', 'Book value (DDB)'].forEach((h, c) => b.put(H, c, h, { ...HEAD, ha: c ? 'right' : 'left', wrap: true }));
  // MACRS rate table off to the right, for INDEX/MATCH
  const T = 11;   // column L
  b.put(H, T, 'MACRS table (% of cost)', { ...HEAD, ha: 'left' });
  const classes = [3, 5, 7, 10, 15, 20];
  classes.forEach((k, j) => b.put(H + 1, T + 1 + j, k, { ...HEAD, nf: '0"-yr"' }));
  for (let y = 1; y <= 21; y++) {
    b.put(H + 1 + y, T, y, { nf: '"Year "0' });
    classes.forEach((k, j) => { const v = MACRS[k][y - 1]; if (v !== undefined) b.put(H + 1 + y, T + 1 + j, v, { nf: '0.000' }); });
  }
  const TBL = `${A(H + 2, T + 1, true)}:${A(H + 22, T + 6, true)}`, CLS = `${A(H + 1, T + 1, true)}:${A(H + 1, T + 6, true)}`;
  for (let r = first; r <= last; r++) {
    const y = A(r, 0);
    b.put(r, 0, r === first ? 1 : `=${A(r - 1, 0)}+1`, { nf: '0', ha: 'left' });
    b.put(r, 1, `=IF(${y}<=${LIFE},SLN(${COST},${SALV},${LIFE}),0)`, { nf: NUM });
    b.put(r, 2, `=IF(${y}<=${LIFE},DB(${COST},${SALV},${LIFE},${y}),0)`, { nf: NUM });
    b.put(r, 3, `=IF(${y}<=${LIFE},VDB(${COST},${SALV},${LIFE},${y}-1,${y},${FACTOR}),0)`, { nf: NUM });
    b.put(r, 4, `=IF(${y}<=${LIFE},SYD(${COST},${SALV},${LIFE},${y}),0)`, { nf: NUM });
    b.put(r, 5, `=IFERROR(INDEX(${TBL},${y},MATCH(${CLASS},${CLS},0))/100,0)`, { nf: '0.00%' });
    b.put(r, 6, `=${COST}*${A(r, 5)}`, { nf: NUM });
    b.put(r, 7, `=${COST}-SUM($B$${first + 1}:${A(r, 1)})`, { nf: NUM });
    b.put(r, 8, `=${COST}-SUM($D$${first + 1}:${A(r, 3)})`, { nf: NUM });
  }
  const tot = last + 1;
  b.put(tot, 0, 'Total');
  for (const c of [1, 2, 3, 4, 6]) b.put(tot, c, `=SUM(${A(first, c)}:${A(last, c)})`, { nf: NUM });
  b.put(tot, 5, `=SUM(${A(first, 5)}:${A(last, 5)})`, { nf: '0.00%' });
  b.styleRow(tot, 0, 8, TOTAL);
  b.put(tot + 1, 0, 'Should equal cost less salvage (MACRS: cost)', NOTE);
  b.put(tot + 1, 1, `=${COST}-${SALV}`, { nf: NUM, ...NOTE });
  return b.sheet(name, { 0: 230, 1: 110, 2: 120, 3: 140, 4: 130, 5: 90, 6: 110, 7: 120, 8: 120, 9: 30, 10: 30, 11: 150 });
}

// ── 3-statement model ───────────────────────────────────────────────────

export function threeStatementTemplate(o: ThreeStatementOptions = {}, name = '3-Statement Model'): Sheet {
  const b = new Builder();
  b.put(0, 0, 'Three-statement financial model', TITLE);
  b.put(1, 0, 'Fill in the blue cells. The income statement, balance sheet and cash flow are linked; the check row stays at zero.', NOTE);
  const C0 = 2, CN = 7;   // Year 0 (actual) in column C, years 1 to 5 in D to H
  const yearHead = (r: number, label: string) => {
    b.put(r, 0, label, SECTION); b.styleRow(r, 1, CN, SECTION);
    for (let c = C0; c <= CN; c++) b.put(r, c, c - C0, { ...SECTION, ha: 'right', nf: c === C0 ? '"Actual"' : '"Year "0' });
  };
  // assumptions
  b.put(3, 0, 'Assumptions', SECTION); b.styleRow(3, 1, CN, SECTION);
  const X = (v: number) => pick(undefined, v, o);
  const asm: [string, number | null, string][] = [
    ['Revenue growth', pick(o.growth, 0.1, o), PCT], ['Cost of sales, % of revenue', X(0.55), PCT], ['Operating expenses, % of revenue', X(0.2), PCT],
    ['Depreciation, % of opening PP&E', X(0.1), PCT], ['Capex, % of revenue', X(0.08), PCT], ['Tax rate', X(0.25), PCT],
    ['Receivable days', X(45), '0'], ['Inventory days', X(60), '0'], ['Payable days', X(40), '0'],
    ['Interest rate on debt', X(0.09), PCT], ['Debt repaid each year', X(50), NUM], ['Dividend payout, % of profit', X(0.3), PCT],
    ['Interest rate on cash', X(0.04), PCT], ['Interest on average balances (1 yes, 0 opening)', 0, '0'],
  ];
  asm.forEach(([l, v, nf], i) => { b.put(4 + i, 0, l); b.input(4 + i, 1, v, nf); });
  b.notes[`${4 + 13}:1`] = 'Set to 1 to charge interest on average debt and earn it on average cash. Interest on average cash is circular, so turn on iterative calculation (Finance tab, Iterative calculation) first.';
  const [GR, COGS, OPEX, DEP, CAPEX, TAX, ARD, INVD, APD, IRD, REPAY, PAYOUT, IRC, AVG] = Array.from({ length: 14 }, (_, i) => `$B$${5 + i}`);
  // income statement
  const IS = 19;
  yearHead(IS, 'Income statement');
  const isL = ['Revenue', 'Cost of sales', 'Gross profit', 'Operating expenses', 'EBITDA', 'Depreciation', 'EBIT', 'Interest expense', 'Interest income', 'Profit before tax', 'Tax', 'Net income'];
  isL.forEach((l, i) => b.put(IS + 1 + i, 0, l));
  const ir = (i: number) => IS + 1 + i;
  // balance sheet
  const BS = ir(isL.length) + 1;
  yearHead(BS, 'Balance sheet');
  const bsL = ['Cash', 'Receivables', 'Inventory', 'Property, plant and equipment', 'Total assets', 'Payables', 'Debt', 'Share capital', 'Retained earnings', 'Total liabilities and equity', 'Check (should be zero)'];
  bsL.forEach((l, i) => b.put(BS + 1 + i, 0, l));
  const br = (i: number) => BS + 1 + i;
  // cash flow
  const CF = br(bsL.length) + 1;
  yearHead(CF, 'Cash flow statement');
  const cfL = ['Net income', 'Add depreciation', 'Change in receivables', 'Change in inventory', 'Change in payables', 'Cash from operations', 'Capex', 'Cash from investing', 'Debt repaid', 'Dividends', 'Cash from financing', 'Net change in cash', 'Opening cash', 'Closing cash'];
  cfL.forEach((l, i) => b.put(CF + 1 + i, 0, l));
  const cr = (i: number) => CF + 1 + i;
  // year 0 actuals
  b.input(ir(0), C0, pick(o.revenue, 1000, o), NUM);
  b.put(ir(1), C0, `=${A(ir(0), C0)}*${COGS}`, { nf: NUM });
  const open: [number, number][] = [[0, 200], [1, 150], [2, 120], [3, 800], [5, 100], [6, 500], [7, 400]];
  open.forEach(([i, v]) => b.input(br(i), C0, X(v), NUM));
  b.put(br(8), C0, `=${A(br(4), C0)}-${A(br(5), C0)}-${A(br(6), C0)}-${A(br(7), C0)}`, { nf: NUM });
  b.put(br(4), C0, `=SUM(${A(br(0), C0)}:${A(br(3), C0)})`, { nf: NUM, ...SUBTOTAL });
  b.put(br(9), C0, `=SUM(${A(br(5), C0)}:${A(br(8), C0)})`, { nf: NUM, ...SUBTOTAL });
  b.put(br(10), C0, `=ROUND(${A(br(4), C0)}-${A(br(9), C0)},6)`, { nf: NUM, fc: '#16a34a' });
  b.put(ir(2), C0, `=${A(ir(0), C0)}-${A(ir(1), C0)}`, { nf: NUM, ...SUBTOTAL });
  for (let c = C0 + 1; c <= CN; c++) {
    const I = (i: number) => A(ir(i), c), B = (i: number) => A(br(i), c), Bp = (i: number) => A(br(i), c - 1), F = (i: number) => A(cr(i), c);
    // income statement
    b.put(ir(0), c, `=${A(ir(0), c - 1)}*(1+${GR})`, { nf: NUM });
    b.put(ir(1), c, `=${I(0)}*${COGS}`, { nf: NUM });
    b.put(ir(2), c, `=${I(0)}-${I(1)}`, { nf: NUM, ...SUBTOTAL });
    b.put(ir(3), c, `=${I(0)}*${OPEX}`, { nf: NUM });
    b.put(ir(4), c, `=${I(2)}-${I(3)}`, { nf: NUM, ...SUBTOTAL });
    b.put(ir(5), c, `=${Bp(3)}*${DEP}`, { nf: NUM });
    b.put(ir(6), c, `=${I(4)}-${I(5)}`, { nf: NUM, ...SUBTOTAL });
    b.put(ir(7), c, `=${IRD}*IF(${AVG}=1,(${Bp(6)}+${B(6)})/2,${Bp(6)})`, { nf: NUM });
    b.put(ir(8), c, `=${IRC}*IF(${AVG}=1,(${Bp(0)}+${B(0)})/2,${Bp(0)})`, { nf: NUM });
    b.put(ir(9), c, `=${I(6)}-${I(7)}+${I(8)}`, { nf: NUM, ...SUBTOTAL });
    b.put(ir(10), c, `=MAX(0,${I(9)})*${TAX}`, { nf: NUM });
    b.put(ir(11), c, `=${I(9)}-${I(10)}`, { nf: NUM, ...TOTAL });
    // balance sheet
    b.put(br(0), c, `=${F(13)}`, { nf: NUM });
    b.put(br(1), c, `=${I(0)}*${ARD}/365`, { nf: NUM });
    b.put(br(2), c, `=${I(1)}*${INVD}/365`, { nf: NUM });
    b.put(br(3), c, `=${Bp(3)}+${I(0)}*${CAPEX}-${I(5)}`, { nf: NUM });
    b.put(br(4), c, `=SUM(${B(0)}:${B(3)})`, { nf: NUM, ...SUBTOTAL });
    b.put(br(5), c, `=${I(1)}*${APD}/365`, { nf: NUM });
    b.put(br(6), c, `=MAX(0,${Bp(6)}-${REPAY})`, { nf: NUM });
    b.put(br(7), c, `=${Bp(7)}`, { nf: NUM });
    b.put(br(8), c, `=${Bp(8)}+${I(11)}+${F(9)}`, { nf: NUM });
    b.put(br(9), c, `=SUM(${B(5)}:${B(8)})`, { nf: NUM, ...SUBTOTAL });
    b.put(br(10), c, `=ROUND(${B(4)}-${B(9)},6)`, { nf: NUM, fc: '#16a34a' });
    // cash flow
    b.put(cr(0), c, `=${I(11)}`, { nf: NUM });
    b.put(cr(1), c, `=${I(5)}`, { nf: NUM });
    b.put(cr(2), c, `=${Bp(1)}-${B(1)}`, { nf: NUM });
    b.put(cr(3), c, `=${Bp(2)}-${B(2)}`, { nf: NUM });
    b.put(cr(4), c, `=${B(5)}-${Bp(5)}`, { nf: NUM });
    b.put(cr(5), c, `=SUM(${F(0)}:${F(4)})`, { nf: NUM, ...SUBTOTAL });
    b.put(cr(6), c, `=-${I(0)}*${CAPEX}`, { nf: NUM });
    b.put(cr(7), c, `=${F(6)}`, { nf: NUM, ...SUBTOTAL });
    b.put(cr(8), c, `=${B(6)}-${Bp(6)}`, { nf: NUM });
    b.put(cr(9), c, `=-MAX(0,${I(11)})*${PAYOUT}`, { nf: NUM });
    b.put(cr(10), c, `=${F(8)}+${F(9)}`, { nf: NUM, ...SUBTOTAL });
    b.put(cr(11), c, `=${F(5)}+${F(7)}+${F(10)}`, { nf: NUM, ...SUBTOTAL });
    b.put(cr(12), c, `=${Bp(0)}`, { nf: NUM });
    b.put(cr(13), c, `=${F(12)}+${F(11)}`, { nf: NUM, ...TOTAL });
  }
  b.styleRow(br(9), 0, 0, { b: true }); b.styleRow(br(4), 0, 0, { b: true }); b.styleRow(ir(11), 0, 0, { b: true }); b.styleRow(cr(13), 0, 0, { b: true });
  return b.sheet(name, { 0: 300, 1: 90, 2: 100, 3: 100, 4: 100, 5: 100, 6: 100, 7: 100 });
}

// ── cap table and waterfall ─────────────────────────────────────────────

export function capTableTemplate(o: CapTableOptions = {}, name = 'Cap Table'): Sheet {
  const b = new Builder();
  b.put(0, 0, 'Cap table and exit waterfall', TITLE);
  b.put(1, 0, 'Fill in the blue cells. Preferred shares take the larger of their 1x preference and converting to common; Series A is paid before Seed.', NOTE);
  b.put(3, 0, 'Rounds', SECTION); b.styleRow(3, 1, 3, SECTION);
  ['', 'Seed', 'Series A'].forEach((h, i) => i && b.put(3, i, h, { ...SECTION, ha: 'right' }));
  const X = (v: number) => pick(undefined, v, o);
  b.put(4, 0, 'Pre-money valuation'); b.input(4, 1, X(4_000_000), NUM); b.input(4, 2, X(20_000_000), NUM);
  b.put(5, 0, 'Amount invested'); b.input(5, 1, X(1_000_000), NUM); b.input(5, 2, X(5_000_000), NUM);
  b.put(6, 0, 'Liquidation preference (x)'); b.input(6, 1, X(1), MULT); b.input(6, 2, X(1), MULT);
  b.put(7, 0, 'Shares before the round'); b.put(7, 1, '=SUM(C13:C15)', { nf: NUM }); b.put(7, 2, '=SUM(C13:C16)', { nf: NUM });
  b.put(8, 0, 'Price per share'); b.put(8, 1, '=B5/B8', { nf: '#,##0.0000' }); b.put(8, 2, '=C5/C8', { nf: '#,##0.0000' });
  b.put(9, 0, 'Post-money valuation'); b.put(9, 1, '=B5+B6', { nf: NUM }); b.put(9, 2, '=C5+C6', { nf: NUM });
  // ownership
  b.put(11, 0, 'Holder', HEAD); ['Class', 'Shares', 'Ownership', 'Invested', 'Preference'].forEach((h, i) => b.put(11, 1 + i, h, HEAD));
  const holders: [string, string, Raw, Raw, Raw][] = [
    ['Founder A', 'Common', X(4_000_000), 0, 0],
    ['Founder B', 'Common', X(3_000_000), 0, 0],
    ['Employee option pool', 'Common', X(1_000_000), 0, 0],
    ['Seed investors', 'Preferred', '=ROUND(B6/B9,0)', '=B6', '=B6*B7'],
    ['Series A investors', 'Preferred', '=ROUND(C6/C9,0)', '=C6', '=C6*C7'],
  ];
  holders.forEach(([h, cls, sh, inv, pref], i) => {
    const r = 12 + i;
    b.put(r, 0, h); b.put(r, 1, cls);
    if (typeof sh === 'string') b.put(r, 2, sh, { nf: NUM }); else b.input(r, 2, sh, NUM);
    b.put(r, 3, `=C${r + 1}/$C$18`, { nf: PCT });
    b.put(r, 4, inv, { nf: NUM }); b.put(r, 5, pref, { nf: NUM });
  });
  b.put(17, 0, 'Total'); b.put(17, 2, '=SUM(C13:C17)', { nf: NUM }); b.put(17, 3, '=SUM(D13:D17)', { nf: PCT }); b.put(17, 4, '=SUM(E13:E17)', { nf: NUM }); b.put(17, 5, '=SUM(F13:F17)', { nf: NUM });
  b.styleRow(17, 0, 5, TOTAL);
  // waterfall
  b.put(19, 0, 'Exit waterfall', SECTION); b.styleRow(19, 1, 5, SECTION);
  b.put(20, 0, 'Exit value (equity)'); b.input(20, 1, pick(o.exit, 30_000_000, o), NUM);
  b.put(21, 0, 'Series A converts to common?'); b.put(21, 1, '=D17*B21>F17', { ha: 'right' });
  b.put(22, 0, 'Series A preference paid'); b.put(22, 1, '=IF(B22,0,MIN(F17,B21))', { nf: NUM });
  b.put(23, 0, 'Seed converts to common?'); b.put(23, 1, '=D16*B21>F16', { ha: 'right' });
  b.put(24, 0, 'Seed preference paid'); b.put(24, 1, '=IF(B24,0,MIN(F16,B21-B23))', { nf: NUM });
  b.put(25, 0, 'Left for common and converted shares'); b.put(25, 1, '=B21-B23-B25', { nf: NUM });
  b.put(26, 0, 'Shares sharing what is left'); b.put(26, 1, '=SUM(C13:C15)+IF(B22,C17,0)+IF(B24,C16,0)', { nf: NUM });
  b.put(28, 0, 'Holder', HEAD); ['Payout', 'Share of exit', 'Multiple on investment'].forEach((h, i) => b.put(28, 1 + i, h, HEAD));
  const payout = [
    '=B26*C13/B27', '=B26*C14/B27', '=B26*C15/B27',
    '=IF(B24,B26*C16/B27,B25)', '=IF(B22,B26*C17/B27,B23)',
  ];
  holders.forEach(([h], i) => {
    const r = 29 + i;
    b.put(r, 0, h);
    b.put(r, 1, payout[i], { nf: NUM });
    b.put(r, 2, `=B${r + 1}/$B$21`, { nf: PCT });
    b.put(r, 3, i >= 3 ? `=IFERROR(B${r + 1}/E${13 + i},0)` : '', { nf: MULT });
  });
  b.put(34, 0, 'Total'); b.put(34, 1, '=SUM(B30:B34)', { nf: NUM }); b.put(34, 2, '=SUM(C30:C34)', { nf: PCT });
  b.styleRow(34, 0, 3, TOTAL);
  // payout at different exits, as a live one-input data table
  b.put(36, 0, 'Payout by exit value (live data table)', SECTION); b.styleRow(36, 1, 5, SECTION);
  // a one-input table: the payout formulas sit in the row above the first result, exit values run down column A
  holders.forEach(([h], j) => b.put(37, 1 + j, h, { ...HEAD, wrap: true }));
  b.put(38, 0, 'Exit value', { b: true });
  holders.forEach((_, j) => b.put(38, 1 + j, `=B${30 + j}`, { nf: NUM, fc: '#94a3b8' }));
  const exits = [5e6, 1e7, 2e7, 3e7, 5e7, 1e8];
  exits.forEach((v, i) => b.input(39 + i, 0, X(v), NUM));
  b.put(39, 1, '=TABLE(,B21)', { nf: NUM });
  for (let i = 0; i < exits.length; i++) for (let j = 0; j < holders.length; j++) if (i || j) b.style(39 + i, 1 + j, { nf: NUM });
  return b.sheet(name, { 0: 260, 1: 130, 2: 130, 3: 130, 4: 130, 5: 130 });
}

export function buildTemplate(kind: TemplateKind, o: TemplateOptions = {}, name?: string): Sheet {
  const def = TEMPLATES.find(t => t.kind === kind)!;
  switch (kind) {
    case 'loan': return loanTemplate(o, name ?? def.name);
    case 'dcf': return dcfTemplate(o, name ?? def.name);
    case 'depreciation': return depreciationTemplate(o, name ?? def.name);
    case 'threeStatement': return threeStatementTemplate(o, name ?? def.name);
    case 'capTable': return capTableTemplate(o, name ?? def.name);
  }
}
