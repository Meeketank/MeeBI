// Functions for financial modelling that Excel handles outside its function list:
//
//   TABLE(row_input, col_input)   Excel's What-If data table, live: input values run
//                                 along the row above and/or down the column to the left.
//   FISCALYEAR / FISCALQUARTER / FISCALMONTH / FISCALSTART / FISCALEND
//                                 fiscal calendars that start in any month (April to
//                                 March for India and the UK, July to June for Australia,
//                                 October to September for the US federal year). The start
//                                 month defaults to the workbook's fiscal year setting.

import { CellError, isError, type Value } from '../types';
import { err, refToRange, type FnImpl, type Result, type EvalContext } from './evaluator';
import { dateToSerial, serialToParts } from '../values';

interface Helpers {
  eager: (f: (args: Result[], ctx: EvalContext) => Result) => FnImpl;
  num: (v: Value) => number;
  isMissing: (v: Value | undefined) => boolean;
}

/** Month (1 to 12) the fiscal year starts in, from the workbook settings. */
export const fiscalStartOf = (ctx?: EvalContext) => {
  const m = ctx?.settings?.()?.fiscalYearStart;
  return m && m >= 1 && m <= 12 ? Math.round(m) : 1;
};

/** Fiscal year of a date, named by the calendar year it ends in (FY2026 = Apr 2025 to Mar 2026 when it starts in April). */
export function fiscalYear(serial: number, start: number): number {
  const p = serialToParts(serial);
  return start === 1 ? p.y : p.m >= start ? p.y + 1 : p.y;
}
/** Month number inside the fiscal year, 1 to 12. */
export const fiscalMonth = (serial: number, start: number) => ((serialToParts(serial).m - start + 12) % 12) + 1;
export const fiscalQuarter = (serial: number, start: number) => Math.ceil(fiscalMonth(serial, start) / 3);

export function registerFinance(def: (n: string | string[], f: FnImpl) => void, h: Helpers) {
  const { eager, num, isMissing } = h;
  const scalarOf = (r: Result): Value => (r && typeof r === 'object' && 'rows' in r ? (r.rows[0]?.[0] ?? null) : (r as Value));

  def('TABLE', (nodes, _ev, ctx) => {
    if (!ctx.dataTable) return err('#VALUE!', 'TABLE only works in a sheet');
    const cell = (i: number) => {
      const n = nodes[i];
      if (!n || n.k === 'empty') return null;
      if (n.k !== 'ref') throw new CellError('#VALUE!', 'TABLE takes cell references, e.g. =TABLE(B3, B4)');
      const rg = refToRange(n.ref, ctx);
      return { sheet: n.ref.sheet, r: rg.r1, c: rg.c1 };
    };
    try { return ctx.dataTable(cell(0), cell(1)); } catch (e) { if (e instanceof CellError) return e; throw e; }
  });

  const startArg = (args: Result[], ctx: EvalContext): number => {
    const s = args[1] === undefined || isMissing(scalarOf(args[1])) ? fiscalStartOf(ctx) : num(scalarOf(args[1]));
    if (!(s >= 1 && s <= 12)) throw new CellError('#NUM!', 'The start month must be 1 to 12');
    return Math.floor(s);
  };
  const dateFn = (f: (serial: number, start: number) => number): FnImpl => eager((args, ctx) => {
    const v = scalarOf(args[0]);
    if (isError(v)) return v;
    const d = num(v);
    if (d < 0) return err('#NUM!');
    return f(Math.floor(d), startArg(args, ctx));
  });
  def('FISCALYEAR', dateFn(fiscalYear));
  def('FISCALQUARTER', dateFn(fiscalQuarter));
  def('FISCALMONTH', dateFn(fiscalMonth));
  def('FISCALSTART', dateFn((d, s) => { const fy = fiscalYear(d, s); return dateToSerial(s === 1 ? fy : fy - 1, s, 1); }));
  def('FISCALEND', dateFn((d, s) => { const fy = fiscalYear(d, s); return dateToSerial(s === 1 ? fy + 1 : fy, s, 0); }));
}

export const FINANCE_HELP: [string, string, string, string][] = [
  ['TABLE', 'TABLE([row_input_cell], [column_input_cell])', 'What-if data table: put it in the first result cell, with input values in the row above and/or the column to the left, and the formula in the corner. It fills the table with the formula worked out for every input.', 'Financial'],
  ['FISCALYEAR', 'FISCALYEAR(date, [start_month])', 'Fiscal year of a date, named by the year it ends in (start month 4 makes FY2026 run April 2025 to March 2026). Uses the workbook fiscal year when start_month is left out.', 'Date & Time'],
  ['FISCALQUARTER', 'FISCALQUARTER(date, [start_month])', 'Fiscal quarter of a date, 1 to 4.', 'Date & Time'],
  ['FISCALMONTH', 'FISCALMONTH(date, [start_month])', 'Month number inside the fiscal year, 1 to 12.', 'Date & Time'],
  ['FISCALSTART', 'FISCALSTART(date, [start_month])', 'First day of the fiscal year a date falls in.', 'Date & Time'],
  ['FISCALEND', 'FISCALEND(date, [start_month])', 'Last day of the fiscal year a date falls in.', 'Date & Time'],
];
