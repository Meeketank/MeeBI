// Calendar (date) tables and fiscal years: the rows of a standard DimDate
// table, the date range of every date column in the model (CALENDARAUTO),
// and fiscal year / quarter / month numbers for a fiscal start month.

import type { Raw, Workbook } from './types';
import type { Model } from './model';
import { serialToParts, dateToSerial } from './values';

const MONTH_NAMES = ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December'];
const DAY_NAMES = ['Sunday', 'Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday'];

export const CALENDAR_COLUMNS = ['Date', 'Year', 'Quarter', 'Month', 'MonthName', 'MonthNumber', 'WeekNumber', 'DayOfWeek', 'WeekdayName', 'FiscalYear', 'FiscalQuarter', 'FiscalMonthNumber'] as const;

/** The workbook's fiscal start month, 1 to 12. */
export function fiscalStart(wb: Pick<Workbook, 'settings'>): number {
  const m = Math.floor(wb.settings.fiscalYearStart ?? 1);
  return m >= 1 && m <= 12 ? m : 1;
}

/** Fiscal year (named by the calendar year it ends in), quarter and month (1 = first month of the fiscal year). */
export function fiscalParts(serial: number, startMonth: number): { fy: number; fq: number; fm: number } {
  const p = serialToParts(Math.floor(serial));
  const fm = ((p.m - startMonth + 12) % 12) + 1;
  const fy = startMonth === 1 ? p.y : p.m >= startMonth ? p.y + 1 : p.y;
  return { fy, fq: Math.ceil(fm / 3), fm };
}

/** First day of the fiscal year that `serial` falls in. */
export function fiscalYearStartDate(serial: number, startMonth: number): number {
  const p = serialToParts(Math.floor(serial));
  return dateToSerial(p.m >= startMonth ? p.y : p.y - 1, startMonth, 1);
}

/** ISO 8601 week number (weeks start on Monday; week 1 holds the first Thursday). */
export function isoWeek(serial: number): number {
  const d = Math.floor(serial);
  const dow = (serialToParts(d).dow + 6) % 7;           // Monday = 0
  const thursday = d - dow + 3;
  const y = serialToParts(thursday).y;
  return Math.floor((thursday - dateToSerial(y, 1, 1)) / 7) + 1;
}

/** "03-31" style year end text for DAX functions such as DATESYTD, from a fiscal start month. */
export function yearEndText(startMonth: number): string {
  const end = startMonth === 1 ? 12 : startMonth - 1;
  const last = serialToParts(dateToSerial(2001, end + 1, 0)).d;
  return `${String(end).padStart(2, '0')}-${String(last).padStart(2, '0')}`;
}

/** Header row plus one row per day from `from` to `to`. */
export function calendarRows(from: number, to: number, startMonth: number): Raw[][] {
  const rows: Raw[][] = [[...CALENDAR_COLUMNS]];
  const a = Math.floor(Math.min(from, to)), b = Math.floor(Math.max(from, to));
  for (let d = a; d <= b && rows.length <= 100_000; d++) {
    const p = serialToParts(d);
    const f = fiscalParts(d, startMonth);
    rows.push([
      d, p.y, `Q${Math.ceil(p.m / 3)}`, `${p.y}-${String(p.m).padStart(2, '0')}`, MONTH_NAMES[p.m - 1], p.m,
      isoWeek(d), ((p.dow + 6) % 7) + 1, DAY_NAMES[p.dow], `FY${f.fy}`, `FQ${f.fq}`, f.fm,
    ]);
  }
  return rows;
}

/** Earliest and latest date across the date columns of the model (CALENDARAUTO), leaving out date tables. */
export function modelDateRange(model: Model): [number, number] | null {
  let lo = Infinity, hi = -Infinity;
  for (const t of model.wb.tables) {
    if (t.dateTable) continue;
    const ds = model.dataset(t.id);
    if (!ds) continue;
    ds.types.forEach((ty, i) => {
      if (ty !== 'date') return;
      for (const v of ds.cols[i]) if (typeof v === 'number' && v > 0) { if (v < lo) lo = v; if (v > hi) hi = v; }
    });
  }
  return isFinite(lo) ? [Math.floor(lo), Math.floor(hi)] : null;
}

/** Widen a date range to whole fiscal years, like CALENDARAUTO. */
export function wholeYears(lo: number, hi: number, startMonth: number): [number, number] {
  const a = fiscalYearStartDate(lo, startMonth);
  const b = fiscalYearStartDate(hi, startMonth);
  const bp = serialToParts(b);
  return [a, dateToSerial(bp.y + 1, bp.m, 1) - 1];
}

/** Date columns of the other tables that can link to a calendar's Date column. */
export function dateColumns(model: Model, skip?: string): { table: string; column: string }[] {
  const out: { table: string; column: string }[] = [];
  for (const t of model.wb.tables) {
    if (t.id === skip || t.dateTable) continue;
    const ds = model.dataset(t.id);
    ds?.types.forEach((ty, i) => { if (ty === 'date') out.push({ table: t.id, column: ds.headers[i] }); });
  }
  return out;
}
