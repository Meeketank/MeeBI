// Relative date slicer (Power BI's "Relative date" style): last, this or next N days, weeks,
// months or years, counted from today or from the latest date in the data. Dates are Excel serials.

export interface RelativeDate { when: 'last' | 'this' | 'next'; n: number; unit: 'day' | 'week' | 'month' | 'year'; anchor?: 'today' | 'data' }

const EPOCH = Date.UTC(1899, 11, 30);
const DAY = 86400000;
const toDate = (s: number) => new Date(EPOCH + Math.round(s) * DAY);
const toSerial = (d: Date) => Math.round((d.getTime() - EPOCH) / DAY);

export function todaySerial(now = new Date()): number {
  return toSerial(new Date(Date.UTC(now.getFullYear(), now.getMonth(), now.getDate())));
}

/** Shift a serial date by whole units (months and years keep the day where the month allows). */
function shift(s: number, unit: RelativeDate['unit'], by: number): number {
  if (unit === 'day') return s + by;
  if (unit === 'week') return s + 7 * by;
  const d = toDate(s);
  const months = unit === 'month' ? by : 12 * by;
  const y = d.getUTCFullYear(), m = d.getUTCMonth() + months;
  const last = new Date(Date.UTC(y, m + 1, 0)).getUTCDate();
  return toSerial(new Date(Date.UTC(y, m, Math.min(d.getUTCDate(), last))));
}

/** The first day of the calendar unit holding `s` (weeks start on Sunday, as in Power BI). */
function startOf(s: number, unit: RelativeDate['unit']): number {
  const d = toDate(s);
  if (unit === 'day') return s;
  if (unit === 'week') return s - d.getUTCDay();
  if (unit === 'month') return toSerial(new Date(Date.UTC(d.getUTCFullYear(), d.getUTCMonth(), 1)));
  return toSerial(new Date(Date.UTC(d.getUTCFullYear(), 0, 1)));
}

/** The first and last day (inclusive) the relative date covers. */
export function relativeRange(r: RelativeDate, anchor: number): { lo: number; hi: number } {
  const n = Math.max(1, Math.floor(r.n || 1));
  if (r.when === 'this') { const lo = startOf(anchor, r.unit); return { lo, hi: shift(lo, r.unit, 1) - 1 }; }
  if (r.when === 'last') return { lo: shift(anchor, r.unit, -n) + 1, hi: anchor };
  return { lo: anchor, hi: shift(anchor, r.unit, n) - 1 };
}

export function describeRelative(r: RelativeDate): string {
  const unit = r.n === 1 || r.when === 'this' ? r.unit : `${r.unit}s`;
  return r.when === 'this' ? `This ${unit}` : `${r.when === 'last' ? 'Last' : 'Next'} ${r.n} ${unit}`;
}
