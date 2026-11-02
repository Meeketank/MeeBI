// Data > Forecast Sheet: from a timeline and a column of values, lay out Excel's forecast
// table (Timeline, Values, Forecast, Lower and Upper Confidence Bound) as formulas, so the
// numbers stay live. FORECAST.ETS (exponential smoothing with seasons) when the formula
// engine has it and the timeline has a regular step; a straight-line FORECAST.LINEAR with a
// t-based prediction interval otherwise.

import type { Raw, Value } from './types';
import { dateToSerial, serialToParts } from './values';

export interface ForecastInput {
  timeline: Value[];
  values: Value[];
  timeHeader?: string;
  valueHeader?: string;
  /** last timeline value to forecast up to (inclusive) */
  end: number;
  /** confidence level for the bounds, 0 < x < 1 (Excel: 95%) */
  confidence?: number;
  /** season length: 'auto' (detect), 0 (none) or a number of steps */
  seasonality?: number | 'auto';
  /** the timeline holds dates (then a month, quarter or year step is recognised) */
  isDate?: boolean;
  /** the engine can evaluate FORECAST.ETS and FORECAST.ETS.CONFINT */
  hasEts: boolean;
}

export type ForecastStep = { kind: 'days'; size: number } | { kind: 'months'; size: number; monthEnd: boolean };

export interface ForecastPlan {
  /** the table, header row first, ready to write at A1 of a new sheet */
  rows: Raw[][];
  method: 'ets' | 'linear';
  /** rows of history and of forecast */
  history: number;
  future: number;
  step: ForecastStep;
  /** the timeline (as numbers) of the last history point and the first forecast */
  last: number;
  /** set when the forecast stops at FORECAST_POINT_LIMIT, short of the end asked for: the last point it reaches */
  stoppedAt?: number;
}

/** Most future points one forecast sheet makes. */
export const FORECAST_POINT_LIMIT = 10_000;

const num = (v: Value): number | null => (typeof v === 'number' && isFinite(v) ? v : typeof v === 'string' && v.trim() !== '' && !isNaN(+v) ? +v : null);
const whole = (x: number) => Math.abs(x - Math.round(x)) <= 1e-9;
const daysIn = (y: number, m: number) => new Date(Date.UTC(y, m, 0)).getUTCDate();

/** The timeline's step: a constant number of days (or units), or whole months for dates. */
export function timelineStep(times: number[], isDate: boolean): { step: ForecastStep; regular: boolean } {
  let min = Infinity;
  for (let i = 1; i < times.length; i++) min = Math.min(min, times[i] - times[i - 1]);
  if (!(min > 0)) return { step: { kind: 'days', size: 1 }, regular: false };
  if (times.every(t => whole((t - times[0]) / min))) return { step: { kind: 'days', size: min }, regular: true };
  if (isDate) {
    const parts = times.map(t => serialToParts(Math.floor(t)));
    const monthEnd = parts.every(p => p.d === daysIn(p.y, p.m));
    if (monthEnd || parts.every(p => p.d === parts[0].d)) {
      const idx = parts.map(p => p.y * 12 + p.m - 1);
      let ms = Infinity;
      for (let i = 1; i < idx.length; i++) ms = Math.min(ms, idx[i] - idx[i - 1]);
      if (ms >= 1 && idx.every(x => (x - idx[0]) % ms === 0)) return { step: { kind: 'months', size: ms, monthEnd }, regular: true };
    }
  }
  return { step: { kind: 'days', size: min }, regular: false };
}

/** The timeline value k steps after `from`. */
export function stepAfter(from: number, step: ForecastStep, k: number): number {
  if (step.kind === 'days') return +(from + k * step.size).toPrecision(15);
  const p = serialToParts(Math.floor(from));
  const m = p.m + k * step.size;
  return step.monthEnd ? dateToSerial(p.y, m + 1, 0) : dateToSerial(p.y, m, Math.min(p.d, daysIn(p.y + Math.floor((m - 1) / 12), ((m - 1) % 12 + 12) % 12 + 1)));
}

/** A sensible default forecast end: a third as many steps as there is history (at least one). */
export function defaultForecastEnd(times: number[], isDate: boolean): number {
  const sorted = [...times].sort((a, b) => a - b);
  const { step } = timelineStep(sorted, isDate);
  return stepAfter(sorted[sorted.length - 1], step, Math.max(1, Math.ceil(sorted.length / 3)));
}

export function planForecast(inp: ForecastInput): ForecastPlan {
  const pts: [number, number | null][] = [];
  inp.timeline.forEach((t, i) => { const x = num(t); if (x !== null) pts.push([x, num(inp.values[i] ?? null)]); });
  pts.sort((a, b) => a[0] - b[0]);
  if (pts.filter(p => p[1] !== null).length < 3) throw new Error('A forecast needs at least three timeline points with values.');
  const times = pts.map(p => p[0]);
  for (let i = 1; i < times.length; i++) if (times[i] === times[i - 1]) throw new Error('The timeline has the same value twice. Each point needs its own date or number.');
  const { step, regular } = timelineStep(times, !!inp.isDate);
  const last = times[times.length - 1];
  if (!(inp.end > last)) throw new Error('The forecast end must be after the last point of the timeline.');
  const future: number[] = [];
  let short = false;
  for (let k = 1; ; k++) {
    const t = stepAfter(last, step, k);
    if (t > inp.end + 1e-9) break;
    if (future.length >= FORECAST_POINT_LIMIT) { short = true; break; }
    future.push(t);
  }
  if (!future.length) throw new Error('The forecast end is less than one step after the last point.');

  const method: ForecastPlan['method'] = inp.hasEts && regular ? 'ets' : 'linear';
  const conf = Math.min(0.999, Math.max(0.01, inp.confidence ?? 0.95));
  const season = inp.seasonality === undefined || inp.seasonality === 'auto' ? 1 : Math.max(0, Math.round(inp.seasonality));
  const n = pts.length, lastRow = n + 1;           // history in rows 2..n+1 (1-based)
  const ys = `$B$2:$B$${lastRow}`, xs = `$A$2:$A$${lastRow}`;
  const vh = inp.valueHeader?.trim() || 'Values';
  const rows: Raw[][] = [[inp.timeHeader?.trim() || 'Timeline', vh, `Forecast(${vh})`, `Lower Confidence Bound(${vh})`, `Upper Confidence Bound(${vh})`]];
  pts.forEach(([t, v], i) => rows.push(i === n - 1 ? [t, v, `=B${lastRow}`, `=B${lastRow}`, `=B${lastRow}`] : [t, v]));
  future.forEach((t, i) => {
    const R = lastRow + 1 + i;
    if (method === 'ets') {
      rows.push([t, null, `=FORECAST.ETS(A${R},${ys},${xs},${season},1)`,
        `=C${R}-FORECAST.ETS.CONFINT(A${R},${ys},${xs},${conf},${season},1)`,
        `=C${R}+FORECAST.ETS.CONFINT(A${R},${ys},${xs},${conf},${season},1)`]);
    } else {
      const half = `T.INV.2T(${+(1 - conf).toPrecision(6)},COUNT(${ys})-2)*STEYX(${ys},${xs})*SQRT(1+1/COUNT(${ys})+(A${R}-AVERAGE(${xs}))^2/DEVSQ(${xs}))`;
      rows.push([t, null, `=FORECAST.LINEAR(A${R},${ys},${xs})`, `=C${R}-${half}`, `=C${R}+${half}`]);
    }
  });
  return { rows, method, history: n, future: future.length, step, last, ...(short ? { stoppedAt: future[future.length - 1] } : {}) };
}
