// Reading a chart the way an analyst would: for a line over time, where it started and ended,
// the overall direction and pace, the peak and the low, the sharpest rise and fall, a repeating
// seasonal pattern, and a last period that may not be complete; for a ranking, the leader, the
// gap to the next, how concentrated it is, and anything far from the rest. The same reading
// describes a chart on a report page and answers questions about it.

import type { FieldRef, Visual, VisualFilter } from '../types';
import type { Model } from '../model';
import type { QueryResult } from '../query';
import { fmt, pct, list, change, times, cap, labelOf } from './say';
import { bigColumnTotals } from '../bigStats';

export interface Point { label: string; key: string; x: number }

const num = (v: unknown) => (typeof v === 'number' && isFinite(v) ? v : NaN);

/** Rows of a query result as labelled numbers (first value, categories joined). */
export function pointsOf(res: QueryResult, valueIndex = 0, series?: string): Point[] {
  return res.rows
    .filter(r => !series || r.series?.key === series)
    .map(r => ({ label: r.keys.map(k => k.label).join(', '), key: r.keys.map(k => k.key).join('\u0001'), x: num(r.values[valueIndex]) }))
    .filter(p => isFinite(p.x));
}

const mean = (xs: number[]) => xs.reduce((a, b) => a + b, 0) / (xs.length || 1);
const sd = (xs: number[]) => { const m = mean(xs); return Math.sqrt(mean(xs.map(x => (x - m) ** 2))); };

/** Least-squares slope per step, and how well a straight line fits (r squared). */
export function fitLine(ys: number[]): { slope: number; r2: number } {
  const n = ys.length;
  if (n < 3) return { slope: n === 2 ? ys[1] - ys[0] : 0, r2: 0 };
  const xs = ys.map((_, i) => i), mx = mean(xs), my = mean(ys);
  let sxy = 0, sxx = 0, syy = 0;
  for (let i = 0; i < n; i++) { sxy += (xs[i] - mx) * (ys[i] - my); sxx += (xs[i] - mx) ** 2; syy += (ys[i] - my) ** 2; }
  const slope = sxx ? sxy / sxx : 0;
  return { slope, r2: sxx && syy ? (sxy * sxy) / (sxx * syy) : 0 };
}

export function pearson(a: number[], b: number[]): number {
  const n = Math.min(a.length, b.length);
  if (n < 3) return 0;
  const ma = mean(a.slice(0, n)), mb = mean(b.slice(0, n));
  let s = 0, sa = 0, sb = 0;
  for (let i = 0; i < n; i++) { s += (a[i] - ma) * (b[i] - mb); sa += (a[i] - ma) ** 2; sb += (b[i] - mb) ** 2; }
  return sa && sb ? s / Math.sqrt(sa * sb) : 0;
}

export const strength = (r: number) => { const a = Math.abs(r); return a >= 0.8 ? 'very strong' : a >= 0.6 ? 'strong' : a >= 0.4 ? 'moderate' : a >= 0.2 ? 'weak' : 'little or no'; };

/** Calendar month of a "ym2024-3" key, or of a label like "Mar 2024". */
const monthOfKey = (k: string) => { const m = /^ym(\d+)-(\d+)$/.exec(k); return m ? +m[2] : null; };
const MONTHS = ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December'];

/** The words for a time series: direction, pace, peak, low, sharpest moves, seasonality. */
export function describeTrend(model: Model, value: FieldRef, pts: Point[], opts: { partialLast?: boolean; periodWord?: string } = {}): { lead: string; points: string[] } {
  const label = labelOf(model, value);
  const f = (x: number) => fmt(model, value, x);
  if (!pts.length) return { lead: `There is no ${label} to show for this period.`, points: [] };
  if (pts.length === 1) return { lead: `${cap(label)} for ${pts[0].label} is ${f(pts[0].x)}.`, points: [] };
  // an incomplete last period would look like a collapse: judge the trend without it
  const body = opts.partialLast && pts.length > 3 ? pts.slice(0, -1) : pts;
  const first = body[0], last = body[body.length - 1];
  const ys = body.map(p => p.x);
  const { slope, r2 } = fitLine(ys);
  const avg = mean(ys);
  const step = opts.periodWord ?? 'period';
  const dirWord = Math.abs(slope) < Math.abs(avg) * 0.002 ? 'held roughly level' : slope > 0 ? (r2 >= 0.5 ? 'rose steadily' : 'rose overall, with ups and downs') : (r2 >= 0.5 ? 'fell steadily' : 'fell overall, with ups and downs');
  // the fitted line and the two end points can disagree (a rising line that ends on a dip): say both
  // rather than "rose overall ... (down 22%)", which reads as a contradiction
  const level = dirWord === 'held roughly level';
  const against = !level && ((slope > 0 && last.x < first.x) || (slope < 0 && last.x > first.x));
  const lead = against
    ? `${cap(label)} ${slope > 0 ? 'trended upward overall' : 'trended downward overall'}, with ups and downs, though it ended ${last.x < first.x ? 'below' : 'above'} where it started: ${f(first.x)} in ${first.label} against ${f(last.x)} in ${last.label} (${change(first.x, last.x)}).`
    : level && Math.abs(last.x - first.x) > Math.abs(avg) * 0.1
      ? `${cap(label)} showed no clear trend overall, ending ${last.x < first.x ? 'lower' : 'higher'} than it started: ${f(first.x)} in ${first.label} against ${f(last.x)} in ${last.label} (${change(first.x, last.x)}).`
      : `${cap(label)} ${dirWord}, from ${f(first.x)} in ${first.label} to ${f(last.x)} in ${last.label} (${change(first.x, last.x)}).`;
  const points: string[] = [];
  if (Math.abs(slope) >= Math.abs(avg) * 0.002 && body.length >= 4) points.push(`The trend line moves about ${f(Math.abs(slope))} a ${step} (${pct(Math.abs(slope) / (Math.abs(avg) || 1))} of the average ${step}), ${r2 >= 0.6 ? 'a close fit' : r2 >= 0.3 ? 'a loose fit' : 'though the line explains little of the swings'}.`);
  const peak = body.reduce((a, b) => (b.x > a.x ? b : a)), low = body.reduce((a, b) => (b.x < a.x ? b : a));
  points.push(`The peak was ${peak.label} at ${f(peak.x)} and the low ${low.label} at ${f(low.x)}${peak.x && low.x > 0 ? `, ${times(peak.x / low.x)} apart` : ''}.`);
  // sharpest moves between neighbouring periods
  let up = { i: -1, d: 0 }, down = { i: -1, d: 0 };
  for (let i = 1; i < body.length; i++) { const d = body[i].x - body[i - 1].x; if (d > up.d) up = { i, d }; if (d < down.d) down = { i, d }; }
  const moves: string[] = [];
  if (up.i > 0) moves.push(`the biggest rise was into ${body[up.i].label} (${change(body[up.i - 1].x, body[up.i].x)})`);
  if (down.i > 0) moves.push(`the biggest fall was into ${body[down.i].label} (${change(body[down.i - 1].x, body[down.i].x)})`);
  if (moves.length) points.push(cap(list(moves)) + '.');
  // seasonality: the same calendar months strong year after year
  const months = body.map(p => monthOfKey(p.key));
  if (months.every(m => m !== null) && body.length >= 24) {
    const byM = new Map<number, number[]>();
    body.forEach((p, i) => { const l = byM.get(months[i]!) ?? []; l.push(p.x / (avg || 1)); byM.set(months[i]!, l); });
    const ranked = [...byM.entries()].map(([m, xs]) => ({ m, x: mean(xs), n: xs.length })).filter(r => r.n >= 2).sort((a, b) => b.x - a.x);
    if (ranked.length >= 6 && ranked[0].x - ranked[ranked.length - 1].x > 0.25) {
      const top = ranked.slice(0, 2).map(r => MONTHS[r.m - 1]), bot = ranked.slice(-2).map(r => MONTHS[r.m - 1]);
      points.push(`There is a seasonal pattern: ${list(top)} are usually the strongest months and ${list(bot)} the weakest.`);
    }
  }
  if (opts.partialLast && pts.length > 3) points.push(`${pts[pts.length - 1].label} looks incomplete in the data (${f(pts[pts.length - 1].x)} so far), so it was left out of the trend.`);
  return { lead, points };
}

/** The words for a ranking or breakdown: leader, gap, concentration, the tail, outliers. */
export function describeRanking(model: Model, value: FieldRef, pts: Point[], dimLabel: string, opts: { adds?: boolean; dir?: 'desc' | 'asc' } = {}): { lead: string; points: string[] } {
  const label = labelOf(model, value);
  const f = (x: number) => fmt(model, value, x);
  if (!pts.length) return { lead: `There is no ${label} for any ${dimLabel}.`, points: [] };
  const sorted = [...pts].sort((a, b) => b.x - a.x);
  const total = pts.reduce((t, p) => t + p.x, 0);
  const share = (x: number) => (opts.adds && total > 0 && x >= 0 ? ` (${pct(x / total)} of the total)` : '');
  const top = sorted[0], second = sorted[1], bottom = sorted[sorted.length - 1];
  if (pts.length === 1) return { lead: `${top.label} has ${label} of ${f(top.x)}.`, points: [] };
  const lead = opts.dir === 'asc'
    ? `${bottom.label} has the lowest ${label}, at ${f(bottom.x)}${share(bottom.x)}.`
    : `${top.label} has the highest ${label}, at ${f(top.x)}${share(top.x)}.`;
  const points: string[] = [];
  if (opts.dir !== 'asc' && second) points.push(`${second.label} is next at ${f(second.x)}, so the lead is ${f(top.x - second.x)}${second.x > 0 ? ` (${pct((top.x - second.x) / second.x)})` : ''}.`);
  if (opts.dir === 'asc') { const next = sorted[sorted.length - 2]; if (next) points.push(`The next lowest is ${next.label} at ${f(next.x)}; the highest is ${top.label} at ${f(top.x)}.`); }
  else points.push(`The lowest of the ${pts.length} is ${bottom.label} at ${f(bottom.x)}.`);
  const negatives = pts.filter(p => p.x < 0);
  if (negatives.length && opts.adds) points.push(`${negatives.length === 1 ? `${negatives[0].label} is` : `${negatives.length} of them are`} below zero${negatives.length > 1 ? `, worst ${[...negatives].sort((a, b) => a.x - b.x)[0].label}` : ''}.`);
  if (opts.adds && total > 0 && pts.length >= 5 && !negatives.length) {
    const k = Math.max(1, Math.round(pts.length * 0.2));
    const topShare = sorted.slice(0, k).reduce((t, p) => t + p.x, 0) / total;
    if (topShare >= 0.5) points.push(`It is concentrated: the top ${k} of ${pts.length} make up ${pct(topShare)} of the total.`);
    else if (pts.length >= 5) points.push(`It is fairly evenly spread: the top ${k} of ${pts.length} make up ${pct(topShare)}.`);
  }
  if (pts.length >= 6) {
    const m = mean(pts.map(p => p.x)), s = sd(pts.map(p => p.x));
    const far = sorted.filter(p => s && Math.abs(p.x - m) / s >= 2.5 && p !== top);
    if (far.length && far.length <= 3) points.push(`${list(far.map(p => p.label))} ${far.length > 1 ? 'stand' : 'stands'} well apart from the rest.`);
    if (!opts.adds) points.push(`The average across them is ${f(m)}.`);
  }
  return { lead, points };
}

/** A visual's question answered in words, from its own numbers. */
export interface ChartReading { title: string; lead: string; points: string[]; kind: 'trend' | 'ranking' | 'single' | 'scatter' | 'table' | 'other' }

export function readVisual(model: Model, v: Visual | Omit<Visual, 'id' | 'layout'>, res: QueryResult | null): ChartReading {
  const title = v.title || `${v.values.map(f => model.fieldLabel(f)).join(', ')}${v.category.length ? ` by ${v.category.map(c => model.fieldLabel(c)).join(', ')}` : ''}`;
  if (v.type === 'text') return { title, lead: 'A text box.', points: [], kind: 'other' };
  if (v.type === 'slicer') return { title, lead: `A slicer that filters the page by ${v.category[0] ? model.fieldLabel(v.category[0]) : 'a field'}${v.filters[0]?.values?.length ? `, set to ${v.filters[0].values.length} value${v.filters[0].values.length > 1 ? 's' : ''}` : ', showing everything'}.`, points: [], kind: 'other' };
  if (!res || res.error || !v.values.length) return { title, lead: res?.error ?? 'This visual has no numbers yet.', points: [], kind: 'other' };
  const value = v.values[0];
  const adds = addsUp(model, value);
  if (!v.category.length || v.type === 'card' || v.type === 'multiCard' || v.type === 'gauge') {
    const parts = v.values.map((f, i) => `${model.fieldLabel(f)} is ${fmt(model, f, res.totals[i] as number)}`);
    const extra = (v.secondary ?? []).map((f, i) => `${model.fieldLabel(f)} is ${fmt(model, f, res.totals[v.values.length + i] as number)}`);
    return { title, lead: cap(list([...parts, ...extra])) + '.', points: [], kind: 'single' };
  }
  if (v.type === 'scatter') {
    const xs = res.rows.map(r => num(r.values[0])), ys = res.rows.map(r => num(r.values[1]));
    const ok = xs.map((x, i) => [x, ys[i]]).filter(([a, b]) => isFinite(a) && isFinite(b));
    const r = pearson(ok.map(p => p[0]), ok.map(p => p[1]));
    const yl = v.secondary?.[0] ? model.fieldLabel(v.secondary[0]) : 'the second value';
    return { title, lead: `Across ${ok.length} ${model.fieldLabel(v.category[0]).toLowerCase()} values, ${model.fieldLabel(value)} and ${yl} show ${strength(r)} ${r >= 0 ? 'positive' : 'negative'} relationship (r = ${r.toFixed(2)}).`, points: [], kind: 'scatter' };
  }
  const isTime = !!v.category[0]?.dateLevel && v.category[0].dateLevel !== 'weekday' && v.category[0].dateLevel !== 'month';
  const step = v.category[0]?.dateLevel === 'year' ? 'year' : v.category[0]?.dateLevel === 'quarter' ? 'quarter' : v.category[0]?.dateLevel === 'day' ? 'day' : 'month';
  if (v.series && res.seriesKeys.length > 1) {
    // a split chart: who leads overall, and per series totals
    const per = res.seriesKeys.map(sk => ({ label: sk.label, x: res.rows.filter(r => r.series?.key === sk.key).reduce((t, r) => t + (num(r.values[0]) || 0), 0) })).sort((a, b) => b.x - a.x);
    const base = isTime ? describeTrend(model, value, mergeSeries(res), { periodWord: step, partialLast: partialLast(model, v.category[0], res) }) : describeRanking(model, value, mergeSeries(res), model.fieldLabel(v.category[0]).toLowerCase(), { adds });
    const sum = per.reduce((t, p) => t + p.x, 0);
    base.points.push(`Split by ${model.fieldLabel(v.series)}: ${list(per.slice(0, 4).map(p => `${p.label} ${adds && sum > 0 ? pct(p.x / sum) : fmt(model, value, p.x)}`))}${per.length > 4 ? ` and ${per.length - 4} more` : ''}.`);
    return { title, ...base, kind: isTime ? 'trend' : 'ranking' };
  }
  const pts = pointsOf(res);
  if (isTime) return { title, ...describeTrend(model, value, pts, { periodWord: step, partialLast: partialLast(model, v.category[0], res) }), kind: 'trend' };
  const r = describeRanking(model, value, pts, model.fieldLabel(v.category[0]).toLowerCase(), { adds });
  if (v.values.length > 1) {
    const other = v.values[1];
    const ps2 = pointsOf(res, 1);
    const topKey = [...pts].sort((a, b) => b.x - a.x)[0]?.key;
    const t2 = ps2.find(p => p.key === topKey);
    if (t2) r.points.push(`${t2.label} has ${model.fieldLabel(other)} of ${fmt(model, other, t2.x)}.`);
  }
  return { title, ...r, kind: v.type === 'table' || v.type === 'matrix' ? 'table' : 'ranking' };
}

/** Series summed per category, for describing a split chart as a whole. */
function mergeSeries(res: QueryResult): Point[] {
  const m = new Map<string, Point>();
  for (const r of res.rows) {
    const key = r.keys.map(k => k.key).join('\u0001');
    const p = m.get(key) ?? { label: r.keys.map(k => k.label).join(', '), key, x: 0 };
    p.x += num(r.values[0]) || 0;
    m.set(key, p);
  }
  return [...m.values()];
}

/** Does the value add up across rows (a total or a count), so shares make sense? */
export function addsUp(model: Model, f: FieldRef): boolean {
  if (f.measure) {
    const m = model.measure(f.measure);
    const simple = m ? model.simpleMeasure(m) : null;
    if (simple) return simple.agg === 'sum' || simple.agg === 'count';
    return !!m && /^\s*=?\s*(SUM|COUNT|COUNTROWS|COUNTA)\s*\(/i.test(m.formula);
  }
  return f.agg === 'sum' || f.agg === 'count' || f.agg === undefined;
}

/** True when the data stops part way through the last period shown (a month that is not over). */
export function partialLast(model: Model, dim: FieldRef | undefined, res: QueryResult): boolean {
  if (!dim?.dateLevel || !dim.table || !dim.column || !res.rows.length) return false;
  const c = model.column(dim.table, dim.column);
  if (!c) return false;
  // a statement's periods (FY2025, Jun-25) are whole periods, however their dates fall
  if (c.ds.table.readFrom) return false;
  // a big table: the last date of every row, not of the preview
  let hi = (c.ds.table.big ? bigColumnTotals(c.ds.table, dim.column)?.max : undefined) ?? -Infinity;
  if (!c.ds.table.big || !isFinite(hi)) for (const v of c.ds.cols[c.idx]) if (typeof v === 'number' && v > hi) hi = v;
  if (!isFinite(hi)) return false;
  const d = new Date(Date.UTC(1899, 11, 30) + hi * 86400000);
  const day = d.getUTCDate(), month = d.getUTCMonth();
  const lastKey = res.rows[res.rows.length - 1].keys[0]?.key ?? '';
  if (dim.dateLevel === 'yearMonth' && /^ym/.test(lastKey)) return day < 20;
  if (dim.dateLevel === 'quarter') return !(month % 3 === 2 && day >= 20);
  if (dim.dateLevel === 'year') return month < 10;
  return false;
}

export const filtersSaid = (model: Model, filters: VisualFilter[]) => filters.filter(f => f.values?.length).map(f => `${model.fieldLabel(f.field)} is ${list(f.values!.map(k => k.replace(/^[snb]/, '')), 'or')}`);
