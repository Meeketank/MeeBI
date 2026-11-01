// Findings for a table of series over time (one row per period, many numbers),
// worked out from the values alone: how far each series moved and how fast,
// which swing the most, the biggest single moves, the series that move
// together or against each other, the deepest fall from a peak, and where a
// series shifted to a new level. Nothing here looks at headings: the same
// reading is given to exchange rates, sensor readings, prices or KPIs.

import type { FieldRef, Visual } from './types';
import { periodLabel, type TableProfile, type ColumnProfile } from './understand';
import { seriesLevel } from './recommend';
import { levelShift, pearson } from './anomaly';

export interface SeriesFinding {
  kind: 'rising' | 'falling' | 'change' | 'spike' | 'dip' | 'correlation' | 'trend';
  title: string;
  detail: string;
  score: number;
  tone: 'good' | 'bad' | 'neutral';
  visual?: Omit<Visual, 'id'>;
}

const pct = (x: number) => `${x >= 0 ? '+' : ''}${(x * 100).toFixed(Math.abs(x) < 0.1 ? 1 : 0)}%`;
const fmt = (x: number) => (Math.abs(x) >= 1000 ? Math.round(x).toLocaleString('en-US') : Math.abs(x) >= 10 ? x.toFixed(1) : x.toFixed(2));

/** One series with its dates, blanks dropped. */
interface Series { c: ColumnProfile; name: string; d: number[]; y: number[] }

/** Period-to-period changes: percent when the series stays above zero, else plain differences. */
function changes(s: Series): { r: number[]; relative: boolean } {
  const relative = s.y.every(v => v > 0);
  const r: number[] = [];
  for (let i = 1; i < s.y.length; i++) r.push(relative ? s.y[i] / s.y[i - 1] - 1 : s.y[i] - s.y[i - 1]);
  return { r, relative };
}
const sd = (xs: number[]) => { if (xs.length < 2) return 0; const m = xs.reduce((a, b) => a + b, 0) / xs.length; return Math.sqrt(xs.reduce((a, b) => a + (b - m) ** 2, 0) / (xs.length - 1)); };

/** At most `max` points: long runs of days are read as the average of each stretch. */
function thin(s: Series, max = 400): Series {
  if (s.y.length <= max) return s;
  const k = Math.ceil(s.y.length / max), d: number[] = [], y: number[] = [];
  for (let i = 0; i < s.y.length; i += k) { const ys = s.y.slice(i, i + k); d.push(s.d[i]); y.push(ys.reduce((a, b) => a + b, 0) / ys.length); }
  return { ...s, d, y };
}

export function seriesFindings(P: TableProfile): SeriesFinding[] {
  const t = P.timeSeries;
  if (!t) return [];
  const label = (d: number) => periodLabel(d, t.grain);
  const per = t.grain;
  const perYear = { hour: 8760, day: 252, week: 52, month: 12, quarter: 4, year: 1 }[per];
  const tid = P.table.id;
  const when: FieldRef = { table: tid, column: t.date.name, dateLevel: seriesLevel(P) };
  const line = (cs: ColumnProfile[], title: string): Omit<Visual, 'id'> => ({ type: 'line', title, category: [when], values: cs.map(c => ({ table: tid, column: c.name, agg: c.agg ?? 'avg', label: c.name.trim() })), filters: [], layout: { x: 0, y: 0, w: 6, h: 8 }, format: { showLegend: true, trend: cs.length === 1 } });

  const all: Series[] = [];
  for (const c of t.series) {
    const ys = t.values.get(c.name) ?? [];
    const d: number[] = [], y: number[] = [];
    ys.forEach((v, i) => { if (v !== null) { d.push(t.dates[i]); y.push(v); } });
    if (y.length >= 6) all.push({ c, name: c.name.trim(), d, y });
  }
  if (!all.length) return [];
  const out: SeriesFinding[] = [];

  // ── how far each one moved, first to last ──
  const moves = all.map(s => {
    const a = s.y[0], b = s.y[s.y.length - 1];
    const years = (s.d[s.d.length - 1] - s.d[0]) / 365.25;
    const ch = a ? (b - a) / Math.abs(a) : 0;
    const yearly = a > 0 && b > 0 && years >= 2 ? Math.pow(b / a, 1 / years) - 1 : null;
    return { s, a, b, ch, yearly, years };
  });
  const up = moves.filter(m => m.ch > 0).length;
  if (moves.length >= 2) {
    out.push({ kind: 'trend', tone: 'neutral', score: 72, title: `${up} of ${moves.length} series ended higher than they started`, detail: `From ${label(Math.min(...all.map(s => s.d[0])))} to ${label(Math.max(...all.map(s => s.d[s.d.length - 1])))}. ${moves.length - up ? `${moves.filter(m => m.ch <= 0).map(m => m.s.name).slice(0, 5).join(', ')} ended lower.` : 'None ended lower.'}` });
  }
  const byCh = [...moves].sort((x, y) => y.ch - x.ch);
  const best = byCh[0], worst = byCh[byCh.length - 1];
  const moveText = (m: typeof best) => `${m.s.name} went from ${fmt(m.a)} (${label(m.s.d[0])}) to ${fmt(m.b)} (${label(m.s.d[m.s.d.length - 1])})${m.yearly !== null ? `, about ${pct(m.yearly)} a year over ${m.years.toFixed(0)} years` : ''}.`;
  if (best && best.ch > 0) out.push({ kind: 'rising', tone: 'good', score: 80, title: `${best.s.name} rose the most: ${pct(best.ch)}`, detail: moveText(best), visual: line([best.s.c], `${best.s.name} by ${per}`) });
  if (worst && worst !== best && worst.ch < 0) out.push({ kind: 'falling', tone: 'bad', score: 79, title: `${worst.s.name} fell the most: ${pct(worst.ch)}`, detail: moveText(worst), visual: line([worst.s.c], `${worst.s.name} by ${per}`) });

  // ── which ones swing the most (the spread of their period-to-period changes) ──
  const vol = all.map(s => { const { r, relative } = changes(s); return { s, r, relative, v: sd(r) }; }).filter(x => x.r.length >= 5 && x.relative);
  if (vol.length >= 2) {
    const sorted = [...vol].sort((a, b) => b.v - a.v);
    const hi = sorted[0], lo = sorted[sorted.length - 1];
    out.push({ kind: 'change', tone: 'neutral', score: 74, title: `${hi.s.name} swings the most, ${lo.s.name} the least`, detail: `A typical ${per}-to-${per} move is ${(hi.v * 100).toFixed(1)}% for ${hi.s.name} (about ${(hi.v * Math.sqrt(perYear) * 100).toFixed(0)}% a year) against ${(lo.v * 100).toFixed(1)}% for ${lo.s.name}.`, visual: line([hi.s.c], `${hi.s.name} by ${per}`) });
  }

  // ── the biggest single moves ──
  let big: { s: Series; i: number; r: number; z: number } | null = null;
  for (const x of vol) {
    const m = x.r.reduce((a, b) => a + b, 0) / x.r.length;
    x.r.forEach((r, i) => { const z = x.v ? Math.abs(r - m) / x.v : 0; if (!big || z > big.z) big = { s: x.s, i, r, z }; });
  }
  const b0 = big as { s: Series; i: number; r: number; z: number } | null;
  if (b0 && b0.z >= 3) out.push({ kind: b0.r >= 0 ? 'spike' : 'dip', tone: b0.r >= 0 ? 'good' : 'bad', score: 76, title: `Biggest single move: ${b0.s.name} ${pct(b0.r)} in ${label(b0.s.d[b0.i + 1])}`, detail: `That is ${b0.z.toFixed(1)} times its usual ${per}-to-${per} move (${fmt(b0.s.y[b0.i])} to ${fmt(b0.s.y[b0.i + 1])}).`, visual: line([b0.s.c], `${b0.s.name} by ${per}`) });

  // ── deepest fall from a peak ──
  let dd: { s: Series; peak: number; low: number; pi: number; li: number; fall: number } | null = null;
  for (const s of all.filter(s => s.y.every(v => v > 0))) {
    let pi = 0;
    for (let i = 1; i < s.y.length; i++) {
      if (s.y[i] > s.y[pi]) pi = i;
      const fall = (s.y[i] - s.y[pi]) / s.y[pi];
      if (!dd || fall < dd.fall) dd = { s, peak: s.y[pi], low: s.y[i], pi, li: i, fall };
    }
  }
  const d0 = dd as { s: Series; peak: number; low: number; pi: number; li: number; fall: number } | null;
  if (d0 && d0.fall <= -0.15) out.push({ kind: 'falling', tone: 'bad', score: 73, title: `Deepest fall: ${d0.s.name} ${pct(d0.fall)} from its peak`, detail: `From ${fmt(d0.peak)} in ${label(d0.s.d[d0.pi])} down to ${fmt(d0.low)} in ${label(d0.s.d[d0.li])}.`, visual: line([d0.s.c], `${d0.s.name} by ${per}`) });

  // ── series that move together (their changes, not their levels: two things that both grow look related when they are not) ──
  if (vol.length >= 2) {
    const pairs: { a: Series; b: Series; r: number }[] = [];
    for (let i = 0; i < vol.length; i++) for (let j = i + 1; j < vol.length; j++) {
      // line the changes up by date
      const A = new Map(vol[i].s.d.slice(1).map((d, k) => [d, vol[i].r[k]]));
      const xa: number[] = [], xb: number[] = [];
      vol[j].s.d.slice(1).forEach((d, k) => { const v = A.get(d); if (v !== undefined) { xa.push(v); xb.push(vol[j].r[k]); } });
      if (xa.length >= 8) pairs.push({ a: vol[i].s, b: vol[j].s, r: pearson(xa, xb) });
    }
    const pos = [...pairs].sort((x, y) => y.r - x.r)[0], neg = [...pairs].sort((x, y) => x.r - y.r)[0];
    if (pos && pos.r >= 0.5) out.push({ kind: 'correlation', tone: 'neutral', score: 75, title: `${pos.a.name} and ${pos.b.name} move together (r = ${pos.r.toFixed(2)})`, detail: `When one rises in a ${per}, the other usually does too. ${pairs.filter(p => p.r >= 0.5).length > 1 ? `${pairs.filter(p => p.r >= 0.5).length} pairs move together this closely.` : ''}`.trim(), visual: line([pos.a.c, pos.b.c], `${pos.a.name} and ${pos.b.name} by ${per}`) });
    if (neg && neg.r <= -0.3) out.push({ kind: 'correlation', tone: 'neutral', score: 71, title: `${neg.a.name} and ${neg.b.name} move against each other (r = ${neg.r.toFixed(2)})`, detail: `When one rises in a ${per}, the other usually falls.`, visual: line([neg.a.c, neg.b.c], `${neg.a.name} and ${neg.b.name} by ${per}`) });
  }

  // ── a shift to a new level ──
  let shift: { s: Series; at: number; before: number; after: number; rel: number } | null = null;
  for (const s0 of all) {
    const s = thin(s0);
    const ls = levelShift(s.y);
    if (!ls) continue;
    const rel = Math.abs(ls.after - ls.before) / (Math.abs(ls.before) || 1);
    if (!shift || rel > shift.rel) shift = { s, ...ls, rel };
  }
  const s0 = shift as { s: Series; at: number; before: number; after: number; rel: number } | null;
  if (s0) out.push({ kind: 'change', tone: 'neutral', score: 70, title: `${s0.s.name} moved to a new level around ${label(s0.s.d[s0.at])}`, detail: `It typically sat near ${fmt(s0.before)} before and near ${fmt(s0.after)} after (${pct((s0.after - s0.before) / (Math.abs(s0.before) || 1))}).`, visual: line([s0.s.c], `${s0.s.name} by ${per}`) });

  return out;
}
