// Auto Insights: scans the data model and writes plain-English findings —
// trend, latest-period change, spikes and dips, top contributors, 80/20
// concentration, fastest growing / declining segments and correlated measures.
// Each insight carries a ready-made visual so it can be added to a report.

import type { Workbook, Visual, VisualFilter, Value, FieldRef } from './types';
import type { Model } from './model';
import { runQuery, type QueryRow } from './query';
import { analyzeModel, type DimField, type ValueField } from './recommend';
import { formatValue } from './format';
import { BLANK_KEY } from './model';

export type InsightKind = 'trend' | 'change' | 'spike' | 'dip' | 'top' | 'concentration' | 'rising' | 'falling' | 'correlation' | 'quality';
export interface Insight {
  id: string;
  kind: InsightKind;
  title: string;          // short headline with the number
  detail: string;         // one sentence of context
  score: number;          // importance, 0–100
  tone: 'good' | 'bad' | 'neutral';
  visual?: Visual;
}

const num = (v: Value) => (typeof v === 'number' && isFinite(v) ? v : null);
const pct = (x: number) => `${x >= 0 ? '+' : ''}${(x * 100).toFixed(Math.abs(x) < 0.1 ? 1 : 0)}%`;
let n = 0;
const iid = () => `in${Date.now().toString(36)}${(n++).toString(36)}`;

function mkVisual(v: Omit<Visual, 'id' | 'filters' | 'layout' | 'format'> & { format?: Visual['format'] }): Visual {
  return { id: iid(), filters: [], layout: { x: 0, y: 0, w: 6, h: 8 }, ...v, format: { showLegend: true, ...(v.format ?? {}) } };
}

function linreg(ys: number[]) {
  const n = ys.length, xs = ys.map((_, i) => i);
  const mx = (n - 1) / 2, my = ys.reduce((a, b) => a + b, 0) / n;
  let sxy = 0, sxx = 0;
  for (let i = 0; i < n; i++) { sxy += (xs[i] - mx) * (ys[i] - my); sxx += (xs[i] - mx) ** 2; }
  const slope = sxx ? sxy / sxx : 0;
  let ssr = 0, sst = 0;
  for (let i = 0; i < n; i++) { const fit = my + slope * (i - mx); ssr += (ys[i] - fit) ** 2; sst += (ys[i] - my) ** 2; }
  return { slope, mean: my, r2: sst ? 1 - ssr / sst : 0 };
}

function pearson(a: number[], b: number[]) {
  const n = a.length; if (n < 5) return 0;
  const ma = a.reduce((x, y) => x + y, 0) / n, mb = b.reduce((x, y) => x + y, 0) / n;
  let s = 0, sa = 0, sb = 0;
  for (let i = 0; i < n; i++) { s += (a[i] - ma) * (b[i] - mb); sa += (a[i] - ma) ** 2; sb += (b[i] - mb) ** 2; }
  return sa && sb ? s / Math.sqrt(sa * sb) : 0;
}

/** Find insights in the data, optionally under report/page filters. */
export function findInsights(wb: Workbook, model: Model, filters: VisualFilter[] = [], limit = 12): Insight[] {
  const a = analyzeModel(wb, model);
  if (!a || !a.main) return [];
  const out: Insight[] = [];
  const V = a.main, fmtV = model.fieldFormat(V.ref) ?? '#,##0';
  const f = (x: number) => formatValue(x, fmtV).text;
  const name = V.label.replace(/^Total /, '');

  // ── time-based ──
  let monthRows: QueryRow[] = [];
  if (a.monthRef) {
    const res = runQuery(model, { category: [a.monthRef], values: [V.ref], filters });
    monthRows = res.rows.filter(r => r.keys[0] && r.keys[0].key !== BLANK_KEY && /^ym\d/.test(r.keys[0].key) && num(r.values[0]) !== null).sort((x, y) => (x.keys[0].sort as number) - (y.keys[0].sort as number));
  }
  // a month still in progress (data stops before the 25th) would look like a collapse — compare complete months only
  let partial: QueryRow | undefined;
  if (monthRows.length >= 3 && a.dateCol) {
    const ds = model.dataset(a.F.id);
    const idx = ds ? ds.headers.indexOf(a.dateCol.name) : -1;
    let max = -Infinity;
    if (ds && idx >= 0) for (const v of ds.cols[idx]) if (typeof v === 'number' && v > max) max = v;
    const day = isFinite(max) ? new Date(Date.UTC(1899, 11, 30) + Math.floor(max) * 86400000).getUTCDate() : 31;
    if (day < 25) partial = monthRows.pop();
  }
  const trendVisual = () => mkVisual({ type: 'line', title: `${V.label} by month`, category: [a.monthRef!], values: [V.ref], format: { trend: true } });
  if (monthRows.length >= 4) {
    const ys = monthRows.map(r => num(r.values[0])!);
    const { slope, mean, r2 } = linreg(ys);
    const monthly = mean ? slope / Math.abs(mean) : 0;
    if (Math.abs(monthly) > 0.003) {
      out.push({
        id: iid(), kind: 'trend', tone: monthly > 0 ? 'good' : 'bad',
        title: `${name} is ${monthly > 0 ? 'growing' : 'shrinking'} about ${pct(Math.abs(monthly)).replace('+', '')} a month`,
        detail: `Across ${monthRows.length} months the trend line ${monthly > 0 ? 'rises' : 'falls'} by roughly ${f(Math.abs(slope))} per month${r2 < 0.2 ? ', though months vary a lot around it' : ''}.`,
        score: 60 + Math.min(30, Math.abs(monthly) * 600) * (0.5 + r2 / 2), visual: trendVisual(),
      });
    }
    // latest month vs previous and vs same month last year
    const last = monthRows[monthRows.length - 1], prev = monthRows[monthRows.length - 2];
    const lv = num(last.values[0])!, pv = num(prev.values[0])!;
    const m = /^ym(\d+)-(\d+)$/.exec(last.keys[0].key);
    const ly = m ? monthRows.find(r => r.keys[0].key === `ym${+m[1] - 1}-${m[2]}`) : undefined;
    const lyv = ly ? num(ly.values[0]) : null;
    if (pv) {
      const ch = (lv - pv) / Math.abs(pv);
      out.push({
        id: iid(), kind: 'change', tone: ch >= 0 ? 'good' : 'bad',
        title: `${last.keys[0].label}: ${f(lv)} (${pct(ch)} vs ${prev.keys[0].label})`,
        detail: lyv ? `Compared with ${ly!.keys[0].label} it is ${pct((lv - lyv) / Math.abs(lyv))}.` : `The previous month was ${f(pv)}.`,
        score: 55 + Math.min(35, Math.abs(ch) * 100), visual: trendVisual(),
      });
    }
    // spikes and dips (robust z-score on month-over-month values)
    const sorted = [...ys].sort((x, y) => x - y), med = sorted[Math.floor(sorted.length / 2)];
    const mad = [...ys.map(y => Math.abs(y - med))].sort((x, y) => x - y)[Math.floor(ys.length / 2)] || 1;
    monthRows.forEach(r => {
      const y = num(r.values[0])!, z = (0.6745 * (y - med)) / mad;
      if (Math.abs(z) < 2.8) return;
      out.push({
        id: iid(), kind: z > 0 ? 'spike' : 'dip', tone: z > 0 ? 'good' : 'bad',
        title: `${z > 0 ? 'Spike' : 'Dip'} in ${r.keys[0].label}: ${f(y)}`,
        detail: `That is ${pct((y - med) / Math.abs(med || 1)).replace('+', '')} ${z > 0 ? 'above' : 'below'} a typical month (${f(med)}). Worth checking what happened.`,
        score: 50 + Math.min(30, Math.abs(z) * 4), visual: trendVisual(),
      });
    });
  }

  if (partial) {
    const pv = num(partial.values[0])!;
    out.push({ id: iid(), kind: 'change', tone: 'neutral', title: `${partial.keys[0].label} so far: ${f(pv)}`, detail: 'This month is still in progress, so comparisons use the complete months before it.', score: 35 });
  }

  // ── contributors and concentration ──
  const dimRows = (d: DimField, v: ValueField = V) => runQuery(model, { category: [d.ref], values: [v.ref], filters }).rows
    .filter(r => num(r.values[0]) !== null && r.keys[0]?.key !== BLANK_KEY).sort((x, y) => num(y.values[0])! - num(x.values[0])!);
  for (const d of a.small.slice(0, 3)) {
    const rows = dimRows(d);
    if (rows.length < 2) continue;
    const total = rows.reduce((s, r) => s + num(r.values[0])!, 0);
    if (!total) continue;
    const top = rows[0], share = num(top.values[0])! / total;
    out.push({
      id: iid(), kind: 'top', tone: 'neutral',
      title: `${top.keys[0].label} leads ${d.label} with ${(share * 100).toFixed(0)}% of ${name}`,
      detail: `${f(num(top.values[0])!)} out of ${f(total)}${rows[1] ? `; next is ${rows[1].keys[0].label} (${(num(rows[1].values[0])! / total * 100).toFixed(0)}%)` : ''}. ${rows[rows.length - 1].keys[0].label} is smallest.`,
      score: 40 + share * 40, visual: mkVisual({ type: 'bar', title: `${V.label} by ${d.label}`, category: [d.ref], values: [V.ref], sort: { by: 'value', dir: 'desc' }, format: { showLabels: true } }),
    });
  }
  for (const e of a.entities.slice(0, 1)) {
    const rows = dimRows(e);
    if (rows.length < 10) continue;
    const total = rows.reduce((s, r) => s + Math.max(0, num(r.values[0])!), 0);
    let acc = 0, k = 0;
    while (k < rows.length && acc < total * 0.8) acc += Math.max(0, num(rows[k++].values[0])!);
    const share = k / rows.length;
    out.push({
      id: iid(), kind: 'concentration', tone: share < 0.3 ? 'bad' : 'neutral',
      title: `${k} of ${rows.length} ${e.label} (${(share * 100).toFixed(0)}%) make 80% of ${name}`,
      detail: share < 0.3 ? `Results depend heavily on a few ${e.label} — losing one of the top ones would hurt. Top: ${rows.slice(0, 3).map(r => r.keys[0].label).join(', ')}.` : `${name} is spread fairly evenly across ${e.label}.`,
      score: 45 + (1 - share) * 40, visual: mkVisual({ type: 'bar', title: `Top 10 ${e.label} by ${V.label}`, category: [e.ref], values: [V.ref], sort: { by: 'value', dir: 'desc' }, topN: 10, format: { showLabels: true } }),
    });
  }

  // ── movers: last 3 months vs the 3 before, per segment ──
  if (a.monthRef && monthRows.length >= 6) {
    const recent = new Set(monthRows.slice(-3).map(r => r.keys[0].key)), before = new Set(monthRows.slice(-6, -3).map(r => r.keys[0].key));
    for (const d of [...a.small.slice(0, 2), ...a.entities.slice(0, 1)]) {
      const res = runQuery(model, { category: [d.ref], series: a.monthRef, values: [V.ref], filters });
      const by = new Map<string, { label: string; r: number; b: number }>();
      for (const row of res.rows) {
        const k = row.keys[0]?.key, s = row.series?.key ?? row.keys[1]?.key, v = num(row.values[0]);
        if (!k || !s || v === null || k === BLANK_KEY) continue;
        const e = by.get(k) ?? { label: row.keys[0].label, r: 0, b: 0 };
        if (recent.has(s)) e.r += v; else if (before.has(s)) e.b += v;
        by.set(k, e);
      }
      // ignore segments too small to matter (e.g. +10,000% from almost nothing)
      const all = [...by.values()], avgBase = all.reduce((s2, x) => s2 + x.b, 0) / Math.max(1, all.length);
      const moves = all.filter(x => x.b > 0 && x.b >= avgBase * 0.25).map(x => ({ ...x, ch: (x.r - x.b) / x.b })).sort((x, y) => y.ch - x.ch);
      if (moves.length < 2) continue;
      const up = moves[0], down = moves[moves.length - 1];
      const vis = mkVisual({ type: 'line', title: `${V.label} by month and ${d.label}`, category: [a.monthRef], series: d.ref, values: [V.ref] });
      if (down.r === 0) {
        out.push({ id: iid(), kind: 'falling', tone: 'bad', title: `${down.label} has stopped: no ${name} in the last 3 months`, detail: `It brought ${f(down.b)} in the 3 months before. Worth a follow-up.`, score: 78, visual: vis });
        moves.pop();
      }
      if (up.ch > 0.1) out.push({ id: iid(), kind: 'rising', tone: 'good', title: `${up.label} is the fastest-growing ${d.label}: ${pct(up.ch)}`, detail: `Last 3 months ${f(up.r)} vs ${f(up.b)} in the 3 months before.`, score: 50 + Math.min(30, up.ch * 40), visual: vis });
      if (down.r > 0 && down.ch < -0.1) out.push({ id: iid(), kind: 'falling', tone: 'bad', title: `${down.label} is declining: ${pct(down.ch)}`, detail: `Last 3 months ${f(down.r)} vs ${f(down.b)} in the 3 months before — the biggest drop among ${d.label}.`, score: 52 + Math.min(30, -down.ch * 40), visual: vis });
    }
  }

  // ── correlated measures across entities ──
  if (a.entities[0] && a.values.length >= 2) {
    const e = a.entities[0];
    for (const other of a.values.slice(1, 4)) {
      const res = runQuery(model, { category: [e.ref], values: [V.ref, other.ref], filters });
      const pairs = res.rows.map(r => [num(r.values[0]), num(r.values[1])]).filter((p): p is [number, number] => p[0] !== null && p[1] !== null);
      const r = pearson(pairs.map(p => p[0]), pairs.map(p => p[1]));
      if (Math.abs(r) < 0.7 || pairs.length < 8) continue;
      out.push({
        id: iid(), kind: 'correlation', tone: 'neutral',
        title: `${other.label} and ${V.label} move together (r = ${r.toFixed(2)})`,
        detail: `Across ${pairs.length} ${e.label}, ${r > 0 ? 'higher' : 'lower'} ${other.label} goes with higher ${V.label}.`,
        score: 35 + Math.abs(r) * 25, visual: mkVisual({ type: 'scatter', title: `${V.label} vs ${other.label} per ${e.label}`, category: [e.ref], values: [V.ref], secondary: [other.ref] }),
      });
      break;
    }
  }

  // ── data quality on the fact table ──
  const ds = model.dataset(a.F.id);
  if (ds) {
    const blanks = ds.headers.map((h, i) => ({ h, n: ds.cols[i].filter(v => v === null || v === '').length })).filter(x => x.n > 0).sort((x, y) => y.n - x.n);
    if (blanks[0] && blanks[0].n / ds.rowCount > 0.02) out.push({ id: iid(), kind: 'quality', tone: 'bad', title: `${blanks[0].n.toLocaleString()} rows have no ${blanks[0].h}`, detail: `${(blanks[0].n / ds.rowCount * 100).toFixed(1)}% of ${a.F.name} is missing ${blanks[0].h}${blanks[1] ? `; ${blanks[1].h} is also missing in ${blanks[1].n.toLocaleString()} rows` : ''}. Open Data Doctor to review.`, score: 30 + Math.min(30, blanks[0].n / ds.rowCount * 100) });
  }

  return out.sort((x, y) => y.score - x.score).slice(0, limit);
}

/** A short written summary (the "smart narrative") from the top insights. */
export function narrative(wb: Workbook, model: Model, filters: VisualFilter[] = []): string[] {
  const a = analyzeModel(wb, model);
  if (!a || !a.main) return [];
  const total = model.fieldValue(a.main.ref, filters);
  const fmt = model.fieldFormat(a.main.ref) ?? '#,##0';
  const lines = [`${a.main.label} is ${typeof total === 'number' ? formatValue(total, fmt).text : '—'}${filters.length ? ' for the current selection' : ''}.`];
  for (const i of findInsights(wb, model, filters, 5)) if (i.kind !== 'quality') lines.push(`${i.title}. ${i.detail}`);
  return lines;
}

export function refLabel(model: Model, f: FieldRef) { return model.fieldLabel(f); }
