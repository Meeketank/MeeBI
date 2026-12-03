// Auto Insights: reads the data the way an analyst would (see understand.ts)
// and writes plain-English findings that matter: what the data is about, how
// things spread across ordered groups (e.g. aging buckets), where an average
// is worst, what share is flagged (critical, billable…), what is overdue,
// unusual records, the most common items in list columns, trends, spikes,
// movers, concentration and correlated numbers. Each insight carries a
// ready-made visual so it can be added to a report.

import { flowFindings } from './moneyFlows';
import type { Workbook, Visual, VisualFilter, Value, FieldRef } from './types';
import type { Model } from './model';
import { runQuery, type QueryRow } from './query';
import { analyzeModel, type DimField, type ModelAnalysis } from './recommend';
import { formatValue } from './format';
import { BLANK_KEY } from './model';
import { splitMulti, asOfSerial, type ColumnProfile } from './understand';
import { askBig, bigColumnTotals } from './bigStats';
import { seriesFindings } from './seriesInsights';
import { summarizeRanking, listNames, countWord, rankingProblems, type RankItem } from './ranking';

export type InsightKind = 'summary' | 'trend' | 'change' | 'spike' | 'dip' | 'top' | 'concentration' | 'rising' | 'falling' | 'correlation' | 'quality'
  | 'bucket' | 'average' | 'share' | 'overdue' | 'outlier' | 'list';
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
const share = (x: number) => `${(x * 100).toFixed(x < 0.1 && x > 0 ? 1 : 0)}%`;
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

const today = () => Math.floor((Date.now() - Date.UTC(1899, 11, 30)) / 86400000);

/**
 * The date a file describes. A report exported a while ago (its latest date is more than a month old)
 * is read as of that latest date, so "overdue" means overdue when it was made, not today.
 */
export function asOfDate(a: ModelAnalysis, now = today()): number { return asOfSerial(a.profile, now); }
const MONTHS = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
const dateText = (serial: number) => { const d = new Date(Date.UTC(1899, 11, 30) + serial * 86400000); return `${String(d.getUTCDate()).padStart(2, '0')} ${MONTHS[d.getUTCMonth()]} ${d.getUTCFullYear()}`; };
/** "Client Name" → "clients", "Recruiter Name" → "recruiters" */
export function entityNoun(label: string): string {
  const w = label.replace(/\s*\([^)]*\)\s*$/, '').replace(/\b(name|names|value|values|title)\b/gi, '').replace(/[_-]+/g, ' ').replace(/\s+/g, ' ').trim().toLowerCase();
  if (!w || w.length > 24) return `${label} values`;
  return w.endsWith('s') ? w : w.replace(/([^aeiou])y$/, '$1ie') + 's';
}

/** Find insights in the data, optionally under report/page filters. */
export function findInsights(wb: Workbook, model: Model, filters: VisualFilter[] = [], limit = 12, now = today(), tableId?: string): Insight[] {
  const a = analyzeModel(wb, model, tableId);
  if (!a) return [];
  const out: Insight[] = [];
  const safe = (fn: () => void) => { try { fn(); } catch { /* one finding failing must not hide the others */ } };
  safe(() => summaryInsight(a, model, filters, out));
  safe(() => dueInsights(a, model, filters, out, asOfDate(a, now)));
  safe(() => bucketInsights(a, model, filters, out));
  safe(() => averageInsights(a, model, filters, out));
  safe(() => shareInsights(a, model, filters, out));
  safe(() => outlierInsights(a, model, filters, out));
  safe(() => listInsights(a, model, filters, out));
  if (a.main && !(a.profile.timeSeries && !filters.length)) {
    safe(() => timeInsights(a, model, filters, out));
    safe(() => contributorInsights(a, model, filters, out));
    safe(() => moverInsights(a, model, filters, out));
    safe(() => correlationInsights(a, model, filters, out));
  }
  // series over time: read from the values of every series, whatever they are called
  if (a.profile.timeSeries && !filters.length) safe(() => { for (const f of seriesFindings(a.profile)) out.push({ id: iid(), kind: f.kind, title: f.title, detail: f.detail, score: f.score, tone: f.tone, ...(f.visual ? { visual: { id: iid(), ...f.visual } } : {}) }); });
  // only numbers, nothing to split by: which ones move together
  if (!a.profile.timeSeries && !a.dateCol && !a.dims.length && !a.entities.length) safe(() => numberInsights(a, model, out));
  // what could not be settled from the values: asked, not guessed silently
  for (const d of a.profile.doubts) out.push({ id: iid(), kind: 'quality', tone: 'neutral', score: 30, title: 'Check this', detail: d });
  safe(() => qualityInsights(a, model, out));
  // keep the strongest few of each kind so one kind can't crowd out the rest
  const sorted = out.sort((x, y) => y.score - x.score);
  const perKind = new Map<InsightKind, number>();
  const picked: Insight[] = [];
  for (const i of sorted) {
    const k = perKind.get(i.kind) ?? 0;
    if (k >= (i.kind === 'share' ? 3 : 2)) continue;
    perKind.set(i.kind, k + 1);
    picked.push(i);
  }
  return picked.slice(0, limit);
}

// ── helpers ──────────────────────────────────────────────────────────────

const fmtNum = (model: Model, f: FieldRef, x: number) => {
  const fm = model.fieldFormat(f);
  if (fm) return formatValue(x, fm).text;
  return Math.abs(x) >= 100 || Number.isInteger(x) ? Math.round(x).toLocaleString('en-US') : x.toFixed(1);
};
const groupRows = (model: Model, d: DimField | FieldRef, v: FieldRef, filters: VisualFilter[], maxGroups?: number): QueryRow[] =>
  runQuery(model, { category: ['ref' in d ? d.ref : d], values: [v], filters, ...(maxGroups ? { maxGroups } : {}) }).rows
    .filter(r => num(r.values[0]) !== null && r.keys[0]?.key !== BLANK_KEY);
/** On a big table names can run to millions: every group is read, not the first 5,000. */
const allGroups = (a: ModelAnalysis) => (a.F.big ? 200_000 : undefined);
const countOf = (a: ModelAnalysis, model: Model, filters: VisualFilter[]) => num(model.fieldValue(a.count.ref, filters)) ?? 0;
const many = (a: ModelAnalysis, k = 2) => (k === 1 ? a.profile.subject.one : a.profile.subject.many);
const noun = (a: ModelAnalysis, k: number) => `${k.toLocaleString('en-US')} ${k === 1 ? many(a, 1) : many(a)}`;
const plainName = (s: string) => s.replace(/\s*\([^)]*\)\s*$/, '').trim();
const cap = (s: string) => s.charAt(0).toUpperCase() + s.slice(1);
const unitOf = (label: string, p?: ColumnProfile) => (p?.kind === 'duration' ? (/^(average\s+)?age(\s*\(.*\))?$/i.test(label.trim()) ? ' years' : /hour|hrs/i.test(label) ? ' hours' : /minute|mins/i.test(label) ? ' minutes' : /aging|ageing|day|tat|elapsed|remaining|age\b/i.test(label) ? ' days' : '') : '');

function maskOf(model: Model, a: ModelAnalysis, filters: VisualFilter[]) {
  return filters.length ? model.masksFor(filters).get(a.F.id) : undefined;
}

// ── what the data is ─────────────────────────────────────────────────────

function summaryInsight(a: ModelAnalysis, model: Model, filters: VisualFilter[], out: Insight[]) {
  const total = countOf(a, model, filters);
  if (!total) return;
  const bits: string[] = [];
  const e = a.entities.find(x => x.profile?.role === 'entity' && x.distinct < total && entityNoun(x.label) !== a.profile.subject.many);
  if (e) {
    const k = groupRows(model, e, a.count.ref, filters, allGroups(a)).length;
    if (k > 1) bits.push(`across ${k.toLocaleString('en-US')} ${entityNoun(e.label)}`);
  }
  // series over time: what is tracked and over how long, not a total of readings
  const ts = a.profile.timeSeries;
  if (ts && !filters.length) {
    const first = ts.dates[0], last = ts.dates[ts.dates.length - 1];
    const yrs = (last - first) / 365.25;
    out.push({ id: iid(), kind: 'summary', tone: 'neutral', score: 96, title: `${ts.series.length} series over ${noun(a, total)}${yrs >= 1 ? ` (${yrs.toFixed(yrs >= 10 ? 0 : 1)} years)` : ''}`, detail: a.profile.story });
    return;
  }
  const money = a.values.find(v => v.profile?.kind === 'money');
  if (money) { const t = num(model.fieldValue(money.ref, filters)); if (t !== null) bits.push(`${money.label} ${fmtNum(model, money.ref, t)}`); }
  const avg = a.averages[0];
  if (avg) { const t = num(model.fieldValue(avg.ref, filters)); if (t !== null) bits.push(`average ${avg.label.replace(/^Average /, '')} ${fmtNum(model, avg.ref, t)}${unitOf(avg.label, avg.profile)}`); }
  out.push({
    id: iid(), kind: 'summary', tone: 'neutral', score: 96,
    title: `${noun(a, total)}${bits.length ? ', ' + bits.join(', ') : ''}`,
    detail: a.profile.story,
  });
}

// ── overdue: target dates in the past ────────────────────────────────────

function dueInsights(a: ModelAnalysis, model: Model, filters: VisualFilter[], out: Insight[], now: number) {
  const ds = model.dataset(a.F.id);
  if (!ds) return;
  const mask = maskOf(model, a, filters);
  for (const d of a.profile.dueDates.filter(x => x.fillRate >= 0.5).slice(0, 2)) {
    let past = 0, soon = 0, filled = 0, oldest = Infinity;
    // a big table: counted over every row in DuckDB
    const big = askBig(model, a.F, { kind: 'due', column: d.name, now, filters });
    if (big) { past = big.past; soon = big.soon; filled = big.filled; oldest = big.oldest ?? Infinity; }
    else {
      const col = ds.cols[d.index];
      for (let i = 0; i < col.length; i++) {
        if (mask && !mask[i]) continue;
        const v = col[i];
        if (typeof v !== 'number') continue;
        filled++;
        if (v < now) { past++; if (v < oldest) oldest = v; } else if (v <= now + 30) soon++;
      }
    }
    if (!filled) continue;
    const name = plainName(d.name);
    const visual = mkVisual({ type: 'column', title: `${a.count.label} by ${name} (month)`, category: [{ table: a.F.id, column: d.name, dateLevel: 'yearMonth' }], values: [a.count.ref], format: { showLabels: true } });
    const asOf = now < today() - 1 ? ` Counted as of ${dateText(now)}, the latest date in the data.` : '';
    if (past) out.push({
      id: iid(), kind: 'overdue', tone: 'bad', score: 70 + Math.min(25, (past / filled) * 40),
      title: `${noun(a, past)} (${share(past / filled)}) are past their ${name}`,
      detail: `The furthest behind is ${Math.round(now - oldest)} days past.${soon ? ` Another ${soon.toLocaleString('en-US')} fall due within 30 days.` : ''}${asOf}`,
      visual,
    });
    else if (soon) out.push({ id: iid(), kind: 'overdue', tone: 'neutral', score: 60, title: `${noun(a, soon)} reach their ${name} within 30 days`, detail: `None are past it yet.${asOf}`, visual });
  }
}

// ── ordered buckets ──────────────────────────────────────────────────────

function bucketInsights(a: ModelAnalysis, model: Model, filters: VisualFilter[], out: Insight[]) {
  for (const b of a.buckets.slice(0, 2)) {
    const order = b.profile?.bucketOrder ?? [];
    const rows = groupRows(model, b, a.count.ref, filters);
    const total = rows.reduce((s, r) => s + num(r.values[0])!, 0);
    if (!total || rows.length < 2) continue;
    const byLabel = new Map(rows.map(r => [r.keys[0].label.toLowerCase(), num(r.values[0])!]));
    const ordered = order.map(l => ({ label: l, n: byLabel.get(l.toLowerCase()) ?? 0 })).filter(x => x.n > 0);
    if (ordered.length < 2) continue;
    const last = ordered[ordered.length - 1];
    const biggest = [...ordered].sort((x, y) => y.n - x.n)[0];
    const upper = ordered.slice(Math.ceil(ordered.length / 2));
    const upperN = upper.reduce((s, x) => s + x.n, 0);
    const visual = mkVisual({ type: 'column', title: `${a.count.label} by ${b.label}`, category: [b.ref], values: [a.count.ref], sort: { by: 'category', dir: 'asc' }, format: { showLabels: true } });
    const risky = /ag(e|ing)|day|old|overdue|delay|late|wait|pending/i.test(b.label);
    out.push({
      id: iid(), kind: 'bucket', tone: risky && last.n / total >= 0.2 ? 'bad' : 'neutral', score: 72 + Math.min(20, (last.n / total) * 40),
      title: `${share(last.n / total)} of ${many(a)} are in "${last.label}" (${last.n.toLocaleString('en-US')})`,
      detail: `${biggest !== last ? `The largest group is "${biggest.label}" (${biggest.n.toLocaleString('en-US')}). ` : ''}${upper.length > 1 ? `The upper ${upper.length} groups (${upper[0].label} and above) hold ${share(upperN / total)}. ` : ''}In order: ${ordered.map(x => `${x.label} ${x.n}`).join(' · ')}.`,
      visual,
    });
  }
}

// ── averages: where is the average highest / lowest ──────────────────────

function averageInsights(a: ModelAnalysis, model: Model, filters: VisualFilter[], out: Insight[]) {
  const total = countOf(a, model, filters);
  if (total < 6) return;
  const minGroup = Math.max(3, Math.round(total * 0.04));
  for (const v of a.averages.slice(0, 2)) {
    const overall = num(model.fieldValue(v.ref, filters));
    if (overall === null || overall === 0) continue;
    const unit = unitOf(v.label, v.profile);
    const f = (x: number) => fmtNum(model, v.ref, x) + unit;
    const dims = [...a.small.filter(d => d.profile?.role === 'category').slice(0, 3), ...a.small.filter(d => d.profile?.role === 'flag').slice(0, 2)];
    for (const d of dims) {
      const res = runQuery(model, { category: [d.ref], values: [v.ref, a.count.ref], filters }).rows
        .filter(r => r.keys[0]?.key !== BLANK_KEY && num(r.values[0]) !== null && (num(r.values[1]) ?? 0) >= minGroup)
        .sort((x, y) => num(y.values[0])! - num(x.values[0])!);
      if (res.length < 2) continue;
      const hi = res[0], lo = res[res.length - 1];
      const hv = num(hi.values[0])!, lv = num(lo.values[0])!;
      const gap = (hv - overall) / Math.abs(overall);
      if (Math.abs(gap) < 0.12 && (hv - lv) / Math.abs(overall) < 0.25) continue;
      const isDuration = v.profile?.kind === 'duration';
      const visual = mkVisual({ type: 'bar', title: `${v.label} by ${d.label}`, category: [d.ref], values: [v.ref], sort: { by: 'value', dir: 'desc' }, format: { showLabels: true } });
      const flag = d.profile?.role === 'flag';
      const hl = hi.keys[0].label;
      const who = flag ? (/^(yes|no|y|n|true|false)$/i.test(hl) ? `${cap(many(a))} ${/^(yes|y|true)$/i.test(hl) ? 'marked' : 'not marked'} ${d.label}` : `${hl} ${many(a)}`) : `${d.label} "${hl}"`;
      out.push({
        id: iid(), kind: 'average', tone: isDuration ? 'bad' : 'neutral', score: 58 + Math.min(32, Math.abs(gap) * 45) + (isDuration ? 4 : 0),
        title: isDuration ? `${who} take${flag ? '' : 's'} longest: ${v.label} ${f(hv)} vs ${f(overall)} overall` : `${who} ${flag ? 'have' : 'has'} the highest ${v.label.replace(/^Average /, '')}: ${f(hv)} vs ${f(overall)} overall`,
        detail: `Lowest is ${lo.keys[0].label} at ${f(lv)}. Based on ${num(hi.values[1])} and ${num(lo.values[1])} ${many(a)}; groups with fewer than ${minGroup} are left out.`,
        visual,
      });
    }
  }
}

// ── shares: yes/no flags and 0/1 markers ─────────────────────────────────

function shareInsights(a: ModelAnalysis, model: Model, filters: VisualFilter[], out: Insight[]) {
  const total = countOf(a, model, filters);
  if (!total) return;
  for (const f of a.profile.flags.slice(0, 4)) {
    const d = a.small.find(x => x.profile === f);
    if (!d) continue;
    const rows = groupRows(model, d, a.count.ref, filters);
    const hit = rows.find(r => r.keys[0].label.toLowerCase() === (f.flagValue ?? '').toLowerCase());
    const k = hit ? num(hit.values[0])! : 0;
    const s = k / total;
    const yesNo = /^(yes|y|true)$/i.test(f.flagValue ?? '');
    const what = yesNo ? `marked ${f.name.trim()}` : `${f.flagValue}`;
    // the share inside each main category, to find where it is unusually high
    let detail = `${k.toLocaleString('en-US')} of ${total.toLocaleString('en-US')} ${many(a)}.`;
    const cat = a.small.find(x => x.profile?.role === 'category');
    if (cat) {
      const res = runQuery(model, { category: [cat.ref], series: d.ref, values: [a.count.ref], filters }).rows;
      const by = new Map<string, { label: string; hit: number; all: number }>();
      for (const r of res) {
        const key = r.keys[0]?.key; if (!key || key === BLANK_KEY) continue;
        const e = by.get(key) ?? { label: r.keys[0].label, hit: 0, all: 0 };
        const c = num(r.values[0]) ?? 0;
        e.all += c;
        if ((r.series ?? r.keys[1])?.label.toLowerCase() === (f.flagValue ?? '').toLowerCase()) e.hit += c;
        by.set(key, e);
      }
      const ranked = [...by.values()].filter(e => e.all >= Math.max(3, total * 0.04)).map(e => ({ ...e, s: e.hit / e.all })).sort((x, y) => y.s - x.s);
      if (ranked.length >= 2 && ranked[0].s - s > 0.1) detail += ` Highest in ${cat.label} "${ranked[0].label}" (${share(ranked[0].s)}), lowest in "${ranked[ranked.length - 1].label}" (${share(ranked[ranked.length - 1].s)}).`;
    }
    out.push({
      id: iid(), kind: 'share', tone: 'neutral', score: 50 + Math.abs(s - 0.5) * 30 + (/critical|urgent|high|overdue|risk/i.test(f.flagValue ?? '') ? 12 : 0),
      title: `${share(s)} of ${many(a)} are ${what}`,
      detail,
      visual: mkVisual({ type: 'donut', title: `${a.count.label} by ${d.label}`, category: [d.ref], values: [a.count.ref], format: { showLabels: true } }),
    });
  }
  for (const b of a.profile.sums.filter(c => c.binary).slice(0, 2)) {
    const ref: FieldRef = { table: a.F.id, column: b.name, agg: 'sum' };
    const k = num(model.fieldValue(ref, filters)) ?? 0;
    const s = k / total;
    out.push({
      id: iid(), kind: 'share', tone: s < 0.2 ? 'bad' : 'neutral', score: 62 + Math.abs(s - 0.5) * 20,
      title: `${s < 0.2 ? 'Only ' : ''}${k.toLocaleString('en-US')} of ${noun(a, total)} (${share(s)}) are marked ${b.name.trim()}`,
      detail: `${b.name.trim()} is a 0/1 column, so its total is a count and its average (${share(s)}) is the rate.`,
      visual: a.small[0] ? mkVisual({ type: 'bar', title: `${b.name.trim()} by ${a.small[0].label}`, category: [a.small[0].ref], values: [ref], sort: { by: 'value', dir: 'desc' }, format: { showLabels: true } }) : undefined,
    });
  }
}

// ── unusual records ──────────────────────────────────────────────────────

function outlierInsights(a: ModelAnalysis, model: Model, filters: VisualFilter[], out: Insight[]) {
  const ds = model.dataset(a.F.id);
  if (!ds) return;
  const mask = maskOf(model, a, filters);
  const label = a.profile.idCol ?? a.profile.entities[0];
  const ctx = a.entities[0]?.profile ?? a.profile.categories[0];
  for (const v of [...a.averages.slice(0, 1), ...a.values.filter(x => x.profile?.kind === 'money').slice(0, 1)]) {
    const p = v.profile; if (!p) continue;
    const f = (x: number) => fmtNum(model, { table: a.F.id, column: p.name }, x);
    const others = ctx !== label ? ctx : undefined;
    // a big table: the median and the far values over every row, from DuckDB
    const big = askBig(model, a.F, { kind: 'robust', column: p.name, labels: [label?.name, others?.name].filter((x): x is string => !!x), filters, high: true, spread: 'range' });
    if (big) {
      if (big.n < 12 || !big.far || big.far > big.n * 0.1) continue;
      const top = big.top[0];
      const text = (x: Value | undefined) => (x === null || x === undefined ? '' : String(x));
      const who = [label ? `${label.name.trim()} ${text(top.labels[0])}` : '', others ? text(top.labels[label ? 1 : 0]) : ''].filter(Boolean).join(', ');
      out.push(outlierInsight(a, p, label, big.far, f, big.median, top.x, who, big.top.slice(1, 4).map(o => o.x)));
      continue;
    }
    const col = ds.cols[p.index];
    const xs: { i: number; x: number }[] = [];
    for (let i = 0; i < col.length; i++) { if (mask && !mask[i]) continue; const x = num(col[i]); if (x !== null) xs.push({ i, x }); }
    if (xs.length < 12) continue;
    const sorted = xs.map(o => o.x).sort((p1, p2) => p1 - p2);
    const med = sorted[sorted.length >> 1];
    const mad = [...sorted.map(x => Math.abs(x - med))].sort((p1, p2) => p1 - p2)[sorted.length >> 1] || (sorted[sorted.length - 1] - sorted[0]) / 10 || 1;
    const far = xs.filter(o => 0.6745 * (o.x - med) / mad > 3.5).sort((p1, p2) => p2.x - p1.x);
    if (!far.length || far.length > xs.length * 0.1) continue;
    const top = far[0];
    const name = (c?: ColumnProfile) => (c ? String(ds.cols[c.index][top.i] ?? '') : '');
    const who = [label ? `${label.name.trim()} ${name(label)}` : '', name(others)].filter(Boolean).join(', ');
    out.push(outlierInsight(a, p, label, far.length, f, med, top.x, who, far.slice(1, 4).map(o => o.x)));
  }
}

function outlierInsight(a: ModelAnalysis, p: ColumnProfile, label: ColumnProfile | undefined, far: number, f: (x: number) => string, med: number, top: number, who: string, others: number[]): Insight {
  return {
    id: iid(), kind: 'outlier', tone: p.kind === 'duration' ? 'bad' : 'neutral', score: 66 + Math.min(14, far),
    title: `${far === 1 ? `One ${many(a, 1)} stands out` : `${far.toLocaleString('en-US')} ${many(a)} stand out`} on ${p.name.trim()}: up to ${f(top)}`,
    detail: `A typical ${many(a, 1)} has ${f(med)}. The highest is ${who ? `${who} ` : ''}at ${f(top)}.${others.length ? ` Others: ${others.map(f).join(', ')}.` : ''}`,
    visual: label ? mkVisual({ type: 'table', title: `Highest ${p.name.trim()}`, category: [{ table: a.F.id, column: label.name }], values: [{ table: a.F.id, column: p.name, agg: 'max' }], sort: { by: 'value', dir: 'desc' }, topN: 10 }) : undefined,
  };
}

// ── list columns: most common items ("Java^SQL^Azure") ─────────────────────

function listInsights(a: ModelAnalysis, model: Model, filters: VisualFilter[], out: Insight[]) {
  const ds = model.dataset(a.F.id);
  if (!ds) return;
  const mask = maskOf(model, a, filters);
  for (const m of a.profile.multis.slice(0, 2)) {
    // a big table: the items of every row, counted in DuckDB
    const big = askBig(model, a.F, { kind: 'list', column: m.name, sep: m.multi!, filters });
    if (big) {
      if (big.top.length >= 3 && big.rows) out.push(listInsight(a, m, big.top, big.distinct, big.rows));
      continue;
    }
    const counts = new Map<string, { label: string; n: number }>();
    let rows = 0;
    ds.cols[m.index].forEach((v, i) => {
      if (mask && !mask[i]) return;
      const parts = splitMulti(v, m.multi!);
      if (!parts.length) return;
      rows++;
      for (const p of new Set(parts.map(x => x.toLowerCase()))) {
        const e = counts.get(p) ?? { label: parts.find(x => x.toLowerCase() === p)!, n: 0 };
        e.n++; counts.set(p, e);
      }
    });
    const top = [...counts.values()].sort((x, y) => y.n - x.n).slice(0, 5);
    if (top.length < 3 || !rows) continue;
    out.push(listInsight(a, m, top, counts.size, rows));
  }
}

function listInsight(a: ModelAnalysis, m: ColumnProfile, top: { label: string; n: number }[], distinct: number, rows: number): Insight {
  const n = (k: number) => k.toLocaleString('en-US');
  return {
    id: iid(), kind: 'list', tone: 'neutral', score: 57 + Math.min(10, (top[0].n / rows) * 30),
    title: `Most common in ${m.name.trim()}: ${top.slice(0, 3).map(t => `${t.label} (${n(t.n)})`).join(', ')}`,
    detail: `Each row lists several values, so they were counted one by one: ${n(distinct)} different values over ${n(rows)} ${many(a)}. Next: ${top.slice(3).map(t => `${t.label} (${n(t.n)})`).join(', ')}.`,
  };
}

// ── over time ────────────────────────────────────────────────────────────

function timeInsights(a: ModelAnalysis, model: Model, filters: VisualFilter[], out: Insight[]) {
  if (!a.monthRef || !a.main) return;
  // by a joining or start date, count the rows (people joining) rather than add up their amounts
  const V = a.profile.trendDate?.dateMeaning === 'start' && !a.main.measure ? a.count : a.main;
  const f = (x: number) => fmtNum(model, V.ref, x);
  const name = V.label.replace(/^Total /, '');
  const verb = V === a.count ? 'are' : 'is';
  const res = runQuery(model, { category: [a.monthRef], values: [V.ref], filters });
  const monthRows = res.rows.filter(r => r.keys[0] && r.keys[0].key !== BLANK_KEY && /^ym\d/.test(r.keys[0].key) && num(r.values[0]) !== null).sort((x, y) => (x.keys[0].sort as number) - (y.keys[0].sort as number));
  // a month still in progress (data stops before the 25th) would look like a collapse — compare complete months only
  let partial: QueryRow | undefined;
  const stop = monthRows.length >= 3 ? lastDateIfPartial(a, model) : null;
  if (stop) partial = monthRows.pop();
  const trendVisual = () => mkVisual({ type: V === a.count ? 'column' : 'line', title: `${V.label} by month`, category: [a.monthRef!], values: [V.ref], format: { trend: true } });
  const when = plainName(a.dateCol?.name ?? 'date');
  if (monthRows.length >= 4) {
    const ys = monthRows.map(r => num(r.values[0])!);
    const { slope, mean, r2 } = linreg(ys);
    const monthly = mean ? slope / Math.abs(mean) : 0;
    if (Math.abs(monthly) > 0.003) {
      out.push({
        id: iid(), kind: 'trend', tone: monthly > 0 ? 'good' : 'bad',
        title: `${name} by ${when} ${verb} ${monthly > 0 ? 'rising' : 'falling'} about ${pct(Math.abs(monthly)).replace('+', '')} a month`,
        detail: `Across ${monthRows.length} months the trend line ${monthly > 0 ? 'rises' : 'falls'} by roughly ${f(Math.abs(slope))} per month${r2 < 0.2 ? ', though months vary a lot around it' : ''}.`,
        score: 52 + Math.min(25, Math.abs(monthly) * 300) * (0.5 + r2 / 2), visual: trendVisual(),
      });
    }
    const last = monthRows[monthRows.length - 1], prev = monthRows[monthRows.length - 2];
    const lv = num(last.values[0])!, pv = num(prev.values[0])!;
    const m = /^ym(\d+)-(\d+)$/.exec(last.keys[0].key);
    const ly = m ? monthRows.find(r => r.keys[0].key === `ym${+m[1] - 1}-${m[2]}`) : undefined;
    const lyv = ly ? num(ly.values[0]) : null;
    // a handful of rows a month moves by big percentages that mean nothing
    if (pv && (V !== a.count || Math.max(pv, lv) >= 8)) {
      const ch = (lv - pv) / Math.abs(pv);
      out.push({
        id: iid(), kind: 'change', tone: ch >= 0 ? 'good' : 'bad',
        title: `${last.keys[0].label}: ${f(lv)} ${name.toLowerCase()} (${pct(ch)} vs ${prev.keys[0].label})`,
        detail: lyv ? `Compared with ${ly!.keys[0].label} it is ${pct((lv - lyv) / Math.abs(lyv))}.` : `The previous month was ${f(pv)}. Months are by ${when}.`,
        score: 50 + Math.min(30, Math.abs(ch) * 40), visual: trendVisual(),
      });
    }
    const sorted = [...ys].sort((x, y) => x - y), med = sorted[Math.floor(sorted.length / 2)];
    const mad = [...ys.map(y => Math.abs(y - med))].sort((x, y) => x - y)[Math.floor(ys.length / 2)] || 1;
    monthRows.forEach(r => {
      const y = num(r.values[0])!, z = (0.6745 * (y - med)) / mad;
      // within 10% of a typical month is not worth a look, however steady the other months are
      if (Math.abs(z) < 2.8 || Math.abs(y - med) < Math.abs(med) * 0.1) return;
      out.push({
        id: iid(), kind: z > 0 ? 'spike' : 'dip', tone: z > 0 ? 'good' : 'bad',
        title: `${z > 0 ? 'Spike' : 'Dip'} in ${r.keys[0].label}: ${f(y)} ${name.toLowerCase()}`,
        detail: `A typical month has ${f(med)}. Worth checking what happened.`,
        score: 50 + Math.min(25, Math.abs(z) * 3), visual: trendVisual(),
      });
    });
  }
  if (partial && (V !== a.count || (num(partial.values[0]) ?? 0) >= 8)) {
    const pv = num(partial.values[0])!;
    out.push({ id: iid(), kind: 'change', tone: 'neutral', title: `${partial.keys[0].label} so far: ${f(pv)}`, detail: `The data stops on ${stop ?? 'an early day of the month'}, so this month is not complete; comparisons use the complete months before it.`, score: 30 });
  }
}

// ── contributors and concentration ───────────────────────────────────────

/**
 * The words for "who has the most" by one category, tie-aware: a single leader, a shared top
 * place, or every category equal. Exported for tests.
 */
/** Cell text that means "no value": N/A, NA, #N/A, -, ?, null, none, unknown, not available, missing, TBD. */
export const MISSING_LABEL = /^(?:n\/?a|#n\/a|null|nil|none|-+|\?+|unknown|not\s+available|missing|tbd|\(blank\))$/i;

export function topWords(items: RankItem[], total: number, f: (x: number) => string, share: (x: number) => string, name: string, by: string, isCount = false): { title: string; detail: string; score: number } {
  // "N/A", "-", "unknown" typed in the cells are missing values, not a group to rank first
  const missing = items.filter(i => MISSING_LABEL.test(String(i.label).trim()));
  if (missing.length && missing.length < items.length) {
    const r = topWords(items.filter(i => !missing.includes(i)), total, f, share, name, by, isCount);
    const held = missing.reduce((a, i) => a + i.value, 0);
    return { ...r, detail: `${r.detail} ${listNames(missing.map(m => `"${m.label}"`))} ${missing.length === 1 ? 'is' : 'are'} a missing value, not a ${by}, and ${missing.length === 1 ? 'holds' : 'hold'} ${share(held / total)}: fill ${missing.length === 1 ? 'it' : 'them'} in to see the true split.` };
  }
  const s = summarizeRanking(items);
  const sh = (v: number) => share(v / total);
  const times = (v: number) => (v === 1 ? 'once' : v === 2 ? 'twice' : `${f(v)} times`);
  if (s.allTied) {
    const v = s.top[0].value, n = s.top.length;
    return {
      title: isCount
        ? `All ${countWord(n)} ${by} values occur ${times(v)}, ${sh(v)} of ${name} each`
        : `All ${countWord(n)} ${by} values are tied at ${f(v)}, ${sh(v)} of ${name} each`,
      detail: `Every ${by} has an equal share, so there is no highest or lowest ${by}.`,
      score: 30,
    };
  }
  const top = s.top, tv = top[0].value;
  const title = top.length === 1
    ? `${top[0].label} has ${sh(tv)} of ${name} by ${by}`
    : `${listNames(top.map(t => t.label))} are tied for the most ${name} by ${by}, ${sh(tv)} each`;
  const parts: string[] = [top.length === 1 ? `${f(tv)} of ${f(total)}` : `${f(tv)} each of ${f(total)}`];
  const second = s.second!, bottom = s.bottom!;
  const groupWords = (g: RankItem[]) => (g.length === 1 ? `${g[0].label} (${sh(g[0].value)})` : `${listNames(g.map(x => x.label))}, tied at ${sh(g[0].value)} each`);
  if (second === bottom) {
    parts.push(`the rest: ${groupWords(second)}`);
  } else {
    parts.push(`next ${second.length === 1 ? 'is' : 'are'} ${groupWords(second)}`);
    parts.push(bottom.length === 1 ? `${bottom[0].label} is smallest` : `${listNames(bottom.map(x => x.label))} are tied smallest`);
  }
  return { title, detail: `${parts.join('; ')}.`, score: 40 + (tv / total) * 30 };
}

/** "A leads with 9, then B (7), C (5)." with ties named as ties. */
export function leadWords(items: RankItem[], f: (x: number) => string): string {
  const s = summarizeRanking(items);
  if (!s.top.length) return '';
  if (s.allTied) return `All ${countWord(s.top.length)} have the same value, ${f(s.top[0].value)}.`;
  const lead = s.top.length === 1 ? `${s.top[0].label} leads with ${f(s.top[0].value)}` : `${listNames(s.top.map(t => t.label))} are tied for the lead at ${f(s.top[0].value)}`;
  const rest = items.filter(i => !s.top.includes(i as never)).slice(0, Math.max(0, 3 - s.top.length));
  return rest.length ? `${lead}, then ${rest.map(r => `${r.label} (${f(r.value)})`).join(', ')}.` : `${lead}.`;
}

function contributorInsights(a: ModelAnalysis, model: Model, filters: VisualFilter[], out: Insight[]) {
  const V = a.main!;
  const f = (x: number) => fmtNum(model, V.ref, x);
  const name = V.label.replace(/^Total /, '').toLowerCase();
  for (const d of a.small.filter(x => x.profile?.role === 'category').slice(0, 2)) {
    const rows = groupRows(model, d, V.ref, filters).sort((x, y) => num(y.values[0])! - num(x.values[0])!);
    if (rows.length < 2) continue;
    const total = rows.reduce((s, r) => s + num(r.values[0])!, 0);
    if (!total) continue;
    const items = rows.map(r => ({ label: r.keys[0].label, value: num(r.values[0])! }));
    // every group equal (four bars all at 4%): said in words, but a chart of equal bars shows nothing
    const tied = summarizeRanking(items).allTied;
    const said = topWords(items, total, f, share, name, d.label, V === a.count);
    // a sentence that ranks against the numbers is never shown
    if (rankingProblems(`${said.title}. ${said.detail}`, items).length) continue;
    out.push({
      id: iid(), kind: 'top', tone: 'neutral', title: said.title, detail: said.detail,
      score: said.score, visual: tied ? undefined : mkVisual({ type: 'bar', title: `${V.label} by ${d.label}`, category: [d.ref], values: [V.ref], sort: { by: 'value', dir: 'desc' }, format: { showLabels: true } }),
    });
  }
  for (const e of a.entities.slice(0, 1)) {
    const rows = groupRows(model, e, V.ref, filters, allGroups(a)).sort((x, y) => num(y.values[0])! - num(x.values[0])!);
    if (rows.length < 8) continue;
    // when every one has the same value there is no "top 5" to speak of
    if (summarizeRanking(rows.map(r => ({ label: r.keys[0].label, value: num(r.values[0])! }))).allTied) continue;
    const total = rows.reduce((s, r) => s + Math.max(0, num(r.values[0])!), 0);
    if (!total) continue;
    const top5 = rows.slice(0, 5).reduce((s, r) => s + Math.max(0, num(r.values[0])!), 0);
    let acc = 0, k = 0;
    while (k < rows.length && acc < total * 0.8) acc += Math.max(0, num(rows[k++].values[0])!);
    const sh = k / rows.length;
    out.push({
      id: iid(), kind: 'concentration', tone: sh < 0.3 ? 'bad' : 'neutral',
      title: `The top 5 ${e.label} hold ${share(top5 / total)} of ${name}`,
      detail: `${leadWords(rows.map(r => ({ label: r.keys[0].label, value: num(r.values[0])! })), f)} ${k.toLocaleString('en-US')} of ${rows.length.toLocaleString('en-US')} (${share(sh)}) make up 80%${sh < 0.3 ? ', so a few matter a lot' : ''}.`,
      score: 50 + (1 - sh) * 30, visual: mkVisual({ type: 'bar', title: `Top 10 ${e.label} by ${V.label}`, category: [e.ref], values: [V.ref], sort: { by: 'value', dir: 'desc' }, topN: 10, format: { showLabels: true } }),
    });
  }
}

// ── movers: last 3 months vs the 3 before, per segment ─────────────────────

/**
 * The data's last date, when it stops before the 25th of its month (that month is incomplete,
 * whatever today's date is), as "9 Jun 2023"; otherwise null.
 */
function lastDateIfPartial(a: ModelAnalysis, model: Model): string | null {
  if (!a.dateCol) return null;
  const ds = model.dataset(a.F.id);
  const idx = ds ? ds.headers.indexOf(a.dateCol.name) : -1;
  let max = bigColumnTotals(a.F, a.dateCol.name)?.max ?? -Infinity;
  if (ds && idx >= 0 && !a.F.big) for (const v of ds.cols[idx]) if (typeof v === 'number' && v > max) max = v;
  if (!isFinite(max)) return null;
  const d = new Date(Date.UTC(1899, 11, 30) + Math.floor(max) * 86400000);
  return d.getUTCDate() < 25 ? d.toLocaleDateString('en-GB', { day: 'numeric', month: 'short', year: 'numeric', timeZone: 'UTC' }) : null;
}

function moverInsights(a: ModelAnalysis, model: Model, filters: VisualFilter[], out: Insight[]) {
  if (!a.monthRef || !a.main) return;
  // by a joining or start date, count the rows (people joining) rather than add up their amounts
  const V = a.profile.trendDate?.dateMeaning === 'start' && !a.main.measure ? a.count : a.main;
  const f = (x: number) => fmtNum(model, V.ref, x);
  const name = V.label.replace(/^Total /, '').toLowerCase();
  const months = runQuery(model, { category: [a.monthRef], values: [V.ref], filters }).rows
    .filter(r => /^ym\d/.test(r.keys[0]?.key ?? '')).sort((x, y) => (x.keys[0].sort as number) - (y.keys[0].sort as number));
  // a last month the data stops part-way through would look like a fall: compare complete months only
  if (months.length && lastDateIfPartial(a, model)) months.pop();
  if (months.length < 6) return;
  const recent = new Set(months.slice(-3).map(r => r.keys[0].key)), before = new Set(months.slice(-6, -3).map(r => r.keys[0].key));
  const isCount = V === a.count;
  for (const d of a.small.filter(x => x.profile?.role === 'category').slice(0, 2)) {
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
    const floor = Math.max(isCount ? 8 : 0, avgBase * 0.5);
    const moves = all.filter(x => x.b > 0 && x.b >= floor).map(x => ({ ...x, ch: (x.r - x.b) / x.b })).sort((x, y) => y.ch - x.ch);
    if (moves.length < 2) continue;
    const up = moves[0], down = moves[moves.length - 1];
    const vis = mkVisual({ type: 'line', title: `${V.label} by month and ${d.label}`, category: [a.monthRef], series: d.ref, values: [V.ref] });
    if (up.ch > 0.2) out.push({ id: iid(), kind: 'rising', tone: 'good', title: `${up.label} is the fastest-growing ${d.label}: ${pct(up.ch)}`, detail: `Last 3 months ${f(up.r)} ${name} vs ${f(up.b)} in the 3 months before.`, score: 48 + Math.min(25, up.ch * 20), visual: vis });
    if (down.ch < -0.2) out.push({ id: iid(), kind: 'falling', tone: 'bad', title: down.r === 0 ? `${down.label} has stopped: no ${name} in the last 3 months` : `${down.label} is declining: ${pct(down.ch)}`, detail: `Last 3 months ${f(down.r)} vs ${f(down.b)} in the 3 months before${down.r ? `, the biggest drop among ${d.label}` : ''}.`, score: 50 + Math.min(25, -down.ch * 30), visual: vis });
  }
}

// ── correlated numbers across entities ───────────────────────────────────

function correlationInsights(a: ModelAnalysis, model: Model, filters: VisualFilter[], out: Insight[]) {
  const V = a.main!;
  const e = a.entities[0];
  if (!e || a.values.length < 2) return;
  for (const other of a.values.filter(v => v !== V).slice(0, 3)) {
    const res = runQuery(model, { category: [e.ref], values: [V.ref, other.ref], filters, ...(allGroups(a) ? { maxGroups: allGroups(a) } : {}) });
    const pairs = res.rows.map(r => [num(r.values[0]), num(r.values[1])]).filter((p): p is [number, number] => p[0] !== null && p[1] !== null);
    const r = pearson(pairs.map(p => p[0]), pairs.map(p => p[1]));
    if (Math.abs(r) < 0.7 || pairs.length < 8) continue;
    out.push({
      id: iid(), kind: 'correlation', tone: 'neutral',
      title: `${other.label} and ${V.label} move together (r = ${r.toFixed(2)})`,
      detail: `Across ${pairs.length} ${e.label}, ${r > 0 ? 'higher' : 'lower'} ${other.label} goes with higher ${V.label}.`,
      score: 35 + Math.abs(r) * 20, visual: mkVisual({ type: 'scatter', title: `${V.label} vs ${other.label} per ${e.label}`, category: [e.ref], values: [V.ref], secondary: [other.ref] }),
    });
    break;
  }
}

// ── data quality ─────────────────────────────────────────────────────────

function numberInsights(a: ModelAnalysis, model: Model, out: Insight[]) {
  const ds = model.dataset(a.F.id);
  if (!ds) return;
  const nums = a.profile.measures.filter(c => !c.binary).slice(0, 10);
  const vals = (c: ColumnProfile) => ds.cols[c.index].map(v => (typeof v === 'number' && isFinite(v) ? v : null));
  const pairs: { a: ColumnProfile; b: ColumnProfile; r: number }[] = [];
  for (let i = 0; i < nums.length; i++) for (let j = i + 1; j < nums.length; j++) {
    const A = vals(nums[i]), B = vals(nums[j]), xa: number[] = [], xb: number[] = [];
    A.forEach((x, k) => { const y = B[k]; if (x !== null && y !== null) { xa.push(x); xb.push(y); } });
    if (xa.length >= 8) pairs.push({ a: nums[i], b: nums[j], r: pearson(xa, xb) });
  }
  for (const p of pairs.filter(p => Math.abs(p.r) >= 0.5).sort((x, y) => Math.abs(y.r) - Math.abs(x.r)).slice(0, 2)) {
    out.push({ id: iid(), kind: 'correlation', tone: 'neutral', score: 70 + Math.abs(p.r) * 10, title: `${p.a.name.trim()} and ${p.b.name.trim()} ${p.r > 0 ? 'rise and fall together' : 'move in opposite directions'} (r = ${p.r.toFixed(2)})`, detail: `Rows with a higher ${p.a.name.trim()} tend to have a ${p.r > 0 ? 'higher' : 'lower'} ${p.b.name.trim()}.`,
      visual: mkVisual({ type: 'scatter', title: `${p.b.name.trim()} against ${p.a.name.trim()}`, category: [{ table: a.F.id, column: p.a.name }], values: [{ table: a.F.id, column: p.a.name, agg: 'avg', label: p.a.name.trim() }], secondary: [{ table: a.F.id, column: p.b.name, agg: 'avg', label: p.b.name.trim() }] }) });
  }
  // the widest spread, relative to its typical value (a spread needs at least three values that differ)
  const spread = nums.map(c => { const xs = vals(c).filter((x): x is number => x !== null); const m = xs.reduce((s, x) => s + x, 0) / Math.max(1, xs.length); const sd = Math.sqrt(xs.reduce((s, x) => s + (x - m) ** 2, 0) / Math.max(1, xs.length - 1)); return { c, m, sd, cv: m ? sd / Math.abs(m) : 0, n: xs.length }; }).filter(x => x.m && x.n >= 3 && x.sd > 0);
  const wide = [...spread].sort((x, y) => y.cv - x.cv)[0];
  if (wide) out.push({ id: iid(), kind: 'change', tone: 'neutral', score: 60, title: `${wide.c.name.trim()} varies the most: typically ${wide.m.toFixed(Math.abs(wide.m) < 10 ? 2 : 0)} ± ${wide.sd.toFixed(Math.abs(wide.sd) < 10 ? 2 : 0)}`, detail: `Its spread is ${(wide.cv * 100).toFixed(0)}% of its average${spread.length > 1 ? `; the steadiest is ${[...spread].sort((x, y) => x.cv - y.cv)[0].c.name.trim()}` : ''}.`, visual: mkVisual({ type: 'histogram', title: `How ${wide.c.name.trim()} spreads`, category: [], values: [{ table: a.F.id, column: wide.c.name }] }) });
}

function qualityInsights(a: ModelAnalysis, model: Model, out: Insight[]) {
  const P = a.profile;
  const empty = P.columns.filter(c => c.filled === 0).map(c => c.name.trim());
  const sparse = P.columns.filter(c => c.filled > 0 && c.fillRate < 0.5 && c.role !== 'empty');
  if (empty.length) out.push({ id: iid(), kind: 'quality', tone: 'neutral', score: 28, title: `${empty.length} column${empty.length > 1 ? 's are' : ' is'} completely empty`, detail: `${empty.slice(0, 4).join(', ')}${empty.length > 4 ? '…' : ''}. They were left out of dashboards and insights.` });
  const worst = [...sparse].sort((x, y) => x.fillRate - y.fillRate)[0];
  // a number that never changes (a flat target, one price) is left out of the charts: say what it is, so it does not just vanish
  const flat = P.columns.filter(c => c.role === 'constant' && c.type === 'number' && c.filled >= 2);
  if (flat.length) out.push({ id: iid(), kind: 'quality', tone: 'neutral', score: 32, title: flat.length === 1 ? `${flat[0].name.trim()} is ${flat[0].top[0]?.label ?? ''} on every ${P.subject.one}` : `${flat.length} number columns never change`, detail: `${flat.map(c => `${c.name.trim()} is always ${c.top[0]?.label ?? ''}`).join('; ')}. A value that never changes has nothing to compare, so it is not charted.` });
  if (worst) out.push({ id: iid(), kind: 'quality', tone: 'bad', score: 26, title: `${worst.name.trim()} is filled in for only ${share(worst.fillRate)} of ${P.subject.many}`, detail: `${sparse.length > 1 ? `${sparse.length - 1} other column${sparse.length > 2 ? 's are' : ' is'} also mostly empty. ` : ''}Open Data Doctor to review.` });
  void model;
}

/** A short written summary (the "smart narrative") from the top insights. */
export function narrative(wb: Workbook, model: Model, filters: VisualFilter[] = [], tableId?: string): string[] {
  // a table that tells a story of money is described the way a finance analyst would, first
  let money: string[] = [];
  try { money = tableId || wb.tables.length ? flowFindings(wb, model, tableId ?? analyzeModel(wb, model)?.F.id ?? '', filters) : []; } catch { money = []; }
  const ins = findInsights(wb, model, filters, money.length ? 4 : 7, today(), tableId).filter(i => i.kind !== 'quality');
  const general = ins.map(i => (i.kind === 'summary' ? `${i.title}${filters.length ? ' (current selection)' : ''}.` : `${i.title}. ${i.detail}`));
  if (!money.length) return general;
  // the money findings lead; the general summary line (row counts) follows only as a supporting point
  return [...money.slice(0, 9), ...ins.filter(i => i.kind !== 'summary').map(i => `${i.title}. ${i.detail}`).slice(0, 3)];
}

export function refLabel(model: Model, f: FieldRef) { return model.fieldLabel(f); }

