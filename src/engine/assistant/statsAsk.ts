// Questions about the shape of the numbers that the usual reading answered with a bare total:
// "distribution of sales", "outliers in profit", "what percent of sales come from the top 3
// customers", "pareto of customers", "is there seasonality", "sales on weekends", "sales growth by
// region" and "orders shipped late". Each is worked out from the rows and said in plain words.

import type { Model, Dataset } from '../model';
import type { FieldRef, Value, Visual } from '../types';
import type { Reply } from './types';
import { mainProfile } from './read';
import { columnsIn } from './guard';
import { fmt, pct, list, change, cap } from './say';
import { serialToParts } from '../values';
import type { TableProfile, ColumnProfile } from '../understand';

const num = (v: Value | undefined): number => (typeof v === 'number' && Number.isFinite(v) ? v : NaN);
const MONTHS = ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December'];
const DAYS = ['Sunday', 'Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday'];

interface Ctx { model: Model; prof: TableProfile; ds: Dataset; id: string }

function context(model: Model, q: string): Ctx | null {
  const named = columnsIn(q, model)[0];
  const prof = mainProfile(model, named?.tableId);
  if (!prof) return null;
  const ds = model.dataset(prof.table.id);
  if (!ds || !ds.rowCount) return null;
  return { model, prof, ds, id: prof.table.id };
}

/** The number the question names, else the table's main amount. */
function measureOf(c: Ctx, q: string): ColumnProfile | undefined {
  const named = columnsIn(q, c.model).filter(x => x.tableId === c.id && c.ds.types[x.k] === 'number').map(x => c.prof.columns.find(p => p.name === x.name)).find(p => p && p.role === 'measure');
  return named ?? c.prof.money ?? c.prof.sums[0] ?? c.prof.measures[0];
}

/** A category the question names (by its heading, or a plural of it). */
function dimOf(c: Ctx, q: string, not?: string): ColumnProfile | undefined {
  const whole = dimIn(c, q, not);
  if (whole) return whole;
  // "pareto of customers": the heading named by one of the words on its own
  for (const w of q.toLowerCase().split(/[^a-z-]+/).filter(x => x.length > 2).reverse()) { const d = dimIn(c, w, not); if (d) return d; }
  return undefined;
}

function dimIn(c: Ctx, q: string, not?: string): ColumnProfile | undefined {
  const named = columnsIn(q, c.model).filter(x => x.tableId === c.id && c.ds.types[x.k] !== 'number' && x.name !== not).map(x => c.prof.columns.find(p => p.name === x.name));
  return named.find(p => p && (p.role === 'category' || p.role === 'entity' || p.role === 'text')) ?? undefined;
}

const ref = (c: Ctx, col: ColumnProfile, agg: FieldRef['agg'] = 'sum'): FieldRef => ({ table: c.id, column: col.name, agg });
const values = (c: Ctx, col: ColumnProfile) => c.ds.cols[col.index].map(num);

function reply(text: string, points: string[], visual?: Omit<Visual, 'id' | 'layout'>, confidence = 0.85): Reply {
  return { text, points: points.filter(Boolean), visual, followUps: [], confidence };
}

function quantile(sorted: number[], p: number): number {
  if (!sorted.length) return NaN;
  const i = (sorted.length - 1) * p, lo = Math.floor(i), hi = Math.ceil(i);
  return sorted[lo] + (sorted[hi] - sorted[lo]) * (i - lo);
}

// ── distribution ─────────────────────────────────────────────────────────

const DISTRIBUTION = /\b(?:distribution|spread|histogram)\s+of\b|\bhow\s+(?:is|are)\s+(?:the\s+)?.+?\s+(?:distributed|spread(?:\s+out)?)\b|\b\w+\s+distribution\b/i;

function distribution(c: Ctx, q: string): Reply | null {
  if (!DISTRIBUTION.test(q) || /\b(?:by|per|across|each)\b/i.test(q)) return null;
  const m = measureOf(c, q);
  if (!m) return null;
  const xs = values(c, m).filter(Number.isFinite).sort((a, b) => a - b);
  if (xs.length < 5) return null;
  const f = (x: number) => fmt(c.model, ref(c, m), x);
  const q1 = quantile(xs, 0.25), med = quantile(xs, 0.5), q3 = quantile(xs, 0.75);
  const mean = xs.reduce((a, b) => a + b, 0) / xs.length;
  const iqr = q3 - q1;
  const out = xs.filter(x => x < q1 - 1.5 * iqr || x > q3 + 1.5 * iqr).length;
  const total = xs.reduce((a, b) => a + b, 0);
  const top10 = xs.slice(Math.floor(xs.length * 0.9)).reduce((a, b) => a + b, 0);
  const skew = iqr > 0 ? (mean - med) / iqr : 0;
  const points = [
    `The middle half of the ${c.prof.subject.many} sits between ${f(q1)} and ${f(q3)}; the average is ${f(mean)}.`,
    Math.abs(skew) < 0.1 ? 'It is roughly symmetric: the average and the median are close.'
      : skew > 0 ? `It leans to the high side: a few large ${c.prof.subject.many} pull the average (${f(mean)}) above the median (${f(med)}).`
        : `It leans to the low side: a few small ${c.prof.subject.many} pull the average (${f(mean)}) below the median (${f(med)}).`,
    total > 0 && xs[0] >= 0 ? `The biggest 10% of ${c.prof.subject.many} make up ${pct(top10 / total)} of the total.` : '',
    out ? `${out.toLocaleString('en-US')} ${out === 1 ? c.prof.subject.one : c.prof.subject.many} (${pct(out / xs.length)}) are far from the rest (outside 1.5 times the middle range). Ask "outliers in ${m.name.toLowerCase()}" to see them.` : 'No value is far from the rest.',
  ];
  return reply(`${cap(m.name)} runs from ${f(xs[0])} to ${f(xs[xs.length - 1])} across ${xs.length.toLocaleString('en-US')} ${c.prof.subject.many}, with a median of ${f(med)}.`, points,
    { type: 'histogram', category: [], values: [{ table: c.id, column: m.name }], filters: [], format: { showLegend: true }, title: `Spread of ${m.name}` });
}

// ── outliers ─────────────────────────────────────────────────────────────

const OUTLIERS = /\b(?:outliers?|anomal(?:y|ies|ous)|unusual(?:ly)?\s+(?:high|low|large|big|small)?|extreme\s+values?|odd\s+(?:ones?|values?))\b/i;

function outliers(c: Ctx, q: string): Reply | null {
  if (!OUTLIERS.test(q) || /\b(?:by|per|each)\s+(?:month|week|day|year|quarter)\b/i.test(q)) return null;
  const m = measureOf(c, q);
  if (!m) return null;
  const col = values(c, m);
  const xs = col.filter(Number.isFinite).sort((a, b) => a - b);
  if (xs.length < 8) return null;
  const f = (x: number) => fmt(c.model, ref(c, m), x);
  const q1 = quantile(xs, 0.25), q3 = quantile(xs, 0.75), iqr = q3 - q1;
  const lo = q1 - 1.5 * iqr, hi = q3 + 1.5 * iqr;
  const label = c.prof.idCol ?? c.prof.entities[0];
  const name = (i: number) => (label ? `${label.name} ${String(c.ds.cols[label.index][i])}` : `row ${i + 2}`);
  const high: number[] = [], low: number[] = [];
  col.forEach((x, i) => { if (Number.isFinite(x)) { if (x > hi) high.push(i); else if (x < lo) low.push(i); } });
  high.sort((a, b) => col[b] - col[a]); low.sort((a, b) => col[a] - col[b]);
  if (!high.length && !low.length) return reply(`No ${m.name} value stands out: every one of the ${xs.length.toLocaleString('en-US')} lies between ${f(lo)} and ${f(hi)} (1.5 times the middle range beyond the quartiles).`, [`The middle half sits between ${f(q1)} and ${f(q3)}.`]);
  const points: string[] = [`Normal here means between ${f(lo)} and ${f(hi)}: the middle half (${f(q1)} to ${f(q3)}) widened by 1.5 times its width on each side.`];
  if (high.length) points.push(`Unusually high: ${list(high.slice(0, 5).map(i => `${name(i)} (${f(col[i])})`))}${high.length > 5 ? ` and ${high.length - 5} more` : ''}.`);
  if (low.length) points.push(`Unusually low: ${list(low.slice(0, 5).map(i => `${name(i)} (${f(col[i])})`))}${low.length > 5 ? ` and ${low.length - 5} more` : ''}.`);
  const tot = xs.reduce((a, b) => a + b, 0);
  const outSum = [...high, ...low].reduce((a, i) => a + col[i], 0);
  if (tot > 0 && xs[0] >= 0) points.push(`Together they make up ${pct(outSum / tot)} of total ${m.name}. Check them for typing errors before acting on any total.`);
  return reply(`${(high.length + low.length).toLocaleString('en-US')} of ${xs.length.toLocaleString('en-US')} ${c.prof.subject.many} have an unusual ${m.name}: ${high.length} high and ${low.length} low.`, points,
    { type: 'histogram', category: [], values: [{ table: c.id, column: m.name }], filters: [], format: { showLegend: true }, title: `Spread of ${m.name}` });
}

// ── what the top few make up, and the 80/20 ──────────────────────────────

const TOP_SHARE = /\b(?:what|which)\s+(?:percent(?:age)?|share|proportion|fraction|%)\s+of\s+(?:the\s+|our\s+|total\s+)?(.+?)\s+(?:comes?|came|is|are|was|were)\s+(?:from|by|of)\s+(?:the\s+|our\s+)?(top|bottom|biggest|largest|smallest)\s+(\d+)\s+([a-z][a-z -]*?)\s*\??$|\b(?:share|percent(?:age)?|%)\s+of\s+(?:the\s+)?(top|bottom)\s+(\d+)\s+([a-z][a-z -]*?)\s+(?:in|of)\s+(?:total\s+)?(.+?)\s*\??$/i;
const PARETO = /\bpareto\b|\b80\s*[/-]\s*20\b|\b80\s*(?:%|percent)\s+of\s+(?:the\s+|our\s+)?(?:sales|revenue|profit|business)\b/i;

function groupSums(c: Ctx, dim: ColumnProfile, m: ColumnProfile): { label: string; x: number }[] {
  const g = new Map<string, number>();
  const d = c.ds.cols[dim.index], v = c.ds.cols[m.index];
  for (let i = 0; i < c.ds.rowCount; i++) {
    const k = d[i];
    if (k === null || k === undefined || k === '') continue;
    const x = num(v[i]);
    if (!Number.isFinite(x)) continue;
    g.set(String(k), (g.get(String(k)) ?? 0) + x);
  }
  return [...g.entries()].map(([label, x]) => ({ label, x })).sort((a, b) => b.x - a.x);
}

function topShare(c: Ctx, q: string): Reply | null {
  const a = TOP_SHARE.exec(q);
  if (!a) return null;
  const [what, dir, n0, who] = a[1] ? [a[1], a[2], a[3], a[4]] : [a[8], a[5], a[6], a[7]];
  const m = measureOf(c, what) ?? measureOf(c, q);
  const dim = dimOf(c, who, m?.name);
  if (!m || !dim) return null;
  const n = parseInt(n0, 10);
  const groups = groupSums(c, dim, m);
  if (groups.length < 2 || !(n >= 1)) return null;
  const total = groups.reduce((s, g) => s + g.x, 0);
  if (!(total > 0)) return null;
  const pick = /bottom|smallest/i.test(dir) ? groups.slice(-n).reverse() : groups.slice(0, n);
  const sum = pick.reduce((s, g) => s + g.x, 0);
  const f = (x: number) => fmt(c.model, ref(c, m), x);
  const even = Math.min(n, groups.length) / groups.length;
  return reply(`The ${/bottom|smallest/i.test(dir) ? 'bottom' : 'top'} ${pick.length} ${dim.name} values make up ${pct(sum / total)} of total ${m.name}: ${f(sum)} of ${f(total)}.`, [
    `They are ${list(pick.map(g => `${g.label} (${f(g.x)}, ${pct(g.x / total)})`))}.`,
    `With ${groups.length} ${dim.name} values in all, an even split would give them ${pct(even)}, so ${sum / total > even * 1.2 ? 'the total leans on them' : sum / total < even * 0.8 ? 'they carry less than their share' : 'they carry about their share'}.`,
  ], { type: 'bar', category: [{ table: c.id, column: dim.name }], values: [ref(c, m)], filters: [], format: { showLegend: false, showLabels: true }, title: `${m.name} by ${dim.name}`, sort: { by: 'value', dir: 'desc' } });
}

function pareto(c: Ctx, q: string): Reply | null {
  if (!PARETO.test(q)) return null;
  const m = measureOf(c, q);
  const asked = /\b(?:of|by|across|for)\s+(?:the\s+|our\s+|all\s+)?([a-z][a-z -]*?)\s*\??$/i.exec(q.replace(PARETO, ' '))?.[1];
  const found = dimOf(c, q, m?.name);
  // a thing named that is not in the data ("80/20 of products" with no product column) is said, not swapped silently
  const dim = found ?? c.prof.columns.find(e => e.type === "text" && e.distinct >= 3 && /customer|client|product|item|account/i.test(e.name)) ?? c.prof.entities[0] ?? c.prof.categories[0];
  if (!m || !dim) return null;
  const missing = !found && asked && !columnsIn(asked, c.model).length ? asked.trim() : '';
  const groups = groupSums(c, dim, m).filter(g => g.x > 0);
  const total = groups.reduce((s, g) => s + g.x, 0);
  if (groups.length < 3 || !(total > 0)) return null;
  let run = 0, k = 0;
  while (k < groups.length && run < total * 0.8) run += groups[k++].x;
  const f = (x: number) => fmt(c.model, ref(c, m), x);
  const top20 = groups.slice(0, Math.max(1, Math.round(groups.length * 0.2))).reduce((s, g) => s + g.x, 0);
  return reply(`${k} of ${groups.length} ${dim.name} values (${pct(k / groups.length)}) bring in 80% of ${m.name}.`, [
    `The top 20% (${Math.max(1, Math.round(groups.length * 0.2))} of them) make up ${pct(top20 / total)}${top20 / total >= 0.7 ? ', close to the classic 80/20 pattern' : top20 / total <= 0.35 ? ', so it is spread fairly evenly, not an 80/20 pattern' : ''}.`,
    `The leaders are ${list(groups.slice(0, 3).map(g => `${g.label} (${f(g.x)}, ${pct(g.x / total)})`))}.`,
    k / groups.length <= 0.3 ? `Losing one of the top few would hurt: keep them close.` : `No small group carries the business, which lowers the risk of losing any one ${dim.name}.`,
    missing ? `There is no column for "${missing}" in this data, so this is by ${dim.name}.` : '',
  ], { type: 'pareto', category: [{ table: c.id, column: dim.name }], values: [ref(c, m)], filters: [], format: { showLegend: true }, title: `Pareto of ${m.name} by ${dim.name}`, sort: { by: 'value', dir: 'desc' } });
}

// ── seasonality, weekdays and weekends ───────────────────────────────────

const SEASON = /\bseasonal(?:ity)?\b|\bseasons?\b|\b(?:busiest|quietest|slowest|peak)\s+(?:month|season|time\s+of\s+(?:the\s+)?year)\b/i;
const WEEKEND = /\bweekends?\b|\bweek\s*days?\b|\bsaturdays?\s+(?:and|&)\s+sundays?\b/i;

function dated(c: Ctx): ColumnProfile | undefined {
  return c.prof.trendDate ?? c.prof.dates[0];
}

function seasonality(c: Ctx, q: string): Reply | null {
  if (!SEASON.test(q)) return null;
  const d = dated(c), m = measureOf(c, q);
  if (!d || !m) return null;
  const dv = c.ds.cols[d.index], vv = c.ds.cols[m.index];
  const byYM = new Map<string, number>();
  for (let i = 0; i < c.ds.rowCount; i++) {
    const s = num(dv[i]), x = num(vv[i]);
    if (!Number.isFinite(s) || !Number.isFinite(x)) continue;
    const p = serialToParts(s);
    const k = `${p.y}-${p.m}`;
    byYM.set(k, (byYM.get(k) ?? 0) + x);
  }
  const years = new Map<number, number[]>();
  for (const [k, x] of byYM) { const [y, mo] = k.split('-').map(Number); const l = years.get(y) ?? new Array(12).fill(NaN); l[mo - 1] = x; years.set(y, l); }
  const full = [...years.entries()].filter(([, l]) => l.every(Number.isFinite));
  const f = (x: number) => fmt(c.model, ref(c, m), x);
  if (full.length < 2) return reply(`There is not enough history to judge seasonality: it needs at least two full years of ${d.name}, and the data has ${full.length}.`, [], undefined, 0.7);
  // each month against its year's average, then averaged over the years
  const idx = new Array(12).fill(0);
  for (const [, l] of full) { const avg = l.reduce((a, b) => a + b, 0) / 12; l.forEach((x, k) => { idx[k] += avg ? x / avg / full.length : 0; }); }
  const order = idx.map((x, k) => ({ k, x })).sort((a, b) => b.x - a.x);
  const swing = order[0].x - order[11].x;
  // how alike the years are: the same months strong every year means a real season
  const ranksAgree = full.every(([, l]) => { const best = l.indexOf(Math.max(...l)); return order.slice(0, 3).some(o => o.k === best); });
  const strong = swing > 0.3 && ranksAgree;
  const head = swing < 0.15 ? `There is little seasonality in ${m.name}: no month is regularly much above or below the rest (the range is ${pct(swing)} of an average month).`
    : strong ? `Yes, ${m.name} is seasonal: ${list(order.slice(0, 2).map(o => MONTHS[o.k]))} are usually the strongest months and ${list(order.slice(-2).map(o => MONTHS[o.k]))} the weakest.`
      : `There is some seasonality in ${m.name}, but it is not consistent year to year: on average ${MONTHS[order[0].k]} is strongest and ${MONTHS[order[11].k]} weakest.`;
  return reply(head, [
    `On average ${MONTHS[order[0].k]} runs ${pct(order[0].x - 1)} above a typical month and ${MONTHS[order[11].k]} ${pct(1 - order[11].x)} below, judged over ${full.length} full years (${full.map(([y]) => y).join(', ')}).`,
    `Monthly ${m.name} ranges from ${f(Math.min(...full.flatMap(([, l]) => l)))} to ${f(Math.max(...full.flatMap(([, l]) => l)))} in those years.`,
    strong ? `Plan stock and staff ahead of ${MONTHS[order[0].k]}, and use ${MONTHS[order[11].k]} for promotions or maintenance.` : '',
  ], { type: 'column', category: [{ table: c.id, column: d.name, dateLevel: 'month' }], values: [ref(c, m)], filters: [], format: { showLegend: false }, title: `${m.name} by calendar month`, sort: { by: 'category', dir: 'asc' } });
}

function weekend(c: Ctx, q: string): Reply | null {
  if (!WEEKEND.test(q)) return null;
  const d = dated(c), m = measureOf(c, q);
  if (!d || !m) return null;
  const dv = c.ds.cols[d.index], vv = c.ds.cols[m.index];
  const by = new Array(7).fill(0), rows = new Array(7).fill(0);
  const days = new Array(7).fill(0).map(() => new Set<number>());
  for (let i = 0; i < c.ds.rowCount; i++) {
    const s = num(dv[i]), x = num(vv[i]);
    if (!Number.isFinite(s) || !Number.isFinite(x)) continue;
    const p = serialToParts(s);
    by[p.dow] += x; rows[p.dow]++; days[p.dow].add(Math.floor(s));
  }
  const total = by.reduce((a, b) => a + b, 0);
  if (!rows.some(Boolean)) return null;
  const we = by[0] + by[6], wd = total - we;
  const weDays = days[0].size + days[6].size, wdDays = days.slice(1, 6).reduce((a, s) => a + s.size, 0);
  const f = (x: number) => fmt(c.model, ref(c, m), x);
  const perWe = weDays ? we / weDays : 0, perWd = wdDays ? wd / wdDays : 0;
  const best = by.map((x, k) => ({ k, x })).sort((a, b) => b.x - a.x);
  return reply(`Weekends (Saturday and Sunday) bring ${f(we)} of ${m.name}, ${pct(total ? we / total : 0)} of the total; weekdays bring ${f(wd)}.`, [
    weDays && wdDays ? `Per day with any ${c.prof.subject.many}, a weekend day averages ${f(perWe)} against ${f(perWd)} on a weekday (${perWd ? change(perWd, perWe).replace(/^up/, 'weekends up').replace(/^down/, 'weekends down') : ''}).` : '',
    `By day of the week, ${DAYS[best[0].k]} is highest (${f(best[0].x)}) and ${DAYS[best[6].k]} lowest (${f(best[6].x)}).`,
    `An even spread would put 28.6% (2 days of 7) on weekends.`,
  ], { type: 'column', category: [{ table: c.id, column: d.name, dateLevel: 'weekday' }], values: [ref(c, m)], filters: [], format: { showLegend: false }, title: `${m.name} by day of week`, sort: { by: 'category', dir: 'asc' } });
}

// ── growth of each group ─────────────────────────────────────────────────

const GROWTH_BY = /\b(?:growth|grow(?:ing|n)?|growth\s+rate|yoy|year\s+on\s+year|year\s+over\s+year|change)\b.*\b(?:by|per|for\s+each|of\s+each|across|in\s+each|wise)\s+(?:the\s+)?([a-z][a-z -]*?)\s*\??$|\bwhich\s+([a-z][a-z -]*?)\s+(?:is|are|has|have)\s+(?:grown|growing)\s+(?:the\s+)?(?:fastest|most|slowest|least)\b|\b(fastest|slowest)[\s-]+growing\s+([a-z][a-z -]*?)\s*\??$/i;

interface YearRows { rows: { k: string; a: number; b: number; g: number }[]; all: { k: string; a: number; b: number }[]; end: { y: number; m: number; d: number }; full: boolean; period: string }

/** Each value's total in the latest year so far against the same days a year before. */
function compareYears(c: Ctx, d: ColumnProfile, m: ColumnProfile, dim: ColumnProfile): YearRows | null {
  const dv = c.ds.cols[d.index], vv = c.ds.cols[m.index], gv = c.ds.cols[dim.index];
  let max = -Infinity;
  for (let i = 0; i < c.ds.rowCount; i++) { const s = num(dv[i]); if (Number.isFinite(s) && s > max) max = s; }
  if (!Number.isFinite(max)) return null;
  const end = serialToParts(max);
  // like for like: the latest year's months so far against the same months a year before
  const full = end.m === 12 && end.d >= 28;
  const inWindow = (p: { y: number; m: number; d: number }, y: number) => p.y === y && (full || p.m < end.m || (p.m === end.m && p.d <= end.d));
  const cur = new Map<string, number>(), prev = new Map<string, number>();
  for (let i = 0; i < c.ds.rowCount; i++) {
    const s = num(dv[i]), x = num(vv[i]);
    if (!Number.isFinite(s) || !Number.isFinite(x)) continue;
    const k = gv[i] === null || gv[i] === undefined || gv[i] === '' ? null : String(gv[i]);
    if (k === null) continue;
    const p = serialToParts(s);
    if (inWindow(p, end.y)) cur.set(k, (cur.get(k) ?? 0) + x);
    else if (inWindow(p, end.y - 1)) prev.set(k, (prev.get(k) ?? 0) + x);
  }
  const all = [...new Set([...cur.keys(), ...prev.keys()])].map(k => ({ k, a: prev.get(k) ?? 0, b: cur.get(k) ?? 0 }));
  const rows = all.filter(r => r.a > 0).map(r => ({ ...r, g: r.b / r.a - 1 })).sort((x, y) => y.g - x.g);
  const period = full ? `${end.y} against ${end.y - 1}` : `1 January to ${end.d} ${MONTHS[end.m - 1]} ${end.y} against the same days of ${end.y - 1}`;
  return { rows, all, end, full, period };
}

function growthBy(c: Ctx, q: string): Reply | null {
  const g = GROWTH_BY.exec(q);
  if (!g) return null;
  const who = g[1] ?? g[2] ?? g[4];
  if (/^(?:the\s+)?(?:years?|months?|quarters?|weeks?|days?|dates?)$/i.test(who.trim())) return null;
  const d = dated(c), m = measureOf(c, q), dim = dimOf(c, who, undefined);
  if (!d || !m || !dim || dim.name === d.name) return null;
  const cy = compareYears(c, d, m, dim);
  if (!cy || cy.rows.length < 2) return null;
  const { rows, end, full, period } = cy;
  const f = (x: number) => fmt(c.model, ref(c, m), x);
  const totA = rows.reduce((s, r) => s + r.a, 0), totB = rows.reduce((s, r) => s + r.b, 0);
  const slow = /slowest|least/i.test(q);
  const lead = slow ? rows[rows.length - 1] : rows[0];
  const up = rows.filter(r => r.g > 0).length;
  return reply(`${lead.k} is growing ${slow ? 'slowest' : 'fastest'} by ${dim.name}: ${f(lead.a)} to ${f(lead.b)} (${change(lead.a, lead.b)}), comparing ${period}.`, [
    rows.length <= 12 ? `All ${dim.name} values: ${list(rows.map(r => `${r.k} ${change(r.a, r.b)}`))}.` : `Fastest: ${list(rows.slice(0, 5).map(r => `${r.k} ${change(r.a, r.b)}`))}. Slowest: ${list(rows.slice(-3).map(r => `${r.k} ${change(r.a, r.b)}`))}.`,
    `Overall ${m.name} went from ${f(totA)} to ${f(totB)} (${change(totA, totB)}); ${up} of ${rows.length} grew.`,
    full ? '' : `${end.y} is not finished in the data, so both years are cut at the same day to keep the comparison fair.`,
  ], { type: 'column', category: [{ table: c.id, column: dim.name }], values: [ref(c, m)], filters: [], format: { showLegend: true }, title: `${m.name} by ${dim.name}`, sort: { by: 'value', dir: 'desc' } });
}

/** "Customer Name" → "customers", "Region" → "regions", "Category" → "categories". */
function pluralOf(col: string): string {
  const base = col.replace(/[\s_]*(?:name|id|code|no|number)$/i, '').trim().toLowerCase() || col.toLowerCase();
  return /[^aeiou]y$/.test(base) ? `${base.slice(0, -1)}ies` : /(?:s|x|ch|sh)$/.test(base) ? `${base}es` : `${base}s`;
}

// ── which ones are going up or down ───────────────────────────────────────

const DOWN = String.raw`declin(?:e|es|ed|ing)|fall(?:s|ing|en)?|dropp(?:ed|ing)|drops?|shrink(?:s|ing)?|decreas(?:e|es|ed|ing)|slipp(?:ed|ing)|going\s+down|getting\s+worse|worsening|losing\s+(?:sales|revenue|ground)`;
const UP = String.raw`grow(?:s|ing|n)?|ris(?:e|es|ing)|increas(?:e|es|ed|ing)|improv(?:e|es|ed|ing)|going\s+up|getting\s+better|gaining`;
const MOVERS = new RegExp(String.raw`^(?:(?:which|what|list|show|find|show\s+me|give\s+me)\s+)?(?:(?:are|is)\s+)?(?:the\s+|our\s+|my\s+)?([a-z][a-z -]*?)\s+(?:(?:are|is|have\s+been|has\s+been|that\s+are|who\s+are)\s+)?(${DOWN}|${UP})(?:\s+(?:the\s+)?(?:most|fastest|in\s+\S+|this\s+year|over\s+time|year\s+on\s+year))?\s*\??$|^(?:(?:which|what|list|show|find|show\s+me)\s+)?(?:the\s+)?(${DOWN}|${UP})\s+([a-z][a-z -]*?)\s*\??$|^(?:(?:which|what|list|show|find|show\s+me)\s+)?(?:the\s+)?([a-z][a-z -]*?)\s+with\s+(falling|declining|dropping|lower|shrinking|rising|growing|higher|increasing)\s+([a-z][a-z -]*?)\s*\??$`, 'i');
const ENTITY_WORD = /^(?:customers?|clients?|buyers?|accounts?|products?|items?|skus?|brands?|regions?|states?|cities|city|countries|country|stores?|branches?|categor(?:y|ies)|sub-?categor(?:y|ies)|segments?|markets?|channels?|suppliers?|vendors?|reps?|salespeople|sales\s*reps?|teams?|departments?|locations?|zones?|territor(?:y|ies))$/i;

function movers(c: Ctx, q: string): Reply | null {
  const g = MOVERS.exec(q.trim());
  if (!g) return null;
  const who = (g[1] ?? g[4] ?? g[5] ?? '').trim().replace(/^(?:the|our|my)\s+/i, '');
  const word = (g[2] ?? g[3] ?? g[6] ?? '').toLowerCase();
  if (!who || /^(?:sales|revenue|profit|margin|orders?|it|things?|numbers?|business|we|i)$/i.test(who)) return null;
  const down = new RegExp(`^(?:${DOWN}|lower)$`, 'i').test(word);
  const d = dated(c);
  if (!d) return null;
  const m = g[7] ? (measureOf(c, g[7]) ?? measureOf(c, q)) : measureOf(c, q);
  const dim = dimOf(c, who, undefined);
  if (!dim) {
    // "which products are declining" on data with no product column: say so, and what it can split by
    if (!ENTITY_WORD.test(who)) return null;
    const cats = c.prof.columns.filter(x => x.role === 'category' || x.role === 'entity').map(x => x.name).slice(0, 6);
    return reply(`There is no ${who.replace(/s$/, '')} column in this data, so I cannot tell which ${who} are ${down ? 'declining' : 'growing'}.`, [cats.length ? `It can be split by ${list(cats)}: ask, for example, "which ${cats[0].toLowerCase()} values are ${down ? 'declining' : 'growing'}".` : ''], undefined, 0.8);
  }
  if (!m || dim.name === d.name) return null;
  const cy = compareYears(c, d, m, dim);
  if (!cy || !cy.all.length) return null;
  const f = (x: number) => fmt(c.model, ref(c, m), x);
  const moving = cy.all.filter(r => (down ? r.b < r.a : r.b > r.a)).map(r => ({ ...r, delta: r.b - r.a })).sort((x, y) => (down ? x.delta - y.delta : y.delta - x.delta));
  const n = cy.all.length;
  const noun = n === 1 ? pluralOf(dim.name).replace(/ies$/, 'y').replace(/s$/, '') : pluralOf(dim.name);
  const visual = { type: 'column' as const, category: [{ table: c.id, column: dim.name }], values: [ref(c, m)], filters: [], format: { showLegend: true }, title: `${m.name} by ${dim.name}`, sort: { by: 'value' as const, dir: 'desc' as const } };
  if (!moving.length) return reply(`None of the ${n} ${noun} has ${down ? 'lower' : 'higher'} ${m.name}, comparing ${cy.period}.`, [], visual);
  const say = (r: { k: string; a: number; b: number }) => `${r.k} ${f(r.a)} to ${f(r.b)}${r.a > 0 ? ` (${change(r.a, r.b)})` : ''}`;
  const gone = down ? moving.filter(r => r.b === 0) : [];
  const fresh = !down ? moving.filter(r => r.a === 0) : [];
  const lostOrGained = moving.reduce((s, r) => s + r.delta, 0);
  return reply(`${moving.length} of ${n} ${noun} ${moving.length === 1 ? 'has' : 'have'} ${down ? 'lower' : 'higher'} ${m.name}, comparing ${cy.period}. The biggest ${down ? 'drop' : 'rise'}: ${say(moving[0])}.`, [
    `${down ? 'Falling' : 'Rising'} the most: ${list(moving.slice(0, 8).map(say))}${moving.length > 8 ? `, and ${moving.length - 8} more` : ''}.`,
    `Together they ${down ? 'lost' : 'added'} ${f(Math.abs(lostOrGained))} of ${m.name}.`,
    gone.length ? `${gone.length} of them had none at all in ${cy.end.y}${gone.length <= 5 ? `: ${list(gone.map(r => r.k))}` : ''}.` : '',
    fresh.length ? `${fresh.length} of them had none in ${cy.end.y - 1}, so they are new.` : '',
    cy.full ? '' : `${cy.end.y} is not finished in the data, so both years are cut at the same day to keep the comparison fair.`,
  ], visual);
}

// ── new and returning customers ─────────────────────────────────────────

const NEW_CUST = /\bnew\s+(customers?|clients?|buyers?|accounts?)\b(?:.*?\b(this\s+year|last\s+year|in\s+(\d{4})|(\d{4})))?/i;
const RETAIN = /\b(?:customer\s+|client\s+)?retention\b|\bretained\s+(?:customers?|clients?)\b|\b(?:returning|repeat\s+year)\s+(?:customers?|clients?)\b|\b(?:customers?|clients?)\s+(?:who\s+)?(?:came|come|coming)\s+back\b/i;

function customerColumn(c: Ctx): ColumnProfile | undefined {
  return c.prof.columns.find(x => (x.role === 'entity' || x.role === 'category' || x.role === 'text') && /customer|client|buyer|account|member|patient|student|subscriber|user/i.test(x.name) && !/segment|type|class|group|city|state|country|region/i.test(x.name));
}

/** The first and last year each customer bought in, and the customers by year. */
function customerYears(c: Ctx, cust: ColumnProfile, d: ColumnProfile) {
  const first = new Map<string, number>(), byYear = new Map<number, Set<string>>();
  const cv = c.ds.cols[cust.index], dv = c.ds.cols[d.index];
  for (let i = 0; i < c.ds.rowCount; i++) {
    const s = num(dv[i]); const k = cv[i];
    if (!Number.isFinite(s) || k === null || k === undefined || k === '') continue;
    const y = serialToParts(s).y, key = String(k);
    if (!(first.get(key)! <= y)) first.set(key, y);
    let set = byYear.get(y); if (!set) byYear.set(y, set = new Set()); set.add(key);
  }
  return { first, byYear, years: [...byYear.keys()].sort((a, b) => a - b) };
}

function customers(c: Ctx, q: string): Reply | null {
  const nw = NEW_CUST.exec(q), rt = !nw && RETAIN.test(q);
  if (!nw && !rt) return null;
  const cust = customerColumn(c), d = dated(c);
  if (!cust || !d) return null;
  const { first, byYear, years } = customerYears(c, cust, d);
  if (years.length < 1) return null;
  const latest = years[years.length - 1];
  const who = cust.name;
  if (nw) {
    const y = nw[3] || nw[4] ? +(nw[3] ?? nw[4]) : /last\s+year/i.test(nw[2] ?? '') ? latest - 1 : latest;
    if (!byYear.has(y)) return reply(`There are no rows dated in ${y}; the data runs from ${years[0]} to ${latest}.`, []);
    if (y === years[0]) return reply(`${y} is the first year in the data, so every one of the ${pluralOf(who)} who bought then (${byYear.get(y)!.size}) is new as far as these rows show.`, ['Customers are counted as new in the first year they appear in this data; an earlier history is not in these rows.']);
    const fresh = [...byYear.get(y)!].filter(k => first.get(k) === y);
    const buyers = byYear.get(y)!.size;
    const per = years.filter(x => x !== years[0]).map(x => `${x} ${[...byYear.get(x)!].filter(k => first.get(k) === x).length}`);
    return reply(`${fresh.length} new ${fresh.length === 1 ? pluralOf(who).replace(/ies$/, 'y').replace(/s$/, '') : pluralOf(who)} bought for the first time in ${y}, ${pct(buyers ? fresh.length / buyers : 0)} of the ${buyers} who bought that year.`, [
      fresh.length ? `${fresh.length <= 10 ? 'They are' : 'The first 10'}: ${list(fresh.slice(0, 10))}.` : '',
      per.length > 1 ? `New ones by year: ${per.join(', ')}.` : '',
      `New means the first year the ${who} appears in this data (${years[0]} onwards).`,
    ]);
  }
  if (years.length < 2) return reply(`Retention compares one year's ${pluralOf(who)} with the next, and the data only covers ${latest}.`, []);
  const rows = years.slice(1).map(y => { const before = byYear.get(y - 1); const now = byYear.get(y)!; const kept = before ? [...before].filter(k => now.has(k)).length : 0; return { y, base: before?.size ?? 0, kept }; }).filter(r => r.base > 0);
  if (!rows.length) return null;
  const last = rows[rows.length - 1];
  return reply(`${pct(last.kept / last.base)} of the ${last.base} ${pluralOf(who)} who bought in ${last.y - 1} bought again in ${last.y} (${last.kept} kept, ${last.base - last.kept} did not come back).`, [
    rows.length > 1 ? `Year by year: ${rows.map(r => `${r.y} ${pct(r.kept / r.base)}`).join(', ')}.` : '',
    `Retention here is the share of one year's buyers who bought again the next year.`,
  ]);
}

// ── moving average ──────────────────────────────────────────────────────

const MOVING = /\b(?:moving|rolling|running)\s+(?:average|avg|mean)\b|\b(\d+)[\s-]*(?:month|mo)s?\s+(?:moving|rolling)\s+(?:average|avg|mean)\b/i;

function movingAverage(c: Ctx, q: string): Reply | null {
  if (!MOVING.test(q)) return null;
  const d = dated(c), m = measureOf(c, q);
  if (!d || !m) return null;
  const w = Math.max(2, Math.min(24, +(/(\d+)[\s-]*(?:month|mo)/i.exec(q)?.[1] ?? 3)));
  const dv = c.ds.cols[d.index], vv = c.ds.cols[m.index];
  const tot = new Map<number, number>();
  let lo = Infinity, hi = -Infinity;
  for (let i = 0; i < c.ds.rowCount; i++) {
    const s = num(dv[i]), x = num(vv[i]);
    if (!Number.isFinite(s) || !Number.isFinite(x)) continue;
    const p = serialToParts(s), k = p.y * 12 + p.m - 1;
    tot.set(k, (tot.get(k) ?? 0) + x);
    if (k < lo) lo = k; if (k > hi) hi = k;
  }
  if (!Number.isFinite(lo) || hi - lo + 1 < w) return null;
  const months: { k: number; v: number }[] = [];
  for (let k = lo; k <= hi; k++) months.push({ k, v: tot.get(k) ?? 0 });
  const avg = months.map((_, i) => (i + 1 < w ? NaN : months.slice(i + 1 - w, i + 1).reduce((s, x) => s + x.v, 0) / w));
  const label = (k: number) => `${MONTHS[k % 12].slice(0, 3)} ${Math.floor(k / 12)}`;
  const f = (x: number) => fmt(c.model, ref(c, m), x);
  const li = months.length - 1, ago = li - 12;
  const yearAgo = ago >= 0 && Number.isFinite(avg[ago]) ? avg[ago] : NaN;
  const recent = months.map((x, i) => ({ k: x.k, a: avg[i] })).filter(x => Number.isFinite(x.a)).slice(-6);
  return reply(`The ${w}-month moving average of ${m.name} is ${f(avg[li])} in ${label(months[li].k)}${Number.isFinite(yearAgo) ? `, against ${f(yearAgo)} a year before (${change(yearAgo, avg[li])})` : ''}.`, [
    `Last ${recent.length} months: ${recent.map(x => `${label(x.k)} ${f(x.a)}`).join(', ')}.`,
    `Each figure is the average of that month's total ${m.name} and the ${w - 1} before it, which smooths out one-off spikes.`,
  ], { type: 'line', category: [{ table: c.id, column: d.name, dateLevel: 'month' }], values: [ref(c, m)], filters: [], format: { showLegend: true }, title: `${m.name} by month` });
}

// ── late shipping ────────────────────────────────────────────────────────

const LATE = /\b(?:late|delayed|overdue|on[\s-]?time|behind\s+schedule)\b.*\b(?:orders?|shipments?|deliver(?:y|ies)|shipped|shipping)\b|\b(?:orders?|shipments?|deliver(?:y|ies)|shipped|shipping)\b.*\b(?:late|delayed|overdue|on[\s-]?time)\b/i;

function late(c: Ctx, q: string): Reply | null {
  // a share, a split or a comparison of late deliveries is the analyst's (it knows scheduled days)
  if (!LATE.test(q) || /\b(?:by|per|across|%|percent(?:age)?|rate|share|compare|comparison|vs|versus|mode|modes|market|problem|why)\b|%/i.test(q)) return null;
  if (c.prof.columns.some(col => /schedul|promis|expected|target|sla\b|due/i.test(col.name))) return null;
  // a column that already says late or on time is the usual reading's job
  if (c.prof.columns.some(col => /late|delay|on[\s_-]?time|status/i.test(col.name)) || c.prof.dueDates.length) return null;
  const ds = c.ds;
  const order = c.prof.dates.find(x => /order|placed|created|purchase/i.test(x.name)) ?? c.prof.dates[0];
  const ship = c.prof.dates.find(x => x !== order && /ship|deliver|dispatch|sent/i.test(x.name));
  if (!order || !ship) return null;
  const days: number[] = [];
  for (let i = 0; i < ds.rowCount; i++) { const a = num(ds.cols[order.index][i]), b = num(ds.cols[ship.index][i]); if (Number.isFinite(a) && Number.isFinite(b)) days.push(Math.round(b - a)); }
  if (days.length < 5) return null;
  const s = [...days].sort((a, b) => a - b);
  const med = quantile(s, 0.5), p90 = quantile(s, 0.9);
  const cut = Math.max(med + 2, Math.ceil(p90));
  const slow = days.filter(x => x > Math.ceil(p90)).length;
  return reply(`The data has no promised or due date, so "late" cannot be judged exactly. Using the time from ${order.name} to ${ship.name} instead: half of the ${c.prof.subject.many} ship within ${med} day${med === 1 ? '' : 's'}, and ${slow.toLocaleString('en-US')} (${pct(slow / days.length)}) took more than ${Math.ceil(p90)} days, slower than 9 in 10.`, [
    `The fastest took ${s[0]} days and the slowest ${s[s.length - 1]}.`,
    s[0] < 0 ? `${days.filter(x => x < 0).length} have ${ship.name} before ${order.name}, which looks like a data error.` : '',
    `To check against a promise, add a due date column, or ask "orders taking more than ${cut} days to ship".`,
  ], undefined, 0.75);
}

/** The shape-of-the-numbers questions, or null to leave the question to the usual reading. */
export function statsAnswer(asked: string, model: Model): Reply | null {
  const q = asked.trim();
  if (!q || q.length > 200 || /\n/.test(q)) return null;
  // "make a histogram of sales", "add a chart of growth by region": a visual to build, not a question about the shape
  if (/^\s*(?:please\s+)?(?:make|create|build|add|draw|insert|plot|design)\b|\b(?:chart|graph|visual|dashboard|page|report)\b/i.test(q)) return null;
  const c = context(model, q);
  if (!c) return null;
  try {
    return topShare(c, q) ?? pareto(c, q) ?? outliers(c, q) ?? distribution(c, q) ?? seasonality(c, q) ?? weekend(c, q) ?? growthBy(c, q) ?? movers(c, q) ?? customers(c, q) ?? movingAverage(c, q) ?? late(c, q);
  } catch {
    return null;
  }
}
