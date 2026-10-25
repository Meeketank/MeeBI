// The deep look behind an answer: what an analyst does once the first number is on the table.
// For two numbers it tests the relationship (how strong, what shape, where it breaks even, whether
// it holds inside every group or is only a mix effect, whether a few rows drive it) and prices what
// acting on it is worth. For a number split by a column it says who leads and why (more rows or
// bigger rows), how concentrated it is, how sales turn into profit in each group, what goes with the
// weak spots, how each group is moving over time, and what to do. Every column is found by what it
// means, never by its name on one sheet, and every claim carries its numbers and its caveats.

import { Frame, correl, fmtMoney, fmtNum, fmtPct, groupBy, list, mean, plural, std, quantile, finite, yearOf, type Col } from './frame';
import { isShare } from './generic';
import { moneyOf, slicers, type Money } from './value';
import { discountShare } from './commerce';
import type { Analysis, Cell, ResultTable } from './types';
import { summarizeRanking, highLowSentence } from '../ranking';

const base = (f: Frame, intent: string, title: string, question: string): Analysis => ({
  intent, title, question, table: f.name, headline: '', findings: [], actions: [], tables: [], used: [], gaps: [], assumptions: [],
});
const pctCell = (x: number) => (isFinite(x) ? Math.round(x * 10000) / 10000 : null);
const numCell = (x: number) => (isFinite(x) ? Math.round(x * 100) / 100 : null);
const sumIdx = (idx: number[], v: ArrayLike<number>) => { let s = 0; for (const i of idx) if (isFinite(v[i])) s += v[i]; return s; };
const meanIdx = (idx: number[], v: ArrayLike<number>) => { let s = 0, n = 0; for (const i of idx) if (isFinite(v[i])) { s += v[i]; n++; } return n ? s / n : NaN; };
const pts = (x: number) => `${fmtNum(Math.abs(x) * 100, 1)} points`;

/** How a person says a correlation: "a strong negative" */
export function strengthOf(r: number): string {
  const a = Math.abs(r);
  return a < 0.1 ? 'almost no' : a < 0.3 ? 'a weak' : a < 0.5 ? 'a moderate' : a < 0.7 ? 'a strong' : 'a very strong';
}

/** Spearman's rank correlation: does one go up as the other goes up, whatever the shape. */
export function rankCorrel(a: ArrayLike<number>, b: ArrayLike<number>): number {
  const idx: number[] = [];
  for (let i = 0; i < a.length; i++) if (isFinite(a[i]) && isFinite(b[i])) idx.push(i);
  if (idx.length < 5) return NaN;
  const rank = (v: ArrayLike<number>) => {
    const o = idx.slice().sort((x, y) => v[x] - v[y]);
    const r = new Float64Array(a.length).fill(NaN);
    for (let k = 0; k < o.length;) {
      let j = k; while (j + 1 < o.length && v[o[j + 1]] === v[o[k]]) j++;
      for (let t = k; t <= j; t++) r[o[t]] = (k + j) / 2;
      k = j + 1;
    }
    return r;
  };
  return correl(rank(a), rank(b)).r;
}

/** Welch's t between two groups of rows: how far apart their means are, against the noise. */
function welch(a: number[], b: number[]): number {
  if (a.length < 3 || b.length < 3) return NaN;
  const ma = mean(a), mb = mean(b), sa = std(a), sb = std(b);
  const se = Math.sqrt(sa * sa / a.length + sb * sb / b.length);
  return se ? (ma - mb) / se : NaN;
}

/** A number the way a report shows it: money short (1.29M), a share as a percent. */
function showFor(f: Frame, c: Col): (v: number) => string {
  if (isShare(f, c) || c.ratio || c.p.kind === 'percent') return v => fmtPct(v);
  if (c.p.binary) return v => fmtPct(v);
  return v => (Math.abs(v) >= 10000 ? fmtMoney(v) : fmtNum(v));
}

/** A group's value for a column: a ratio of totals, its own rule, an average, or a total. */
function valueOver(f: Frame, c: Col, idx: number[], how: 'sum' | 'avg'): number {
  if (c.ratio) { const a = sumIdx(idx, f.num(c.ratio.num)), b = sumIdx(idx, f.num(c.ratio.den)); return b ? a / b : NaN; }
  if (c.combine) return c.combine(idx);
  return how === 'avg' ? meanIdx(idx, f.num(c)) : sumIdx(idx, f.num(c));
}

/** Is this column summed (sales, units) or averaged (rates, scores, days)? */
function howOf(f: Frame, c: Col): 'sum' | 'avg' {
  if (c.ratio || c.combine || c.p.binary || isShare(f, c)) return 'avg';
  if (c.p.agg === 'avg' || c.p.kind === 'percent' || c.p.kind === 'rate' || c.p.kind === 'score') return 'avg';
  const k = f.conceptOf(c);
  if (k && ['satisfaction', 'rating', 'engagement', 'performance', 'age', 'tenure', 'experience', 'distance', 'unitPrice', 'discount'].includes(k)) return 'avg';
  return 'sum';
}

/** A lever a manager can set (discount, price, cost, shipping, training): worth a cap or a test. */
function isLever(f: Frame, c: Col): boolean {
  const k = f.conceptOf(c) ?? '';
  return ['discount', 'unitPrice', 'shipCost', 'cost', 'training', 'trainingCost', 'salaryHike', 'bonus', 'overtime'].includes(k) || /discount|rebate|markdown|price|cost|spend|promo/i.test(c.name);
}

/** Does the outcome measure profitability (profit, a margin)? */
function profitLike(f: Frame, c: Col, mo: Money | null): boolean {
  if (!mo) return false;
  return c === mo.profit || c.ratio?.num === mo.profit || ['profit', 'margin'].includes(f.conceptOf(c) ?? '');
}

interface Band { label: string; idx: number[]; lo: number; hi: number }

/** Bands of a number: its own values when there are only a few, ten-point steps for a share, else fifths. */
function bandsOf(f: Frame, c: Col, v: Float64Array): Band[] {
  const rows: number[] = []; for (let i = 0; i < f.n; i++) if (isFinite(v[i])) rows.push(i);
  if (rows.length < 10) return [];
  const share = isShare(f, c) || f.conceptOf(c) === 'discount';
  const show = share ? (x: number) => fmtPct(x, Math.round(x * 1000) % 10 ? 1 : 0) : (x: number) => fmtNum(x);
  const distinct = [...new Set(rows.map(i => Math.round(v[i] * 1e6) / 1e6))].sort((a, b) => a - b);
  let out: Band[];
  if (distinct.length <= 8) {
    out = distinct.map(d => ({ label: share && d === 0 ? 'None (0%)' : show(d), idx: [], lo: d, hi: d }));
    for (const i of rows) { const d = Math.round(v[i] * 1e6) / 1e6; out[distinct.indexOf(d)].idx.push(i); }
  } else if (share && distinct[distinct.length - 1] <= 1.0001) {
    const edges = [0, 0.1, 0.2, 0.3, 0.4, 0.5, 0.6, 0.8, 1.0001];
    out = [{ label: 'None (0%)', idx: [], lo: 0, hi: 0 }];
    for (let k = 0; k + 1 < edges.length; k++) out.push({ label: `${fmtPct(edges[k], 0)} to ${fmtPct(Math.min(1, edges[k + 1]), 0)}`, idx: [], lo: edges[k], hi: edges[k + 1] });
    for (const i of rows) {
      const x = v[i];
      if (x <= 1e-9) { out[0].idx.push(i); continue; }
      const b = out.slice(1).find(o => x > o.lo - 1e-9 && x <= o.hi + 1e-9) ?? out[out.length - 1];
      b.idx.push(i);
    }
  } else {
    const sorted = rows.map(i => v[i]).sort((a, b) => a - b);
    const cuts = [0.2, 0.4, 0.6, 0.8].map(q => quantile(sorted, q));
    const edges = [sorted[0], ...cuts, sorted[sorted.length - 1]].filter((x, i, a) => i === 0 || x > a[i - 1]);
    out = [];
    for (let k = 0; k + 1 < edges.length; k++) out.push({ label: `${show(edges[k])} to ${show(edges[k + 1])}`, idx: [], lo: edges[k], hi: edges[k + 1] });
    for (const i of rows) { const x = v[i]; const b = out.find((o, k) => (k === 0 ? x <= o.hi : x > o.lo && x <= o.hi)) ?? out[out.length - 1]; b.idx.push(i); }
  }
  const minN = Math.max(3, Math.round(rows.length * 0.01));
  return out.filter(b => b.idx.length >= minN);
}

/** The date a table is read over time by, if any. */
function dateOf(f: Frame): Col | undefined {
  const d = f.find('orderDate');
  if (d && d.p.role === 'date') return d;
  const t = f.profile.trendDate;
  return t ? f.col(t.name) : undefined;
}

// ── two columns: how they move together ─────────────────────────────────────

/** Does X go with Y? Strength, shape, break-even, whether it holds in every group, and what it is worth. */
export function relateDeep(f: Frame, x: Col, y: Col, q: string): Analysis | null {
  const xNum = x.p.role === 'measure', yNum = y.p.role === 'measure' || y.p.binary;
  if (xNum && yNum) return twoNumbers(f, x, y, q);
  if (!xNum && yNum) return numberByGroup(f, x, y, q);
  if (xNum && !yNum) return numberByGroup(f, y, x, q);
  return twoGroups(f, x, y, q);
}

function yesNoLead(q: string, r: number): string {
  if (!/^\s*(is|are|does|do|did|was|were|can|could|has|have|will|would)\b/i.test(q) || !isFinite(r)) return '';
  const tail = q.replace(/^.*?\b(associated|linked|related|tied|connected|correlated|affect\w*|impact\w*|influenc\w*|lead\w*\s+to|caus\w*|go\w*\s+with|mean\w*)\b/i, '');
  const down = /\b(lower|less|fewer|reduc\w*|decreas\w*|drop\w*|fall\w*|hurt\w*|worse|damag\w*|eros\w*|erod\w*|negative\w*|weak\w*|destroy\w*|kill\w*|cut\w*|loss\w*|los(e|ing))\b/i.test(tail);
  const up = /\b(higher|more|increas\w*|rais\w*|boost\w*|better|improv\w*|positive\w*|grow\w*|strong\w*)\b/i.test(tail);
  const expect = down && !up ? -1 : up && !down ? 1 : 0;
  const a = Math.abs(r);
  if (a < 0.1) return 'No, not in any way that matters. ';
  if (expect === 0) return a >= 0.3 ? 'Yes. ' : 'Only weakly. ';
  if (Math.sign(r) !== expect) return 'No, it is the other way round. ';
  return a >= 0.3 ? 'Yes. ' : 'Yes, but only weakly. ';
}

function twoNumbers(f: Frame, x: Col, y: Col, q: string): Analysis | null {
  const mo0 = moneyOf(f);
  const mo = Array.isArray(mo0) ? null : mo0;
  const xv = f.conceptOf(x) === 'discount' && !x.virtual ? discountShare(f, x) : f.num(x);
  const yv = f.num(y);
  const { r, n } = correl(xv, yv);
  if (n < 10 || !isFinite(r)) return null;
  f.note('first', x.name); f.note('second', y.name);
  const rho = rankCorrel(xv, yv);
  const showX = showFor(f, x);
  // profitability is judged on the margin of each band (total profit over total sales), the way a P&L reads
  const money = profitLike(f, y, mo) && mo && x !== mo.sales;
  const yShow = showFor(f, y);
  const yHow = howOf(f, y);
  const metricName = money ? 'margin' : y.p.binary ? `${y.name} rate` : yHow === 'avg' ? `average ${y.name}` : `${y.name} per row`;
  const bands = bandsOf(f, x, xv).map(b => {
    const s = mo ? sumIdx(b.idx, mo.sv) : NaN, p = mo ? sumIdx(b.idx, mo.pv) : NaN;
    const m = money ? (s ? p / s : NaN) : (y.ratio || y.combine) ? valueOver(f, y, b.idx, 'avg') : meanIdx(b.idx, yv);
    const loss = mo ? b.idx.filter(i => mo.pv[i] < 0).length / b.idx.length : NaN;
    return { ...b, n: b.idx.length, s, p, m, loss, xm: meanIdx(b.idx, xv) };
  });
  const a = base(f, 'relation', `${x.name} and ${y.name}`, q);
  const metricShow = money ? (v: number) => fmtPct(v) : yShow;
  const first = bands[0], last = bands[bands.length - 1];
  // a yes/no outcome (returned, left): a small correlation can still hide a rate that doubles
  const rateY = !money && (y.p.binary || isShare(f, y) || !!y.ratio);
  const stepOf = (d: number) => (money || rateY ? pts(d) : yShow(Math.abs(d)));
  let rateLift = NaN, rateZ = NaN;
  let loRate = NaN, hiRate = NaN, cutX = NaN;
  if (y.p.binary) {
    // rows with less of X against rows with more of it: the rate in each half, and whether the gap is chance
    const xsSorted = finite(xv).sort((p, c) => p - c);
    cutX = quantile(xsSorted, 0.5);
    const lo: number[] = [], hi: number[] = [];
    for (let i = 0; i < f.n; i++) if (isFinite(xv[i]) && isFinite(yv[i])) (xv[i] <= cutX ? lo : hi).push(yv[i]);
    if (lo.length >= 10 && hi.length >= 10) {
      const p1 = mean(lo), p2 = mean(hi), n1 = lo.length, n2 = hi.length, pp = (p1 * n1 + p2 * n2) / (n1 + n2);
      const se = Math.sqrt(pp * (1 - pp) * (1 / n1 + 1 / n2));
      rateZ = se ? (p2 - p1) / se : NaN;
      rateLift = p1 > 0 ? p2 / p1 : NaN;
      loRate = p1; hiRate = p2;
    }
  }
  const rateMatters = isFinite(rateZ) && Math.abs(rateZ) >= 2 && isFinite(rateLift) && (rateLift >= 1.3 || rateLift <= 0.77);
  // for profitability the link that matters is with margin (a big sale has more of everything)
  const rEff = money && mo ? correl(xv, mo.rowMargin).r : r;
  let lead = yesNoLead(q, rEff);
  if (rateMatters) lead = yesNoLead(q, Math.sign(hiRate - loRate) * 0.35);
  const dir = r >= 0 ? 'higher' : 'lower';
  const shape = bands.length >= 3 ? (() => {
    let down = 0, up = 0;
    for (let k = 1; k < bands.length; k++) { if (bands[k].m < bands[k - 1].m) down++; else if (bands[k].m > bands[k - 1].m) up++; }
    return down === bands.length - 1 ? 'falls at every step' : up === bands.length - 1 ? 'rises at every step' : down > up ? 'mostly falls' : up > down ? 'mostly rises' : 'moves up and down';
  })() : '';
  if (y.p.binary && isFinite(rateZ)) {
    // a yes/no outcome reads best as two rates side by side
    a.headline = `${lead}Rows with more ${x.name} have a ${hiRate >= loRate ? 'higher' : 'lower'} ${y.name} rate: ${fmtPct(hiRate)} above ${showX(cutX)} against ${fmtPct(loRate)} at or below it, ${fmtNum(rateLift, 2)} times as ${hiRate >= loRate ? 'high' : 'low'}${Math.abs(rateZ) >= 2 ? ', a gap too big to be chance' : ', a gap within what chance gives'} (z about ${fmtNum(Math.abs(rateZ), 1)}).`;
    if (first && last && first !== last) a.headline += ` Across the bands it goes from ${fmtPct(first.m)} at ${first.label} to ${fmtPct(last.m)} at ${last.label}.`;
    a.headline += ` Still, ${x.name} explains only a small part of which rows have ${y.name} (correlation ${fmtNum(r, 2)}).`;
  } else if (money && mo && y === mo.profit && Math.abs(correl(xv, mo.rowMargin).r) < 0.1 && Math.abs(r) >= 0.2 && Math.abs(correl(xv, mo.sv).r) >= 0.5) {
    // both grow with the size of the sale: the link with profit is size, not the lever
    const rm = correl(xv, mo.rowMargin).r, rs = correl(xv, mo.sv).r;
    a.headline = `Not on margin. ${x.name} and ${y.name} rise together (correlation ${fmtNum(r, 2)}) only because bigger sales carry more of both: ${x.name} tracks ${mo.sales.name} closely (correlation ${fmtNum(rs, 2)}). Against margin, the share of each sale kept, ${x.name} barely moves (correlation ${fmtNum(rm, 2)}).`;
    if (first && last && first !== last) a.headline += ` Margin is ${fmtPct(first.m)} at ${first.label} and ${fmtPct(last.m)} at ${last.label}.`;
  } else {
    a.headline = `${lead}${x.name} and ${y.name} have ${strengthOf(r)} ${r >= 0 ? 'positive' : 'negative'} relationship (correlation ${fmtNum(r, 2)} over ${n.toLocaleString('en-US')} rows)${Math.abs(r) >= 0.1 ? `: where ${x.name} is higher, ${y.name} tends to be ${dir}` : ''}.`;
    if (first && last && first !== last) a.headline += ` ${money ? 'Profit margin' : cap(metricName)} goes from ${metricShow(first.m)} at ${first.label} to ${metricShow(last.m)} at ${last.label}${shape ? ` and ${shape} in between` : ''}.`;
  }
  if (isFinite(rateZ) && !y.p.binary) a.findings.push(`Split at the middle ${x.name} (${showX(cutX)}): rows at or below it have a ${fmtPct(loRate)} ${y.name} rate and rows above it ${fmtPct(hiRate)}. ${Math.abs(rateZ) >= 2 ? `That gap is too big to be chance (z about ${fmtNum(Math.abs(rateZ), 1)}).` : `That gap is within what chance gives (z about ${fmtNum(Math.abs(rateZ), 1)}, under 2), so the ups and downs across the bands are mostly noise.`}`);

  // 1. how much of the story it tells, and whether the shape is steady
  const rr = r * r;
  a.findings.push(`${x.name} on its own accounts for about ${fmtPct(rr, 0)} of the row to row differences in ${y.name}${rr < 0.1 ? ', so other things explain most of it' : rr < 0.35 ? ', so it matters but other things matter more' : ', so it is one of the main forces behind it'}. The rank correlation is ${fmtNum(rho, 2)}${isFinite(rho) && Math.abs(rho) > Math.abs(r) + 0.1 ? ', stronger than the straight-line one, so the link is steady in direction but not in a straight line' : isFinite(rho) && Math.abs(rho) + 0.1 < Math.abs(r) ? ', weaker than the straight-line one, so a few large rows pull the line' : ', so the direction is the same however it is measured'}.`);
  // 2. where it turns: the steepest step and where money starts to be lost
  if (bands.length >= 3) {
    let k0 = 1; for (let k = 2; k < bands.length; k++) if (Math.abs(bands[k].m - bands[k - 1].m) > Math.abs(bands[k0].m - bands[k0 - 1].m)) k0 = k;
    const step = bands[k0].m - bands[k0 - 1].m;
    a.findings.push(`The biggest change comes between ${bands[k0 - 1].label} and ${bands[k0].label}: ${metricName} ${step < 0 ? 'drops' : 'rises'} by ${stepOf(step)} (${metricShow(bands[k0 - 1].m)} to ${metricShow(bands[k0].m)}).`);
    const be = money ? bands.findIndex(b => b.m < 0) : -1;
    if (be > 0) a.findings.push(`Break-even point: from ${bands[be].label} onward the business loses money on average (${fmtPct(bands[be].m)} margin), and ${fmtPct(bands[be].loss, 0)} of rows in that band are loss-making against ${fmtPct(bands[0].loss, 0)} at ${bands[0].label}.`);
    else if (money && mo && last.loss > first.loss + 0.05) a.findings.push(`Loss-making rows rise from ${fmtPct(first.loss, 0)} at ${first.label} to ${fmtPct(last.loss, 0)} at ${last.label}.`);
  }
  // 3. the slope in plain words
  if (bands.length >= 3) {
    const xs = bands.map(b => b.xm), ms = bands.map(b => b.m), ws = bands.map(b => b.n);
    const W = ws.reduce((s, w) => s + w, 0), mx = xs.reduce((s, v, i) => s + v * ws[i], 0) / W, my = ms.reduce((s, v, i) => s + (isFinite(v) ? v : 0) * ws[i], 0) / W;
    let cv = 0, vx = 0; xs.forEach((v, i) => { if (isFinite(ms[i])) { cv += ws[i] * (v - mx) * (ms[i] - my); vx += ws[i] * (v - mx) ** 2; } });
    const slope = vx ? cv / vx : NaN;
    if (isFinite(slope) && Math.abs(rEff) >= 0.1) {
      const shareX = isShare(f, x) || f.conceptOf(x) === 'discount';
      const step = shareX ? 0.05 : (std(finite(xv)) || 1);
      a.findings.push(`Rule of thumb: every ${shareX ? '5 more points' : `extra ${showX(step)}`} of ${x.name} goes with ${stepOf(slope * step)} ${slope < 0 ? 'less' : 'more'} ${metricName}.`);
    }
  }
  // 4. does it hold inside each group, or is it a mix effect (Simpson's paradox)?
  const minN = Math.max(15, Math.round(f.n * 0.02));
  const outcome = money && mo ? mo.rowMargin : yv;
  const rAll = correl(xv, outcome).r;
  const within: { col: Col; rows: { label: string; n: number; r: number; xm: number; m: number }[] }[] = [];
  for (const s of slicers(f, [x, y]).filter(c => c.p.distinct <= 15).slice(0, 4)) {
    const rows = groupBy(f, s).filter(g => g.idx.length >= minN).map(g => {
      const mask = new Uint8Array(f.n); for (const i of g.idx) mask[i] = 1;
      return { label: g.label, n: g.idx.length, r: correl(xv, outcome, mask).r, xm: meanIdx(g.idx, xv), m: money && mo ? sumIdx(g.idx, mo.pv) / (sumIdx(g.idx, mo.sv) || NaN) : valueOver(f, y, g.idx, yHow === 'avg' ? 'avg' : 'avg') };
    }).filter(g => isFinite(g.r));
    if (rows.length >= 2) within.push({ col: s, rows });
  }
  if (within.length && Math.abs(rAll) >= 0.1) {
    const w = within[0];
    const same = w.rows.filter(g => Math.sign(g.r) === Math.sign(rAll) && Math.abs(g.r) >= 0.1);
    const lo = w.rows.reduce((p, c) => (Math.abs(c.r) < Math.abs(p.r) ? c : p)), hi = w.rows.reduce((p, c) => (Math.abs(c.r) > Math.abs(p.r) ? c : p));
    if (same.length === w.rows.length) a.findings.push(`It is not a mix effect: the link holds inside every ${w.col.name} on its own, from ${fmtNum(lo.r, 2)} in ${lo.label} to ${fmtNum(hi.r, 2)} in ${hi.label}.`);
    else {
      const against = w.rows.filter(g => Math.sign(g.r) !== Math.sign(rAll) && Math.abs(g.r) >= 0.1);
      a.findings.push(against.length
        ? `Watch out, the overall pattern hides a split: inside ${list(against.map(g => g.label))} (${w.col.name}) it runs the other way (correlation ${list(against.map(g => fmtNum(g.r, 2)))}). Looking only at the total would mislead here.`
        : `The link is not the same everywhere: it holds in ${list(same.map(g => g.label))} but is close to zero in ${list(w.rows.filter(g => !same.includes(g)).map(g => g.label))} (${w.col.name}).`);
    }
    const flips = within.slice(1).filter(ww => ww.rows.filter(g => Math.sign(g.r) === Math.sign(rAll)).length < ww.rows.length / 2);
    for (const ww of flips.slice(0, 1)) a.findings.push(`Inside most ${ww.col.name} groups the direction reverses, a Simpson's paradox: the overall line is driven by which ${ww.col.name} has more ${x.name}, not by ${x.name} itself.`);
    a.tables.push({ title: `Does it hold inside each ${w.col.name}?`, headers: [w.col.name, 'Rows', `Average ${x.name}`, money ? 'Margin' : cap(metricName), 'Correlation inside the group'], rows: w.rows.map(g => [g.label, g.n, isShare(f, x) || f.conceptOf(x) === 'discount' ? pctCell(g.xm) : numCell(g.xm), money ? pctCell(g.m) : numCell(g.m), numCell(g.r)] as Cell[]), formats: [undefined, '#,##0', isShare(f, x) || f.conceptOf(x) === 'discount' ? '0.0%' : '#,##0.##', money || isShare(f, y) ? '0.0%' : '#,##0.##', '0.00'], chart: { label: 0, value: 4, type: 'bar' } });
  }
  // 5. who gets the most of X: a likely confounder, and where it bites hardest
  if (within.length) {
    const best = within.map(w => { const xs = w.rows.map(g => g.xm).filter(isFinite); return { w, gap: Math.max(...xs) - Math.min(...xs) }; }).sort((p, c) => c.gap - p.gap)[0];
    const sorted = best.w.rows.slice().sort((p, c) => c.xm - p.xm);
    const top = sorted[0], restIdx = sorted.slice(1);
    const restX = restIdx.reduce((s, g) => s + g.xm * g.n, 0) / Math.max(1, restIdx.reduce((s, g) => s + g.n, 0));
    if (top && isFinite(restX) && Math.abs(top.xm - restX) > Math.abs(restX) * 0.15) {
      a.findings.push(`${x.name} is not spread evenly: ${top.label} (${best.w.col.name}) averages ${showX(top.xm)} against ${showX(restX)} for the rest, and its ${money ? 'margin' : metricName} is ${metricShow(top.m)}. Part of what looks like a ${x.name} effect could be a ${best.w.col.name} effect, which is why the check inside each group above matters.`);
    }
    const worst = within[0].rows.slice().sort((p, c) => p.r * Math.sign(rAll || 1) - c.r * Math.sign(rAll || 1))[0];
    if (worst && Math.abs(worst.r) >= 0.3 && within[0].rows.length >= 3) a.findings.push(`It bites hardest in ${worst.label} (${within[0].col.name}), where the correlation is ${fmtNum(worst.r, 2)}.`);
  }
  // 6. is it a few extreme rows?
  const sd = std(yv), my = mean(yv);
  if (sd > 0) {
    const keep = new Uint8Array(f.n); let cut = 0;
    for (let i = 0; i < f.n; i++) { const z = Math.abs((yv[i] - my) / sd); if (isFinite(z) && z > 3) cut++; else keep[i] = 1; }
    if (cut > 0) {
      const r2 = correl(xv, yv, keep).r;
      a.findings.push(`Without the ${plural(cut, 'most extreme row')} of ${y.name} the correlation is ${fmtNum(r2, 2)}${Math.abs(r2 - r) < 0.1 ? ', so the pattern is not down to a few outliers' : `, ${Math.abs(r2) < Math.abs(r) ? 'weaker, so a handful of big rows drive much of it' : 'stronger, so a few unusual rows were hiding it'}`}.`);
    }
  }
  // 7. the trade-off: does X buy volume?
  if (mo && x !== mo.sales && y !== mo.sales) {
    const rs = correl(xv, mo.sv).r;
    if (isFinite(rs) && Math.abs(rs) >= 0.1) a.findings.push(rs > 0
      ? (r < 0 ? `There is a trade-off: rows with more ${x.name} also tend to be bigger sales (correlation ${fmtNum(rs, 2)}), so some of the lost ${money ? 'margin' : y.name} is buying volume.` : `Rows with more ${x.name} also tend to be bigger sales (correlation ${fmtNum(rs, 2)}), so the size of the sale sits behind part of this link.`)
      : `${x.name} does not buy volume: rows with more of it are, if anything, smaller sales (correlation ${fmtNum(rs, 2)}).`);
    else if (isFinite(rs)) a.findings.push(`${x.name} does not buy volume: the size of a sale barely moves with it (correlation ${fmtNum(rs, 2)}).`);
  }
  // the bands, drawn
  a.tables.unshift({
    title: money ? `Margin by ${x.name} band` : `${cap(metricName)} by ${x.name} band`,
    headers: [`${x.name} band`, 'Rows', `Average ${x.name}`, ...(mo ? [mo.sales.name, mo.profit.name] : []), money ? 'Margin' : cap(metricName), ...(mo ? ['Loss-making rows'] : [])],
    rows: bands.map(b => [b.label, b.n, isShare(f, x) || f.conceptOf(x) === 'discount' ? pctCell(b.xm) : numCell(b.xm), ...(mo ? [numCell(b.s), numCell(b.p)] : []), money || isShare(f, y) || y.p.binary ? pctCell(b.m) : numCell(b.m), ...(mo ? [pctCell(b.loss)] : [])] as Cell[]),
    formats: [undefined, '#,##0', isShare(f, x) || f.conceptOf(x) === 'discount' ? '0.0%' : '#,##0.##', ...(mo ? ['#,##0', '#,##0'] : []), money || isShare(f, y) || y.p.binary ? '0.0%' : '#,##0.##', ...(mo ? ['0.0%'] : [])],
    chart: { label: 0, value: mo ? 5 : 3, type: 'column' },
  });

  // what to do
  const harmful = money ? r < -0.1 || (bands.length >= 2 && last.m < first.m - 0.02) : false;
  if (money && mo && harmful && isLever(f, x) && bands.length >= 3) {
    const ok = Math.max(0, mo.M / 2);
    let capK = -1; for (let k = 0; k < bands.length; k++) { if (bands[k].m >= ok) capK = k; else break; }
    if (capK >= 0 && capK < bands.length - 1) {
      const above = bands.slice(capK + 1), capM = bands[capK].m;
      const sAbove = above.reduce((s, b) => s + b.s, 0);
      const gain = above.reduce((s, b) => s + b.s * (capM - b.m), 0);
      const shareOf = mo.S ? sAbove / mo.S : NaN;
      a.actions.push(`Cap ${x.name} at the top of the ${bands[capK].label} band. Rows above it are ${fmtPct(shareOf, 0)} of ${mo.sales.name} and earn ${fmtPct(above.reduce((s, b) => s + b.p, 0) / (sAbove || NaN))} margin against ${fmtPct(capM)} at the cap. Bringing them to the cap's margin is worth about ${fmtMoney(gain)} of ${mo.profit.name}, ${pts(gain / mo.S)} on the overall ${fmtPct(mo.M)} margin, if the same sales held.`);
      a.assumptions.push(`The cap estimate keeps the same sales; deeper ${x.name} may have won some of that volume, so treat it as the upper end.`);
    }
  }
  if (within.length) {
    const w = within[0];
    const target = w.rows.slice().sort((p, c) => (money ? p.m - c.m : 0) || c.xm - p.xm)[0];
    if (target && harmful) a.actions.push(`Start with ${target.label} (${w.col.name}): ${money ? `${fmtPct(target.m)} margin` : `${metricName} ${metricShow(target.m)}`} with ${x.name} averaging ${showX(target.xm)}. Ask for approval above the cap there first.`);
  }
  if (Math.abs(rEff) >= 0.1 || rateMatters) a.actions.push(`Test it before rolling it out: change ${x.name} for one group for a few weeks, keep a similar group as it is, and compare ${money ? 'margin and sales' : y.name}. That separates cause from coincidence.`);
  a.actions.push(`Track it: put ${money ? 'margin' : y.name} against ${x.name} on the dashboard (a scatter with one dot per product or customer, sized by ${mo ? mo.sales.name : 'rows'}) so drift shows up early.`);
  a.assumptions.push(`A correlation shows the two move together, not that one causes the other; ${within.length ? `the check inside each ${within[0].col.name} rules out that one mix, not every other factor` : 'other factors can explain both'}.`);
  if (money) a.assumptions.push(`Margin for a band is its total ${mo!.profit.name} divided by its total ${mo!.sales.name}, so a big sale weighs more than a small one.`);
  a.used = f.usedColumns();
  return a;
}

/** A number compared across groups: how far apart, whether that is more than noise, and whether it holds inside other groups. */
function numberByGroup(f: Frame, g: Col, y: Col, q: string): Analysis | null {
  const yv = f.num(y);
  const how = howOf(f, y);
  const show = showFor(f, y);
  const gs = groupBy(f, g).filter(x => x.idx.length >= 3).slice(0, 30);
  if (gs.length < 2) return null;
  f.note('group', g.name); f.note('measure', y.name);
  const all = Array.from({ length: f.n }, (_, i) => i);
  const overall = valueOver(f, y, all, 'avg');
  const rows = gs.map(x => ({ label: x.label, idx: x.idx, n: x.idx.length, v: valueOver(f, y, x.idx, 'avg'), tot: how === 'sum' ? sumIdx(x.idx, yv) : NaN })).filter(x => isFinite(x.v)).sort((a, b) => b.v - a.v);
  if (rows.length < 2) return null;
  // share of the spread the groups explain (eta squared)
  let between = 0, total = 0; const my = mean(yv);
  for (const x of rows) { const m = meanIdx(x.idx, yv); if (isFinite(m)) between += x.n * (m - my) ** 2; }
  for (let i = 0; i < f.n; i++) if (isFinite(yv[i])) total += (yv[i] - my) ** 2;
  const eta2 = total ? between / total : 0;
  const hi = rows[0], lo = rows[rows.length - 1];
  const t = welch(hi.idx.map(i => yv[i]).filter(isFinite), lo.idx.map(i => yv[i]).filter(isFinite));
  const real = isFinite(t) && Math.abs(t) >= 2;
  const a = base(f, 'relation', `${y.name} across ${g.name}`, q);
  const gap = hi.v - lo.v;
  const rel = lo.v ? gap / Math.abs(lo.v) : NaN;
  const lead = /^\s*(is|are|does|do|did|was|were|can|has|have)\b/i.test(q) ? (eta2 >= 0.02 && real ? 'Yes. ' : 'Not much. ') : '';
  a.headline = `${lead}${how === 'avg' ? 'Average ' : ''}${y.name} ${eta2 >= 0.06 ? 'differs clearly' : eta2 >= 0.01 ? 'differs a little' : 'barely differs'} by ${g.name}: highest in ${hi.label} (${show(hi.v)}) and lowest in ${lo.label} (${show(lo.v)}), against ${show(overall)} overall.`;
  a.findings.push(`${g.name} explains about ${fmtPct(eta2, 0)} of the row to row differences in ${y.name}${eta2 < 0.02 ? ', so it is not what sets rows apart' : eta2 < 0.1 ? ', a real but modest part' : ', a large part'}.`);
  a.findings.push(`The gap between ${hi.label} and ${lo.label} is ${isShare(f, y) || y.p.binary || y.ratio ? pts(gap) : show(gap)}${isFinite(rel) && !(isShare(f, y) || y.p.binary || y.ratio) ? ` (${fmtPct(rel, 0)} more)` : ''}, ${real ? `well beyond what chance would give with ${plural(hi.n, 'row')} and ${plural(lo.n, 'row')} (t about ${fmtNum(Math.abs(t), 1)})` : `small next to the spread inside each group, so it could be chance (t about ${fmtNum(Math.abs(t), 1)})`}.`);
  // is the order the same inside another split?
  const other = slicers(f, [g, y]).filter(c => c.p.distinct <= 10)[0];
  if (other) {
    const subs = groupBy(f, other).filter(s => s.idx.length >= Math.max(20, rows.length * 5));
    let holds = 0; const fails: string[] = [];
    for (const s of subs) {
      const mask = new Set(s.idx);
      const vh = valueOver(f, y, hi.idx.filter(i => mask.has(i)), 'avg'), vl = valueOver(f, y, lo.idx.filter(i => mask.has(i)), 'avg');
      if (!isFinite(vh) || !isFinite(vl)) continue;
      if (vh >= vl) holds++; else fails.push(s.label);
    }
    if (holds + fails.length >= 2) a.findings.push(fails.length ? `The order is not stable: inside ${list(fails)} (${other.name}), ${lo.label} actually beats ${hi.label}, so the overall gap partly reflects the ${other.name} mix.` : `It holds inside every ${other.name}: ${hi.label} beats ${lo.label} in all ${holds} of them, so it is not a ${other.name} mix effect.`);
  }
  const mo0 = moneyOf(f); const mo = Array.isArray(mo0) ? null : mo0;
  if (mo && y !== mo.sales && y !== mo.profit && !y.ratio) {
    const m = (idx: number[]) => sumIdx(idx, mo.pv) / (sumIdx(idx, mo.sv) || NaN);
    a.findings.push(`On money: ${hi.label} earns ${fmtPct(m(hi.idx))} margin and ${lo.label} ${fmtPct(m(lo.idx))}, against ${fmtPct(mo.M)} overall.`);
  }
  a.tables.push({ title: `${y.name} by ${g.name}`, headers: [g.name, 'Rows', how === 'avg' || y.ratio ? (y.ratio ? y.name : `Average ${y.name}`) : `Average ${y.name}`, 'Against overall'], rows: rows.map(x => [x.label, x.n, isShare(f, y) || y.p.binary || y.ratio ? pctCell(x.v) : numCell(x.v), numCell(overall ? x.v / overall : NaN)] as Cell[]), formats: [undefined, '#,##0', isShare(f, y) || y.p.binary || y.ratio ? '0.0%' : '#,##0.##', '0.00"x"'], chart: { label: 0, value: 2, type: 'bar' } });
  if (real && eta2 >= 0.01) {
    a.actions.push(`Find out what ${hi.label} does differently and copy it to ${lo.label}: the gap is ${isShare(f, y) || y.p.binary || y.ratio ? pts(gap) : show(gap)} and it is more than noise.`);
    if (how === 'sum' && isFinite(lo.v)) a.actions.push(`Size of the prize: if ${lo.label} matched the overall average, it would add about ${show((overall - lo.v) * lo.n)} of ${y.name}.`);
  } else a.actions.push(`Do not set policy by ${g.name} on this alone: the differences are small next to the spread inside each group. Look at what drives ${y.name} instead.`);
  a.assumptions.push(`${g.name} values with fewer than 3 rows are left out. The t figure compares the top and bottom groups; above 2 is unlikely to be chance.`);
  a.used = f.usedColumns();
  return a;
}

/** Two sets of groups: which combinations happen more often than chance (Cramér's V and lift). */
function twoGroups(f: Frame, x: Col, y: Col, q: string): Analysis | null {
  const xs = groupBy(f, x).slice(0, 15), ys = groupBy(f, y).slice(0, 8);
  if (xs.length < 2 || ys.length < 2) return null;
  const yt = f.txt(y);
  const N = xs.reduce((s, g) => s + g.idx.length, 0);
  const colN = ys.map(h => xs.reduce((s, g) => s + g.idx.filter(i => yt[i] === h.label).length, 0));
  let chi = 0; const lifts: { x: string; y: string; lift: number; k: number; share: number }[] = [];
  for (const g of xs) ys.forEach((h, j) => {
    const k = g.idx.filter(i => yt[i] === h.label).length;
    const e = g.idx.length * colN[j] / N;
    if (e > 0) chi += (k - e) ** 2 / e;
    if (k >= 5 && e > 0) lifts.push({ x: g.label, y: h.label, lift: k / e, k, share: k / g.idx.length });
  });
  const v = Math.sqrt(chi / (N * Math.max(1, Math.min(xs.length, ys.length) - 1)));
  f.note('first', x.name); f.note('second', y.name);
  const a = base(f, 'relation', `${x.name} and ${y.name}`, q);
  lifts.sort((p, c) => c.lift - p.lift);
  const top = lifts[0];
  a.headline = `${x.name} and ${y.name} have ${strengthOf(v).replace('a ', 'a ')} link (Cramér's V ${fmtNum(v, 2)}, 0 is none and 1 is total)${top && top.lift >= 1.2 ? `. The standout: ${top.y} makes up ${fmtPct(top.share, 0)} of ${top.x}, ${fmtNum(top.lift, 2)} times what you would expect` : ''}.`;
  for (const l of lifts.slice(1, 3).filter(l => l.lift >= 1.2)) a.findings.push(`${l.y} is ${fmtNum(l.lift, 2)} times as common in ${l.x} as elsewhere (${fmtPct(l.share, 0)}).`);
  const low = lifts[lifts.length - 1];
  if (low && low.lift <= 0.8) a.findings.push(`The rarest pairing: ${low.y} is only ${fmtPct(low.share, 0)} of ${low.x}, ${fmtNum(low.lift, 2)} times the usual rate.`);
  a.tables.push({ title: `${y.name} within each ${x.name}`, headers: [x.name, 'Rows', ...ys.map(h => h.label)], rows: xs.map(g => [g.label, g.idx.length, ...ys.map(h => pctCell(g.idx.filter(i => yt[i] === h.label).length / g.idx.length))]), formats: [undefined, '#,##0', ...ys.map(() => '0.0%')] });
  a.actions.push(v >= 0.1 ? `Use the pairing: target ${top ? `${top.y} in ${top.x}` : 'the strongest pairs'} on purpose, and check whether it is by design or by accident.` : `Treat ${x.name} and ${y.name} as independent when planning.`);
  a.assumptions.push('Cramér\'s V measures how far the mix is from pure chance; it does not say which causes which.');
  a.used = f.usedColumns();
  return a;
}

// ── one number split by a column: who leads, why, and what to do ───────────

/** The deep version of "sales by region": shares, volume against size, margins, weak spots, momentum, actions. */
export function breakdownDeep(f: Frame, y: Col, dim: Col, q: string, also?: Col): Analysis | null {
  const gs0 = groupBy(f, dim);
  if (gs0.length < 2) return null;
  const how = howOf(f, y);
  const yv = f.num(y);
  const show = showFor(f, y);
  const mo0 = moneyOf(f); const mo = Array.isArray(mo0) ? null : mo0;
  const all = Array.from({ length: f.n }, (_, i) => i);
  const T = how === 'sum' ? sumIdx(all, yv) : valueOver(f, y, all, 'avg');
  const perRowAll = meanIdx(all, yv);
  const many = gs0.length > 25;
  const gs = (many ? gs0.slice(0, 25) : gs0).map(g => {
    const v = how === 'sum' ? sumIdx(g.idx, yv) : valueOver(f, y, g.idx, 'avg');
    const s = mo ? sumIdx(g.idx, mo.sv) : NaN, p = mo ? sumIdx(g.idx, mo.pv) : NaN;
    return { label: g.label, idx: g.idx, n: g.idx.length, v, share: how === 'sum' && T ? v / T : NaN, perRow: meanIdx(g.idx, yv), s, p, m: s ? p / s : NaN, sShare: mo && mo.S ? s / mo.S : NaN, pShare: mo && mo.P ? p / mo.P : NaN };
  }).filter(g => isFinite(g.v)).sort((a, b) => b.v - a.v);
  if (gs.length < 2) return null;
  f.note('measure', y.name); f.note('split', dim.name);
  const a = base(f, 'breakdown', `${y.name} by ${dim.name}: the deeper look`, q);
  const top = gs[0], bot = gs[gs.length - 1];
  const avgV = gs.reduce((s, g) => s + g.v, 0) / gs.length;
  const pctShow = (x: number) => fmtPct(x, x < 0.1 ? 1 : 0);
  // 1. who leads and by how much
  const ranked = summarizeRanking(gs.map(g => ({ label: g.label, value: g.v })));
  a.headline = ranked.allTied
    ? `Every ${dim.name} has the same ${y.name}, ${show(top.v)}${how === 'sum' ? ` (${pctShow(top.share)} of the total each)` : ''}, so none leads and none is lowest.`
    : ranked.top.length > 1 || ranked.bottom!.length > 1
      ? `By ${dim.name}, ${highLowSentence(ranked.groups.flat(), show)}${how === 'sum' ? `, against ${show(T)} in all` : `, against ${show(T)} overall`}.`
    : how === 'sum'
    ? `${top.label} leads ${y.name} with ${show(top.v)} (${pctShow(top.share)} of the total), ${fmtPct(avgV ? top.v / avgV - 1 : NaN, 0)} above the average ${dim.name}; ${bot.label} is lowest at ${show(bot.v)} (${pctShow(bot.share)}).`
    : `${top.label} has the highest ${y.name} (${show(top.v)}) and ${bot.label} the lowest (${show(bot.v)}), against ${show(T)} overall.`;
  if (also && also !== y && also.p.role === 'measure' && gs.length >= 3) {
    const r = correl(Float64Array.from(gs.map(g => valueOver(f, also, g.idx, howOf(f, also)))), Float64Array.from(gs.map(g => g.v))).r;
    if (isFinite(r)) a.findings.push(`Across ${dim.name} groups, ${y.name} and ${also.name} move ${r >= 0.5 ? 'closely together' : r >= 0.2 ? 'loosely together' : r <= -0.2 ? 'in opposite directions' : 'independently'} (correlation ${fmtNum(r, 2)} over ${gs.length} groups${gs.length < 8 ? ', few points, so read it as a hint' : ''}). Bigger is not always better: what matters is how much of each sale is kept.`);
  }
  // 2. concentration
  if (how === 'sum' && gs.length >= 3 && T > 0) {
    const k = Math.max(1, Math.round(gs.length * 0.2));
    const topK = gs.slice(0, k).reduce((s, g) => s + g.v, 0) / T;
    const fair = k / gs.length;
    a.findings.push(topK > fair * 1.5
      ? `It is concentrated: the top ${k === 1 ? `${dim.name}` : `${k} of ${gs.length}`} ${k === 1 ? 'alone holds' : 'hold'} ${fmtPct(topK, 0)} of ${y.name}, against ${fmtPct(fair, 0)} if it were even. Losing ${top.label} would hurt.`
      : `It is fairly evenly spread: the top ${k === 1 ? dim.name : `${k}`} ${k === 1 ? 'holds' : 'hold'} ${fmtPct(topK, 0)} against ${fmtPct(fair, 0)} if it were exactly even, and the top is ${fmtNum(bot.v > 0 ? top.v / bot.v : NaN, 1)} times the bottom.`);
  }
  // 3. volume against size: more rows, or bigger rows?
  if (how === 'sum' && isFinite(perRowAll)) {
    const nShare = top.n / f.n, sizeIdx = perRowAll ? top.perRow / perRowAll : NaN;
    const why = nShare >= (1 / gs.length) * 1.15 && sizeIdx < 1.1 ? `more rows (${fmtPct(nShare, 0)} of all rows) rather than bigger ones (${show(top.perRow)} each against ${show(perRowAll)} on average)`
      : sizeIdx >= 1.1 && nShare < (1 / gs.length) * 1.15 ? `bigger rows (${show(top.perRow)} each, ${fmtPct(sizeIdx - 1, 0)} above the ${show(perRowAll)} average) rather than more of them`
        : `both more rows (${fmtPct(nShare, 0)} of all) and ${sizeIdx >= 1 ? 'larger' : 'similar-sized'} ones (${show(top.perRow)} each against ${show(perRowAll)})`;
    a.findings.push(`Why ${top.label} leads: ${why}.`);
    const bShare = bot.n / f.n, bIdx = perRowAll ? bot.perRow / perRowAll : NaN;
    const fewer = bShare < (1 / gs.length) * 0.85, smaller = bIdx < 0.9, bigger = bIdx > 1.1;
    const whyBot = fewer && smaller ? `fewer rows (${fmtPct(bShare, 0)} of all) and smaller ones (${show(bot.perRow)} each)`
      : fewer ? `fewer rows (${fmtPct(bShare, 0)} of all)${bigger ? `, even though each is bigger (${show(bot.perRow)})` : `, at a normal size (${show(bot.perRow)} each)`}`
        : smaller ? `smaller rows (${show(bot.perRow)} each against ${show(perRowAll)}), not fewer of them`
          : `a slightly smaller mix on both counts (${fmtPct(bShare, 0)} of rows, ${show(bot.perRow)} each)`;
    if (bot !== top) a.findings.push(bot.perRow < 0 ? `Why ${bot.label} trails: it loses money on an average row (${show(bot.perRow)}), so more volume would only deepen the hole.` : `Why ${bot.label} trails: ${whyBot}.`);
  }
  // 4. sales into profit
  if (mo && y !== mo.profit && (how === 'sum' || y.ratio?.num === mo.profit)) {
    const byM = gs.filter(g => isFinite(g.m)).slice().sort((p, c) => p.m - c.m);
    const w = byM[0], b = byM[byM.length - 1];
    if (w && b && w !== b && !y.ratio) a.findings.push(`On profit, the order changes: ${b.label} keeps the most of each sale (${fmtPct(b.m)} margin) and ${w.label} the least (${fmtPct(w.m)}), against ${fmtPct(mo.M)} overall.`);
    const leak = gs.filter(g => isFinite(g.sShare) && isFinite(g.pShare) && g.sShare - g.pShare >= 0.03).sort((p, c) => (c.sShare - c.pShare) - (p.sShare - p.pShare))[0];
    if (leak) a.findings.push(`${leak.label} brings ${fmtPct(leak.sShare, 0)} of ${mo.sales.name} but only ${fmtPct(leak.pShare, 0)} of ${mo.profit.name}: at the average margin it would have earned about ${fmtMoney(leak.s * mo.M - leak.p)} more.`);
    const losers = gs.filter(g => g.p < 0);
    if (losers.length) a.findings.push(`${list(losers.slice(0, 4).map(g => g.label))} ${losers.length === 1 ? 'loses' : 'lose'} money overall (${fmtMoney(losers.reduce((s, g) => s + g.p, 0))} together).`);
  } else if (mo && (y === mo.profit || y.ratio?.num === mo.profit)) {
    const bySales = gs.slice().sort((p, c) => c.s - p.s);
    const sRank = bySales.indexOf(top) + 1;
    if (sRank > 1) a.findings.push(`Easy to miss: ${top.label} is first on ${y.name} but number ${sRank} on ${mo.sales.name}, so it wins on margin (${fmtPct(top.m)}) not on volume.`);
    const sTop = bySales[0];
    if (sTop !== top && isFinite(sTop.m)) a.findings.push(`${sTop.label} sells the most (${fmtPct(sTop.sShare, 0)} of ${mo.sales.name}) but its margin is ${fmtPct(sTop.m)}, so ranking on sales alone would back the wrong ${dim.name}.`);
  }
  // 5. what goes with the weak spot: discount and other levers
  const disc = f.find('discount');
  if (disc && disc !== y && mo && gs.length >= 3) {
    const dv = discountShare(f, disc);
    const gd = gs.map(g => ({ g, d: meanIdx(g.idx, dv) })).filter(x => isFinite(x.d) && isFinite(x.g.m));
    if (gd.length >= 3) {
      const r = correl(Float64Array.from(gd.map(x => x.d)), Float64Array.from(gd.map(x => x.g.m))).r;
      const deepest = gd.slice().sort((p, c) => c.d - p.d)[0];
      if (isFinite(r) && r <= -0.4) a.findings.push(`What goes with it: across ${dim.name} groups, margin is lowest where ${disc.name} is deepest (correlation ${fmtNum(r, 2)}); ${deepest.g.label} gives ${fmtPct(deepest.d)} on average and keeps ${fmtPct(deepest.g.m)}.`);
      else if (isFinite(r)) a.findings.push(`${disc.name} does not explain the differences between ${dim.name} groups (correlation with margin ${fmtNum(r, 2)}); look at product mix or costs instead.`);
    }
  }
  // 6. drill into the weakest group: which split inside it is the problem?
  const marginView = !!mo && !y.ratio && how === 'sum' && (y === mo.profit || y === mo.sales || f.conceptOf(y) === 'sales' || f.conceptOf(y) === 'profit');
  const weak = marginView ? gs.filter(g => isFinite(g.m)).slice().sort((p, c) => p.m - c.m)[0] : bot;
  if (weak) {
    let best: { col: Col; label: string; v: number; rest: number; gap: number } | null = null;
    for (const c of slicers(f, [dim, y]).filter(c => c.p.distinct <= 20).slice(0, 6)) {
      const mask = new Uint8Array(f.n); for (const i of weak.idx) mask[i] = 1;
      const subs = groupBy(f, c, mask).filter(s => s.idx.length >= Math.max(5, weak.n * 0.05));
      if (subs.length < 2) continue;
      const val = (idx: number[]) => (marginView && mo ? sumIdx(idx, mo.pv) / (sumIdx(idx, mo.sv) || NaN) : valueOver(f, y, idx, 'avg'));
      for (const s of subs) {
        const restIdx = weak.idx.filter(i => !s.idx.includes(i));
        const v = val(s.idx), rest = val(restIdx);
        const gap = rest - v;
        if (isFinite(gap) && (!best || gap > best.gap)) best = { col: c, label: s.label, v, rest, gap };
      }
    }
    if (best && best.gap > 0) {
      a.findings.push(`Inside ${weak.label}, the weak spot is ${best.label} (${best.col.name}): ${marginView ? `${fmtPct(best.v)} margin against ${fmtPct(best.rest)} for the rest of ${weak.label}` : `${show(best.v)}${how === 'sum' && !y.ratio ? ' per row' : ''} against ${show(best.rest)} for the rest of ${weak.label}`}.`);
      a.actions.push(`Fix ${weak.label} at its source: start with ${best.label} (${best.col.name}) there, which drags it down the most.`);
    }
  }
  // 7. momentum: first full year against the last
  const dc = dateOf(f);
  if (dc && how === 'sum') {
    const dv = f.num(dc);
    const years = new Map<number, number>();
    for (let i = 0; i < f.n; i++) if (isFinite(dv[i])) { const yr = yearOf(dv[i]); years.set(yr, (years.get(yr) ?? 0) + 1); }
    const ys = [...years.keys()].sort((p, c) => p - c);
    if (ys.length >= 2) {
      const y0 = ys[0], y1 = ys[ys.length - 1];
      const grow = gs.map(g => {
        let a0 = 0, a1 = 0; for (const i of g.idx) { if (!isFinite(dv[i]) || !isFinite(yv[i])) continue; const yr = yearOf(dv[i]); if (yr === y0) a0 += yv[i]; else if (yr === y1) a1 += yv[i]; }
        return { g, a0, a1, rate: a0 > 0 ? (a1 / a0) ** (1 / (y1 - y0)) - 1 : NaN };
      }).filter(x => isFinite(x.rate));
      if (grow.length >= 2) {
        grow.sort((p, c) => c.rate - p.rate);
        const fast = grow[0], slow = grow[grow.length - 1];
        a.findings.push(`Momentum from ${y0} to ${y1}: ${fast.g.label} grows fastest (${fmtPct(fast.rate)} a year) and ${slow.g.label} slowest (${fmtPct(slow.rate)} a year)${slow.g === top ? `, so the leader's lead is shrinking` : fast.g === bot ? `, so the bottom ${dim.name} is catching up` : ''}.`);
        a.tables.push({ title: `${y.name} growth by ${dim.name}, ${y0} to ${y1}`, headers: [dim.name, String(y0), String(y1), 'Growth a year'], rows: grow.map(x => [x.g.label, numCell(x.a0), numCell(x.a1), pctCell(x.rate)] as Cell[]), formats: [undefined, '#,##0', '#,##0', '0.0%'], chart: { label: 0, value: 3, type: 'bar' } });
      }
    }
  }
  // 8. a group far from the rest
  if (gs.length >= 4) {
    const vs = gs.map(g => g.v), m = mean(vs), sd = std(vs);
    const odd = gs.find(g => sd > 0 && Math.abs(g.v - m) / sd >= 2);
    if (odd) a.findings.push(`${odd.label} is an outlier: ${fmtNum(Math.abs(odd.v - m) / sd, 1)} standard deviations ${odd.v > m ? 'above' : 'below'} the typical ${dim.name}.`);
  }
  // the table
  const t: ResultTable = {
    title: `${y.name} by ${dim.name}`,
    headers: [dim.name, 'Rows', how === 'sum' ? `Total ${y.name}` : y.name, ...(how === 'sum' ? ['Share', 'Per row'] : []), ...(mo && !y.ratio ? ['Margin', `Share of ${mo.profit.name}`] : [])],
    rows: gs.map(g => [g.label, g.n, isShare(f, y) || y.ratio || y.p.binary ? pctCell(g.v) : numCell(g.v), ...(how === 'sum' ? [pctCell(g.share), numCell(g.perRow)] : []), ...(mo && !y.ratio ? [pctCell(g.m), pctCell(g.pShare)] : [])] as Cell[]),
    formats: [undefined, '#,##0', isShare(f, y) || y.ratio || y.p.binary ? '0.0%' : '#,##0', ...(how === 'sum' ? ['0.0%', '#,##0.##'] : []), ...(mo && !y.ratio ? ['0.0%', '0.0%'] : [])],
    chart: { label: 0, value: 2, type: 'bar' },
  };
  a.tables.unshift(t);
  // what to do
  if (how === 'sum') a.actions.unshift(`Protect ${top.label}: it carries ${fmtPct(top.share, 0)} of ${y.name}, so watch it monthly and keep its ${mo ? 'margin' : 'customers'} healthy.`);
  if (mo && !y.ratio && y !== mo.profit && how === 'sum') {
    const w = gs.filter(g => isFinite(g.m)).slice().sort((p, c) => p.m - c.m)[0];
    if (w && w.m < mo.M) a.actions.push(`Raise ${w.label}'s margin from ${fmtPct(w.m)} toward the ${fmtPct(mo.M)} average: that alone is worth about ${fmtMoney(w.s * (mo.M - w.m))}.`);
  }
  if (how === 'sum' && bot !== top) a.actions.push(bot.v < 0 ? `Fix or exit ${bot.label}: it loses ${show(Math.abs(bot.v))} in total. Reprice, cut the discounts, or drop the worst lines before trying to sell more of it.` : `Decide on ${bot.label}: grow it (${bot.n < f.n / gs.length ? 'it needs more volume' : 'it needs bigger deals'}) or stop investing there.`);
  a.assumptions.push(`${how === 'sum' ? 'Totals add up every row' : y.ratio ? `${y.name} for a group is its total ${y.ratio.num.name} over its total ${y.ratio.den.name}` : 'Averages are per row'}${mo && !y.ratio ? `; margin is total ${mo.profit.name} over total ${mo.sales.name}` : ''}.${many ? ` Only the 25 biggest ${dim.name} groups are compared.` : ''}`);
  a.used = f.usedColumns();
  return a;
}

const cap = (s: string) => s.charAt(0).toUpperCase() + s.slice(1);

/** "Do online orders get returned more?": one group against everyone else, with whether the gap is real. */
export function groupVsRest(f: Frame, g: Col, label: string, y: Col, q: string): Analysis | null {
  const t = f.txt(g), yv = f.num(y);
  const inIdx: number[] = [], outIdx: number[] = [];
  for (let i = 0; i < f.n; i++) { if (!t[i]) continue; (t[i].toLowerCase() === label.toLowerCase() ? inIdx : outIdx).push(i); }
  if (inIdx.length < 5 || outIdx.length < 5) return null;
  const show = showFor(f, y);
  const rate = y.p.binary || isShare(f, y) || !!y.ratio;
  const how = howOf(f, y);
  const vin = how === 'sum' && !rate ? meanIdx(inIdx, yv) : valueOver(f, y, inIdx, 'avg');
  const vout = how === 'sum' && !rate ? meanIdx(outIdx, yv) : valueOver(f, y, outIdx, 'avg');
  if (!isFinite(vin) || !isFinite(vout)) return null;
  f.note('group', g.name); f.note('measure', y.name);
  const tt = welch(inIdx.map(i => yv[i]).filter(isFinite), outIdx.map(i => yv[i]).filter(isFinite));
  const real = isFinite(tt) && Math.abs(tt) >= 2;
  const more = vin > vout;
  const asksMore = /\b(more|higher|bigger|larger|greater|better|most)\b/i.test(q), asksLess = /\b(less|fewer|lower|smaller|worse|least)\b/i.test(q);
  const lead = !real ? 'Not in a way you can rely on. ' : (asksMore && more) || (asksLess && !more) ? 'Yes. ' : asksMore || asksLess ? 'No, the other way round. ' : '';
  const lift = vout ? vin / vout : NaN;
  const a = base(f, 'relation', `${label} against the rest on ${y.name}`, q);
  const per = how === 'sum' && !rate ? ' per row' : '';
  a.headline = `${lead}${label} (${g.name}) ${y.p.binary ? `has a ${y.name} rate of` : `averages`} ${show(vin)}${per} against ${show(vout)} for everyone else, ${isFinite(lift) ? `${fmtNum(lift, 2)} times as much` : ''}${real ? `, a gap too big to be chance (t about ${fmtNum(Math.abs(tt), 1)})` : `, a gap within what chance gives (t about ${fmtNum(Math.abs(tt), 1)})`}.`;
  // each other group, so "the rest" is not one blur
  const gs = groupBy(f, g).filter(x => x.idx.length >= 5).map(x => ({ label: x.label, n: x.idx.length, v: how === 'sum' && !rate ? meanIdx(x.idx, yv) : valueOver(f, y, x.idx, 'avg') })).sort((p, c) => c.v - p.v);
  if (gs.length > 2) a.findings.push(`By ${g.name}: ${list(gs.map(x => `${x.label} ${show(x.v)}`))}. ${label} ranks ${gs.findIndex(x => x.label.toLowerCase() === label.toLowerCase()) + 1} of ${gs.length}.`);
  // does it hold inside another split?
  const other = slicers(f, [g, y]).filter(c => c.p.distinct <= 10)[0];
  if (other) {
    const o = f.txt(other); const subs = groupBy(f, other).filter(s => s.idx.length >= 20);
    const res = subs.map(s => { const set = new Set(s.idx); const i1 = inIdx.filter(i => set.has(i)), o1 = outIdx.filter(i => set.has(i)); return { label: s.label, a: how === 'sum' && !rate ? meanIdx(i1, yv) : valueOver(f, y, i1, 'avg'), b: how === 'sum' && !rate ? meanIdx(o1, yv) : valueOver(f, y, o1, 'avg'), n: i1.length }; }).filter(x => x.n >= 5 && isFinite(x.a) && isFinite(x.b));
    const same = res.filter(x => (x.a > x.b) === more);
    if (res.length >= 2) a.findings.push(same.length === res.length ? `It holds inside every ${other.name}: ${label} is ${more ? 'higher' : 'lower'} in all ${res.length} of them, so it is not a ${other.name} mix effect.` : `It does not hold everywhere: inside ${list(res.filter(x => !same.includes(x)).map(x => x.label))} (${other.name}) it is the other way round.`);
    void o;
  }
  const mo0 = moneyOf(f); const mo = Array.isArray(mo0) ? null : mo0;
  if (mo && y !== mo.profit && y !== mo.sales) {
    const m = (idx: number[]) => sumIdx(idx, mo.pv) / (sumIdx(idx, mo.sv) || NaN);
    a.findings.push(`On money, ${label} earns ${fmtPct(m(inIdx))} margin against ${fmtPct(m(outIdx))} for the rest, on ${fmtPct(sumIdx(inIdx, mo.sv) / mo.S, 0)} of ${mo.sales.name}.`);
  }
  if (y.p.binary && real) {
    const extra = (vin - vout) * inIdx.length;
    a.findings.push(`If ${label} matched the rest, there would be about ${fmtNum(Math.abs(extra), 0)} ${more ? 'fewer' : 'more'} rows with ${y.name}.`);
    a.actions.push(more ? `Find out why ${label} has more ${y.name}: look at the reasons recorded, the products sold there, and how it is described or delivered, then fix the top cause.` : `Learn from ${label}: it does better on ${y.name} than the rest.`);
  } else if (real) a.actions.push(`Check whether ${label}'s ${show(vin)} against ${show(vout)} on ${y.name} is deliberate policy. If it is not, bring it in line and watch what happens to ${mo ? 'margin and sales' : 'the results'}.`);
  else if (!real) a.actions.push(`Do not act on ${label} alone for ${y.name}: the gap is small next to the spread inside each group.`);
  a.tables.push({ title: `${y.name} by ${g.name}`, headers: [g.name, 'Rows', y.p.binary ? `${y.name} rate` : `Average ${y.name}`], rows: gs.map(x => [x.label, x.n, rate ? pctCell(x.v) : numCell(x.v)] as Cell[]), formats: [undefined, '#,##0', rate ? '0.0%' : '#,##0.##'], chart: { label: 0, value: 2, type: 'bar' } });
  a.assumptions.push('The t figure says how far apart the two groups are against the noise inside them; above 2 is unlikely to be chance.');
  a.used = f.usedColumns();
  return a;
}
