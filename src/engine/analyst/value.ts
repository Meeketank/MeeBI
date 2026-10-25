// Are sales turning into value? Finds where the business sells a lot but keeps
// little: which groups bring sales but not profit, what goes with the weak
// margin (discounts, returns, costs, ratings), whether it is local to one place
// or channel, and where to act first. Every column is found by what it means
// (money in, profit, discount, returns…), never by its name on one sheet.

import { Frame, correl, fmtMoney, fmtNum, fmtPct, groupBy, list, plural, sum, type Col } from './frame';
import { salesCol, discountShare } from './commerce';
import { mentioned } from './generic';
import type { Analysis, Lacking } from './types';

const base = (f: Frame, intent: string, title: string, question: string): Analysis => ({
  intent, title, question, table: f.name, headline: '', findings: [], actions: [], tables: [], used: [], gaps: [], assumptions: [],
});
const lacking = (f: Frame, intent: string, title: string, need: string[]): Lacking => ({ intent, title, table: f.name, need, have: f.sheetCols.slice(0, 30).map(c => c.name) });
const pctCell = (x: number) => (isFinite(x) ? Math.round(x * 10000) / 10000 : null);
const money = (x: number) => (isFinite(x) ? Math.round(x * 100) / 100 : null);
const r2 = (x: number) => (isFinite(x) ? Math.round(x * 100) / 100 : null);
const sumIdx = (idx: number[], v: Float64Array) => { let s = 0; for (const i of idx) if (isFinite(v[i])) s += v[i]; return s; };
const meanIdx = (idx: number[], v: ArrayLike<number>) => { let s = 0, n = 0; for (const i of idx) if (isFinite(v[i])) { s += v[i]; n++; } return n ? s / n : NaN; };

export interface Money { f: Frame; sales: Col; profit: Col; sv: Float64Array; pv: Float64Array; S: number; P: number; M: number; rowMargin: Float64Array }

/** The money-in and money-kept columns, or what is missing. */
export function moneyOf(f: Frame): Money | string[] {
  const sales = salesCol(f);
  const profit = f.use('profit', { exclude: sales ? [sales.name] : [] });
  if (!sales || !profit) return [...(!sales ? ['a sales or revenue column'] : []), ...(!profit ? ['a profit column, or a cost column to work it out from'] : [])];
  const sv = f.num(sales), pv = f.num(profit);
  const S = sum(sv), P = sum(pv);
  const rowMargin = new Float64Array(f.n);
  for (let i = 0; i < f.n; i++) rowMargin[i] = isFinite(sv[i]) && isFinite(pv[i]) && sv[i] !== 0 ? pv[i] / sv[i] : NaN;
  return { f, sales, profit, sv, pv, S, P, M: S ? P / S : NaN, rowMargin };
}

/** Columns worth slicing by: a handful of groups, mostly filled, not names or ids. */
export function slicers(f: Frame, skip: Col[] = []): Col[] {
  const minRows = Math.max(2, Math.round(f.n * 0.02));
  return f.sheetCols.filter(c => {
    if (skip.includes(c)) return false;
    const r = c.p.role;
    if (!(r === 'category' || r === 'bucket' || r === 'flag')) return false;
    if (c.p.distinct < 2 || c.p.distinct > 25 || c.p.fillRate < 0.5) return false;
    // a column where most groups hold a row or two is a label, not a slicer
    return f.n / c.p.distinct >= minRows;
  });
}

interface Grp { dim: Col; label: string; idx: number[]; s: number; p: number; m: number; sShare: number; pShare: number; short: number }

function groupsOf(mo: Money, dim: Col, mask?: Uint8Array): Grp[] {
  const { f, sv, pv, S, P, M } = mo;
  return groupBy(f, dim, mask).map(g => {
    const s = sumIdx(g.idx, sv), p = sumIdx(g.idx, pv);
    const m = s ? p / s : NaN;
    // profit this group falls short of what the average margin would have earned
    const short = M > 0 ? s * M - p : -p;
    return { dim, label: g.label, idx: g.idx, s, p, m, sShare: S ? s / S : NaN, pShare: P ? p / P : NaN, short };
  });
}

/** How unevenly sales turn into profit across a column's groups (sales-weighted margin spread). */
function spread(mo: Money, gs: Grp[]): number {
  let t = 0;
  for (const g of gs) if (isFinite(g.m)) t += g.s * Math.abs(g.m - mo.M);
  return mo.S ? t / Math.abs(mo.S) : 0;
}

const desc = (g: { label: string; dim: Col }) => `${g.label} (${g.dim.name})`;

interface Driver { col: Col; label: string; inside: number; outside: number; r: number; explains: boolean; score: number; kind: 'share' | 'avg' | 'intensity'; text: string }

/** Numbers that might explain a weak margin in a group: discount, returns, cost, ratings and any other measure. */
function driversOf(mo: Money, prob: Grp): Driver[] {
  const { f, sales, profit, sv, rowMargin } = mo;
  const inMask = new Uint8Array(f.n); for (const i of prob.idx) inMask[i] = 1;
  const rest: number[] = []; for (let i = 0; i < f.n; i++) if (!inMask[i]) rest.push(i);
  const known = ['discount', 'returns', 'returnRate', 'rating', 'satisfaction', 'cost', 'shipCost', 'quantity', 'unitPrice'];
  const cols: { c: Col; concept?: string }[] = [];
  const seen = new Set<Col>([sales, profit]);
  const sources = (c: Col) => (c.ratio ? [c.ratio.num, c.ratio.den] : []);
  for (const k of known) for (const c of f.findAll(k)) if (!seen.has(c) && c.p.role === 'measure') { seen.add(c); cols.push({ c, concept: k }); break; }
  for (const c of f.cols) {
    if (seen.has(c) || c.p.role !== 'measure' || c.p.binary || c.p.kind === 'year') continue;
    // the analyst's own worked-out figures (lead time, average order value) are answers, not drivers here
    if (c.virtual && c.says && !c.ratio) continue;
    if (c.virtual && (c.ratio?.num === profit || c.ratio?.den === sales || sources(c).some(x => x === profit))) continue;
    if (/\b(id|code|number|no)\b/i.test(c.name.replace(/([a-z])([A-Z])/g, '$1 $2').replace(/[_\-.]+/g, ' '))) continue;
    seen.add(c); cols.push({ c, concept: f.conceptOf(c) });
  }
  const out: Driver[] = [];
  for (const { c, concept } of cols.slice(0, 12)) {
    const isDisc = concept === 'discount';
    const v = isDisc ? discountShare(f, c) : f.num(c);
    let inside: number, outside: number, kind: Driver['kind'];
    if (c.ratio) {
      const nv = f.num(c.ratio.num), dv = f.num(c.ratio.den);
      inside = sumIdx(prob.idx, nv) / sumIdx(prob.idx, dv); outside = sumIdx(rest, nv) / sumIdx(rest, dv); kind = 'share';
    } else if (isDisc || concept === 'rating' || concept === 'satisfaction' || c.p.agg === 'avg' || c.p.kind === 'percent' || c.p.kind === 'rate' || c.p.kind === 'score') {
      inside = meanIdx(prob.idx, v); outside = meanIdx(rest, v); kind = isDisc || c.p.kind === 'percent' ? 'share' : 'avg';
    } else {
      // amounts that grow with the size of the sale (returns, cost): compare per unit of sales
      inside = sumIdx(prob.idx, v) / sumIdx(prob.idx, sv); outside = sumIdx(rest, v) / sumIdx(rest, sv); kind = 'intensity';
    }
    if (!isFinite(inside) || !isFinite(outside)) continue;
    const { r, n } = correl(kind === 'intensity' ? Float64Array.from(v, (x, i) => (sv[i] ? x / sv[i] : NaN)) : v, rowMargin);
    if (n < 5) continue;
    const rel = outside ? (inside - outside) / Math.abs(outside) : 0;
    // it explains the weak margin when it goes with lower margins and the group has more of it
    const explains = isFinite(r) && Math.abs(r) >= 0.2 && Math.abs(rel) >= 0.05 && Math.sign(r) === -Math.sign(rel);
    const score = (isFinite(r) ? Math.abs(r) : 0) * 0.6 + Math.min(1, Math.abs(rel)) * 0.4;
    const fmt = (x: number) => (kind === 'share' ? fmtPct(x) : fmtNum(x, 2));
    const link = isFinite(r) ? (Math.abs(r) < 0.2 ? 'barely moves with margin' : r < 0 ? `goes with lower margins (correlation ${fmtNum(r, 2)})` : `goes with higher margins (correlation ${fmtNum(r, 2)})`) : '';
    let text: string;
    if (kind === 'intensity') {
      const more = rel >= 0 ? `${fmtPct(Math.abs(rel), 0)} more` : `${fmtPct(Math.abs(rel), 0)} less`;
      text = `${prob.label} has ${more} ${c.name} for each unit of ${sales.name} than the rest, and across all rows ${c.name} per unit of sales ${link}.`;
    } else text = `${c.name} averages ${fmt(inside)} in ${prob.label} against ${fmt(outside)} elsewhere, and across all rows it ${link}.`;
    out.push({ col: c, label: concept ?? 'measure', inside, outside, r, explains, score, kind, text });
  }
  return out.sort((a, b) => Number(b.explains) - Number(a.explains) || b.score - a.score);
}

/** Margin at each discount level; levels are the data's own values when there are only a few. */
function discountLevels(mo: Money, dv: Float64Array, idx?: number[]): { label: string; lo: number; hi: number; n: number; s: number; p: number; loss: number }[] {
  const rows = idx ?? Array.from({ length: mo.f.n }, (_, i) => i);
  const vals = [...new Set(rows.map(i => dv[i]).filter(isFinite).map(x => Math.round(x * 1000) / 1000))].sort((a, b) => a - b);
  const edges: [number, number, string][] = vals.length <= 8
    ? vals.map(x => [x, x, x === 0 ? 'No discount' : fmtPct(x, x * 100 % 1 ? 1 : 0)])
    : [[0, 0, 'No discount'], [0.0001, 0.1, 'Up to 10%'], [0.1001, 0.2, '10% to 20%'], [0.2001, 0.3, '20% to 30%'], [0.3001, 0.4, '30% to 40%'], [0.4001, 0.5, '40% to 50%'], [0.5001, 1.01, 'Over 50%']];
  const out = edges.map(([lo, hi, label]) => ({ label, lo, hi, n: 0, s: 0, p: 0, loss: 0 }));
  for (const i of rows) {
    const d = Math.round(dv[i] * 1000) / 1000;
    if (!isFinite(d)) continue;
    const b = out.find(o => d >= o.lo - 1e-9 && d <= o.hi + 1e-9);
    if (!b) continue;
    b.n++; b.s += isFinite(mo.sv[i]) ? mo.sv[i] : 0; b.p += isFinite(mo.pv[i]) ? mo.pv[i] : 0; if (mo.pv[i] < 0) b.loss++;
  }
  return out.filter(o => o.n);
}

// ── the story: what is happening, where, why, and what to do ─────────────

export function valueStory(f: Frame, q: string): Analysis | Lacking {
  const mo = moneyOf(f);
  if (Array.isArray(mo)) return lacking(f, 'value', 'Sales versus value', mo);
  const { sales, profit, S, P, M, pv } = mo;
  const named0 = mentioned(f, q).filter(c => slicers(f).includes(c));
  // "is the problem specific to a region or channel?" names where to look inside the problem, not the problem itself
  const local = /specific\s*to|only\s*in\b|limited\s*to|confined\s*to|isolated\s*to|just\s*in\b/i.test(q);
  const named = local ? [] : named0;
  const dims = slicers(f, [sales, profit]);
  if (!dims.length) return lacking(f, 'value', 'Sales versus value', ['a column to group by, such as region, category, channel or segment']);
  const a = base(f, 'value', 'Where sales are not turning into value', q);
  const minN = Math.max(2, Math.round(f.n * 0.03));
  const byDim = dims.map(d => { const gs = groupsOf(mo, d).filter(g => g.idx.length >= minN); return { d, gs, spread: spread(mo, gs) }; }).filter(x => x.gs.length >= 2);
  if (!byDim.length) return lacking(f, 'value', 'Sales versus value', ['groups with enough rows to compare']);
  byDim.sort((x, y) => Number(named.includes(y.d)) - Number(named.includes(x.d)) || y.spread - x.spread);
  // the problem: the group whose sales earn least against the average margin
  const all = byDim.flatMap(x => x.gs);
  const prob = (named.length ? all.filter(g => named.includes(g.dim)) : all).slice().sort((x, y) => y.short - x.short)[0];
  const main = byDim.find(x => x.d === prob.dim)!;
  f.note('sales', sales.name); f.note('profit', profit.name);
  let lossN = 0, lossSum = 0, rows = 0;
  for (let i = 0; i < f.n; i++) if (isFinite(pv[i])) { rows++; if (pv[i] < 0) { lossN++; lossSum += pv[i]; } }

  // 1. the big picture
  const losing = prob.p < 0;
  a.headline = `${sales.name} totals ${fmtMoney(S)}, but only ${fmtPct(M)} of it is kept as ${profit.name} (${fmtMoney(P)}). The biggest leak is ${desc(prob)}: it brings ${fmtPct(prob.sShare, 0)} of ${sales.name} but ${losing ? `loses ${fmtMoney(-prob.p)}` : `only ${fmtPct(prob.pShare, 0)} of ${profit.name}, a ${fmtPct(prob.m)} margin`}. At the average margin it would have earned about ${fmtMoney(prob.s * Math.max(0, M) - prob.p)} more.`;
  const order = main.gs.slice().sort((x, y) => y.s - x.s);
  a.findings.push(`The big picture: by ${prob.dim.name}, ${list(order.map(g => `${g.label} turns ${fmtPct(g.sShare, 0)} of sales into ${fmtPct(g.pShare, 0)} of profit`))}.`);
  const disc = f.use('discount');
  const dv = disc ? discountShare(f, disc) : null;
  const H = [prob.dim.name, 'Rows', `${sales.name}`, 'Share of sales', `${profit.name}`, 'Share of profit', 'Margin', ...(dv ? ['Average discount'] : [])];
  const Fm = [undefined, '#,##0', '#,##0', '0.0%', '#,##0', '0.0%', '0.0%', ...(dv ? ['0.0%'] : [])];
  a.tables.push({
    title: losing ? `${prob.label} sells ${fmtPct(prob.sShare, 0)} of ${sales.name} but loses money` : `${prob.label} brings ${fmtPct(prob.sShare, 0)} of sales but ${fmtPct(prob.pShare, 0)} of profit`,
    headers: H, formats: Fm,
    rows: order.map(g => [g.label, g.idx.length, money(g.s), pctCell(g.sShare), money(g.p), pctCell(g.pShare), pctCell(g.m), ...(dv ? [pctCell(meanIdx(g.idx, dv))] : [])]),
    chart: { label: 0, value: 3, also: [5], type: 'column' },
  });

  // 2. where the problem is, across every view
  const weakElsewhere = byDim.filter(x => x.d !== prob.dim).map(x => {
    const w = x.gs.slice().sort((p, q2) => q2.short - p.short)[0];
    return { x, w };
  }).filter(o => o.w && o.w.short > 0 && o.w.m < M * 0.8);
  if (weakElsewhere.length) a.findings.push(`Other weak spots: ${list(weakElsewhere.slice(0, 3).map(o => `${desc(o.w)} at ${fmtPct(o.w.m)} margin`))}, against ${fmtPct(M)} overall.`);
  const even = byDim.filter(x => x.spread < 0.015 && x.d !== prob.dim).map(x => x.d.name);
  if (even.length) a.findings.push(`Margins hardly differ by ${list(even.slice(0, 3))}, so ${even.length === 1 ? 'that is' : 'those are'} not where the problem lies.`);
  a.tables.push({
    title: 'Profit short of the average margin, every group',
    headers: ['View', 'Group', `${sales.name}`, `${profit.name}`, 'Margin', 'Profit short of average margin'],
    rows: all.slice().sort((x, y) => y.short - x.short).map(g => [g.dim.name, g.label, money(g.s), money(g.p), pctCell(g.m), money(Math.max(0, g.short))]),
    formats: [undefined, undefined, '#,##0', '#,##0', '0.0%', '#,##0'], chart: { label: 1, value: 5, type: 'bar' },
  });
  if (lossN) a.findings.push(`${plural(lossN, f.profile.subject.one === 'row' ? 'row' : f.profile.subject.one)} out of ${rows.toLocaleString('en-US')} (${fmtPct(lossN / Math.max(1, rows), 0)}) lose money, ${fmtMoney(-lossSum)} in total.`);

  // 3. why: what goes with the weak margin
  const drv = driversOf(mo, prob);
  const why = drv.filter(d => d.explains);
  // a cause the question names ("are returns eroding margin?") is answered first, yes or no
  const askedDrv = drv.find(d => mentioned(f, q).includes(d.col));
  const ratingAsk = askedDrv && (askedDrv.label === 'rating' || askedDrv.label === 'satisfaction') && /affect|impact|hurt|same\s*(issue|problem)|suffer|damag/i.test(q);
  if (ratingAsk && askedDrv) {
    const discR = dv ? correl(f.num(askedDrv.col), dv).r : NaN;
    const diff = askedDrv.inside - askedDrv.outside;
    a.headline = `${askedDrv.col.name} is ${fmtNum(askedDrv.inside, 2)} in ${prob.label} against ${fmtNum(askedDrv.outside, 2)} elsewhere${Math.abs(diff) < Math.abs(askedDrv.outside) * 0.02 ? ', about the same' : diff < 0 ? ', a little lower' : ', a little higher'}${isFinite(discR) ? `, and across all rows it is ${Math.abs(discR) < 0.2 ? 'barely linked to' : discR < 0 ? 'lower where there are deeper' : 'higher where there are deeper'} discounts (correlation ${fmtNum(discR, 2)})` : ''}. ${a.headline}`;
  } else if (askedDrv && !/^\s*(is|are|does|do|did|was|were|has|have|can|could|should|would|will)\b/i.test(q)) {
    // not a yes-or-no question ("investigate region, discounting, returns"): no "Yes," in front
    if (askedDrv.explains) a.findings.unshift(`Of what you listed, ${askedDrv.col.name} goes with it: ${askedDrv.text}`);
  } else if (askedDrv) {
    const yes = askedDrv.explains;
    a.headline = `${yes ? `Yes, ${askedDrv.col.name} is part of it. ` : `No, ${askedDrv.col.name} is not what holds margin back. `}${a.headline}`;
    if (!yes && why[0]) a.findings.unshift(`${askedDrv.col.name}: ${askedDrv.text} The bigger cause is ${why[0].col.name}.`);
  }
  if (why.length) a.findings.push(`Why: ${why[0].text}`, ...why.slice(1, 3).map(d => `Also: ${d.text}`));
  else a.findings.push(`Why: none of the other numbers clearly differs in ${prob.label}, so the weak margin is more likely down to price or cost per sale than to discounts or returns.`);
  const notWhy = drv.filter(d => !d.explains && d !== askedDrv && /returns|returnRate|rating|satisfaction/.test(d.label)).slice(0, 2);
  for (const d of notWhy) a.findings.push(`${d.col.name} is not the cause: ${d.kind === 'intensity' ? `${fmtNum(d.inside * 1e5, 2)} against ${fmtNum(d.outside * 1e5, 2)} per 100,000 of ${sales.name}` : `${d.kind === 'share' ? fmtPct(d.inside) : fmtNum(d.inside, 2)} in ${prob.label} against ${d.kind === 'share' ? fmtPct(d.outside) : fmtNum(d.outside, 2)} elsewhere`}${Math.abs(d.r) < 0.2 ? ', and it barely moves with margin' : ''}.`);
  // ratings hurt by the same thing?
  const rating = drv.find(d => d.label === 'rating' || d.label === 'satisfaction');
  if (rating && dv && why[0]?.label === 'discount') {
    const { r } = correl(f.num(rating.col), dv);
    if (isFinite(r)) a.findings.push(Math.abs(r) < 0.2 ? `Deeper discounts are not buying happier customers: ${rating.col.name} barely moves with ${disc!.name} (correlation ${fmtNum(r, 2)}).` : r > 0 ? `Discounts do lift ${rating.col.name} a little (correlation ${fmtNum(r, 2)}), so cut them gradually and watch it.` : `${rating.col.name} is lower where discounts are deeper (correlation ${fmtNum(r, 2)}), so discounts are not winning goodwill either.`);
  }
  if (drv.length) a.tables.push({
    title: why.length ? `${why[0].col.name} goes with the weak margin in ${prob.label}` : `What differs in ${prob.label}`,
    headers: ['Factor', `In ${prob.label}`, 'Everywhere else', 'Link with margin (correlation)', 'Explains it'],
    rows: drv.map(d => [d.kind === 'intensity' ? `${d.col.name} per 100,000 of ${sales.name}` : d.col.name, d.kind === 'intensity' ? r2(d.inside * 1e5) : d.kind === 'share' ? pctCell(d.inside) : r2(d.inside), d.kind === 'intensity' ? r2(d.outside * 1e5) : d.kind === 'share' ? pctCell(d.outside) : r2(d.outside), r2(d.r), d.explains ? 'Yes' : 'No']),
    formats: [undefined, undefined, undefined, '0.00', undefined], chart: { label: 0, value: 3, type: 'bar' },
  });
  let levels: ReturnType<typeof discountLevels> = [];
  if (dv) {
    levels = discountLevels(mo, dv);
    const firstM = levels[0] ? levels[0].p / levels[0].s : NaN, lastM = levels.length ? levels[levels.length - 1].p / levels[levels.length - 1].s : NaN;
    a.tables.push({
      title: levels.length > 1 && lastM < firstM ? `Margin falls from ${fmtPct(firstM, 0)} to ${fmtPct(lastM, 0)} as discounts deepen` : 'Margin at each discount level',
      headers: [disc!.name, 'Rows', `${sales.name}`, `${profit.name}`, 'Margin', 'Loss-making share'],
      rows: levels.map(l => [l.label, l.n, money(l.s), money(l.p), pctCell(l.s ? l.p / l.s : NaN), pctCell(l.loss / l.n)]),
      formats: [undefined, '#,##0', '#,##0', '#,##0', '0.0%', '0.0%'], chart: { label: 0, value: 4, type: 'column' },
    });
  }

  // 4. is it local to one place or channel?
  const asked = named0.filter(c => c !== prob.dim);
  const others = (asked.length ? asked : byDim.map(x => x.d).filter(d => d !== prob.dim)).slice(0, local ? 3 : 2);
  const inMask = new Uint8Array(f.n); for (const i of prob.idx) inMask[i] = 1;
  let firstOther = true;
  for (const d of others) {
    const gs = groupsOf(mo, d, inMask).filter(g => g.idx.length >= 2);
    if (gs.length < 2) continue;
    const weak = gs.filter(g => g.m < M * 0.6);
    const line = gs.slice().sort((x, y) => x.m - y.m).map(g => `${fmtPct(g.m)} in ${g.label}`);
    if (weak.length === gs.length) a.findings.push(`It is not specific to one ${d.name}: ${prob.label} earns ${list(line.slice(0, 4))}.`);
    else if (weak.length) a.findings.push(`Within ${prob.label}, the problem is concentrated in ${list(weak.map(g => `${g.label} (${fmtPct(g.m)} margin)`))}; ${list(gs.filter(g => !weak.includes(g)).map(g => g.label))} ${gs.length - weak.length === 1 ? 'does' : 'do'} better.`);
    else a.findings.push(`Within ${prob.label}, no single ${d.name} stands out: ${list(line.slice(0, 4))}.`);
    if (firstOther) {
      a.tables.push({ title: `${prob.label} by ${d.name}`, headers: [d.name, 'Rows', `${sales.name}`, `${profit.name}`, 'Margin', ...(dv ? ['Average discount'] : [])], rows: gs.map(g => [g.label, g.idx.length, money(g.s), money(g.p), pctCell(g.m), ...(dv ? [pctCell(meanIdx(g.idx, dv))] : [])]), formats: [undefined, '#,##0', '#,##0', '#,##0', '0.0%', '0.0%'], chart: { label: 0, value: 4, type: 'column' } });
      firstOther = false;
    }
  }

  // 5. where to act first: the pairs of groups that leave most profit behind
  const second = byDim.map(x => x.d).find(d => d !== prob.dim);
  const cells: { label: string; idx: number[]; s: number; p: number; m: number; short: number }[] = [];
  if (second) {
    const t2 = f.txt(second);
    for (const g of main.gs) {
      const sub = new Map<string, number[]>();
      for (const i of g.idx) { const k = t2[i]; if (!k) continue; let l = sub.get(k); if (!l) sub.set(k, l = []); l.push(i); }
      for (const [k, idx] of sub) {
        if (idx.length < 2) continue;
        const s = sumIdx(idx, mo.sv), p = sumIdx(idx, pv);
        cells.push({ label: `${g.label}, ${k}`, idx, s, p, m: s ? p / s : NaN, short: M > 0 ? s * M - p : -p });
      }
    }
    cells.sort((x, y) => y.short - x.short);
    const top = cells.filter(c => c.short > 0).slice(0, 10);
    if (top.length) a.tables.push({
      title: `Where to act first: ${top[0].label}`,
      headers: [`${prob.dim.name}, ${second.name}`, 'Rows', `${sales.name}`, 'Share of sales', `${profit.name}`, 'Margin', ...(dv ? ['Average discount'] : []), 'Profit short of average margin'],
      rows: top.map(c => [c.label, c.idx.length, money(c.s), pctCell(c.s / S), money(c.p), pctCell(c.m), ...(dv ? [pctCell(meanIdx(c.idx, dv))] : []), money(c.short)]),
      formats: [undefined, '#,##0', '#,##0', '0.0%', '#,##0', '0.0%', ...(dv ? ['0.0%'] : []), '#,##0'], chart: { label: 0, value: dv ? 7 : 6, type: 'bar' },
    });
  }

  // what a sales-only view misses
  const rankS = order.indexOf(prob) + 1;
  const byProfit = main.gs.slice().sort((x, y) => y.p - x.p);
  const rankP = byProfit.indexOf(prob) + 1;
  if (rankS < rankP) a.findings.push(`Easy to miss on sales alone: ${prob.label} is number ${rankS} of ${main.gs.length} on ${sales.name} but number ${rankP} on ${profit.name}. A manager reading only sales would keep backing it.`);
  else a.findings.push(`Easy to miss on sales alone: ${prob.label} looks fine on ${sales.name} (${fmtMoney(prob.s)}), yet each sale keeps only ${fmtPct(prob.m)} against ${fmtPct(M)} elsewhere.`);

  // what to do
  let one = '', because = '';
  if (why[0]?.label === 'discount' && dv && levels.length > 1) {
    // the deepest discount that still earns at least the average margin
    // judged on the group's own deals when there are enough, otherwise on every deal
    const good = (ls: typeof levels) => ls.filter(l => l.n >= 2 && l.s && l.p / l.s >= Math.max(M * 0.9, 0));
    const own = prob.idx.length >= 10 ? discountLevels(mo, dv, prob.idx) : [];
    const use = own.length > 1 && good(own).length ? own : levels;
    const ok = good(use);
    const cap = ok.length ? Math.max(...ok.map(l => l.hi)) : 0;
    let gain = 0, hit = 0;
    for (const i of prob.idx) { const d = dv[i]; if (!(d > cap + 1e-9) || d >= 1 || !isFinite(mo.sv[i])) continue; gain += mo.sv[i] / (1 - d) * (d - cap); hit++; }
    const below = use.filter(l => l.hi <= cap + 1e-9), above = use.filter(l => l.lo > cap + 1e-9);
    const mB = sum(below.map(l => l.p)) / sum(below.map(l => l.s)), mA = sum(above.map(l => l.p)) / sum(above.map(l => l.s));
    a.actions.push(`Cap ${disc!.name} on ${prob.label} at ${fmtPct(cap, 0)}${isFinite(mB) && isFinite(mA) ? `: ${use === own ? `its ` : ''}deals at or below it earn ${fmtPct(mB)} margin, deals above it earn ${fmtPct(mA)}` : ''}.${hit ? ` Holding the ${plural(hit, 'deeper deal')} to the cap would have kept about ${fmtMoney(gain)} more ${profit.name}, if the same quantities sold.` : ''}`);
    one = `the discounting on ${prob.label}`;
    because = `it brings ${fmtPct(prob.sShare, 0)} of ${sales.name} but ${losing ? 'loses money' : `only ${fmtPct(prob.pShare, 0)} of ${profit.name}`}, and its ${fmtPct(why[0].inside)} average discount (against ${fmtPct(why[0].outside)} elsewhere) is the clearest link to the lost margin`;
    a.assumptions.push('The discount estimate keeps quantities the same; smaller discounts can lose some volume, so treat it as the upper end.');
  } else if (why[0]) {
    const w = why[0];
    a.actions.push(/returns|returnRate/.test(w.label) ? `Find out why ${prob.label} sales come back so often (product quality, wrong expectations, damage in transit) and fix the top cause; returns are eating its margin.` : /cost|shipCost/.test(w.label) ? `Cut ${w.col.name} on ${prob.label} or price it in: it is the clearest link to the lost margin.` : `Look hard at ${w.col.name} for ${prob.label}: it is the clearest link to the weak margin.`);
    one = `${w.col.name} on ${prob.label}`;
    because = `${prob.label} brings ${fmtPct(prob.sShare, 0)} of ${sales.name} at only ${fmtPct(prob.m)} margin, and ${w.col.name} is what sets it apart`;
  } else {
    a.actions.push(`Review price and cost per sale for ${prob.label}: it sells well but keeps only ${fmtPct(prob.m)} of each sale.`);
    one = `pricing on ${prob.label}`;
    because = `it brings ${fmtPct(prob.sShare, 0)} of ${sales.name} but keeps only ${fmtPct(prob.m)} of it, against ${fmtPct(M)} overall`;
  }
  const top2 = cells.filter(c => c.short > 0).slice(0, 2);
  if (top2.length) a.actions.push(`Start with ${list(top2.map(c => c.label))}: together ${fmtPct(sum(top2.map(c => c.s)) / S, 0)} of ${sales.name} at ${fmtPct(sum(top2.map(c => c.p)) / sum(top2.map(c => c.s)))} margin; bringing ${top2.length === 1 ? 'it' : 'them'} to the average margin is worth about ${fmtMoney(sum(top2.map(c => c.short)))}.`);
  a.actions.push(`Report ${profit.name} and margin next to ${sales.name} for every ${prob.dim.name}${second ? ` and ${second.name}` : ''}, and reward profitable sales rather than volume.`);
  a.actions.push(`If I were the business manager, the ONE thing I would change first is ${one}, because ${because}.`);
  a.assumptions.push(`Margin is ${profit.name} divided by ${sales.name}. "Profit short of the average margin" is what a group would have earned at the overall ${fmtPct(M)} margin, minus what it earned.`);
  a.used = f.usedColumns();
  return a;
}

// ── a plain ranking: which group is most or least profitable ────────────

export function profitability(f: Frame, q: string): Analysis | Lacking {
  const mo = moneyOf(f);
  if (Array.isArray(mo)) return lacking(f, 'profitability', 'Profitability', mo);
  const { sales, profit, M } = mo;
  const dims = slicers(f, [sales, profit]);
  const named = mentioned(f, q).filter(c => dims.includes(c));
  const pick = named.length ? named : dims.map(d => ({ d, s: spread(mo, groupsOf(mo, d)) })).sort((x, y) => y.s - x.s).slice(0, 1).map(x => x.d);
  if (!pick.length) return lacking(f, 'profitability', 'Profitability', ['a column to group by, such as region, category or channel']);
  const least = /\b(least|less|lowest|worst|weakest|bottom|thinnest)\b/i.test(q);
  const most = /\b(most|more|highest|best|strongest|top)\b/i.test(q) && !least;
  const neutral = !most && !least;
  const a = base(f, 'profitability', neutral ? `Margin by ${pick[0].name}` : `${most ? 'Most' : 'Least'} profitable ${pick[0].name}`, q);
  f.note('sales', sales.name); f.note('profit', profit.name);
  pick.slice(0, 3).forEach((d, k) => {
    const gs = groupsOf(mo, d).filter(g => g.s);
    gs.sort((x, y) => (most ? y.m - x.m : x.m - y.m));
    const g = gs[0], other = gs[gs.length - 1];
    const line = neutral ? `Margin by ${d.name}: ${list(gs.map(x => `${x.label} ${fmtPct(x.m)}`))}, against ${fmtPct(M)} overall. ${g.label} keeps the least of each sale.` : `${g.label} is the ${most ? 'most' : 'least'} profitable ${d.name}: ${fmtPct(g.m)} margin (${fmtMoney(g.p)} ${profit.name} on ${fmtMoney(g.s)} ${sales.name}), against ${fmtPct(M)} overall. The ${most ? 'least' : 'most'} profitable is ${other.label} at ${fmtPct(other.m)}.`;
    if (k === 0) a.headline = line; else a.findings.push(line);
    const bySales = gs.slice().sort((x, y) => y.s - x.s);
    if (k === 0 && !most && bySales.indexOf(g) < bySales.length / 2 && g.short > Math.abs(mo.P) * 0.02) a.findings.push(`${g.label} is among the bigger ${d.name} groups on ${sales.name} (number ${bySales.indexOf(g) + 1} of ${gs.length}), so its weak margin costs real money: about ${fmtMoney(Math.max(0, g.short))} short of the average margin.`);
    a.tables.push({ title: `Margin by ${d.name}`, headers: [d.name, 'Rows', `${sales.name}`, `${profit.name}`, 'Margin', 'Share of sales', 'Share of profit'], rows: gs.map(x => [x.label, x.idx.length, money(x.s), money(x.p), pctCell(x.m), pctCell(x.sShare), pctCell(x.pShare)]), formats: [undefined, '#,##0', '#,##0', '#,##0', '0.0%', '0.0%', '0.0%'], chart: { label: 0, value: 4, type: 'column' } });
  });
  a.assumptions.push(`Margin is ${profit.name} divided by ${sales.name}, added up per group.`);
  a.used = f.usedColumns();
  return a;
}
