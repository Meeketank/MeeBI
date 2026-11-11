// Sales and operations questions: where money is lost and what discount policy
// to set, forecasts with how far to trust them, shipping efficiency, customer
// value and churn, and which markets to grow, fix or drop.

import {
  Frame, fmtMoney, fmtNum, fmtPct, groupBy, list, mean, median, monthIndex, monthLabel, ols, plural, quantile, finite, sum, yearOf, type Col,
} from './frame';
import { parseChange, segmentIn } from './hr';
import type { Analysis, Cell, Lacking } from './types';

const base = (f: Frame, intent: string, title: string, question: string): Analysis => ({
  intent, title, question, table: f.name, headline: '', findings: [], actions: [], tables: [], used: [], gaps: [], assumptions: [],
});
const lacking = (f: Frame, intent: string, title: string, need: string[]): Lacking => ({ intent, title, table: f.name, need, have: f.sheetCols.slice(0, 30).map(c => c.name) });
const pctCell = (x: number) => (isFinite(x) ? Math.round(x * 10000) / 10000 : null);
const money = (x: number) => (isFinite(x) ? Math.round(x * 100) / 100 : null);
const r2 = (x: number) => (isFinite(x) ? Math.round(x * 100) / 100 : null);

export function salesCol(f: Frame): Col | undefined { return f.use('sales') ?? (f.profile.money ? (() => { const c = f.col(f.profile.money!.name); if (c && !/profit/i.test(c.name)) f.note('sales', c.name); return c && !/profit/i.test(c.name) ? c : undefined; })() : undefined); }
function dateCol(f: Frame): Col | undefined {
  const d = f.use('orderDate');
  if (d) return d;
  const t = f.profile.trendDate;
  if (t) { f.note('date', t.name); return f.col(t.name); }
  return undefined;
}
/** discount as a share 0..1 (a column holding 10 for 10% is divided by 100) */
export function discountShare(f: Frame, c: Col): Float64Array {
  const v = f.num(c);
  const max = Math.max(...finite(v));
  if (max <= 1.0001) return v;
  const out = new Float64Array(v.length);
  for (let i = 0; i < v.length; i++) out[i] = v[i] / 100;
  return out;
}
function targetYear(q: string, lastYear: number): number {
  const m = /\b(?:fy\s*'?)?((?:19|20)\d{2})\b/i.exec(q);
  const y = m ? parseInt(m[1], 10) : NaN;
  return isFinite(y) && y > lastYear ? y : lastYear + 1;
}
function geoCol(f: Frame, q: string): Col | undefined {
  const order = /countr/i.test(q) ? ['country', 'market', 'region', 'state', 'city'] : /market/i.test(q) ? ['market', 'country', 'region'] : /region/i.test(q) ? ['region', 'market', 'country'] : /state/i.test(q) ? ['state', 'country', 'region'] : /cit(y|ies)/i.test(q) ? ['city', 'state', 'country'] : ['country', 'market', 'region', 'state', 'city'];
  for (const k of order) { const c = f.use(k); if (c && c.p.distinct >= 2) return c; }
  return undefined;
}
function sumBy(idx: number[], v: Float64Array): number { let s = 0; for (const i of idx) if (isFinite(v[i])) s += v[i]; return s; }

// ── where money is lost, and the discount policy ─────────────────────────

const BANDS = [[-1, 0, 'No discount'], [0, 0.1, 'Up to 10%'], [0.1, 0.2, '10% to 20%'], [0.2, 0.3, '20% to 30%'], [0.3, 0.4, '30% to 40%'], [0.4, 0.5, '40% to 50%'], [0.5, 1.01, 'Over 50%']] as const;
const bandOf = (d: number) => BANDS.findIndex(([lo, hi]) => (lo < 0 ? d <= 0 : d > lo && d <= hi));

export function lossDrivers(f: Frame, q: string): Analysis | Lacking {
  const profit = f.use('profit');
  if (!profit) return lacking(f, 'loss', 'Profit and losses', ['a profit column']);
  const a = base(f, 'loss', 'Where money is lost and the discount policy', q);
  const pv = f.num(profit);
  const sales = salesCol(f);
  const sv = sales ? f.num(sales) : null;
  const disc = f.use('discount');
  const dv = disc ? discountShare(f, disc) : null;
  const total = sum(pv);
  let lossN = 0, lossSum = 0, rows = 0;
  for (let i = 0; i < f.n; i++) if (isFinite(pv[i])) { rows++; if (pv[i] < 0) { lossN++; lossSum += pv[i]; } }
  const salesTotal = sv ? sum(sv) : NaN;
  a.headline = `${plural(lossN, f.profile.subject.one === 'row' ? 'row' : f.profile.subject.one)} out of ${rows.toLocaleString('en-US')} (${fmtPct(lossN / Math.max(1, rows), 0)}) lose money, ${fmtMoney(-lossSum)} in total, against a net ${profit.name} of ${fmtMoney(total)}${sv ? ` on ${fmtMoney(salesTotal)} ${sales!.name} (margin ${fmtPct(total / salesTotal)})` : ''}.`;
  // where: product groups and places
  const dims = [f.use('subCategory'), f.use('category'), f.find('product', { kinds: ['key'] }) && f.find('product', { kinds: ['key'] })!.p.distinct <= 60 ? f.use('product', { kinds: ['key'] }) : undefined, geoCol(f, q), f.use('segment')].filter((c, i, arr): c is Col => !!c && arr.indexOf(c) === i);
  for (const d of dims.slice(0, 3)) {
    const gs = groupBy(f, d).map(g => {
      const net = sumBy(g.idx, pv);
      const loss = g.idx.reduce((s, i) => s + (pv[i] < 0 ? pv[i] : 0), 0);
      const share = g.idx.filter(i => pv[i] < 0).length / g.idx.length;
      return [g.label, g.idx.length, sv ? money(sumBy(g.idx, sv)) : null, money(net), sv ? pctCell(net / sumBy(g.idx, sv)) : null, money(-loss), pctCell(share), dv ? pctCell(mean(g.idx.map(i => dv[i]))) : null] as Cell[];
    }).sort((x, z) => (x[3] as number) - (z[3] as number));
    const keep = [0, 1, ...(sv ? [2] : []), 3, ...(sv ? [4] : []), 5, 6, ...(dv ? [7] : [])];
    const H = [d.name, 'Rows', `Total ${sales?.name ?? ''}`, `Net ${profit.name}`, 'Margin', 'Lost on loss-making rows', 'Loss-making share', 'Average discount'];
    const F = [undefined, '#,##0', '#,##0', '#,##0', '0.0%', '#,##0', '0.0%', '0.0%'];
    a.tables.push({ title: `Profit by ${d.name}`, headers: keep.map(k => H[k]), rows: gs.slice(0, 40).map(r => keep.map(k => r[k])), formats: keep.map(k => F[k]), chart: { label: 0, value: keep.indexOf(3), type: 'bar' } });
    const losers = gs.filter(g => (g[3] as number) < 0);
    if (losers.length) a.findings.push(`${d.name}: ${list(losers.slice(0, 4).map(g => `${g[0]} (${fmtMoney(g[3] as number)})`))} ${losers.length === 1 ? 'loses' : 'lose'} money overall.`);
    else a.findings.push(`${d.name}: every group is profitable overall; the weakest is ${gs[0]?.[0]} at ${fmtMoney(gs[0]?.[3] as number)}.`);
  }
  // discount bands
  if (dv && sv) {
    const band = BANDS.map(() => ({ n: 0, s: 0, p: 0, loss: 0 }));
    for (let i = 0; i < f.n; i++) {
      if (!isFinite(dv[i]) || !isFinite(pv[i])) continue;
      const b = band[bandOf(dv[i])];
      if (!b) continue;
      b.n++; b.s += isFinite(sv[i]) ? sv[i] : 0; b.p += pv[i]; if (pv[i] < 0) b.loss++;
    }
    const rowsB: Cell[][] = BANDS.map(([, , label], k) => [label, band[k].n, money(band[k].s), money(band[k].p), pctCell(band[k].p / band[k].s), pctCell(band[k].loss / Math.max(1, band[k].n))]).filter((_, k) => band[k].n);
    a.tables.push({ title: 'Profit by discount level', headers: ['Discount', 'Rows', `Total ${sales!.name}`, `Net ${profit.name}`, 'Margin', 'Loss-making share'], rows: rowsB, formats: [undefined, '#,##0', '#,##0', '#,##0', '0.0%', '0.0%'], chart: { label: 0, value: 4, type: 'column' } });
    // highest discount band that still makes money
    let cap = 0;
    BANDS.forEach(([, hi], k) => { if (band[k].n >= 10 && band[k].p > 0 && hi <= 1) cap = Math.max(cap, hi); });
    const firstLoss = BANDS.findIndex((_, k) => band[k].n >= 10 && band[k].p < 0);
    if (firstLoss > 0) {
      cap = Math.min(cap, BANDS[firstLoss][0] as number);
      a.findings.push(`Discounts above ${fmtPct(cap, 0)} lose money on average: ${list(BANDS.map((b, k) => (k >= firstLoss && band[k].n ? `${b[2]} runs at ${fmtPct(band[k].p / band[k].s, 0)} margin` : '')).filter(Boolean).slice(0, 3))}.`);
    }
    // per product group caps
    const grp = f.find('subCategory') ?? f.find('category');
    const capRows: Cell[][] = [];
    if (grp) {
      for (const g of groupBy(f, grp)) {
        const by = BANDS.map(() => ({ n: 0, s: 0, p: 0 }));
        for (const i of g.idx) { const b = by[bandOf(dv[i])]; if (b && isFinite(pv[i])) { b.n++; b.s += sv[i] || 0; b.p += pv[i]; } }
        let gc = -1;
        BANDS.forEach(([, hi], k) => { if (by[k].n >= 5 && by[k].p > 0) gc = Math.max(gc, hi as number); });
        const lossAt = BANDS.findIndex((_, k) => by[k].n >= 5 && by[k].p < 0);
        if (lossAt >= 0) gc = Math.min(gc < 0 ? 0 : gc, BANDS[lossAt][0] as number);
        const net = sumBy(g.idx, pv);
        capRows.push([g.label, money(net), pctCell(mean(g.idx.map(i => dv[i]))), gc < 0 ? 0 : pctCell(Math.max(0, gc)), gc <= 0 ? 'No discounts; fix price or cost' : `Cap at ${fmtPct(Math.max(0, gc), 0)}`]);
      }
      capRows.sort((x, z) => (x[1] as number) - (z[1] as number));
      a.tables.push({ title: `Discount cap by ${grp.name}`, headers: [grp.name, `Net ${profit.name}`, 'Average discount now', 'Highest profitable discount', 'Policy'], rows: capRows, formats: [undefined, '#,##0', '0.0%', '0%', undefined] });
    }
    // what the cap would have earned, same volumes
    let gain = 0, affected = 0;
    const capOf = new Map(capRows.map(r => [String(r[0]).toLowerCase(), r[3] as number]));
    const gt = grp ? f.txt(grp) : null;
    for (let i = 0; i < f.n; i++) {
      const d = dv[i];
      const c = Math.min(cap, gt ? capOf.get(gt[i].toLowerCase()) ?? cap : cap);
      if (!(d > c) || !isFinite(sv[i]) || d >= 1) continue;
      const listPrice = sv[i] / (1 - d);
      gain += listPrice * (d - c);
      affected++;
    }
    const fy = targetYear(q, (() => { const dc = dateCol(f); return dc ? Math.max(...finite(f.num(dc)).map(yearOf)) : new Date().getFullYear(); })());
    a.actions.push(`Set the FY${fy} discount policy to a ${fmtPct(cap, 0)} ceiling overall, with the group caps in the table (no discount at all where the cap is 0%).`,
      'Require a manager approval for anything above the cap, and review approvals every month.',
      'Where a group loses money even without discounts, raise the price, cut the cost to serve, or stop selling it in the places it loses money.');
    if (affected) a.findings.push(`With those caps, the ${plural(affected, 'row')} discounted above them would have brought in about ${fmtMoney(gain)} more ${profit.name}, if the same quantities still sold.`);
    a.assumptions.push('The policy estimate keeps quantities the same; deeper cuts to discounts can lose some volume, so treat it as the upper end.');
  } else if (!dv) a.gaps.push('No discount column, so a discount policy could not be worked out.');
  a.used = f.usedColumns();
  return a;
}

// ── forecasting ───────────────────────────────────────────────────────────

interface Fit { predict: (mi: number) => number; resid: number }

/** Linear trend with a month-of-year pattern, fitted on monthly totals. */
function fitSeries(series: Map<number, number>, from: number, to: number): Fit | null {
  const months: number[] = [];
  for (let m = from; m <= to; m++) months.push(m);
  if (months.length < 6) return null;
  const y = months.map(m => series.get(m) ?? 0);
  const avg = mean(y);
  if (!(avg > 0)) return null;
  // month-of-year pattern (only with two years or more)
  const season = new Array(12).fill(1);
  if (months.length >= 24) {
    const byYear = new Map<number, number[]>();
    months.forEach((m, k) => { const yr = Math.floor(m / 12); let l = byYear.get(yr); if (!l) byYear.set(yr, l = []); l.push(y[k]); });
    const ratios: number[][] = Array.from({ length: 12 }, () => []);
    months.forEach((m, k) => { const l = byYear.get(Math.floor(m / 12))!; if (l.length === 12) { const ya = mean(l); if (ya > 0) ratios[m % 12].push(y[k] / ya); } });
    for (let k = 0; k < 12; k++) if (ratios[k].length) season[k] = mean(ratios[k]);
    const sAvg = mean(season); for (let k = 0; k < 12; k++) season[k] /= sAvg;
  }
  // a month of the year that never sells (a closed season, or gaps in the data) has a seasonal
  // factor near zero: dividing by it would blow the fit up, so those months stay out of the line
  const fitK = months.map((m, k) => k).filter(k => season[months[k] % 12] > 0.05);
  const X = fitK.map(k => [months[k] - from]);
  const Y = fitK.map(k => y[k] / season[months[k] % 12]);
  const b = ols(X, Y);
  if (b && !b.every(Number.isFinite)) return null;
  if (!b) return null;
  // past the data the trend is damped, so a long way out it levels off instead of running away
  const PHI = 0.97, span = to - from;
  const predict = (mi: number) => {
    const h = mi - to;
    const t = h <= 0 ? mi - from : span + (PHI * (1 - PHI ** h)) / (1 - PHI);
    return Math.max(0, (b[0] + b[1] * t) * season[mi % 12]);
  };
  const res = months.map((m, k) => y[k] - predict(m));
  return { predict, resid: Math.sqrt(mean(res.map(r => r * r))) };
}

function reliability(mape: number): string { return !isFinite(mape) ? 'Unknown' : mape < 0.1 ? 'High' : mape < 0.2 ? 'Medium' : mape < 0.35 ? 'Low' : 'Very low'; }

export function forecast(f: Frame, q: string): Analysis | Lacking {
  const d = dateCol(f);
  const askedNum = /quantit|units|volume|orders?\b/i.test(q) && !/sales|revenue/i.test(q);
  const val = askedNum ? f.use('quantity') ?? salesCol(f) : /profit/i.test(q) ? f.use('profit') ?? salesCol(f) : salesCol(f) ?? f.use('quantity') ?? (f.profile.sums[0] ? f.col(f.profile.sums[0].name) : undefined);
  if (!d || !val) return lacking(f, 'forecast', 'Forecast', [...(!d ? ['a date column'] : []), ...(!val ? ['a sales or amount column'] : [])]);
  const a = base(f, 'forecast', `${val.name} forecast`, q);
  const dv = f.num(d), vv = f.num(val);
  const mi = new Int32Array(f.n);
  let lo = Infinity, hi = -Infinity;
  for (let i = 0; i < f.n; i++) { if (!isFinite(dv[i])) { mi[i] = -1; continue; } mi[i] = monthIndex(dv[i]); lo = Math.min(lo, mi[i]); hi = Math.max(hi, mi[i]); }
  if (!isFinite(lo) || hi - lo < 5) return lacking(f, 'forecast', 'Forecast', ['at least six months of dated history']);
  // a last month with much less than usual is probably not finished
  const series = (idx?: number[]) => { const s = new Map<number, number>(); for (const i of idx ?? Array.from({ length: f.n }, (_, k) => k)) if (mi[i] >= 0 && isFinite(vv[i])) s.set(mi[i], (s.get(mi[i]) ?? 0) + vv[i]); return s; };
  const all = series();
  let last = hi;
  const typical = median([...all.values()]);
  if ((all.get(hi) ?? 0) < typical * 0.5) { last = hi - 1; a.assumptions.push(`${monthLabel(hi)} looks unfinished, so it is left out of the fit.`); }
  const lastYear = Math.floor(last / 12) - (last % 12 === 11 ? 0 : 1);
  const ty = targetYear(q, Math.floor(last / 12));
  const start = ty * 12, end = ty * 12 + 11;
  const gap = start - last;
  const hold = last - lo + 1 >= 36 ? 12 : last - lo + 1 >= 18 ? 6 : 0;
  const run = (s: Map<number, number>) => {
    const fit = fitSeries(s, lo, last);
    if (!fit) return null;
    let mape = NaN;
    if (hold) {
      const back = fitSeries(s, lo, last - hold);
      if (back) {
        let act = 0, pred = 0;
        for (let m = last - hold + 1; m <= last; m++) { act += s.get(m) ?? 0; pred += back.predict(m); }
        mape = act ? Math.abs(pred - act) / act : NaN;
      }
    }
    let total = 0;
    for (let m = start; m <= end; m++) total += fit.predict(m);
    let prev = 0;
    for (let m = lastYear * 12; m < lastYear * 12 + 12; m++) prev += s.get(m) ?? 0;
    return { fit, mape, total, prev };
  };
  const overall = run(all);
  if (!overall) return lacking(f, 'forecast', 'Forecast', ['more dated history']);
  const far = gap > 24;
  const rel = (m: number) => { const r = reliability(m); return far && r !== 'Very low' ? ({ High: 'Medium', Medium: 'Low', Low: 'Very low', Unknown: 'Unknown' } as Record<string, string>)[r] : r; };
  // compare with the year just before the forecast: when that year is not finished in the data,
  // its missing months are filled from the same fit (and the answer says so)
  let cmpYear = lastYear, cmpTotal = overall.prev, cmpNote = '';
  if (ty - 1 > lastYear && ty - 1 === Math.floor(last / 12)) {
    let prev = 0;
    for (let m = (ty - 1) * 12; m < ty * 12; m++) prev += m <= last ? all.get(m) ?? 0 : overall.fit.predict(m);
    const filled = ty * 12 - 1 - last;
    if (prev > 0) { cmpYear = ty - 1; cmpTotal = prev; cmpNote = filled > 0 ? `, its last ${filled === 1 ? 'month' : `${filled} months`} forecast too` : ''; }
  }
  const pctMove = (x: number) => fmtPct(Math.abs(x), Math.abs(x) < 0.01 ? 1 : 0);
  const move = (x: number) => (Math.abs(x) < 0.0005 ? 'about level with' : `${x >= 0 ? 'up' : 'down'} ${pctMove(x)} on`);
  // "next 3 months", "next quarter", "coming 6 months": the months straight after the data
  const nm = /\b(?:next|coming|upcoming|following)\s+(\d+|one|two|three|four|five|six|nine|twelve)\s+months?\b/i.exec(q);
  const words: Record<string, number> = { one: 1, two: 2, three: 3, four: 4, five: 5, six: 6, nine: 9, twelve: 12 };
  const ahead = nm ? (words[nm[1].toLowerCase()] ?? parseInt(nm[1], 10)) : /\bnext\s+quarter\b/i.test(q) ? 3 : /\bnext\s+month\b/i.test(q) ? 1 : 0;
  if (ahead > 0 && ahead <= 24) {
    let tot = 0; const parts: string[] = [];
    for (let m = last + 1; m <= last + ahead; m++) { const v = overall.fit.predict(m); tot += v; if (ahead <= 6) parts.push(`${monthLabel(m)} ${fmtMoney(v)}`); }
    let before = 0; for (let m = last - ahead + 1; m <= last; m++) before += all.get(m) ?? 0;
    a.findings.unshift(`The next ${ahead === 1 ? 'month' : `${ahead} months`} (${monthLabel(last + 1)}${ahead > 1 ? ` to ${monthLabel(last + ahead)}` : ''}) come to about ${fmtMoney(tot)}${before > 0 ? `, ${move(tot / before - 1)} the ${ahead === 1 ? 'month' : `${ahead} months`} before` : ''}${parts.length > 1 ? `: ${parts.join(', ')}` : ''}.`);
  }
  a.headline = `${val.name} for ${ty} is forecast at about ${fmtMoney(overall.total)}${cmpTotal ? `, ${move(overall.total / cmpTotal - 1)} ${cmpYear} (${fmtMoney(cmpTotal)}${cmpNote})` : ''}. Reliability: ${rel(overall.mape)}${isFinite(overall.mape) ? `, the method was off by ${fmtPct(overall.mape, 0)} when tested on the last ${hold} months` : ''}.`;
  if (far) a.findings.push(`The data ends in ${monthLabel(last)}, ${Math.round(gap / 12)} years before ${ty}, so the forecast extends the past trend a long way and the reliability is lowered one step.`);
  // monthly table with a range
  const z = 1.28;
  const mrows: Cell[][] = [];
  for (let m = start; m <= end; m++) {
    const p = overall.fit.predict(m);
    const spread = overall.fit.resid * z * Math.sqrt(1 + Math.min(24, Math.max(0, m - last)) / 12);
    mrows.push([monthLabel(m), money(p), money(Math.max(0, p - spread)), money(p + spread)]);
  }
  a.tables.push({ title: `${ty} monthly forecast`, headers: ['Month', `Forecast ${val.name}`, 'Low (80% range)', 'High (80% range)'], rows: mrows, formats: [undefined, '#,##0', '#,##0', '#,##0'], chart: { label: 0, value: 1, type: 'line' } });
  // breakdowns the question asks for, or the best slicers
  const want = ['market', 'segment', 'category', 'subCategory', 'region', 'country', 'product', 'department'].filter(k => new RegExp(k === 'subCategory' ? 'sub[\\s-]*categor' : k === 'category' ? '(?<!sub[\\s-]*)categor' : k === 'country' ? 'countr' : k, 'i').test(q));
  let dimCols = want.map(k => f.use(k)).filter((c): c is Col => !!c);
  if (!dimCols.length) dimCols = f.profile.categories.slice(0, 2).map(c => f.col(c.name)!).filter(Boolean);
  for (const dc of dimCols.slice(0, 4)) {
    const rows: Cell[][] = [];
    for (const g of groupBy(f, dc).slice(0, 20)) {
      const r = run(series(g.idx));
      if (!r) continue;
      rows.push([g.label, money(r.prev), money(r.total), r.prev ? pctCell(r.total / r.prev - 1) : null, pctCell(r.mape), rel(r.mape)]);
    }
    rows.sort((x, y) => ((y[2] as number) ?? 0) - ((x[2] as number) ?? 0));
    a.tables.push({ title: `${ty} forecast by ${dc.name}`, headers: [dc.name, `${lastYear} actual`, `${ty} forecast`, 'Growth', 'Test error', 'Reliability'], rows, formats: [undefined, '#,##0', '#,##0', '0.0%', '0.0%', undefined], chart: { label: 0, value: 2, type: 'column' } });
    const fast = rows.filter(r => typeof r[3] === 'number').sort((x, y) => (y[3] as number) - (x[3] as number));
    if (fast[0]) a.findings.push(`By ${dc.name}: ${fast[0][0]} grows fastest (${fmtPct(fast[0][3] as number, 0)})${fast.length > 1 ? `, ${fast[fast.length - 1][0]} the slowest (${fmtPct(fast[fast.length - 1][3] as number, 0)})` : ''}.`);
    const weak = rows.filter(r => r[5] === 'Low' || r[5] === 'Very low').map(r => String(r[0]));
    if (weak.length) a.findings.push(`Treat ${list(weak.slice(0, 4))} with care: ${weak.length === 1 ? 'its' : 'their'} history is too uneven for a tight forecast.`);
  }
  a.actions.push('Plan stock and staffing on the forecast, but keep a buffer equal to the gap between the forecast and the low end of its range.',
    'Re-run this forecast every quarter as new months come in; the error shrinks as the history grows.');
  a.used = f.usedColumns();
  a.assumptions.push('Each forecast is a trend line on monthly totals with each month\'s usual seasonal lift or dip; beyond the data the trend is damped so it levels off rather than running away.', `Reliability comes from hiding the last ${hold || 'few'} months, forecasting them, and comparing with what actually happened.`);
  return a;
}

// ── shipping efficiency ───────────────────────────────────────────────────

const MODE_RANK: [RegExp, number][] = [[/same\s*day|instant|immediate|express\s*same/i, 4], [/first|overnight|next\s*day|express|priority|premium|air/i, 3], [/second|two\s*day|2\s*day|expedited/i, 2], [/standard|regular|ground|normal|economy|surface|road|sea/i, 1]];
const PRIO_RANK: [RegExp, number][] = [[/critical|urgent|immediate|p0|p1\b|highest/i, 4], [/high/i, 3], [/medium|normal|moderate|p2/i, 2], [/low|p3|lowest|not\s*specified|none/i, 1]];
const rankOf = (s: string, table: [RegExp, number][]) => { for (const [re, r] of table) if (re.test(s)) return r; return 0; };

export function shipping(f: Frame, q: string): Analysis | Lacking {
  const mode = f.use('shipMode');
  if (!mode) return lacking(f, 'shipping', 'Shipping efficiency', ['a ship mode or delivery method column']);
  const a = base(f, 'shipping', 'Shipping efficiency', q);
  const prio = f.use('priority');
  const od = f.use('orderDate'), sd = f.use('shipDate');
  const cost = f.use('shipCost');
  const sales = salesCol(f);
  const odv = od ? f.num(od) : null, sdv = sd ? f.num(sd) : null;
  const days = new Float64Array(f.n).fill(NaN);
  if (odv && sdv) for (let i = 0; i < f.n; i++) if (isFinite(odv[i]) && isFinite(sdv[i])) days[i] = sdv[i] - odv[i];
  const cv = cost ? f.num(cost) : null, sv = sales ? f.num(sales) : null;
  const modes = groupBy(f, mode);
  const avgDays = new Map(modes.map(g => [g.label, mean(g.idx.map(i => days[i]))]));
  // modes ranked by name, or by speed when the names say nothing
  const speedRank = new Map<string, number>();
  const named = modes.every(g => rankOf(g.label, MODE_RANK) > 0);
  if (named) for (const g of modes) speedRank.set(g.label, rankOf(g.label, MODE_RANK));
  else [...modes].sort((x, z) => (avgDays.get(x.label) ?? 0) - (avgDays.get(z.label) ?? 0)).forEach((g, k, arr) => speedRank.set(g.label, Math.max(1, 4 - Math.round((k / Math.max(1, arr.length - 1)) * 3))));
  const rows: Cell[][] = modes.map(g => [g.label, g.idx.length, pctCell(g.idx.length / f.n), r2(avgDays.get(g.label)!), cv ? money(mean(g.idx.map(i => cv[i]))) : null, cv && sv ? pctCell(sumBy(g.idx, cv) / sumBy(g.idx, sv)) : null]);
  const keep = [0, 1, 2, ...(odv && sdv ? [3] : []), ...(cv ? [4] : []), ...(cv && sv ? [5] : [])];
  const H = [mode.name, 'Orders', 'Share', 'Average days to ship', `Average ${cost?.name ?? 'cost'}`, 'Shipping cost as share of sales'];
  const F = [undefined, '#,##0', '0.0%', '0.0', '#,##0.00', '0.0%'];
  a.tables.push({ title: `Shipping by ${mode.name}`, headers: keep.map(k => H[k]), rows: rows.map(r => keep.map(k => r[k])), formats: keep.map(k => F[k]), chart: { label: 0, value: keep.includes(3) ? keep.indexOf(3) : 1, type: 'column' } });
  if (odv && sdv) {
    const sorted = [...modes].sort((x, z) => (speedRank.get(z.label) ?? 0) - (speedRank.get(x.label) ?? 0));
    a.headline = `By average days from order to shipping: ${list(sorted.map(g => `${g.label} ${fmtNum(avgDays.get(g.label)!, 1)}`))}.`;
    for (let k = 1; k < sorted.length; k++) {
      const faster = sorted[k - 1], slower = sorted[k];
      if ((avgDays.get(faster.label) ?? 0) >= (avgDays.get(slower.label) ?? 0) - 0.05) a.findings.push(`${faster.label} is not actually faster than ${slower.label}, so customers paying for speed are not getting it.`);
    }
  } else a.headline = `${list(modes.map(g => `${g.label} ${fmtPct(g.idx.length / f.n, 0)}`))} of orders.`;
  if (prio) {
    const pr = groupBy(f, prio).sort((x, z) => rankOf(z.label, PRIO_RANK) - rankOf(x.label, PRIO_RANK));
    const mt = f.txt(mode);
    const ct: Cell[][] = pr.map(p => [p.label, p.idx.length, ...modes.map(m => pctCell(p.idx.filter(i => mt[i] === m.label).length / p.idx.length)), ...(odv && sdv ? [r2(mean(p.idx.map(i => days[i])))] : [])]);
    a.tables.push({ title: `${mode.name} used for each ${prio.name}`, headers: [prio.name, 'Orders', ...modes.map(m => m.label), ...(odv && sdv ? ['Average days to ship'] : [])], rows: ct, formats: [undefined, '#,##0', ...modes.map(() => '0.0%'), '0.0'] });
    // mismatches
    const pt = f.txt(prio);
    const under: number[] = [], over: number[] = [];
    for (let i = 0; i < f.n; i++) {
      const p = rankOf(pt[i], PRIO_RANK), m = speedRank.get(mt[i]) ?? 0;
      if (!p || !m) continue;
      if (p >= 3 && m <= 1) under.push(i);
      else if (p <= 1 && m >= 3) over.push(i);
    }
    const slowest = [...modes].sort((x, z) => (speedRank.get(x.label) ?? 0) - (speedRank.get(z.label) ?? 0))[0];
    const slowCost = cv ? mean(slowest.idx.map(i => cv[i])) : NaN;
    const overCost = cv ? sumBy(over, cv) - slowCost * over.length : NaN;
    a.findings.push(`${plural(under.length, 'urgent order')} (${fmtPct(under.length / f.n, 1)}) went by the slowest mode, and ${plural(over.length, 'low-priority order')} (${fmtPct(over.length / f.n, 1)}) went by a fast, expensive one${cv && overCost > 0 ? `, costing about ${fmtMoney(overCost)} more than standard shipping` : ''}.`);
    const hiP = pr.filter(p => rankOf(p.label, PRIO_RANK) >= 3), loP = pr.filter(p => rankOf(p.label, PRIO_RANK) === 1);
    if (odv && sdv && hiP.length && loP.length) {
      const dh = mean(hiP.flatMap(p => p.idx).map(i => days[i])), dl = mean(loP.flatMap(p => p.idx).map(i => days[i]));
      a.findings.push(dh < dl - 0.3 ? `Urgent orders do ship faster (${fmtNum(dh, 1)} days against ${fmtNum(dl, 1)}).` : `Urgent orders ship no faster than low-priority ones (${fmtNum(dh, 1)} days against ${fmtNum(dl, 1)}), so priority is not driving the choice of mode.`);
    }
    const who = f.find('order', { kinds: ['key'] }) ?? (f.profile.idCol ? f.col(f.profile.idCol.name) : undefined);
    const wt = who ? f.txt(who) : null;
    a.tables.push({ title: 'Shipping mode mismatches', headers: [who?.name ?? 'Row', prio.name, mode.name, 'Issue', ...(odv && sdv ? ['Days to ship'] : []), ...(cv ? [cost!.name] : [])], rows: [...under.map(i => [i, 'Urgent on slow mode'] as const), ...over.map(i => [i, 'Low priority on fast mode'] as const)].map(([i, why]) => [wt ? wt[i] : `Row ${i + 1}`, pt[i], mt[i], why, ...(odv && sdv ? [days[i]] : []), ...(cv ? [money(cv[i])] : [])]) });
    a.actions.push(`Set a rule: ${(pr.map(p => { const r = rankOf(p.label, PRIO_RANK); const ok = modes.filter(m => { const s = speedRank.get(m.label) ?? 0; return r >= 4 ? s >= 3 : r === 3 ? s >= 2 : r === 2 ? s >= 1 && s <= 3 : s <= 2; }).map(m => m.label); return ok.length ? `${p.label} ships by ${list(ok, 'or')}` : ''; }).filter(Boolean)).join('; ')}.`,
      'Make the order system pick the mode from the priority by default, and ask for a reason when someone overrides it.');
  } else a.gaps.push('No order priority column, so the mode could not be checked against priority.');
  if (!(odv && sdv)) a.gaps.push('No order date and ship date pair, so shipping speed could not be measured.');
  a.used = f.usedColumns();
  return a;
}

// ── customer value, segments, churn and lifetime value ─────────────────────

const RFM_SEG: { name: string; test: (r: number, fq: number, m: number) => boolean; action: string }[] = [
  { name: 'Champions', test: (r, fq, m) => r >= 4 && fq >= 4 && m >= 4, action: 'Reward and invest: loyalty perks, early access, account manager.' },
  { name: 'Loyal', test: (r, fq) => r >= 3 && fq >= 4, action: 'Upsell and cross-sell; ask for referrals.' },
  { name: 'Big spenders', test: (r, fq, m) => r >= 3 && m >= 4, action: 'Keep close with premium offers and bundles.' },
  { name: 'Promising', test: (r, fq) => r >= 4 && fq <= 2, action: 'Nurture: second-purchase offer and onboarding.' },
  { name: 'At risk', test: (r, fq, m) => r <= 2 && (fq >= 3 || m >= 3), action: 'Win back now: personal call, tailored discount within the policy cap.' },
  { name: 'Hibernating', test: (r, fq) => r <= 2 && fq <= 2, action: 'Low-cost reactivation emails only.' },
  { name: 'Need attention', test: () => true, action: 'Targeted offers based on what they bought.' },
];

export function customers(f: Frame, q: string): Analysis | Lacking {
  const cust = f.use('customer', { kinds: ['key', 'cat'] });
  const d = dateCol(f);
  const sales = salesCol(f);
  if (!cust || !d || !sales) return lacking(f, 'customers', 'Customer value and churn', [...(!cust ? ['a customer column'] : []), ...(!d ? ['an order date'] : []), ...(!sales ? ['a sales or amount column'] : [])]);
  const a = base(f, 'customers', 'Customer value, churn risk and lifetime value', q);
  const profit = f.use('profit');
  const order = f.use('order', { kinds: ['key'] });
  const nameCol = f.cols.find(c => c !== cust && /customer\s*name|client\s*name/i.test(c.name));
  const ct = f.txt(cust), dv = f.num(d), sv = f.num(sales), pv = profit ? f.num(profit) : null, ot = order ? f.txt(order) : null;
  const nt = nameCol ? f.txt(nameCol) : null;
  interface C { key: string; name: string; first: number; last: number; orders: Set<string>; dates: number[]; sales: number; profit: number; years: Set<number> }
  const map = new Map<string, C>();
  let asOf = -Infinity;
  for (let i = 0; i < f.n; i++) {
    if (!ct[i] || !isFinite(dv[i])) continue;
    let c = map.get(ct[i]);
    if (!c) map.set(ct[i], c = { key: ct[i], name: nt ? nt[i] : ct[i], first: dv[i], last: dv[i], orders: new Set(), dates: [], sales: 0, profit: 0, years: new Set() });
    c.first = Math.min(c.first, dv[i]); c.last = Math.max(c.last, dv[i]);
    const ok = ot ? ot[i] : String(Math.floor(dv[i]));
    if (!c.orders.has(ok)) { c.orders.add(ok); c.dates.push(Math.floor(dv[i])); }
    if (isFinite(sv[i])) c.sales += sv[i];
    if (pv && isFinite(pv[i])) c.profit += pv[i];
    c.years.add(yearOf(dv[i]));
    asOf = Math.max(asOf, dv[i]);
  }
  const cs = [...map.values()];
  if (cs.length < 10) return lacking(f, 'customers', 'Customer value and churn', ['at least ten customers']);
  // quintile scores
  const score = (vals: number[], higherBetter: boolean) => {
    const s = vals.slice().sort((x, y) => x - y);
    const cuts = [0.2, 0.4, 0.6, 0.8].map(p => quantile(s, p));
    return (v: number) => { let k = 1; for (const c of cuts) if (v > c) k++; return higherBetter ? k : 6 - k; };
  };
  const rec = cs.map(c => asOf - c.last);
  const R = score(rec, false), F = score(cs.map(c => c.orders.size), true), M = score(cs.map(c => c.sales), true);
  // the usual gap between a customer's orders
  const gaps: number[] = [];
  for (const c of cs) { const ds = c.dates.sort((x, y) => x - y); for (let k = 1; k < ds.length; k++) if (ds[k] > ds[k - 1]) gaps.push(ds[k] - ds[k - 1]); }
  const medGap = median(gaps) || 90;
  // yearly retention: share of one year's customers who buy again the next year
  const lastY = yearOf(asOf), firstY = yearOf(Math.min(...cs.map(c => c.first)));
  const rets: number[] = [];
  for (let y = firstY; y < lastY; y++) {
    const act = cs.filter(c => c.years.has(y));
    if (act.length >= 10) rets.push(act.filter(c => c.years.has(y + 1)).length / act.length);
  }
  const retention = rets.length ? mean(rets.slice(-3)) : 0.6;
  const disc = 0.1;
  const rowsOut: Cell[][] = [];
  const segCount = new Map<string, { n: number; sales: number; profit: number; clv: number }>();
  const value = (c: C) => (pv ? c.profit : c.sales);
  for (let k = 0; k < cs.length; k++) {
    const c = cs[k];
    const r = R(rec[k]), fq = F(c.orders.size), m = M(c.sales);
    const seg = RFM_SEG.find(s => s.test(r, fq, m))!;
    const ds = c.dates.slice().sort((x, y) => x - y);
    const ownGap = ds.length > 1 ? (ds[ds.length - 1] - ds[0]) / (ds.length - 1) : medGap;
    const typicalGap = Math.max(30, Math.min(ownGap, medGap * 3));
    const since = rec[k];
    const risk = since > typicalGap * 2.5 ? 'High' : since > typicalGap * 1.5 ? 'Medium' : 'Low';
    const ret = Math.min(0.97, retention * (risk === 'High' ? 0.5 : risk === 'Medium' ? 0.8 : 1.1));
    const spanYears = Math.max(1, (c.last - c.first) / 365.25);
    const annual = value(c) / Math.max(spanYears, c.years.size);
    let clv = 0;
    for (let t = 1; t <= 3; t++) clv += annual * ret ** t / (1 + disc) ** t;
    rowsOut.push([c.key, ...(nameCol ? [c.name] : []), seg.name, risk, c.orders.size, money(c.sales), ...(pv ? [money(c.profit)] : []), Math.round(since), money(clv), r, fq, m]);
    const sc = segCount.get(seg.name) ?? { n: 0, sales: 0, profit: 0, clv: 0 };
    sc.n++; sc.sales += c.sales; sc.profit += c.profit; sc.clv += clv; segCount.set(seg.name, sc);
  }
  const off = nameCol ? 1 : 0;
  const iRisk = 2 + off, iSales = 4 + off, iClv = (pv ? 7 : 6) + off;
  const headers = [cust.name, ...(nameCol ? [nameCol.name] : []), 'Segment', 'Churn risk', 'Orders', `Total ${sales.name}`, ...(pv ? [`Total ${profit!.name}`] : []), 'Days since last order', `3-year CLV (${pv ? profit!.name : sales.name})`, 'Recency score', 'Frequency score', 'Value score'];
  const formats = [undefined, ...(nameCol ? [undefined] : []), undefined, undefined, '#,##0', '#,##0', ...(pv ? ['#,##0'] : []), '#,##0', '#,##0', '0', '0', '0'];
  rowsOut.sort((x, y) => (y[iClv] as number) - (x[iClv] as number));
  const totalClv = rowsOut.reduce((s, r) => s + ((r[iClv] as number) || 0), 0);
  const highRisk = rowsOut.filter(r => r[iRisk] === 'High');
  a.headline = `${plural(cs.length, 'customer')}: ${plural(highRisk.length, 'customer')} (${fmtPct(highRisk.length / cs.length, 0)}) ${highRisk.length === 1 ? 'is' : 'are'} at high risk of lapsing, and the whole base is worth about ${fmtMoney(totalClv)} in ${pv ? profit!.name : sales.name} over the next three years.`;
  const segRows: Cell[][] = RFM_SEG.filter(s => segCount.has(s.name)).map(s => { const v = segCount.get(s.name)!; return [s.name, v.n, pctCell(v.n / cs.length), money(v.sales), ...(pv ? [money(v.profit)] : []), money(v.clv / v.n), s.action]; });
  a.tables.push({ title: 'Customer segments', headers: ['Segment', 'Customers', 'Share', `Total ${sales.name}`, ...(pv ? [`Total ${profit!.name}`] : []), 'Average 3-year CLV', 'What to do'], rows: segRows, formats: [undefined, '#,##0', '0.0%', '#,##0', ...(pv ? ['#,##0'] : []), '#,##0', undefined], chart: { label: 0, value: 1, type: 'bar' } });
  const invest = rowsOut.filter(r => r[iRisk] !== 'High' && (r[iClv] as number) > 0).slice(0, 50);
  a.tables.push({ title: 'Customers to invest in', headers, rows: invest, formats });
  const salesCut = quantile(rowsOut.map(r => r[iSales] as number).sort((x, y) => x - y), 0.6);
  const save = rowsOut.filter(r => r[iRisk] === 'High' && (r[iSales] as number) >= salesCut).sort((x, y) => (y[iSales] as number) - (x[iSales] as number));
  a.tables.push({ title: 'Valuable customers at risk', headers, rows: save, formats });
  a.tables.push({ title: 'All customers', headers, rows: rowsOut, formats });
  const top10 = invest.slice(0, 10).reduce((s, r) => s + (r[iClv] as number), 0);
  a.findings.push(`The top ten customers to invest in carry ${fmtPct(top10 / Math.max(1, totalClv), 0)} of the projected value.`);
  a.findings.push(`${plural(save.length, 'high-value customer')} ${save.length === 1 ? 'has' : 'have'} gone quiet for much longer than usual; reach them first.`);
  const champ = segCount.get('Champions');
  if (champ) a.findings.push(`Champions are ${fmtPct(champ.n / cs.length, 0)} of customers but bring ${fmtPct(champ.sales / cs.reduce((s, c) => s + c.sales, 0), 0)} of ${sales.name}.`);
  a.findings.push(`About ${fmtPct(retention, 0)} of a year's customers buy again the next year.`);
  a.actions.push('Give Champions and Loyal customers a named contact and early access; protect them before chasing new ones.',
    'Run a win-back campaign for "Valuable customers at risk" within the next month.',
    'Spend little on Hibernating customers; automated emails are enough.');
  a.used = f.usedColumns();
  a.assumptions.push(`Customers are scored 1 to 5 on how recently, how often and how much they buy, as of ${monthLabel(monthIndex(asOf))}, the latest date in the data.`,
    `Churn risk compares the time since a customer's last order with their usual gap between orders (typical gap across customers: ${fmtNum(medGap, 0)} days).`,
    `CLV is next three years of ${pv ? profit!.name : sales.name} at the customer's yearly rate, kept with a ${fmtPct(retention, 0)} yearly retention (lower for risky customers) and discounted 10% a year.`);
  return a;
}

// ── market expansion ──────────────────────────────────────────────────────

export function marketExpansion(f: Frame, q: string): Analysis | Lacking {
  const geo = geoCol(f, q);
  const sales = salesCol(f);
  if (!geo || !sales) return lacking(f, 'markets', 'Market expansion', [...(!geo ? ['a country, market or region column'] : []), ...(!sales ? ['a sales column'] : [])]);
  const a = base(f, 'markets', 'Where to grow, fix or step back', q);
  const profit = f.use('profit');
  const d = dateCol(f);
  const cust = f.use('customer', { kinds: ['key', 'cat'] });
  const sv = f.num(sales), pv = profit ? f.num(profit) : null, dv = d ? f.num(d) : null, ct = cust ? f.txt(cust) : null;
  const total = sum(sv);
  const lastY = dv ? Math.max(...finite(dv).map(yearOf)) : NaN;
  // only full years count for growth
  const years = dv ? [...new Set(finite(dv).map(yearOf))].sort() : [];
  const fullLast = dv && years.length ? (finite(dv).some(x => yearOf(x) === lastY && new Date(Date.UTC(1899, 11, 30) + x * 864e5).getUTCMonth() === 11) ? lastY : lastY - 1) : NaN;
  type Row = { label: string; sales: number; profit: number; margin: number; share: number; growth: number; recent: number; earlier: number; custs: number; perCust: number };
  const rows: Row[] = [];
  for (const g of groupBy(f, geo)) {
    const s = sumBy(g.idx, sv), p = pv ? sumBy(g.idx, pv) : NaN;
    const byY = new Map<number, number>();
    if (dv) for (const i of g.idx) if (isFinite(dv[i])) { const y = yearOf(dv[i]); byY.set(y, (byY.get(y) ?? 0) + (sv[i] || 0)); }
    const yN = byY.get(fullLast) ?? 0, y1 = byY.get(fullLast - 1) ?? 0, y2 = byY.get(fullLast - 2) ?? 0, y3 = byY.get(fullLast - 3) ?? 0;
    const recent = y1 > 0 ? yN / y1 - 1 : NaN;
    const earlier = y3 > 0 && y2 > 0 ? (y2 / y3 + y1 / y2) / 2 - 1 : y2 > 0 ? y1 / y2 - 1 : NaN;
    const first = years.find(y => (byY.get(y) ?? 0) > 0);
    const span = first !== undefined ? fullLast - first : 0;
    const growth = span >= 1 && first !== undefined && byY.get(first)! > 0 ? (yN / byY.get(first)!) ** (1 / span) - 1 : recent;
    const custs = ct ? new Set(g.idx.map(i => ct[i])).size : NaN;
    rows.push({ label: g.label, sales: s, profit: p, margin: p / s, share: s / total, growth, recent, earlier, custs, perCust: s / custs });
  }
  const big = rows.filter(r => r.share >= 0.005);
  const medMargin = median(big.map(r => r.margin));
  const medGrowth = median(big.map(r => r.growth));
  const medShare = median(big.map(r => r.share));
  const verdict = (r: Row): [string, string] => {
    const slowing = isFinite(r.recent) && isFinite(r.earlier) && r.recent < r.earlier - 0.05;
    if (pv && r.margin < 0) return r.share >= medShare ? ['Fix operations', `large but losing money (margin ${fmtPct(r.margin, 0)})`] : ['Deprioritize', `small and losing money (margin ${fmtPct(r.margin, 0)})`];
    if ((!pv || r.margin >= medMargin) && (!isFinite(medGrowth) || r.growth >= medGrowth)) return ['Invest to grow', `above-typical ${pv ? 'margin and ' : ''}growth`];
    if (pv && r.margin < medMargin * 0.6 && r.share >= medShare) return ['Fix operations', `big ${sales.name} but thin margin (${fmtPct(r.margin, 0)})`];
    if (slowing && (!pv || r.margin >= medMargin)) return ['Hold and harvest', `profitable but growth is slowing (${fmtPct(r.recent, 0)} last year), a sign of saturation`];
    if ((!isFinite(medGrowth) || r.growth < medGrowth) && pv && r.margin < medMargin) return ['Deprioritize', 'below-typical growth and margin'];
    return ['Maintain', 'middle of the pack'];
  };
  const out: Cell[][] = rows.sort((x, y) => y.sales - x.sales).map(r => { const [v, why] = verdict(r); return [r.label, v, why, money(r.sales), pctCell(r.share), ...(pv ? [money(r.profit), pctCell(r.margin)] : []), pctCell(r.growth), pctCell(r.recent), ...(ct ? [r.custs, money(r.perCust)] : [])]; });
  const headers = [geo.name, 'Recommendation', 'Why', `Total ${sales.name}`, 'Share', ...(pv ? [`Total ${profit!.name}`, 'Margin'] : []), 'Yearly growth', `Growth in ${fullLast}`, ...(ct ? ['Customers', `${sales.name} per customer`] : [])];
  const formats = [undefined, undefined, undefined, '#,##0', '0.0%', ...(pv ? ['#,##0', '0.0%'] : []), '0.0%', '0.0%', ...(ct ? ['#,##0', '#,##0'] : [])];
  a.tables.push({ title: `Recommendation by ${geo.name}`, headers, rows: out, formats, chart: { label: 0, value: 3, type: 'bar' } });
  const by = (v: string) => out.filter(r => r[1] === v).map(r => String(r[0]));
  const inv = by('Invest to grow'), fix = by('Fix operations'), dep = by('Deprioritize'), hold = by('Hold and harvest');
  a.headline = `Invest in ${inv.length ? list(inv.slice(0, 5)) : 'none yet'}; fix ${fix.length ? list(fix.slice(0, 5)) : 'none'}; deprioritize ${dep.length ? list(dep.slice(0, 5)) : 'none'}.`;
  if (inv.length > 5) a.findings.push(`${inv.length} ${pluralGeo(geo.name)} qualify for growth investment; the table lists them all.`);
  if (hold.length) a.findings.push(`${list(hold.slice(0, 5))} ${hold.length === 1 ? 'is' : 'are'} profitable but slowing, which looks like saturation: keep margins, don't pour in more.`);
  if (!dv) a.gaps.push('No date column, so growth could not be measured; the call rests on size and margin.');
  if (!pv) a.gaps.push('No profit column, so profitability could not be weighed.');
  a.actions.push(...(inv.length ? [`Put growth budget (marketing, sales staff, stock) into ${list(inv.slice(0, 3))} first.`] : []),
    ...(fix.length ? [`In ${list(fix.slice(0, 3))}, review discounts, shipping costs and loss-making products before spending more on growth.`] : []),
    ...(dep.length ? [`Cut spending in ${list(dep.slice(0, 3))} to the minimum needed to serve existing customers.`] : []));
  a.used = f.usedColumns();
  a.assumptions.push(`Growth is the yearly growth rate of ${sales.name} up to ${fullLast}, the last full year; "typical" means the median across ${pluralGeo(geo.name)} with at least 0.5% of ${sales.name}.`);
  return a;
}
function pluralGeo(n: string) { const w = n.toLowerCase(); return /y$/.test(w) ? w.slice(0, -1) + 'ies' : /s$/.test(w) ? w : w + 's'; }

// ── what if, for sales, prices, discounts and costs ────────────────────────

export function whatIfSales(f: Frame, q: string): Analysis | Lacking {
  const sales = salesCol(f);
  const profit = f.use('profit');
  if (!sales && !profit) return lacking(f, 'whatif', 'What-if', ['a sales or profit column']);
  const ch = parseChange(q) ?? { pct: 0.1, points: false, up: true };
  const a = base(f, 'whatif', 'What-if scenario', q);
  const s = q.toLowerCase();
  const target = /discount|rebate|markdown/.test(s) ? 'discount' : /price|pric/.test(s) ? 'price' : /ship|freight|deliver/.test(s) ? 'shipCost' : /\bcost|expense|spend/.test(s) ? 'cost' : /quantit|volume|units|demand|orders/.test(s) ? 'quantity' : 'sales';
  const seg = segmentIn(f, q);
  const st = seg ? f.txt(seg.col) : null;
  const inSeg = (i: number) => !seg || st![i].toLowerCase() === seg.value.toLowerCase();
  const sv = sales ? f.num(sales) : new Float64Array(f.n).fill(NaN), pv = profit ? f.num(profit) : new Float64Array(f.n).fill(NaN);
  const sign = ch.up ? 1 : -1;
  let s0 = 0, p0 = 0, s1 = 0, p1 = 0;
  const disc = f.use('discount');
  const dv = disc ? discountShare(f, disc) : null;
  const cost = target === 'shipCost' ? f.use('shipCost') : target === 'cost' ? f.use('cost') : undefined;
  const cv = cost ? f.num(cost) : null;
  if ((target === 'discount' && !dv) || ((target === 'shipCost' || target === 'cost') && !cv)) return lacking(f, 'whatif', 'What-if', [`a ${target === 'discount' ? 'discount' : 'cost'} column`]);
  for (let i = 0; i < f.n; i++) {
    const S = isFinite(sv[i]) ? sv[i] : 0, P = isFinite(pv[i]) ? pv[i] : 0;
    s0 += S; p0 += P;
    if (!inSeg(i)) { s1 += S; p1 += P; continue; }
    switch (target) {
      case 'discount': {
        const d = dv![i];
        const nd = Math.max(0, Math.min(0.95, (isFinite(d) ? d : 0) + sign * ch.pct));
        const listP = d < 1 ? S / (1 - (isFinite(d) ? d : 0)) : S;
        const S2 = listP * (1 - nd);
        s1 += S2; p1 += P + (S2 - S);
        break;
      }
      case 'price': { const S2 = S * (1 + sign * ch.pct); s1 += S2; p1 += P + (S2 - S); break; }
      case 'quantity': case 'sales': { const k = 1 + sign * ch.pct; s1 += S * k; p1 += P * k; break; }
      case 'shipCost': case 'cost': { const c = isFinite(cv![i]) ? cv![i] : 0; s1 += S; p1 += P - sign * ch.pct * c; break; }
    }
  }
  const what = { discount: disc?.name ?? 'discount', price: 'prices', shipCost: cost?.name ?? 'shipping cost', cost: cost?.name ?? 'cost', quantity: 'quantities sold', sales: sales?.name ?? 'sales' }[target];
  const howMuch = target === 'discount' ? `${fmtNum(ch.pct * 100)} points` : fmtPct(ch.pct, 0);
  const where = seg ? ` in ${seg.col.name} ${seg.value}` : '';
  a.headline = `With ${what}${where} ${ch.up ? 'up' : 'down'} by ${howMuch}, ${profit ? `${profit.name} moves from ${fmtMoney(p0)} to ${fmtMoney(p1)} (${p1 >= p0 ? '+' : ''}${fmtMoney(p1 - p0)}, ${p0 ? fmtPct((p1 - p0) / Math.abs(p0), 1) : 'n/a'})` : `${sales!.name} moves from ${fmtMoney(s0)} to ${fmtMoney(s1)}`}.`;
  a.tables.push({ title: 'Scenario', headers: ['Measure', 'Now', 'After', 'Change', 'Change %'], rows: [
    ...(sales ? [[`Total ${sales.name}`, money(s0), money(s1), money(s1 - s0), s0 ? pctCell((s1 - s0) / s0) : null]] : []),
    ...(profit ? [[`Total ${profit.name}`, money(p0), money(p1), money(p1 - p0), p0 ? pctCell((p1 - p0) / Math.abs(p0)) : null]] : []),
    ...(sales && profit ? [['Margin', pctCell(p0 / s0), pctCell(p1 / s1), pctCell(p1 / s1 - p0 / s0), null]] : []),
  ] as Cell[][], formats: [undefined, '#,##0.##', '#,##0.##', '#,##0.##', '0.0%'] });
  if (target === 'discount') a.assumptions.push('A discount change is read in percentage points (10% to 15% is +5 points); quantities are assumed not to change, so this is the price effect only.');
  if (target === 'price') a.assumptions.push('Quantities are assumed to stay the same; in practice higher prices can lose some volume.');
  if (target === 'sales' || target === 'quantity') a.assumptions.push(`${profit?.name ?? 'Profit'} is assumed to move in line with ${sales?.name ?? 'sales'} at today's margin.`);
  a.actions.push('Change the percentage in your question to compare scenarios side by side.');
  a.used = f.usedColumns();
  return a;
}
