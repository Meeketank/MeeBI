// One-click anomaly and trend scan. Goes through every table and every number
// worth looking at (decided from what each column means, see understand.ts,
// never from its name in a particular file) and reports:
//   outliers        single rows far from the rest (robust z-score, median/MAD)
//   spikes and dips months far above or below a typical month
//   shifts          the month a series jumped to a new level and stayed there
//   correlations    pairs of numbers that move together, row by row (Pearson r)
//   seasonality     the same months high or low every year, and weekday patterns

import type { Value } from './types';
import type { Model } from './model';
import { profileWorkbook, type ColumnProfile, type TableProfile } from './understand';
import { formatValue } from './format';
import { askBig } from './bigStats';

export type AnomalyKind = 'outlier' | 'spike' | 'dip' | 'shift' | 'correlation' | 'seasonality' | 'weekday';

export interface AnomalyPoint { label: string; value: number; flag?: boolean }

export interface Anomaly {
  id: string;
  kind: AnomalyKind;
  table: string;
  title: string;
  detail: string;
  /** how much it matters, 0 to 100 */
  score: number;
  /** a small series to draw, with the unusual points flagged */
  series?: AnomalyPoint[];
  /** the cell to jump to */
  goto?: { sheetId: string; r: number; c: number };
}

const MONTHS = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
const DAYS = ['Sunday', 'Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday'];
const EPOCH = Date.UTC(1899, 11, 30);
const ymOf = (serial: number) => { const d = new Date(EPOCH + Math.floor(serial) * 86400000); return { y: d.getUTCFullYear(), m: d.getUTCMonth(), wd: d.getUTCDay() }; };
const num = (v: Value) => (typeof v === 'number' && isFinite(v) ? v : null);

export function median(xs: number[]): number {
  if (!xs.length) return 0;
  const s = [...xs].sort((a, b) => a - b), m = s.length >> 1;
  return s.length % 2 ? s[m] : (s[m - 1] + s[m]) / 2;
}

/** Robust z-scores: how many "typical spreads" each value is from the median. */
export function robustZ(xs: number[]): number[] {
  const med = median(xs);
  let mad = median(xs.map(x => Math.abs(x - med)));
  if (!mad) { const mean = xs.reduce((a, b) => a + Math.abs(b - med), 0) / xs.length; mad = mean / 0.8 || 1; }
  return xs.map(x => (0.6745 * (x - med)) / mad);
}

export function pearson(a: number[], b: number[]): number {
  const n = a.length;
  if (n < 3) return 0;
  const ma = a.reduce((x, y) => x + y, 0) / n, mb = b.reduce((x, y) => x + y, 0) / n;
  let s = 0, sa = 0, sb = 0;
  for (let i = 0; i < n; i++) { s += (a[i] - ma) * (b[i] - mb); sa += (a[i] - ma) ** 2; sb += (b[i] - mb) ** 2; }
  return sa && sb ? s / Math.sqrt(sa * sb) : 0;
}

function linearSse(ys: number[]) {
  const n = ys.length, mx = (n - 1) / 2, my = ys.reduce((a, b) => a + b, 0) / n;
  let sxy = 0, sxx = 0;
  ys.forEach((y, i) => { sxy += (i - mx) * (y - my); sxx += (i - mx) ** 2; });
  const b = sxx ? sxy / sxx : 0;
  return { sse: ys.reduce((a, y, i) => a + (y - (my + b * (i - mx))) ** 2, 0), slope: b, mean: my };
}

/**
 * The point where a series moved to a new level and stayed there, if there is
 * one. Uses medians and absolute deviations, so a few spikes (a busy December)
 * don't hide the jump or fake one.
 */
export function levelShift(ys: number[]): { at: number; before: number; after: number } | null {
  const n = ys.length;
  if (n < 8) return null;
  const l1 = (xs: number[]) => { const m = median(xs); return xs.reduce((a, x) => a + Math.abs(x - m), 0); };
  let best = { at: -1, cost: Infinity };
  for (let k = 3; k <= n - 3; k++) {
    const cost = l1(ys.slice(0, k)) + l1(ys.slice(k));
    if (cost < best.cost) best = { at: k, cost };
  }
  if (best.at < 0) return null;
  // a one-off spike right at the boundary belongs to neither level: start the new level after it
  const lvl = median(ys.slice(best.at + 1)), spread0 = 1.4826 * median(ys.slice(best.at + 1).map(x => Math.abs(x - lvl))) || 1e-9;
  if (best.at + 4 <= n && Math.abs(ys[best.at] - lvl) > 4 * spread0) best.at++;
  const left = ys.slice(0, best.at), right = ys.slice(best.at);
  const before = median(left), after = median(right);
  const resid = [...left.map(x => Math.abs(x - before)), ...right.map(x => Math.abs(x - after))];
  const spread = 1.4826 * median(resid) || 1e-9;
  const t = Math.abs(after - before) / (spread * Math.sqrt(1 / left.length + 1 / right.length));
  const rel = Math.abs(after - before) / (Math.abs(before) || Math.abs(after) || 1);
  // a straight line through the months: a steady trend is not a jump
  const mx = (n - 1) / 2, my = ys.reduce((a, b) => a + b, 0) / n;
  let sxy = 0, sxx = 0;
  ys.forEach((y, i) => { sxy += (i - mx) * (y - my); sxx += (i - mx) ** 2; });
  const b = sxx ? sxy / sxx : 0;
  const lineCost = ys.reduce((a, y, i) => a + Math.abs(y - (my + b * (i - mx))), 0);
  if (t < 6 || rel < 0.2 || best.cost > lineCost * 0.7) return null;
  // the old level keeps coming back (one-off extreme values, not a new level): no shift
  const half = Math.abs(after - before) / 2;
  const backRight = right.filter(x => Math.abs(x - before) < half).length, backLeft = left.filter(x => Math.abs(x - after) < half).length;
  if (backRight >= Math.max(2, right.length * 0.1) || backLeft > left.length * 0.34) return null;
  // each level holds most of its own points (a few extreme rows at the start are not a level)
  const steady = (xs: number[], lv: number) => xs.filter(x => Math.abs(x - lv) < half).length >= xs.length * 0.75;
  if (!steady(left, before) || !steady(right, after)) return null;
  return { at: best.at, before, after };
}

/**
 * Months that stand out from the same month in the other years, after allowing
 * for each year's own level (so a busy December every year is not a spike, but
 * one June that is double every other June is). Needs two years of months; a
 * shorter series is compared with its own median. `clean` is the series with
 * those months set back to what they would normally be.
 */
export function oneOffs(ys: number[], first: number): { z: number[]; clean: number[] } {
  const n = ys.length;
  if (n < 24) return { z: robustZ(ys), clean: ys.slice() };
  const pos = ys.every(y => y > 0);
  const tf = (y: number) => (pos ? Math.log(y) : y);
  const yearOf = (i: number) => Math.floor((first + i) / 12);
  const level = new Map<number, number>();
  for (let i = 0; i < n; i++) { const y = yearOf(i); if (!level.has(y)) { const xs = ys.filter((_, j) => yearOf(j) === y).map(tf); level.set(y, xs.length >= 6 ? median(xs) : NaN); } }
  // years with only a few months borrow the level of the nearest full year
  const full = [...level.entries()].filter(([, v]) => !isNaN(v));
  if (!full.length) return { z: robustZ(ys), clean: ys.slice() };
  const lv = (i: number) => { const y = yearOf(i), v = level.get(y)!; return !isNaN(v) ? v : full.reduce((a, b) => (Math.abs(b[0] - y) < Math.abs(a[0] - y) ? b : a))[1]; };
  const rel = ys.map((y, i) => tf(y) - lv(i));
  // each month against the middle of the same month in every year (itself included, so one odd
  // June does not make the ordinary Junes look odd)
  const usual = rel.map((_, i) => median(rel.filter((_, j) => (j - i) % 12 === 0)));
  const dev = rel.map((r, i) => r - usual[i]);
  // with only two of a month the middle sits halfway: the odd one is the one that also stands out from its neighbours
  const jump = (i: number) => { const nb = [i - 1, i + 1].filter(j => j >= 0 && j < n).map(j => rel[j]); return Math.abs(rel[i] - nb.reduce((a, b) => a + b, 0) / (nb.length || 1)); };
  for (let i = 0; i < n; i++) {
    const same = [];
    for (let j = i % 12; j < n; j += 12) same.push(j);
    if (same.length === 2 && i === same[0]) { const [a, b] = same; dev[jump(a) >= jump(b) ? b : a] = 0; }
  }
  const z = robustZ(dev);
  const minDev = pos ? Math.log(1.25) : 0.25 * Math.abs(median(ys.map(Math.abs)) || 1);
  const out = z.map((v, i) => (Math.abs(dev[i]) >= minDev ? v : Math.sign(v) * Math.min(Math.abs(v), 3)));
  const clean = ys.map((y, i) => (Math.abs(out[i]) >= 3.5 ? (pos ? Math.exp(usual[i] + lv(i)) : usual[i] + lv(i)) : y));
  return { z: out, clean };
}

/** Correlation of a series with itself a number of steps later (after removing its trend). */
export function autocorrelation(ys: number[], lag: number): number {
  const lin = linearSse(ys);
  const mx = (ys.length - 1) / 2;
  const res = ys.map((y, i) => y - (lin.mean + lin.slope * (i - mx)));
  return pearson(res.slice(0, res.length - lag), res.slice(lag));
}

/**
 * A pattern that repeats every year: each month compared with the 12 months
 * around it (so growth or a jump doesn't count), then the years compared with
 * each other. `r` is how alike the years are; `index` is each calendar month's
 * level against an ordinary month (1 = ordinary).
 */
export function seasonality(ser: { key: number; value: number }[]): { r: number; index: number[] } | null {
  const n = ser.length;
  if (n < 24) return null;
  const ys = ser.map(x => x.value);
  const ratio = ys.every(y => y > 0);
  const rel: { m: number; v: number; i: number }[] = [];
  for (let i = 6; i + 6 < n; i++) {
    // centred 2x12 moving average
    let s = ys[i - 6] / 2 + ys[i + 6] / 2;
    for (let k = i - 5; k <= i + 5; k++) s += ys[k];
    const ma = s / 12;
    rel.push({ m: ser[i].key % 12, v: ratio ? ys[i] / (ma || 1) : ys[i] - ma, i });
  }
  const years: number[][] = [];
  for (let k = 0; k + 12 <= rel.length; k += 12) {
    const block = Array(12).fill(0);
    rel.slice(k, k + 12).forEach(x => (block[x.m] = x.v));
    years.push(block);
  }
  if (years.length < 1 || rel.length < 18) return null;
  // the second, partial year is compared on the months it has
  const tail = rel.slice(years.length * 12);
  const rs: number[] = [];
  for (let a = 0; a < years.length; a++) for (let b = a + 1; b < years.length; b++) rs.push(pearson(years[a], years[b]));
  if (tail.length >= 6) rs.push(pearson(tail.map(x => years[0][x.m]), tail.map(x => x.v)));
  if (!rs.length) return null;
  const r = rs.reduce((x, y) => x + y, 0) / rs.length;
  const sums = Array(12).fill(0), cnt = Array(12).fill(0);
  rel.forEach(x => { sums[x.m] += x.v; cnt[x.m]++; });
  const index = sums.map((s, m) => (cnt[m] ? (ratio ? s / cnt[m] : 1 + s / cnt[m] / (Math.abs(ys.reduce((a, y) => a + y, 0) / n) || 1)) : 1));
  return { r, index };
}

let seq = 0;
const aid = () => `an${(seq++).toString(36)}`;

function fmt(model: Model, p: ColumnProfile, table: string, x: number): string {
  const t = model.wb.tables.find(tb => tb.name === table);
  const f = t ? model.dataset(t.id)?.formats[p.index] : undefined;
  return formatValue(x, f && !/[dmy]{2}/i.test(f) ? f : Math.abs(x) >= 100 ? '#,##0' : '#,##0.##').text;
}

const worth = (p: ColumnProfile) => p.role === 'measure' && !p.binary && p.kind !== 'year' && (p.filled ?? 0) >= 8;

function outliers(model: Model, tp: TableProfile, out: Anomaly[]) {
  const ds = model.dataset(tp.table.id)!;
  const label = tp.idCol ?? tp.entities[0] ?? tp.categories[0];
  for (const p of tp.measures.filter(worth).slice(0, 8)) {
    // a big table: the median and the furthest values over every row, from DuckDB
    const big = askBig(model, tp.table, { kind: 'robust', column: p.name, labels: label ? [label.name] : [], filters: [], spread: 'mean' });
    if (big) {
      if (big.n < 12 || !big.far || big.far > big.n * 0.05) continue;
      const top = big.top[0];
      const f = (x: number) => fmt(model, p, tp.table.name, x);
      const name = (o: typeof top) => (label && o.labels[0] !== null && o.labels[0] !== undefined ? String(o.labels[0]).trim() : '');
      const who = name(top);
      out.push({
        id: aid(), kind: 'outlier', table: tp.table.name, score: 60 + Math.min(25, big.far * 2 + Math.abs(top.z)),
        title: `${big.far.toLocaleString('en-US')} unusual ${p.name.trim()} value${big.far > 1 ? 's' : ''} in ${tp.table.name}`,
        detail: `Typical is ${f(big.median)}. The most extreme is ${f(top.x)}${who ? ` (${label!.name.trim()} ${who})` : ''}, out of ${big.n.toLocaleString('en-US')} rows.${big.high && big.low ? ` ${big.high.toLocaleString('en-US')} high and ${big.low.toLocaleString('en-US')} low.` : ''}`,
        series: big.top.map((o, i) => ({ label: name(o) || `Value ${i + 1}`, value: o.x, flag: true })),
      });
      continue;
    }
    const col = ds.cols[p.index];
    const xs: { i: number; x: number }[] = [];
    col.forEach((v, i) => { const x = num(v); if (x !== null) xs.push({ i, x }); });
    if (xs.length < 12) continue;
    const z = robustZ(xs.map(o => o.x));
    const far = xs.map((o, k) => ({ ...o, z: z[k] })).filter(o => Math.abs(o.z) > 3.5).sort((a, b) => Math.abs(b.z) - Math.abs(a.z));
    if (!far.length || far.length > xs.length * 0.05) continue;
    const top = far[0];
    const name = (i: number) => (label ? String(ds.cols[label.index][i] ?? '').trim() : '');
    const f = (x: number) => fmt(model, p, tp.table.name, x);
    const who = name(top.i);
    const high = far.filter(o => o.z > 0).length, low = far.length - high;
    out.push({
      id: aid(), kind: 'outlier', table: tp.table.name, score: 60 + Math.min(25, far.length * 2 + Math.abs(top.z)),
      title: `${far.length} unusual ${p.name.trim()} value${far.length > 1 ? 's' : ''} in ${tp.table.name}`,
      detail: `Typical is ${f(median(xs.map(o => o.x)))}. The most extreme is ${f(top.x)}${who ? ` (${label!.name.trim()} ${who})` : ''} on row ${tp.table.headerRow + top.i + 2}.${high && low ? ` ${high} high and ${low} low.` : ''}`,
      series: far.slice(0, 12).map(o => ({ label: name(o.i) || `Row ${tp.table.headerRow + o.i + 2}`, value: o.x, flag: true })),
      goto: { sheetId: tp.table.sheetId, r: tp.table.headerRow + 1 + top.i, c: tp.table.c1 + p.index },
    });
  }
}

/** Monthly totals (or averages) of a number by a date column, oldest first, with empty months filled in. */
export function monthly(dates: Value[], vals: Value[] | null, agg: 'sum' | 'avg' | 'count'): { key: number; label: string; value: number }[] {
  const acc = new Map<number, { s: number; n: number }>();
  for (let i = 0; i < dates.length; i++) {
    const d = num(dates[i]);
    if (d === null) continue;
    const x = vals ? num(vals[i]) : 1;
    if (x === null) continue;
    const { y, m } = ymOf(d);
    const k = y * 12 + m;
    const a = acc.get(k) ?? { s: 0, n: 0 };
    a.s += x; a.n++; acc.set(k, a);
  }
  return monthSeries(acc, agg);
}

/** Totals and counts per month (y * 12 + month) as a series, oldest first, with empty months filled in. */
export function monthSeries(acc: Map<number, { s: number; n: number }>, agg: 'sum' | 'avg' | 'count'): { key: number; label: string; value: number }[] {
  if (!acc.size) return [];
  const keys = [...acc.keys()].sort((a, b) => a - b);
  const out: { key: number; label: string; value: number }[] = [];
  for (let k = keys[0]; k <= keys[keys.length - 1]; k++) {
    const a = acc.get(k);
    const value = !a ? 0 : agg === 'avg' ? a.s / a.n : agg === 'count' ? a.n : a.s;
    if (!a && agg === 'avg') continue;
    out.push({ key: k, label: `${MONTHS[k % 12]} ${Math.floor(k / 12)}`, value });
  }
  return out;
}

function timePatterns(model: Model, tp: TableProfile, out: Anomaly[]) {
  const date = tp.trendDate;
  // a column of years has no months to find peaks or dips in
  if (!date || date.yearly) return;
  const ds = model.dataset(tp.table.id)!;
  const dcol = ds.cols[date.index];
  const subjects: { name: string; p?: ColumnProfile; agg: 'sum' | 'avg' | 'count' }[] = [
    ...tp.measures.filter(worth).slice(0, 4).map(p => ({ name: p.name.trim(), p, agg: (p.agg === 'avg' ? 'avg' : 'sum') as 'sum' | 'avg' })),
  ];
  if (!subjects.length) subjects.push({ name: `Number of ${tp.subject.many}`, agg: 'count' });
  for (const s of subjects) {
    // a big table: the months of every row, from DuckDB
    const big = askBig(model, tp.table, { kind: 'months', date: date.name, value: s.p?.name });
    const ser = big ? monthSeries(new Map(big.filter(m => m.n > 0).map(m => [m.key, { s: m.sum, n: m.n }])), s.agg) : monthly(dcol, s.p ? ds.cols[s.p.index] : null, s.agg);
    // a last month that stops early would look like a collapse: leave it out
    // (only when the last month has fewer dates in it than a usual month; monthly data dated the 1st is complete)
    const daysIn = new Map<number, number>();
    if (big) for (const m of big) daysIn.set(m.key, m.days);
    else {
      const sets = new Map<number, Set<number>>();
      for (const v of dcol) { const d = num(v); if (d === null) continue; const { y, m } = ymOf(d); const k = y * 12 + m; if (!sets.has(k)) sets.set(k, new Set()); sets.get(k)!.add(Math.floor(d)); }
      for (const [k, v] of sets) daysIn.set(k, v.size);
    }
    const lastKey = Math.max(...daysIn.keys());
    const usualDays = median([...daysIn.entries()].filter(([k]) => k !== lastKey).map(([, v]) => v));
    if (ser.length > 3 && s.agg !== 'avg' && (daysIn.get(lastKey) ?? 0) < usualDays * 0.8) ser.pop();
    const f = (x: number) => (s.p ? fmt(model, s.p, tp.table.name, x) : formatValue(x, '#,##0').text);
    const ys = ser.map(x => x.value);
    const what = s.agg === 'avg' ? `average ${s.name}` : s.agg === 'count' ? s.name.toLowerCase() : s.name;
    const base = { table: tp.table.name };
    const odd = ser.length >= 6 ? oneOffs(ys, ser[0].key) : null;
    if (odd) {
      const z = odd.z;
      const typical = median(ys);
      ser.forEach((m, i) => {
        if (Math.abs(z[i]) < 3.5) return;
        out.push({
          ...base, id: aid(), kind: z[i] > 0 ? 'spike' : 'dip', score: 55 + Math.min(25, Math.abs(z[i]) * 2),
          title: `${z[i] > 0 ? 'Spike' : 'Dip'} in ${what} in ${m.label}: ${f(m.value)}`,
          detail: `A typical month has ${f(typical)}, by ${date.name.trim()}.`,
          series: ser.map((x, j) => ({ label: x.label, value: x.value, flag: j === i })),
        });
      });
    }
    // one-off months are set aside before looking for jumps and yearly patterns
    const clean = odd?.clean ?? ys;
    const cleanSer = ser.map((x, i) => ({ ...x, value: clean[i] }));
    let shift = levelShift(clean);
    if (!shift) {
      // a strong yearly pattern can hide a jump: look again with the pattern taken out
      const first = seasonality(cleanSer);
      if (first && first.r >= 0.5 && clean.every(y => y > 0)) {
        const found = levelShift(clean.map((y, i) => y / (first.index[ser[i].key % 12] || 1)));
        if (found) shift = { ...found, before: median(clean.slice(0, found.at)), after: median(clean.slice(found.at)) };
      }
    }
    if (shift) {
      const ch = (shift.after - shift.before) / (Math.abs(shift.before) || 1);
      out.push({
        ...base, id: aid(), kind: 'shift', score: 62 + Math.min(25, Math.abs(ch) * 20),
        title: `${what} ${ch > 0 ? 'jumped' : 'dropped'} from ${ser[shift.at].label} and stayed ${ch > 0 ? 'higher' : 'lower'}`,
        detail: `About ${f(shift.before)} a month before, ${f(shift.after)} a month since (${ch > 0 ? '+' : ''}${Math.round(ch * 100)}%).`,
        series: ser.map((x, j) => ({ label: x.label, value: x.value, flag: j === shift.at })),
      });
    }
    // with a jump, compare each month with its own level so the jump isn't read as a season
    const levelled = shift ? cleanSer.map((x, i) => { const l = i < shift.at ? shift.before : shift.after; return { ...x, value: ys.every(y => y > 0) && l ? x.value / l : x.value - l + (shift.before || 1) }; }) : ser;
    const season = seasonality(shift ? levelled : cleanSer);
    if (season && season.r >= 0.5) {
      const idx = season.index.map((v, m) => ({ m, v }));
      const hi = [...idx].sort((a, b) => b.v - a.v), lo = hi[hi.length - 1];
      const peaks = hi.slice(0, 2).filter((h, i) => i === 0 || h.v >= 1.15);
      if (hi[0].v >= 1.15 || lo.v <= 0.85) {
        const typical = median(ys);
        out.push({
          ...base, id: aid(), kind: 'seasonality', score: 55 + season.r * 25,
          title: `${what} peaks in ${peaks.map(h => MONTHS[h.m]).join(' and ')} every year`,
          detail: `${MONTHS[hi[0].m]} runs about ${Math.round((hi[0].v - 1) * 100)}% above an ordinary month and ${MONTHS[lo.m]} ${Math.round((1 - lo.v) * 100)}% below. The pattern repeats year to year (r = ${season.r.toFixed(2)}).`,
          series: idx.map(x => ({ label: MONTHS[x.m], value: x.v * typical, flag: x.m === hi[0].m || x.m === lo.m })),
        });
      }
    }
    // days of the week, for data with dates on most days
    if (s === subjects[0] && s.agg !== 'avg') {
      const bigDays = big ? askBig(model, tp.table, { kind: 'days', date: date.name, value: s.p?.name }) : undefined;
      if (bigDays) weekdayPattern(new Map(bigDays.map(d => [d.day, d.sum])), what, f, base.table, out);
      else if (!big) weekdays(dcol, s.p ? ds.cols[s.p.index] : null, what, f, base.table, out);
    }
  }
}

function weekdays(dates: Value[], vals: Value[] | null, what: string, f: (x: number) => string, table: string, out: Anomaly[]) {
  const days = new Map<number, number>();
  for (let i = 0; i < dates.length; i++) {
    const d = num(dates[i]); if (d === null) continue;
    const x = vals ? num(vals[i]) : 1; if (x === null) continue;
    days.set(Math.floor(d), (days.get(Math.floor(d)) ?? 0) + x);
  }
  weekdayPattern(days, what, f, table, out);
}

/** Days of the week from the total of each day (its serial), for data with dates on most days. */
function weekdayPattern(days: Map<number, number>, what: string, f: (x: number) => string, table: string, out: Anomaly[]) {
  if (days.size < 56) return;
  const keys = [...days.keys()].sort((a, b) => a - b);
  const span = keys[keys.length - 1] - keys[0] + 1;
  if (days.size < span * 0.5) return;   // not daily data
  const tot = Array(7).fill(0), cnt = Array(7).fill(0);
  for (let d = keys[0]; d <= keys[keys.length - 1]; d++) { const wd = ymOf(d).wd; tot[wd] += days.get(d) ?? 0; cnt[wd]++; }
  const avg = tot.map((t, i) => (cnt[i] ? t / cnt[i] : 0));
  const mean = avg.reduce((a, b) => a + b, 0) / 7;
  if (!mean) return;
  const hi = avg.indexOf(Math.max(...avg)), lo = avg.indexOf(Math.min(...avg));
  if (avg[hi] < avg[lo] * 1.5) return;
  out.push({
    id: aid(), kind: 'weekday', table, score: 50 + Math.min(20, (avg[hi] / (avg[lo] || 1)) * 4),
    title: `${what} is highest on ${DAYS[hi]}s and lowest on ${DAYS[lo]}s`,
    detail: `An average ${DAYS[hi]} has ${f(avg[hi])}, an average ${DAYS[lo]} ${f(avg[lo])}.`,
    series: [1, 2, 3, 4, 5, 6, 0].map(i => ({ label: DAYS[i].slice(0, 3), value: avg[i], flag: i === hi || i === lo })),
  });
}

function correlations(model: Model, tp: TableProfile, out: Anomaly[]) {
  const ds = model.dataset(tp.table.id)!;
  const ms = tp.measures.filter(worth).slice(0, 6);
  const found: Anomaly[] = [];
  for (let i = 0; i < ms.length; i++) for (let j = i + 1; j < ms.length; j++) {
    let n: number, r: number;
    // a big table: worked out over every row in DuckDB
    const big = askBig(model, tp.table, { kind: 'corr', a: ms[i].name, b: ms[j].name, filters: [], trim: true });
    if (big) {
      if (big.n < 10) continue;
      ({ n, r } = big);
    } else {
      const a: number[] = [], b: number[] = [];
      const ca = ds.cols[ms[i].index], cb = ds.cols[ms[j].index];
      for (let k = 0; k < ca.length; k++) { const x = num(ca[k]), y = num(cb[k]); if (x !== null && y !== null) { a.push(x); b.push(y); } }
      if (a.length < 10) continue;
      // unusual rows (reported above as outliers) would swamp the relationship
      const za = robustZ(a), zb = robustZ(b);
      const keep = a.map((_, k) => Math.abs(za[k]) <= 3.5 && Math.abs(zb[k]) <= 3.5);
      n = a.length;
      r = pearson(a.filter((_, k) => keep[k]), b.filter((_, k) => keep[k]));
    }
    if (Math.abs(r) < 0.5 || Math.abs(r) > 0.9999) continue;
    const strength = Math.abs(r) >= 0.8 ? 'strongly' : 'clearly';
    found.push({
      id: aid(), kind: 'correlation', table: tp.table.name, score: 40 + Math.abs(r) * 30,
      title: `${ms[i].name.trim()} and ${ms[j].name.trim()} ${r > 0 ? 'rise together' : 'move in opposite directions'} (r = ${r.toFixed(2)})`,
      detail: `Across ${n.toLocaleString('en-US')} ${tp.subject.many}, they are ${strength} ${r > 0 ? 'positively' : 'negatively'} related; ${Math.round(r * r * 100)}% of the ups and downs in one line up with the other.`,
    });
  }
  out.push(...found.sort((x, y) => y.score - x.score).slice(0, 3));
}

export function scanAnomalies(model: Model): Anomaly[] {
  const out: Anomaly[] = [];
  for (const tp of profileWorkbook(model)) {
    outliers(model, tp, out);
    timePatterns(model, tp, out);
    correlations(model, tp, out);
  }
  return out.map(a => ({ ...a, title: a.title[0].toUpperCase() + a.title.slice(1) })).sort((a, b) => b.score - a.score);
}
