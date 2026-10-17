// What goes with a yes/no outcome (someone leaving, an order losing money):
// every column is split into groups, each group's rate is compared with the
// average, and the riskiest combinations of two or three groups are found.

import { Frame, binsOf, groupBy, wilsonLow, fmtPct, fmtNum, type Col } from './frame';

export interface Cond { col: Col; label: string; desc: string; mask: Uint8Array; n: number; k: number; rate: number; concept?: string; low?: boolean; high?: boolean }
export interface Factor { col: Col; worst: Cond; strength: number; conds: Cond[] }
export interface Segment { conds: Cond[]; n: number; k: number; rate: number; mask: Uint8Array }

const SKIP = /\b(id|code|number|no|count|hours?\s*standard|standard\s*hours|over\s*18|name|email|phone|reason|date|remarks?|comments?|notes?)\b/i;

/** Columns worth testing as drivers of an outcome. */
export function candidateColumns(f: Frame, exclude: string[]): Col[] {
  return f.cols.filter(c => {
    if (exclude.includes(c.name) || c.virtual) return false;
    const r = c.p.role;
    if (r === 'id' || r === 'entity' || r === 'text' || r === 'date' || r === 'empty' || r === 'constant') return false;
    if (SKIP.test(c.name.replace(/([a-z])([A-Z])/g, '$1 $2')) && r !== 'measure') return false;
    if (/^employee\s*(count|number)$/i.test(c.name.replace(/([a-z])([A-Z])/g, '$1 $2'))) return false;
    if ((r === 'category' || r === 'flag' || r === 'bucket') && c.p.distinct > 40) return false;
    return true;
  });
}

/** Split each column into groups and measure the outcome rate in each. */
export function conditions(f: Frame, y: Float64Array, cols: Col[], minN: number): Factor[] {
  let base = 0, total = 0;
  for (let i = 0; i < f.n; i++) if (isFinite(y[i])) { total++; base += y[i]; }
  const p0 = total ? base / total : 0;
  const out: Factor[] = [];
  for (const c of cols) {
    const conds: Cond[] = [];
    const add = (label: string, desc: string, test: (i: number) => boolean, extra: Partial<Cond> = {}) => {
      const mask = new Uint8Array(f.n);
      let n = 0, k = 0;
      for (let i = 0; i < f.n; i++) if (isFinite(y[i]) && test(i)) { mask[i] = 1; n++; k += y[i]; }
      if (n) conds.push({ col: c, label, desc, mask, n, k, rate: k / n, concept: f.conceptOf(c), ...extra });
    };
    if (c.p.role === 'measure' && !c.p.binary) {
      const v = f.num(c);
      const bins = binsOf(f, c, 3);
      bins.forEach((b, bi) => add(b.label, `${c.name} is ${b.lo === b.hi ? fmtNum(b.lo) : `${fmtNum(b.lo)} to ${fmtNum(b.hi)}`}`, i => isFinite(v[i]) && b.test(v[i]), { low: bi === 0, high: bi === bins.length - 1 }));
    } else {
      for (const g of groupBy(f, c)) {
        const set = new Set(g.idx);
        add(g.label, `${c.name} is ${g.label}`, i => set.has(i));
      }
    }
    if (conds.length < 2) continue;
    // a column that just restates the outcome (a 0/1 copy, a date filled only for leavers) explains nothing
    const neg = total - base;
    // filled in only for one outcome (a leaving year that exists only for leavers)
    let fn = 0, fk = 0;
    for (const cd of conds) { fn += cd.n; fk += cd.k; }
    if (fn < total * 0.97 && ((fk >= base * 0.9 && fk / Math.max(1, fn) >= 0.98 && base > 0) || (fn - fk >= neg * 0.9 && fk / Math.max(1, fn) <= 0.02 && neg > 0))) continue;
    if (conds.some(cd => (cd.rate >= 0.98 && cd.k >= base * 0.9 && base > 0) || (cd.rate <= 0.02 && cd.n - cd.k >= neg * 0.9 && neg > 0))) continue;
    // how much the rate moves between groups, weighted by group size
    let s = 0, n = 0;
    for (const cd of conds) { s += cd.n * (cd.rate - p0) ** 2; n += cd.n; }
    const strength = n ? Math.sqrt(s / n) : 0;
    const big = conds.filter(cd => cd.n >= minN);
    if (!big.length) continue;
    const worst = big.slice().sort((a, b) => wilsonLow(b.k, b.n) - wilsonLow(a.k, a.n))[0];
    out.push({ col: c, worst, strength, conds });
  }
  return out.sort((a, b) => b.strength - a.strength);
}

/** The riskiest combinations of up to three groups from different columns. */
export function segments(f: Frame, y: Float64Array, factors: Factor[], p0: number, minN: number, maxOut = 6): Segment[] {
  // the risky groups of the strongest columns
  const pool = factors.slice(0, 10).flatMap(fc => fc.conds.filter(c => c.n >= minN && c.rate > p0 * 1.15)).sort((a, b) => wilsonLow(b.k, b.n) - wilsonLow(a.k, a.n)).slice(0, 12);
  const segs: Segment[] = [];
  const measure = (conds: Cond[]): Segment | null => {
    const mask = new Uint8Array(f.n);
    let n = 0, k = 0;
    for (let i = 0; i < f.n; i++) {
      let ok = true;
      for (const c of conds) if (!c.mask[i]) { ok = false; break; }
      if (ok) { mask[i] = 1; n++; k += y[i]; }
    }
    return n >= minN ? { conds, n, k, rate: k / n, mask } : null;
  };
  for (const a of pool) segs.push({ conds: [a], n: a.n, k: a.k, rate: a.rate, mask: a.mask });
  for (let i = 0; i < pool.length; i++) for (let j = i + 1; j < pool.length; j++) {
    if (pool[i].col === pool[j].col) continue;
    const s = measure([pool[i], pool[j]]);
    if (s) segs.push(s);
    for (let k = j + 1; k < pool.length; k++) {
      if (pool[k].col === pool[i].col || pool[k].col === pool[j].col) continue;
      const t = measure([pool[i], pool[j], pool[k]]);
      if (t) segs.push(t);
    }
  }
  const score = (s: Segment) => wilsonLow(s.k, s.n) + Math.min(0.04, s.n / f.n / 4);
  segs.sort((a, b) => score(b) - score(a));
  const chosen: Segment[] = [];
  for (const s of segs) {
    if (chosen.length >= maxOut) break;
    // skip a segment that is just a chosen one plus or minus a condition with no real gain
    const same = chosen.some(c => {
      const shared = s.conds.filter(x => c.conds.includes(x)).length;
      return shared >= Math.min(s.conds.length, c.conds.length) && Math.abs(c.rate - s.rate) < 0.06;
    });
    if (!same) chosen.push(s);
  }
  return chosen;
}

export function describeSegment(s: Segment): string { return s.conds.map(c => c.desc).join(', and '); }
export function rateLine(s: { n: number; k: number; rate: number }, p0: number, what: string): string {
  return `${fmtPct(s.rate, 0)} ${what} (${s.k.toLocaleString('en-US')} of ${s.n.toLocaleString('en-US')}), ${(s.rate / Math.max(1e-9, p0)).toFixed(1)} times the average`;
}
