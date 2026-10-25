// Key influencers: which values of other columns go with a higher or lower value of the column
// being analysed (or a higher or lower share of one of its values). Worked out locally by
// comparing each group of rows with all the others and keeping differences that are too large
// to be chance (Welch's t test), ranked by how big the difference is.

import type { FieldRef, Value, VisualFilter } from './types';
import type { Model } from './model';
import { readRows } from './rows';
import { profileColumn } from './understand';
import { quantile } from './vizStats';

export interface Influencer {
  field: FieldRef; fieldLabel: string;
  /** the filter key of the value (or of the range, for numbers) */
  key?: string; label: string;
  /** numbers: the range in the column, used to filter by it */
  range?: [number, number];
  /** average (or share) where it holds, and everywhere else */
  inside: number; outside: number;
  /** inside minus outside, and inside divided by outside */
  diff: number; ratio: number;
  count: number; share: number; t: number;
}

export interface InfluenceResult {
  kind: 'number' | 'rate';
  targetLabel: string;
  /** for a text target, the value whose share is analysed */
  positive?: string;
  overall: number;
  rows: number;
  /** worked out on a random sample of a big table's rows */
  sample?: { n: number; of: number };
  up: Influencer[];
  down: Influencer[];
  error?: string;
}

interface Stat { n: number; sum: number; sq: number }
const welch = (a: Stat, b: Stat) => {
  if (a.n < 2 || b.n < 2) return 0;
  const ma = a.sum / a.n, mb = b.sum / b.n;
  const va = Math.max(0, (a.sq - a.n * ma * ma) / (a.n - 1)), vb = Math.max(0, (b.sq - b.n * mb * mb) / (b.n - 1));
  const se = Math.sqrt(va / a.n + vb / b.n);
  return se > 0 ? (ma - mb) / se : ma === mb ? 0 : Math.sign(ma - mb) * 99;
};

const fmtNum = (n: number) => (Math.abs(n) >= 100 ? Math.round(n).toLocaleString('en') : String(Math.round(n * 100) / 100));

/** The ranges a number column is split into: about four groups of equal size, with round edges where possible. */
export function numberRanges(values: number[]): [number, number][] {
  const xs = values.filter(Number.isFinite);
  if (xs.length < 8) return [];
  const edges = [...new Set([0.25, 0.5, 0.75].map(q => quantile(xs, q)))];
  const lo = Math.min(...xs), hi = Math.max(...xs);
  const cuts = [lo, ...edges.filter(e => e > lo && e < hi), hi];
  const out: [number, number][] = [];
  for (let i = 0; i < cuts.length - 1; i++) out.push([cuts[i], cuts[i + 1]]);
  return out.length > 1 ? out : [];
}

/**
 * What raises or lowers `target`. A number column is compared on its average; a text or yes/no
 * column on the share of rows with `positive` (worked out from the column when not given).
 */
export function keyInfluencers(model: Model, target: FieldRef, explainBy: FieldRef[], filters: VisualFilter[], opts: { positive?: string; max?: number } = {}): InfluenceResult {
  const targetLabel = model.fieldLabel({ ...target, agg: undefined, label: undefined });
  const empty = (error: string): InfluenceResult => ({ kind: 'number', targetLabel, overall: 0, rows: 0, up: [], down: [], error });
  if (!target.table || !target.column) return empty('Key influencers analyses a column. Drag a column (not a measure) into Analyse.');
  const others = explainBy.filter(f => f.table && f.column && !(f.table === target.table && f.column === target.column));
  if (!others.length) return empty('Add one or more fields to Explain by.');
  const plain = (f: FieldRef): FieldRef => ({ table: f.table, column: f.column, dateLevel: f.dateLevel });
  const set = readRows(model, [plain(target), ...others.map(plain)], filters);
  if (set.error) return empty(set.error);
  const n = set.rows.length;
  if (n < 10) return empty('Not enough rows to find influencers. It needs at least 10.');
  const tcol = set.cols[0];
  // the target as one number per row: the value itself, or 1 when it is the value being counted
  let kind: 'number' | 'rate' = 'number', positive: string | undefined;
  let y: (number | null)[];
  if (tcol.type === 'number') y = tcol.values.map(v => (typeof v === 'number' ? v : null));
  else {
    kind = 'rate';
    const label = (v: Value) => (typeof v === 'string' ? v.trim() : typeof v === 'boolean' ? (v ? 'TRUE' : 'FALSE') : v === null ? '' : String(v));
    if (opts.positive) positive = opts.positive;
    else {
      const p = profileColumn(target.column, 0, tcol.type, tcol.values, n, 0);
      positive = p.flagValue ?? p.top[0]?.label;
    }
    const want = (positive ?? '').toLowerCase();
    y = tcol.values.map(v => (v === null || v === '' ? null : label(v).toLowerCase() === want ? 1 : 0));
  }
  const total: Stat = { n: 0, sum: 0, sq: 0 };
  for (const v of y) if (v !== null) { total.n++; total.sum += v; total.sq += v * v; }
  if (total.n < 10) return empty(`${targetLabel} has too few values to analyse.`);
  const overall = total.sum / total.n;
  const minCount = Math.max(5, Math.ceil(total.n * 0.01));
  const found: Influencer[] = [];
  set.cols.slice(1).forEach(col => {
    const fieldLabel = model.fieldLabel(col.field);
    const groups = new Map<string, { label: string; key?: string; range?: [number, number]; s: Stat }>();
    const put = (gk: string, label: string, v: number, key?: string, range?: [number, number]) => {
      let g = groups.get(gk);
      if (!g) { g = { label, key, range, s: { n: 0, sum: 0, sq: 0 } }; groups.set(gk, g); }
      g.s.n++; g.s.sum += v; g.s.sq += v * v;
    };
    if (col.type === 'number' && !col.field.dateLevel) {
      const ranges = numberRanges(col.values.filter((x): x is number => typeof x === 'number'));
      col.values.forEach((x, i) => {
        const v = y[i];
        if (v === null || typeof x !== 'number') return;
        const ri = ranges.findIndex(([a, b], j) => x >= a && (x < b || (j === ranges.length - 1 && x <= b)));
        if (ri < 0) return;
        const [a, b] = ranges[ri];
        put('r' + ri, ri === 0 ? `${fmtNum(b)} or less` : ri === ranges.length - 1 ? `more than ${fmtNum(a)}` : `${fmtNum(a)} to ${fmtNum(b)}`, v, undefined, [a, b]);
      });
    } else {
      const keys = col.keys!;
      // a column with a different value on almost every row explains nothing
      const distinct = new Set(keys.map(k => k.key)).size;
      if (distinct > Math.max(60, n * 0.5)) return;
      keys.forEach((k, i) => { const v = y[i]; if (v !== null && k.label !== '(Blank)') put(k.key, k.label, v, k.key); });
    }
    for (const g of groups.values()) {
      if (g.s.n < minCount || g.s.n > total.n - minCount) continue;
      const rest: Stat = { n: total.n - g.s.n, sum: total.sum - g.s.sum, sq: total.sq - g.s.sq };
      const t = welch(g.s, rest);
      if (Math.abs(t) < 2) continue;
      const inside = g.s.sum / g.s.n, outside = rest.sum / rest.n;
      found.push({ field: col.field, fieldLabel, key: g.key, label: g.label, range: g.range, inside, outside, diff: inside - outside, ratio: outside ? inside / outside : inside ? Infinity : 1, count: g.s.n, share: g.s.n / total.n, t });
    }
  });
  const max = opts.max ?? 10;
  const size = (x: Influencer) => (kind === 'rate' ? Math.abs(Math.log(Math.max(1e-6, x.ratio === Infinity ? 1e6 : x.ratio))) : Math.abs(x.diff));
  const up = found.filter(x => x.diff > 0).sort((a, b) => size(b) - size(a)).slice(0, max);
  const down = found.filter(x => x.diff < 0).sort((a, b) => size(b) - size(a)).slice(0, max);
  return { kind, targetLabel, positive, overall, rows: total.n, up, down, ...(set.sample ? { sample: set.sample } : {}) };
}

/** One influencer in a sentence: "When Region is West, the average Profit is 1.8 times as high (520 against 290)." */
export function sayInfluencer(r: InfluenceResult, x: Influencer, fmt: (n: number) => string = fmtNum): string {
  const what = r.kind === 'rate' ? `the share that is ${r.positive}` : `the average ${r.targetLabel}`;
  const val = (n: number) => (r.kind === 'rate' ? `${Math.round(n * 1000) / 10}%` : fmt(n));
  const times = x.ratio > 0 && isFinite(x.ratio) ? (x.ratio >= 1 ? `${Math.round(x.ratio * 10) / 10} times as high` : `${Math.round((1 / x.ratio) * 10) / 10} times lower`) : x.diff > 0 ? 'higher' : 'lower';
  return `When ${x.fieldLabel} is ${x.label}, ${what} is ${times} (${val(x.inside)} against ${val(x.outside)} elsewhere).`;
}
