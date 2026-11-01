// Excel Data Analyzer: reads a table and says in plain English what is in it: how big it is, what
// each column holds, what is missing or repeated, what stands out (the biggest groups, the odd
// values, the trend over time, the pairs of columns that move together).

import { cellText, numberOf, type DataSet } from './tableData';
import { isoDate } from './dataFixer';

export type ColumnKind = 'number' | 'date' | 'category' | 'id' | 'text' | 'empty';

export interface ColumnProfile {
  name: string;
  kind: ColumnKind;
  filled: number;
  missing: number;
  distinct: number;
  sample: string[];
  // numbers
  min?: number; max?: number; mean?: number; median?: number; sum?: number; outliers?: number;
  // text and categories
  top?: { value: string; count: number }[];
  // dates
  from?: string; to?: string;
}

export interface Summary {
  rows: number; columns: number;
  headline: string;
  points: string[];
  warnings: string[];
  profiles: ColumnProfile[];
  duplicateRows: number;
}

const fmt = (n: number) => (Math.abs(n) >= 1000 ? n.toLocaleString('en-IN', { maximumFractionDigits: 0 }) : String(Math.round(n * 100) / 100));
const quant = (s: number[], q: number) => { const i = (s.length - 1) * q, lo = Math.floor(i), hi = Math.ceil(i); return s[lo] + (s[hi] - s[lo]) * (i - lo); };

export function profileColumn(ds: DataSet, ci: number): ColumnProfile {
  const name = ds.headers[ci];
  const raw = ds.rows.map(r => r[ci]);
  const vals = raw.filter(v => cellText(v) !== '');
  const base = { name, filled: vals.length, missing: raw.length - vals.length };
  if (!vals.length) return { ...base, kind: 'empty', distinct: 0, sample: [] };
  const texts = vals.map(cellText);
  const distinct = new Set(texts.map(t => t.toLowerCase())).size;
  const counts = new Map<string, number>();
  texts.forEach(t => counts.set(t, (counts.get(t) ?? 0) + 1));
  const top = [...counts].sort((a, b) => b[1] - a[1]).slice(0, 5).map(([value, count]) => ({ value, count }));
  const sample = [...new Set(texts)].slice(0, 4);
  const nums = vals.map(numberOf);
  const numShare = nums.filter(n => n !== null).length / vals.length;
  const dates = texts.map(t => isoDate(t));
  if (dates.filter(Boolean).length / vals.length >= 0.8 && !(numShare >= 0.8 && texts.every(t => /^\d+$/.test(t)))) {
    const d = dates.filter((x): x is string => !!x).sort();
    return { ...base, kind: 'date', distinct, sample, from: d[0], to: d[d.length - 1], top };
  }
  if (numShare >= 0.9) {
    const n = nums.filter((x): x is number => x !== null).sort((a, b) => a - b);
    const idLike = /\b(id|code|no|number|roll|zip|pin|phone|mobile|sr)\b/i.test(name) || (n.every(Number.isInteger) && distinct === vals.length && n.length > 5 && n[n.length - 1] - n[0] === n.length - 1);
    if (idLike && !/amount|price|total|sales|revenue|cost|salary|marks|score|qty|quantity|units/i.test(name)) return { ...base, kind: 'id', distinct, sample, top };
    const q1 = quant(n, 0.25), q3 = quant(n, 0.75), iqr = q3 - q1;
    const outliers = iqr > 0 ? n.filter(x => x < q1 - 3 * iqr || x > q3 + 3 * iqr).length : 0;
    const sum = n.reduce((a, b) => a + b, 0);
    return { ...base, kind: 'number', distinct, sample, min: n[0], max: n[n.length - 1], mean: sum / n.length, median: quant(n, 0.5), sum, outliers, top };
  }
  if (distinct === vals.length && vals.length > 5 && texts.every(t => t.length < 40)) return { ...base, kind: /name|email/i.test(name) ? 'text' : 'id', distinct, sample, top };
  const avgLen = texts.reduce((a, t) => a + t.length, 0) / texts.length;
  return { ...base, kind: distinct <= Math.max(12, vals.length * 0.5) && avgLen < 40 ? 'category' : 'text', distinct, sample, top };
}

function correlation(x: number[], y: number[]): number {
  const n = x.length; if (n < 5) return 0;
  const mx = x.reduce((a, b) => a + b, 0) / n, my = y.reduce((a, b) => a + b, 0) / n;
  let sxy = 0, sxx = 0, syy = 0;
  for (let i = 0; i < n; i++) { sxy += (x[i] - mx) * (y[i] - my); sxx += (x[i] - mx) ** 2; syy += (y[i] - my) ** 2; }
  return sxx && syy ? sxy / Math.sqrt(sxx * syy) : 0;
}

export function summarize(ds: DataSet): Summary {
  const rows = ds.rows.length, cols = ds.headers.length;
  const profiles = ds.headers.map((_, i) => profileColumn(ds, i));
  const points: string[] = [], warnings: string[] = [];
  const nums = profiles.filter(p => p.kind === 'number');
  const cats = profiles.filter(p => p.kind === 'category');
  const dates = profiles.filter(p => p.kind === 'date');
  // duplicates
  const seen = new Set<string>(); let dup = 0;
  ds.rows.forEach(r => { const k = r.map(c => cellText(c).toLowerCase()).join('\u0001'); if (seen.has(k) && k.replace(/\u0001/g, '')) dup++; else seen.add(k); });
  const headline = `${rows.toLocaleString('en-IN')} row${rows === 1 ? '' : 's'} and ${cols} column${cols === 1 ? '' : 's'}: ${[nums.length && `${nums.length} number${nums.length > 1 ? 's' : ''}`, cats.length && `${cats.length} categor${cats.length > 1 ? 'ies' : 'y'}`, dates.length && `${dates.length} date${dates.length > 1 ? 's' : ''}`, profiles.filter(p => p.kind === 'id' || p.kind === 'text').length && `${profiles.filter(p => p.kind === 'id' || p.kind === 'text').length} id/text`].filter(Boolean).join(', ')}.`;
  for (const p of nums.slice(0, 6)) points.push(`${p.name}: total ${fmt(p.sum!)}, average ${fmt(p.mean!)}, ranging from ${fmt(p.min!)} to ${fmt(p.max!)} (typical value ${fmt(p.median!)}).`);
  for (const p of cats.slice(0, 5)) {
    const t = p.top!;
    points.push(`${p.name}: ${p.distinct} different value${p.distinct > 1 ? 's' : ''}; most common is ${t[0].value} (${t[0].count} of ${p.filled}, ${Math.round(t[0].count / p.filled * 100)}%)${t[1] ? `, then ${t[1].value} (${t[1].count})` : ''}.`);
  }
  for (const p of dates.slice(0, 2)) points.push(`${p.name} runs from ${p.from} to ${p.to}.`);
  // biggest group by first number
  if (nums.length && cats.length) {
    const n = nums[0], c = cats[0];
    const ni = ds.headers.indexOf(n.name), ci = ds.headers.indexOf(c.name);
    const sums = new Map<string, number>();
    ds.rows.forEach(r => { const v = numberOf(r[ni]), k = cellText(r[ci]); if (v !== null && k) sums.set(k, (sums.get(k) ?? 0) + v); });
    const sorted = [...sums].sort((a, b) => b[1] - a[1]);
    if (sorted.length > 1 && n.sum) points.push(`By ${c.name}, ${sorted[0][0]} has the largest ${n.name} (${fmt(sorted[0][1])}, ${Math.round(sorted[0][1] / n.sum * 100)}% of the total); ${sorted[sorted.length - 1][0]} has the smallest (${fmt(sorted[sorted.length - 1][1])}).`);
  }
  // trend over time
  if (nums.length && dates.length) {
    const n = nums[0], d = dates[0];
    const ni = ds.headers.indexOf(n.name), di = ds.headers.indexOf(d.name);
    const byMonth = new Map<string, number>();
    ds.rows.forEach(r => { const v = numberOf(r[ni]), iso = isoDate(cellText(r[di])); if (v !== null && iso) byMonth.set(iso.slice(0, 7), (byMonth.get(iso.slice(0, 7)) ?? 0) + v); });
    const months = [...byMonth].sort((a, b) => (a[0] < b[0] ? -1 : 1));
    if (months.length >= 3) {
      const first = months[0], last = months[months.length - 1];
      const best = [...months].sort((a, b) => b[1] - a[1])[0];
      points.push(`${n.name} by month: ${first[0]} ${fmt(first[1])} → ${last[0]} ${fmt(last[1])}${first[1] ? ` (${last[1] >= first[1] ? 'up' : 'down'} ${Math.abs(Math.round((last[1] - first[1]) / Math.abs(first[1]) * 100))}%)` : ''}; best month ${best[0]}.`);
    }
  }
  // columns that move together
  if (nums.length >= 2) {
    let best: { a: string; b: string; r: number } | null = null;
    for (let i = 0; i < Math.min(nums.length, 8); i++) for (let j = i + 1; j < Math.min(nums.length, 8); j++) {
      const ia = ds.headers.indexOf(nums[i].name), ib = ds.headers.indexOf(nums[j].name);
      const xs: number[] = [], ys: number[] = [];
      ds.rows.forEach(r => { const x = numberOf(r[ia]), y = numberOf(r[ib]); if (x !== null && y !== null) { xs.push(x); ys.push(y); } });
      const r = correlation(xs, ys);
      if (!best || Math.abs(r) > Math.abs(best.r)) best = { a: nums[i].name, b: nums[j].name, r };
    }
    if (best && Math.abs(best.r) >= 0.6) points.push(`${best.a} and ${best.b} move ${best.r > 0 ? 'together' : 'in opposite directions'} (correlation ${best.r.toFixed(2)}).`);
  }
  // problems
  const missing = profiles.filter(p => p.missing > 0 && p.kind !== 'empty').sort((a, b) => b.missing - a.missing);
  if (missing.length) warnings.push(`${missing.length} column${missing.length > 1 ? 's have' : ' has'} empty cells; the most is ${missing[0].name} (${missing[0].missing} of ${rows}, ${Math.round(missing[0].missing / rows * 100)}%).`);
  profiles.filter(p => p.kind === 'empty').forEach(p => warnings.push(`${p.name} is empty.`));
  if (dup) warnings.push(`${dup} row${dup > 1 ? 's repeat' : ' repeats'} an earlier row exactly.`);
  nums.filter(p => p.outliers).forEach(p => warnings.push(`${p.name} has ${p.outliers} value${p.outliers! > 1 ? 's' : ''} far outside the rest (check ${fmt(p.max!)} and ${fmt(p.min!)}).`));
  // numbers stored as text
  ds.headers.forEach((h, ci) => {
    const vals = ds.rows.map(r => r[ci]).filter(v => cellText(v) !== '');
    const asText = vals.filter(v => typeof v === 'string' && numberOf(v) !== null).length;
    if (asText && asText >= vals.length * 0.5 && profiles[ci].kind === 'number') warnings.push(`${h} holds numbers stored as text (${asText} cells); Data Fixer can convert them.`);
  });
  return { rows, columns: cols, headline, points, warnings, profiles, duplicateRows: dup };
}

/** The summary as text that can be pasted into an email. */
export function summaryText(s: Summary, name = 'This table'): string {
  return [`${name}: ${s.headline}`, '', ...s.points.map(p => `• ${p}`), ...(s.warnings.length ? ['', 'Things to check:', ...s.warnings.map(w => `• ${w}`)] : [])].join('\n');
}
