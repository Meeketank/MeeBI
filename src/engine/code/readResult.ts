// A result table read out in plain words, the way an analyst would talk you
// through it: how many rows, the biggest and smallest, how concentrated it is,
// and for a time series how it moved. Works on any table a run returns.

import type { Value } from '../types';
import { num } from './common';

const isNum = (v: Value): v is number => typeof v === 'number' && Number.isFinite(v);
const pct = (x: number) => `${num(x * 100, 1)}%`;

/** Plain-English points about a result table. */
export function readResult(headers: string[], rows: Value[][], opts: { dateCols?: Set<number> } = {}): string[] {
  const out: string[] = [];
  if (!rows.length) return ['The result is empty: no rows matched. Check the filters, or the spelling of the values in them.'];
  const n = rows.length;
  const numeric = headers.map((_, j) => !opts.dateCols?.has(j) && rows.filter(r => r[j] !== null && r[j] !== '' && r[j] !== undefined).every(r => isNum(r[j])) && rows.some(r => isNum(r[j])));
  const label = headers.findIndex((h, j) => !numeric[j]);
  const val = numeric.findIndex((x, j) => x && !/\b(id|code|key|year|rate)\b/i.test(headers[j]));
  if (n === 1) {
    const parts = headers.map((h, j) => (isNum(rows[0][j]) ? `${h} ${num(rows[0][j] as number)}` : rows[0][j] === null || rows[0][j] === '' ? '' : `${h} ${String(rows[0][j])}`)).filter(Boolean);
    out.push(`One row: ${parts.slice(0, 8).join(', ')}.`);
    return out;
  }
  out.push(`${n.toLocaleString()} rows.`);
  if (val < 0) return out;
  const vh = headers[val];
  const vals = rows.map(r => r[val]).filter(isNum);
  const total = vals.reduce((a, b) => a + b, 0);
  const name = (r: Value[]) => (label >= 0 ? String(r[label] ?? '(blank)') : `row ${rows.indexOf(r) + 1}`);
  const sorted = rows.filter(r => isNum(r[val])).sort((a, b) => (b[val] as number) - (a[val] as number));
  const hi = sorted[0], lo = sorted[sorted.length - 1];
  const timeLike = label >= 0 && (/month|year|quarter|date|week|day|period/i.test(headers[label]) || rows.every(r => /^\d{4}(-\d{2})?(-\d{2})?$|^Q\d/.test(String(r[label] ?? ''))));
  const allPositive = vals.every(v => v >= 0);
  if (timeLike && vals.length >= 3) {
    const first = rows.find(r => isNum(r[val]))!, last = [...rows].reverse().find(r => isNum(r[val]))!;
    const a = first[val] as number, b = last[val] as number;
    const change = a !== 0 ? (b - a) / Math.abs(a) : null;
    out.push(`${vh} went from ${num(a)} (${name(first)}) to ${num(b)} (${name(last)})${change !== null ? `, ${change >= 0 ? 'up' : 'down'} ${pct(Math.abs(change))}` : ''}.`);
    let jump = { at: 1, d: 0 };
    for (let i = 1; i < rows.length; i++) { const p = rows[i - 1][val], c = rows[i][val]; if (isNum(p) && isNum(c) && Math.abs(c - p) > Math.abs(jump.d)) jump = { at: i, d: c - p }; }
    if (jump.d) out.push(`The biggest move was ${jump.d > 0 ? 'a rise' : 'a fall'} of ${num(Math.abs(jump.d))} into ${name(rows[jump.at])}.`);
    out.push(`Highest ${name(hi)} (${num(hi[val] as number)}), lowest ${name(lo)} (${num(lo[val] as number)}); average ${num(total / vals.length)} per ${headers[label].toLowerCase()}.`);
    return out;
  }
  out.push(`Highest ${vh}: ${name(hi)} with ${num(hi[val] as number)}${allPositive && total > 0 ? ` (${pct((hi[val] as number) / total)} of the total ${num(total)})` : ''}. Lowest: ${name(lo)} with ${num(lo[val] as number)}.`);
  if (allPositive && total > 0 && sorted.length >= 4) {
    const k = Math.max(1, Math.round(sorted.length * 0.2));
    const share = sorted.slice(0, k).reduce((s, r) => s + (r[val] as number), 0) / total;
    out.push(`The top ${k} of ${sorted.length} make ${pct(share)} of the total${share > 0.6 ? ', so it is concentrated in a few' : share < 0.35 ? ', so it is spread fairly evenly' : ''}.`);
  }
  if (sorted.length >= 2 && (lo[val] as number) > 0) out.push(`${name(hi)} is ${num((hi[val] as number) / (lo[val] as number), 1)} times ${name(lo)}.`);
  const avg = total / vals.length;
  const sd = Math.sqrt(vals.reduce((s, v) => s + (v - avg) ** 2, 0) / vals.length);
  const outliers = sorted.filter(r => sd > 0 && Math.abs((r[val] as number) - avg) > 2.5 * sd);
  if (outliers.length && vals.length >= 8) out.push(`Stands out from the rest: ${outliers.slice(0, 3).map(name).join(', ')}.`);
  if (vals.some(v => v < 0)) out.push(`${vals.filter(v => v < 0).length} ${vals.filter(v => v < 0).length === 1 ? 'row is' : 'rows are'} negative: ${sorted.filter(r => (r[val] as number) < 0).slice(-3).map(name).join(', ')}.`);
  return out;
}
