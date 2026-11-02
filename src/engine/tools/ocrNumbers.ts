// What the numbers read from a picture mean, and which ones look misread. Pure: no pictures in here.

import { parseInput } from '../values';
import type { Scalar } from '../types';

/**
 * A cell read from a picture as a sheet value. Uses the same reader as typing into a cell, so
 * (1,234), 12.5%, $1,200 and 1.234,56 become numbers; codes such as 007 or 1E5 stay text.
 */
export function ocrCellValue(text: string): Scalar {
  const t = text.trim();
  if (!t) return null;
  // 007, 0123: a code, so the zeros stay
  if (/^[-+]?0\d/.test(t)) return t;
  // 1.234,56 (a decimal comma) is not something the typing reader takes
  const dc = /^([-+(]?)(\d{1,3}(?:\.\d{3})+|\d+),(\d{1,2})(\)?)$/.exec(t);
  if (dc) {
    const v = Number(dc[2].replace(/\./g, '') + '.' + dc[3]);
    return dc[1] === '(' && dc[4] === ')' ? -v : dc[1] === '-' ? -v : v;
  }
  const v = parseInput(t, 'dmy', '', { codes: true }).value;
  return typeof v === 'number' || typeof v === 'boolean' ? v : t;
}

const median = (xs: number[]) => { const s = xs.slice().sort((a, b) => a - b); const m = s.length >> 1; return s.length % 2 ? s[m] : (s[m - 1] + s[m]) / 2; };
const TOTAL = /\b(sub)?totals?\b|\bgrand\b|\bsum\b/i;

/**
 * Cells whose decimal point was probably lost in reading ("12.50" read as "1250"), as "row,col".
 * Two signs, from the data itself:
 * - a printed total that does not match, and would match if one cell were divided by 10, 100 or 1000;
 * - a whole number in a column where most numbers have decimals, far bigger than the rest.
 */
export function decimalSlips(cells: string[][], header = 0): string[] {
  const out = new Set<string>();
  const width = Math.max(0, ...cells.map(r => r.length));
  const body = cells.map((r, i) => ({ r, i })).slice(header + 1);
  for (let c = 0; c < width; c++) {
    const items: { i: number; v: number; dot: boolean; total: boolean }[] = [];
    for (const { r, i } of body) {
      const t = (r[c] ?? '').trim();
      const v = ocrCellValue(t);
      if (typeof v !== 'number') continue;
      items.push({ i, v, dot: /\d[.,]\d{1,2}\)?%?$/.test(t), total: r.some((x, k) => k !== c && TOTAL.test(x ?? '')) });
    }
    const figures = items.filter(x => !x.total);
    if (figures.length < 3) continue;
    // a printed total that does not add up
    const tot = items.find(x => x.total);
    let found = false;
    if (tot) {
      const sum = figures.reduce((a, x) => a + x.v, 0);
      const near = (a: number, b: number) => Math.abs(a - b) <= Math.max(0.005, Math.abs(b) * 1e-6);
      if (!near(sum, tot.v)) {
        for (const x of figures) for (const f of [10, 100, 1000]) if (near(sum - x.v + x.v / f, tot.v)) { out.add(`${x.i},${c}`); found = true; }
        if (!found) for (const f of [10, 100, 1000]) if (near(sum, tot.v / f)) { out.add(`${tot.i},${c}`); found = true; }
      }
    }
    if (found) continue;
    const withDot = figures.filter(x => x.dot);
    if (withDot.length < figures.length * 0.6) continue;
    const m = median(withDot.map(x => Math.abs(x.v)));
    for (const x of figures) if (!x.dot && m > 0 && Math.abs(x.v) >= m * 50) out.add(`${x.i},${c}`);
  }
  return [...out];
}

/**
 * How far a page is turned, in degrees, from a grey picture (0 dark … 255 light). Tries small turns
 * and keeps the one where the dark pixels fall into the sharpest rows: text lines and table rules
 * line up only when the page is straight. Returns 0 when the page is already straight enough.
 */
export function skewAngle(g: Uint8Array, w: number, h: number, maxDeg = 8, step = 0.25): number {
  // work on a small copy: the angle does not need full size
  const k = Math.max(1, Math.ceil(Math.max(w, h) / 700));
  const sw = Math.floor(w / k), sh = Math.floor(h / k);
  if (sw < 20 || sh < 20) return 0;
  const pts: number[] = [];
  for (let y = 0; y < sh; y++) for (let x = 0; x < sw; x++) if (g[(y * k) * w + x * k] < 110) pts.push(x, y);
  if (pts.length < 40 || pts.length > sw * sh) return 0;
  const cx = sw / 2;
  const score = (deg: number) => {
    const t = Math.tan((deg * Math.PI) / 180);
    const bins = new Float64Array(sh * 2 + 2);
    for (let p = 0; p < pts.length; p += 2) {
      const y = Math.round(pts[p + 1] - (pts[p] - cx) * t) + Math.floor(sh / 2);
      if (y >= 0 && y < bins.length) bins[y]++;
    }
    let s = 0;
    for (let i = 1; i < bins.length; i++) { const d = bins[i] - bins[i - 1]; s += d * d; }
    return s;
  };
  let best = 0, bestScore = score(0);
  for (let d = -maxDeg; d <= maxDeg + 1e-9; d += step) { const s = score(d); if (s > bestScore * 1.0001) { best = d; bestScore = s; } }
  return Math.abs(best) < 0.4 ? 0 : best;
}
