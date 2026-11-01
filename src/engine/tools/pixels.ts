// Picture clean-up before text recognition, on plain pixel arrays (RGBA, as a canvas gives them):
// grey, dark-background pictures turned light, contrast stretched, and the table's ruled lines found
// (to read the cell grid) and painted out (so they are not read as letters).

import type { RuledLines } from './ocrTable';

export interface Pixels { data: Uint8ClampedArray; width: number; height: number }

export function toGray(p: Pixels): Uint8Array {
  const g = new Uint8Array(p.width * p.height);
  for (let i = 0, j = 0; i < g.length; i++, j += 4) g[i] = (p.data[j] * 299 + p.data[j + 1] * 587 + p.data[j + 2] * 114) / 1000;
  return g;
}

export function mean(g: Uint8Array): number { let s = 0; for (let i = 0; i < g.length; i += 7) s += g[i]; return s / Math.ceil(g.length / 7); }

/** Otsu's threshold: the grey level that best separates ink from paper. */
export function otsu(g: Uint8Array): number {
  const hist = new Array(256).fill(0);
  for (let i = 0; i < g.length; i += 3) hist[g[i]]++;
  const total = hist.reduce((a, b) => a + b, 0);
  let sum = 0; for (let i = 0; i < 256; i++) sum += i * hist[i];
  let wB = 0, sB = 0, best = 0, thr = 128;
  for (let t = 0; t < 256; t++) {
    wB += hist[t]; if (!wB) continue;
    const wF = total - wB; if (!wF) break;
    sB += t * hist[t];
    const mB = sB / wB, mF = (sum - sB) / wF;
    const v = wB * wF * (mB - mF) * (mB - mF);
    if (v > best) { best = v; thr = t; }
  }
  return thr;
}

/** Stretch so the darkest 1% is black and the lightest 1% white. */
export function stretch(g: Uint8Array): Uint8Array {
  const hist = new Array(256).fill(0);
  for (let i = 0; i < g.length; i += 3) hist[g[i]]++;
  const n = hist.reduce((a, b) => a + b, 0);
  let lo = 0, hi = 255, acc = 0;
  for (let i = 0; i < 256; i++) { acc += hist[i]; if (acc >= n * 0.01) { lo = i; break; } }
  acc = 0;
  for (let i = 255; i >= 0; i--) { acc += hist[i]; if (acc >= n * 0.01) { hi = i; break; } }
  if (hi - lo < 20) return g;
  const out = new Uint8Array(g.length);
  const k = 255 / (hi - lo);
  for (let i = 0; i < g.length; i++) out[i] = Math.max(0, Math.min(255, (g[i] - lo) * k));
  return out;
}

export function invert(g: Uint8Array): Uint8Array { const o = new Uint8Array(g.length); for (let i = 0; i < g.length; i++) o[i] = 255 - g[i]; return o; }

interface Run { a: number; b: number }

function runs(line: Uint8Array, minLen: number, gap = 2): Run[] {
  const out: Run[] = [];
  let a = -1, last = -1;
  for (let i = 0; i < line.length; i++) {
    if (line[i]) { if (a < 0) a = i; last = i; }
    else if (a >= 0 && i - last > gap) { if (last - a + 1 >= minLen) out.push({ a, b: last }); a = -1; }
  }
  if (a >= 0 && last - a + 1 >= minLen) out.push({ a, b: last });
  return out;
}

/**
 * Find the long thin dark lines (table borders) in a grey picture whose ink is dark.
 * Returns each line once, at the middle of its thickness.
 */
export function findRuledLines(g: Uint8Array, w: number, h: number, thr = otsu(g)): RuledLines {
  const ink = (x: number, y: number) => g[y * w + x] < thr;
  const minH = Math.max(40, Math.floor(w * 0.04)), minV = Math.max(40, Math.floor(h * 0.04));
  const hsRaw: { y: number; x0: number; x1: number }[] = [];
  const row = new Uint8Array(w);
  for (let y = 0; y < h; y++) {
    for (let x = 0; x < w; x++) row[x] = ink(x, y) ? 1 : 0;
    for (const r of runs(row, minH)) hsRaw.push({ y, x0: r.a, x1: r.b });
  }
  const vsRaw: { x: number; y0: number; y1: number }[] = [];
  const col = new Uint8Array(h);
  for (let x = 0; x < w; x++) {
    for (let y = 0; y < h; y++) col[y] = ink(x, y) ? 1 : 0;
    for (const r of runs(col, minV)) vsRaw.push({ x, y0: r.a, y1: r.b });
  }
  // thick lines come as several neighbouring rows/columns: join them
  const joinH: { y: number; x0: number; x1: number; n: number }[] = [];
  for (const s of hsRaw) {
    const m = joinH.find(l => s.y - (l.y + (l.n - 1) / 2 + 0.5) <= 1.5 && Math.min(l.x1, s.x1) - Math.max(l.x0, s.x0) > (s.x1 - s.x0) * 0.5);
    if (m) { m.y = (m.y * m.n + s.y) / (m.n + 1); m.n++; m.x0 = Math.min(m.x0, s.x0); m.x1 = Math.max(m.x1, s.x1); } else joinH.push({ ...s, n: 1 });
  }
  const joinV: { x: number; y0: number; y1: number; n: number }[] = [];
  for (const s of vsRaw) {
    const m = joinV.find(l => s.x - (l.x + (l.n - 1) / 2 + 0.5) <= 1.5 && Math.min(l.y1, s.y1) - Math.max(l.y0, s.y0) > (s.y1 - s.y0) * 0.5);
    if (m) { m.x = (m.x * m.n + s.x) / (m.n + 1); m.n++; m.y0 = Math.min(m.y0, s.y0); m.y1 = Math.max(m.y1, s.y1); } else joinV.push({ ...s, n: 1 });
  }
  return { hs: joinH.filter(l => l.n <= 12).map(({ y, x0, x1 }) => ({ y, x0, x1 })), vs: joinV.filter(l => l.n <= 12).map(({ x, y0, y1 }) => ({ x, y0, y1 })) };
}

/** Paint the ruled lines out of `g` (paper colour), a few pixels thicker than the line. */
export function eraseLines(g: Uint8Array, w: number, h: number, lines: RuledLines, paper = 255, pad = 2): Uint8Array {
  const o = g.slice();
  for (const l of lines.hs) for (let y = Math.max(0, Math.round(l.y) - pad - 1); y <= Math.min(h - 1, Math.round(l.y) + pad + 1); y++) for (let x = l.x0; x <= l.x1; x++) if (o[y * w + x] < 200) o[y * w + x] = paper;
  for (const l of lines.vs) for (let x = Math.max(0, Math.round(l.x) - pad - 1); x <= Math.min(w - 1, Math.round(l.x) + pad + 1); x++) for (let y = l.y0; y <= l.y1; y++) if (o[y * w + x] < 200) o[y * w + x] = paper;
  return o;
}
