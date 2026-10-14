// SmartArt-style diagrams: a list of items (one per line, a tab or two spaces per
// level) laid out as a list, a process, a cycle or a hierarchy. Each item becomes
// one of the sheet's shapes (objects.ts draws it); connectors and arrows join them.
// Everything here is plain geometry so the sheet, the .xlsx picture export and the
// tests all draw the same diagram.

import type { ShapeKind } from './types';
import { shapePath } from './objects';

export type SmartArtLayout = 'list' | 'process' | 'cycle' | 'hierarchy';

export interface SmartArtItem { text: string; level: number }
export interface SmartArtNode { x: number; y: number; w: number; h: number; shape: ShapeKind; text: string; level: number; sub?: string[] }
export interface SmartArtLink { d: string; arrow: boolean }

export const SMARTART_LAYOUTS: { layout: SmartArtLayout; label: string; note: string; sample: string }[] = [
  { layout: 'list', label: 'Basic list', note: 'Points one under another', sample: 'First point\nSecond point\nThird point' },
  { layout: 'process', label: 'Process', note: 'Steps from left to right', sample: 'Plan\nBuild\nTest\nLaunch' },
  { layout: 'cycle', label: 'Cycle', note: 'Stages that repeat', sample: 'Plan\nDo\nCheck\nAct' },
  { layout: 'hierarchy', label: 'Hierarchy', note: 'An organisation chart', sample: 'Chief executive\n\tSales head\n\t\tNorth team\n\t\tSouth team\n\tFinance head' },
];

/** Items from outline text: one per line, each leading tab (or two spaces) one level down. Blank lines are dropped. */
export function parseSmartArtText(text: string): SmartArtItem[] {
  const out: SmartArtItem[] = [];
  for (const raw of text.replace(/\r/g, '').split('\n')) {
    if (!raw.trim()) continue;
    const lead = /^[\t ]*/.exec(raw)![0];
    let level = 0;
    for (let i = 0; i < lead.length;) { if (lead[i] === '\t') { level++; i++; } else if (lead.slice(i, i + 2) === '  ') { level++; i += 2; } else i++; }
    const prev = out[out.length - 1];
    // a level can only go one deeper than the line above it
    out.push({ text: raw.trim().replace(/^[-*•]\s+/, ''), level: Math.min(level, prev ? prev.level + 1 : 0) });
  }
  return out;
}

export function smartArtText(items: SmartArtItem[]): string {
  return items.map(i => '\t'.repeat(i.level) + i.text).join('\n');
}

/** Top-level items with the lines under them, for the layouts that show sub-points inside a box. */
function topLevel(items: SmartArtItem[]): { text: string; sub: string[] }[] {
  const out: { text: string; sub: string[] }[] = [];
  for (const it of items) {
    if (it.level === 0 || !out.length) out.push({ text: it.text, sub: [] });
    else out[out.length - 1].sub.push(it.text);
  }
  return out;
}

const r1 = (n: number) => Math.round(n * 10) / 10;

/** Arrowhead triangle at (x, y) pointing along angle `a` (radians). */
function head(x: number, y: number, a: number, s: number): string {
  const p = (dx: number, dy: number) => `${r1(x + dx * Math.cos(a) - dy * Math.sin(a))},${r1(y + dx * Math.sin(a) + dy * Math.cos(a))}`;
  return `M${p(0, 0)} L${p(-s, -s * 0.6)} L${p(-s, s * 0.6)} Z`;
}

/** Shapes and connectors for a diagram filling a w × h box. */
export function layoutSmartArt(layout: SmartArtLayout, items: SmartArtItem[], w: number, h: number): { nodes: SmartArtNode[]; links: SmartArtLink[] } {
  const pad = 8;
  const W = Math.max(40, w - pad * 2), H = Math.max(30, h - pad * 2);
  const nodes: SmartArtNode[] = [];
  const links: SmartArtLink[] = [];
  if (!items.length) return { nodes, links };
  if (layout === 'list') {
    const n = items.length, gap = Math.min(8, H / n / 5);
    const bh = (H - gap * (n - 1)) / n;
    items.forEach((it, i) => {
      const indent = Math.min(it.level * 28, W * 0.4);
      nodes.push({ x: pad + indent, y: pad + i * (bh + gap), w: W - indent, h: bh, shape: 'roundRect', text: it.text, level: it.level });
    });
    return { nodes, links };
  }
  if (layout === 'process') {
    const top = topLevel(items);
    const n = top.length, arrow = Math.min(28, W / n / 4);
    const bw = (W - arrow * (n - 1)) / n;
    const bh = Math.min(H, Math.max(bw * 0.7, H * 0.55));
    const y = pad + (H - bh) / 2;
    top.forEach((t, i) => {
      const x = pad + i * (bw + arrow);
      nodes.push({ x, y, w: bw, h: bh, shape: 'roundRect', text: t.text, level: 0, sub: t.sub.length ? t.sub : undefined });
      if (i < n - 1) {
        const ax = x + bw + arrow * 0.15, aw = arrow * 0.7, ay = y + bh / 2;
        links.push({ d: `M${r1(ax)},${r1(ay - aw * 0.3)} L${r1(ax + aw * 0.55)},${r1(ay - aw * 0.3)} L${r1(ax + aw * 0.55)},${r1(ay - aw * 0.6)} L${r1(ax + aw)},${r1(ay)} L${r1(ax + aw * 0.55)},${r1(ay + aw * 0.6)} L${r1(ax + aw * 0.55)},${r1(ay + aw * 0.3)} L${r1(ax)},${r1(ay + aw * 0.3)} Z`, arrow: true });
      }
    });
    return { nodes, links };
  }
  if (layout === 'cycle') {
    const top = topLevel(items);
    const n = top.length;
    const cx = pad + W / 2, cy = pad + H / 2;
    const node = Math.min(W, H) * (n <= 3 ? 0.36 : n <= 5 ? 0.3 : 0.24);
    const nw = Math.min(node * 1.5, W / 2.2), nh = node * 0.85;
    const rx = Math.max(0, W / 2 - nw / 2), ry = Math.max(0, H / 2 - nh / 2);
    const at = (i: number) => -Math.PI / 2 + (i * 2 * Math.PI) / n;
    top.forEach((t, i) => {
      const a = at(i);
      nodes.push({ x: cx + rx * Math.cos(a) - nw / 2, y: cy + ry * Math.sin(a) - nh / 2, w: nw, h: nh, shape: 'ellipse', text: t.text, level: 0, sub: t.sub.length ? t.sub : undefined });
    });
    if (n > 1) {
      // an arc between neighbours, clear of both ellipses, with a head at its end
      const span = (2 * Math.PI) / n;
      const clear = Math.min(span * 0.35, Math.atan2(nw / 2, Math.max(1, Math.min(rx, ry))) * 1.1);
      for (let i = 0; i < n; i++) {
        const a0 = at(i) + clear, a1 = at(i) + span - clear;
        if (a1 <= a0) continue;
        const pt = (a: number) => [cx + rx * Math.cos(a), cy + ry * Math.sin(a)];
        const steps = 8;
        let d = '';
        for (let k = 0; k <= steps; k++) { const [x, y] = pt(a0 + ((a1 - a0) * k) / steps); d += `${k ? 'L' : 'M'}${r1(x)},${r1(y)} `; }
        const [ex, ey] = pt(a1), [px, py] = pt(a1 - 0.02);
        links.push({ d: d.trim(), arrow: false });
        links.push({ d: head(ex, ey, Math.atan2(ey - py, ex - px), Math.max(5, Math.min(10, nh * 0.15))), arrow: true });
      }
    }
    return { nodes, links };
  }
  // hierarchy: one row per level; leaves get equal slots, a parent sits over the middle of its children
  const depth = Math.max(...items.map(i => i.level)) + 1;
  const parent: number[] = items.map(() => -1);
  const kids: number[][] = items.map(() => []);
  const stack: number[] = [];
  items.forEach((it, i) => {
    stack.length = it.level;
    const p = stack[it.level - 1];
    if (p !== undefined) { parent[i] = p; kids[p].push(i); }
    stack[it.level] = i;
  });
  const leaves: number[] = [];
  const visit = (i: number) => { if (!kids[i].length) leaves.push(i); else kids[i].forEach(visit); };
  items.forEach((_, i) => { if (parent[i] < 0) visit(i); });
  const slot = W / Math.max(1, leaves.length);
  const rowH = H / depth;
  const bh = Math.min(rowH * 0.62, 70), bw = Math.min(slot * 0.86, 180);
  const centre: number[] = items.map(() => 0);
  leaves.forEach((li, k) => { centre[li] = pad + slot * (k + 0.5); });
  for (let lv = depth - 1; lv >= 0; lv--) items.forEach((it, i) => { if (it.level === lv && kids[i].length) centre[i] = (centre[kids[i][0]] + centre[kids[i][kids[i].length - 1]]) / 2; });
  items.forEach((it, i) => nodes.push({ x: centre[i] - bw / 2, y: pad + it.level * rowH + (rowH - bh) / 2, w: bw, h: bh, shape: 'rect', text: it.text, level: it.level }));
  items.forEach((_, i) => {
    if (!kids[i].length) return;
    const p = nodes[i];
    const midY = p.y + p.h + (rowH - bh) / 2;
    const xs = kids[i].map(k => centre[k]);
    let d = `M${r1(centre[i])},${r1(p.y + p.h)} L${r1(centre[i])},${r1(midY)}`;
    if (xs.length > 1) d += ` M${r1(Math.min(...xs))},${r1(midY)} L${r1(Math.max(...xs))},${r1(midY)}`;
    for (const k of kids[i]) d += ` M${r1(centre[k])},${r1(midY)} L${r1(centre[k])},${r1(nodes[k].y)}`;
    links.push({ d, arrow: false });
  });
  return { nodes, links };
}

/** Lighter shades of the base colour, one per level, so deeper items read as children. */
export function levelFill(base: string, level: number): string {
  const m = /^#([0-9a-f]{6})$/i.exec(base);
  if (!m || level <= 0) return base;
  const n = parseInt(m[1], 16);
  const mix = Math.min(0.6, level * 0.22);
  const ch = (shift: number) => Math.round(((n >> shift) & 0xff) + (255 - ((n >> shift) & 0xff)) * mix);
  return '#' + [16, 8, 0].map(s => ch(s).toString(16).padStart(2, '0')).join('');
}

const lum = (hex: string): number | null => {
  const m = /^#([0-9a-f]{6})$/i.exec(hex);
  if (!m) return null;
  const n = parseInt(m[1], 16);
  return (0.299 * ((n >> 16) & 0xff) + 0.587 * ((n >> 8) & 0xff) + 0.114 * (n & 0xff)) / 255;
};

/** The text colour for a box: the chosen one, unless both it and the box are light (then dark text). */
export function nodeTextColor(fill: string, color: string): string {
  const f = lum(fill), c = lum(color);
  return f !== null && c !== null && f > 0.62 && c > 0.62 ? '#0f172a' : color;
}

const esc = (s: string) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');

/** SVG drawing (shapes, connectors and text) of a diagram, for the .xlsx picture export. */
export function smartArtSvgParts(layout: SmartArtLayout, text: string, w: number, h: number, style: { fill?: string; color?: string; fontSize?: number }): string {
  const { nodes, links } = layoutSmartArt(layout, parseSmartArtText(text), w, h);
  const fill = style.fill ?? '#4472c4', color = style.color ?? '#ffffff', fs = (style.fontSize ?? 12) * 1.2;
  const parts: string[] = [];
  for (const l of links) parts.push(l.arrow ? `<path d="${l.d}" fill="${levelFill(fill, 1)}"/>` : `<path d="${l.d}" fill="none" stroke="${levelFill(fill, 1)}" stroke-width="2"/>`);
  for (const n of nodes) {
    const f = levelFill(fill, n.level);
    parts.push(`<path d="${shapePath(n.shape, n.w, n.h)}" transform="translate(${r1(n.x)},${r1(n.y)})" fill="${f}" stroke="#ffffff" stroke-width="1.5"/>`);
    const lines = [n.text, ...(n.sub ?? []).map(s => `• ${s}`)];
    const lh = fs * 1.2, top = n.y + n.h / 2 - ((lines.length - 1) * lh) / 2 + fs * 0.35;
    lines.forEach((ln, i) => parts.push(`<text x="${r1(n.x + n.w / 2)}" y="${r1(top + i * lh)}" text-anchor="middle" font-family="Calibri, Arial, sans-serif" font-size="${i ? fs * 0.85 : fs}" fill="${nodeTextColor(f, color)}">${esc(ln)}</text>`));
  }
  return parts.join('');
}
