// Pure helpers for things that sit on or in the cells: shape outlines,
// sparkline geometry, slicer and timeline values, and header/footer codes.

import type { Range, ShapeKind, Sheet, SheetObject, Sparkline, Value } from './types';
import { isError } from './types';
import { serialToParts } from './values';
import { parseRange } from './address';

// ── shapes ──────────────────────────────────────────────────────────────

/** An SVG path for a shape filling a w × h box. */
export function shapePath(kind: ShapeKind, w: number, h: number): string {
  const p = (pts: [number, number][]) => 'M' + pts.map(([x, y]) => `${+(x * w).toFixed(2)},${+(y * h).toFixed(2)}`).join(' L') + ' Z';
  switch (kind) {
    case 'rect': return p([[0, 0], [1, 0], [1, 1], [0, 1]]);
    case 'roundRect': { const r = Math.min(w, h) * 0.18; return `M${r},0 H${w - r} Q${w},0 ${w},${r} V${h - r} Q${w},${h} ${w - r},${h} H${r} Q0,${h} 0,${h - r} V${r} Q0,0 ${r},0 Z`; }
    case 'ellipse': return `M0,${h / 2} A${w / 2},${h / 2} 0 1 0 ${w},${h / 2} A${w / 2},${h / 2} 0 1 0 0,${h / 2} Z`;
    case 'triangle': return p([[0.5, 0], [1, 1], [0, 1]]);
    case 'rightTriangle': return p([[0, 0], [1, 1], [0, 1]]);
    case 'diamond': return p([[0.5, 0], [1, 0.5], [0.5, 1], [0, 0.5]]);
    case 'pentagon': return p([[0.5, 0], [1, 0.38], [0.81, 1], [0.19, 1], [0, 0.38]]);
    case 'hexagon': return p([[0.25, 0], [0.75, 0], [1, 0.5], [0.75, 1], [0.25, 1], [0, 0.5]]);
    case 'star': {
      const pts: [number, number][] = [];
      for (let i = 0; i < 10; i++) { const a = -Math.PI / 2 + (i * Math.PI) / 5, r = i % 2 ? 0.2 : 0.5; pts.push([0.5 + r * Math.cos(a), 0.52 + r * 1.04 * Math.sin(a)]); }
      return p(pts);
    }
    case 'arrowRight': return p([[0, 0.3], [0.6, 0.3], [0.6, 0], [1, 0.5], [0.6, 1], [0.6, 0.7], [0, 0.7]]);
    case 'arrowLeft': return p([[1, 0.3], [0.4, 0.3], [0.4, 0], [0, 0.5], [0.4, 1], [0.4, 0.7], [1, 0.7]]);
    case 'arrowUp': return p([[0.3, 1], [0.3, 0.4], [0, 0.4], [0.5, 0], [1, 0.4], [0.7, 0.4], [0.7, 1]]);
    case 'arrowDown': return p([[0.3, 0], [0.3, 0.6], [0, 0.6], [0.5, 1], [1, 0.6], [0.7, 0.6], [0.7, 0]]);
    case 'chevron': return p([[0, 0], [0.7, 0], [1, 0.5], [0.7, 1], [0, 1], [0.3, 0.5]]);
    case 'callout': return p([[0, 0], [1, 0], [1, 0.75], [0.45, 0.75], [0.25, 1], [0.28, 0.75], [0, 0.75]]);
    case 'plus': return p([[0.35, 0], [0.65, 0], [0.65, 0.35], [1, 0.35], [1, 0.65], [0.65, 0.65], [0.65, 1], [0.35, 1], [0.35, 0.65], [0, 0.65], [0, 0.35], [0.35, 0.35]]);
    case 'heart': return `M${w / 2},${h * 0.95} C${w * 0.1},${h * 0.65} 0,${h * 0.35} ${w * 0.25},${h * 0.12} C${w * 0.4},0 ${w / 2},${h * 0.12} ${w / 2},${h * 0.25} C${w / 2},${h * 0.12} ${w * 0.6},0 ${w * 0.75},${h * 0.12} C${w},${h * 0.35} ${w * 0.9},${h * 0.65} ${w / 2},${h * 0.95} Z`;
    case 'line': return `M0,${h / 2} L${w},${h / 2}`;
  }
}

export const SHAPES: { kind: ShapeKind; label: string; group: 'Rectangles' | 'Basic shapes' | 'Block arrows' | 'Lines' | 'Callouts' }[] = [
  { kind: 'rect', label: 'Rectangle', group: 'Rectangles' },
  { kind: 'roundRect', label: 'Rounded rectangle', group: 'Rectangles' },
  { kind: 'ellipse', label: 'Oval', group: 'Basic shapes' },
  { kind: 'triangle', label: 'Triangle', group: 'Basic shapes' },
  { kind: 'rightTriangle', label: 'Right triangle', group: 'Basic shapes' },
  { kind: 'diamond', label: 'Diamond', group: 'Basic shapes' },
  { kind: 'pentagon', label: 'Pentagon', group: 'Basic shapes' },
  { kind: 'hexagon', label: 'Hexagon', group: 'Basic shapes' },
  { kind: 'star', label: 'Star', group: 'Basic shapes' },
  { kind: 'heart', label: 'Heart', group: 'Basic shapes' },
  { kind: 'plus', label: 'Plus', group: 'Basic shapes' },
  { kind: 'arrowRight', label: 'Right arrow', group: 'Block arrows' },
  { kind: 'arrowLeft', label: 'Left arrow', group: 'Block arrows' },
  { kind: 'arrowUp', label: 'Up arrow', group: 'Block arrows' },
  { kind: 'arrowDown', label: 'Down arrow', group: 'Block arrows' },
  { kind: 'chevron', label: 'Chevron', group: 'Block arrows' },
  { kind: 'line', label: 'Line', group: 'Lines' },
  { kind: 'callout', label: 'Speech callout', group: 'Callouts' },
];

// ── sparklines ──────────────────────────────────────────────────────────

/** The numbers a sparkline draws, in order (text and blanks are gaps). */
export function sparkValues(sp: Sparkline, value: (r: number, c: number) => Value): (number | null)[] {
  const out: (number | null)[] = [];
  const { r1, c1, r2, c2 } = sp.data;
  const along = r1 === r2 ? 'row' : 'col';
  const n = along === 'row' ? c2 - c1 + 1 : r2 - r1 + 1;
  for (let i = 0; i < Math.min(n, 1000); i++) {
    const v = along === 'row' ? value(r1, c1 + i) : value(r1 + i, c1);
    out.push(typeof v === 'number' && !isError(v) ? v : null);
  }
  return out;
}

export interface SparkMark { x: number; y: number; w: number; h: number; v: number; kind: 'normal' | 'high' | 'low' | 'negative'; /** position in the values */ i: number }

/** Geometry for a sparkline in a w × h box: a polyline path for Line, bars for Column and Win/Loss. */
export function sparkGeometry(type: Sparkline['type'], vals: (number | null)[], w: number, h: number, pad = 2): { path?: string; marks: SparkMark[]; /** y of the zero line, when the values cross zero */ zeroY?: number } {
  const nums = vals.filter((v): v is number => v !== null);
  if (!nums.length) return { marks: [] };
  const hi = Math.max(...nums), lo = Math.min(...nums);
  const kindOf = (v: number): SparkMark['kind'] => (v === hi ? 'high' : v === lo ? 'low' : v < 0 ? 'negative' : 'normal');
  const n = vals.length;
  const iw = w - pad * 2, ih = h - pad * 2;
  if (type === 'line') {
    const span = hi - lo || 1;
    const xs = (i: number) => pad + (n === 1 ? iw / 2 : (i * iw) / (n - 1));
    const ys = (v: number) => pad + ih - ((v - lo) / span) * ih;
    let path = '';
    let pen = false;
    const marks: SparkMark[] = [];
    vals.forEach((v, i) => {
      if (v === null) { pen = false; return; }
      path += `${pen ? 'L' : 'M'}${xs(i).toFixed(1)},${ys(v).toFixed(1)} `;
      pen = true;
      marks.push({ x: xs(i), y: ys(v), w: 0, h: 0, v, kind: kindOf(v), i });
    });
    return { path: path.trim(), marks, zeroY: lo < 0 && hi > 0 ? ys(0) : undefined };
  }
  const bw = iw / n;
  const gap = Math.min(2, bw * 0.2);
  if (type === 'winloss') {
    return {
      marks: vals.flatMap((v, i) => (v === null || v === 0 ? [] : [{ x: pad + i * bw + gap / 2, y: v > 0 ? pad : pad + ih / 2, w: bw - gap, h: ih / 2, v, kind: v < 0 ? 'negative' as const : kindOf(v), i }])),
      zeroY: pad + ih / 2,
    };
  }
  const top = Math.max(hi, 0), bottom = Math.min(lo, 0);
  const span = top - bottom || 1;
  const zero = pad + (top / span) * ih;
  return {
    marks: vals.flatMap((v, i) => {
      if (v === null) return [];
      const bh = Math.max(1, (Math.abs(v) / span) * ih);
      return [{ x: pad + i * bw + gap / 2, y: v >= 0 ? zero - bh : zero, w: bw - gap, h: bh, v, kind: kindOf(v), i }];
    }),
    zeroY: lo < 0 && hi > 0 ? zero : undefined,
  };
}

/**
 * Sparklines for Insert → Sparklines: one per row of the data (or per column
 * when the location is a row), placed in the location cells in order.
 */
export function planSparklines(data: Range, at: Range, type: Sparkline['type'], color: string, makeId: () => string): Sparkline[] | string {
  const atCells: { r: number; c: number }[] = [];
  for (let r = at.r1; r <= at.r2; r++) for (let c = at.c1; c <= at.c2; c++) atCells.push({ r, c });
  if (at.r1 !== at.r2 && at.c1 !== at.c2) return 'The location must be one row or one column of cells.';
  const rows = data.r2 - data.r1 + 1, cols = data.c2 - data.c1 + 1;
  const count = atCells.length;
  if (count === 1) {
    if (rows > 1 && cols > 1) return 'For one sparkline, pick one row or one column of numbers.';
    return [{ id: makeId(), type, data, at: atCells[0], color }];
  }
  // one sparkline per data row when the location runs down; per data column when it runs across
  const perRow = at.r1 !== at.r2;
  const lines = perRow ? rows : cols;
  if (lines !== count) return `The data has ${lines} ${perRow ? 'rows' : 'columns'} but the location has ${count} cells. Pick ${lines} cells for the location.`;
  return atCells.map((cell, i) => ({
    id: makeId(), type, color, at: cell,
    data: perRow ? { r1: data.r1 + i, c1: data.c1, r2: data.r1 + i, c2: data.c2 } : { r1: data.r1, c1: data.c1 + i, r2: data.r2, c2: data.c1 + i },
  }));
}

// ── slicers and timelines ───────────────────────────────────────────────

/** Distinct display values of a column below its header, sorted like the filter menu. */
export function slicerValues(range: Range, col: number, text: (r: number, c: number) => string): string[] {
  const seen = new Set<string>();
  for (let r = range.r1 + 1; r <= Math.min(range.r2, range.r1 + 200000); r++) seen.add(text(r, col));
  return [...seen].sort((a, b) => {
    if (a === '') return 1; if (b === '') return -1;
    const na = Number(a.replace(/[,₹$€£%]/g, '')), nb = Number(b.replace(/[,₹$€£%]/g, ''));
    if (!isNaN(na) && !isNaN(nb)) return na - nb;
    return a.localeCompare(b);
  });
}

export type TimelineLevel = 'years' | 'quarters' | 'months';
export interface TimelinePeriod { key: string; label: string; year: number; texts: string[] }

const MONTHS = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];

/** The periods a timeline shows, each with the display texts of the dates in it (the filter keeps those). */
export function timelinePeriods(range: Range, col: number, value: (r: number, c: number) => Value, text: (r: number, c: number) => string, level: TimelineLevel): TimelinePeriod[] {
  const map = new Map<string, TimelinePeriod & { order: number }>();
  for (let r = range.r1 + 1; r <= Math.min(range.r2, range.r1 + 200000); r++) {
    const v = value(r, col);
    if (typeof v !== 'number' || v < 1) continue;
    const d = serialToParts(v);
    const q = Math.floor((d.m - 1) / 3) + 1;
    const key = level === 'years' ? `${d.y}` : level === 'quarters' ? `${d.y}-Q${q}` : `${d.y}-${String(d.m).padStart(2, '0')}`;
    let p = map.get(key);
    if (!p) {
      p = { key, year: d.y, label: level === 'years' ? `${d.y}` : level === 'quarters' ? `Q${q}` : MONTHS[d.m - 1], texts: [], order: d.y * 100 + (level === 'quarters' ? q : level === 'months' ? d.m : 0) };
      map.set(key, p);
    }
    const t = text(r, col);
    if (!p.texts.includes(t)) p.texts.push(t);
  }
  return [...map.values()].sort((a, b) => a.order - b.order).map(({ order: _o, ...p }) => p);
}

/** The data range a slicer for this cell's table or region filters. */
export function slicerSource(sheet: Sheet, tables: { sheetId: string; headerRow: number; endRow: number; c1: number; c2: number }[], region: Range): Range {
  const t = tables.find(x => x.sheetId === sheet.id && region.r1 >= x.headerRow && region.r1 <= x.endRow && region.c1 >= x.c1 && region.c1 <= x.c2);
  return t ? { r1: t.headerRow, c1: t.c1, r2: t.endRow, c2: t.c2 } : region;
}

// ── header and footer ───────────────────────────────────────────────────

export const HF_CODES: { code: string; label: string }[] = [
  { code: '&[Page]', label: 'Page number' }, { code: '&[Pages]', label: 'Number of pages' }, { code: '&[Date]', label: 'Current date' },
  { code: '&[Time]', label: 'Current time' }, { code: '&[Sheet]', label: 'Sheet name' }, { code: '&[File]', label: 'File name' },
];

const two = (n: number) => String(n).padStart(2, '0');

/** Header/footer text with its codes filled in (page numbers come from the printer, so they're passed in). */
export function headerFooterText(s: string, ctx: { sheet: string; file: string; page?: number; pages?: number; now?: Date }): string {
  const now = ctx.now ?? new Date();
  return s
    .replace(/&\[Page\]/gi, String(ctx.page ?? 1))
    .replace(/&\[Pages\]/gi, String(ctx.pages ?? 1))
    .replace(/&\[Date\]/gi, `${two(now.getDate())}-${two(now.getMonth() + 1)}-${now.getFullYear()}`)
    .replace(/&\[Time\]/gi, `${two(now.getHours())}:${two(now.getMinutes())}`)
    .replace(/&\[Sheet\]/gi, ctx.sheet)
    .replace(/&\[File\]/gi, ctx.file);
}

/** A CSS `content` value for @page margin boxes: text plus live page counters. */
export function headerFooterCss(s: string, ctx: { sheet: string; file: string; now?: Date }): string {
  const parts = s.split(/(&\[Pages?\])/i).filter(Boolean);
  return parts.map(part => /^&\[Page\]$/i.test(part) ? 'counter(page)' : /^&\[Pages\]$/i.test(part) ? 'counter(pages)' : JSON.stringify(headerFooterText(part, ctx))).join(' ');
}

// ── objects as pictures (for .xlsx export) ─────────────────────────────

const esc = (s: string) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');

/** Break text into lines that fit a width, roughly (average glyph is about 0.55 of the font size). */
function wrapLines(text: string, width: number, fs: number): string[] {
  const per = Math.max(1, Math.floor(width / (fs * 0.55)));
  const out: string[] = [];
  for (const para of text.split('\n')) {
    let line = '';
    for (const word of para.split(/\s+/)) {
      if (!word) continue;
      if (line && (line + ' ' + word).length > per) { out.push(line); line = word; } else line = line ? line + ' ' + word : word;
    }
    out.push(line);
  }
  return out;
}

/**
 * A stand-alone SVG drawing of a shape, text box, WordArt, slicer or timeline,
 * the size it has on the sheet. `items` are the buttons a slicer or timeline shows;
 * `body` is drawing made elsewhere (SmartArt from engine/smartart.ts, a linked picture
 * from engine/camera.ts), put in as it is.
 */
export function objectSvg(o: SheetObject, items: string[] = [], body = ''): string {
  const w = Math.max(1, Math.round(o.w)), h = Math.max(1, Math.round(o.h));
  const parts: string[] = [];
  if (body) parts.push(body);
  if (o.kind === 'shape' && o.shape) {
    if (o.shape === 'line') {
      const c = o.stroke ?? '#4472c4';
      parts.push(`<path d="M0,${h / 2} L${w - 8},${h / 2}" stroke="${c}" stroke-width="2"/>`, `<path d="M${w - 10},${h / 2 - 5} L${w},${h / 2} L${w - 10},${h / 2 + 5} Z" fill="${c}"/>`);
    } else {
      parts.push(`<path d="${shapePath(o.shape, Math.max(1, w - 3), Math.max(1, h - 3))}" transform="translate(1.5,1.5)" fill="${o.fill ?? 'none'}" stroke="${o.stroke ?? 'none'}" stroke-width="1.5"/>`);
    }
  }
  if (o.kind === 'textbox') parts.push(`<rect x="0.5" y="0.5" width="${w - 1}" height="${h - 1}" fill="${o.fill ?? 'none'}" stroke="${o.stroke ?? 'none'}"/>`);
  // an automation's button, drawn as it looks on the sheet
  if (o.kind === 'button') parts.push(`<rect x="3" y="3" width="${w - 6}" height="${h - 6}" rx="6" fill="${o.fill ?? '#2563eb'}"/>`, `<text x="${w / 2}" y="${h / 2}" text-anchor="middle" dominant-baseline="central" font-family="Segoe UI, Arial, sans-serif" font-size="13" font-weight="600" fill="${o.color ?? '#ffffff'}">${esc(o.text ?? 'Run')}</text>`);
  if ((o.kind === 'shape' && o.shape !== 'line') || o.kind === 'textbox' || o.kind === 'wordart') {
    const art = o.kind === 'wordart';
    const fs = (o.fontSize ?? (art ? 40 : 12)) * (art ? 1 : 1.2);
    const lines = o.text ? wrapLines(o.text, w - 16, fs) : [];
    const lh = fs * 1.25;
    const top = o.kind === 'textbox' ? 8 + fs : h / 2 - ((lines.length - 1) * lh) / 2 + fs * 0.35;
    const anchor = o.align === 'left' ? 'start' : o.align === 'right' ? 'end' : 'middle';
    const x = anchor === 'start' ? 8 : anchor === 'end' ? w - 8 : w / 2;
    const style = [
      `font-size="${fs}"`, `fill="${o.color ?? '#0f172a'}"`, `text-anchor="${anchor}"`,
      `font-family="${art ? 'Georgia, Times New Roman, serif' : 'Calibri, Arial, sans-serif'}"`,
      o.bold ? 'font-weight="700"' : '', o.italic ? 'font-style="italic"' : '',
      art && o.stroke ? `stroke="${o.stroke}" stroke-width="${Math.max(1, fs / 28)}"` : '',
    ].filter(Boolean).join(' ');
    lines.forEach((ln, i) => parts.push(`<text x="${x}" y="${(top + i * lh).toFixed(1)}" ${style}>${esc(ln)}</text>`));
  }
  if (o.kind === 'slicer' || o.kind === 'timeline') {
    parts.push(`<rect x="0.5" y="0.5" width="${w - 1}" height="${h - 1}" rx="4" fill="#ffffff" stroke="#cbd5e1"/>`);
    parts.push(`<text x="10" y="20" font-size="12" font-weight="700" fill="#334155" font-family="Calibri, Arial, sans-serif">${esc(o.title ?? (o.kind === 'slicer' ? 'Slicer' : 'Timeline'))}</text>`);
    if (o.kind === 'slicer') {
      const room = Math.max(0, Math.floor((h - 34) / 26));
      items.slice(0, room).forEach((it, i) => parts.push(
        `<rect x="8" y="${30 + i * 26}" width="${w - 16}" height="22" rx="3" fill="#dbeafe" stroke="#93c5fd"/>`,
        `<text x="14" y="${45 + i * 26}" font-size="11" fill="#1e3a8a" font-family="Calibri, Arial, sans-serif">${esc(it.length > 40 ? it.slice(0, 39) + '...' : it)}</text>`,
      ));
    } else {
      const n = Math.max(1, Math.min(items.length, 24));
      const bw = (w - 16) / n;
      items.slice(0, n).forEach((it, i) => parts.push(
        `<rect x="${8 + i * bw}" y="${h - 46}" width="${Math.max(1, bw - 2)}" height="16" fill="#60a5fa"/>`,
        `<text x="${8 + i * bw + bw / 2}" y="${h - 14}" font-size="9" text-anchor="middle" fill="#475569" font-family="Calibri, Arial, sans-serif">${esc(it.slice(0, 8))}</text>`,
      ));
    }
  }
  return `<svg xmlns="http://www.w3.org/2000/svg" width="${w}" height="${h}" viewBox="0 0 ${w} ${h}">${parts.join('')}</svg>`;
}

// ── sparklines in .xlsx (Excel 2010 x14 extension) ─────────────────────

const SPARK_EXT_URI = '{05C60535-1F16-4fd2-B633-F4F36F0B64E0}';
const argb = (c: string) => 'FF' + c.replace('#', '').toUpperCase().padStart(6, '0');

/** The worksheet <ext> that makes Excel draw these sparklines. Formulas point at `sheetRef` (already quoted). */
export function sparklineExtXml(sparks: Sparkline[], sheetRef: string, a1: (r: number, c: number) => string): string {
  const groups = sparks.map(sp => {
    const color = argb(sp.color ?? '#376092');
    const attrs = [
      sp.type === 'column' ? 'type="column"' : sp.type === 'winloss' ? 'type="stacked"' : '',
      'displayEmptyCellsAs="gap"',
      sp.high ? 'high="1"' : '', sp.low ? 'low="1"' : '', sp.markers ? 'markers="1"' : '',
      sp.first ? 'first="1"' : '', sp.last ? 'last="1"' : '', sp.axis ? 'displayXAxis="1"' : '',
      sp.type !== 'line' || sp.high || sp.low || sp.negative ? 'negative="1"' : '',
    ].filter(Boolean).join(' ');
    const ref = `${sheetRef}!${a1(sp.data.r1, sp.data.c1)}:${a1(sp.data.r2, sp.data.c2)}`;
    return `<x14:sparklineGroup ${attrs}>`
      + `<x14:colorSeries rgb="${color}"/><x14:colorNegative rgb="FFDC2626"/><x14:colorAxis rgb="FF000000"/><x14:colorMarkers rgb="${color}"/>`
      + `<x14:colorFirst rgb="${color}"/><x14:colorLast rgb="${color}"/><x14:colorHigh rgb="FF16A34A"/><x14:colorLow rgb="FFDC2626"/>`
      + `<x14:sparklines><x14:sparkline><xm:f>${esc(ref)}</xm:f><xm:sqref>${a1(sp.at.r, sp.at.c).replace(/\$/g, '')}</xm:sqref></x14:sparkline></x14:sparklines>`
      + `</x14:sparklineGroup>`;
  }).join('');
  return `<ext uri="${SPARK_EXT_URI}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main">`
    + `<x14:sparklineGroups xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main">${groups}</x14:sparklineGroups></ext>`;
}

/** Add a sparkline <ext> to a worksheet's XML, inside its <extLst> (made if missing, always the last element). */
export function addExtToWorksheetXml(xml: string, ext: string): string {
  if (/<extLst>/.test(xml)) return xml.replace(/<\/extLst>/, ext + '</extLst>');
  return xml.replace(/<\/worksheet>\s*$/, `<extLst>${ext}</extLst></worksheet>`);
}

/**
 * Sparklines saved in an .xlsx worksheet (Excel's x14 sparkline extension) → MeeBI sparklines.
 * Ones that read another sheet's cells are left out (a sparkline here draws cells of its own sheet).
 */
export function parseSparklines(sheetXml: string, sheetName: string, makeId: () => string): Sparkline[] {
  const out: Sparkline[] = [];
  if (!sheetXml.includes('sparklineGroup')) return out;
  const unq = (t: string) => t.replace(/&apos;/g, "'").replace(/&quot;/g, '"').replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&amp;/g, '&');
  for (const g of sheetXml.matchAll(/<(?:x14:)?sparklineGroup\b([^>]*)>([\s\S]*?)<\/(?:x14:)?sparklineGroup>/g)) {
    const attrs = g[1], body = g[2];
    const flag = (n: string) => new RegExp(`\\b${n}="(1|true)"`).test(attrs);
    const kind = /\btype="([^"]+)"/.exec(attrs)?.[1];
    const type: Sparkline['type'] = kind === 'column' ? 'column' : kind === 'stacked' ? 'winloss' : 'line';
    const rgb = /<(?:x14:)?colorSeries\b[^>]*\brgb="([0-9A-Fa-f]{6,8})"/.exec(body)?.[1];
    const color = rgb ? '#' + rgb.slice(-6).toLowerCase() : undefined;
    for (const sp of body.matchAll(/<(?:x14:)?sparkline\b[^>]*>([\s\S]*?)<\/(?:x14:)?sparkline>/g)) {
      const f = unq(/<xm:f>([\s\S]*?)<\/xm:f>/.exec(sp[1])?.[1] ?? '').trim();
      const at = parseRange(unq(/<xm:sqref>([\s\S]*?)<\/xm:sqref>/.exec(sp[1])?.[1] ?? '').trim());
      const bang = f.lastIndexOf('!');
      const sheet = bang >= 0 ? f.slice(0, bang).replace(/^'|'$/g, '').replace(/''/g, "'") : sheetName;
      const data = parseRange((bang >= 0 ? f.slice(bang + 1) : f).replace(/\$/g, ''));
      if (!data || !at || sheet.toLowerCase() !== sheetName.toLowerCase()) continue;
      out.push({
        id: makeId(), type, data, at: { r: at.r1, c: at.c1 },
        ...(color ? { color } : {}),
        ...(flag('high') ? { high: true } : {}), ...(flag('low') ? { low: true } : {}), ...(flag('markers') ? { markers: true } : {}),
        ...(flag('first') ? { first: true } : {}), ...(flag('last') ? { last: true } : {}),
        ...(flag('negative') && type === 'line' ? { negative: true } : {}), ...(flag('displayXAxis') ? { axis: true } : {}),
      });
    }
  }
  return out;
}
