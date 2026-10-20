// Printed pages of a sheet: paper sizes, margins, the print range, and where
// the pages break (automatic breaks where a page fills up, plus the manual
// breaks of Page Layout > Breaks). Used by printing, the print preview and
// View > Page Break Preview.

import type { PageSetup, Range, Sheet } from './types';
import { usedExtent, DEFAULT_COL_WIDTH, DEFAULT_ROW_HEIGHT } from './workbook';

/** Paper sizes in CSS pixels (96 per inch). */
export const PAPER = { a4: { w: 794, h: 1123, label: 'A4' }, letter: { w: 816, h: 1056, label: 'Letter' }, legal: { w: 816, h: 1344, label: 'Legal' }, a3: { w: 1123, h: 1587, label: 'A3' } } as const;
export const MARGINS = { normal: 72, narrow: 36, wide: 96 } as const;

export type FullPageSetup = Required<Omit<PageSetup, 'area' | 'header' | 'footer' | 'rowBreaks' | 'colBreaks'>> & Pick<PageSetup, 'area' | 'header' | 'footer' | 'rowBreaks' | 'colBreaks'>;

export function defaultPageSetup(): FullPageSetup {
  return {
    orientation: 'portrait', paper: 'a4', margins: 'normal', fit: 'width',
    gridlines: false, headings: false, repeatRows: 0, center: false, area: undefined,
    pageNumberFormat: 'decimal', startPageNumber: 1, splitRomanCount: 1,
    showHeaderFileName: true, showFooterLogo: true,
  };
}

export function pageSetupOf(sheet: Sheet): FullPageSetup {
  return { ...defaultPageSetup(), ...sheet.pageSetup };
}

/** What prints: the print area, or everything used on the sheet. */
export function printRange(sheet: Sheet): Range {
  if (sheet.pageSetup?.area) return sheet.pageSetup.area;
  const ext = usedExtent(sheet);
  let r2 = Math.max(0, ext.rows - 1), c2 = Math.max(0, ext.cols - 1);
  for (const m of sheet.merges) { r2 = Math.max(r2, m.r2); c2 = Math.max(c2, m.c2); }
  return { r1: 0, c1: 0, r2, c2 };
}

/** Printable page content width in CSS pixels. */
export function pageContentWidth(ps: FullPageSetup) {
  const paper = PAPER[ps.paper];
  return (ps.orientation === 'landscape' ? paper.h : paper.w) - 2 * MARGINS[ps.margins];
}

export function pageContentHeight(ps: FullPageSetup) {
  const paper = PAPER[ps.paper];
  return (ps.orientation === 'landscape' ? paper.w : paper.h) - 2 * MARGINS[ps.margins];
}

export interface PageBreak { at: number; manual: boolean }
/** One printed page: the rows and columns on it, numbered down then over (Excel's default order). */
export interface PrintPage { n: number; r1: number; r2: number; c1: number; c2: number }
export interface PageLayout { area: Range; scale: number; rowBreaks: PageBreak[]; colBreaks: PageBreak[]; pages: PrintPage[] }

/**
 * Where a run of rows or columns breaks into pages: at each manual break, and
 * wherever the next one would not fit. `reserve` is room kept on every page
 * after the first (repeated heading rows).
 */
export function splitAxis(a1: number, a2: number, size: (i: number) => number, avail: number, manual: Iterable<number>, reserve = 0): PageBreak[] {
  const man = new Set(manual);
  const out: PageBreak[] = [];
  let used = 0, content = false;
  for (let i = a1; i <= a2; i++) {
    if (i > a1 && man.has(i)) { out.push({ at: i, manual: true }); used = reserve; content = false; }
    const s = size(i);
    if (s <= 0) continue;
    if (content && used + s > avail) { out.push({ at: i, manual: false }); used = reserve; content = false; }
    used += s;
    content = true;
  }
  return out;
}

/** Split the print range into pages. `hiddenRows` are rows a filter hides (they don't print). */
export function paginate(sheet: Sheet, hiddenRows?: Set<number>): PageLayout {
  const ps = pageSetupOf(sheet);
  const area = printRange(sheet);
  const colW = (c: number) => (sheet.hiddenCols[c] ? 0 : sheet.colWidths[c] ?? DEFAULT_COL_WIDTH);
  const rowH = (r: number) => (sheet.hiddenRows[r] || hiddenRows?.has(r) ? 0 : sheet.rowHeights[r] ?? DEFAULT_ROW_HEIGHT);
  let total = ps.headings ? 40 : 0;
  for (let c = area.c1; c <= area.c2; c++) total += colW(c);
  const availW = pageContentWidth(ps), availH = pageContentHeight(ps);
  const scale = ps.fit === 'width' && total > 0 ? Math.min(1, availW / total) : 1;
  const inArea = (list: number[] | undefined, lo: number, hi: number) => (list ?? []).filter(b => b > lo && b <= hi);
  const colBreaks = splitAxis(area.c1, area.c2, colW, ps.fit === 'width' ? Infinity : availW / scale - (ps.headings ? 40 : 0), inArea(ps.colBreaks, area.c1, area.c2));
  let reserve = ps.headings ? DEFAULT_ROW_HEIGHT : 0;
  for (let r = area.r1; r < area.r1 + ps.repeatRows && r <= area.r2; r++) reserve += rowH(r);
  const rowBreaks = splitAxis(area.r1, area.r2, rowH, availH / scale - (ps.headings ? DEFAULT_ROW_HEIGHT : 0), inArea(ps.rowBreaks, area.r1, area.r2), reserve);
  const bands = (lo: number, hi: number, br: PageBreak[]) => {
    const starts = [lo, ...br.map(b => b.at)];
    return starts.map((s, i) => [s, i + 1 < starts.length ? starts[i + 1] - 1 : hi] as const);
  };
  const pages: PrintPage[] = [];
  for (const [c1, c2] of bands(area.c1, area.c2, colBreaks)) for (const [r1, r2] of bands(area.r1, area.r2, rowBreaks)) pages.push({ n: pages.length + 1, r1, r2, c1, c2 });
  return { area, scale, rowBreaks, colBreaks, pages };
}

// ── manual breaks (Page Layout > Breaks) ──────────────────────────────────

const withBreak = (list: number[] | undefined, at: number) => [...new Set([...(list ?? []), at])].sort((a, b) => a - b);
const without = (list: number[] | undefined, at: number) => { const l = (list ?? []).filter(b => b !== at); return l.length ? l : undefined; };

/**
 * Insert Page Break at the active cell, like Excel: above its row and left of
 * its column; only a row break in column A, only a column break in row 1.
 */
export function insertPageBreak(ps: PageSetup | undefined, at: { r: number; c: number }): PageSetup {
  const out: PageSetup = { ...ps };
  if (at.r > 0) out.rowBreaks = withBreak(ps?.rowBreaks, at.r);
  if (at.c > 0) out.colBreaks = withBreak(ps?.colBreaks, at.c);
  return out;
}

/** Remove Page Break: the manual breaks above and left of the active cell. */
export function removePageBreak(ps: PageSetup | undefined, at: { r: number; c: number }): PageSetup {
  return { ...ps, rowBreaks: without(ps?.rowBreaks, at.r), colBreaks: without(ps?.colBreaks, at.c) };
}

/** Reset All Page Breaks. */
export function resetPageBreaks(ps: PageSetup | undefined): PageSetup {
  return { ...ps, rowBreaks: undefined, colBreaks: undefined };
}

export function hasManualBreak(ps: PageSetup | undefined, at: { r: number; c: number }): boolean {
  return !!ps?.rowBreaks?.includes(at.r) || !!ps?.colBreaks?.includes(at.c);
}

/**
 * Drag a break in Page Break Preview: the break at `from` (manual, or an
 * automatic one, which becomes manual like in Excel) moves to `to`. Dragging
 * it to the edge of the print range (or onto another break) removes it.
 */
export function moveBreak(ps: PageSetup | undefined, axis: 'row' | 'col', from: number, to: number, area: Range): PageSetup {
  const key = axis === 'row' ? 'rowBreaks' : 'colBreaks';
  const lo = axis === 'row' ? area.r1 : area.c1, hi = axis === 'row' ? area.r2 : area.c2;
  let list = without(ps?.[key], from);
  if (to > lo && to <= hi) list = withBreak(list, to);
  return { ...ps, [key]: list };
}
