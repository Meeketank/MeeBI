// Find table-shaped blocks in a sheet: contiguous regions with a header row.
// Handles report-style sheets (title rows, blank separators, several tables
// on one sheet, trailing "Total" rows).

import type { Sheet, Range, Raw } from '../engine/types';
import { currentRegion, shownHeading } from '../engine/workbook';
import { isDateFormat } from '../engine/format';

const blank = (v: Raw | undefined) => v === null || v === undefined || v === '';

export interface DetectedTable {
  range: Range;
  title?: string;
  /** column names made from two heading rows ("Apr-26 Utilisation"), when the lower row alone repeats itself */
  headers?: string[];
}

/** A number shown as a date (Jan-24) or a plain year (2024) reads as a heading, like a word does. */
function labelNumber(sheet: Sheet, r: number, c: number, v: number): boolean {
  if (Number.isInteger(v) && v >= 1900 && v <= 2100) return true;
  const nf = sheet.styles[`${r}:${c}`]?.nf ?? sheet.colStyles[c]?.nf;
  return !!nf && isDateFormat(nf);
}

function isHeaderRow(sheet: Sheet, r: number, c1: number, c2: number): boolean {
  const row = sheet.rows[r] ?? [];
  let filled = 0, text = 0, words = 0;
  for (let c = c1; c <= c2; c++) {
    const v = row[c];
    if (blank(v)) continue;
    filled++;
    if (typeof v === 'string' && !String(v).startsWith('=')) { text++; words++; }
    else if (typeof v === 'number' && labelNumber(sheet, r, c, v)) text++;
  }
  const width = c2 - c1 + 1;
  if (width === 1) return filled === 1 && words === 1;
  // month or year headings (Apr-24, May-24 … or 2023, 2024) count once a real word sits beside them
  return filled >= Math.max(2, Math.ceil(width * 0.5)) && words > 0 && text >= filled * 0.8;
}

/** A row of headings only (text, at least two of them, no figures) over the columns c1..c2. */
function subHeadings(sheet: Sheet, r: number, c1: number, c2: number): boolean {
  const row = sheet.rows[r] ?? [];
  let text = 0;
  for (let c = c1; c <= c2; c++) {
    const v = row[c];
    if (blank(v)) continue;
    if (typeof v !== 'string' || v.startsWith('=')) return false;
    text++;
  }
  return text >= 2;
}

function rowFilledCount(sheet: Sheet, r: number, c1: number, c2: number) {
  const row = sheet.rows[r] ?? [];
  let n = 0;
  for (let c = c1; c <= c2; c++) if (!blank(row[c])) n++;
  return n;
}

const overlaps = (a: Range, b: Range) => a.r1 <= b.r2 && b.r1 <= a.r2 && a.c1 <= b.c2 && b.c1 <= a.c2;

/** The rows of a block that a table already there doesn't cover (a totals line under an Excel table, say). */
function freeBands(region: Range, exclude: Range[]): Range[] {
  const hits = exclude.filter(e => overlaps(e, region)).sort((a, b) => a.r1 - b.r1);
  if (!hits.length) return [region];
  const out: Range[] = [];
  let r = region.r1;
  for (const e of hits) {
    if (e.r1 > r) out.push({ ...region, r1: r, r2: e.r1 - 1 });
    r = Math.max(r, e.r2 + 1);
  }
  if (r <= region.r2) out.push({ ...region, r1: r });
  return out;
}

/**
 * Finds every table on a sheet, the way a person reading it would: blocks of
 * cells with blank rows or columns around them, each with its heading row
 * found below any title or note lines, and with notes or totals under the data
 * left out. A block can hold several tables (stacked, or lists side by side).
 * Formulas are read by the value they show when the sheet passed in has them.
 */
export function detectTables(sheet: Sheet, exclude: Range[] = []): DetectedTable[] {
  const found: DetectedTable[] = [];
  const taken: Range[] = [...exclude];
  const maxRows = Math.min(sheet.rows.length, 1_000_000);
  for (let r = 0; r < maxRows; r++) {
    const row = sheet.rows[r];
    if (!row) continue;
    for (let c = 0; c < row.length; c++) {
      if (blank(row[c])) continue;
      const inside = taken.find(t => r >= t.r1 && r <= t.r2 && c >= t.c1 && c <= t.c2);
      if (inside) { c = inside.c2; continue; }   // skip the rest of a table already found
      const region = currentRegion(sheet, r, c);
      taken.push(region);
      for (const part of freeBands(region, exclude)) found.push(...tablesIn(sheet, part));
    }
  }
  return found;
}

/** The tables inside one block of touching cells. */
function tablesIn(sheet: Sheet, region: Range): DetectedTable[] {
  const found: DetectedTable[] = [];
  const width = region.c2 - region.c1 + 1;
  if (region.r2 - region.r1 < 1) return found;           // need header + ≥1 data row
  // skip title rows (a single filled cell spanning a wide region)
  let h = region.r1;
  let title: string | undefined;
  while (h < region.r2 && width > 1 && rowFilledCount(sheet, h, region.c1, region.c2) === 1 && !isHeaderRow(sheet, h, region.c1, region.c2)) {
    const t = (sheet.rows[h] ?? []).slice(region.c1, region.c2 + 1).find(v => !blank(v));
    title = title ?? (t !== undefined && !String(t).startsWith('=') ? String(t) : undefined);
    h++;
  }
  let header = -1;
  for (let k = h; k <= Math.min(h + 3, region.r2 - 1); k++) {
    if (isHeaderRow(sheet, k, region.c1, region.c2)) { header = k; break; }
  }
  if (header < 0) return found;
  // a band of merged group names ("Consolidated" over three columns) with the real headings under it
  if (header + 2 <= region.r2 && (sheet.merges ?? []).some(m => m.r1 === header && m.r2 === header && m.c2 > m.c1 && m.c1 > region.c1 && m.c1 <= region.c2) && subHeadings(sheet, header + 1, region.c1 + 1, region.c2)) {
    let figures = false;
    for (let r = header + 2; r <= Math.min(region.r2, header + 7) && !figures; r++) for (let c = region.c1 + 1; c <= region.c2; c++) if (typeof sheet.rows[r]?.[c] === 'number') { figures = true; break; }
    if (figures) header++;
  }
  // trim columns without a header and without data at the edges
  let c1 = region.c1, c2 = region.c2;
  while (c1 < c2 && blank(sheet.rows[header]?.[c1]) && colEmpty(sheet, c1, header + 1, region.r2)) c1++;
  while (c2 > c1 && blank(sheet.rows[header]?.[c2]) && colEmpty(sheet, c2, header + 1, region.r2)) c2--;
  // lists kept side by side (a sheet of drop-down choices) are separate tables
  const lists = sideBySideLists(sheet, header, region.r2, c1, c2);
  if (lists) {
    // each list is named by its heading (Instruments, Currency); a group of lists by the block's title
    lists.forEach((d, i) => found.push({ range: d.range, title: d.title ?? (i === 0 ? title : undefined) }));
    return found;
  }
  // a second table stacked right under the first, with no blank row between
  // ("Name" list, then "Age" with numbers) starts at its own heading
  const starts = [header, ...stackedHeadings(sheet, header, region.r2, c1, c2)];
  const band = bandHeadings(sheet, header, c1, c2, region.r1);
  starts.forEach((h0, i) => {
    const end = trimTail(sheet, h0, i + 1 < starts.length ? starts[i + 1] - 1 : region.r2, c1, c2);
    found.push({ range: { r1: h0, c1, r2: end, c2 }, title: i === 0 ? title : undefined, ...(i === 0 && band ? { headers: band } : {}) });
  });
  return found;
}

/** A heading cell as it reads: text, or a month or year number as it shows. */
function headingText(sheet: Sheet, r: number, c: number): string {
  const v = sheet.rows[r]?.[c];
  if (blank(v)) return '';
  if (typeof v === 'number') {
    const nf = sheet.styles[`${r}:${c}`]?.nf ?? sheet.colStyles[c]?.nf;
    return nf && isDateFormat(nf) ? shownHeading(v, nf) : String(v);
  }
  return typeof v === 'string' && v.startsWith('=') ? '' : String(v).replace(/\s+/g, ' ').trim();
}

/** "@" over a figure means its rate ("Utilisation @ Interest"), so a heading of just "@" is the rate. */
const atRate = (h: string) => h.replace(/(^|\s)@(\s|$)/g, '$1Rate$2').trim();

/**
 * Report headings in two rows: a band row naming groups ("Apr-26", "Term loan"),
 * each over the same few columns ("Utilisation", "@", "Interest"). When the
 * lower row repeats itself or has gaps, each column is named by both
 * ("Apr-26 Utilisation"), the band read across merged cells or carried right
 * until the next group starts.
 */
function bandHeadings(sheet: Sheet, header: number, c1: number, c2: number, top: number): string[] | undefined {
  const lower: string[] = [];
  for (let c = c1; c <= c2; c++) lower.push(headingText(sheet, header, c));
  const said = lower.filter(Boolean).map(x => x.toLowerCase());
  const repeats = said.length !== new Set(said).size;
  const gaps = lower.some(x => !x);
  const ats = lower.some(x => /(^|\s)@(\s|$)/.test(x));
  if (!repeats && !gaps && !ats) return undefined;
  const b = header - 1;
  const bandLabels: string[] = [];
  if (b >= top) {
    let cur = '', seen = 0;
    for (let c = c1; c <= c2; c++) {
      const m = (sheet.merges ?? []).find(g => g.r1 <= b && g.r2 >= b && g.c1 <= c && g.c2 >= c);
      const own = headingText(sheet, b, m ? m.c1 : c);
      if (own) { if (own !== cur || !m || c === m.c1) seen++; cur = own; }
      else if (m) cur = '';
      bandLabels.push(cur);
    }
    // a band names groups: a few labels over many columns, not a heading row of its own
    if (!seen || seen > (c2 - c1 + 1) * 0.7) bandLabels.length = 0;
  }
  if (!bandLabels.length && !ats) return undefined;
  const names = lower.map((h, i) => {
    const g = bandLabels[i] ?? '';
    const name = g && h && g.toLowerCase() !== h.toLowerCase() ? `${g} ${h}` : h || g;
    return atRate(name);
  });
  return names.some((n, i) => n !== lower[i]) ? names : undefined;
}

/**
 * Lines under the data that are not records: a totals line (by its label, or a
 * lone sum under one column of a wide table) and a note or source line.
 */
function trimTail(sheet: Sheet, h0: number, end: number, c1: number, c2: number): number {
  const width = c2 - c1 + 1;
  // how full a record usually is, from the first rows
  const counts: number[] = [];
  for (let r = h0 + 1; r <= Math.min(end, h0 + 400); r++) counts.push(rowFilledCount(sheet, r, c1, c2));
  counts.sort((a, b) => a - b);
  const typical = counts[Math.floor(counts.length / 2)] ?? 0;
  for (let guard = 0; guard < 5 && end > h0 + 1; guard++) {
    const row = sheet.rows[end] ?? [];
    const f = rowFilledCount(sheet, end, c1, c2);
    if (!f) { end--; continue; }
    const label = row.slice(c1, Math.min(c2, c1 + 2) + 1).find(v => typeof v === 'string' && !v.startsWith('='));
    // a line labelled as a total is one only when its figures add up the rows above (or it has none):
    // a store called "Total Wine" with its own sales is a record
    const sums = sumRow(sheet, end, h0, c1, c2);
    if (typeof label === 'string' && TOTAL.test(label) && sums !== false) { end--; continue; }
    const only = f === 1 ? row.slice(c1, c2 + 1).find(v => !blank(v)) : undefined;
    if (width >= 3 && typeof only === 'string' && !only.startsWith('=') && (NOTE.test(only) || only.trim().split(/\s+/).length >= 4)) { end--; continue; }
    // a lone figure under a wide table is its total only when it is the column added up
    if (width >= 4 && typical >= 4 && f <= Math.max(1, Math.floor(typical * 0.2)) && (sums === true || (sums === null && !row.slice(c1, c2 + 1).some(v => typeof v === 'number')))) { end--; continue; }
    break;
  }
  return end;
}

/**
 * A block whose columns are each a list of its own: every column filled from
 * its heading down without a gap and then empty, the lists of clearly different
 * lengths. Neighbouring columns of the same length stay together.
 */
function sideBySideLists(sheet: Sheet, header: number, end: number, c1: number, c2: number): DetectedTable[] | null {
  if (c2 <= c1 || end - header < 2) return null;
  const lens: number[] = [];
  for (let c = c1; c <= c2; c++) {
    if (blank(sheet.rows[header]?.[c])) return null;
    let r = header + 1;
    while (r <= end && !blank(sheet.rows[r]?.[c])) r++;
    if (!colEmpty(sheet, c, r, end)) return null;
    lens.push(r - header - 1);
  }
  const max = Math.max(...lens), min = Math.min(...lens);
  if (!min || new Set(lens).size < 2 || max - min < Math.max(3, Math.ceil(max * 0.25))) return null;
  // a table whose first (key) column runs to the end, with later columns not filled in yet, is still one table
  if (lens[0] === max) return null;
  const out: Range[] = [], names: (string | undefined)[] = [];
  for (let i = 0; i < lens.length;) {
    let j = i;
    while (j + 1 < lens.length && lens[j + 1] === lens[i]) j++;
    out.push({ r1: header, c1: c1 + i, r2: header + lens[i], c2: c1 + j });
    names.push(i === j ? String(sheet.rows[header]?.[c1 + i] ?? '').trim() || undefined : undefined);
    i = j + 1;
  }
  return out.map((range, k) => ({ range, title: names[k] }));
}

const TOTAL = /^\s*(grand\s+)?(sub)?totals?\b/i;

/**
 * Does row r add up the rows above it (h0+1 … r-1)? true when every figure in it equals its column's
 * sum (a formula counts as its result), false when one does not, null when the row has no figures.
 */
export function sumRow(sheet: Sheet, r: number, h0: number, c1: number, c2: number): boolean | null {
  const row = sheet.rows[r] ?? [];
  let figures = 0;
  for (let c = c1; c <= c2; c++) {
    const v = row[c];
    if (typeof v === 'string' && v.startsWith('=')) { if (/^=\s*(SUM|SUBTOTAL|AGGREGATE)\s*\(/i.test(v)) { figures++; continue; } return false; }
    if (typeof v !== 'number') continue;
    figures++;
    let sum = 0, count = 0;
    for (let k = h0 + 1; k < r; k++) { const x = sheet.rows[k]?.[c]; if (typeof x === 'number') { sum += x; count++; } }
    const near = (a: number) => Math.abs(a - v) <= Math.max(1e-6, Math.abs(a) * 1e-6);
    // a totals line can also show an average (a margin %) under some columns
    if (count < 2 || !(near(sum) || near(sum / count))) return false;
  }
  return figures ? true : null;
}
const NOTE = /^\s*(\*|#|note|notes|source|nb|n\.b\.|remarks?|disclaimer|prepared by|as on|as at|all (figures|amounts)|figures in|amounts? in)\b/i;
const NOT_A_HEADING = /^(n\/?a|na|-+|\u2014|nil|none|null|tbd|pending|unknown|#.*)$/i;

/** Kind of the filled cells in one column over a run of rows: mostly numbers, mostly text, or a mix. */
function colKind(sheet: Sheet, c: number, r1: number, r2: number): 'num' | 'text' | 'mixed' | 'empty' {
  let n = 0, t = 0, all = 0;
  for (let r = r1; r <= r2; r++) {
    const v = sheet.rows[r]?.[c];
    if (blank(v)) continue;
    all++;
    if (typeof v === 'number') n++; else if (typeof v === 'string' && !v.startsWith('=')) t++;
  }
  if (!all) return 'empty';
  return n >= all * 0.8 ? 'num' : t >= all * 0.8 ? 'text' : 'mixed';
}

/**
 * Rows inside one block that are really the heading of another table placed
 * directly underneath: an all-text row where the rows above had numbers (or, in a
 * one-column list, text) and the rows below turn to numbers.
 */
export function stackedHeadings(sheet: Sheet, header: number, end: number, c1: number, c2: number): number[] {
  const out: number[] = [];
  const width = c2 - c1 + 1;
  let start = header;
  for (let r = header + 2; r < end; r++) {
    const row = sheet.rows[r] ?? [];
    let filled = 0, text = 0;
    for (let c = c1; c <= c2; c++) {
      const v = row[c];
      if (blank(v)) continue;
      filled++;
      if (typeof v === 'string' && !v.startsWith('=') && !TOTAL.test(v) && !NOT_A_HEADING.test(v.trim()) && v.length <= 60) text++;
    }
    if (!filled || text !== filled || !isHeaderRow(sheet, r, c1, c2)) continue;
    // the next row must already hold a number under one of the headings
    const next = sheet.rows[r + 1] ?? [];
    let numNext = false;
    for (let c = c1; c <= c2; c++) if (typeof next[c] === 'number' && !blank(row[c])) { numNext = true; break; }
    if (!numNext) continue;
    const below = Math.min(end, r + 50), above1 = start + 1, above2 = r - 1;
    let flips = 0, numAbove = 0, textOverNum = 0;
    for (let c = c1; c <= c2; c++) {
      if (blank(row[c])) continue;
      const a = colKind(sheet, c, above1, above2), b = colKind(sheet, c, r + 1, below);
      if (b !== 'num') continue;
      flips++;
      if (a === 'num') { numAbove++; textOverNum++; }
      else if (a === 'text' && width === 1) textOverNum++;
    }
    if (!flips) continue;
    // a one-column list: text turning into numbers, or a word heading a new run of numbers
    if (width === 1 ? textOverNum > 0 && (below - r >= 2) : numAbove > 0 && textOverNum >= Math.max(1, Math.ceil(flips * 0.5))) {
      out.push(r);
      start = r;
    }
  }
  return out;
}

function colEmpty(sheet: Sheet, c: number, r1: number, r2: number) {
  for (let r = r1; r <= r2; r++) if (!blank(sheet.rows[r]?.[c])) return false;
  return true;
}
