// Find table-shaped blocks in a sheet: contiguous regions with a header row.
// Handles report-style sheets (title rows, blank separators, several tables
// on one sheet, trailing "Total" rows).

import type { Sheet, Range, Raw } from '../engine/types';
import { currentRegion } from '../engine/workbook';

const blank = (v: Raw | undefined) => v === null || v === undefined || v === '';

export interface DetectedTable { range: Range; title?: string }

function isHeaderRow(sheet: Sheet, r: number, c1: number, c2: number): boolean {
  const row = sheet.rows[r] ?? [];
  let filled = 0, text = 0;
  for (let c = c1; c <= c2; c++) {
    const v = row[c];
    if (blank(v)) continue;
    filled++;
    if (typeof v === 'string' && !String(v).startsWith('=')) text++;
  }
  const width = c2 - c1 + 1;
  if (width === 1) return filled === 1 && text === 1;
  return filled >= Math.max(2, Math.ceil(width * 0.5)) && text >= filled * 0.8;
}

function rowFilledCount(sheet: Sheet, r: number, c1: number, c2: number) {
  const row = sheet.rows[r] ?? [];
  let n = 0;
  for (let c = c1; c <= c2; c++) if (!blank(row[c])) n++;
  return n;
}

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
      const width = region.c2 - region.c1 + 1;
      if (region.r2 - region.r1 < 1) continue;           // need header + ≥1 data row
      // skip title rows (a single filled cell spanning a wide region)
      let h = region.r1;
      let title: string | undefined;
      while (h < region.r2 && width > 1 && rowFilledCount(sheet, h, region.c1, region.c2) === 1 && !isHeaderRow(sheet, h, region.c1, region.c2)) {
        const t = (sheet.rows[h] ?? []).slice(region.c1, region.c2 + 1).find(v => !blank(v));
        title = title ?? (t !== undefined ? String(t) : undefined);
        h++;
      }
      let header = -1;
      for (let k = h; k <= Math.min(h + 3, region.r2 - 1); k++) {
        if (isHeaderRow(sheet, k, region.c1, region.c2)) { header = k; break; }
      }
      if (header < 0) continue;
      // trim columns without a header and without data at the edges
      let c1 = region.c1, c2 = region.c2;
      while (c1 < c2 && blank(sheet.rows[header]?.[c1]) && colEmpty(sheet, c1, header + 1, region.r2)) c1++;
      while (c2 > c1 && blank(sheet.rows[header]?.[c2]) && colEmpty(sheet, c2, header + 1, region.r2)) c2--;
      // a second table stacked right under the first, with no blank row between
      // ("Name" list, then "Age" with numbers) starts at its own heading
      const starts = [header, ...stackedHeadings(sheet, header, region.r2, c1, c2)];
      starts.forEach((h0, i) => {
        // drop a trailing totals row
        let end = i + 1 < starts.length ? starts[i + 1] - 1 : region.r2;
        const first = sheet.rows[end]?.[c1];
        if (end > h0 + 1 && typeof first === 'string' && TOTAL.test(first)) end--;
        found.push({ range: { r1: h0, c1, r2: end, c2 }, title: i === 0 ? title : undefined });
      });
    }
  }
  return found;
}

const TOTAL = /^\s*(grand\s+)?(sub)?totals?\b/i;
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
