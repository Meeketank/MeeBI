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
  const inTaken = (r: number, c: number) => taken.some(t => r >= t.r1 && r <= t.r2 && c >= t.c1 && c <= t.c2);
  const maxRows = Math.min(sheet.rows.length, 1_000_000);
  for (let r = 0; r < maxRows; r++) {
    const row = sheet.rows[r];
    if (!row) continue;
    for (let c = 0; c < row.length; c++) {
      if (blank(row[c]) || inTaken(r, c)) continue;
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
      // drop a trailing totals row
      let end = region.r2;
      const first = sheet.rows[end]?.[c1];
      if (end > header + 1 && typeof first === 'string' && /^\s*(grand\s+)?(sub)?totals?\b/i.test(first)) end--;
      found.push({ range: { r1: header, c1, r2: end, c2 }, title });
    }
  }
  return found;
}

function colEmpty(sheet: Sheet, c: number, r1: number, r2: number) {
  for (let r = r1; r <= r2; r++) if (!blank(sheet.rows[r]?.[c])) return false;
  return true;
}
