// Grid geometry: prefix sums of row heights / column widths (hidden = 0) with
// binary search lookups, plus AutoFilter row hiding.

import type { Sheet, Value, FilterCriterion } from '../../engine/types';
import { isError } from '../../engine/types';
import { DEFAULT_COL_WIDTH, DEFAULT_ROW_HEIGHT, getStyle } from '../../engine/workbook';
import { formatValue } from '../../engine/format';
import { makeConditionTest } from '../../engine/model';

export const HEADER_W = 48;
export const HEADER_H = 24;

export interface Axis {
  count: number;
  pos: Float64Array;          // pos[i] = start of i; pos[count] = total
  size(i: number): number;
  indexAt(x: number): number;  // index containing coordinate x (clamped)
  total: number;
}

function makeAxis(count: number, sizeOf: (i: number) => number): Axis {
  const pos = new Float64Array(count + 1);
  for (let i = 0; i < count; i++) pos[i + 1] = pos[i] + sizeOf(i);
  const total = pos[count];
  return {
    count, pos, total,
    size: i => (i < count ? pos[i + 1] - pos[i] : DEFAULT_ROW_HEIGHT),
    indexAt(x: number) {
      if (x <= 0) return 0;
      if (x >= total) return count - 1;
      let lo = 0, hi = count - 1;
      while (lo < hi) {
        const mid = (lo + hi + 1) >> 1;
        if (pos[mid] <= x) lo = mid; else hi = mid - 1;
      }
      return lo;
    },
  };
}

export function colAxis(sheet: Sheet, zoom = 1): Axis {
  return makeAxis(sheet.colCount, c => (sheet.hiddenCols[c] ? 0 : (sheet.colWidths[c] ?? DEFAULT_COL_WIDTH) * zoom));
}

export function rowAxis(sheet: Sheet, hidden: Set<number>, zoom = 1): Axis {
  return makeAxis(sheet.rowCount, r => (sheet.hiddenRows[r] || hidden.has(r) ? 0 : (sheet.rowHeights[r] ?? DEFAULT_ROW_HEIGHT) * zoom));
}

export function displayText(sheet: Sheet, r: number, c: number, v: Value): string {
  return formatValue(v, getStyle(sheet, r, c)?.nf).text;
}

export function criterionTest(crit: FilterCriterion): (v: Value, text: string) => boolean {
  if (crit.kind === 'values') {
    const set = new Set(crit.values);
    return (_v, text) => set.has(text);
  }
  const t = makeConditionTest(crit.op, crit.value, crit.value2);
  return v => t(isError(v) ? null : v);
}

/** Rows hidden by the sheet's AutoFilter. */
export function filterHiddenRows(sheet: Sheet, getValue: (r: number, c: number) => Value): Set<number> {
  const hidden = new Set<number>();
  const f = sheet.filter;
  if (!f) return hidden;
  const entries = Object.entries(f.criteria);
  if (!entries.length) return hidden;
  const tests = entries.map(([c, crit]) => ({ c: +c, test: criterionTest(crit) }));
  for (let r = f.range.r1 + 1; r <= f.range.r2; r++) {
    for (const { c, test } of tests) {
      const v = getValue(r, c);
      if (!test(v, displayText(sheet, r, c, v))) { hidden.add(r); break; }
    }
  }
  return hidden;
}
