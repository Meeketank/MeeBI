// Grid geometry: prefix sums of row heights / column widths (hidden = 0) with
// binary search lookups, plus AutoFilter row hiding.

import type { Sheet, Value, FilterCriterion } from '../../engine/types';
import { isError } from '../../engine/types';
import { DEFAULT_COL_WIDTH, DEFAULT_ROW_HEIGHT, getStyle } from '../../engine/workbook';
import { formatValue } from '../../engine/format';
import { makeConditionTest } from '../../engine/model';

export const HEADER_W = 48;
export const HEADER_H = 24;

/** Width of the row-number column: wide enough for the longest row number the sheet can show
 * (row 10,000,000 needs eight digits), so numbers are never cut off. */
export function rowHeaderWidth(rowCount: number, zoom: number): number {
  const digits = String(Math.max(1, Math.floor(rowCount))).length;
  return Math.max(HEADER_W * Math.max(1, zoom * 0.9), Math.ceil(digits * 7.4 * Math.max(zoom, 0.5) + 18));
}

export interface Axis {
  count: number;
  pos: Float64Array;          // pos[i] = start of i; pos[count] = total
  size(i: number): number;
  indexAt(x: number): number;  // index containing coordinate x (clamped)
  total: number;
}

function makeAxis(count: number, defaultSize: number, maxCustom: number, sizeOf: (i: number) => number): Axis {
  if (count <= 0) {
    const emptyPos = new Float64Array(1);
    return {
      count: 0,
      pos: emptyPos,
      total: 0,
      size: () => defaultSize,
      indexAt: () => 0,
    };
  }

  // Pre-calculate dense prefix sums up to denseCount
  const denseCount = Math.min(count, Math.max(1000, maxCustom + 1));
  const posDense = new Float64Array(denseCount + 1);
  for (let i = 0; i < denseCount; i++) {
    posDense[i + 1] = posDense[i] + sizeOf(i);
  }
  const denseTotal = posDense[denseCount];
  const total = denseTotal + (count - denseCount) * defaultSize;

  // Positions past the dense part (and past the end, which a cell just jumped to can be before the
  // sheet has grown to hold it) are worked out from the default size, never undefined: an undefined
  // position made the scroll NaN and the grid drew no columns at all until the file was reopened.
  const posProxy = new Proxy(posDense, {
    get(target, prop) {
      if (typeof prop === 'string') {
        const idx = Number(prop);
        if (!Number.isNaN(idx)) {
          if (idx <= 0) return 0;
          if (idx <= denseCount) return target[idx];
          return denseTotal + (idx - denseCount) * defaultSize;
        }
      }
      const v = Reflect.get(target, prop, target);
      return typeof v === 'function' ? v.bind(target) : v;
    }
  }) as unknown as Float64Array;

  return {
    count,
    pos: posProxy,
    total,
    size: (i: number) => {
      if (i < 0 || i >= count) return defaultSize;
      if (i < denseCount) return posDense[i + 1] - posDense[i];
      return defaultSize;
    },
    indexAt(x: number) {
      if (!(x > 0)) return 0; // also NaN
      if (x >= total) return count - 1;
      if (x < denseTotal) {
        let lo = 0, hi = denseCount - 1;
        while (lo < hi) {
          const mid = (lo + hi + 1) >> 1;
          if (posDense[mid] <= x) lo = mid; else hi = mid - 1;
        }
        return lo;
      }
      const extra = x - denseTotal;
      const idx = denseCount + Math.floor(extra / defaultSize);
      return Math.max(0, Math.min(count - 1, idx));
    },
  };
}

export function colAxis(sheet: Sheet, zoom = 1): Axis {
  const defaultSize = DEFAULT_COL_WIDTH * zoom;
  let maxCustom = -1;
  if (sheet.colWidths) {
    for (const k in sheet.colWidths) {
      const c = Number(k);
      if (c > maxCustom) maxCustom = c;
    }
  }
  if (sheet.hiddenCols) {
    for (const k in sheet.hiddenCols) {
      if (sheet.hiddenCols[k]) {
        const c = Number(k);
        if (c > maxCustom) maxCustom = c;
      }
    }
  }
  return makeAxis(
    sheet.colCount,
    defaultSize,
    maxCustom,
    c => (sheet.hiddenCols[c] ? 0 : (sheet.colWidths[c] ?? DEFAULT_COL_WIDTH) * zoom)
  );
}

export function rowAxis(sheet: Sheet, hidden: Set<number>, zoom = 1): Axis {
  const defaultSize = DEFAULT_ROW_HEIGHT * zoom;
  let maxCustom = -1;
  if (sheet.rowHeights) {
    for (const k in sheet.rowHeights) {
      const r = Number(k);
      if (r > maxCustom) maxCustom = r;
    }
  }
  if (sheet.hiddenRows) {
    for (const k in sheet.hiddenRows) {
      if (sheet.hiddenRows[k]) {
        const r = Number(k);
        if (r > maxCustom) maxCustom = r;
      }
    }
  }
  if (hidden && hidden.size > 0) {
    for (const r of hidden) {
      if (r > maxCustom) maxCustom = r;
    }
  }
  return makeAxis(
    sheet.rowCount,
    defaultSize,
    maxCustom,
    r => (sheet.hiddenRows[r] || hidden.has(r) ? 0 : (sheet.rowHeights[r] ?? DEFAULT_ROW_HEIGHT) * zoom)
  );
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
