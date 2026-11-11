// Data > Data Tools > Consolidate: combine several ranges (from any sheet) into one
// block with a function, matching rows and columns by their labels (top row / left
// column) or by position.

import type { Value, Range } from './types';
import { isError } from './types';
import { parseRange } from './address';
import { maxOf, minOf } from './safeMath';

export type ConsolidateFn = 'sum' | 'count' | 'average' | 'max' | 'min' | 'product' | 'countNums' | 'stdDev' | 'stdDevp' | 'var' | 'varp';

export const CONSOLIDATE_FNS: { value: ConsolidateFn; label: string }[] = [
  { value: 'sum', label: 'Sum' }, { value: 'count', label: 'Count' }, { value: 'average', label: 'Average' },
  { value: 'max', label: 'Max' }, { value: 'min', label: 'Min' }, { value: 'product', label: 'Product' },
  { value: 'countNums', label: 'Count Numbers' }, { value: 'stdDev', label: 'StdDev' }, { value: 'stdDevp', label: 'StdDevp' },
  { value: 'var', label: 'Var' }, { value: 'varp', label: 'Varp' },
];

export interface ConsolidateOptions { fn: ConsolidateFn; topRow: boolean; leftCol: boolean }

const blank = (v: Value) => v === null || v === undefined || v === '';
const labelKey = (v: Value) => (blank(v) ? '' : isError(v) ? v.code : String(v).trim().toLowerCase());

function aggregate(fn: ConsolidateFn, vals: Value[]): Value {
  const filled = vals.filter(v => !blank(v));
  if (fn === 'count') return filled.length;
  const nums = filled.map(v => (typeof v === 'number' ? v : typeof v === 'boolean' ? NaN : typeof v === 'string' && v.trim() !== '' && !isNaN(+v) ? +v : NaN)).filter(x => !isNaN(x));
  if (fn === 'countNums') return nums.length;
  const n = nums.length;
  const sum = nums.reduce((a, b) => a + b, 0);
  const tidy = (x: number) => +x.toPrecision(15);
  switch (fn) {
    case 'sum': return tidy(sum);
    case 'average': return n ? tidy(sum / n) : null;
    case 'max': return n ? maxOf(nums) : null;
    case 'min': return n ? minOf(nums) : null;
    case 'product': return n ? tidy(nums.reduce((a, b) => a * b, 1)) : null;
    default: {
      const sample = fn === 'stdDev' || fn === 'var';
      if (n < (sample ? 2 : 1)) return null;
      const mean = sum / n;
      const ss = nums.reduce((a, b) => a + (b - mean) ** 2, 0) / (sample ? n - 1 : n);
      return tidy(fn === 'var' || fn === 'varp' ? ss : Math.sqrt(ss));
    }
  }
}

/**
 * Combine blocks of values (each a 2-D grid read from one reference). Returns the grid to
 * write at the destination: with labels it has the label row and/or column (top-left corner
 * left blank), and each label appears once, in the order it is first met.
 */
export function consolidate(blocks: Value[][][], opts: ConsolidateOptions): Value[][] {
  const rowKeys: string[] = [], rowLabels: Value[] = [];
  const colKeys: string[] = [], colLabels: Value[] = [];
  const rowIdx = new Map<string, number>(), colIdx = new Map<string, number>();
  const bucket = new Map<string, Value[]>();
  const slot = (keys: string[], labels: Value[], idx: Map<string, number>, key: string, label: Value) => {
    let i = idx.get(key);
    if (i === undefined) { i = keys.length; idx.set(key, i); keys.push(key); labels.push(label); }
    return i;
  };
  for (const block of blocks) {
    const h = block.length, w = Math.max(0, ...block.map(r => r.length));
    const r0 = opts.topRow ? 1 : 0, c0 = opts.leftCol ? 1 : 0;
    // columns of this block: by label, or by position
    const colAt: number[] = [];
    for (let c = c0; c < w; c++) {
      if (opts.topRow) {
        const lab = block[0]?.[c] ?? null;
        if (blank(lab)) { colAt.push(-1); continue; }
        colAt.push(slot(colKeys, colLabels, colIdx, labelKey(lab), lab));
      } else colAt.push(slot(colKeys, colLabels, colIdx, `#${c - c0}`, null));
    }
    for (let r = r0; r < h; r++) {
      let ri: number;
      if (opts.leftCol) {
        const lab = block[r]?.[0] ?? null;
        if (blank(lab)) continue;
        ri = slot(rowKeys, rowLabels, rowIdx, labelKey(lab), lab);
      } else ri = slot(rowKeys, rowLabels, rowIdx, `#${r - r0}`, null);
      colAt.forEach((ci, k) => {
        if (ci < 0) return;
        const v = block[r]?.[c0 + k] ?? null;
        const key = `${ri}:${ci}`;
        const b = bucket.get(key);
        if (b) b.push(v); else bucket.set(key, [v]);
      });
    }
  }
  const out: Value[][] = [];
  const lc = opts.leftCol ? 1 : 0;
  if (opts.topRow) out.push([...(opts.leftCol ? [null] : []), ...colLabels]);
  rowKeys.forEach((_, ri) => {
    const line: Value[] = opts.leftCol ? [rowLabels[ri]] : [];
    colKeys.forEach((__, ci) => {
      const b = bucket.get(`${ri}:${ci}`);
      line[lc + ci] = b && b.some(v => !blank(v)) ? aggregate(opts.fn, b) : null;
    });
    out.push(line);
  });
  return out;
}

/** "Sheet 2!$A$1:$C$9" -> sheet name (unquoted; undefined for the active sheet) and range. */
export function parseReference(text: string): { sheet?: string; range: Range } | null {
  const t = text.trim().replace(/^=/, '');
  const bang = t.lastIndexOf('!');
  const sheetPart = bang >= 0 ? t.slice(0, bang) : undefined;
  const rg = parseRange(t.slice(bang + 1).replace(/\$/g, ''));
  if (!rg) return null;
  const sheet = sheetPart === undefined ? undefined : sheetPart.replace(/^'(.*)'$/, '$1').replace(/''/g, "'");
  return { sheet, range: rg };
}
