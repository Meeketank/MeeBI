// Data > Outline > Subtotal: insert a SUBTOTAL row after (or before) each run of rows
// with the same value in one column, plus a grand total, and group the rows into
// outline levels (1 = grand total only, 2 = subtotals, 3 = every row) using the
// sheet's own row outline (outline.ts). Remove All takes the rows and grouping out again.

import type { Workbook, Sheet, Range, Raw, Value } from './types';
import { isError } from './types';
import { insertOrDelete, setCells, setStyles, patchStyle, type CellUpdate } from './workbook';
import { colToLetters } from './address';
import { MAX_OUTLINE } from './outline';

export type SubtotalFn = 'sum' | 'count' | 'average' | 'max' | 'min' | 'product' | 'countNums' | 'stdDev' | 'stdDevp' | 'var' | 'varp';

/** SUBTOTAL function number and the word Excel puts after the group label ("East Total"). */
export const SUBTOTAL_FNS: Record<SubtotalFn, { code: number; label: string; name: string }> = {
  sum: { code: 9, label: 'Total', name: 'Sum' },
  count: { code: 3, label: 'Count', name: 'Count' },
  average: { code: 1, label: 'Average', name: 'Average' },
  max: { code: 4, label: 'Max', name: 'Max' },
  min: { code: 5, label: 'Min', name: 'Min' },
  product: { code: 6, label: 'Product', name: 'Product' },
  countNums: { code: 2, label: 'Count', name: 'Count Numbers' },
  stdDev: { code: 7, label: 'StdDev', name: 'StdDev' },
  stdDevp: { code: 8, label: 'StdDevp', name: 'StdDevp' },
  var: { code: 10, label: 'Var', name: 'Var' },
  varp: { code: 11, label: 'Varp', name: 'Varp' },
};

export interface SubtotalOptions {
  /** absolute column: a new group starts at each change in it */
  groupBy: number;
  fn: SubtotalFn;
  /** absolute columns that get a SUBTOTAL formula */
  cols: number[];
  /** take out subtotals already in the range first (otherwise the new ones nest inside them) */
  replace: boolean;
  /** a printed page break after each group */
  pageBreaks: boolean;
  /** subtotal rows below each group and the grand total at the bottom (else above / at the top) */
  summaryBelow: boolean;
}

const SUBTOTAL_RAW = /^=.*\bSUBTOTAL\s*\(/i;

/** Whether row r holds a SUBTOTAL formula in any of the columns c1..c2. */
export function isSubtotalRow(sheet: Sheet, r: number, c1: number, c2: number): boolean {
  const row = sheet.rows[r];
  if (!row) return false;
  for (let c = c1; c <= Math.min(c2, row.length - 1); c++) { const v = row[c]; if (typeof v === 'string' && SUBTOTAL_RAW.test(v)) return true; }
  return false;
}

const keyOf = (v: Value | Raw): string => (v === null || v === undefined ? '' : isError(v) ? v.code : String(v).trim().toLowerCase());
const textOf = (v: Value | Raw): string => (v === null || v === undefined ? '' : isError(v) ? v.code : String(v));

type Item =
  | { kind: 'row'; at: number }                                    // an existing row (index in the sheet before inserting)
  | { kind: 'sub'; label: string; first: number; last: number }    // new subtotal row: first/last are item indexes of its detail rows
  | { kind: 'grand'; label: string };

export interface SubtotalResult { wb: Workbook; range: Range; groups: number }

/**
 * Add subtotals to the data in `range` (header row first) on sheet `sid`. `valueOf` gives the
 * calculated value of a cell, so groups follow what the cells show. One immutable change.
 */
export function applySubtotals(wb: Workbook, sid: string, range: Range, opts: SubtotalOptions, valueOf: (r: number, c: number) => Value): SubtotalResult {
  const info = SUBTOTAL_FNS[opts.fn];
  const cols = [...new Set(opts.cols)].filter(c => c >= range.c1 && c <= range.c2 && c !== opts.groupBy).sort((a, b) => a - b);
  if (!cols.length) throw new Error('Pick at least one column to add the subtotal to.');
  if (opts.groupBy < range.c1 || opts.groupBy > range.c2) throw new Error('The "At each change in" column must be inside the data.');
  if (range.r2 <= range.r1) throw new Error('Select a header row and at least one row of data.');
  // group keys read before any row moves (formulas may show calculated labels)
  const keys = new Map<number, Value>();
  for (let r = range.r1 + 1; r <= range.r2; r++) keys.set(r, valueOf(r, opts.groupBy));

  let rg = range;
  let sheet = wb.sheets.find(s => s.id === sid)!;
  let survivors: number[] = [];
  for (let r = rg.r1 + 1; r <= rg.r2; r++) survivors.push(r);
  if (opts.replace) {
    const removed = removeSubtotalRows(wb, sid, rg);
    wb = removed.wb; rg = removed.range;
    survivors = survivors.filter(r => !removed.deleted.includes(r));
    sheet = wb.sheets.find(s => s.id === sid)!;
  }
  // survivors[i] (old row) now sits at rg.r1 + 1 + i
  const keyAt = (i: number) => keys.get(survivors[i]) ?? null;
  const n = rg.r2 - rg.r1;
  const isSub = (i: number) => isSubtotalRow(sheet, rg.r1 + 1 + i, rg.c1, rg.c2);

  // lay out the new block: existing rows with subtotal rows between the groups
  const items: Item[] = [];
  let groups = 0, hadSubs = false;
  const levelOf = (i: number) => sheet.rowLevels?.[rg.r1 + 1 + i] ?? 0;
  const detailBase: number[] = [];   // per new subtotal (in order): the outline level its detail rows had
  let i = 0;
  while (i < n) {
    if (isSub(i)) { hadSubs = true; items.push({ kind: 'row', at: rg.r1 + 1 + i }); i++; continue; }
    // a segment of plain rows: split it at each change in the key
    let j = i;
    while (j < n && !isSub(j)) {
      let k = j;
      while (k + 1 < n && !isSub(k + 1) && keyOf(keyAt(k + 1)) === keyOf(keyAt(j))) k++;
      const label = `${textOf(keyAt(j))} ${info.label}`.trim();
      detailBase.push(levelOf(j));
      if (!opts.summaryBelow) items.push({ kind: 'sub', label, first: items.length + 1, last: items.length + (k - j + 1) });
      const first = items.length;
      for (let x = j; x <= k; x++) items.push({ kind: 'row', at: rg.r1 + 1 + x });
      if (opts.summaryBelow) items.push({ kind: 'sub', label, first, last: items.length - 1 });
      groups++;
      j = k + 1;
    }
    i = j;
  }
  const addGrand = !hadSubs;
  if (addGrand) {
    const grand: Item = { kind: 'grand', label: `Grand ${info.label}` };
    if (opts.summaryBelow) items.push(grand);
    else {
      items.unshift(grand);
      for (const it of items) if (it.kind === 'sub') { it.first++; it.last++; }
    }
  }

  // insert the new rows bottom-up so the positions above stay put
  const gaps = new Map<number, number>();   // before old row index -> rows to insert
  let next = rg.r2 + 1;
  for (let x = items.length - 1; x >= 0; x--) {
    const it = items[x];
    if (it.kind === 'row') next = it.at;
    else gaps.set(next, (gaps.get(next) ?? 0) + 1);
  }
  for (const at of [...gaps.keys()].sort((a, b) => b - a)) wb = insertOrDelete(wb, sid, 'row', at, gaps.get(at)!);
  sheet = wb.sheets.find(s => s.id === sid)!;

  // write labels and formulas
  const top = rg.r1 + 1;
  const updates: CellUpdate[] = [];
  const bold: number[] = [];
  const fx = (c: number, a: number, b: number) => `=SUBTOTAL(${info.code},${colToLetters(c)}${a + 1}:${colToLetters(c)}${b + 1})`;
  items.forEach((it, x) => {
    const r = top + x;
    if (it.kind === 'row') return;
    bold.push(r);
    updates.push({ r, c: opts.groupBy, v: it.label });
    const [a, b] = it.kind === 'sub' ? [top + it.first, top + it.last] : opts.summaryBelow ? [top, top + items.length - 2] : [top + 1, top + items.length - 1];
    for (const c of cols) updates.push({ r, c, v: fx(c, a, b) });
  });
  sheet = setCells(sheet, updates);
  for (const r of bold) sheet = setStyles(sheet, { r1: r, c1: opts.groupBy, r2: r, c2: opts.groupBy }, patchStyle({ b: true }));

  // outline: every row under the grand total one level in, and each group's rows one level below its subtotal
  const levels: Record<number, number> = { ...(sheet.rowLevels ?? {}) };
  let s = 0;
  const subLevel: number[] = [];
  items.forEach(it => { if (it.kind === 'sub') subLevel.push(detailBase[s++] + (addGrand ? 1 : 0)); });
  s = 0;
  const end = top + items.length - 1;
  for (let r = top; r <= end; r++) {
    const it = items[r - top];
    if (it.kind === 'grand') { delete levels[r]; continue; }
    if (it.kind === 'sub') { const lv = subLevel[s++]; if (lv > 0) levels[r] = Math.min(MAX_OUTLINE, lv); else delete levels[r]; continue; }
    // existing rows keep their level (shifted with the rows), plus one under a new grand total
    const lv = (levels[r] ?? 0) + (addGrand ? 1 : 0);
    if (lv > 0) levels[r] = Math.min(MAX_OUTLINE, lv); else delete levels[r];
  }
  for (const it of items) if (it.kind === 'sub') for (let x = it.first; x <= it.last; x++) levels[top + x] = Math.min(MAX_OUTLINE, (levels[top + x] ?? 0) + 1);
  sheet = { ...sheet, rowLevels: Object.keys(levels).length ? levels : undefined };

  // page breaks after each group (not after the last one)
  if (opts.pageBreaks) {
    const breaks = new Set(sheet.pageSetup?.rowBreaks ?? []);
    items.forEach((it, x) => {
      if (it.kind !== 'sub') return;
      const after = opts.summaryBelow ? top + x + 1 : top + it.last + 1;
      if (after <= end && items[after - top]?.kind !== 'grand') breaks.add(after);
    });
    sheet = { ...sheet, pageSetup: { ...(sheet.pageSetup ?? {}), rowBreaks: [...breaks].sort((a, b) => a - b) } };
  }
  return { wb: { ...wb, sheets: wb.sheets.map(x => (x.id === sid ? sheet : x)) }, range: { ...rg, r2: end }, groups };
}

/** Delete the SUBTOTAL rows inside range's data rows (bottom-up). */
function removeSubtotalRows(wb: Workbook, sid: string, range: Range): { wb: Workbook; range: Range; deleted: number[] } {
  const sheet = wb.sheets.find(s => s.id === sid)!;
  const deleted: number[] = [];
  for (let r = range.r1 + 1; r <= range.r2; r++) if (isSubtotalRow(sheet, r, range.c1, range.c2)) deleted.push(r);
  for (const r of [...deleted].reverse()) wb = insertOrDelete(wb, sid, 'row', r, -1);
  const r2 = range.r2 - deleted.length;
  // the rows left lose their outline (and anything the outline had hidden) and page breaks
  const s = wb.sheets.find(x => x.id === sid)!;
  const levels = { ...(s.rowLevels ?? {}) }, hidden = { ...s.hiddenRows };
  for (let r = range.r1; r <= r2; r++) { if (levels[r]) delete hidden[r]; delete levels[r]; }
  const breaks = s.pageSetup?.rowBreaks?.filter(r => r <= range.r1 || r > r2);
  const next: Sheet = {
    ...s, hiddenRows: hidden, rowLevels: Object.keys(levels).length ? levels : undefined,
    pageSetup: s.pageSetup?.rowBreaks ? { ...s.pageSetup, rowBreaks: breaks?.length ? breaks : undefined } : s.pageSetup,
  };
  return { wb: { ...wb, sheets: wb.sheets.map(x => (x.id === sid ? next : x)) }, range: { ...range, r2 }, deleted };
}

/** Subtotal > Remove All: take out every subtotal row, the outline and the page breaks in the range. */
export function removeSubtotals(wb: Workbook, sid: string, range: Range): { wb: Workbook; range: Range; removed: number } {
  const r = removeSubtotalRows(wb, sid, range);
  return { wb: r.wb, range: r.range, removed: r.deleted.length };
}
