// Excel-style PivotTables drawn into sheet cells.
//
// A placed pivot (PivotDef.place) is laid out as a block of cells: report filters on top, then
// the column headers, the row labels in Compact, Outline or Tabular form, subtotals and grand
// totals. The block is written into the sheet like any other cells (so formulas, charts, printing
// and export see it), and drawn again whenever its definition or source data changes: the store
// calls syncPivots after every change, inside the same undo step. Cells inside the block are
// read-only: an edit there is put back when the pivot is drawn again.

import type { CellStyle, FieldRef, PivotDef, Range, Raw, Sheet, Value, VisualFilter, Workbook } from './types';
import { isError } from './types';
import { BLANK_KEY, type Model } from './model';
import { runPivot, distinctValues, type PivotHeader, type PivotResult } from './query';
import { SHOW_AS_PERCENT } from './pivotCalc';
import { cellKey, inRange } from './address';
import { setCells, type CellUpdate } from './workbook';

const SEP = '\u0001';
export const PIVOT_HEAD_BG = '#dbe5f5';
const GRAND_LINE = '#4472c4';

export interface PivotValueCell { row: number; col: number; vi: number }

/** A pivot laid out as cells, relative to its top-left corner. */
export interface PivotBlock {
  cells: Raw[][];
  styles: Map<string, CellStyle>;
  width: number;
  height: number;
  /** first row of the table, under the report filters */
  tableTop: number;
  /** expand/collapse buttons on row group labels */
  toggles: { r: number; c: number; path: string; collapsed: boolean }[];
  /** report filter dropdowns: the cell and the index into def.filters */
  filters: { r: number; c: number; index: number }[];
  /** value cells ("r:c") and the result cell behind each, for drilling through */
  values: Map<string, PivotValueCell>;
  colWidths: number[];
  result: PivotResult;
}

/** The text a row or column item shows (quarters and months under a year read Qtr1, Jan). */
function itemLabel(fields: FieldRef[], level: number, k: { key: string; label: string }): string {
  const f = fields[level];
  if (k.key === BLANK_KEY) return '(blank)';
  if (f?.dateLevel && fields.slice(0, level).some(p => p.column === f.column && p.table === f.table && p.dateLevel === 'year')) {
    if (f.dateLevel === 'quarter') { const m = /-(\d)$/.exec(k.key); if (m) return `Qtr${m[1]}`; }
    if (f.dateLevel === 'yearMonth') return k.label.split(' ')[0];
  }
  return k.label;
}

/** Number format a value field is shown in. */
export function valueFormat(model: Model, def: PivotDef, v: FieldRef): string {
  const kind = v.showAs?.kind ?? (def.valueDisplay && def.valueDisplay !== 'raw' ? def.valueDisplay : undefined);
  if (kind && SHOW_AS_PERCENT.has(kind)) return '0.00%';
  if (kind === 'rank') return '0';
  return model.fieldFormat(v) ?? '#,##0.##';
}

/** What a report filter shows next to its name: (All), the one item picked, or (Multiple Items). */
export function filterCaption(model: Model, f: VisualFilter): string {
  if (f.op) return '(Condition)';
  if (!f.values) return '(All)';
  if (f.values.length === 1) return distinctValues(model, f.field).find(k => k.key === f.values![0])?.label ?? f.values[0].slice(1);
  return f.values.length ? '(Multiple Items)' : '(None)';
}

interface RowNode { h: PivotHeader; i: number; kids: RowNode[] }

/** Lay the pivot out as cells (Compact, Outline or Tabular form). */
export function layoutPivot(model: Model, def: PivotDef, res: PivotResult = runPivot(model, def)): PivotBlock {
  const cells: Raw[][] = [];
  const styles = new Map<string, CellStyle>();
  const block: PivotBlock = { cells, styles, width: 0, height: 0, tableTop: 0, toggles: [], filters: [], values: new Map(), colWidths: [], result: res };
  const put = (r: number, c: number, v: Raw, st?: CellStyle) => {
    (cells[r] ??= [])[c] = v;
    if (st) styles.set(cellKey(r, c), { ...styles.get(cellKey(r, c)), ...st });
  };
  const style = (r: number, c: number, st: CellStyle) => styles.set(cellKey(r, c), { ...styles.get(cellKey(r, c)), ...st });
  const layout = def.layout ?? 'compact';
  const R = def.rows.length, C = def.cols.length, nv = def.values.length;

  // report filters on top, a blank row under them (slicers show their own filters)
  let fr = 0;
  def.filters.forEach((f, k) => {
    if (f.slicer || f.axis) return;
    put(fr, 0, model.fieldLabel(f.field), { b: true });
    put(fr, 1, filterCaption(model, f), { bg: '#f1f5f9' });
    block.filters.push({ r: fr, c: 1, index: k });
    fr++;
  });
  const top = fr ? fr + 1 : 0;
  block.tableTop = top;

  if (res.error) {
    put(top, 0, def.name, { b: true });
    put(top + 1, 0, res.error, { fc: '#b91c1c' });
    return finish(block, 2);
  }
  if (!R && !C && !nv) {
    // the empty PivotTable: a shaded box until fields are added
    for (let r = 0; r < 12; r++) for (let c = 0; c < 3; c++) put(top + r, c, null, { bg: '#f8fafc' });
    put(top, 0, def.name, { b: true, bg: '#f8fafc' });
    put(top + 2, 0, 'To build a report, choose fields', { bg: '#f8fafc', fc: '#475569' });
    put(top + 3, 0, 'from the PivotTable Fields pane', { bg: '#f8fafc', fc: '#475569' });
    return finish(block, 3);
  }

  const nLabel = layout === 'compact' ? 1 : Math.max(1, R);
  const per = Math.max(1, nv);
  const width = nLabel + res.cols.length * per;
  const valueName = (vi: number) => (def.values[vi] ? model.fieldLabel(def.values[vi]) : '');
  const fmts = def.values.map(v => valueFormat(model, def, v));

  // ── column headers ──
  let r = top;
  const headStyle: CellStyle = { b: true, bg: PIVOT_HEAD_BG };
  const headRow = (row: number) => { for (let c = 0; c < width; c++) style(row, c, headStyle); };
  if (C > 0) {
    headRow(r);
    put(r, 0, nv === 1 ? valueName(0) : '');
    put(r, nLabel, 'Column Labels');
    r++;
    for (let l = 0; l < C; l++) {
      headRow(r);
      res.cols.forEach((h, j) => {
        const c = nLabel + j * per;
        let text: string | null = null;
        if (h.kind === 'grand') { if (l === 0) text = 'Grand Total'; }
        else if (h.kind === 'subtotal') { if (l === h.keys.length - 1) text = `${itemLabel(def.cols, l, h.keys[l])} Total`; }
        else if (l < h.keys.length) {
          const prev = res.cols[j - 1];
          const same = prev && prev.kind === 'item' && prev.keys.slice(0, l + 1).every((k, p) => k.key === h.keys[p].key);
          if (!same) text = itemLabel(def.cols, l, h.keys[l]);
        }
        if (text !== null) put(r, c, text);
      });
      r++;
    }
  }
  if (C === 0 || nv > 1) {
    headRow(r);
    res.cols.forEach((h, j) => def.values.forEach((_, vi) => put(r, nLabel + j * per + vi, h.kind === 'grand' && C > 0 ? `Total ${valueName(vi)}` : valueName(vi))));
    r++;
  }
  // the row field captions sit in the last header row
  const capRow = r - 1;
  if (layout === 'compact') put(capRow, 0, R ? 'Row Labels' : '');
  else for (let k = 0; k < nLabel; k++) put(capRow, k, def.rows[k] ? model.fieldLabel(def.rows[k]) : '');

  // ── rows ──
  const roots: RowNode[] = [];
  const stack: RowNode[] = [];
  let grand: RowNode | undefined;
  res.rows.forEach((h, i) => {
    if (h.kind === 'grand') { grand = { h, i, kids: [] }; return; }
    const n: RowNode = { h, i, kids: [] };
    const d = h.keys.length;
    while (stack.length >= d) stack.pop();
    (stack.length ? stack[stack.length - 1].kids : roots).push(n);
    if (h.kind === 'subtotal') stack.push(n);
  });
  const collapsed = new Set(def.collapsed ?? []);
  const pathOf = (h: PivotHeader) => h.keys.map(k => k.key).join(SEP);
  const writeValues = (row: number, i: number, st?: CellStyle) => {
    res.cols.forEach((_, j) => def.values.forEach((_, vi) => {
      const c = nLabel + j * per + vi;
      const v: Value = res.cells[i]?.[j]?.[vi] ?? null;
      put(row, c, isError(v) ? v.code : (v as Raw), { nf: fmts[vi], ...st });
      block.values.set(cellKey(row, c), { row: i, col: j, vi });
    }));
  };
  const boldRow = (row: number, st: CellStyle = { b: true }) => { for (let c = 0; c < width; c++) style(row, c, st); };
  const labelAt = (lvl: number) => (layout === 'compact' ? 0 : lvl);
  const labelStyle = (lvl: number): CellStyle | undefined => (layout === 'compact' && lvl > 0 ? { indent: lvl } : undefined);

  if (layout === 'tabular') {
    // group labels go on the first row of their group; subtotals come after it as "X Total"
    let pending: { c: number; text: string; toggle?: { path: string; collapsed: boolean } }[] = [];
    const flush = (row: number) => {
      for (const p of pending) {
        put(row, p.c, p.text, { b: true });
        if (p.toggle) block.toggles.push({ r: row, c: p.c, ...p.toggle });
      }
      pending = [];
    };
    const emit = (n: RowNode) => {
      const lvl = n.h.keys.length - 1;
      const text = itemLabel(def.rows, lvl, n.h.keys[lvl]);
      if (!n.kids.length) { flush(r); put(r, lvl, text); writeValues(r, n.i); r++; return; }
      const path = pathOf(n.h);
      if (collapsed.has(path)) {
        flush(r); put(r, lvl, text, { b: true }); block.toggles.push({ r, c: lvl, path, collapsed: true });
        writeValues(r, n.i); boldRow(r); r++; return;
      }
      pending.push({ c: lvl, text, toggle: { path, collapsed: false } });
      for (const k of n.kids) emit(k);
      if (def.showSubtotals) { put(r, lvl, `${text} Total`); writeValues(r, n.i); boldRow(r, { b: true, bg: '#eef2fa' }); r++; }
    };
    for (const n of roots) emit(n);
  } else {
    const emit = (n: RowNode) => {
      const lvl = n.h.keys.length - 1;
      const c = labelAt(lvl);
      const text = itemLabel(def.rows, lvl, n.h.keys[lvl]);
      if (!n.kids.length) { put(r, c, text, labelStyle(lvl)); writeValues(r, n.i); r++; return; }
      const path = pathOf(n.h);
      const shut = collapsed.has(path);
      put(r, c, text, { b: true, ...labelStyle(lvl) });
      block.toggles.push({ r, c, path, collapsed: shut });
      if (def.showSubtotals || shut) writeValues(r, n.i);
      boldRow(r);
      r++;
      if (!shut) for (const k of n.kids) emit(k);
    };
    for (const n of roots) emit(n);
  }
  if (grand) {
    put(r, 0, R ? 'Grand Total' : '');
    writeValues(r, grand.i);
    boldRow(r, { b: true, bg: PIVOT_HEAD_BG, bd: { t: GRAND_LINE } });
    r++;
  }
  block.height = r;
  return finish(block, width);
}

function finish(block: PivotBlock, width: number): PivotBlock {
  let w = Math.max(width, block.filters.length ? 2 : 1);
  for (let r = 0; r < block.cells.length; r++) w = Math.max(w, block.cells[r]?.length ?? 0);
  block.width = w;
  block.height = Math.max(block.height, block.cells.length);
  for (let r = 0; r < block.height; r++) { const row = (block.cells[r] ??= []); for (let c = 0; c < block.width; c++) if (row[c] === undefined) row[c] = null; }
  // column widths that fit the text, like Excel's AutoFit on update
  const widths: number[] = Array(block.width).fill(64);
  block.cells.forEach((row, r) => row.forEach((v, c) => {
    if (v === null || v === undefined) return;
    const st = block.styles.get(cellKey(r, c));
    if (block.filters.some(f => f.r === r) && c === 1) return;
    const len = typeof v === 'number' ? Math.min(14, String(Math.round(v)).length + 4) : String(v).length;
    const w = len * 7 + 18 + (st?.indent ?? 0) * 10 + (st?.b ? len : 0);
    widths[c] = Math.max(widths[c], Math.min(360, w));
  }));
  block.colWidths = widths;
  return block;
}

// ── placed pivots in the workbook ─────────────────────────────────────────

/** The placed pivot covering a cell, if any. */
export function pivotAt(wb: Workbook, sheetId: string, r: number, c: number): PivotDef | undefined {
  return wb.pivots.find(p => p.place?.sheetId === sheetId && p.out && inRange(p.out, r, c));
}

/** The range a block covers when drawn at the pivot's place. */
const outOf = (def: PivotDef, b: PivotBlock): Range => ({ r1: def.place!.r, c1: def.place!.c, r2: def.place!.r + b.height - 1, c2: def.place!.c + b.width - 1 });

/** True when the sheet already shows the block (and nothing is left over from a bigger one). */
function shows(sheet: Sheet, def: PivotDef, b: PivotBlock): boolean {
  const out = outOf(def, b);
  if (!def.out || def.out.r1 !== out.r1 || def.out.c1 !== out.c1 || def.out.r2 !== out.r2 || def.out.c2 !== out.c2) return false;
  for (let r = 0; r < b.height; r++) for (let c = 0; c < b.width; c++) {
    const want = b.cells[r][c] ?? null;
    const have = sheet.rows[out.r1 + r]?.[out.c1 + c] ?? null;
    if (want !== have) return false;
  }
  return true;
}

/** Write a pivot's block into its sheet, clearing what is left of its last drawing. */
export function drawPivot(wb: Workbook, def: PivotDef, b: PivotBlock): Workbook {
  const place = def.place;
  const sheet = place && wb.sheets.find(s => s.id === place.sheetId);
  if (!place || !sheet) return wb;
  const out = outOf(def, b);
  const updates: CellUpdate[] = [];
  const old = def.out;
  if (old) for (let r = old.r1; r <= old.r2; r++) for (let c = old.c1; c <= old.c2; c++) if (!inRange(out, r, c)) updates.push({ r, c, v: null });
  for (let r = 0; r < b.height; r++) for (let c = 0; c < b.width; c++) updates.push({ r: out.r1 + r, c: out.c1 + c, v: b.cells[r][c] ?? null });
  let s = setCells(sheet, updates);
  const styles = { ...s.styles };
  for (const rg of old ? [old, out] : [out]) for (let r = rg.r1; r <= rg.r2; r++) for (let c = rg.c1; c <= rg.c2; c++) delete styles[cellKey(r, c)];
  for (const [k, st] of b.styles) { const [r, c] = k.split(':').map(Number); styles[cellKey(out.r1 + r, out.c1 + c)] = st; }
  const colWidths = { ...s.colWidths };
  b.colWidths.forEach((w, c) => { colWidths[out.c1 + c] = w; });
  s = { ...s, styles, colWidths };
  return {
    ...wb,
    sheets: wb.sheets.map(x => (x.id === s.id ? s : x)),
    pivots: wb.pivots.map(p => (p.id === def.id ? { ...p, out } : p)),
  };
}

/** Clear the cells a pivot filled (when it is deleted or moved). */
export function erasePivot(wb: Workbook, def: PivotDef): Workbook {
  const sheet = def.place && def.out && wb.sheets.find(s => s.id === def.place!.sheetId);
  if (!sheet || !def.out) return wb;
  const o = def.out;
  const updates: CellUpdate[] = [];
  const styles = { ...sheet.styles };
  for (let r = o.r1; r <= o.r2; r++) for (let c = o.c1; c <= o.c2; c++) { updates.push({ r, c, v: null }); delete styles[cellKey(r, c)]; }
  const s = { ...setCells(sheet, updates), styles };
  return { ...wb, sheets: wb.sheets.map(x => (x.id === s.id ? s : x)) };
}

interface CacheEntry { def: string; srcs: (Sheet | undefined)[]; tables: unknown; measures: unknown; rels: unknown; target?: Sheet; block: PivotBlock }
const cache = new Map<string, CacheEntry>();

const defKey = (def: PivotDef) => JSON.stringify({ ...def, out: undefined });
function sourceSheets(wb: Workbook, def: PivotDef): (Sheet | undefined)[] {
  const ids = new Set<string>([def.tableId]);
  for (const f of [...def.rows, ...def.cols, ...def.values, ...def.filters.map(x => x.field)]) if (f.table) ids.add(f.table);
  return [...ids].map(id => wb.tables.find(t => t.id === id)?.sheetId).map(sid => wb.sheets.find(s => s.id === sid));
}
function sameInputs(e: CacheEntry | undefined, wb: Workbook, def: PivotDef): boolean {
  if (!e || e.def !== defKey(def) || e.tables !== wb.tables || e.measures !== wb.measures || e.rels !== wb.relationships) return false;
  const srcs = sourceSheets(wb, def);
  return srcs.length === e.srcs.length && srcs.every((s, i) => s === e.srcs[i]);
}

/** The pivot's current block (worked out again only when its inputs changed). */
export function pivotBlock(model: Model, def: PivotDef): PivotBlock {
  const wb = model.wb;
  const e = cache.get(def.id);
  if (e && sameInputs(e, wb, def)) return e.block;
  const block = layoutPivot(model, def);
  cache.set(def.id, { def: defKey(def), srcs: sourceSheets(wb, def), tables: wb.tables, measures: wb.measures, rels: wb.relationships, block });
  return block;
}

/**
 * Draw again every placed pivot whose definition or source changed, or whose cells were edited.
 * `force` redraws those pivots even when nothing seems to have changed (Data > Refresh), and
 * `blocks` hands in blocks worked out elsewhere (a big table's pivot, answered by DuckDB).
 * Returns the workbook (the same one when nothing changed) and the big-table pivots that were
 * drawn from the preview rows and still need their full answer.
 */
export function syncPivots(wb: Workbook, model: Model, opts: { force?: Set<string> | 'all'; blocks?: Map<string, PivotBlock> } = {}): { wb: Workbook; stale: string[] } {
  const stale: string[] = [];
  let next = wb;
  for (const def0 of wb.pivots) {
    if (!def0.place) continue;
    const def = next.pivots.find(p => p.id === def0.id) ?? def0;
    const sheet = next.sheets.find(s => s.id === def.place!.sheetId);
    if (!sheet) {
      // its sheet was deleted: the pivot stays in the Pivot tables view only
      next = { ...next, pivots: next.pivots.map(p => (p.id === def.id ? { ...p, place: undefined, out: undefined } : p)) };
      cache.delete(def.id);
      continue;
    }
    const forced = opts.force === 'all' || !!opts.force?.has(def.id);
    let block = opts.blocks?.get(def.id);
    const e = cache.get(def.id);
    const same = !block && !forced && sameInputs(e, next, def);
    if (same && e!.target === sheet) continue;
    if (!block) {
      if (same) block = e!.block;
      else {
        const big = !!next.tables.find(t => t.id === def.tableId)?.big;
        block = layoutPivot(model, def);
        if (big) stale.push(def.id);
      }
    }
    if (!shows(sheet, def, block)) next = drawPivot(next, def, block);
    const nd = next.pivots.find(p => p.id === def.id)!;
    cache.set(def.id, { def: defKey(nd), srcs: sourceSheets(next, nd), tables: next.tables, measures: next.measures, rels: next.relationships, target: next.sheets.find(s => s.id === nd.place!.sheetId), block });
  }
  return { wb: next, stale };
}

/** Forget the worked-out blocks (a new workbook was opened). */
export function resetPivotCache() { cache.clear(); }

// ── drill through ─────────────────────────────────────────────────────────

/** The source rows behind a value cell of a placed pivot (Excel's Show Details). */
export function drillRows(model: Model, def: PivotDef, block: PivotBlock, r: number, c: number): { headers: string[]; rows: Raw[][]; formats: (string | undefined)[] } | null {
  const hit = block.values.get(cellKey(r, c));
  if (!hit) return null;
  const rh = block.result.rows[hit.row], ch = block.result.cols[hit.col];
  if (!rh || !ch) return null;
  const eq = (fields: FieldRef[], keys: { key: string }[]): VisualFilter[] => keys.map((k, i) => ({ field: fields[i], values: [k.key], group: true }));
  const filters = [...def.filters, ...eq(def.rows, rh.keys), ...eq(def.cols, ch.keys)];
  const ds = model.dataset(def.tableId);
  if (!ds) return null;
  const mask = model.masksFor(filters).get(def.tableId);
  const rows: Raw[][] = [];
  for (let i = 0; i < ds.rowCount; i++) {
    if (mask && !mask[i]) continue;
    rows.push(ds.cols.map(col => { const v = col[i]; return isError(v) ? v.code : (v as Raw); }));
  }
  const formats = ds.headers.map((_, k) => ds.formats[k]);
  return { headers: ds.headers.slice(), rows, formats };
}
