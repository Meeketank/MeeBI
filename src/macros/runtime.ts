// Macro runtime: runs user JavaScript against a small, documented API that
// drives the same store actions as the UI. A whole run is one undo step.

import { useStore } from '../store/store';
import type { CellStyle, Macro, Raw, Sheet, Value, SheetChartType, CondOp, Range, FilterCriterion } from '../engine/types';
import { isError } from '../engine/types';
import { parseRange, parseA1, rangeToA1, lettersToCol, colToLetters, newId, quoteSheetName } from '../engine/address';
import { usedExtent, getRaw, getStyle } from '../engine/workbook';
import { fitColumnWidths, withColWidths } from '../ui/grid/autofit';
import { insertPageBreak as insertPageBreakOp, removePageBreak as removePageBreakOp, resetPageBreaks as resetPageBreaksOp } from '../engine/pagination';
import { dataBlock as findBlock, matchHeaders } from './block';
import { makeConditionTest } from '../engine/model';
import { currencyFormat, defaultCurrencyCode } from '../engine/currency';
import { askConfirm, askText } from '../ui/ask';
import { formatValue } from '../engine/format';
import { measureFromEnglish } from '../engine/quickMeasures';
import { financeApi } from './finance-api';
import { automateApi } from './automate';
import { modelApi, appApi } from './extras-api';
import { useUi } from '../store/ui';
import { nextFrame } from '../ui/shell/Loading';
import { excelApi } from './excel-api';
import { runPrepBrief } from '../store/prepBrief';
import { isRestricted, useTrust, trustWorkbook, describeItems } from '../security/trust';
import { hashPassword } from '../engine/protection';
import { maxOf, minOf } from '../engine/safeMath';

/** What sheet.stat / sheet.statBy can work out: the usual five, plus median, mode, spread and more ("p90" is the 90th percentile). */
export type StatFn = 'sum' | 'average' | 'count' | 'min' | 'max' | 'median' | 'mode' | 'stdev' | 'stdevp' | 'variance' | 'distinct' | 'range' | 'product' | 'geomean' | `p${number}`;

export function reduceStat(fn: StatFn, nums: number[], vals: unknown[], count: number): number {
  if (fn === 'count') return count;
  if (fn === 'distinct') return new Set(vals.map(v => (typeof v === 'string' ? v.trim().toLowerCase() : String(v)))).size;
  if (!nums.length) return 0;
  const sum = nums.reduce((a, x) => a + x, 0), mean = sum / nums.length;
  const sorted = () => [...nums].sort((a, b) => a - b);
  const pct = (k: number) => { const xs = sorted(), pos = k * (xs.length - 1), lo = Math.floor(pos); return xs[lo] + (xs[Math.min(lo + 1, xs.length - 1)] - xs[lo]) * (pos - lo); };
  const vari = (sample: boolean) => (nums.length < (sample ? 2 : 1) ? 0 : nums.reduce((a, x) => a + (x - mean) ** 2, 0) / (nums.length - (sample ? 1 : 0)));
  switch (fn) {
    case 'sum': return sum;
    case 'average': return mean;
    case 'min': return minOf(nums);
    case 'max': return maxOf(nums);
    case 'median': return pct(0.5);
    case 'mode': { const m = new Map<number, number>(); let best = nums[0], n = 0; for (const x of nums) { const k = (m.get(x) ?? 0) + 1; m.set(x, k); if (k > n) { n = k; best = x; } } return best; }
    case 'stdev': return Math.sqrt(vari(true));
    case 'stdevp': return Math.sqrt(vari(false));
    case 'variance': return vari(true);
    case 'range': return maxOf(nums) - minOf(nums);
    case 'product': return nums.reduce((a, x) => a * x, 1);
    case 'geomean': return nums.some(x => x <= 0) ? 0 : Math.exp(nums.reduce((a, x) => a + Math.log(x), 0) / nums.length);
    default: { const k = Number(String(fn).slice(1)); return isFinite(k) ? pct(Math.min(100, Math.max(0, k)) / 100) : 0; }
  }
}

export interface MacroResult { ok: boolean; output: string[]; error?: string; ms: number }

const plain = (v: Value) => (isError(v) ? v.code : v);

/** Condition words accepted by the data helpers (filter, rowsWhere, deleteRowsWhere…). */
export type MacroOp = CondOp | '=' | '!=' | '<>' | '>' | '>=' | '<' | '<=' | 'is' | 'contains' | 'oneOf' | 'noneOf';
/** [column, operator, value, value2?], or { any: [...] } when any one of several conditions will do */
export type MacroCondition = [string, MacroOp?, unknown?, unknown?] | { any: MacroCondition[] };
const OPS: Record<string, CondOp> = { '=': 'eq', is: 'eq', '!=': 'neq', '<>': 'neq', '>': 'gt', '>=': 'gte', '<': 'lt', '<=': 'lte' };
const toOp = (op: string): CondOp => OPS[op] ?? (op as CondOp);
/** the value of a condition, when it helps pick between similar headings */
const hintOf = (op: string, v: unknown) => (['eq', 'is', '=', 'contains', 'begins', 'ends'].includes(op) ? v : op === 'oneOf' || op === 'noneOf' || op === 'has' || op === 'hasNot' ? String(v ?? '').split('|')[0] : undefined);
/** "oneOf" / "noneOf" take several values joined with "|" ("Pune|Mumbai"); the rest are the usual conditions. */
function condTest(op: string, value: unknown, value2?: unknown): (v: Value) => boolean {
  if (op === 'oneOf' || op === 'noneOf') {
    const want = new Set(String(value ?? '').split('|').map(x => x.trim().toLowerCase()).filter(Boolean));
    const keep = op === 'oneOf';
    return v => { const t = v === null ? '' : String(plain(v)).trim().toLowerCase(); return want.has(t) === keep; };
  }
  // a date written as 2023-01-31 is compared as the date it is, against date cells
  const day = (x: unknown) => { const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(String(x ?? '').trim()); return m ? String(Math.round((Date.UTC(+m[1], +m[2] - 1, +m[3]) - Date.UTC(1899, 11, 30)) / 86400000)) : x; };
  return makeConditionTest(toOp(op), String(day(value) ?? ''), value2 === undefined ? undefined : String(day(value2)));
}
function sheetApi(initialName: string) {
  let sheetName = initialName;
  /** which table on the sheet the data helpers work on ("table 2", or a table name); default: the biggest */
  let tableSel: string | number | undefined;
  /** the columns the next copyRowsTo keeps ("just the name and employee code"); all when unset */
  let onlyCols: string[] | null = null;
  const dataBlock = (sh: Sheet): Range | null => findBlock(sh, useStore.getState().wb.tables, tableSel);
  const s = () => {
    const st = useStore.getState();
    const sh = st.wb.sheets.find(x => x.name.toLowerCase() === sheetName.toLowerCase());
    if (!sh) throw new Error(`No sheet named "${sheetName}"`);
    return sh;
  };
  const rg = (a1: string) => { const r = parseRange(a1); if (!r) throw new Error(`Bad range "${a1}"`); return r; };
  const cell = (a1: string) => { const a = parseA1(a1); if (!a) throw new Error(`Bad cell "${a1}"`); return a; };
  const st = () => useStore.getState();
  let ops = 0;
  const tick = () => { if (++ops > 2_000_000) throw new Error('Macro stopped: too many operations (possible infinite loop).'); };
  return {
    get name() { return s().name; },
    /** Displayed (calculated) value of a cell. */
    getValue(a1: string): unknown { tick(); const a = cell(a1); return plain(st().engine.getValue(s().id, a.r, a.c)); },
    /** Raw content: a value, or the formula text. */
    getFormula(a1: string): unknown { tick(); const a = cell(a1); return getRaw(s(), a.r, a.c); },
    getValues(a1: string): unknown[][] {
      tick();
      const r = rg(a1), sh = s(), ext = usedExtent(sh);
      const r2 = Math.min(r.r2, Math.max(r.r1, ext.rows - 1)), c2 = Math.min(r.c2, Math.max(r.c1, ext.cols - 1));
      const out: unknown[][] = [];
      for (let i = r.r1; i <= r2; i++) { const row: unknown[] = []; for (let j = r.c1; j <= c2; j++) row.push(plain(st().engine.getValue(sh.id, i, j))); out.push(row); }
      return out;
    },
    setValue(a1: string, v: unknown) {
      tick();
      const a = cell(a1);
      const err = st().setCellInput(s().id, a.r, a.c, v === null || v === undefined ? '' : typeof v === 'boolean' ? (v ? 'TRUE' : 'FALSE') : String(v));
      if (err) throw new Error(`${a1}: ${err}`);
    },
    /** Write a 2-D array starting at the top-left cell (values are written as-is). */
    setValues(a1: string, grid: unknown[][]) {
      tick();
      const a = cell(a1.split(':')[0]);
      st().setRangeRaw(s().id, a.r, a.c, grid.map(row => row.map(v => (v === undefined ? null : v) as Raw)), 'Macro');
    },
    format(a1: string, style: Partial<CellStyle> & { numberFormat?: string; bold?: boolean; italic?: boolean; color?: string; fill?: string }) {
      tick();
      const { numberFormat, bold, italic, color, fill, ...rest } = style;
      const patch: Partial<CellStyle> = { ...rest };
      if (numberFormat !== undefined) patch.nf = numberFormat;
      if (bold !== undefined) patch.b = bold;
      if (italic !== undefined) patch.i = italic;
      if (color !== undefined) patch.fc = color;
      if (fill !== undefined) patch.bg = fill;
      st().styleRange(s().id, rg(a1), patch);
    },
    clear(a1: string, what: 'contents' | 'formats' | 'all' | 'notes' = 'contents') { tick(); st().clearRange(s().id, rg(a1), what); },
    sort(a1: string, keys: { column: string; ascending?: boolean }[], hasHeader = true) {
      tick();
      const act = st().activeSheetId;
      st().setActiveSheet(s().id);
      st().sort(rg(a1), keys.map(k => ({ col: lettersToCol(k.column), asc: k.ascending !== false })), hasHeader);
      st().setActiveSheet(act);
    },
    insertRows(row: number, count = 1) { tick(); this.activate(); st().insertRows(row - 1, count); },
    deleteRows(row: number, count = 1) { tick(); this.activate(); st().deleteRows(row - 1, count); },
    insertColumns(col: string, count = 1) { tick(); this.activate(); st().insertCols(lettersToCol(col), count); },
    deleteColumns(col: string, count = 1) { tick(); this.activate(); st().deleteCols(lettersToCol(col), count); },
    /** Inserts blank column(s) just before a heading (by name or letter), e.g. sheet.insertColumnBefore("Sales"). */
    insertColumnBefore(column: string, count = 1) { this.insertColumns(this.findColumn(column), count); },
    /** Inserts blank column(s) just after a heading (by name or letter). */
    insertColumnAfter(column: string, count = 1) { this.insertColumns(colToLetters(lettersToCol(this.findColumn(column)) + 1), count); },
    /** Sets the pixel height of one row (1-based), e.g. sheet.setRowHeight(1, 30). */
    setRowHeight(row: number, height: number) { tick(); st().setRowHeight(s().id, [row - 1], height); },
    /** Turns the sheet's autofilter on or off; does nothing if it is already in that state. */
    setAutoFilter(on: boolean) { this.activate(); if (!!s().filter !== on) st().toggleFilter(); },
    /** Hides (or unhides) a column, by heading or letter. */
    hideColumn(column: string, hide = true) { tick(); this.activate(); st().hideCols([lettersToCol(this.findColumn(column))], hide); },
    /** Hides (or unhides) a sheet row by its number (1-based). */
    hideRow(row: number, hide = true) { tick(); this.activate(); st().hideRows([row - 1], hide); },
    /** Replaces every match of `find` with `replace` on this sheet's formulas and values. Returns how many replacements were made. */
    replaceAll(find: string, replace: string, opts: { matchCase?: boolean; whole?: boolean; regex?: boolean } = {}): number {
      tick();
      return st().findReplace(find, replace, { matchCase: !!opts.matchCase, whole: !!opts.whole, allSheets: false, regex: opts.regex, sheetId: s().id });
    },
    /** Used range, e.g. "A1:G601". */
    usedRange(): string { const e = usedExtent(s()); return e.rows ? rangeToA1({ r1: 0, c1: 0, r2: e.rows - 1, c2: Math.max(0, e.cols - 1) }) : 'A1'; },
    /** Last non-empty row number (1-based) in a column. */
    lastRow(col = 'A'): number { const c = lettersToCol(col); const sh = s(); for (let r = sh.rows.length - 1; r >= 0; r--) if (getRaw(sh, r, c) !== null) return r + 1; return 0; },
    select(a1: string) { const r = rg(a1); this.activate(); st().select(s().id, { r: r.r1, c: r.c1 }, { r: r.r2, c: r.c2 }); },
    selection(): string { return rangeToA1(st().selectedRange(s().id)); },
    activate() { if (st().activeSheetId !== s().id) st().setActiveSheet(s().id); },
    rename(name: string) { st().renameSheet(s().id, name); sheetName = name; },
    /** Copies the sheet (same data, formulas and formatting) right after it, optionally under a new name. Returns the copy's name. */
    duplicate(name?: string): string {
      tick();
      const before = new Set(st().wb.sheets.map(x => x.id));
      st().duplicateSheet(s().id);
      const copy = st().wb.sheets.find(x => !before.has(x.id));
      if (!copy) throw new Error(`Could not duplicate sheet "${s().name}"`);
      if (name && name.trim() && name.trim() !== copy.name) st().renameSheet(copy.id, name.trim());
      return st().wb.sheets.find(x => x.id === copy.id)!.name;
    },
    freeze(rows: number, cols = 0) { this.activate(); st().setFreeze(rows, cols); },
    autoFilter() { this.activate(); st().toggleFilter(); },
    /** Merges a range of cells into one, e.g. sheet.mergeCells("A1:C1"). */
    mergeCells(a1: string, mode: 'merge' | 'center' | 'across' = 'merge') {
      tick();
      const act = st().activeSheetId;
      st().setActiveSheet(s().id);
      st().merge(rg(a1), mode);
      st().setActiveSheet(act);
    },
    unmergeCells(a1: string) {
      tick();
      const act = st().activeSheetId;
      st().setActiveSheet(s().id);
      st().unmerge(rg(a1));
      st().setActiveSheet(act);
    },
    /** Sets the pixel width of one column, by heading or letter, e.g. sheet.setColumnWidth("Sales", 120). */
    setColumnWidth(column: string, width: number) { tick(); st().setColWidth(s().id, [lettersToCol(this.findColumn(column))], width); },
    /** Sets the sheet's tab colour (a hex string, or undefined/"" to clear it). */
    setTabColor(color?: string) { st().setTabColor(s().id, color || undefined); },
    /** Add a chart over the cells, e.g. sheet.addChart("A1:C13", "line", "Sales by month"). Returns its id. */
    addChart(a1: string, type: SheetChartType = 'column', title?: string, at?: { x?: number; y?: number; width?: number; height?: number }): string {
      tick();
      const sh = s(), r = rg(a1);
      const id = newId('ch');
      st().updateSheet(sh.id, x => ({ ...x, charts: [...(x.charts ?? []), { id, type, title, source: { sheetId: sh.id, range: r }, x: at?.x ?? 40, y: at?.y ?? 40, w: at?.width ?? 480, h: at?.height ?? 290, seriesInRows: r.c2 - r.c1 > r.r2 - r.r1 }] }), 'Add chart');
      return id;
    },
    /** Remove all charts from the sheet. */
    deleteCharts() { tick(); st().updateSheet(s().id, x => ({ ...x, charts: [] }), 'Delete charts'); },
    columnLetter: (n: number) => colToLetters(n - 1),

    // ── data helpers (used by English macros; handy in JavaScript too) ──
    /** Work on one table of the sheet from now on: useTable(2) or useTable("Sales"). Default is the biggest table. */
    useTable(which: string | number) { tableSel = which; const sh = s(); if (!dataBlock(sh)) throw new Error(`Sheet "${sh.name}" is empty`); return this; },
    /**
     * Column letter of a heading, e.g. findColumn("Name") → "B". Accepts a letter, abbreviations ("dept"),
     * a single word of a longer heading ("name" → "Client Name") and small typos. When several headings
     * fit, `value` picks the one that contains it.
     */
    findColumn(name: string, value?: unknown): string {
      const sh = s(), b = dataBlock(sh);
      if (!b) throw new Error(`Sheet "${sh.name}" is empty`);
      const heads: { c: number; h: string }[] = [];
      for (let c = b.c1; c <= b.c2; c++) { const v = st().engine.getValue(sh.id, b.r1, c); if (v !== null && v !== '') heads.push({ c, h: String(plain(v)) }); }
      const hits = matchHeaders(String(name), heads.map(x => x.h));
      let hit = hits[0];
      if (hits.length > 1 && value !== undefined && value !== null && value !== '') {
        const want = String(value).toLowerCase();
        const has = (h: string, exact: boolean) => { const c = heads.find(x => x.h === h)!.c; for (let r = b.r1 + 1; r <= b.r2; r++) { const v = st().engine.getValue(sh.id, r, c); if (v === null || v === '') continue; const t = String(plain(v)).toLowerCase(); if (exact ? t === want : t.includes(want)) return true; } return false; };
        hit = hits.find(h => has(h, true)) ?? hits.find(h => has(h, false)) ?? hit;
      }
      if (hit) return colToLetters(heads.find(x => x.h === hit)!.c);
      if (/^[A-Za-z]{1,3}$/.test(String(name))) return String(name).toUpperCase();
      // the name may not be a heading at all: use the column that holds the value
      if (value !== undefined && value !== null && value !== '') { try { const h = this.columnWithValue(value); return colToLetters(heads.find(x => x.h === h)?.c ?? b.c1); } catch { /* fall through */ } }
      throw new Error(`No column called "${name}" on sheet "${sh.name}". Columns are: ${heads.map(x => x.h).join(', ') || '(none)'}`);
    },
    /** Headings of the data block. */
    headers(): string[] {
      const sh = s(), b = dataBlock(sh);
      if (!b) return [];
      const out: string[] = [];
      for (let c = b.c1; c <= b.c2; c++) out.push(String(plain(st().engine.getValue(sh.id, b.r1, c)) ?? ''));
      return out;
    },
    /**
     * Heading row plus every row that meets the condition, e.g. rowsWhere("Name", "eq", "Raju"),
     * or several conditions at once: rowsWhere([["Name", "eq", "Raju"], ["Amount", ">", 100]]).
     */
    rowsWhere(column: string | MacroCondition[], op: MacroOp = 'eq', value: unknown = '', value2?: unknown): unknown[][] {
      tick();
      const sh = s(), b = dataBlock(sh);
      if (!b) return [];
      const conds = this.compileConds(Array.isArray(column) ? column : [[column, op, value, value2]]);
      const out: unknown[][] = [];
      const row = (r: number) => { const x: unknown[] = []; for (let j = b.c1; j <= b.c2; j++) x.push(plain(st().engine.getValue(sh.id, r, j))); return x; };
      out.push(row(b.r1));
      for (let r = b.r1 + 1; r <= b.r2; r++) if (conds.every(k => k.test(r))) out.push(row(r));
      // nothing matched exactly: "Support" also finds "Support Team", like a search would
      if (out.length === 1 && conds.some(k => k.loose)) {
        for (let r = b.r1 + 1; r <= b.r2; r++) if (conds.every(k => (k.loose ?? k.test)(r))) out.push(row(r));
      }
      return out;
    },
    /** Row tests for a list of conditions; an { any: [...] } entry holds when one of its conditions does. */
    compileConds(list: MacroCondition[]): { test: (r: number) => boolean; loose?: (r: number) => boolean }[] {
      const sh = s();
      const get = (r: number, c: number) => st().engine.getValue(sh.id, r, c);
      return list.map(item => {
        if (!Array.isArray(item)) {
          const subs = this.compileConds(item.any);
          return { test: (r: number) => subs.some(k => k.test(r)) };
        }
        const [col, o, v0, v2] = item;
        const c = lettersToCol(this.findColumn(col, hintOf(o ?? 'eq', v0)));
        // "above average": compare with the column's own average or median, not with the word
        let v = v0;
        const stat = typeof v0 === 'string' && toOp(o ?? 'eq') !== 'eq' ? /^\s*(?:the\s+)?(average|avg|mean|median)\s*$/i.exec(v0) : null;
        const b = stat ? dataBlock(sh) : null;
        if (stat && b) {
          const xs: number[] = [];
          for (let r = b.r1 + 1; r <= b.r2; r++) { const x = get(r, c); if (typeof x === 'number') xs.push(x); }
          xs.sort((p, q) => p - q);
          v = !xs.length ? 0 : /median/i.test(stat[1]) ? (xs.length % 2 ? xs[(xs.length - 1) / 2] : (xs[xs.length / 2 - 1] + xs[xs.length / 2]) / 2) : xs.reduce((p, q) => p + q, 0) / xs.length;
        }
        const t = condTest(o ?? 'eq', v, v2);
        const lw = toOp(o ?? 'eq') === 'eq' && typeof v === 'string' && isNaN(Number(v)) && v.trim().length >= 2 ? makeConditionTest('contains', v.trim(), undefined) : undefined;
        return { test: (r: number) => t(get(r, c)), loose: lw ? (r: number) => lw(get(r, c)) : undefined };
      });
    },
    /** A test for a sheet row number: one condition, or several that must all hold. */
    rowTest(column: string | MacroCondition[], op: MacroOp = 'eq', value: unknown = '', value2?: unknown): (r: number) => boolean {
      const sh = s();
      void sh;
      const conds = this.compileConds(Array.isArray(column) ? column : [[column, op, value, value2]]);
      return r => conds.every(k => k.test(r));
    },
    /** Heading of the first column that contains `value` (used when a filter names only a value). */
    columnWithValue(value: unknown): string {
      const sh = s(), b = dataBlock(sh);
      if (!b) throw new Error(`Sheet "${sh.name}" is empty`);
      const want = String(value ?? '').toLowerCase();
      for (let c = b.c1; c <= b.c2; c++) for (let r = b.r1 + 1; r <= b.r2; r++) {
        const v = st().engine.getValue(sh.id, r, c);
        if (v !== null && String(plain(v)).toLowerCase() === want) return String(plain(st().engine.getValue(sh.id, b.r1, c)) ?? colToLetters(c));
      }
      throw new Error(`"${value}" isn't in any column of sheet "${sh.name}". Say which column to filter, e.g. filter Name is ${value}`);
    },
    /** Turn on the sheet's filter buttons and filter one column, like Data → Filter. */
    filter(column: string, op: MacroOp, value: unknown = '', value2?: unknown) {
      tick();
      const sh = s(), b = dataBlock(sh);
      if (!b) throw new Error(`Sheet "${sh.name}" is empty`);
      const c = lettersToCol(this.findColumn(column, hintOf(op, value)));
      let crit: FilterCriterion;
      if (op === 'oneOf' || op === 'noneOf' || op === 'has' || op === 'hasNot') {
        // several values: tick those in the filter list, like picking them in Excel
        const test = condTest(op, value), keep = new Set<string>();
        for (let r = b.r1 + 1; r <= b.r2; r++) { const v = st().engine.getValue(sh.id, r, c); if (test(v)) keep.add(formatValue(v, getStyle(sh, r, c)?.nf).text); }
        crit = { kind: 'values', values: [...keep] };
      } else crit = { kind: 'condition', op: toOp(op), value: String(value ?? ''), value2: value2 === undefined ? undefined : String(value2) };
      st().updateSheet(sh.id, x => ({ ...x, filter: { range: x.filter?.range ?? b, criteria: { ...(x.filter?.criteria ?? {}), [c]: crit } } }), 'Filter');
    },
    /** Remove the filter from the sheet. */
    clearFilter() { tick(); st().updateSheet(s().id, x => ({ ...x, filter: undefined }), 'Remove filter'); },
    /**
     * Copy the heading row and the matching rows (all rows when no condition) to
     * another sheet, keeping number formats and column widths. Returns the number of rows copied.
     */
    /** Keep only these columns (headings or letters, in this order) in the next copyRowsTo. */
    onlyColumns(columns: string[]) { onlyCols = columns.length ? columns : null; },
    copyRowsTo(target: string, column?: string | MacroCondition[], op?: MacroOp, value?: unknown, value2?: unknown): number {
      tick();
      const sh = s(), b = dataBlock(sh);
      if (!b) return 0;
      let rows = column && (!Array.isArray(column) || column.length) ? this.rowsWhere(column, op ?? 'eq', value, value2) : this.getValues(rangeToA1(b));
      // only the columns asked for, in the order they were named
      const keep = onlyCols ? onlyCols.map(c => lettersToCol(this.findColumn(c)) - b.c1) : null;
      onlyCols = null;
      if (keep) rows = rows.map(r => keep.map(j => r[j]));
      const out = workbookApi().sheetOrNew(target);
      if (out.name.toLowerCase() === sh.name.toLowerCase()) throw new Error('Pick a different sheet to copy the results to');
      out.clear(out.usedRange(), 'all');
      out.setValues('A1', rows);
      const n = keep ? keep.length : b.c2 - b.c1 + 1;
      const src = (j: number) => b.c1 + (keep ? keep[j] : j);
      out.format(`A1:${colToLetters(n - 1)}1`, { bold: true });
      const dst = st().wb.sheets.find(x => x.name.toLowerCase() === out.name.toLowerCase())!;
      st().updateSheet(dst.id, x => {
        const styles = { ...x.styles }, colWidths = { ...x.colWidths };
        for (let j = 0; j < n; j++) {
          const nf = getStyle(sh, b.r1 + 1, src(j))?.nf;
          if (sh.colWidths[src(j)]) colWidths[j] = sh.colWidths[src(j)];
          if (nf) for (let i = 1; i < rows.length; i++) styles[`${i}:${j}`] = { ...(styles[`${i}:${j}`] ?? {}), nf };
        }
        return { ...x, styles, colWidths };
      }, 'Copy formats');
      return rows.length - 1;
    },
    /** Delete every data row whose `column` meets the condition. Returns how many were deleted. */
    deleteRowsWhere(column: string | MacroCondition[], op: MacroOp = 'eq', value: unknown = '', value2?: unknown): number {
      tick();
      const sh = s(), b = dataBlock(sh);
      if (!b) return 0;
      const hit = this.rowTest(column, op, value, value2);
      const kept: Raw[][] = [];
      let removed = 0;
      for (let r = b.r1 + 1; r <= b.r2; r++) {
        if (hit(r)) { removed++; continue; }
        const row: Raw[] = [];
        for (let j = b.c1; j <= b.c2; j++) row.push(getRaw(sh, r, j));
        kept.push(row);
      }
      if (!removed) return 0;
      const grid: Raw[][] = [];
      for (let i = 0; i <= b.r2 - b.r1 - 1; i++) grid.push(i < kept.length ? kept[i] : Array(b.c2 - b.c1 + 1).fill(null));
      st().setRangeRaw(sh.id, b.r1 + 1, b.c1, grid, 'Delete rows');
      return removed;
    },
    /** Rename a column heading. */
    renameColumn(column: string, name: string) {
      tick();
      const sh = s(), b = dataBlock(sh);
      if (!b) throw new Error(`Sheet "${sh.name}" is empty`);
      const c = lettersToCol(this.findColumn(column));
      st().setRangeRaw(sh.id, b.r1, c, [[name]], 'Rename column');
    },
    /** Put `value` in every empty cell of the data (or of one column). Returns how many cells. */
    fillBlanks(value: unknown, column?: string): number {
      tick();
      const sh = s(), b = dataBlock(sh);
      if (!b) return 0;
      const cols: number[] = [];
      if (column) cols.push(lettersToCol(this.findColumn(column)));
      else for (let c = b.c1; c <= b.c2; c++) cols.push(c);
      let n = 0;
      for (const c of cols) {
        const grid: Raw[][] = [];
        let any = false;
        for (let r = b.r1 + 1; r <= b.r2; r++) {
          const raw = getRaw(sh, r, c);
          const empty = raw === null || raw === '';
          if (empty) { any = true; n++; }
          grid.push([empty ? (value as Raw) : raw]);
        }
        if (any) st().setRangeRaw(sh.id, b.r1 + 1, c, grid, 'Fill blanks');
      }
      return n;
    },
    /** Delete one sheet row by its number (1 is the first row of the sheet). */
    deleteRow(row: number) { tick(); this.activate(); st().deleteRows(row - 1, 1); },
    /** Bold a whole column's cells (heading included). */
    boldColumn(column: string) {
      tick();
      const sh = s(), b = dataBlock(sh);
      if (!b) return;
      const c = lettersToCol(this.findColumn(column));
      st().styleRange(sh.id, { r1: b.r1, c1: c, r2: b.r2, c2: c }, { b: true });
    },
    /** Remove duplicate data rows (all columns compared). Returns how many were removed. */
    removeDuplicates(): number {
      tick();
      const sh = s(), b = dataBlock(sh);
      if (!b) return 0;
      this.activate();
      const cols: number[] = [];
      for (let c = b.c1; c <= b.c2; c++) cols.push(c);
      return st().removeDuplicates(b, cols, true);
    },
    /** Fill colour for the data rows whose `column` meets the condition. Returns how many rows. */
    highlightWhere(column: string | MacroCondition[], op: MacroOp = 'eq', value: unknown = '', color = '#fef08a', value2?: unknown): number {
      tick();
      const sh = s(), b = dataBlock(sh);
      if (!b) return 0;
      const hit = this.rowTest(column, op, value, value2);
      let n = 0;
      for (let r = b.r1 + 1; r <= b.r2; r++) if (hit(r)) { st().styleRange(sh.id, { r1: r, c1: b.c1, r2: r, c2: b.c2 }, { bg: color }); n++; }
      return n;
    },
    /** Number format for a whole data column: "currency", "percent", "date", "number", "integer", "text" or a format code. */
    formatColumn(column: string, format: string, currency?: string) {
      tick();
      const sh = s(), b = dataBlock(sh);
      if (!b) return;
      const c = lettersToCol(this.findColumn(column));
      const code = { percent: '0.00%', date: 'dd-mmm-yyyy', number: '#,##0.00', integer: '#,##0', text: '@' }[format.toLowerCase()]
        ?? (/^(currency|money)$/i.test(format) ? currencyFormat({ code: currency ?? defaultCurrencyCode(st().wb.settings) }) : format);
      st().styleRange(sh.id, { r1: b.r1 + 1, c1: c, r2: b.r2, c2: c }, { nf: code });
    },
    /** Turns text wrapping on (or off) for a whole data column, by heading or letter. */
    wrapColumn(column: string, on = true) {
      tick();
      const sh = s(), b = dataBlock(sh);
      if (!b) return;
      const c = lettersToCol(this.findColumn(column));
      st().styleRange(sh.id, { r1: b.r1, c1: c, r2: b.r2, c2: c }, { wrap: on });
    },
    /** Horizontal text alignment for a whole data column (heading included), by heading or letter. */
    alignColumn(column: string, align: 'left' | 'center' | 'right') {
      tick();
      const sh = s(), b = dataBlock(sh);
      if (!b) return;
      const c = lettersToCol(this.findColumn(column));
      st().styleRange(sh.id, { r1: b.r1, c1: c, r2: b.r2, c2: c }, { ha: align });
    },
    /** Tidies the sheet: drops empty rows/columns above and left of the data, styles and freezes the header, sets number formats and column widths. Returns what changed. */
    autoFormat(): string[] { tick(); return st().autoFormat(s().id); },
    /** Adds a 3-colour scale (green low, red high, as in the ribbon's first preset) to a range, e.g. sheet.addColorScale("B2:B10"). Pass `mid` as "" for two colours. */
    addColorScale(a1: string, min = '#63be7b', max = '#f8696b', mid = '#ffeb84') {
      tick();
      const r = rg(a1), act = st().activeSheetId;
      st().setActiveSheet(s().id);
      try { st().addCondFormat({ kind: 'scale', range: r, min, mid: mid || undefined, max }); } finally { st().setActiveSheet(act); }
    },
    /** Adds data bars to a range, e.g. sheet.addDataBars("B2:B10"). */
    addDataBars(a1: string, color = '#638ec6') {
      tick();
      const r = rg(a1), act = st().activeSheetId;
      st().setActiveSheet(s().id);
      try { st().addCondFormat({ kind: 'bar', range: r, color }); } finally { st().setActiveSheet(act); }
    },
    /** Removes conditional formatting (colour scales, data bars, icon sets, rules) from a range. */
    removeConditionalFormat(a1: string) {
      tick();
      const r = rg(a1), act = st().activeSheetId;
      st().setActiveSheet(s().id);
      try { st().removeCondFormats(r); } finally { st().setActiveSheet(act); }
    },
    /** Splits a column of delimited text into separate columns, e.g. sheet.textToColumns("A1:A10", ","). */
    textToColumns(a1: string, delimiter: string) {
      tick();
      const r = rg(a1), act = st().activeSheetId;
      st().setActiveSheet(s().id);
      st().textToColumns(r, delimiter);
      st().setActiveSheet(act);
    },
    /** Unlocks (or, with false, re-locks) a range so it stays editable while the sheet is protected. */
    setUnlocked(a1: string, unlocked = true) { tick(); st().setUnlocked(s().id, rg(a1), unlocked); },
    /** Widens every used column to fit its longest value, like double-clicking a column border. */
    autoFitColumns() {
      tick();
      const sh = s(), cols = Array.from({ length: usedExtent(sh).cols }, (_, i) => i);
      const w = fitColumnWidths(sh, cols, (r, c) => st().engine.getValue(sh.id, r, c), st().wb.tables);
      st().updateSheet(sh.id, x => withColWidths(x, w), 'AutoFit columns');
    },
    /** Inserts a manual page break above and left of a cell, like Excel's Insert Page Break at that cell. */
    insertPageBreak(a1: string) { tick(); const a = cell(a1); st().updateSheet(s().id, x => ({ ...x, pageSetup: insertPageBreakOp(x.pageSetup, a) }), 'Insert page break'); },
    /** Removes the manual page break above and left of a cell. */
    removePageBreak(a1: string) { tick(); const a = cell(a1); st().updateSheet(s().id, x => ({ ...x, pageSetup: removePageBreakOp(x.pageSetup, a) }), 'Remove page break'); },
    /** Clears every manual page break on this sheet. */
    resetPageBreaks() { tick(); st().updateSheet(s().id, x => ({ ...x, pageSetup: resetPageBreaksOp(x.pageSetup) }), 'Reset all page breaks'); },
    /** Saves the current filter/sort on a range as a named filter view, e.g. sheet.createFilterView("A1:C10", "Open orders"). */
    createFilterView(a1: string, name?: string) { tick(); this.select(a1); st().createFilterView(name); },
    /** Switches to a named filter view (or, with no name, back to the sheet's own filter). */
    showFilterView(name?: string) {
      tick();
      const id = name ? s().filterViews?.find(v => v.name.toLowerCase() === name.toLowerCase())?.id ?? null : null;
      if (name && id === null) throw new Error(`No filter view named "${name}"`);
      st().showFilterView(id);
    },
    /** Renames a filter view. */
    renameFilterView(name: string, newName: string) {
      tick();
      const v = s().filterViews?.find(v => v.name.toLowerCase() === name.toLowerCase());
      if (!v) throw new Error(`No filter view named "${name}"`);
      st().renameFilterView(v.id, newName);
    },
    /** Deletes a filter view. */
    deleteFilterView(name: string) {
      tick();
      const v = s().filterViews?.find(v => v.name.toLowerCase() === name.toLowerCase());
      if (!v) throw new Error(`No filter view named "${name}"`);
      st().deleteFilterView(v.id);
    },
    /** Duplicates a filter view. */
    duplicateFilterView(name: string) {
      tick();
      const v = s().filterViews?.find(v => v.name.toLowerCase() === name.toLowerCase());
      if (!v) throw new Error(`No filter view named "${name}"`);
      st().duplicateFilterView(v.id);
    },
    /** Names a range on this sheet, e.g. sheet.nameRange("A1:A10", "Prices"), usable in formulas as Prices. */
    nameRange(a1: string, name: string) {
      tick();
      const r = rg(a1), sh = s();
      const ref = `${quoteSheetName(sh.name)}!${rangeToA1(r)}`;
      const names = st().wb.names ?? [];
      st().setNames([...names.filter(n => n.name.toLowerCase() !== name.toLowerCase()), { name, ref }]);
    },
    /** Removes a named range. */
    deleteName(name: string) {
      tick();
      st().setNames((st().wb.names ?? []).filter(n => n.name.toLowerCase() !== name.toLowerCase()));
    },
    /** Restricts a range to a dropdown list of values, e.g. sheet.addDropdown("B2:B10", ["Yes", "No"]). */
    addDropdown(a1: string, options: string[]) {
      tick();
      const r = rg(a1), sh = s();
      st().addValidation(sh.id, { range: r, rule: { kind: 'list', source: options.join(',') }, allowBlank: true, strict: true });
    },
    /** Removes data validation (e.g. a dropdown) from a range. */
    removeDropdown(a1: string) { tick(); st().removeValidations(s().id, rg(a1)); },
    /** Sets (or, with no text, removes) a cell note. */
    setNote(a1: string, text: string | null) { tick(); const a = cell(a1); st().setNote(s().id, a.r, a.c, text); },
    /** Sets (or, with no url, removes) a cell's hyperlink. */
    setLink(a1: string, url: string | null, label?: string) { tick(); const a = cell(a1); st().setLink(s().id, a.r, a.c, url, label); },
    /** Adds a comment thread to a cell, e.g. sheet.addComment("A1", "Check this total"). */
    addComment(a1: string, text: string, assign?: string) { tick(); const a = cell(a1); st().addComment(s().id, a.r, a.c, text, assign ? { assign } : undefined); },
    /** Marks a cell's comment thread resolved (or, with false, reopens it). */
    resolveComment(a1: string, resolved = true) { tick(); const a = cell(a1); st().resolveComment(s().id, a.r, a.c, resolved); },
    /** Removes a cell's whole comment thread. */
    deleteComment(a1: string) { tick(); const a = cell(a1); st().deleteComment(s().id, a.r, a.c); },
    /** Turns the cells of a range into checkboxes, e.g. sheet.insertCheckboxes("A2:A10"). */
    insertCheckboxes(a1: string) { tick(); this.select(a1); st().insertCheckboxes(s().id); },
    /** Draws a border around the outside of a range, e.g. sheet.borderRange("A1:C10"). */
    borderRange(a1: string, color = '#000000') {
      tick();
      const r = rg(a1), sh = s();
      // only the edge cells need a new border side; a corner needs two, merged with whatever border it already has
      for (let i = r.r1; i <= r.r2; i++) {
        for (let j = r.c1; j <= r.c2; j++) {
          const edge = i === r.r1 || i === r.r2 || j === r.c1 || j === r.c2;
          if (!edge) continue;
          const bd: Record<string, string> = { ...(getStyle(sh, i, j)?.bd ?? {}) };
          if (i === r.r1) bd.t = color;
          if (i === r.r2) bd.b = color;
          if (j === r.c1) bd.l = color;
          if (j === r.c2) bd.r = color;
          st().styleRange(sh.id, { r1: i, c1: j, r2: i, c2: j }, { bd });
        }
      }
    },
    /** Bold the heading row. */
    boldHeader() { const b = dataBlock(s()); if (b) st().styleRange(s().id, { ...b, r2: b.r1 }, { b: true }); },
    italicHeader() { const b = dataBlock(s()); if (b) st().styleRange(s().id, { ...b, r2: b.r1 }, { i: true }); },
    underlineHeader() { const b = dataBlock(s()); if (b) st().styleRange(s().id, { ...b, r2: b.r1 }, { u: true }); },
    /** Add a "Total" row under the data with SUM for each number column (or only the named ones). */
    addTotalRow(columns?: string[]): string {
      tick();
      const sh = s(), b = dataBlock(sh);
      if (!b) throw new Error(`Sheet "${sh.name}" is empty`);
      const only = columns?.map(x => lettersToCol(this.findColumn(x)));
      const r = b.r2 + 1;
      const cells: [string, string][] = [];
      for (let c = b.c1; c <= b.c2; c++) {
        const v = st().engine.getValue(sh.id, b.r1 + 1, c);
        if (only ? only.includes(c) : typeof v === 'number') cells.push([colToLetters(c) + (r + 1), `=SUM(${colToLetters(c)}${b.r1 + 2}:${colToLetters(c)}${r})`]);
      }
      const label = colToLetters(b.c1) + (r + 1);
      if (!cells.some(([a]) => a === label)) this.setValue(label, 'Total');
      for (const [a, f] of cells) this.setValue(a, f);
      st().styleRange(sh.id, { r1: r, c1: b.c1, r2: r, c2: b.c2 }, { b: true, bd: { t: '#4472c4' } });
      return `${label}:${colToLetters(b.c2)}${r + 1}`;
    },
    /** Sum / average / count / min / max of a column (numbers only for the maths ones). */
    stat(column: string, fn: StatFn, where: MacroCondition[] = []): number {
      const sh = s(), b = dataBlock(sh);
      if (!b) return 0;
      // "count" with no column counts rows
      const c = column ? lettersToCol(this.findColumn(column)) : -1;
      const conds = this.compileConds(where);
      const nums: number[] = [], vals: unknown[] = [];
      let count = 0;
      for (let r = b.r1 + 1; r <= b.r2; r++) {
        if (!conds.every(k => k.test(r))) continue;
        if (c < 0) { let any = false; for (let j = b.c1; j <= b.c2 && !any; j++) { const x = st().engine.getValue(sh.id, r, j); any = x !== null && x !== ''; } if (any) count++; continue; }
        const v = st().engine.getValue(sh.id, r, c); if (v !== null && v !== '') { count++; vals.push(v); } if (typeof v === 'number') nums.push(v);
      }
      return reduceStat(fn, nums, vals, count);
    },
    /** Sum multiple columns for rows matching conditions: sumColumns(["english_marks", "hindi_marks"], [["Name", "eq", "meeket"]]). */
    sumColumns(columns: string[], where: MacroCondition[] = []): number {
      tick();
      const sh = s(), b = dataBlock(sh);
      if (!b) return 0;
      const conds = this.compileConds(where);
      const colIndices = columns.map(c => lettersToCol(this.findColumn(c)));
      let total = 0;
      for (let r = b.r1 + 1; r <= b.r2; r++) {
        if (!conds.every(k => k.test(r))) continue;
        for (const c of colIndices) {
          const v = st().engine.getValue(sh.id, r, c);
          if (typeof v === 'number' && isFinite(v)) total += v;
          else if (typeof v === 'string' && v.trim() !== '' && !isNaN(Number(v))) total += Number(v);
        }
      }
      return total;
    },
    /** One number per value of a column: statBy("Grade", "", "count") → [["G4", 12], ["G3", 7]], biggest first. */
    statBy(by: string, column: string, fn: StatFn, where: MacroCondition[] = []): [string, number][] {
      const sh = s(), b = dataBlock(sh);
      if (!b) return [];
      const g = lettersToCol(this.findColumn(by));
      const c = column ? lettersToCol(this.findColumn(column)) : -1;
      const conds = this.compileConds(where);
      const groups = new Map<string, { label: string; n: number; nums: number[]; vals: unknown[] }>();
      for (let r = b.r1 + 1; r <= b.r2; r++) {
        if (!conds.every(k => k.test(r))) continue;
        const kv = st().engine.getValue(sh.id, r, g);
        const label = kv === null || kv === '' ? '(Blank)' : String(kv).trim();
        const x = groups.get(label.toLowerCase()) ?? { label, n: 0, nums: [], vals: [] };
        groups.set(label.toLowerCase(), x);
        if (c < 0) { x.n++; continue; }
        const v = st().engine.getValue(sh.id, r, c); if (v !== null && v !== '') { x.n++; x.vals.push(v); } if (typeof v === 'number') x.nums.push(v);
      }
      return [...groups.values()].map(x => [x.label, reduceStat(fn, x.nums, x.vals, x.n)] as [string, number]).sort((a, b2) => b2[1] - a[1]);
    },
    /**
     * The same table as statBy written to another sheet (made if missing), with headings:
     * statByTo("Count", "Customer Name", "", "count", [], "Count of Employees"). This sheet is
     * left as it is. Returns the number of groups written.
     */
    statByTo(target: string, by: string, column: string, fn: StatFn, where: MacroCondition[] = [], valueHeading?: string, extra: string[] = []): number {
      tick();
      const sh = s();
      if (target.trim().toLowerCase() === sh.name.toLowerCase()) throw new Error('Pick a different sheet for the table, so this one stays as it is');
      const t = this.statBy(by, column, fn, where);
      const heads = this.headers();
      const byHead = heads.find(h => h.toLowerCase() === by.toLowerCase()) ?? heads[lettersToCol(this.findColumn(by)) - (dataBlock(sh)?.c1 ?? 0)] ?? by;
      const out = workbookApi().sheetOrNew(target);
      out.clear(out.usedRange(), 'all');
      // more about each group: the values of other columns on its rows ("Customer Success Unit" of each customer)
      const b = dataBlock(sh)!;
      const g = lettersToCol(this.findColumn(by));
      const xs = extra.map(x => lettersToCol(this.findColumn(x)));
      const conds = this.compileConds(where);
      const seen = new Map<string, Set<string>[]>();
      for (let r = b.r1 + 1; r <= b.r2 && xs.length; r++) {
        if (!conds.every(k => k.test(r))) continue;
        const kv = st().engine.getValue(sh.id, r, g);
        const key = (kv === null || kv === '' ? '(Blank)' : String(kv).trim()).toLowerCase();
        const sets = seen.get(key) ?? xs.map(() => new Set<string>());
        seen.set(key, sets);
        xs.forEach((c, j) => { const v = st().engine.getValue(sh.id, r, c); if (v !== null && v !== '') sets[j].add(String(plain(v)).trim()); });
      }
      const extraHeads = xs.map(c => heads[c - b.c1] ?? '');
      out.setValues('A1', [[byHead, valueHeading || (fn === 'count' ? 'Count' : `${fn} of ${column}`), ...extraHeads], ...t.map(([k, v]) => [k, Number.isFinite(v) ? Math.round(v * 1e6) / 1e6 : v, ...(seen.get(k.toLowerCase()) ?? []).map(set => [...set].join(', '))])]);
      out.format(`A1:${colToLetters(1 + xs.length)}1`, { bold: true });
      return t.length;
    },
    /** Sort the data block by a column (heading name or letter). */
    sortBy(column: string, ascending = true) {
      const b = dataBlock(s());
      if (!b) return;
      this.sort(rangeToA1(b), [{ column: this.findColumn(column), ascending }], true);
    },
    /** Sort by several columns in turn: sortByMany([["Location", true], ["Aging", false]]). */
    sortByMany(keys: [string, boolean?][]) {
      const b = dataBlock(s());
      if (!b) return;
      this.sort(rangeToA1(b), keys.map(([column, ascending]) => ({ column: this.findColumn(column), ascending: ascending !== false })), true);
    },
    /** Delete a whole data column by its heading (or letter). */
    deleteColumn(column: string) {
      const letter = this.findColumn(column);
      this.deleteColumns(letter, 1);
    },
    /** The data block (heading row + data), e.g. "A1:F120". */
    dataRange(): string { const b = dataBlock(s()); return b ? rangeToA1(b) : 'A1'; },
  };
}

export function workbookApi() {
  const st = () => useStore.getState();
  return {
    get name() { return st().wb.name; },
    get sheets(): string[] { return st().wb.sheets.map(s => s.name); },
    sheet: (name: string) => sheetApi(name),
    get activeSheet() { return sheetApi(st().wb.sheets.find(s => s.id === st().activeSheetId)!.name); },
    /** The sheet with this name, created first if it doesn't exist. */
    sheetOrNew(name: string) {
      const have = st().wb.sheets.find(x => x.name.toLowerCase() === name.toLowerCase());
      return have ? sheetApi(have.name) : this.addSheet(name);
    },
    hasSheet: (name: string) => st().wb.sheets.some(x => x.name.toLowerCase() === name.toLowerCase()),
    hideSheet(name: string) { const sh = st().wb.sheets.find(x => x.name.toLowerCase() === name.toLowerCase()); if (!sh) throw new Error(`No sheet named "${name}"`); st().hideSheet(sh.id, true); },
    unhideSheet(name: string) { const sh = st().wb.sheets.find(x => x.name.toLowerCase() === name.toLowerCase()); if (!sh) throw new Error(`No sheet named "${name}"`); st().hideSheet(sh.id, false); },
    deleteSheet(name: string) { const sh = st().wb.sheets.find(x => x.name.toLowerCase() === name.toLowerCase()); if (!sh) throw new Error(`No sheet named "${name}"`); st().deleteSheet(sh.id); },
    protectSheet(name: string, password?: string) { const sh = st().wb.sheets.find(x => x.name.toLowerCase() === name.toLowerCase()); if (!sh) throw new Error(`No sheet named "${name}"`); st().protectSheet(sh.id, true, password ? { password: hashPassword(password) } : undefined); },
    unprotectSheet(name: string, password?: string) { const sh = st().wb.sheets.find(x => x.name.toLowerCase() === name.toLowerCase()); if (!sh) throw new Error(`No sheet named "${name}"`); st().unprotectSheet(sh.id, password); },
    protectWorkbook(password?: string) { st().protectWorkbook(true, password); },
    unprotectWorkbook(password?: string) { st().protectWorkbook(false, password); },
    /** Move a sheet to the start, the end, or (0-based) a numeric position among the other sheets. */
    moveSheet(name: string, to: 'start' | 'end' | number) {
      const sh = st().wb.sheets.find(x => x.name.toLowerCase() === name.toLowerCase());
      if (!sh) throw new Error(`No sheet named "${name}"`);
      const toIndex = to === 'start' ? 0 : to === 'end' ? st().wb.sheets.length - 1 : to;
      st().moveSheet(sh.id, toIndex);
    },
    addSheet(name?: string) {
      st().addSheet();
      const sh = st().wb.sheets[st().wb.sheets.length - 1];
      if (name) st().renameSheet(sh.id, name);
      return sheetApi(name ? st().wb.sheets.find(s => s.id === sh.id)!.name : sh.name);
    },
    /** Rows of a table as objects keyed by column name. */
    table(name: string): Record<string, unknown>[] {
      const t = st().wb.tables.find(x => x.name.toLowerCase() === name.toLowerCase());
      if (!t) throw new Error(`No table named "${name}"`);
      const ds = st().model.dataset(t.id)!;
      return Array.from({ length: ds.rowCount }, (_, i) => Object.fromEntries(ds.headers.map((h, j) => [h, plain(ds.cols[j][i])])));
    },
    /** Evaluate any formula, e.g. wb.evaluate('SUM(Sales[Revenue])'). */
    evaluate(formula: string): unknown {
      const s = st();
      const r = s.engine.evaluateFormula(formula.startsWith('=') ? formula : '=' + formula, s.activeSheetId);
      return r && typeof r === 'object' && 'rows' in r ? (r as { rows: Value[][] }).rows.map(row => row.map(plain)) : plain(r as Value);
    },
    measure(name: string): unknown {
      const s = st();
      const m = s.wb.measures.find(x => x.name.toLowerCase() === name.toLowerCase());
      if (!m) throw new Error(`No measure named "${name}"`);
      return plain(s.model.evalMeasure(m, []));
    },
    /** Add a measure, e.g. wb.addMeasure("Total Revenue", "SUM(Sales[Revenue])"). */
    addMeasure(name: string, formula: string, table?: string, format?: string): string {
      const s = st();
      const t = (table && s.wb.tables.find(x => x.name.toLowerCase() === table.toLowerCase())) || s.wb.tables[0];
      if (!t) throw new Error('Make a table first: the data model has no tables');
      let n = name.trim() || 'Measure', k = 2;
      while (s.wb.measures.some(m => m.name.toLowerCase() === n.toLowerCase())) n = `${name.trim()} ${k++}`;
      st().addMeasure({ name: n, tableId: t.id, formula: formula.replace(/^=/, ''), format: format ?? '#,##0.##' });
      return n;
    },
    /** Write a measure from a description, e.g. wb.addMeasureFromWords("revenue year to date"). */
    addMeasureFromWords(words: string): string {
      const s = st();
      const m = measureFromEnglish(s.model, words);
      if (!m) throw new Error(`I could not work out a measure from "${words}". Name a column or measure, e.g. "revenue year to date" or "rank customers by sales".`);
      const t = s.wb.tables.find(x => m.formula.includes(x.name + '[') || m.formula.includes(`'${x.name}'[`)) ?? s.wb.tables[0];
      const name = this.addMeasure(m.name, m.formula, t?.name, m.format === 'percent' ? '0.0%' : m.format === 'whole' ? '#,##0' : '#,##0.##');
      st().toast(`Measure "${name}" added. Find it under Data, Measures.`, 'success');
      return name;
    },
    recalculate() { const s = st(); s.engine.fullRecalc(s.wb); useStore.setState({ gen: s.engine.generation }); },
    /**
     * Do a data preparation brief (Power Query and Data view steps, then Name = DAX definitions) and
     * return the report: one line per step, saying what was done, checked or could not be done.
     */
    prepare(brief: string): string[] {
      const r = runPrepBrief(brief);
      if (!r) throw new Error('That does not read as a data preparation brief. Write steps such as "Rename the query to Orders", "Quantity = Whole Number" and measures such as "Total Sales = SUM ( Orders[Sales] )".');
      return r.lines;
    },
    /** Goal Seek, Solver, data tables, scenarios, statement formats and templates (see MACRO_API_DOC). */
    finance: financeApi(),
    /** Automations: wb.automate.add({ trigger, actions }), list(), enable(name), run(name) */
    automate: automateApi(),
    /** Data model extras: hierarchies, roles, view as, field parameters, perspectives, calculated tables */
    model: modelApi(),
    /** The app itself: help, the tour, shortcuts, samples, undo history, high contrast */
    app: appApi(),
    /** Group/outline, table Total Row, Watch Window and Evaluate Formula (see MACRO_API_DOC). */
    excel: excelApi(),
  };
}

// eslint-disable-next-line @typescript-eslint/no-empty-function
const AsyncFunction = Object.getPrototypeOf(async function () {}).constructor as new (...args: string[]) => (...a: unknown[]) => Promise<unknown>;

/**
 * Before code saved in the workbook runs: a workbook from a file whose code is not trusted yet
 * asks first, saying what the code can do. Trusting it is remembered for this exact code.
 * Returns false when the person says no.
 */
export async function confirmWorkbookCode(what: string): Promise<boolean> {
  if (!isRestricted()) return true;
  const { items } = useTrust.getState();
  const ok = await askConfirm('Trust this workbook?',
    `This workbook came from a file and has code or connections someone else may have written (${items.length} item${items.length === 1 ? '' : 's'}). ${describeItems(items)} ${what} only runs if you trust where the file came from. Macros run with the same access as MeeBI itself.`,
    { okLabel: 'Trust and run' });
  if (!ok) return false;
  trustWorkbook(useStore.getState().wb);
  return true;
}

/** Kept for older callers: true when the open workbook's code may run. */
export const areMacrosEnabled = () => !isRestricted();

/**
 * Run a macro. `typed`: the code was made just now from what the person typed or picked (an
 * English command), not saved in the workbook, so it needs no trust prompt.
 */
export async function runMacro(m: Pick<Macro, 'name' | 'code' | 'lang'>, opts: { typed?: boolean } = {}): Promise<MacroResult> {
  const output: string[] = [];
  const t0 = performance.now();
  if (!opts.typed && !(await confirmWorkbookCode(m.lang === 'python' ? 'Its Python' : 'Its macros'))) {
    return { ok: false, output, error: 'This workbook\'s code stays off until you trust it.', ms: 0 };
  }
  if (m.lang === 'python') return (await import('../python/run')).runPython(m);
  const store = useStore.getState();
  const startWb = store.wb;
  const startUndo = store.undoStack;
  const fmt = (x: unknown) => (typeof x === 'string' ? x : JSON.stringify(x));
  const con = { log: (...a: unknown[]) => output.push(a.map(fmt).join(' ')), error: (...a: unknown[]) => output.push('Error: ' + a.map(fmt).join(' ')) };
  const ui = {
    alert: (msg: unknown) => useStore.getState().toast(fmt(msg), 'info'),
    prompt: (title: string, def = '') => askText(title, def),
    confirm: (title: string, msg?: string) => askConfirm(title, msg),
  };
  const active = workbookApi().activeSheet;
  const rawSheet = store.wb.sheets.find(x => x.name.toLowerCase() === active.name.toLowerCase());
  const isHeavy = (rawSheet?.rows?.length ?? 0) > 2000;
  if (isHeavy || m.name) {
    useUi.getState().setLoading({
      title: m.name ? `Running: ${m.name}` : 'Applying edits...',
      stage: 'Updating workbook rows and recalculating...',
      done: 0.35,
      note: 'Applying edits in the background so this page stays responsive.',
    });
    await nextFrame();
  }
  try {
    const { guardLoops, loopGuard, GUARD } = await import('./loopGuard');
    // the browser's stores of saved workbooks are hidden from macros by name (a macro has no reason to
    // read other workbooks); this is a speed bump, not a sandbox, as the trust panel says
    const HIDDEN = ['localStorage', 'sessionStorage', 'indexedDB', 'caches'];
    const fn = new AsyncFunction('wb', 'sheet', 'ui', 'console', GUARD, ...HIDDEN, `"use strict";\n${guardLoops(m.code)}`);
    await fn(workbookApi(), active, ui, con, loopGuard(), ...HIDDEN.map(() => undefined));
    // collapse everything the macro did into one undo step
    const now = useStore.getState();
    if (now.wb !== startWb) useStore.setState({ undoStack: [...startUndo, { wb: startWb, label: `Macro ${m.name}` }], redoStack: [] });
    return { ok: true, output, ms: performance.now() - t0 };
  } catch (e) {
    const now = useStore.getState();
    if (now.wb !== startWb) useStore.setState({ undoStack: [...startUndo, { wb: startWb, label: `Macro ${m.name}` }], redoStack: [] });
    return { ok: false, output, error: (e as Error)?.message ?? String(e), ms: performance.now() - t0 };
  } finally {
    if (isHeavy || m.name) useUi.getState().setLoading(null);
  }
}

export const MACRO_API_DOC = `// Objects available in a macro:
//   sheet  – the active sheet          wb – the workbook
//   ui     – alert / prompt / confirm  console.log – shows in the output panel
//
// sheet.getValue("B2")         sheet.getFormula("B2")     sheet.getValues("A1:C10")
// sheet.setValue("B2", 42)     sheet.setValue("C2", "=A2*B2")
// sheet.setValues("A1", [["Name","Qty"],["Pens",3]])
// sheet.format("A1:C1", { bold: true, fill: "#dbeafe", numberFormat: "#,##0.00" })
// sheet.clear("A2:C100")       sheet.sort("A1:C100", [{ column: "B", ascending: false }])
// sheet.insertRows(5, 2)       sheet.deleteColumns("C")   sheet.freeze(1)
// sheet.lastRow("A")           sheet.usedRange()          sheet.select("A1:B5")
// sheet.addChart("A1:C13", "line", "Sales by month")    (column, bar, line, area, pie, donut, scatter, combo…)
// wb.sheet("Sales")            wb.addSheet("Summary")     wb.sheets
// wb.table("Sales")  → array of row objects              wb.evaluate("SUM(Sales[Revenue])")
// wb.measure("Total Revenue")  await ui.prompt("Your name?")   ui.alert("Done!")
// wb.addMeasure("Total Revenue", "SUM(Sales[Revenue])")  wb.addMeasureFromWords("revenue year to date")
// wb.prepare("Rename the query to Orders. Quantity = Whole Number. Total Sales = SUM ( Orders[Sales] )")  a whole data preparation brief, with a report
//
// wb.finance.goalSeek("B10", 5000000, "B2")   wb.finance.template("loan", { amount: 5000000, rate: 0.085, years: 20 })
// wb.finance.solve({ objective: "B20", goal: "max", vars: "B2:B5", constraints: [{ lhs: "B9", op: "<=", rhs: "100" }] })
// wb.finance.dataTable({ outputs: ["B20"], colInput: "B5", colValues: [0.08, 0.1, 0.12] })
// wb.finance.addScenario("Bull", "B3:B4", [0.12, 0.25])   wb.finance.showScenario("Bull")
// wb.excel.group("3:8")  wb.excel.ungroup("C:E")  wb.excel.collapse("3:8")  wb.excel.expand()  wb.excel.showLevel(1)  wb.excel.clearOutline()
// wb.excel.totalRow("Sales", true)  wb.excel.setTotal("Sales", "Units", "average")  wb.excel.watch("B10")  wb.excel.evaluate("B10")
// wb.finance.scale("L")  (units, K, M, B, L, Cr)   wb.finance.negatives("parens", true)   wb.finance.line("total", "B20:F20")
//
// Working with data by column heading:
// sheet.findColumn("Name") → "B"          sheet.filter("Name", "eq", "Raju")
// sheet.rowsWhere("Amount", ">", 100)     sheet.copyRowsTo("Big", "Amount", ">", 100)
// sheet.copyRowsTo("B", [["Name","eq","Raju"], ["Qty","between",5,10]])
// sheet.deleteRowsWhere("Status", "eq", "Cancelled")   sheet.removeDuplicates()
// sheet.renameColumn("Sales", "Revenue")             sheet.fillBlanks(0, "Sales")   (column optional)
// sheet.deleteRow(5)   sheet.boldColumn("Sales")       highlightWhere("Sales", "gt", "average")
// sheet.highlightWhere("Amount", ">", 5000, "#fecaca")  sheet.sortBy("Amount", false)
// sheet.formatColumn("Amount", "currency", "USD")      sheet.addTotalRow()
// sheet.stat("Amount", "average")        wb.sheetOrNew("B")   wb.hideSheet("B")
// sheet.statBy("Region", "Amount", "sum") → [["North", 900], ["South", 400]]
// sheet.statByTo("By region", "Region", "Amount", "sum")   (the same table on a new sheet)
// sheet.onlyColumns(["Name", "Code"]); sheet.copyRowsTo("Short", [["Grade", "eq", "G4"]])   (only those columns)
// Conditions: eq neq gt gte lt lte between contains notContains begins ends blank notBlank`;

export type SheetApi = ReturnType<typeof sheetApi>;
export type { Sheet };
