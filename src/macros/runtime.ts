// Macro runtime: runs user JavaScript against a small, documented API that
// drives the same store actions as the UI. A whole run is one undo step.

import { useStore } from '../store/store';
import type { CellStyle, Macro, Raw, Sheet, Value, SheetChartType } from '../engine/types';
import { isError } from '../engine/types';
import { parseRange, parseA1, rangeToA1, lettersToCol, colToLetters, newId } from '../engine/address';
import { usedExtent, getRaw } from '../engine/workbook';
import { askConfirm, askText } from '../ui/ask';

export interface MacroResult { ok: boolean; output: string[]; error?: string; ms: number }

const plain = (v: Value) => (isError(v) ? v.code : v);

function sheetApi(initialName: string) {
  let sheetName = initialName;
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
    clear(a1: string, what: 'contents' | 'formats' | 'all' = 'contents') { tick(); st().clearRange(s().id, rg(a1), what); },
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
    /** Used range, e.g. "A1:G601". */
    usedRange(): string { const e = usedExtent(s()); return e.rows ? rangeToA1({ r1: 0, c1: 0, r2: e.rows - 1, c2: Math.max(0, e.cols - 1) }) : 'A1'; },
    /** Last non-empty row number (1-based) in a column. */
    lastRow(col = 'A'): number { const c = lettersToCol(col); const sh = s(); for (let r = sh.rows.length - 1; r >= 0; r--) if (getRaw(sh, r, c) !== null) return r + 1; return 0; },
    select(a1: string) { const r = rg(a1); this.activate(); st().select(s().id, { r: r.r1, c: r.c1 }, { r: r.r2, c: r.c2 }); },
    selection(): string { return rangeToA1(st().selectedRange(s().id)); },
    activate() { if (st().activeSheetId !== s().id) st().setActiveSheet(s().id); },
    rename(name: string) { st().renameSheet(s().id, name); sheetName = name; },
    freeze(rows: number, cols = 0) { this.activate(); st().setFreeze(rows, cols); },
    autoFilter() { this.activate(); st().toggleFilter(); },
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
  };
}

function workbookApi() {
  const st = () => useStore.getState();
  return {
    get name() { return st().wb.name; },
    get sheets(): string[] { return st().wb.sheets.map(s => s.name); },
    sheet: (name: string) => sheetApi(name),
    get activeSheet() { return sheetApi(st().wb.sheets.find(s => s.id === st().activeSheetId)!.name); },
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
    recalculate() { const s = st(); s.engine.fullRecalc(s.wb); useStore.setState({ gen: s.engine.generation }); },
  };
}

// eslint-disable-next-line @typescript-eslint/no-empty-function
const AsyncFunction = Object.getPrototypeOf(async function () {}).constructor as new (...args: string[]) => (...a: unknown[]) => Promise<unknown>;

let macrosEnabled = true;
export const setMacrosEnabled = (b: boolean) => { macrosEnabled = b; };
export const areMacrosEnabled = () => macrosEnabled;

export async function runMacro(m: Pick<Macro, 'name' | 'code'>): Promise<MacroResult> {
  const output: string[] = [];
  const t0 = performance.now();
  if (!macrosEnabled) {
    const ok = await askConfirm('Enable macros?', 'This workbook was opened from a file and contains macros. Macros run code in your browser — only enable them if you trust where the file came from.', { okLabel: 'Enable macros' });
    if (!ok) return { ok: false, output, error: 'Macros are disabled for this workbook.', ms: 0 };
    macrosEnabled = true;
  }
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
  try {
    const fn = new AsyncFunction('wb', 'sheet', 'ui', 'console', `"use strict";\n${m.code}`);
    await fn(workbookApi(), active, ui, con);
    // collapse everything the macro did into one undo step
    const now = useStore.getState();
    if (now.wb !== startWb) useStore.setState({ undoStack: [...startUndo, { wb: startWb, label: `Macro ${m.name}` }], redoStack: [] });
    return { ok: true, output, ms: performance.now() - t0 };
  } catch (e) {
    const now = useStore.getState();
    if (now.wb !== startWb) useStore.setState({ undoStack: [...startUndo, { wb: startWb, label: `Macro ${m.name}` }], redoStack: [] });
    return { ok: false, output, error: (e as Error)?.message ?? String(e), ms: performance.now() - t0 };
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
// wb.measure("Total Revenue")  await ui.prompt("Your name?")   ui.alert("Done!")`;

export type SheetApi = ReturnType<typeof sheetApi>;
export type { Sheet };
