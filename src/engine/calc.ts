// Workbook calculation engine.
//
// Keeps computed values for every formula cell, the dependency graph between
// cells, and dynamic-array spill regions. When the workbook changes, the
// engine diffs row arrays (the store updates immutably, so unchanged rows keep
// their identity) and recomputes only the formulas downstream of the change.

import { CellError, isError, type Workbook, type Sheet, type Table, type Value, type Range, type Raw } from './types';
import { parse, isFormula, type Node, type StructInfo, FormulaSyntaxError } from './formula/parser';
import { evaluate, Matrix, scalar, isLambda, type EvalContext, type Result } from './formula/evaluator';
import { registry } from './formula/functions';
import { inRange } from './address';
import { valueConfig } from './values';

const COLS = 20000;
const K = (r: number, c: number) => r * COLS + c;
const KR = (k: number) => Math.floor(k / COLS);
const KC = (k: number) => k % COLS;

type FKey = string; // `${sheetId}|${K}`
const fk = (sid: string, k: number): FKey => `${sid}|${k}`;
const splitFk = (f: FKey): [string, number] => { const i = f.lastIndexOf('|'); return [f.slice(0, i), +f.slice(i + 1)]; };

interface Deps { cells: FKey[]; ranges: { sid: string; range: Range }[]; volatile: boolean }

const VOLATILE = new Set(['NOW', 'TODAY', 'RAND', 'RANDBETWEEN', 'RANDARRAY', 'INDIRECT', 'OFFSET', 'CELL', 'INFO']);

const astCache = new Map<string, Node | FormulaSyntaxError>();
export function parseCached(formula: string): Node | FormulaSyntaxError {
  let n = astCache.get(formula);
  if (!n) {
    try { n = parse(formula.slice(1)); } catch (e) { n = e instanceof FormulaSyntaxError ? e : new FormulaSyntaxError(String(e)); }
    if (astCache.size > 50_000) astCache.clear();
    astCache.set(formula, n);
  }
  return n;
}

function hasVolatile(n: Node): boolean {
  switch (n.k) {
    case 'call': return VOLATILE.has(n.name) || n.args.some(hasVolatile);
    case 'bin': return hasVolatile(n.l) || hasVolatile(n.r);
    case 'un': case 'pct': return hasVolatile(n.e);
    case 'arr': return n.rows.some(r => r.some(hasVolatile));
    default: return false;
  }
}

export interface TableColumnInfo { table: Table; sheet: Sheet; headers: string[] }

export class CalcEngine {
  wb: Workbook;
  private sheets = new Map<string, Sheet>();
  private sheetByName = new Map<string, Sheet>();
  private tableByName = new Map<string, Table>();
  private values = new Map<FKey, Value>();            // formula results (anchor value)
  private spills = new Map<FKey, Matrix>();           // anchor → spilled matrix
  private spillCover = new Map<FKey, FKey>();         // covered cell → anchor
  private blocked = new Map<FKey, Range>();           // anchors showing #SPILL! → wanted region
  private deps = new Map<FKey, Deps>();
  private cellDeps = new Map<FKey, Set<FKey>>();
  private rangeDeps = new Map<FKey, { sid: string; range: Range }[]>();
  private volatile = new Set<FKey>();
  private computing = new Set<FKey>();
  private depStack: Deps[] = [];
  private inSpillPass = false;
  /** Incremented after every recalculation; UI can use it as a cache key. */
  generation = 0;

  constructor(wb: Workbook) {
    this.wb = wb;
    this.fullRecalc(wb);
  }

  // ── Public API ──────────────────────────────────────────────────────────

  /** Displayed value of a cell (formula result, spilled value or literal). */
  getValue(sid: string, r: number, c: number): Value {
    const sheet = this.sheets.get(sid);
    if (!sheet) return new CellError('#REF!');
    const raw = sheet.rows[r]?.[c] ?? null;
    if (isFormula(raw)) {
      const key = fk(sid, K(r, c));
      const v = this.values.get(key);
      if (v !== undefined) return v;
      return this.compute(sheet, r, c, raw as string);
    }
    if (raw === null || raw === '') {
      const anchor = this.spillCover.get(fk(sid, K(r, c)));
      if (anchor) {
        const m = this.spills.get(anchor);
        const [, ak] = splitFk(anchor);
        if (m) return m.get(r - KR(ak), c - KC(ak));
      }
      return null;
    }
    return raw;
  }

  /** Spill info for rendering the blue spill border. */
  spillRangeAt(sid: string, r: number, c: number): Range | null {
    const key = fk(sid, K(r, c));
    const anchor = this.spills.has(key) ? key : this.spillCover.get(key);
    if (!anchor) return null;
    const m = this.spills.get(anchor)!;
    const [, ak] = splitFk(anchor);
    return { r1: KR(ak), c1: KC(ak), r2: KR(ak) + m.h - 1, c2: KC(ak) + m.w - 1 };
  }

  /** How far typed cells and spilled arrays reach on a sheet (rows, cols). */
  shownExtent(sid: string): { rows: number; cols: number } {
    let rows = 0, cols = 0;
    for (const [a, m] of this.spills) {
      const [s, k] = splitFk(a);
      if (s !== sid) continue;
      rows = Math.max(rows, KR(k) + m.h); cols = Math.max(cols, KC(k) + m.w);
    }
    return { rows, cols };
  }

  /** The region a #SPILL! formula wanted to fill, so the grid can outline what's in the way. */
  blockedRangeAt(sid: string, r: number, c: number): Range | null {
    return this.blocked.get(fk(sid, K(r, c))) ?? null;
  }

  /** Cells with content inside the region a #SPILL! formula wanted (what to clear so it can spill). */
  spillBlockers(sid: string, r: number, c: number): { r: number; c: number }[] {
    const rg = this.blockedRangeAt(sid, r, c);
    const sheet = this.sheets.get(sid);
    if (!rg || !sheet) return [];
    const out: { r: number; c: number }[] = [];
    const key = fk(sid, K(r, c));
    for (let rr = rg.r1; rr <= rg.r2; rr++) for (let cc = rg.c1; cc <= rg.c2; cc++) {
      if (rr === r && cc === c) continue;
      const raw = sheet.rows[rr]?.[cc];
      const other = this.spillCover.get(fk(sid, K(rr, cc)));
      if ((raw !== null && raw !== undefined && raw !== '') || (other && other !== key)) out.push({ r: rr, c: cc });
    }
    return out;
  }

  /** Evaluate an arbitrary formula as if it were in (sid, r, c), without storing it. */
  evaluateFormula(formula: string, sid: string, r = 0, c = 0): Result {
    const sheet = this.sheets.get(sid);
    if (!sheet) return new CellError('#REF!');
    const ast = parseCached(formula.startsWith('=') ? formula : '=' + formula);
    if (ast instanceof FormulaSyntaxError) return new CellError('#NAME?', ast.message);
    this.depStack.push({ cells: [], ranges: [], volatile: false });
    try { return evaluate(ast, this.makeCtx(sheet, r, c), registry); }
    finally { this.depStack.pop(); }
  }

  /** Cells that a formula cell reads (for trace precedents). */
  precedentsOf(sid: string, r: number, c: number): { cells: { sid: string; r: number; c: number }[]; ranges: { sid: string; range: Range }[] } {
    const d = this.deps.get(fk(sid, K(r, c)));
    if (!d) return { cells: [], ranges: [] };
    return { cells: d.cells.map(f => { const [s, k] = splitFk(f); return { sid: s, r: KR(k), c: KC(k) }; }), ranges: d.ranges };
  }

  dependentsOf(sid: string, r: number, c: number): { sid: string; r: number; c: number }[] {
    const out = new Set<FKey>(this.cellDeps.get(fk(sid, K(r, c))) ?? []);
    for (const [f, list] of this.rangeDeps) if (list.some(x => x.sid === sid && inRange(x.range, r, c))) out.add(f);
    return [...out].map(f => { const [s, k] = splitFk(f); return { sid: s, r: KR(k), c: KC(k) }; });
  }

  /** Table metadata with header names resolved from the header row. */
  tableInfo(t: Table): TableColumnInfo | null {
    const sheet = this.sheets.get(t.sheetId);
    if (!sheet) return null;
    const headers: string[] = [];
    for (let c = t.c1; c <= t.c2; c++) {
      const v = this.getValue(sheet.id, t.headerRow, c);
      headers.push(v === null ? `Column${c - t.c1 + 1}` : String(isError(v) ? v.code : v));
    }
    return { table: t, sheet, headers };
  }

  /**
   * Update to a new workbook snapshot. Unchanged rows are detected by
   * identity, so only edited cells trigger recalculation.
   */
  update(next: Workbook) {
    const prev = this.wb;
    if (prev === next) return;
    valueConfig.dateOrder = next.settings.dateOrder;
    const structural =
      prev.sheets.length !== next.sheets.length ||
      prev.tables !== next.tables ||
      prev.names !== next.names ||
      prev.fx !== next.fx ||
      prev.sheets.some((s, i) => s.id !== next.sheets[i].id || s.name !== next.sheets[i].name);
    if (structural) { this.fullRecalc(next); return; }

    const changed: FKey[] = [];
    for (let i = 0; i < next.sheets.length; i++) {
      const a = prev.sheets[i], b = next.sheets[i];
      if (a === b || a.rows === b.rows) continue;
      const n = Math.max(a.rows.length, b.rows.length);
      for (let r = 0; r < n; r++) {
        const ra = a.rows[r], rb = b.rows[r];
        if (ra === rb) continue;
        const m = Math.max(ra?.length ?? 0, rb?.length ?? 0);
        for (let c = 0; c < m; c++) {
          const va: Raw = ra?.[c] ?? null, vb: Raw = rb?.[c] ?? null;
          if (va !== vb) changed.push(fk(b.id, K(r, c)));
        }
        if (changed.length > 200_000) break;
      }
    }
    this.setWorkbook(next);
    if (changed.length > 200_000) { this.fullRecalc(next); return; }
    this.recalc(changed);
  }

  get volatileCount() { return this.volatile.size; }

  /** Recompute volatile functions (NOW, RAND…). */
  recalcVolatile() {
    this.recalc([], [...this.volatile]);
  }

  fullRecalc(wb: Workbook) {
    valueConfig.dateOrder = wb.settings.dateOrder;
    this.setWorkbook(wb);
    this.values.clear(); this.spills.clear(); this.spillCover.clear(); this.blocked.clear();
    this.deps.clear(); this.cellDeps.clear(); this.rangeDeps.clear(); this.volatile.clear();
    const all: FKey[] = [];
    for (const s of wb.sheets) {
      s.rows.forEach((row, r) => row?.forEach((v, c) => { if (isFormula(v)) all.push(fk(s.id, K(r, c))); }));
    }
    this.recalc([], all);
  }

  // ── Internals ───────────────────────────────────────────────────────────

  private setWorkbook(wb: Workbook) {
    this.wb = wb;
    this.sheets.clear(); this.sheetByName.clear(); this.tableByName.clear();
    for (const s of wb.sheets) { this.sheets.set(s.id, s); this.sheetByName.set(s.name.toLowerCase(), s); }
    for (const t of wb.tables) this.tableByName.set(t.name.toLowerCase(), t);
  }

  private dependentsOfKey(f: FKey): FKey[] {
    const out: FKey[] = [];
    const s = this.cellDeps.get(f);
    if (s) out.push(...s);
    const [sid, k] = splitFk(f);
    const r = KR(k), c = KC(k);
    for (const [dep, list] of this.rangeDeps) {
      for (const x of list) if (x.sid === sid && inRange(x.range, r, c)) { out.push(dep); break; }
    }
    // a changed cell inside a spill area invalidates the anchor
    const anchor = this.spillCover.get(f);
    if (anchor) out.push(anchor);
    for (const [a, rg] of this.blocked) { const [bs] = splitFk(a); if (bs === sid && inRange(rg, r, c)) out.push(a); }
    return out;
  }

  private clearFormula(f: FKey): FKey[] {
    // returns cells whose displayed value may change as a result (spill cells)
    this.values.delete(f);
    this.blocked.delete(f);
    const d = this.deps.get(f);
    if (d) {
      for (const c of d.cells) this.cellDeps.get(c)?.delete(f);
      this.deps.delete(f);
    }
    this.rangeDeps.delete(f);
    this.volatile.delete(f);
    const m = this.spills.get(f);
    const freed: FKey[] = [];
    if (m) {
      const [sid, k] = splitFk(f);
      for (let r = 0; r < m.h; r++) for (let c = 0; c < m.w; c++) {
        if (r === 0 && c === 0) continue;
        const ck = fk(sid, K(KR(k) + r, KC(k) + c));
        if (this.spillCover.get(ck) === f) { this.spillCover.delete(ck); freed.push(ck); }
      }
      this.spills.delete(f);
    }
    return freed;
  }

  private recalc(changedCells: FKey[], extraDirty: FKey[] = []) {
    // 1. propagate dirtiness
    const dirty = new Set<FKey>();
    const queue: FKey[] = [...changedCells];
    const markDirty = (f: FKey) => {
      if (dirty.has(f)) return;
      dirty.add(f);
      queue.push(f);
      queue.push(...this.clearFormula(f));
    };
    for (const f of changedCells) { if (this.values.has(f) || this.deps.has(f) || this.spills.has(f)) markDirty(f); }
    for (const f of extraDirty) markDirty(f);
    for (const v of this.volatile) markDirty(v);
    while (queue.length) {
      const f = queue.pop()!;
      for (const d of this.dependentsOfKey(f)) markDirty(d);
    }
    // 2. new formulas among changed cells are dirty too
    for (const f of changedCells) {
      const [sid, k] = splitFk(f);
      const raw = this.sheets.get(sid)?.rows[KR(k)]?.[KC(k)];
      if (isFormula(raw)) dirty.add(f);
    }
    // 3. evaluate (row-major so chains resolve top-down without deep recursion)
    const order = [...dirty].map(splitFk).sort((a, b) => (a[0] === b[0] ? a[1] - b[1] : a[0] < b[0] ? -1 : 1));
    const spillsBefore = new Set(this.spills.keys());
    for (const [sid, k] of order) {
      const f = fk(sid, k);
      if (this.values.has(f)) continue;
      const sheet = this.sheets.get(sid);
      const raw = sheet?.rows[KR(k)]?.[KC(k)];
      if (sheet && isFormula(raw)) this.compute(sheet, KR(k), KC(k), raw as string);
    }
    // 4. formulas that read cells which a *new* spill now covers must re-run
    const newlyCovered: FKey[] = [];
    for (const [a, m] of this.spills) {
      if (spillsBefore.has(a)) continue;
      const [sid, k] = splitFk(a);
      for (let r = 0; r < m.h; r++) for (let c = 0; c < m.w; c++) if (r || c) newlyCovered.push(fk(sid, K(KR(k) + r, KC(k) + c)));
    }
    if (newlyCovered.length && !this.inSpillPass) {
      const again = new Set<FKey>();
      for (const cell of newlyCovered) for (const d of this.dependentsOfKey(cell)) if (d !== this.spillCover.get(cell)) again.add(d);
      if (again.size) {
        this.inSpillPass = true;
        try { this.recalc([], [...again]); } finally { this.inSpillPass = false; }
      }
    }
    this.generation++;
  }

  private compute(sheet: Sheet, r: number, c: number, formula: string): Value {
    const key = fk(sheet.id, K(r, c));
    if (this.computing.has(key)) throw new CellError('#CIRC!', 'Circular reference');
    const ast = parseCached(formula);
    const deps: Deps = { cells: [], ranges: [], volatile: false };
    let result: Value;
    if (ast instanceof FormulaSyntaxError) {
      result = new CellError('#NAME?', ast.message);
    } else {
      this.computing.add(key);
      this.depStack.push(deps);
      try {
        const res = evaluate(ast, this.makeCtx(sheet, r, c), registry);
        result = this.place(sheet, r, c, key, res);
      } catch (e) {
        if (e instanceof CellError) result = e;
        else if (e instanceof RangeError) result = new CellError('#CALC!', 'Formula chain too deep');
        else result = new CellError('#VALUE!', String(e));
      } finally {
        this.depStack.pop();
        this.computing.delete(key);
      }
      if (hasVolatile(ast)) { deps.volatile = true; this.volatile.add(key); }
    }
    // register dependencies
    this.deps.set(key, deps);
    for (const cell of deps.cells) {
      let s = this.cellDeps.get(cell);
      if (!s) { s = new Set(); this.cellDeps.set(cell, s); }
      s.add(key);
    }
    if (deps.ranges.length) this.rangeDeps.set(key, deps.ranges);
    this.values.set(key, result);
    return result;
  }

  private place(sheet: Sheet, r: number, c: number, key: FKey, res: Result): Value {
    if (isLambda(res)) return new CellError('#CALC!', 'A LAMBDA needs to be called, e.g. =LAMBDA(x, x*2)(5)');
    if (!(res instanceof Matrix)) return res;
    if (res.h === 0 || res.w === 0) return new CellError('#CALC!');
    if (res.h === 1 && res.w === 1) return res.rows[0][0];
    const region: Range = { r1: r, c1: c, r2: r + res.h - 1, c2: c + res.w - 1 };
    if (res.h * res.w > 2_000_000) return new CellError('#SPILL!', 'Spill range too large');
    // check the spill area is empty
    for (let rr = r; rr <= region.r2; rr++) for (let cc = c; cc <= region.c2; cc++) {
      if (rr === r && cc === c) continue;
      const raw = sheet.rows[rr]?.[cc];
      const other = this.spillCover.get(fk(sheet.id, K(rr, cc)));
      if ((raw !== null && raw !== undefined && raw !== '') || (other && other !== key)) {
        this.blocked.set(key, region);
        return new CellError('#SPILL!', 'Spill range isn\'t blank');
      }
    }
    this.spills.set(key, res);
    for (let rr = r; rr <= region.r2; rr++) for (let cc = c; cc <= region.c2; cc++) {
      if (rr === r && cc === c) continue;
      this.spillCover.set(fk(sheet.id, K(rr, cc)), key);
    }
    return res.rows[0][0];
  }

  private resolveSheet(name: string | undefined, current: Sheet): Sheet {
    if (name === undefined) return current;
    const s = this.sheetByName.get(name.toLowerCase());
    if (!s) throw new CellError('#REF!', `No sheet named ${name}`);
    return s;
  }

  private readRange(sheet: Sheet, range: Range): Matrix {
    const deps = this.depStack[this.depStack.length - 1];
    let { r2, c2 } = range;
    // clip enormous ranges to the used area
    const usedRows = sheet.rows.length;
    if (r2 - range.r1 > 5000 && r2 >= usedRows) r2 = Math.max(range.r1, usedRows - 1);
    if (c2 - range.c1 > 500) {
      let maxC = 0; for (const row of sheet.rows) if (row && row.length > maxC) maxC = row.length;
      if (c2 >= maxC) c2 = Math.max(range.c1, maxC - 1);
    }
    const clipped = { r1: range.r1, c1: range.c1, r2, c2 };
    if (deps) {
      if (clipped.r1 === clipped.r2 && clipped.c1 === clipped.c2) deps.cells.push(fk(sheet.id, K(clipped.r1, clipped.c1)));
      else deps.ranges.push({ sid: sheet.id, range: range });
    }
    const rows: Value[][] = [];
    for (let rr = clipped.r1; rr <= clipped.r2; rr++) {
      const row: Value[] = new Array(clipped.c2 - clipped.c1 + 1);
      const src = sheet.rows[rr];
      for (let cc = clipped.c1; cc <= clipped.c2; cc++) {
        const raw = src?.[cc] ?? null;
        row[cc - clipped.c1] = raw === null || raw === '' || isFormula(raw) ? this.getValue(sheet.id, rr, cc) : raw;
      }
      rows.push(row);
    }
    return new Matrix(rows, { sheet: sheet.name, range: clipped });
  }

  private tableAt(sheet: Sheet, r: number, c: number): Table | undefined {
    return this.wb.tables.find(t => t.sheetId === sheet.id && c >= t.c1 && c <= t.c2 && r >= t.headerRow && r <= Math.max(t.endRow, t.headerRow));
  }

  private resolveStruct(st: StructInfo, sheet: Sheet, r: number, c: number): Matrix {
    const t = st.table ? this.tableByName.get(st.table.toLowerCase()) : this.tableAt(sheet, r, c);
    if (!t) throw new CellError('#REF!', st.table ? `No table named ${st.table}` : 'Not inside a table');
    const tsheet = this.sheets.get(t.sheetId);
    if (!tsheet) throw new CellError('#REF!');
    let c1 = t.c1, c2 = t.c2;
    if (st.cols) {
      const info = this.tableInfo(t)!;
      const idx = (name: string) => {
        let i = info.headers.findIndex(h => h.toLowerCase() === name.toLowerCase());
        if (i < 0) i = info.headers.findIndex(h => h.trim().toLowerCase() === name.trim().toLowerCase());
        if (i < 0) throw new CellError('#REF!', `No column [${name}] in ${t.name}`);
        return t.c1 + i;
      };
      c1 = idx(st.cols[0]);
      c2 = st.cols[1] ? idx(st.cols[1]) : c1;
      if (c2 < c1) [c1, c2] = [c2, c1];
    }
    if (st.thisRow) {
      if (tsheet.id !== sheet.id || r <= t.headerRow || r > t.endRow) throw new CellError('#VALUE!', '@ row is outside the table');
      return this.readRange(tsheet, { r1: r, c1, r2: r, c2 });
    }
    const first = st.spec === 'headers' || st.spec === 'all' ? t.headerRow : t.headerRow + 1;
    const last = st.spec === 'headers' ? t.headerRow : Math.max(t.endRow, t.headerRow + 1);
    return this.readRange(tsheet, { r1: first, c1, r2: last, c2 });
  }

  private makeCtx(sheet: Sheet, r: number, c: number): EvalContext {
    return {
      row: r, col: c,
      range: (sheetName, range) => this.readRange(this.resolveSheet(sheetName, sheet), range),
      struct: st => this.resolveStruct(st, sheet, r, c),
      spill: (sheetName, rr, cc) => {
        const s = this.resolveSheet(sheetName, sheet);
        // reading the anchor computes it and makes this formula depend on it, so a spill that grows or shrinks flows through
        this.readRange(s, { r1: rr, c1: cc, r2: rr, c2: cc });
        return this.spills.has(fk(s.id, K(rr, cc))) ? this.spillRangeAt(s.id, rr, cc) : null;
      },
      name: name => {
        const t = this.tableByName.get(name.toLowerCase());
        if (t) return this.resolveStruct({ table: t.name, thisRow: false, spec: 'data' }, sheet, r, c);
        const nr = this.wb.names?.find(n => n.name.toLowerCase() === name.toLowerCase());
        if (nr) {
          const ast = parseCached('=' + nr.ref.replace(/^=/, ''));
          if (ast instanceof FormulaSyntaxError) return new CellError('#NAME?', `Bad definition for ${nr.name}`);
          return evaluate(ast, this.makeCtx(sheet, r, c), registry);
        }
        return new CellError('#NAME?', `Unknown name ${name}`);
      },
      usedExtent: sheetName => {
        const s = this.resolveSheet(sheetName, sheet);
        let cols = 0; for (const row of s.rows) if (row && row.length > cols) cols = row.length;
        return { rows: Math.max(1, s.rows.length), cols: Math.max(1, cols) };
      },
      fx: () => this.wb.fx,
      info: {
        sheetIndex: name => (name === undefined ? this.wb.sheets.findIndex(x => x.id === sheet.id) + 1 : this.wb.sheets.findIndex(x => x.name.toLowerCase() === name.toLowerCase()) + 1),
        sheetCount: () => this.wb.sheets.length,
        sheetName: name => this.resolveSheet(name, sheet).name,
        raw: (name, rr, cc) => this.resolveSheet(name, sheet).rows[rr]?.[cc] ?? null,
        colWidth: (name, cc) => Math.round(((this.resolveSheet(name, sheet).colWidths[cc] ?? 100) - 5) / 7),
        format: (name, rr, cc) => { const s = this.resolveSheet(name, sheet); return s.styles[`${rr}:${cc}`]?.nf ?? s.colStyles[cc]?.nf; },
      },
    };
  }
}

export { scalar, isError };
