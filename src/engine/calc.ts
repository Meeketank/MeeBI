// Workbook calculation engine.
//
// Keeps computed values for every formula cell, the dependency graph between
// cells, and dynamic-array spill regions. When the workbook changes, the
// engine diffs row arrays (the store updates immutably, so unchanged rows keep
// their identity) and recomputes only the formulas downstream of the change.

import { CellError, isError, type Workbook, type Sheet, type Table, type Value, type Range, type Raw } from './types';
import { parse, isFormula, type Node, type StructInfo, FormulaSyntaxError } from './formula/parser';
import { evaluate, Matrix, scalar, isLambda, enterCell, leaveCell, type EvalContext, type Result } from './formula/evaluator';
import { registry } from './formula/functions';
import { inRange } from './address';
import { valueConfig } from './values';
import { isDateFormat } from './format';
import { shownHeading, eachIndex, SPARSE_WALK } from './workbook';
import { bigFormulaCall } from './bigFormulas';
import { getTrainedFormulas } from '../io/persist';
import { filterHiddenRows } from '../ui/grid/geometry';

const COLS = 20000;
const K = (r: number, c: number) => r * COLS + c;
const KR = (k: number) => Math.floor(k / COLS);
const KC = (k: number) => k % COLS;

type FKey = string; // `${sheetId}|${K}`
const fk = (sid: string, k: number): FKey => `${sid}|${k}`;
const splitFk = (f: FKey): [string, number] => { const i = f.lastIndexOf('|'); return [f.slice(0, i), +f.slice(i + 1)]; };

interface Deps { cells: FKey[]; ranges: { sid: string; range: Range }[]; volatile: boolean }

/** Formula results, kept per sheet under a number for the cell, so reading a big range of results
 *  does not build and hash a text key per cell. */
class Results {
  private bySheet = new Map<string, Map<number, Value>>();
  sheet(sid: string): Map<number, Value> | undefined { return this.bySheet.get(sid); }
  at(sid: string, k: number): Value | undefined { return this.bySheet.get(sid)?.get(k); }
  get(f: FKey): Value | undefined { const [sid, k] = splitFk(f); return this.at(sid, k); }
  has(f: FKey): boolean { return this.get(f) !== undefined; }
  set(f: FKey, v: Value) { const [sid, k] = splitFk(f); this.setAt(sid, k, v); }
  setAt(sid: string, k: number, v: Value) {
    let m = this.bySheet.get(sid);
    if (!m) { m = new Map(); this.bySheet.set(sid, m); }
    m.set(k, v);
  }
  delete(f: FKey) { const [sid, k] = splitFk(f); this.bySheet.get(sid)?.delete(k); }
  clear() { this.bySheet.clear(); }
}

const VOLATILE = new Set(['NOW', 'TODAY', 'RAND', 'RANDBETWEEN', 'RANDARRAY', 'INDIRECT', 'OFFSET', 'CELL', 'INFO']);

/** What a parsed formula calls that the engine treats specially, found once per formula text. */
interface AstFlags { volatile: boolean; py: boolean; visibility: boolean; blank: boolean }
const flagCache = new WeakMap<Node, AstFlags>();
function astFlags(n: Node): AstFlags {
  let f = flagCache.get(n);
  if (!f) {
    f = { volatile: hasVolatile(n), py: callsFn(n, 'PY'), visibility: callsFn(n, 'SUBTOTAL') || callsFn(n, 'AGGREGATE'), blank: callsFn(n, 'BLANK') };
    flagCache.set(n, f);
  }
  return f;
}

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

/** Whether a formula calls a function anywhere inside it. */
function callsFn(n: Node, name: string): boolean {
  switch (n.k) {
    case 'call': return n.name === name || n.args.some(a => callsFn(a, name));
    case 'bin': return callsFn(n.l, name) || callsFn(n.r, name);
    case 'un': case 'pct': return callsFn(n.e, name);
    case 'arr': return n.rows.some(r => r.some(x => callsFn(x, name)));
    default: return false;
  }
}

export interface TableColumnInfo { table: Table; sheet: Sheet; headers: string[] }

/** The most cells one range in a formula may read (10 million rows of 5 columns). */
export const MAX_RANGE_CELLS = 50_000_000;
/** Above this many cells, SUM, COUNT, AVERAGE, MAX and MIN read only the filled cells. */
const FILLED_MIN_CELLS = 1_000_000;

export class CalcEngine {
  wb: Workbook;
  private sheets = new Map<string, Sheet>();
  private sheetByName = new Map<string, Sheet>();
  private tableByName = new Map<string, Table>();
  private values = new Results();                      // formula results (anchor value)
  private spills = new Map<FKey, Matrix>();           // anchor → spilled matrix
  private arrayMath = new Set<FKey>();                 // formulas that did elementwise array math
  private spillCover = new Map<FKey, FKey>();         // covered cell → anchor
  private blocked = new Map<FKey, Range>();           // anchors showing #SPILL! → wanted region
  private deps = new Map<FKey, Deps>();
  /** formulas that read each cell: one formula held as itself, more as a Set (most cells are read by one, and a Set each costs memory) */
  private cellDeps = new Map<FKey, FKey | Set<FKey>>();
  private rangeDeps = new Map<FKey, { sid: string; range: Range }[]>();
  private volatile = new Set<FKey>();
  /** formulas that run Python (=PY): worked out again when a Python answer comes in */
  private python = new Set<FKey>();
  /** formulas that skip hidden or filtered rows (SUBTOTAL, AGGREGATE): worked out again when rows are hidden or shown */
  private visibility = new Set<FKey>();
  /** ranges of plain values (no formulas) already read since the workbook last changed: a lookup
   *  column read by every row of a big sheet is built once. Cleared on every change and whenever a
   *  spill appears or goes (a spill can fill blank cells in a range). */
  private rangeCache = new Map<string, Matrix>();
  /** rows each sheet's filter hides, found when a formula first asks (cleared on every change) */
  private filterHidden = new Map<string, Set<number>>();
  private computing = new Set<FKey>();
  private depStack: Deps[] = [];
  private inSpillPass = false;
  /** what-if evaluation in progress (data tables, Goal Seek, Solver, scenario summaries) */
  private sandbox: { over: Map<FKey, Value>; affected: Set<FKey>; scratch: Map<FKey, Value>; computing: Set<FKey> } | null = null;
  /** iterative calculation: cells found in a circular chain, and their values from the last pass */
  private cycleCells = new Set<FKey>();
  private iterPrev = new Map<FKey, Value>();
  private iterating = false;
  /** Iterations used by the last recalculation with circular references (0 = none). */
  lastIterations = 0;
  /** Incremented after every recalculation; UI can use it as a cache key. */
  generation = 0;
  /** Bumped only when cell values may have changed (a recalculation that touched cells, or a full one); a change to measures alone leaves it. */
  dataGeneration = 0;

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
    if (this.sandbox) {
      const key = fk(sid, K(r, c));
      const o = this.sandbox.over.get(key);
      if (o !== undefined) return o;
      if (isFormula(raw) && this.sandbox.affected.has(key)) return this.computeScratch(sheet, r, c, raw as string, key);
    }
    if (isFormula(raw)) {
      const v = this.values.at(sid, K(r, c));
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

  /** Displayed values of one column from row r1 to r2 (a fast path for plain typed values). */
  columnValues(sid: string, r1: number, r2: number, c: number): Value[] {
    const sheet = this.sheets.get(sid);
    const n = Math.max(0, r2 - r1 + 1);
    const out: Value[] = new Array(n);
    if (!sheet || this.sandbox) { for (let i = 0; i < n; i++) out[i] = this.getValue(sid, r1 + i, c); return out; }
    const rows = sheet.rows;
    for (let i = 0; i < n; i++) {
      const raw = rows[r1 + i]?.[c] ?? null;
      out[i] = typeof raw === 'number' || typeof raw === 'boolean' || (typeof raw === 'string' && raw !== '' && raw[0] !== '=') ? raw : this.getValue(sid, r1 + i, c);
    }
    return out;
  }

  /**
   * Whether a formula works on arrays element by element (=SUM(A1:A3*B1:B3)). Excel reads a plain
   * formula in a file with implicit intersection, so such a formula is saved as an array formula.
   */
  usesArrayMath(sid: string, r: number, c: number): boolean {
    this.getValue(sid, r, c);
    return this.arrayMath.has(fk(sid, K(r, c)));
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
    catch (e) { if (e instanceof CellError) return e; throw e; }   // e.g. a sheet name that does not exist
    finally { this.depStack.pop(); }
  }

  /**
   * What-if: the values the target cells would have if the input cells held other
   * values. Nothing in the workbook changes; only formulas downstream of the inputs
   * are worked out again, in a scratch area. Used by data tables, Goal Seek,
   * Solver and scenario summaries.
   */
  whatIf(overrides: { sid: string; r: number; c: number; v: Value }[], targets: { sid: string; r: number; c: number }[]): Value[] {
    if (this.sandbox) return targets.map(() => new CellError('#CALC!', 'A data table cannot use another data table'));
    // make sure the targets (and so everything they read) are worked out and their links known
    for (const t of targets) this.getValue(t.sid, t.r, t.c);
    const over = new Map<FKey, Value>();
    for (const o of overrides) over.set(fk(o.sid, K(o.r, o.c)), o.v);
    const affected = new Set<FKey>();
    const queue = [...over.keys()];
    while (queue.length) {
      const f = queue.pop()!;
      for (const d of this.dependentsOfKey(f)) if (!affected.has(d)) { affected.add(d); queue.push(d); }
    }
    this.sandbox = { over, affected, scratch: new Map(), computing: new Set() };
    const it = this.wb.settings.calc;
    const loop = [...this.cycleCells].filter(k => affected.has(k));
    const saved = loop.length && it?.iterate ? new Map(this.iterPrev) : null;
    try {
      let out = targets.map(t => this.getValue(t.sid, t.r, t.c));
      if (saved) {
        // a circular model settles over a few rounds, like the real calculation
        const max = Math.max(1, Math.min(32767, Math.round(it!.maxIterations || 100)));
        for (let i = 1; i < max; i++) {
          let worst = 0;
          for (const k of loop) {
            const v = this.sandbox.scratch.get(k), p = this.iterPrev.get(k);
            if (v === undefined) continue;
            if (typeof v === 'number' && typeof p === 'number') worst = Math.max(worst, Math.abs(v - p)); else if (v !== p) worst = Infinity;
            this.iterPrev.set(k, v);
          }
          if (worst <= (it!.maxChange ?? 0.001)) break;
          this.sandbox.scratch.clear();
          out = targets.map(t => this.getValue(t.sid, t.r, t.c));
        }
      }
      return out;
    } finally {
      this.sandbox = null;
      if (saved) this.iterPrev = saved;
    }
  }

  /** Cells in circular chains found by the last calculation (iterative calculation). */
  get circularCells(): { sid: string; r: number; c: number }[] {
    return [...this.cycleCells].map(f => { const [s, k] = splitFk(f); return { sid: s, r: KR(k), c: KC(k) }; });
  }

  /** Cells that a formula cell reads (for trace precedents). */
  precedentsOf(sid: string, r: number, c: number): { cells: { sid: string; r: number; c: number }[]; ranges: { sid: string; range: Range }[] } {
    const d = this.deps.get(fk(sid, K(r, c)));
    if (!d) return { cells: [], ranges: [] };
    return { cells: d.cells.map(f => { const [s, k] = splitFk(f); return { sid: s, r: KR(k), c: KC(k) }; }), ranges: d.ranges };
  }

  dependentsOf(sid: string, r: number, c: number): { sid: string; r: number; c: number }[] {
    const out = new Set<FKey>(this.readersOf(fk(sid, K(r, c))));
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
      // a month heading (Apr-24) is named the way it shows, as Excel does
      const nf = typeof v === 'number' ? (sheet.styles[`${t.headerRow}:${c}`]?.nf ?? sheet.colStyles[c]?.nf) : undefined;
      // a heading that shows an error (#VALUE! from a formula) names nothing: the column is named by its place
      const h = v === null || v === '' || isError(v) ? `Column${c - t.c1 + 1}` : nf && isDateFormat(nf) ? shownHeading(v as number, nf) : String(v);
      headers.push(h);
    }
    // two headings that show the same text (formula headings, a month typed twice) get a number, so each column has a name of its own
    const all = new Set(headers.map(x => x.trim().toLowerCase()));
    if (all.size < headers.length) {
      const seen = new Set<string>();
      for (let i = 0; i < headers.length; i++) {
        const k = headers[i].trim().toLowerCase();
        if (!seen.has(k)) { seen.add(k); continue; }
        let j = 2;
        while (all.has(`${k}${j}`)) j++;
        headers[i] = `${headers[i].trim()}${j}`;
        all.add(`${k}${j}`); seen.add(`${k}${j}`);
      }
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
      prev.settings !== next.settings ||
      prev.sheets.some((s, i) => s.id !== next.sheets[i].id || s.name !== next.sheets[i].name);
    if (structural) { this.fullRecalc(next); return; }

    this.filterHidden.clear();
    // hiding rows or changing the filter changes what SUBTOTAL and AGGREGATE add up
    const shown = next.sheets.some((b, i) => { const a = prev.sheets[i]; return a !== b && (a.hiddenRows !== b.hiddenRows || a.filter !== b.filter); });
    const changed: FKey[] = [];
    for (let i = 0; i < next.sheets.length; i++) {
      const a = prev.sheets[i], b = next.sheets[i];
      if (a === b || a.rows === b.rows) continue;
      const diffRow = (r: number) => {
        const ra = a.rows[r], rb = b.rows[r];
        if (ra === rb) return;
        const m = Math.max(ra?.length ?? 0, rb?.length ?? 0);
        if (m <= SPARSE_WALK) {
          for (let c = 0; c < m; c++) {
            const va: Raw = ra?.[c] ?? null, vb: Raw = rb?.[c] ?? null;
            if (va !== vb) changed.push(fk(b.id, K(r, c)));
          }
          return;
        }
        // a value typed far to the right (column ABCD) leaves a sparse row: walk only its cells
        const cols = new Set<number>();
        eachIndex(ra, (_v, c) => { cols.add(c); });
        eachIndex(rb, (_v, c) => { cols.add(c); });
        for (const c of cols) {
          const va: Raw = ra?.[c] ?? null, vb: Raw = rb?.[c] ?? null;
          if (va !== vb) changed.push(fk(b.id, K(r, c)));
        }
      };
      const n = Math.max(a.rows.length, b.rows.length);
      if (n <= SPARSE_WALK) {
        for (let r = 0; r < n; r++) { diffRow(r); if (changed.length > 200_000) break; }
      } else {
        // a value typed at row 1,000,000,000 leaves a sparse row list: walk only the rows that are there
        const rs = new Set<number>();
        eachIndex(a.rows, (_v, r) => { rs.add(r); });
        eachIndex(b.rows, (_v, r) => { rs.add(r); });
        for (const r of rs) { diffRow(r); if (changed.length > 200_000) break; }
      }
    }
    this.setWorkbook(next);
    if (changed.length > 200_000) { this.fullRecalc(next); return; }
    this.recalc(changed, shown ? [...this.visibility] : []);
  }

  get volatileCount() { return this.volatile.size; }

  /** Formulas that run Python (=PY). */
  get pythonCount() { return this.python.size; }

  /** Work out the =PY() cells again: their answers from Python have come in. */
  recalcPython() {
    if (this.python.size) this.recalc([], [...this.python]);
  }

  /** Recompute volatile functions (NOW, RAND…). */
  recalcVolatile() {
    this.recalc([], [...this.volatile]);
  }

  fullRecalc(wb: Workbook) {
    this.dataGeneration++;
    valueConfig.dateOrder = wb.settings.dateOrder;
    this.setWorkbook(wb);
    this.values.clear(); this.spills.clear(); this.spillCover.clear(); this.blocked.clear(); this.arrayMath.clear();
    this.deps.clear(); this.cellDeps.clear(); this.rangeDeps.clear(); this.volatile.clear(); this.python.clear();
    this.visibility.clear(); this.filterHidden.clear();
    this.cycleCells.clear();
    const all: FKey[] = [];
    for (const s of wb.sheets) {
      eachIndex(s.rows, (row, r) => eachIndex(row, (v, c) => { if (isFormula(v)) all.push(fk(s.id, K(r, c))); }));
    }
    this.recalc([], all);
  }

  // ── Internals ───────────────────────────────────────────────────────────

  /** Rows the sheet's AutoFilter hides. */
  filteredRows(s: Sheet): Set<number> {
    let set = this.filterHidden.get(s.id);
    if (!set) {
      set = s.filter && Object.keys(s.filter.criteria).length ? filterHiddenRows(s, (r, c) => this.getValue(s.id, r, c)) : new Set<number>();
      this.filterHidden.set(s.id, set);
    }
    return set;
  }

  private setWorkbook(wb: Workbook) {
    this.wb = wb;
    this.rangeCache.clear();
    this.sheets.clear(); this.sheetByName.clear(); this.tableByName.clear();
    for (const s of wb.sheets) { this.sheets.set(s.id, s); this.sheetByName.set(s.name.toLowerCase(), s); }
    for (const t of wb.tables) this.tableByName.set(t.name.toLowerCase(), t);
  }

  private readersOf(f: FKey): FKey[] {
    const s = this.cellDeps.get(f);
    return s === undefined ? [] : s instanceof Set ? [...s] : [s];
  }

  private dependentsOfKey(f: FKey): FKey[] {
    const out: FKey[] = [];
    // one by one: a cell read by a few hundred thousand formulas would overflow a spread
    for (const x of this.readersOf(f)) out.push(x);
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
      for (const c of d.cells) {
        const s = this.cellDeps.get(c);
        if (s === f) this.cellDeps.delete(c);
        else if (s instanceof Set) s.delete(f);
      }
      this.deps.delete(f);
    }
    this.rangeDeps.delete(f);
    this.volatile.delete(f);
    this.python.delete(f);
    this.visibility.delete(f);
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
      this.rangeCache.clear();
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
      for (const x of this.clearFormula(f)) queue.push(x);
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
    // 5. iterative calculation: go round circular chains until they settle
    const it = this.wb.settings.calc;
    if (it?.iterate && this.cycleCells.size && !this.iterating && !this.inSpillPass) {
      this.iterating = true;
      const max = Math.max(1, Math.min(32767, Math.round(it.maxIterations || 100)));
      const tol = Math.max(0, it.maxChange ?? 0.001);
      let n = 1;
      try {
        this.saveIteration();
        for (; n < max; n++) {
          const keys = [...this.cycleCells];
          const before = new Map(keys.map(k => [k, this.values.get(k)]));
          this.recalc([], keys);
          this.saveIteration();
          let worst = 0;
          for (const k of keys) {
            const a = before.get(k), b = this.values.get(k);
            if (typeof a === 'number' && typeof b === 'number') worst = Math.max(worst, Math.abs(a - b));
            else if (a !== b && !(isError(a) && isError(b) && a.code === b.code)) worst = Infinity;
          }
          if (worst <= tol) break;
        }
      } finally { this.iterating = false; }
      this.lastIterations = n;
    } else if (!this.iterating && !this.inSpillPass) this.lastIterations = 0;
    if (dirty.size) this.dataGeneration++;
    this.generation++;
  }

  private saveIteration() {
    for (const k of this.cycleCells) { const v = this.values.get(k); if (v !== undefined) this.iterPrev.set(k, v); }
  }

  private compute(sheet: Sheet, r: number, c: number, formula: string): Value {
    const key = fk(sheet.id, K(r, c));
    if (this.computing.has(key)) {
      if (!this.wb.settings.calc?.iterate) throw new CellError('#CIRC!', 'Circular reference');
      // iterative calculation: every cell from here up the chain is part of the loop; use the last pass's value
      let on = false;
      for (const f of this.computing) { if (f === key) on = true; if (on) this.cycleCells.add(f); }
      const prev = this.iterPrev.get(key);
      return prev === undefined ? 0 : prev;
    }
    const ast = parseCached(formula);
    const deps: Deps = { cells: [], ranges: [], volatile: false };
    let result: Value;
    // a real result never sees what-if values
    const sb = this.sandbox;
    this.sandbox = null;
    if (ast instanceof FormulaSyntaxError) {
      result = new CellError('#NAME?', ast.message);
    } else {
      this.computing.add(key);
      this.depStack.push(deps);
      const outer = enterCell();
      try {
        const res = evaluate(ast, this.makeCtx(sheet, r, c), registry);
        result = this.place(sheet, r, c, key, res);
        // like Excel, a formula that ends on an empty cell shows 0 (=A2 with A2 empty); BLANK() asks for a blank
        if (result === null && !astFlags(ast).blank) result = 0;
      } catch (e) {
        if (e instanceof CellError) result = e;
        else if (e instanceof RangeError) result = new CellError('#CALC!', 'Formula chain too deep');
        else result = new CellError('#VALUE!', String(e));
      } finally {
        if (leaveCell(outer)) this.arrayMath.add(key); else this.arrayMath.delete(key);
        this.depStack.pop();
        this.computing.delete(key);
      }
      const flags = astFlags(ast);
      if (deps.volatile || flags.volatile) { deps.volatile = true; this.volatile.add(key); }
      if (flags.py) this.python.add(key);
      if (flags.visibility) this.visibility.add(key);
    }
    this.sandbox = sb;
    // register dependencies
    this.deps.set(key, deps);
    for (const cell of deps.cells) {
      const s = this.cellDeps.get(cell);
      if (s === undefined) this.cellDeps.set(cell, key);
      else if (s instanceof Set) s.add(key);
      else if (s !== key) this.cellDeps.set(cell, new Set([s, key]));
    }
    if (deps.ranges.length) this.rangeDeps.set(key, deps.ranges);
    this.values.setAt(sheet.id, K(r, c), result);
    return result;
  }

  private place(sheet: Sheet, r: number, c: number, key: FKey, res: Result): Value {
    if (isLambda(res)) return res.eta ? new CellError('#NAME?', `Unknown name ${res.eta}`) : new CellError('#CALC!', 'A LAMBDA needs to be called, e.g. =LAMBDA(x, x*2)(5)');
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
    this.rangeCache.clear();
    for (let rr = r; rr <= region.r2; rr++) for (let cc = c; cc <= region.c2; cc++) {
      if (rr === r && cc === c) continue;
      this.spillCover.set(fk(sheet.id, K(rr, cc)), key);
    }
    return res.rows[0][0];
  }

  /** A formula worked out inside a what-if, kept apart from the real results. */
  private computeScratch(sheet: Sheet, r: number, c: number, formula: string, key: FKey): Value {
    const sb = this.sandbox!;
    const have = sb.scratch.get(key);
    if (have !== undefined) return have;
    if (sb.computing.has(key)) {
      if (!this.wb.settings.calc?.iterate) return new CellError('#CIRC!', 'Circular reference');
      const prev = this.iterPrev.get(key);
      return prev === undefined ? 0 : prev;
    }
    const ast = parseCached(formula);
    let result: Value;
    if (ast instanceof FormulaSyntaxError) result = new CellError('#NAME?', ast.message);
    else {
      sb.computing.add(key);
      try {
        const res = evaluate(ast, this.makeCtx(sheet, r, c), registry);
        result = isLambda(res) ? new CellError('#CALC!') : res instanceof Matrix ? (res.h && res.w ? res.rows[0][0] : new CellError('#CALC!')) : res;
        if (result === null && !astFlags(ast).blank) result = 0;
      } catch (e) {
        result = e instanceof CellError ? e : e instanceof RangeError ? new CellError('#CALC!', 'Formula chain too deep') : new CellError('#VALUE!', String(e));
      } finally { sb.computing.delete(key); }
    }
    sb.scratch.set(key, result);
    return result;
  }

  /**
   * =TABLE(row_input, col_input) in the first result cell of an Excel-style data table:
   * input values run along the row above and/or down the column to the left, and the
   * formula(s) to work out sit in the corner (two inputs) or along the other edge (one input).
   */
  private dataTable(sheet: Sheet, r: number, c: number, rowIn: { sheet?: string; r: number; c: number } | null, colIn: { sheet?: string; r: number; c: number } | null): Result {
    if (!rowIn && !colIn) return new CellError('#VALUE!', 'TABLE needs a row input cell, a column input cell, or both');
    if (r < 1 || c < 1) return new CellError('#REF!', 'TABLE goes in the first result cell, below and right of the input values');
    const filled = (rr: number, cc: number) => { const v = sheet.rows[rr]?.[cc]; return v !== null && v !== undefined && v !== ''; };
    let w = 0; while (w < 500 && filled(r - 1, c + w)) w++;
    let h = 0; while (h < 5000 && filled(r + h, c - 1)) h++;
    // a table whose input values are still to be typed shows nothing yet
    const noInputs = rowIn && colIn ? !w && !h : colIn ? !h : !w;
    if (noInputs) return '';
    if (!w || !h) return new CellError('#REF!', 'Put the input values above and to the left of the TABLE cell');
    const top = this.readRange(sheet, { r1: r - 1, c1: c, r2: r - 1, c2: c + w - 1 }).rows[0];
    const left = this.readRange(sheet, { r1: r, c1: c - 1, r2: r + h - 1, c2: c - 1 }).rows.map(x => x[0]);
    const at = (x: { sheet?: string; r: number; c: number }) => ({ sid: this.resolveSheet(x.sheet, sheet).id, r: x.r, c: x.c });
    const out: Value[][] = [];
    if (rowIn && colIn) {
      const corner = { sid: sheet.id, r: r - 1, c: c - 1 };
      this.readRange(sheet, { r1: r - 1, c1: c - 1, r2: r - 1, c2: c - 1 });
      const ri = at(rowIn), ci = at(colIn);
      for (let i = 0; i < h; i++) out.push(top.map(tv => this.whatIf([{ ...ri, v: tv }, { ...ci, v: left[i] }], [corner])[0]));
    } else if (colIn) {
      const ci = at(colIn);
      const targets = top.map((_, j) => ({ sid: sheet.id, r: r - 1, c: c + j }));
      for (let i = 0; i < h; i++) out.push(this.whatIf([{ ...ci, v: left[i] }], targets));
    } else {
      const ri = at(rowIn!);
      const targets = left.map((_, i) => ({ sid: sheet.id, r: r + i, c: c - 1 }));
      const cols = top.map(tv => this.whatIf([{ ...ri, v: tv }], targets));
      for (let i = 0; i < h; i++) out.push(cols.map(col => col[i]));
    }
    return new Matrix(out);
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
    // clip enormous ranges to the used area (taking into account big table rows)
    const bigTable = this.wb.tables.find(t => t.sheetId === sheet.id && t.big);
    const usedRows = Math.max(sheet.rows.length, bigTable ? bigTable.headerRow + 1 + bigTable.big!.rows : 0);
    if (r2 - range.r1 > 5000 && r2 >= usedRows) r2 = Math.max(range.r1, usedRows - 1);
    if (c2 - range.c1 > 500) {
      let maxC = bigTable ? bigTable.big!.columns.length : 0;
      eachIndex(sheet.rows, row => { if (row.length > maxC) maxC = row.length; });
      if (c2 >= maxC) c2 = Math.max(range.c1, maxC - 1);
    }
    const clipped = { r1: range.r1, c1: range.c1, r2, c2 };
    // a whole column with one value at row 1,000,000,000 would need a billion cells in memory
    // (that ran out of memory and froze the app): say so in the cell instead
    if ((clipped.r2 - clipped.r1 + 1) * (clipped.c2 - clipped.c1 + 1) > MAX_RANGE_CELLS) {
      throw new CellError('#CALC!', `The range has more than ${MAX_RANGE_CELLS.toLocaleString('en-US')} cells. SUM, COUNT, AVERAGE, MAX and MIN work on any size; for others use a smaller range, such as B1:B10000000`);
    }
    if (deps) {
      if (clipped.r1 === clipped.r2 && clipped.c1 === clipped.c2) deps.cells.push(fk(sheet.id, K(clipped.r1, clipped.c1)));
      else deps.ranges.push({ sid: sheet.id, range: range });
    }
    const cells = (clipped.r2 - clipped.r1 + 1) * (clipped.c2 - clipped.c1 + 1);
    const cacheKey = cells >= 64 && !this.sandbox && !bigTable ? `${sheet.id}|${clipped.r1}|${clipped.c1}|${clipped.r2}|${clipped.c2}` : null;
    if (cacheKey) {
      const hit = this.rangeCache.get(cacheKey);
      if (hit) return new Matrix(hit.rows, hit.origin);
    }
    let plain = true;
    const rows: Value[][] = [];
    const results = this.values.sheet(sheet.id);
    for (let rr = clipped.r1; rr <= clipped.r2; rr++) {
      const row: Value[] = new Array(clipped.c2 - clipped.c1 + 1);
      const src = sheet.rows[rr];
      for (let cc = clipped.c1; cc <= clipped.c2; cc++) {
        const raw = src?.[cc] ?? null;
        let v: Value | undefined;
        // a formula already worked out: its result straight from the store (the common case in a big column)
        if (!this.sandbox && typeof raw === 'string' && raw.charCodeAt(0) === 61 /* = */) { v = results?.get(K(rr, cc)); plain = false; }
        row[cc - clipped.c1] = v !== undefined ? v : raw === null || raw === '' || isFormula(raw) || this.sandbox ? this.getValue(sheet.id, rr, cc) : raw;
      }
      rows.push(row);
    }
    const m = new Matrix(rows, { sheet: sheet.name, range: clipped });
    if (cacheKey && plain) {
      if (this.rangeCache.size > 2000) this.rangeCache.clear();
      this.rangeCache.set(cacheKey, m);
      return new Matrix(rows, m.origin);
    }
    return m;
  }

  /** Only the filled cells of a big range (SUM(F:F) with a value at row 1,000,000,000), for
   * functions that skip empty cells anyway. Null for a range small enough to read whole. */
  private readFilled(sheet: Sheet, range: Range): Matrix | null {
    const { r1, c1 } = range;
    const r2 = Math.min(range.r2, sheet.rows.length - 1);
    if ((range.r2 - r1 + 1) * (range.c2 - c1 + 1) <= FILLED_MIN_CELLS) return null;
    if (this.sandbox || this.wb.tables.some(t => t.sheetId === sheet.id && t.big)) return null;
    const deps = this.depStack[this.depStack.length - 1];
    if (deps) deps.ranges.push({ sid: sheet.id, range });
    const out: Value[][] = [];
    const results = this.values.sheet(sheet.id);
    const take = (row: readonly (string | number | boolean | null | undefined)[] | undefined, rr: number) => {
      if (!row) return;
      const visit = (raw: unknown, cc: number) => {
        if (cc < c1 || cc > range.c2 || raw === null || raw === '') return;
        if (typeof raw === 'string' && raw.charCodeAt(0) === 61) {
          const v = results?.get(K(rr, cc)) ?? this.getValue(sheet.id, rr, cc);
          if (v !== null) out.push([v]);
        } else out.push([raw as Value]);
      };
      if (range.c2 - c1 < 1000) { const end = Math.min(range.c2, row.length - 1); for (let cc = c1; cc <= end; cc++) visit(row[cc], cc); }
      else eachIndex(row, visit);
    };
    if (r2 - r1 < 100_000) for (let rr = r1; rr <= r2; rr++) take(sheet.rows[rr], rr);
    else eachIndex(sheet.rows, (row, rr) => { if (rr >= r1 && rr <= r2) take(row, rr); });
    return new Matrix(out.length ? out : [[null]]);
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
    if (st.spec === 'totals' && !t.totals) throw new CellError('#REF!', `${t.name} has no Total Row`);
    const first = st.spec === 'headers' || st.spec === 'all' ? t.headerRow : st.spec === 'totals' ? t.endRow + 1 : t.headerRow + 1;
    const last = st.spec === 'headers' ? t.headerRow : st.spec === 'totals' || (st.spec === 'all' && t.totals) ? t.endRow + 1 : Math.max(t.endRow, t.headerRow + 1);
    return this.readRange(tsheet, { r1: first, c1, r2: last, c2 });
  }

  private makeCtx(sheet: Sheet, r: number, c: number): EvalContext {
    return {
      row: r, col: c,
      range: (sheetName, range) => this.readRange(this.resolveSheet(sheetName, sheet), range),
      filled: (sheetName, range) => this.readFilled(this.resolveSheet(sheetName, sheet), range),
      struct: st => this.resolveStruct(st, sheet, r, c),
      big: this.wb.tables.some(t => t.big) ? (name, args, ev) => {
        const v = bigFormulaCall(
          name,
          args,
          n => this.tableByName.get(n.toLowerCase()),
          n => ev(n) as Value,
          (col, sheetName) => {
            const sh = sheetName ? this.sheetByName.get(sheetName.toLowerCase()) : sheet;
            if (!sh) return null;
            const t = this.wb.tables.find(tbl => tbl.big && tbl.sheetId === sh.id && col >= tbl.c1 && col <= tbl.c2);
            if (!t || !t.big) return null;
            const c = t.big.columns[col - t.c1];
            return c ? { t, col: c } : null;
          }
        );
        // worked out again on every change: the rows it reads aren't on any sheet
        if (v !== undefined) { const d = this.depStack[this.depStack.length - 1]; if (d) d.volatile = true; }
        return v;
      } : undefined,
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
        // Fallback to trained custom formulas:
        try {
          const trained = getTrainedFormulas();
          const tf = trained?.find(x => x.name.toLowerCase() === name.toLowerCase());
          if (tf) {
            const formulaText = tf.lambdaRef || tf.expr;
            if (formulaText) {
              const ast = parseCached('=' + formulaText.replace(/^=/, ''));
              if (!(ast instanceof FormulaSyntaxError)) return evaluate(ast, this.makeCtx(sheet, r, c), registry);
            }
          }
        } catch { /* ignore */ }
        return new CellError('#NAME?', `Unknown name ${name}`);
      },
      sheetsBetween: (from, to) => {
        const names = this.wb.sheets.map(x => x.name.toLowerCase());
        let i = names.indexOf(from.toLowerCase()), j = names.indexOf(to.toLowerCase());
        if (i < 0 || j < 0) return null;
        if (i > j) [i, j] = [j, i];
        return this.wb.sheets.slice(i, j + 1).map(x => x.name);
      },
      usedExtent: sheetName => {
        const s = this.resolveSheet(sheetName, sheet);
        const bigTable = this.wb.tables.find(t => t.sheetId === s.id && t.big);
        let cols = bigTable ? bigTable.big!.columns.length : 0;
        eachIndex(s.rows, row => { if (row.length > cols) cols = row.length; });
        const totalRows = Math.max(1, s.rows.length, bigTable ? bigTable.headerRow + 1 + bigTable.big!.rows : 0);
        return { rows: totalRows, cols: Math.max(1, cols) };
      },
      fx: () => this.wb.fx,
      dataTable: (rowIn, colIn) => this.dataTable(sheet, r, c, rowIn, colIn),
      settings: () => this.wb.settings,
      info: {
        sheetIndex: name => (name === undefined ? this.wb.sheets.findIndex(x => x.id === sheet.id) + 1 : this.wb.sheets.findIndex(x => x.name.toLowerCase() === name.toLowerCase()) + 1),
        sheetCount: () => this.wb.sheets.length,
        sheetName: name => this.resolveSheet(name, sheet).name,
        raw: (name, rr, cc) => this.resolveSheet(name, sheet).rows[rr]?.[cc] ?? null,
        colWidth: (name, cc) => Math.round(((this.resolveSheet(name, sheet).colWidths[cc] ?? 100) - 5) / 7),
        format: (name, rr, cc) => { const s = this.resolveSheet(name, sheet); return s.styles[`${rr}:${cc}`]?.nf ?? s.colStyles[cc]?.nf; },
        rowHidden: (name, rr) => {
          const s = this.resolveSheet(name, sheet);
          return { manual: !!s.hiddenRows[rr], filtered: this.filteredRows(s).has(rr) };
        },
      },
    };
  }
}

export { scalar, isError };
