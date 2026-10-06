// What-if analysis on a live workbook: Goal Seek, Solver, scenario summaries and
// data tables. Every trial runs through the calc engine's what-if evaluation, so
// the workbook only changes when the person keeps an answer.

import type { CalcEngine } from '../calc';
import type { Workbook, Value, Scalar, Scenario, Sheet } from '../types';
import { isError } from '../types';
import { parseRange, rangeToA1, colToLetters, quoteSheetName } from '../address';
import { isFormula } from '../formula/parser';
import { goalSeek, solveLinear, solveSmooth, looksLinear, tidy, type Op, type SolveResult } from './solve';

export interface CellRef { sid: string; r: number; c: number }

/** Cells named by "B2", "B2:B5", "Model!B2", "'My sheet'!B2:C3" or a defined name; several can be joined with commas. */
export function resolveCells(wb: Workbook, text: string, defaultSid: string): CellRef[] | null {
  const out: CellRef[] = [];
  for (const part0 of text.split(/[,;]+/).map(x => x.trim()).filter(Boolean)) {
    let part = part0.replace(/^=/, '');
    const nm = wb.names?.find(n => n.name.toLowerCase() === part.toLowerCase());
    if (nm) part = nm.ref.replace(/^=/, '');
    let sid = defaultSid;
    const m = /^(?:'((?:[^']|'')+)'|([^!]+))!(.+)$/.exec(part);
    if (m) {
      const name = (m[1] ?? m[2]).replace(/''/g, "'");
      const sh = wb.sheets.find(s => s.name.toLowerCase() === name.toLowerCase());
      if (!sh) return null;
      sid = sh.id; part = m[3];
    }
    const rg = parseRange(part);
    if (!rg || (rg.r2 - rg.r1 + 1) * (rg.c2 - rg.c1 + 1) > 10000) return null;
    for (let r = rg.r1; r <= rg.r2; r++) for (let c = rg.c1; c <= rg.c2; c++) out.push({ sid, r, c });
  }
  return out.length ? out : null;
}

export function cellLabel(wb: Workbook, ref: CellRef, homeSid?: string): string {
  const a = `${colToLetters(ref.c)}${ref.r + 1}`;
  if (ref.sid === homeSid) return a;
  const sh = wb.sheets.find(s => s.id === ref.sid);
  return sh ? `${quoteSheetName(sh.name)}!${a}` : a;
}

const num = (v: Value): number => (typeof v === 'number' ? v : typeof v === 'boolean' ? (v ? 1 : 0) : v === null || v === '' ? 0 : NaN);
const rawOf = (wb: Workbook, ref: CellRef) => wb.sheets.find(s => s.id === ref.sid)?.rows[ref.r]?.[ref.c] ?? null;

// ── Goal Seek ───────────────────────────────────────────────────────────

export interface GoalSeekOutcome { ok: boolean; value: number; reached: number; message: string; changing: CellRef }

export function runGoalSeek(engine: CalcEngine, wb: Workbook, sid: string, setCell: string, target: number, byChanging: string): GoalSeekOutcome | string {
  const a = resolveCells(wb, setCell, sid)?.[0], b = resolveCells(wb, byChanging, sid)?.[0];
  if (!a) return `"${setCell}" is not a cell.`;
  if (!b) return `"${byChanging}" is not a cell.`;
  if (!Number.isFinite(target)) return 'The target must be a number.';
  if (!isFormula(rawOf(wb, a))) return `${cellLabel(wb, a, sid)} must hold a formula.`;
  if (isFormula(rawOf(wb, b))) return `${cellLabel(wb, b, sid)} must hold a value, not a formula.`;
  const start = num(engine.getValue(b.sid, b.r, b.c));
  const r = goalSeek(x => num(engine.whatIf([{ ...b, v: x }], [a])[0]), target, Number.isFinite(start) ? start : 0);
  return { ok: r.ok, value: r.x, reached: tidy(r.y), message: r.ok ? `${cellLabel(wb, b, sid)} = ${r.x} makes ${cellLabel(wb, a, sid)} reach ${tidy(r.y)}.` : r.message, changing: b };
}

// ── Solver ──────────────────────────────────────────────────────────────

export type ConstraintOp = Op | 'int' | 'bin';
export interface SolverConstraint { lhs: string; op: ConstraintOp; rhs?: string }
export interface SolverSpec {
  objective: string;
  goal: 'max' | 'min' | 'value';
  target?: number;
  vars: string;
  constraints: SolverConstraint[];
  nonNegative: boolean;
  method: 'auto' | 'simplex' | 'smooth';
}
export interface SolverOutcome { status: SolveResult['status']; message: string; method: 'simplex' | 'smooth'; values: (CellRef & { v: number })[]; objective: number }

export function runSolver(engine: CalcEngine, wb: Workbook, sid: string, spec: SolverSpec): SolverOutcome | string {
  const obj = resolveCells(wb, spec.objective, sid)?.[0];
  if (!obj) return 'Pick the objective cell (the formula to maximise, minimise or set).';
  const vars = resolveCells(wb, spec.vars, sid);
  if (!vars) return 'Pick the variable cells Solver may change.';
  if (vars.length > 200) return 'Solver can change up to 200 cells.';
  const bad = vars.find(v => isFormula(rawOf(wb, v)));
  if (bad) return `${cellLabel(wb, bad, sid)} holds a formula. Variable cells must hold values.`;
  if (spec.goal === 'value' && !Number.isFinite(spec.target)) return 'Enter the value the objective should reach.';
  const n = vars.length;
  const lower = vars.map(() => (spec.nonNegative ? 0 : -Infinity)), upper = vars.map(() => Infinity);
  const int = vars.map(() => false);
  const varIndex = (ref: CellRef) => vars.findIndex(v => v.sid === ref.sid && v.r === ref.r && v.c === ref.c);
  // each constraint row: lhs cell, op, rhs cell or constant
  const rows: { lhs: CellRef; op: Op; rhs: CellRef | number }[] = [];
  for (const k of spec.constraints) {
    const lhs = resolveCells(wb, k.lhs, sid);
    if (!lhs) return `"${k.lhs}" in a constraint is not a cell or range.`;
    if (k.op === 'int' || k.op === 'bin') {
      for (const cell of lhs) {
        const j = varIndex(cell);
        if (j < 0) return `${cellLabel(wb, cell, sid)} must be one of the variable cells to be ${k.op === 'int' ? 'a whole number' : 'binary'}.`;
        int[j] = true;
        if (k.op === 'bin') { lower[j] = Math.max(lower[j], 0); upper[j] = Math.min(upper[j], 1); }
      }
      continue;
    }
    const rhsText = (k.rhs ?? '').trim();
    const asNum = Number(rhsText.replace(/,/g, ''));
    const rhsCells = rhsText && !Number.isFinite(asNum) ? resolveCells(wb, rhsText, sid) : null;
    if (!rhsText || (!Number.isFinite(asNum) && !rhsCells)) return `The right side of "${k.lhs} ${k.op}" must be a number or a cell.`;
    if (rhsCells && rhsCells.length !== 1 && rhsCells.length !== lhs.length) return `"${k.lhs}" and "${rhsText}" are different sizes.`;
    lhs.forEach((cell, i) => {
      const rhs = rhsCells ? rhsCells[rhsCells.length === 1 ? 0 : i] : asNum;
      // a plain bound on a variable cell is kept as a bound
      const j = varIndex(cell);
      if (j >= 0 && typeof rhs === 'number') {
        if (k.op === '<=' || k.op === '=') upper[j] = Math.min(upper[j], rhs);
        if (k.op === '>=' || k.op === '=') lower[j] = Math.max(lower[j], rhs);
        return;
      }
      rows.push({ lhs: cell, op: k.op as Op, rhs });
    });
  }
  if (spec.goal === 'value') rows.push({ lhs: obj, op: '=', rhs: spec.target! });
  // targets: objective, then each row's lhs and rhs cells
  const targets: CellRef[] = [obj];
  const slot = new Map<string, number>();
  const want = (ref: CellRef) => { const key = `${ref.sid}|${ref.r}|${ref.c}`; let i = slot.get(key); if (i === undefined) { i = targets.length; targets.push(ref); slot.set(key, i); } return i; };
  const rowIdx = rows.map(rw => ({ l: want(rw.lhs), r: typeof rw.rhs === 'number' ? -1 : want(rw.rhs), k: typeof rw.rhs === 'number' ? rw.rhs : 0 }));
  const evalAt = (x: number[]): number[] => engine.whatIf(vars.map((v, j) => ({ ...v, v: x[j] })), targets).map(num);
  const split = (vals: number[]) => ({ f: spec.goal === 'value' ? 0 : vals[0], g: rowIdx.map(ri => vals[ri.l] - (ri.r >= 0 ? vals[ri.r] : ri.k)) });
  const start = vars.map(v => { const x = num(engine.getValue(v.sid, v.r, v.c)); return Number.isFinite(x) ? x : 0; });
  const ops = rows.map(r => r.op);
  const first = evalAt(start);
  if (!Number.isFinite(first[0])) return `The objective ${cellLabel(wb, obj, sid)} does not give a number. Check its formula first.`;

  const linear = spec.method === 'simplex' || (spec.method === 'auto' && looksLinear(x => { const s = split(evalAt(x)); return [s.f, ...s.g]; }, start));
  let res: SolveResult;
  if (linear) {
    // read the linear model off the sheet: value at zero plus one step per input
    const zero = vars.map(() => 0);
    const s0 = split(evalAt(zero));
    const c: number[] = [], A: number[][] = rows.map(() => new Array(n).fill(0));
    for (let j = 0; j < n; j++) {
      const e = zero.slice(); e[j] = 1;
      const s1 = split(evalAt(e));
      c.push(s1.f - s0.f);
      s1.g.forEach((g, k) => { A[k][j] = g - s0.g[k]; });
    }
    const b = s0.g.map(g => -g);
    const extraA: number[][] = [], extraOps: Op[] = [], extraB: number[] = [];
    vars.forEach((_, j) => {
      const row = new Array(n).fill(0); row[j] = 1;
      if (Number.isFinite(upper[j])) { extraA.push(row); extraOps.push('<='); extraB.push(upper[j]); }
      if (Number.isFinite(lower[j]) && lower[j] !== 0) { extraA.push(row); extraOps.push('>='); extraB.push(lower[j]); }
    });
    res = solveLinear({ c, c0: s0.f, maximize: spec.goal === 'max', A: [...A, ...extraA], ops: [...ops, ...extraOps], b: [...b, ...extraB], free: lower.map(l => l < 0), int });
    if (res.status === 'optimal' || res.status === 'stopped') res.value = tidy(evalAt(res.x)[0]);
  } else {
    res = solveSmooth({ evaluate: x => split(evalAt(x)), ops, maximize: spec.goal === 'max', start, lower, upper, int });
    if (spec.goal === 'value') res.value = tidy(evalAt(res.x)[0]);
  }
  return { status: res.status, message: res.message, method: linear ? 'simplex' : 'smooth', values: vars.map((v, j) => ({ ...v, v: res.x[j] })), objective: res.value };
}

// ── Scenarios ───────────────────────────────────────────────────────────

/** Scenario summary: each result cell's value under the current inputs and under every scenario. */
export function scenarioSummary(engine: CalcEngine, wb: Workbook, scenarios: Scenario[], results: CellRef[]): { headers: string[]; rows: (string | Value)[][] } {
  const sheetOf = (sid: string) => wb.sheets.find(s => s.id === sid);
  const headers = ['', 'Current values', ...scenarios.map(s => s.name)];
  const changing = new Map<string, CellRef>();
  for (const sc of scenarios) for (const c of sc.cells) changing.set(`${sc.sheetId}|${c.r}|${c.c}`, { sid: sc.sheetId, r: c.r, c: c.c });
  const rows: (string | Value)[][] = [['Changing cells:', null, ...scenarios.map(() => null)]];
  for (const ref of changing.values()) {
    rows.push([labelFor(sheetOf(ref.sid), ref, engine), engine.getValue(ref.sid, ref.r, ref.c), ...scenarios.map(sc => {
      const hit = sc.sheetId === ref.sid ? sc.cells.find(c => c.r === ref.r && c.c === ref.c) : undefined;
      return hit ? hit.v : engine.getValue(ref.sid, ref.r, ref.c);
    })]);
  }
  rows.push(['Result cells:', null, ...scenarios.map(() => null)]);
  const per = scenarios.map(sc => engine.whatIf(sc.cells.map(c => ({ sid: sc.sheetId, r: c.r, c: c.c, v: c.v as Value })), results));
  results.forEach((ref, i) => rows.push([labelFor(sheetOf(ref.sid), ref, engine), engine.getValue(ref.sid, ref.r, ref.c), ...per.map(p => p[i])]));
  return { headers, rows };
}

/** "Revenue growth (B3)": the text label to the left of a cell when there is one. */
export function labelFor(sheet: Sheet | undefined, ref: CellRef, engine?: CalcEngine): string {
  const a = `${colToLetters(ref.c)}${ref.r + 1}`;
  if (!sheet) return a;
  for (let c = ref.c - 1; c >= Math.max(0, ref.c - 4); c--) {
    const v = engine ? engine.getValue(sheet.id, ref.r, c) : sheet.rows[ref.r]?.[c];
    if (typeof v === 'string' && v.trim() && !isFormula(v)) return `${v.trim()} (${a})`;
  }
  return a;
}

/** Values to store for a scenario from the cells as they are now. */
export function captureScenario(wb: Workbook, sid: string, cellsText: string): Scenario['cells'] | string {
  const cells = resolveCells(wb, cellsText, sid);
  if (!cells) return `"${cellsText}" is not a cell or range.`;
  if (cells.some(c => c.sid !== sid)) return 'Scenario cells must all be on one sheet.';
  if (cells.length > 32) return 'A scenario can change up to 32 cells, like Excel.';
  const sheet = wb.sheets.find(s => s.id === sid)!;
  const f = cells.find(c => isFormula(sheet.rows[c.r]?.[c.c]));
  if (f) return `${colToLetters(f.c)}${f.r + 1} holds a formula. Scenario cells must hold values.`;
  return cells.map(c => ({ r: c.r, c: c.c, v: (sheet.rows[c.r]?.[c.c] ?? null) as Scalar }));
}

// ── Data tables ─────────────────────────────────────────────────────────

export interface DataTableSpec {
  /** formula cell(s) to work out: one for a two-input table, one or more for a one-input table */
  outputs: string[];
  rowInput?: string;
  rowValues?: number[];
  colInput?: string;
  colValues?: number[];
}

/**
 * Cells for a data table placed with its corner at (r, c): input values along the
 * top and/or left, references to the output formulas, and one =TABLE() that fills the rest.
 */
export function buildDataTable(wb: Workbook, homeSid: string, at: { r: number; c: number }, spec: DataTableSpec): { r: number; c: number; v: string | number | null }[] | string {
  const outs = spec.outputs.map(o => resolveCells(wb, o, homeSid)?.[0]);
  if (!outs.length || outs.some(o => !o)) return 'Pick the formula cell the table should work out.';
  const rIn = spec.rowInput ? resolveCells(wb, spec.rowInput, homeSid)?.[0] : undefined;
  const cIn = spec.colInput ? resolveCells(wb, spec.colInput, homeSid)?.[0] : undefined;
  if (!rIn && !cIn) return 'Pick at least one input cell.';
  if (spec.rowInput && !rIn) return `"${spec.rowInput}" is not a cell.`;
  if (spec.colInput && !cIn) return `"${spec.colInput}" is not a cell.`;
  if (rIn && !spec.rowValues?.length) return 'List the values for the row input.';
  if (cIn && !spec.colValues?.length) return 'List the values for the column input.';
  const ref = (x: CellRef) => cellLabel(wb, x, homeSid);
  const cells: { r: number; c: number; v: string | number | null }[] = [];
  const { r, c } = at;
  if (rIn && cIn) {
    cells.push({ r, c, v: `=${ref(outs[0]!)}` });
    spec.rowValues!.forEach((v, j) => cells.push({ r, c: c + 1 + j, v }));
    spec.colValues!.forEach((v, i) => cells.push({ r: r + 1 + i, c, v }));
    cells.push({ r: r + 1, c: c + 1, v: `=TABLE(${ref(rIn)}, ${ref(cIn)})` });
  } else if (cIn) {
    outs.forEach((o, j) => cells.push({ r, c: c + 1 + j, v: `=${ref(o!)}` }));
    spec.colValues!.forEach((v, i) => cells.push({ r: r + 1 + i, c, v }));
    cells.push({ r: r + 1, c: c + 1, v: `=TABLE(, ${ref(cIn)})` });
  } else {
    outs.forEach((o, i) => cells.push({ r: r + 1 + i, c, v: `=${ref(o!)}` }));
    spec.rowValues!.forEach((v, j) => cells.push({ r, c: c + 1 + j, v }));
    cells.push({ r: r + 1, c: c + 1, v: `=TABLE(${ref(rIn!)}, )` });
  }
  return cells;
}

/** "8%, 9%, 10%" or "8% to 12% step 1%" → numbers. */
export function parseSeries(text: string): number[] | null {
  const t = text.trim().toLowerCase();
  const pct = (s: string) => { const m = /^(-?[\d,]*\.?\d+)\s*(%|percent|k|m|l|lakh|lakhs|cr|crore|crores)?$/.exec(s.trim()); if (!m) return NaN; const n = parseFloat(m[1].replace(/,/g, '')); const u = m[2] ?? ''; return u === '%' || u === 'percent' ? n / 100 : u === 'k' ? n * 1e3 : u === 'm' ? n * 1e6 : /^l/.test(u) ? n * 1e5 : /^c/.test(u) ? n * 1e7 : n; };
  const rng = /^(.+?)\s+(?:to|through|-)\s+(.+?)(?:\s+(?:step|by|every|in steps of)\s+(.+))?$/.exec(t);
  if (rng) {
    const a = pct(rng[1]), b = pct(rng[2]);
    let step = rng[3] ? pct(rng[3]) : NaN;
    if (!Number.isFinite(a) || !Number.isFinite(b)) return null;
    if (!Number.isFinite(step) || step === 0) step = (b - a) / 4;
    step = Math.abs(step) * (b >= a ? 1 : -1);
    const out: number[] = [];
    for (let v = a, i = 0; (step > 0 ? v <= b + Math.abs(step) * 1e-9 : v >= b - Math.abs(step) * 1e-9) && i < 200; v = a + step * ++i) out.push(tidy(v));
    return out.length ? out : null;
  }
  const parts = t.split(/[,;]|\s+and\s+|\s+/).map(x => x.trim()).filter(Boolean);
  const nums = parts.map(pct);
  return nums.length && nums.every(Number.isFinite) ? nums.map(tidy) : null;
}

export { rangeToA1, isError };
