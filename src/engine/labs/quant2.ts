// More MeeQuant Lab models: the textbook simplex tableaux, aggregate planning, MRP, lot sizing,
// goal programming, process layout, work measurement, productivity, break-even, ABC analysis and
// capital investment. Plain numbers in, plain numbers out, like quant.ts.

import { solveLinear, type Op } from '../finance/solve';
import { LabError } from './quant';
import { normInv, sum, tidy } from './math';

const fail = (m: string): never => { throw new LabError(m); };
const EPS = 1e-9;

// ── Simplex tableaux, step by step (MeeSimplex) ─────────────────────────

/** A number written as a + b·M, the "big M" of the textbook method. */
export interface MNum { a: number; m: number }
const mAdd = (x: MNum, y: MNum): MNum => ({ a: x.a + y.a, m: x.m + y.m });
const mScale = (x: MNum, k: number): MNum => ({ a: x.a * k, m: x.m * k });
/** compare two big-M numbers: M is larger than any plain number */
const mCmp = (x: MNum, y: MNum) => (Math.abs(x.m - y.m) > EPS ? x.m - y.m : Math.abs(x.a - y.a) > EPS ? x.a - y.a : 0);
export function mText(x: MNum, dp = 4): string {
  const r = (v: number) => Number(tidy(Math.round(v * 10 ** dp) / 10 ** dp));
  const a = r(x.a), m = r(x.m);
  if (!m) return String(a);
  const mPart = m === 1 ? 'M' : m === -1 ? '-M' : `${m}M`;
  if (!a) return mPart;
  return `${mPart} ${a < 0 ? '-' : '+'} ${Math.abs(a)}`;
}

export interface Tableau {
  /** column names: decision variables, then slack (S), surplus and artificial (A) columns */
  cols: string[];
  /** objective coefficient of each column */
  cj: MNum[];
  basis: number[];
  /** constraint rows: one value per column, then the right-hand side (quantity) */
  rows: number[][];
  zj: MNum[];
  zValue: MNum;
  net: MNum[];
  /** the pivot taken from this tableau, if any */
  enter?: number;
  leave?: number;
  ratios?: (number | null)[];
}
export interface SimplexOutput {
  status: 'optimal' | 'infeasible' | 'unbounded' | 'stopped';
  tableaux: Tableau[];
  x: number[];
  value: number;
  /** another best answer exists (a non-basic column has Cj − Zj of zero) */
  alternate: boolean;
  /** a basic variable sits at zero in some tableau */
  degenerate: boolean;
  /** value of one more unit of each right-hand side, read from the final tableau */
  dual: number[];
}

/** The big-M simplex method with every tableau kept, as taught in management science courses. */
export function simplexSteps(p: { maximize: boolean; c: number[]; A: number[][]; ops: Op[]; b: number[]; names?: string[] }, maxIter = 40): SimplexOutput {
  const n = p.c.length, m = p.A.length;
  if (!n) fail('Add at least one variable.');
  if (!m) fail('Add at least one constraint.');
  if (n + 2 * m > 60) fail('The step-by-step tableaux are for teaching-sized models (up to about 20 variables and constraints). Use MeeOptima for bigger ones.');
  const A = p.A.map(r => r.slice()), b = p.b.slice(), ops = p.ops.slice(), flipped = new Array(m).fill(false);
  for (let i = 0; i < m; i++) if (b[i] < 0) { A[i] = A[i].map(v => -v); b[i] = -b[i]; ops[i] = ops[i] === '<=' ? '>=' : ops[i] === '>=' ? '<=' : '='; flipped[i] = true; }
  const names = p.names?.length === n ? p.names : p.c.map((_, j) => `X${j + 1}`);
  const cols: string[] = [...names];
  const cj: MNum[] = p.c.map(a => ({ a, m: 0 }));
  const bigM: MNum = { a: 0, m: p.maximize ? -1 : 1 };
  const slackOf: number[] = new Array(m).fill(-1), artOf: number[] = new Array(m).fill(-1);
  for (let i = 0; i < m; i++) if (ops[i] !== '=') { slackOf[i] = cols.length; cols.push(`S${i + 1}`); cj.push({ a: 0, m: 0 }); }
  for (let i = 0; i < m; i++) if (ops[i] !== '<=') { artOf[i] = cols.length; cols.push(`A${i + 1}`); cj.push(bigM); }
  const W = cols.length;
  const rows = A.map((r, i) => {
    const row = new Array(W + 1).fill(0);
    for (let j = 0; j < n; j++) row[j] = r[j] ?? 0;
    if (slackOf[i] >= 0) row[slackOf[i]] = ops[i] === '<=' ? 1 : -1;
    if (artOf[i] >= 0) row[artOf[i]] = 1;
    row[W] = b[i];
    return row;
  });
  const basis = rows.map((_, i) => (ops[i] === '<=' ? slackOf[i] : artOf[i]));
  const snap = (): Tableau => {
    const zj = cols.map((_, j) => rows.reduce((s, r, i) => mAdd(s, mScale(cj[basis[i]], r[j])), { a: 0, m: 0 } as MNum));
    const zValue = rows.reduce((s, r, i) => mAdd(s, mScale(cj[basis[i]], r[W])), { a: 0, m: 0 } as MNum);
    return { cols, cj, basis: basis.slice(), rows: rows.map(r => r.map(tidy)), zj, zValue, net: cj.map((c, j) => mAdd(c, mScale(zj[j], -1))) };
  };
  const tableaux: Tableau[] = [];
  let status: SimplexOutput['status'] = 'stopped';
  let degenerate = false;
  for (let it = 0; it <= maxIter; it++) {
    const t = snap();
    tableaux.push(t);
    if (rows.some((r, i) => Math.abs(r[W]) < EPS && basis[i] >= 0)) degenerate = true;
    // entering column: the best improvement (largest Cj − Zj when maximising, most negative when minimising)
    let enter = -1;
    for (let j = 0; j < W; j++) {
      if (basis.includes(j)) continue;
      const d = p.maximize ? t.net[j] : mScale(t.net[j], -1);
      if (mCmp(d, { a: 0, m: 0 }) > 1e-10 && (enter < 0 || mCmp(d, p.maximize ? t.net[enter] : mScale(t.net[enter], -1)) > 1e-12)) enter = j;
    }
    if (enter < 0) { status = 'optimal'; break; }
    const ratios = rows.map(r => (r[enter] > EPS ? r[W] / r[enter] : null));
    let leave = -1;
    ratios.forEach((q, i) => { if (q !== null && (leave < 0 || q < ratios[leave]! - 1e-12)) leave = i; });
    t.enter = enter; t.ratios = ratios.map(q => (q === null ? null : tidy(q)));
    if (leave < 0) { status = 'unbounded'; break; }
    t.leave = leave;
    if (it === maxIter) break;
    const pv = rows[leave][enter];
    for (let j = 0; j <= W; j++) rows[leave][j] /= pv;
    for (let i = 0; i < m; i++) if (i !== leave && Math.abs(rows[i][enter]) > EPS) { const f = rows[i][enter]; for (let j = 0; j <= W; j++) rows[i][j] -= f * rows[leave][j]; }
    basis[leave] = enter;
  }
  const last = tableaux[tableaux.length - 1];
  const x = new Array(n).fill(0);
  last.basis.forEach((bj, i) => { if (bj < n) x[bj] = tidy(last.rows[i][W]); });
  if (status === 'optimal' && last.basis.some((bj, i) => artOf.includes(bj) && last.rows[i][W] > 1e-7)) status = 'infeasible';
  const alternate = status === 'optimal' && cols.some((_, j) => j < W && !last.basis.includes(j) && !artOf.includes(j) && Math.abs(last.net[j].m) < EPS && Math.abs(last.net[j].a) < 1e-9);
  // dual value of row i: Zj of its slack column (sign set by the slack's +1 or −1), or of its artificial column without M
  const dual = rows.map((_, i) => {
    let d: number;
    if (slackOf[i] >= 0) d = last.zj[slackOf[i]].a * (ops[i] === '<=' ? 1 : -1);
    else d = last.zj[artOf[i]].a;
    return tidy(flipped[i] ? -d : d);
  });
  return { status, tableaux, x, value: tidy(sum(p.c.map((c, j) => c * x[j]))), alternate, degenerate, dual };
}

// ── Aggregate planning (MeePlan) ────────────────────────────────────────

export interface AggInput {
  demand: number[];
  regCap?: number[]; otCap?: number[]; subCap?: number[];
  regCost: number; otCost: number; subCost: number;
  holdCost: number; backCost: number;
  hireCost: number; fireCost: number;
  startInv: number; startRate: number; endInv: number;
}
export interface AggPeriod { demand: number; regular: number; overtime: number; subcontract: number; hire: number; fire: number; inventory: number; backorder: number }
export interface AggPlan { periods: AggPeriod[]; cost: { regular: number; overtime: number; subcontract: number; holding: number; backorder: number; hiring: number; firing: number; total: number }; feasible: boolean }

function costPlan(inp: AggInput, prod: { regular: number; overtime: number; subcontract: number }[]): AggPlan {
  // with no starting rate given, the first period's rate costs nothing to set up
  let inv = inp.startInv, rate = Number.isFinite(inp.startRate) ? inp.startRate : prod[0]?.regular ?? 0;
  const periods: AggPeriod[] = prod.map((q, t) => {
    const change = q.regular - rate;
    rate = q.regular;
    inv += q.regular + q.overtime + q.subcontract - inp.demand[t];
    return { demand: inp.demand[t], ...q, hire: Math.max(0, change), fire: Math.max(0, -change), inventory: Math.max(0, inv), backorder: Math.max(0, -inv) };
  });
  const s = (f: (p: AggPeriod) => number) => tidy(sum(periods.map(f)));
  const cost = {
    regular: s(p => p.regular * inp.regCost), overtime: s(p => p.overtime * inp.otCost), subcontract: s(p => p.subcontract * inp.subCost),
    holding: s(p => p.inventory * inp.holdCost), backorder: s(p => p.backorder * inp.backCost),
    hiring: s(p => p.hire * inp.hireCost), firing: s(p => p.fire * inp.fireCost), total: 0,
  };
  cost.total = tidy(cost.regular + cost.overtime + cost.subcontract + cost.holding + cost.backorder + cost.hiring + cost.firing);
  const last = periods[periods.length - 1];
  return { periods, cost, feasible: last.backorder < 1e-6 && last.inventory >= inp.endInv - 1e-6 };
}

export type AggStrategy = 'level' | 'chase' | 'optimal';

/** One aggregate production plan: level output, chase demand, or the lowest-cost plan found by linear programming. */
export function aggregatePlan(inp: AggInput, strategy: AggStrategy): AggPlan {
  const T = inp.demand.length;
  if (!T) fail('Add at least one period of demand.');
  inp.demand.forEach((d, t) => { if (!Number.isFinite(d) || d < 0) fail(`Demand in period ${t + 1} should be 0 or more.`); });
  const cap = (a: number[] | undefined, t: number) => (a && Number.isFinite(a[t]) ? a[t] : Infinity);
  if (strategy === 'level' || strategy === 'chase') {
    const need = sum(inp.demand) - inp.startInv + inp.endInv;
    let inv = inp.startInv;
    const prod = inp.demand.map((d, t) => {
      // the regular amount wanted this period; anything above regular time capacity goes to overtime, then subcontracting
      let want = strategy === 'level' ? Math.max(0, need) / T : Math.max(0, d - inv + (t === T - 1 ? inp.endInv : 0));
      const regular = Math.min(want, cap(inp.regCap, t)); want -= regular;
      const overtime = Math.min(want, cap(inp.otCap, t)); want -= overtime;
      const subcontract = Math.min(want, cap(inp.subCap, t));
      inv += regular + overtime + subcontract - d;
      return { regular: tidy(regular), overtime: tidy(overtime), subcontract: tidy(subcontract) };
    });
    return costPlan(inp, prod);
  }
  // linear program: per period R, O, S, I, B, H, F (7 variables)
  const V = 7, idx = (t: number, k: number) => t * V + k;
  const c: number[] = [];
  for (let t = 0; t < T; t++) c.push(inp.regCost, inp.otCost, inp.subCost, inp.holdCost, inp.backCost, inp.hireCost, inp.fireCost);
  const A: number[][] = [], ops: Op[] = [], b: number[] = [];
  const row = () => new Array(T * V).fill(0);
  for (let t = 0; t < T; t++) {
    // inventory balance: I_t − B_t − I_{t−1} + B_{t−1} − R − O − S = −D_t
    const r = row();
    r[idx(t, 3)] = 1; r[idx(t, 4)] = -1; r[idx(t, 0)] = -1; r[idx(t, 1)] = -1; r[idx(t, 2)] = -1;
    if (t) { r[idx(t - 1, 3)] = -1; r[idx(t - 1, 4)] = 1; }
    A.push(r); ops.push('='); b.push(-inp.demand[t] + (t ? 0 : inp.startInv));
    // rate change: R_t − R_{t−1} − H + F = 0
    const h = row();
    h[idx(t, 0)] = 1; h[idx(t, 5)] = -1; h[idx(t, 6)] = 1;
    if (t) h[idx(t - 1, 0)] = -1;
    if (t || Number.isFinite(inp.startRate)) { A.push(h); ops.push('='); b.push(t ? 0 : inp.startRate); }
    for (const [k, arr] of [[0, inp.regCap], [1, inp.otCap], [2, inp.subCap]] as const) {
      const lim = cap(arr, t);
      if (Number.isFinite(lim)) { const q = row(); q[idx(t, k)] = 1; A.push(q); ops.push('<='); b.push(lim); }
    }
  }
  const e = row(); e[idx(T - 1, 3)] = 1; A.push(e); ops.push('>='); b.push(inp.endInv);
  const f = row(); f[idx(T - 1, 4)] = 1; A.push(f); ops.push('='); b.push(0);
  const r = solveLinear({ c, maximize: false, A, ops, b });
  if (r.status !== 'optimal') fail('No plan meets demand within the capacities given. Raise a capacity or allow subcontracting.');
  return costPlan(inp, Array.from({ length: T }, (_, t) => ({ regular: tidy(r.x[idx(t, 0)]), overtime: tidy(r.x[idx(t, 1)]), subcontract: tidy(r.x[idx(t, 2)]) })));
}

// ── Lot sizing (MeeLot) ─────────────────────────────────────────────────

export type LotRule = 'l4l' | 'eoq' | 'poq' | 'ppb' | 'luc' | 'silverMeal' | 'wagnerWhitin' | 'foq';
export interface LotPlan { rule: LotRule; orders: number[]; inventory: number[]; setups: number; setupCost: number; holdingCost: number; total: number; shortage: boolean }

function lotCost(net: number[], orders: number[], setup: number, hold: number, start = 0, rule: LotRule = 'l4l'): LotPlan {
  let inv = start, short = false;
  const inventory = net.map((d, t) => { inv += orders[t] - d; if (inv < -1e-9) short = true; return tidy(inv); });
  const setups = orders.filter(q => q > 1e-9).length;
  const holdingCost = tidy(sum(inventory.map(i => Math.max(0, i))) * hold);
  return { rule, orders: orders.map(tidy), inventory, setups, setupCost: tidy(setups * setup), holdingCost, total: tidy(setups * setup + holdingCost), shortage: short };
}

/** Order quantities for a run of period demands. `extra` is the fixed quantity (FOQ) or the periods covered (POQ). */
export function lotSize(demand: number[], setup: number, hold: number, rule: LotRule, extra?: number): LotPlan {
  const T = demand.length;
  if (!T) fail('Add at least one period of demand.');
  if (!(setup >= 0) || !(hold > 0)) fail('The setup cost should be 0 or more and the holding cost more than 0.');
  const orders = new Array(T).fill(0);
  const avg = sum(demand) / T;
  const eoqQ = avg > 0 ? Math.sqrt((2 * avg * setup) / hold) : 0;
  // the cost of covering periods i..j with one order placed in period i
  const holdOf = (i: number, j: number) => { let h = 0; for (let k = i + 1; k <= j; k++) h += demand[k] * (k - i) * hold; return h; };
  if (rule === 'l4l') demand.forEach((d, t) => { orders[t] = d; });
  else if (rule === 'eoq' || rule === 'foq') {
    const q = rule === 'foq' ? (extra ?? 0) : eoqQ;
    if (!(q > 0)) fail(rule === 'foq' ? 'Fill in the fixed order quantity.' : 'Demand is zero, so there is nothing to order.');
    let inv = 0;
    demand.forEach((d, t) => { if (inv < d - 1e-9) { const k = Math.ceil((d - inv) / q - 1e-9); orders[t] = k * q; inv += k * q; } inv -= d; });
  } else if (rule === 'poq') {
    const p = Math.max(1, Math.round(extra ?? (avg > 0 ? eoqQ / avg : 1)));
    // fixed windows of p periods; each window's order goes in its first period with demand
    for (let t = 0; t < T; t += p) { const f = demand.slice(t, t + p).findIndex(x => x > 0); if (f >= 0) orders[t + f] = sum(demand.slice(t, t + p)); }
  } else if (rule === 'wagnerWhitin') {
    // shortest path over "order in period i covers i..j"
    const best = new Array(T + 1).fill(Infinity), from = new Array(T + 1).fill(-1);
    best[0] = 0;
    for (let j = 1; j <= T; j++) for (let i = 0; i < j; i++) {
      const cov = sum(demand.slice(i, j));
      const cst = best[i] + (cov > 0 ? setup + holdOf(i, j - 1) : 0);
      if (cst < best[j] - 1e-9) { best[j] = cst; from[j] = i; }
    }
    for (let j = T; j > 0; j = from[j]) orders[from[j]] = sum(demand.slice(from[j], j));
  } else {
    // part-period balancing, least unit cost and Silver-Meal: grow each order one period at a time
    for (let t = 0; t < T;) {
      while (t < T && demand[t] <= 0) t++;
      if (t >= T) break;
      let j = t;
      const score = (k: number) => {
        const h = holdOf(t, k);
        if (rule === 'ppb') return Math.abs(h - setup);
        if (rule === 'luc') return (setup + h) / sum(demand.slice(t, k + 1));
        return (setup + h) / (k - t + 1);
      };
      while (j + 1 < T) {
        if (rule === 'ppb') { if (holdOf(t, j + 1) > setup && score(j + 1) >= score(j)) break; }
        else if (score(j + 1) > score(j) + 1e-12) break;
        j++;
      }
      orders[t] = sum(demand.slice(t, j + 1));
      t = j + 1;
    }
  }
  return lotCost(demand, orders, setup, hold, 0, rule);
}

// ── Material requirements planning (MeeMRP) ─────────────────────────────

export interface MrpItem {
  name: string;
  /** parents of this item and how many of it each one needs */
  parents: { name: string; qty: number }[];
  lead: number; onHand: number; safety: number;
  /** "L4L", "FOQ 50", "POQ 3" or "MIN 20" */
  lot: string;
  /** receipts already on order, by period (1-based) */
  receipts: Record<number, number>;
}
export interface MrpRecord { name: string; level: number; gross: number[]; receipts: number[]; onHand: number[]; net: number[]; plannedReceipts: number[]; plannedReleases: number[]; pastDue: number }

/** Explode a master schedule through a bill of materials, item by item, level by level. */
export function mrp(items: MrpItem[], master: Record<string, number[]>, periods: number): MrpRecord[] {
  if (!items.length) fail('Add at least one item.');
  const byName = new Map(items.map(i => [i.name, i]));
  for (const it of items) for (const p of it.parents) if (!byName.has(p.name)) fail(`${it.name} lists "${p.name}" as its parent, but there is no item called "${p.name}".`);
  // low-level code: the deepest level an item appears at
  const level = new Map<string, number>();
  const depth = (name: string, seen: Set<string>): number => {
    if (level.has(name)) return level.get(name)!;
    if (seen.has(name)) fail(`The bill of materials goes round in a loop at "${name}".`);
    seen.add(name);
    const it = byName.get(name)!;
    const d = it.parents.length ? Math.max(...it.parents.map(p => depth(p.name, seen) + 1)) : 0;
    seen.delete(name);
    level.set(name, d);
    return d;
  };
  items.forEach(i => depth(i.name, new Set()));
  const order = [...items].sort((a, b) => level.get(a.name)! - level.get(b.name)!);
  const out = new Map<string, MrpRecord>();
  for (const it of order) {
    const gross = new Array(periods).fill(0);
    (master[it.name] ?? []).forEach((q, t) => { if (t < periods) gross[t] += q || 0; });
    for (const p of it.parents) out.get(p.name)!.plannedReleases.forEach((q, t) => { gross[t] += q * p.qty; });
    const receipts = new Array(periods).fill(0);
    Object.entries(it.receipts).forEach(([k, q]) => { const t = Number(k) - 1; if (t >= 0 && t < periods) receipts[t] += q; });
    const m = (it.lot.trim().toUpperCase().match(/^(L4L|LFL|LOT FOR LOT|FOQ|FIXED|POQ|MIN)?\s*(\d+(?:\.\d+)?)?$/) ?? fail(`The lot size for ${it.name} should be L4L, FOQ 50, POQ 3 or MIN 20, not "${it.lot}".`)) as RegExpMatchArray;
    const kind = (m[1] ?? (m[2] ? 'FOQ' : 'L4L')).replace('FIXED', 'FOQ').replace(/LFL|LOT FOR LOT/, 'L4L');
    const k = Number(m[2] ?? 0);
    if ((kind === 'FOQ' || kind === 'POQ') && !(k > 0)) fail(`Give a number after ${kind} for ${it.name}.`);
    const onHand = new Array(periods).fill(0), net = new Array(periods).fill(0), plannedReceipts = new Array(periods).fill(0);
    let inv = it.onHand;
    for (let t = 0; t < periods; t++) {
      const avail = inv + receipts[t] - gross[t];
      if (avail < it.safety - 1e-9 && plannedReceipts[t] === 0) {
        const n = it.safety - avail;
        net[t] = tidy(n);
        let q = n;
        if (kind === 'FOQ') q = Math.ceil(n / k - 1e-9) * k;
        else if (kind === 'MIN') q = Math.max(n, k);
        else if (kind === 'POQ') {
          // cover this period and the next k − 1 periods: add the largest shortfall those periods would build up
          let run = 0, deficit = 0;
          for (let u = t + 1; u < Math.min(periods, t + k); u++) { run += gross[u] - receipts[u]; deficit = Math.max(deficit, run); }
          q = n + deficit;
        }
        plannedReceipts[t] = tidy(q);
      }
      inv = avail + plannedReceipts[t];
      onHand[t] = tidy(inv);
    }
    const plannedReleases = new Array(periods).fill(0);
    let pastDue = 0;
    plannedReceipts.forEach((q, t) => { if (!q) return; const r = t - it.lead; if (r >= 0) plannedReleases[r] += q; else pastDue += q; });
    out.set(it.name, { name: it.name, level: level.get(it.name)!, gross: gross.map(tidy), receipts, onHand, net, plannedReceipts, plannedReleases: plannedReleases.map(tidy), pastDue: tidy(pastDue) });
  }
  return order.map(i => out.get(i.name)!);
}

// ── Goal programming (MeeGoal) ──────────────────────────────────────────

export interface Goal { name: string; coef: number[]; sign: Op; target: number; priority: number | 'hard'; weight: number }
export interface GoalResult { x: number[]; goals: { name: string; achieved: number; target: number; under: number; over: number; met: boolean; priority: number | 'hard' }[]; byPriority: { priority: number; deviation: number }[]; status: 'optimal' | 'infeasible' }

/**
 * Goal programming. Each soft goal gets an under (d−) and over (d+) deviation. "<=" goals are hurt by
 * going over, ">=" by falling short, "=" by both. Preemptive: satisfy priority 1 as well as possible,
 * hold that, then priority 2, and so on. Weighted: one objective of weight × deviation.
 */
export function goalProgram(goals: Goal[], nVars: number, mode: 'preemptive' | 'weighted'): GoalResult {
  if (!nVars) fail('Add at least one variable.');
  if (!goals.length) fail('Add at least one goal.');
  const soft = goals.map((g, i) => ({ g, i })).filter(x => x.g.priority !== 'hard');
  const N = nVars + 2 * soft.length;
  const dm = (k: number) => nVars + 2 * k, dp = (k: number) => nVars + 2 * k + 1;
  const A: number[][] = [], ops: Op[] = [], b: number[] = [];
  goals.forEach(g => {
    const r = new Array(N).fill(0);
    g.coef.forEach((a, j) => { r[j] = a; });
    if (g.priority === 'hard') { A.push(r); ops.push(g.sign); b.push(g.target); return; }
    const k = soft.findIndex(s => s.g === g);
    r[dm(k)] = 1; r[dp(k)] = -1;
    A.push(r); ops.push('='); b.push(g.target);
  });
  const penalty = (k: number) => { const s = soft[k].g.sign; return { under: s !== '<=', over: s !== '>=' }; };
  const objFor = (filter: (k: number) => boolean) => {
    const c = new Array(N).fill(0);
    soft.forEach((s, k) => { if (!filter(k)) return; const w = s.g.weight || 1; const p = penalty(k); if (p.under) c[dm(k)] = w; if (p.over) c[dp(k)] = w; });
    return c;
  };
  let x: number[] | null = null;
  const byPriority: { priority: number; deviation: number }[] = [];
  if (mode === 'weighted') {
    const r = solveLinear({ c: objFor(() => true), maximize: false, A, ops, b });
    if (r.status !== 'optimal') return { x: [], goals: [], byPriority: [], status: 'infeasible' };
    x = r.x;
  } else {
    const levels = [...new Set(soft.map(s => s.g.priority as number))].sort((a, b2) => a - b2);
    if (!levels.length) {
      const r = solveLinear({ c: new Array(N).fill(0), maximize: false, A, ops, b });
      if (r.status !== 'optimal') return { x: [], goals: [], byPriority: [], status: 'infeasible' };
      x = r.x;
    }
    for (const lv of levels) {
      const c = objFor(k => soft[k].g.priority === lv);
      const r = solveLinear({ c, maximize: false, A, ops, b });
      if (r.status !== 'optimal') return { x: [], goals: [], byPriority: [], status: 'infeasible' };
      byPriority.push({ priority: lv, deviation: tidy(r.value) });
      A.push(c); ops.push('<='); b.push(r.value + 1e-9 * Math.max(1, Math.abs(r.value)));
      x = r.x;
    }
  }
  // round away the tiny slack allowed when each priority's result is held
  const xs = x!.map(v => tidy(Math.round(v * 1e6) / 1e6));
  if (mode === 'weighted') {
    const levels = [...new Set(soft.map(s => s.g.priority as number))].sort((a, b2) => a - b2);
    levels.forEach(lv => { const c = objFor(k => soft[k].g.priority === lv); byPriority.push({ priority: lv, deviation: tidy(sum(c.map((cc, j) => cc * xs[j]))) }); });
  }
  return {
    x: xs.slice(0, nVars), byPriority, status: 'optimal',
    goals: goals.map(g => {
      const achieved = tidy(sum(g.coef.map((a, j) => a * xs[j])));
      const under = tidy(Math.max(0, g.target - achieved)), over = tidy(Math.max(0, achieved - g.target));
      const met = g.sign === '<=' ? over < 1e-6 : g.sign === '>=' ? under < 1e-6 : under < 1e-6 && over < 1e-6;
      return { name: g.name, achieved, target: g.target, under, over, met, priority: g.priority };
    }),
  };
}

// ── Process layout (MeeLayout) ──────────────────────────────────────────

/** Place departments in rooms so that trips × distance is smallest. Every order is tried for up to 8 departments; bigger layouts use pairwise swaps. */
export function processLayout(flow: number[][], dist: number[][]): { place: number[]; cost: number; startCost: number; exact: boolean; checked: number } {
  const n = flow.length;
  if (n < 2) fail('Add at least two departments.');
  if (dist.length !== n) fail(`There are ${n} departments but ${dist.length} rooms. Give one room for each department.`);
  const cost = (pl: number[]) => { let c = 0; for (let i = 0; i < n; i++) for (let j = 0; j < n; j++) if (i !== j) c += flow[i][j] * dist[pl[i]][pl[j]]; return c; };
  const start = [...Array(n).keys()];
  const startCost = cost(start);
  if (n <= 8) {
    let best = start.slice(), bestC = startCost, checked = 0;
    const perm = start.slice();
    const go = (k: number) => {
      if (k === n) { checked++; const c = cost(perm); if (c < bestC - 1e-9) { bestC = c; best = perm.slice(); } return; }
      for (let i = k; i < n; i++) { [perm[k], perm[i]] = [perm[i], perm[k]]; go(k + 1); [perm[k], perm[i]] = [perm[i], perm[k]]; }
    };
    go(0);
    return { place: best, cost: tidy(bestC), startCost: tidy(startCost), exact: true, checked };
  }
  let pl = start.slice(), c = startCost, checked = 0, better = true;
  while (better) {
    better = false;
    for (let i = 0; i < n; i++) for (let j = i + 1; j < n; j++) {
      [pl[i], pl[j]] = [pl[j], pl[i]]; checked++;
      const c2 = cost(pl);
      if (c2 < c - 1e-9) { c = c2; better = true; } else [pl[i], pl[j]] = [pl[j], pl[i]];
    }
  }
  return { place: pl, cost: tidy(c), startCost: tidy(startCost), exact: false, checked };
}

// ── Work measurement (MeeTime) ──────────────────────────────────────────

export function timeStudy(elements: { name: string; times: number[]; rating: number; every?: number }[], allowance: number, accuracy = 0.05, confidence = 0.95) {
  if (!elements.length) fail('Add at least one work element.');
  if (!(allowance >= 0 && allowance < 1)) fail('The allowance should be between 0% and 100%.');
  const z = normInv(1 - (1 - confidence) / 2);
  const rows = elements.map(e => {
    const t = e.times.filter(Number.isFinite);
    if (!t.length) fail(`Add at least one timing for ${e.name}.`);
    const avg = sum(t) / t.length;
    const sd = t.length > 1 ? Math.sqrt(sum(t.map(x => (x - avg) ** 2)) / (t.length - 1)) : 0;
    const normal = (avg * e.rating) / (e.every && e.every > 0 ? e.every : 1);
    const needN = avg > 0 ? Math.ceil(((z * sd) / (accuracy * avg)) ** 2) : 0;
    return { name: e.name, n: t.length, avg: tidy(avg), sd: tidy(sd), rating: e.rating, normal: tidy(normal), needN };
  });
  const normal = tidy(sum(rows.map(r => r.normal)));
  return { rows, normal, standard: tidy(normal / (1 - allowance)), z: tidy(z), sampleSize: Math.max(0, ...rows.map(r => r.needN)) };
}

export function workSampling(p: number, accuracy: number, confidence = 0.95): { n: number; z: number } {
  if (!(p > 0 && p < 1)) fail('The share observed should be between 0% and 100%.');
  if (!(accuracy > 0 && accuracy < 1)) fail('The accuracy should be between 0% and 100%.');
  const z = normInv(1 - (1 - confidence) / 2);
  return { n: Math.ceil((z * z * p * (1 - p)) / (accuracy * accuracy) - 1e-9), z: tidy(z) };
}

// ── Break-even and crossover (MeeBreakEven) ─────────────────────────────

export function breakEven(options: { name: string; fixed: number; variable: number }[], price?: number) {
  if (!options.length) fail('Add at least one option.');
  const be = options.map(o => {
    const margin = price !== undefined ? price - o.variable : NaN;
    const units = margin > 0 ? o.fixed / margin : NaN;
    return { ...o, units: tidy(units), revenue: tidy(units * (price ?? NaN)) };
  });
  const crossovers: { a: string; b: string; volume: number; cost: number }[] = [];
  for (let i = 0; i < options.length; i++) for (let j = i + 1; j < options.length; j++) {
    const A = options[i], B = options[j];
    const dv = A.variable - B.variable;
    if (Math.abs(dv) < EPS) continue;
    const v = (B.fixed - A.fixed) / dv;
    if (v > 0) crossovers.push({ a: A.name, b: B.name, volume: tidy(v), cost: tidy(A.fixed + A.variable * v) });
  }
  return { options: be, crossovers: crossovers.sort((a, b) => a.volume - b.volume) };
}

// ── ABC analysis (MeeABC) ───────────────────────────────────────────────

export function abcAnalysis(items: { name: string; units: number; cost: number }[], aCut = 0.8, bCut = 0.95) {
  if (!items.length) fail('Add at least one item.');
  if (!(aCut > 0 && aCut < bCut && bCut <= 1)) fail('The A share should be below the B share, and both between 0% and 100%.');
  const rows = items.map(i => ({ ...i, value: i.units * i.cost })).sort((a, b) => b.value - a.value);
  const total = sum(rows.map(r => r.value));
  if (!(total > 0)) fail('The items have no value in total. Fill in units and unit costs.');
  let run = 0;
  const out = rows.map((r, i) => {
    run += r.value;
    const share = run / total;
    // an item is A while the running share stays within the A cut (the first item is always A), then B, then C
    const cls = i === 0 || share <= aCut + 1e-9 ? 'A' : share <= bCut + 1e-9 ? 'B' : 'C';
    return { ...r, value: tidy(r.value), share: tidy(r.value / total), cumulative: tidy(share), cls };
  });
  const summary = (['A', 'B', 'C'] as const).map(c => { const g = out.filter(r => r.cls === c); return { cls: c, items: g.length, itemShare: tidy(g.length / out.length), value: tidy(sum(g.map(r => r.value))), valueShare: tidy(sum(g.map(r => r.value)) / total) }; });
  return { rows: out, summary, total: tidy(total) };
}

// ── Capital investment (MeeInvest) ──────────────────────────────────────

export function npv(rate: number, flows: number[]): number { return flows.reduce((s, f, t) => s + f / (1 + rate) ** t, 0); }
export function irr(flows: number[]): number {
  if (!flows.some(f => f < 0) || !flows.some(f => f > 0)) return NaN;
  let lo = -0.9999, hi = 1;
  while (npv(hi, flows) * npv(lo, flows) > 0 && hi < 1e6) hi *= 2;
  if (npv(hi, flows) * npv(lo, flows) > 0) return NaN;
  for (let i = 0; i < 200; i++) { const mid = (lo + hi) / 2; if (npv(lo, flows) * npv(mid, flows) <= 0) hi = mid; else lo = mid; }
  return (lo + hi) / 2;
}
/** Years until the running total of cash flows turns positive, counting part of a year. */
export function payback(flows: number[], rate = 0): number {
  let run = 0;
  for (let t = 0; t < flows.length; t++) {
    const f = flows[t] / (1 + rate) ** t;
    if (run < 0 && run + f >= 0 && t > 0) return t - 1 + -run / f;
    run += f;
  }
  return run >= 0 && flows[0] >= 0 ? 0 : NaN;
}
export function investments(projects: { name: string; flows: number[] }[], rate: number) {
  return projects.map(p => {
    const initial = -Math.min(0, p.flows[0] ?? 0);
    const v = npv(rate, p.flows);
    return { name: p.name, npv: tidy(v), irr: tidy(irr(p.flows)), payback: tidy(payback(p.flows)), discountedPayback: tidy(payback(p.flows, rate)), index: initial > 0 ? tidy((v + initial) / initial) : NaN };
  });
}

// ── Productivity (MeeProductivity) ──────────────────────────────────────

export function productivity(periods: string[], output: number[], inputs: { name: string; values: number[] }[]) {
  if (!inputs.length) fail('Add at least one input column.');
  const rows = periods.map((p, t) => {
    const single = inputs.map(i => (i.values[t] > 0 ? output[t] / i.values[t] : NaN));
    const total = sum(inputs.map(i => i.values[t]));
    return { period: p, output: output[t], single: single.map(tidy), multi: tidy(total > 0 ? output[t] / total : NaN) };
  });
  const change = rows.length > 1 ? tidy(rows[rows.length - 1].multi / rows[0].multi - 1) : NaN;
  return { rows, change };
}
