// MeeQuant Lab: the operations-research models taught in management science courses, written
// from the textbook methods. Each function takes plain numbers and returns plain numbers, so the
// hub, macros and tests can all call them.

import { solveLinear, type Op } from '../finance/solve';
import { invert, normCdf, normInv, rng, solveSystem, sum, tidy } from './math';

export class LabError extends Error {}
const fail = (m: string): never => { throw new LabError(m); };
const finite = (x: number, what: string) => (Number.isFinite(x) ? x : fail(`${what} must be a number.`));
const positive = (x: number, what: string) => (finite(x, what) > 0 ? x : fail(`${what} must be more than 0.`));

// ── Linear and integer programming (MeeOptima) ──────────────────────────

export interface LpInput { maximize: boolean; c: number[]; A: number[][]; ops: Op[]; b: number[]; int?: boolean[] }
export interface LpOutput { status: 'optimal' | 'infeasible' | 'unbounded' | 'stopped'; x: number[]; value: number; slack: number[]; shadow: (number | null)[]; message: string }

export function linearProgram(p: LpInput): LpOutput {
  if (!p.c.length) fail('Add at least one variable.');
  if (!p.A.length) fail('Add at least one constraint.');
  p.c.forEach((v, j) => finite(v, `Objective coefficient ${j + 1}`));
  p.A.forEach((r, i) => { r.forEach(v => finite(v, `Constraint ${i + 1}`)); finite(p.b[i], `Right-hand side ${i + 1}`); });
  const r = solveLinear({ c: p.c, maximize: p.maximize, A: p.A, ops: p.ops, b: p.b, int: p.int });
  const lhs = p.A.map(row => sum(row.map((a, j) => a * (r.x[j] ?? 0))));
  const slack = p.A.map((_, i) => tidy(p.ops[i] === '>=' ? lhs[i] - p.b[i] : p.ops[i] === '<=' ? p.b[i] - lhs[i] : 0));
  // shadow price: how much the best value moves per unit more on each right-hand side (continuous models only)
  const shadow = p.A.map((_, i) => {
    if (r.status !== 'optimal' || p.int?.some(Boolean)) return null;
    const d = Math.max(1e-4, Math.abs(p.b[i]) * 1e-6);
    const b2 = p.b.slice(); b2[i] += d;
    const r2 = solveLinear({ c: p.c, maximize: p.maximize, A: p.A, ops: p.ops, b: b2 });
    return r2.status === 'optimal' ? tidy(Math.round(((r2.value - r.value) / d) * 1e6) / 1e6) : null;
  });
  return { status: r.status, x: r.x, value: r.value, slack, shadow, message: r.message };
}

// ── Transportation (MeeRoute) ───────────────────────────────────────────

export type StartMethod = 'northwest' | 'leastCost' | 'vogel';
export interface TransportOutput {
  balanced: boolean; dummy: 'none' | 'source' | 'destination';
  start: { method: StartMethod; plan: number[][]; cost: number };
  plan: number[][]; cost: number;
  supply: number[]; demand: number[]; costs: number[][];
}

function balance(costs: number[][], supply: number[], demand: number[]) {
  const S = sum(supply), D = sum(demand);
  if (Math.abs(S - D) < 1e-9) return { costs, supply, demand, dummy: 'none' as const };
  if (S > D) return { costs: costs.map(r => [...r, 0]), supply, demand: [...demand, S - D], dummy: 'destination' as const };
  return { costs: [...costs, demand.map(() => 0)], supply: [...supply, D - S], demand, dummy: 'source' as const };
}

function startPlan(costs: number[][], supply: number[], demand: number[], method: StartMethod): number[][] {
  const m = supply.length, n = demand.length;
  const s = supply.slice(), d = demand.slice();
  const plan = supply.map(() => demand.map(() => 0));
  const rowOn = new Array(m).fill(true), colOn = new Array(n).fill(true);
  const ship = (i: number, j: number) => {
    const q = Math.min(s[i], d[j]);
    plan[i][j] += q; s[i] -= q; d[j] -= q;
    if (s[i] <= 1e-12 && rowOn.filter(Boolean).length > 1) rowOn[i] = false;
    else if (d[j] <= 1e-12) colOn[j] = false;
    else if (s[i] <= 1e-12) rowOn[i] = false;
  };
  if (method === 'northwest') {
    let i = 0, j = 0;
    while (i < m && j < n) {
      const q = Math.min(s[i], d[j]);
      plan[i][j] = q; s[i] -= q; d[j] -= q;
      if (s[i] <= 1e-12 && i < m - 1) i++; else j++;
    }
    return plan;
  }
  for (let guard = 0; guard < (m + n) * 2 && rowOn.some(Boolean) && colOn.some(Boolean); guard++) {
    let bi = -1, bj = -1;
    if (method === 'leastCost') {
      let best = Infinity;
      for (let i = 0; i < m; i++) if (rowOn[i]) for (let j = 0; j < n; j++) if (colOn[j] && costs[i][j] < best) { best = costs[i][j]; bi = i; bj = j; }
    } else {
      // Vogel: the row or column with the biggest gap between its two cheapest open cells
      const pen = (vals: number[]) => { const s2 = [...vals].sort((a, b) => a - b); return s2.length > 1 ? s2[1] - s2[0] : s2[0] ?? -Infinity; };
      let best = -Infinity, line: { row: boolean; k: number } | null = null;
      for (let i = 0; i < m; i++) if (rowOn[i]) { const p = pen(costs[i].filter((_, j) => colOn[j])); if (p > best) { best = p; line = { row: true, k: i }; } }
      for (let j = 0; j < n; j++) if (colOn[j]) { const p = pen(costs.map(r => r[j]).filter((_, i) => rowOn[i])); if (p > best) { best = p; line = { row: false, k: j }; } }
      if (!line) break;
      let low = Infinity;
      if (line.row) { bi = line.k; for (let j = 0; j < n; j++) if (colOn[j] && costs[bi][j] < low) { low = costs[bi][j]; bj = j; } }
      else { bj = line.k; for (let i = 0; i < m; i++) if (rowOn[i] && costs[i][bj] < low) { low = costs[i][bj]; bi = i; } }
    }
    if (bi < 0 || bj < 0) break;
    ship(bi, bj);
  }
  return plan;
}

const planCost = (plan: number[][], costs: number[][]) => sum(plan.map((r, i) => sum(r.map((q, j) => q * costs[i][j]))));

export function transportation(costs0: number[][], supply0: number[], demand0: number[], method: StartMethod = 'vogel', maximize = false): TransportOutput {
  if (!supply0.length || !demand0.length) fail('Add at least one source and one destination.');
  supply0.forEach((x, i) => { if (!(x >= 0)) fail(`Supply ${i + 1} must be 0 or more.`); });
  demand0.forEach((x, j) => { if (!(x >= 0)) fail(`Demand ${j + 1} must be 0 or more.`); });
  costs0.forEach((r, i) => r.forEach((c, j) => finite(c, `Cost in row ${i + 1}, column ${j + 1}`)));
  const { costs, supply, demand, dummy } = balance(costs0, supply0, demand0);
  const m = supply.length, n = demand.length;
  // a profit table is solved as a cost table with the signs turned round
  const work = maximize ? costs.map(r => r.map(c => -c)) : costs;
  const start = startPlan(work, supply, demand, method);
  const A: number[][] = [], ops: Op[] = [], b: number[] = [];
  for (let i = 0; i < m; i++) { const row = new Array(m * n).fill(0); for (let j = 0; j < n; j++) row[i * n + j] = 1; A.push(row); ops.push('='); b.push(supply[i]); }
  for (let j = 0; j < n - 1; j++) { const row = new Array(m * n).fill(0); for (let i = 0; i < m; i++) row[i * n + j] = 1; A.push(row); ops.push('='); b.push(demand[j]); }
  const r = solveLinear({ c: work.flat(), maximize: false, A, ops, b });
  if (r.status !== 'optimal') fail('No shipping plan meets every supply and demand.');
  const plan = supply.map((_, i) => demand.map((_, j) => tidy(r.x[i * n + j])));
  return { balanced: dummy === 'none', dummy, start: { method, plan: start, cost: tidy(planCost(start, costs)) }, plan, cost: tidy(planCost(plan, costs)), supply, demand, costs };
}

// ── Assignment (MeeMatch) ───────────────────────────────────────────────

/** Hungarian method (Kuhn–Munkres with potentials). Returns, for each row, the column it gets (-1 for a dummy). */
export function assignment(cost0: number[][], maximize = false): { pick: number[]; total: number; size: number } {
  const rows = cost0.length, cols = Math.max(0, ...cost0.map(r => r.length));
  if (!rows || !cols) fail('Add at least one row and one column.');
  cost0.forEach((r, i) => r.forEach((c, j) => finite(c, `Cell in row ${i + 1}, column ${j + 1}`)));
  const n = Math.max(rows, cols);
  const big = Math.max(0, ...cost0.flat().map(Math.abs));
  const a = Array.from({ length: n }, (_, i) => Array.from({ length: n }, (_, j) => {
    const v = cost0[i]?.[j];
    if (v === undefined) return 0;
    return maximize ? big - v : v;
  }));
  const INF = Infinity;
  const u = new Array(n + 1).fill(0), v = new Array(n + 1).fill(0), p = new Array(n + 1).fill(0), way = new Array(n + 1).fill(0);
  for (let i = 1; i <= n; i++) {
    p[0] = i;
    let j0 = 0;
    const minv = new Array(n + 1).fill(INF), used = new Array(n + 1).fill(false);
    do {
      used[j0] = true;
      const i0 = p[j0];
      let delta = INF, j1 = 0;
      for (let j = 1; j <= n; j++) if (!used[j]) {
        const cur = a[i0 - 1][j - 1] - u[i0] - v[j];
        if (cur < minv[j]) { minv[j] = cur; way[j] = j0; }
        if (minv[j] < delta) { delta = minv[j]; j1 = j; }
      }
      for (let j = 0; j <= n; j++) { if (used[j]) { u[p[j]] += delta; v[j] -= delta; } else minv[j] -= delta; }
      j0 = j1;
    } while (p[j0] !== 0);
    do { const j1 = way[j0]; p[j0] = p[j1]; j0 = j1; } while (j0);
  }
  const pick = new Array(rows).fill(-1);
  for (let j = 1; j <= n; j++) if (p[j] && p[j] - 1 < rows && j - 1 < cols) pick[p[j] - 1] = j - 1;
  const total = tidy(sum(pick.map((j, i) => (j >= 0 ? cost0[i][j] : 0))));
  return { pick, total, size: n };
}

// ── Waiting lines (MeeQueue) ────────────────────────────────────────────

export type QueueModel = 'MM1' | 'MMs' | 'MD1' | 'MG1' | 'MM1K' | 'MM1N';
export interface QueueInput { model: QueueModel; lambda: number; mu: number; servers?: number; sigma?: number; capacity?: number; population?: number; serverCost?: number; waitCost?: number; costOnQueue?: boolean }
export interface QueueOutput { rho: number; P0: number; L: number; Lq: number; W: number; Wq: number; Pwait: number; lambdaEff: number; probs: number[]; cost?: { servers: number; waiting: number; total: number } }

const fact = (n: number) => { let f = 1; for (let i = 2; i <= n; i++) f *= i; return f; };

export function queue(q: QueueInput): QueueOutput {
  const lambda = positive(q.lambda, 'The arrival rate'), mu = positive(q.mu, 'The service rate');
  const s = q.model === 'MMs' ? Math.round(positive(q.servers ?? 1, 'The number of servers')) : 1;
  let rho: number, P0: number, L: number, Lq: number, W: number, Wq: number, Pwait: number, lambdaEff = lambda;
  let pn: (n: number) => number;
  const steady = (r: number) => { if (r >= 1) fail(`Arrivals (${lambda}) come at least as fast as ${s > 1 ? `${s} servers` : 'the server'} can serve (${tidy(s * mu)}), so the line grows without end. Add servers or speed up service.`); };
  switch (q.model) {
    case 'MM1': {
      rho = lambda / mu; steady(rho);
      P0 = 1 - rho; L = lambda / (mu - lambda); Lq = (lambda * lambda) / (mu * (mu - lambda)); W = 1 / (mu - lambda); Wq = lambda / (mu * (mu - lambda)); Pwait = rho;
      pn = n => P0 * rho ** n;
      break;
    }
    case 'MMs': {
      rho = lambda / (s * mu); steady(rho);
      const a = lambda / mu;
      let acc = 0;
      for (let n = 0; n < s; n++) acc += a ** n / fact(n);
      P0 = 1 / (acc + (a ** s / fact(s)) * (1 / (1 - rho)));
      Lq = (P0 * a ** s * rho) / (fact(s) * (1 - rho) ** 2);
      L = Lq + a; Wq = Lq / lambda; W = Wq + 1 / mu;
      Pwait = (a ** s / fact(s)) * (1 / (1 - rho)) * P0;
      pn = n => (n <= s ? (a ** n / fact(n)) * P0 : (a ** n / (fact(s) * s ** (n - s))) * P0);
      break;
    }
    case 'MD1': case 'MG1': {
      rho = lambda / mu; steady(rho);
      const sigma = q.model === 'MD1' ? 0 : finite(q.sigma ?? 0, 'The service time spread');
      Lq = (lambda * lambda * sigma * sigma + rho * rho) / (2 * (1 - rho));
      L = Lq + rho; Wq = Lq / lambda; W = Wq + 1 / mu; P0 = 1 - rho; Pwait = rho;
      pn = n => (n === 0 ? P0 : NaN);
      break;
    }
    case 'MM1K': {
      const K = Math.round(positive(q.capacity ?? 1, 'The most people allowed in the system'));
      rho = lambda / mu;
      if (Math.abs(rho - 1) < 1e-12) { P0 = 1 / (K + 1); L = K / 2; }
      else { P0 = (1 - rho) / (1 - rho ** (K + 1)); L = rho / (1 - rho) - ((K + 1) * rho ** (K + 1)) / (1 - rho ** (K + 1)); }
      const PK = P0 * rho ** K;
      lambdaEff = lambda * (1 - PK);
      Lq = L - (1 - P0); W = L / lambdaEff; Wq = Lq / lambdaEff; Pwait = 1 - P0;
      pn = n => (n <= K ? P0 * rho ** n : 0);
      break;
    }
    case 'MM1N': {
      const N = Math.round(positive(q.population ?? 1, 'The population size'));
      rho = lambda / mu;
      let acc = 0;
      for (let n = 0; n <= N; n++) acc += (fact(N) / fact(N - n)) * rho ** n;
      P0 = 1 / acc;
      Lq = N - ((lambda + mu) / lambda) * (1 - P0);
      L = Lq + (1 - P0);
      lambdaEff = lambda * (N - L);
      Wq = Lq / lambdaEff; W = Wq + 1 / mu; Pwait = 1 - P0;
      pn = n => (n <= N ? (fact(N) / fact(N - n)) * rho ** n * P0 : 0);
      break;
    }
    default: return fail('Pick a queue model.');
  }
  const probs = Array.from({ length: 11 }, (_, n) => pn(n)).filter(Number.isFinite);
  const out: QueueOutput = { rho: tidy(rho), P0: tidy(P0), L: tidy(L), Lq: tidy(Lq), W: tidy(W), Wq: tidy(Wq), Pwait: tidy(Pwait), lambdaEff: tidy(lambdaEff), probs: probs.map(tidy) };
  if ((q.serverCost ?? 0) > 0 || (q.waitCost ?? 0) > 0) {
    const servers = s * (q.serverCost ?? 0), waiting = (q.costOnQueue ? Lq : L) * (q.waitCost ?? 0);
    out.cost = { servers: tidy(servers), waiting: tidy(waiting), total: tidy(servers + waiting) };
  }
  return out;
}

// ── Inventory (MeeStock) ────────────────────────────────────────────────

export interface EoqOutput { Q: number; orders: number; cycleDays: number; orderingCost: number; holdingCost: number; total: number; maxInventory: number; reorderPoint: number }

/** Economic order quantity; with a production rate it becomes the production order quantity. */
export function eoq(p: { demand: number; orderCost: number; holdCost: number; productionRate?: number; days?: number; leadDays?: number }): EoqOutput {
  const D = positive(p.demand, 'Annual demand'), S = positive(p.orderCost, 'The cost per order'), H = positive(p.holdCost, 'The holding cost');
  const days = p.days && p.days > 0 ? p.days : 365;
  let factor = 1;
  if (p.productionRate) {
    const daily = D / days;
    if (!(p.productionRate > daily)) fail(`The daily production rate must be more than daily demand (${tidy(daily)}).`);
    factor = 1 - daily / p.productionRate;
  }
  const Q = Math.sqrt((2 * D * S) / (H * factor));
  const maxInv = Q * factor;
  const orderingCost = (D / Q) * S, holdingCost = (maxInv / 2) * H;
  return { Q: tidy(Q), orders: tidy(D / Q), cycleDays: tidy((Q / D) * days), orderingCost: tidy(orderingCost), holdingCost: tidy(holdingCost), total: tidy(orderingCost + holdingCost), maxInventory: tidy(maxInv), reorderPoint: tidy((D / days) * (p.leadDays ?? 0)) };
}

export interface DiscountTier { minQty: number; price: number }
export interface DiscountRow { minQty: number; price: number; eoq: number; orderQty: number; feasible: boolean; purchase: number; ordering: number; holding: number; total: number }

/** Quantity discounts: the order size with the lowest total cost, purchase price included. Holding cost is a rate × price when `holdRate` is given. */
export function quantityDiscount(p: { demand: number; orderCost: number; tiers: DiscountTier[]; holdRate?: number; holdCost?: number }): { rows: DiscountRow[]; best: DiscountRow } {
  const D = positive(p.demand, 'Annual demand'), S = positive(p.orderCost, 'The cost per order');
  if (!p.tiers.length) fail('Add at least one price break.');
  const tiers = [...p.tiers].sort((a, b) => a.minQty - b.minQty);
  const rows = tiers.map((t, k) => {
    const H = p.holdRate ? p.holdRate * t.price : positive(p.holdCost ?? NaN, 'The holding cost');
    const q = Math.sqrt((2 * D * S) / H);
    const next = tiers[k + 1]?.minQty ?? Infinity;
    const orderQty = Math.max(q, t.minQty);
    const feasible = orderQty < next;
    const ordering = (D / orderQty) * S, holding = (orderQty / 2) * H, purchase = D * t.price;
    return { minQty: t.minQty, price: t.price, eoq: tidy(q), orderQty: tidy(orderQty), feasible, purchase: tidy(purchase), ordering: tidy(ordering), holding: tidy(holding), total: tidy(purchase + ordering + holding) };
  });
  const ok = rows.filter(r => r.feasible);
  const best = ok.reduce((a, b) => (b.total < a.total ? b : a), ok[0]);
  return { rows, best };
}

/** Reorder point with safety stock for a chosen service level (chance of not running out during the lead time). */
export function reorderPoint(p: { dailyDemand: number; demandSd: number; leadDays: number; serviceLevel: number }): { z: number; safetyStock: number; reorderPoint: number; leadDemand: number; leadSd: number } {
  const d = finite(p.dailyDemand, 'Daily demand'), sd = finite(p.demandSd, 'The spread of daily demand'), L = positive(p.leadDays, 'Lead time');
  const sl = p.serviceLevel > 1 ? p.serviceLevel / 100 : p.serviceLevel;
  if (!(sl > 0 && sl < 1)) fail('The service level must be between 0% and 100%.');
  const z = normInv(sl), leadSd = sd * Math.sqrt(L), ss = z * leadSd;
  return { z: tidy(Math.round(z * 1e4) / 1e4), safetyStock: tidy(ss), reorderPoint: tidy(d * L + ss), leadDemand: tidy(d * L), leadSd: tidy(leadSd) };
}

// ── Project management (MeePath) ────────────────────────────────────────

export interface Activity { id: string; preds: string[]; a?: number; m: number; b?: number }
export interface ActivityResult { id: string; time: number; variance: number; ES: number; EF: number; LS: number; LF: number; slack: number; critical: boolean }
export interface ProjectOutput { activities: ActivityResult[]; duration: number; criticalPath: string[]; variance: number; sd: number; chance?: { by: number; p: number } }

export function project(acts: Activity[], finishBy?: number): ProjectOutput {
  if (!acts.length) fail('Add at least one activity.');
  const ids = new Map<string, number>();
  acts.forEach((a, i) => {
    const k = a.id.trim().toLowerCase();
    if (!k) fail(`Activity ${i + 1} needs a name.`);
    if (ids.has(k)) fail(`Activity "${a.id}" is listed twice.`);
    ids.set(k, i);
  });
  const time = acts.map(a => (a.a !== undefined && a.b !== undefined ? (a.a + 4 * a.m + a.b) / 6 : a.m));
  const vari = acts.map(a => (a.a !== undefined && a.b !== undefined ? ((a.b - a.a) / 6) ** 2 : 0));
  acts.forEach((a, i) => {
    if (!(time[i] >= 0)) fail(`Activity "${a.id}" needs a time of 0 or more.`);
    if (a.a !== undefined && a.b !== undefined && !(a.a <= a.m && a.m <= a.b)) fail(`For "${a.id}" the times must run optimistic ≤ most likely ≤ pessimistic.`);
  });
  const preds = acts.map(a => a.preds.map(p => { const k = ids.get(p.trim().toLowerCase()); return k === undefined ? fail(`"${a.id}" comes after "${p}", which is not in the list.`) : k; }));
  // topological order (Kahn), so loops are caught
  const indeg = preds.map(p => p.length), order: number[] = [];
  const succ: number[][] = acts.map(() => []);
  preds.forEach((ps, i) => ps.forEach(p => succ[p].push(i)));
  const ready = indeg.map((d, i) => (d === 0 ? i : -1)).filter(i => i >= 0);
  while (ready.length) { const i = ready.shift()!; order.push(i); for (const s of succ[i]) if (--indeg[s] === 0) ready.push(s); }
  if (order.length < acts.length) fail('The activities go round in a loop. Check the predecessors.');
  const ES = new Array(acts.length).fill(0), EF = new Array(acts.length).fill(0);
  for (const i of order) { ES[i] = Math.max(0, ...preds[i].map(p => EF[p])); EF[i] = ES[i] + time[i]; }
  const duration = Math.max(...EF);
  const LF = new Array(acts.length).fill(duration), LS = new Array(acts.length).fill(0);
  for (const i of [...order].reverse()) { LF[i] = succ[i].length ? Math.min(...succ[i].map(s => LS[s])) : duration; LS[i] = LF[i] - time[i]; }
  const res = acts.map((a, i) => ({ id: a.id, time: tidy(time[i]), variance: tidy(vari[i]), ES: tidy(ES[i]), EF: tidy(EF[i]), LS: tidy(LS[i]), LF: tidy(LF[i]), slack: tidy(LS[i] - ES[i]), critical: Math.abs(LS[i] - ES[i]) < 1e-9 }));
  // the critical path with the most variance (the riskiest one when several tie)
  let bestPath: number[] = [], bestVar = -1;
  const walk = (i: number, path: number[], v: number) => {
    const next = succ[i].filter(s => res[s].critical && Math.abs(ES[s] - EF[i]) < 1e-9);
    if (!next.length) { if (Math.abs(EF[i] - duration) < 1e-9 && v > bestVar) { bestVar = v; bestPath = path; } return; }
    for (const s of next) walk(s, [...path, s], v + vari[s]);
  };
  for (const i of order) if (res[i].critical && ES[i] === 0) walk(i, [i], vari[i]);
  const variance = Math.max(0, bestVar);
  const sd = Math.sqrt(variance);
  const out: ProjectOutput = { activities: res, duration: tidy(duration), criticalPath: bestPath.map(i => acts[i].id), variance: tidy(variance), sd: tidy(sd) };
  if (finishBy !== undefined && Number.isFinite(finishBy)) out.chance = { by: finishBy, p: sd > 0 ? tidy(normCdf((finishBy - duration) / sd)) : finishBy >= duration ? 1 : 0 };
  return out;
}

// ── Decision analysis (MeeDecide) ───────────────────────────────────────

export interface DecisionOutput {
  rows: { name: string; best: number; worst: number; hurwicz: number; average: number; maxRegret: number; emv: number | null }[];
  choice: { maximax: string; maximin: string; hurwicz: string; equal: string; regret: string; emv: string | null };
  regret: number[][]; evwpi: number | null; evpi: number | null;
}

/** Decision table: rows are choices, columns are states of nature. With `costs`, smaller is better. */
export function decisionTable(names: string[], payoff: number[][], probs: number[] | null, alpha = 0.5, costs = false): DecisionOutput {
  if (!payoff.length || !payoff[0]?.length) fail('Add at least one choice and one outcome.');
  payoff.forEach((r, i) => r.forEach((v, j) => finite(v, `Payoff for "${names[i]}" in column ${j + 1}`)));
  if (!(alpha >= 0 && alpha <= 1)) fail('The Hurwicz weight must be between 0 and 1.');
  const k = payoff[0].length;
  let p = probs && probs.some(x => x) ? probs : null;
  if (p) {
    if (p.some(x => !(x >= 0))) fail('Probabilities must be 0 or more.');
    const t = sum(p);
    if (Math.abs(t - 1) > 1e-6) {
      if (Math.abs(t - 100) < 1e-6) p = p.map(x => x / 100);
      else fail(`The probabilities add up to ${tidy(t)}, not 1.`);
    }
  }
  const better = (a: number, b: number) => (costs ? a < b : a > b);
  const bestOf = (xs: number[]) => xs.reduce((a, b) => (better(b, a) ? b : a));
  const worstOf = (xs: number[]) => xs.reduce((a, b) => (better(a, b) ? b : a));
  const colBest = Array.from({ length: k }, (_, j) => bestOf(payoff.map(r => r[j])));
  const regret = payoff.map(r => r.map((v, j) => Math.abs(colBest[j] - v)));
  const rows = payoff.map((r, i) => {
    const best = bestOf(r), worst = worstOf(r);
    return { name: names[i], best, worst, hurwicz: tidy(alpha * best + (1 - alpha) * worst), average: tidy(sum(r) / k), maxRegret: tidy(Math.max(...regret[i])), emv: p ? tidy(sum(r.map((v, j) => v * p![j]))) : null };
  });
  const argBy = (f: (r: typeof rows[number]) => number, wantBig: boolean) => rows.reduce((a, b) => ((wantBig ? f(b) > f(a) : f(b) < f(a)) ? b : a)).name;
  const big = !costs;
  const choice = {
    maximax: argBy(r => r.best, big), maximin: argBy(r => r.worst, big), hurwicz: argBy(r => r.hurwicz, big), equal: argBy(r => r.average, big),
    regret: argBy(r => r.maxRegret, false), emv: p ? argBy(r => r.emv!, big) : null,
  };
  let evwpi: number | null = null, evpi: number | null = null;
  if (p) {
    evwpi = tidy(sum(colBest.map((v, j) => v * p![j])));
    const bestEmv = (costs ? Math.min : Math.max)(...rows.map(r => r.emv!));
    evpi = tidy(Math.abs(evwpi - bestEmv));
  }
  return { rows, choice, regret: regret.map(r => r.map(tidy)), evwpi, evpi };
}

// ── Markov analysis (MeeChain) ──────────────────────────────────────────

export interface MarkovOutput { steps: number[][]; steady: number[] | null; absorbing: number[]; absorb?: { transient: number[]; N: number[][]; B: number[][]; stepsToAbsorb: number[] } }

export function markov(P: number[][], start: number[], n: number): MarkovOutput {
  const k = P.length;
  if (!k) fail('Add at least one state.');
  P.forEach((r, i) => {
    if (r.length !== k) fail('The transition table must be square: one row and one column per state.');
    r.forEach(v => { if (!(v >= 0 && v <= 1)) fail(`Row ${i + 1} has a probability outside 0 to 1.`); });
    if (Math.abs(sum(r) - 1) > 1e-6) fail(`Row ${i + 1} adds up to ${tidy(sum(r))}; each row must add up to 1.`);
  });
  let v = start.length === k ? start.slice() : new Array(k).fill(0).map((_, i) => (i === 0 ? 1 : 0));
  const tot = sum(v);
  if (tot > 0 && Math.abs(tot - 1) > 1e-6) v = v.map(x => x / tot);
  const steps = [v.map(tidy)];
  const N = Math.min(Math.max(0, Math.round(n)), 500);
  for (let s = 0; s < N; s++) { v = P[0].map((_, j) => sum(v.map((x, i) => x * P[i][j]))); steps.push(v.map(tidy)); }
  const absorbing = P.map((r, i) => (Math.abs(r[i] - 1) < 1e-12 ? i : -1)).filter(i => i >= 0);
  let steady: number[] | null = null;
  if (!absorbing.length) {
    // π(P − I) = 0 with Σπ = 1: replace the last equation with the sum
    const A = Array.from({ length: k }, (_, j) => Array.from({ length: k }, (_, i) => P[i][j] - (i === j ? 1 : 0)));
    A[k - 1] = new Array(k).fill(1);
    const b = new Array(k).fill(0); b[k - 1] = 1;
    const x = solveSystem(A, b);
    steady = x ? x.map(tidy) : null;
  }
  const out: MarkovOutput = { steps, steady, absorbing };
  if (absorbing.length && absorbing.length < k) {
    const transient = [...Array(k).keys()].filter(i => !absorbing.includes(i));
    const Q = transient.map(i => transient.map(j => (i === j ? 1 : 0) - P[i][j]));
    const Nm = invert(Q);
    if (Nm) {
      const B = Nm.map(row => absorbing.map(a => sum(transient.map((t, c) => row[c] * P[t][a]))));
      out.absorb = { transient, N: Nm.map(r => r.map(tidy)), B: B.map(r => r.map(tidy)), stepsToAbsorb: Nm.map(r => tidy(sum(r))) };
    }
  }
  return out;
}

// ── Game theory (MeeDuel) ───────────────────────────────────────────────

export interface GameOutput { saddle: { row: number; col: number } | null; value: number; rowMix: number[]; colMix: number[]; lowerValue: number; upperValue: number }

/** Two-player zero-sum game; payoffs are what the row player wins. */
export function zeroSumGame(A: number[][]): GameOutput {
  const m = A.length, n = A[0]?.length ?? 0;
  if (!m || !n) fail('Add at least one strategy for each player.');
  A.forEach((r, i) => { if (r.length !== n) fail('Every row needs the same number of columns.'); r.forEach((v, j) => finite(v, `Payoff in row ${i + 1}, column ${j + 1}`)); });
  const rowMin = A.map(r => Math.min(...r)), colMax = A[0].map((_, j) => Math.max(...A.map(r => r[j])));
  const lower = Math.max(...rowMin), upper = Math.min(...colMax);
  if (Math.abs(lower - upper) < 1e-12) {
    const row = rowMin.indexOf(lower), col = colMax.indexOf(upper);
    return { saddle: { row, col }, value: lower, rowMix: A.map((_, i) => (i === row ? 1 : 0)), colMix: A[0].map((_, j) => (j === col ? 1 : 0)), lowerValue: lower, upperValue: upper };
  }
  // shift so every payoff is positive, then: row player minimises Σx with Aᵀx ≥ 1
  const k = 1 - Math.min(...A.flat());
  const B = A.map(r => r.map(v => v + k));
  const rowLp = solveLinear({ c: new Array(m).fill(1), maximize: false, A: B[0].map((_, j) => B.map(r => r[j])), ops: new Array(n).fill('>=' as Op), b: new Array(n).fill(1) });
  const colLp = solveLinear({ c: new Array(n).fill(1), maximize: true, A: B, ops: new Array(m).fill('<=' as Op), b: new Array(m).fill(1) });
  if (rowLp.status !== 'optimal' || colLp.status !== 'optimal') fail('Could not solve this game.');
  const v = 1 / sum(rowLp.x);
  return { saddle: null, value: tidy(v - k), rowMix: rowLp.x.map(x => tidy(x * v)), colMix: colLp.x.map(x => tidy(x / sum(colLp.x))), lowerValue: lower, upperValue: upper };
}

// ── Networks (MeeNet) ───────────────────────────────────────────────────

export interface Edge { from: string; to: string; w: number }

function nodesOf(edges: Edge[]): string[] {
  const s = new Set<string>();
  edges.forEach(e => { s.add(e.from); s.add(e.to); });
  return [...s];
}

export function shortestPath(edges: Edge[], source: string, target: string | undefined, directed = false): { dist: Record<string, number>; path: string[]; length: number | null; table: { node: string; dist: number; via: string }[] } {
  if (!edges.length) fail('Add at least one link.');
  edges.forEach(e => { if (!(e.w >= 0)) fail(`The distance from ${e.from} to ${e.to} must be 0 or more.`); });
  const nodes = nodesOf(edges);
  if (!nodes.includes(source)) fail(`"${source}" is not in the network.`);
  if (target && !nodes.includes(target)) fail(`"${target}" is not in the network.`);
  const adj = new Map<string, { to: string; w: number }[]>(nodes.map(n => [n, []]));
  edges.forEach(e => { adj.get(e.from)!.push({ to: e.to, w: e.w }); if (!directed) adj.get(e.to)!.push({ to: e.from, w: e.w }); });
  const dist: Record<string, number> = Object.fromEntries(nodes.map(n => [n, Infinity]));
  const prev: Record<string, string> = {};
  dist[source] = 0;
  const done = new Set<string>();
  while (done.size < nodes.length) {
    let u = '', best = Infinity;
    for (const n of nodes) if (!done.has(n) && dist[n] < best) { best = dist[n]; u = n; }
    if (!u) break;
    done.add(u);
    for (const { to, w } of adj.get(u)!) if (dist[u] + w < dist[to]) { dist[to] = dist[u] + w; prev[to] = u; }
  }
  const path: string[] = [];
  if (target && Number.isFinite(dist[target])) { for (let at: string | undefined = target; at; at = prev[at]) path.unshift(at); }
  const table = nodes.map(n => ({ node: n, dist: tidy(dist[n]), via: prev[n] ?? '' }));
  return { dist, path, length: target && Number.isFinite(dist[target]) ? tidy(dist[target]) : null, table };
}

export function spanningTree(edges: Edge[]): { edges: Edge[]; total: number; connected: boolean } {
  if (!edges.length) fail('Add at least one link.');
  const nodes = nodesOf(edges);
  const parent = new Map(nodes.map(n => [n, n]));
  const find = (x: string): string => { let r = x; while (parent.get(r) !== r) r = parent.get(r)!; parent.set(x, r); return r; };
  const out: Edge[] = [];
  for (const e of [...edges].sort((a, b) => a.w - b.w)) {
    const a = find(e.from), b = find(e.to);
    if (a !== b) { parent.set(a, b); out.push(e); }
  }
  return { edges: out, total: tidy(sum(out.map(e => e.w))), connected: out.length === nodes.length - 1 };
}

export function maxFlow(edges: Edge[], source: string, sink: string): { value: number; flows: (Edge & { flow: number })[]; cut: string[] } {
  if (!edges.length) fail('Add at least one link.');
  const nodes = nodesOf(edges);
  if (!nodes.includes(source)) fail(`"${source}" is not in the network.`);
  if (!nodes.includes(sink)) fail(`"${sink}" is not in the network.`);
  if (source === sink) fail('The start and the end must be different.');
  edges.forEach(e => { if (!(e.w >= 0)) fail(`The capacity from ${e.from} to ${e.to} must be 0 or more.`); });
  const idx = new Map(nodes.map((n, i) => [n, i]));
  const N = nodes.length;
  const cap = Array.from({ length: N }, () => new Array(N).fill(0));
  edges.forEach(e => { cap[idx.get(e.from)!][idx.get(e.to)!] += e.w; });
  const flow = Array.from({ length: N }, () => new Array(N).fill(0));
  const s = idx.get(source)!, t = idx.get(sink)!;
  let value = 0;
  for (;;) {
    const prev = new Array(N).fill(-1); prev[s] = s;
    const q = [s];
    while (q.length && prev[t] < 0) { const u = q.shift()!; for (let v = 0; v < N; v++) if (prev[v] < 0 && cap[u][v] - flow[u][v] > 1e-12) { prev[v] = u; q.push(v); } }
    if (prev[t] < 0) break;
    let f = Infinity;
    for (let v = t; v !== s; v = prev[v]) f = Math.min(f, cap[prev[v]][v] - flow[prev[v]][v]);
    for (let v = t; v !== s; v = prev[v]) { flow[prev[v]][v] += f; flow[v][prev[v]] -= f; }
    value += f;
  }
  // nodes still reachable from the source form one side of the minimum cut
  const seen = new Set([s]); const q = [s];
  while (q.length) { const u = q.shift()!; for (let v = 0; v < N; v++) if (!seen.has(v) && cap[u][v] - flow[u][v] > 1e-12) { seen.add(v); q.push(v); } }
  const flows = edges.map(e => ({ ...e, flow: tidy(Math.max(0, Math.min(e.w, flow[idx.get(e.from)!][idx.get(e.to)!]))) }));
  const cut = edges.filter(e => seen.has(idx.get(e.from)!) && !seen.has(idx.get(e.to)!)).map(e => `${e.from} → ${e.to}`);
  return { value: tidy(value), flows, cut };
}

// ── Forecasting (MeeTrend) ──────────────────────────────────────────────

export type ForecastMethod = 'naive' | 'moving' | 'weighted' | 'smoothing' | 'trendSmoothing' | 'trendLine';
export interface ForecastOutput { forecast: (number | null)[]; next: number; error: { mad: number; mse: number; mape: number; bias: number; trackingSignal: number }; slope?: number; intercept?: number }

export function forecastSeries(y: number[], method: ForecastMethod, opts: { n?: number; weights?: number[]; alpha?: number; beta?: number; first?: number } = {}): ForecastOutput {
  if (y.length < 2) fail('Add at least two periods of history.');
  y.forEach((v, i) => finite(v, `Period ${i + 1}`));
  const T = y.length;
  const f: (number | null)[] = new Array(T).fill(null);
  let next = NaN, slope: number | undefined, intercept: number | undefined;
  switch (method) {
    case 'naive': for (let t = 1; t < T; t++) f[t] = y[t - 1]; next = y[T - 1]; break;
    case 'moving': case 'weighted': {
      const w = method === 'weighted' ? (opts.weights ?? []).filter(Number.isFinite) : new Array(Math.max(1, Math.round(opts.n ?? 3))).fill(1);
      if (!w.length) fail('Add the weights, newest period first.');
      if (w.length >= T) fail(`Use fewer than ${T} periods in the average.`);
      const ws = sum(w);
      if (!(ws > 0)) fail('The weights must add up to more than 0.');
      const at = (t: number) => sum(w.map((wk, k) => wk * y[t - 1 - k])) / ws;
      for (let t = w.length; t < T; t++) f[t] = at(t);
      next = at(T);
      break;
    }
    case 'smoothing': {
      const a = opts.alpha ?? 0.3;
      if (!(a > 0 && a <= 1)) fail('The smoothing constant (alpha) must be between 0 and 1.');
      f[0] = opts.first ?? y[0];
      for (let t = 1; t < T; t++) f[t] = f[t - 1]! + a * (y[t - 1] - f[t - 1]!);
      next = f[T - 1]! + a * (y[T - 1] - f[T - 1]!);
      break;
    }
    case 'trendSmoothing': {
      const a = opts.alpha ?? 0.3, b = opts.beta ?? 0.3;
      if (!(a > 0 && a <= 1) || !(b > 0 && b <= 1)) fail('Alpha and beta must be between 0 and 1.');
      let F = opts.first ?? y[0], Tr = 0;
      f[0] = F;
      for (let t = 1; t <= T; t++) {
        const Fn = a * y[t - 1] + (1 - a) * (F + Tr);
        Tr = b * (Fn - F) + (1 - b) * Tr;
        F = Fn;
        if (t < T) f[t] = F + Tr; else next = F + Tr;
      }
      break;
    }
    case 'trendLine': {
      const xs = y.map((_, i) => i + 1), mx = (T + 1) / 2, my = sum(y) / T;
      const sxy = sum(xs.map((x, i) => (x - mx) * (y[i] - my))), sxx = sum(xs.map(x => (x - mx) ** 2));
      slope = sxy / sxx; intercept = my - slope * mx;
      for (let t = 0; t < T; t++) f[t] = intercept + slope * (t + 1);
      next = intercept + slope * (T + 1);
      break;
    }
  }
  const errs = y.map((v, t) => (f[t] === null ? null : v - f[t]!)).filter((e): e is number => e !== null);
  const pct = y.map((v, t) => (f[t] === null || v === 0 ? null : Math.abs((v - f[t]!) / v))).filter((e): e is number => e !== null);
  const mad = errs.length ? sum(errs.map(Math.abs)) / errs.length : NaN;
  const bias = sum(errs);
  return {
    forecast: f.map(x => (x === null ? null : tidy(x))), next: tidy(next),
    error: { mad: tidy(mad), mse: tidy(errs.length ? sum(errs.map(e => e * e)) / errs.length : NaN), mape: tidy(pct.length ? (sum(pct) / pct.length) * 100 : NaN), bias: tidy(bias), trackingSignal: tidy(mad > 0 ? bias / mad : 0) },
    ...(slope !== undefined ? { slope: tidy(slope), intercept: tidy(intercept!) } : {}),
  };
}

// ── Learning curves (MeeLearn) ──────────────────────────────────────────

export function learningCurve(firstUnit: number, rate: number, units: number): { b: number; rows: { unit: number; time: number; total: number; average: number }[] } {
  positive(firstUnit, 'The time for the first unit');
  const r = rate > 1 ? rate / 100 : rate;
  if (!(r > 0 && r <= 1)) fail('The learning rate must be between 0% and 100%.');
  const n = Math.min(Math.max(1, Math.round(units)), 10000);
  const b = Math.log(r) / Math.log(2);
  let total = 0;
  const rows = [];
  for (let u = 1; u <= n; u++) { const t = firstUnit * u ** b; total += t; rows.push({ unit: u, time: tidy(t), total: tidy(total), average: tidy(total / u) }); }
  return { b: tidy(b), rows };
}

// ── Quality control (MeeQuality) ────────────────────────────────────────

// Shewhart constants for subgroup sizes 2 to 25.
const A2 = [0, 0, 1.88, 1.023, 0.729, 0.577, 0.483, 0.419, 0.373, 0.337, 0.308, 0.285, 0.266, 0.249, 0.235, 0.223, 0.212, 0.203, 0.194, 0.187, 0.18, 0.173, 0.167, 0.162, 0.157, 0.153];
const D3 = [0, 0, 0, 0, 0, 0, 0, 0.076, 0.136, 0.184, 0.223, 0.256, 0.283, 0.307, 0.328, 0.347, 0.363, 0.378, 0.391, 0.403, 0.415, 0.425, 0.434, 0.443, 0.451, 0.459];
const D4 = [0, 0, 3.267, 2.574, 2.282, 2.114, 2.004, 1.924, 1.864, 1.816, 1.777, 1.744, 1.717, 1.693, 1.672, 1.653, 1.637, 1.622, 1.608, 1.597, 1.585, 1.575, 1.566, 1.557, 1.548, 1.541];

export interface Limits { center: number; lcl: number; ucl: number; points: number[]; out: number[] }

export function xbarR(samples: number[][]): { xbar: Limits; range: Limits; n: number } {
  const rows = samples.filter(r => r.length);
  if (rows.length < 2) fail('Add at least two samples.');
  const n = rows[0].length;
  if (rows.some(r => r.length !== n)) fail('Every sample needs the same number of measurements.');
  if (n < 2 || n > 25) fail('Each sample needs 2 to 25 measurements.');
  const means = rows.map(r => sum(r) / n), ranges = rows.map(r => Math.max(...r) - Math.min(...r));
  const xbb = sum(means) / means.length, rbar = sum(ranges) / ranges.length;
  const lim = (c: number, l: number, u: number, pts: number[]): Limits => ({ center: tidy(c), lcl: tidy(l), ucl: tidy(u), points: pts.map(tidy), out: pts.map((p, i) => (p > u + 1e-12 || p < l - 1e-12 ? i : -1)).filter(i => i >= 0) });
  return { xbar: lim(xbb, xbb - A2[n] * rbar, xbb + A2[n] * rbar, means), range: lim(rbar, D3[n] * rbar, D4[n] * rbar, ranges), n };
}

export function pChart(defectives: number[], sampleSize: number, z = 3): Limits {
  const n = positive(sampleSize, 'The sample size');
  if (defectives.length < 2) fail('Add at least two samples.');
  defectives.forEach((d, i) => { if (!(d >= 0 && d <= n)) fail(`Sample ${i + 1} must have between 0 and ${n} defectives.`); });
  const ps = defectives.map(d => d / n), pbar = sum(ps) / ps.length, sd = Math.sqrt((pbar * (1 - pbar)) / n);
  const l = Math.max(0, pbar - z * sd), u = pbar + z * sd;
  return { center: tidy(pbar), lcl: tidy(l), ucl: tidy(u), points: ps.map(tidy), out: ps.map((p, i) => (p > u + 1e-12 || p < l - 1e-12 ? i : -1)).filter(i => i >= 0) };
}

export function cChart(counts: number[], z = 3): Limits {
  if (counts.length < 2) fail('Add at least two samples.');
  counts.forEach((c, i) => { if (!(c >= 0)) fail(`Sample ${i + 1} must be 0 or more.`); });
  const cbar = sum(counts) / counts.length, sd = Math.sqrt(cbar);
  const l = Math.max(0, cbar - z * sd), u = cbar + z * sd;
  return { center: tidy(cbar), lcl: tidy(l), ucl: tidy(u), points: counts, out: counts.map((p, i) => (p > u + 1e-12 || p < l - 1e-12 ? i : -1)).filter(i => i >= 0) };
}

// ── Simulation (MeeSim) ─────────────────────────────────────────────────

export function monteCarlo(values: number[], probs: number[], trials: number, seed = 1): { expected: number; average: number; draws: number[]; counts: number[]; ranges: { from: number; to: number }[] } {
  if (!values.length || values.length !== probs.length) fail('Give each outcome a probability.');
  values.forEach((v, i) => finite(v, `Outcome ${i + 1}`));
  let p = probs.slice();
  if (p.some(x => !(x >= 0))) fail('Probabilities must be 0 or more.');
  const t = sum(p);
  if (Math.abs(t - 1) > 1e-6) { if (Math.abs(t - 100) < 1e-6) p = p.map(x => x / 100); else fail(`The probabilities add up to ${tidy(t)}, not 1.`); }
  const n = Math.min(Math.max(1, Math.round(trials)), 100000);
  const cum: number[] = []; let c = 0;
  for (const x of p) { c += x; cum.push(c); }
  const ranges = p.map((_, i) => ({ from: tidy(i ? cum[i - 1] : 0), to: tidy(cum[i]) }));
  const rand = rng(seed);
  const counts = new Array(values.length).fill(0);
  const draws: number[] = [];
  let total = 0;
  for (let k = 0; k < n; k++) {
    const r = rand();
    let i = cum.findIndex(x => r < x);
    if (i < 0) i = values.length - 1;
    counts[i]++; total += values[i];
    if (draws.length < 1000) draws.push(values[i]);
  }
  return { expected: tidy(sum(values.map((v, i) => v * p[i]))), average: tidy(total / n), draws, counts, ranges };
}

// ── Location (MeeSite) ──────────────────────────────────────────────────

export function centreOfGravity(points: { name: string; x: number; y: number; weight: number }[]): { x: number; y: number } {
  if (!points.length) fail('Add at least one location.');
  points.forEach(p => { finite(p.x, `x for ${p.name}`); finite(p.y, `y for ${p.name}`); if (!(p.weight >= 0)) fail(`The volume for ${p.name} must be 0 or more.`); });
  const w = sum(points.map(p => p.weight));
  if (!(w > 0)) fail('At least one location needs a volume above 0.');
  return { x: tidy(sum(points.map(p => p.x * p.weight)) / w), y: tidy(sum(points.map(p => p.y * p.weight)) / w) };
}

export function factorRating(weights: number[], scores: number[][], sites: string[]): { totals: number[]; best: string } {
  if (!weights.length || !sites.length) fail('Add at least one factor and one site.');
  weights.forEach((w, i) => finite(w, `Weight ${i + 1}`));
  const totals = sites.map((_, j) => tidy(sum(weights.map((w, i) => w * finite(scores[i]?.[j] ?? NaN, `Score for factor ${i + 1}, site ${j + 1}`)))));
  return { totals, best: sites[totals.indexOf(Math.max(...totals))] };
}

// ── Reliability (MeeUptime) ─────────────────────────────────────────────

/** Each stage holds one or more parts side by side (parallel); the stages run one after another (series). */
export function reliability(stages: number[][]): { stages: number[]; system: number } {
  if (!stages.length) fail('Add at least one stage.');
  const per = stages.map((parts, i) => {
    if (!parts.length) fail(`Stage ${i + 1} needs at least one part.`);
    const ps = parts.map(r => (r > 1 ? r / 100 : r));
    ps.forEach(r => { if (!(r >= 0 && r <= 1)) fail(`Stage ${i + 1} has a reliability outside 0 to 1.`); });
    return 1 - ps.reduce((a, r) => a * (1 - r), 1);
  });
  return { stages: per.map(tidy), system: tidy(per.reduce((a, r) => a * r, 1)) };
}

// ── Line balancing (MeeLine) ────────────────────────────────────────────

export type BalanceRule = 'longest' | 'mostFollowers' | 'positionalWeight';
export interface Station { tasks: string[]; time: number; idle: number }

export function lineBalance(tasks: { id: string; time: number; preds: string[] }[], cycle: number, rule: BalanceRule = 'longest'): { stations: Station[]; minStations: number; efficiency: number; idle: number; cycle: number } {
  const C = positive(cycle, 'The cycle time');
  if (!tasks.length) fail('Add at least one task.');
  const idx = new Map(tasks.map((t, i) => [t.id.trim().toLowerCase(), i]));
  if (idx.size !== tasks.length) fail('Each task needs its own name.');
  tasks.forEach(t => { if (!(t.time >= 0)) fail(`Task ${t.id} needs a time of 0 or more.`); if (t.time > C) fail(`Task ${t.id} takes ${t.time}, longer than the cycle time ${C}.`); });
  const preds = tasks.map(t => t.preds.map(p => idx.get(p.trim().toLowerCase()) ?? fail(`Task ${t.id} follows "${p}", which is not in the list.`)));
  const succ: number[][] = tasks.map(() => []);
  preds.forEach((ps, i) => ps.forEach(p => succ[p].push(i)));
  const followers = (i: number, seen = new Set<number>()): Set<number> => { for (const s of succ[i]) if (!seen.has(s)) { seen.add(s); followers(s, seen); } return seen; };
  const score = tasks.map((t, i) => {
    const f = followers(i);
    if (f.has(i)) fail('The tasks go round in a loop. Check the predecessors.');
    return rule === 'longest' ? t.time : rule === 'mostFollowers' ? f.size : t.time + sum([...f].map(k => tasks[k].time));
  });
  const done = new Set<number>(), stations: Station[] = [];
  while (done.size < tasks.length) {
    const st: Station = { tasks: [], time: 0, idle: 0 };
    for (;;) {
      const ok = tasks.map((_, i) => i).filter(i => !done.has(i) && preds[i].every(p => done.has(p)) && st.time + tasks[i].time <= C + 1e-9);
      if (!ok.length) break;
      ok.sort((a, b) => score[b] - score[a] || tasks[b].time - tasks[a].time || a - b);
      const pick = ok[0];
      done.add(pick); st.tasks.push(tasks[pick].id); st.time += tasks[pick].time;
    }
    if (!st.tasks.length) fail('The tasks go round in a loop. Check the predecessors.');
    st.time = tidy(st.time); st.idle = tidy(C - st.time);
    stations.push(st);
  }
  const total = sum(tasks.map(t => t.time));
  return { stations, minStations: Math.ceil(total / C - 1e-9), efficiency: tidy(total / (stations.length * C)), idle: tidy(stations.length * C - total), cycle: C };
}

// ── Job sequencing (MeeSequence) ────────────────────────────────────────

export type SeqRule = 'FCFS' | 'SPT' | 'LPT' | 'EDD' | 'CR';
export interface Job { name: string; time: number; due: number }

export function sequenceJobs(jobs: Job[], rule: SeqRule): { order: (Job & { flow: number; late: number })[]; avgFlow: number; utilisation: number; avgJobs: number; avgLate: number; lateJobs: number } {
  if (!jobs.length) fail('Add at least one job.');
  jobs.forEach(j => { if (!(j.time > 0)) fail(`Job ${j.name} needs a time above 0.`); finite(j.due, `The due date for ${j.name}`); });
  const idx = jobs.map((j, i) => ({ j, i }));
  const key: Record<SeqRule, (a: { j: Job; i: number }, b: { j: Job; i: number }) => number> = {
    FCFS: (a, b) => a.i - b.i,
    SPT: (a, b) => a.j.time - b.j.time || a.i - b.i,
    LPT: (a, b) => b.j.time - a.j.time || a.i - b.i,
    EDD: (a, b) => a.j.due - b.j.due || a.i - b.i,
    CR: (a, b) => a.j.due / a.j.time - b.j.due / b.j.time || a.i - b.i,
  };
  idx.sort(key[rule]);
  let t = 0;
  const order = idx.map(({ j }) => { t += j.time; return { ...j, flow: tidy(t), late: tidy(Math.max(0, t - j.due)) }; });
  const flow = sum(order.map(o => o.flow)), work = sum(jobs.map(j => j.time));
  return { order, avgFlow: tidy(flow / jobs.length), utilisation: tidy(work / flow), avgJobs: tidy(flow / work), avgLate: tidy(sum(order.map(o => o.late)) / jobs.length), lateJobs: order.filter(o => o.late > 0).length };
}

/** Johnson's rule for two machines in a fixed order: the sequence with the shortest total time. */
export function johnson(jobs: { name: string; t1: number; t2: number }[]): { order: string[]; makespan: number; timeline: { name: string; s1: number; e1: number; s2: number; e2: number }[] } {
  if (!jobs.length) fail('Add at least one job.');
  jobs.forEach(j => { if (!(j.t1 >= 0 && j.t2 >= 0)) fail(`Job ${j.name} needs times of 0 or more on both machines.`); });
  const front = jobs.filter(j => j.t1 <= j.t2).sort((a, b) => a.t1 - b.t1);
  const back = jobs.filter(j => j.t1 > j.t2).sort((a, b) => b.t2 - a.t2);
  const seq = [...front, ...back];
  let m1 = 0, m2 = 0;
  const timeline = seq.map(j => { const s1 = m1, e1 = s1 + j.t1; m1 = e1; const s2 = Math.max(e1, m2), e2 = s2 + j.t2; m2 = e2; return { name: j.name, s1: tidy(s1), e1: tidy(e1), s2: tidy(s2), e2: tidy(e2) }; });
  return { order: seq.map(j => j.name), makespan: tidy(m2), timeline };
}
