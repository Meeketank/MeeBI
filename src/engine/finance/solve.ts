// Goal Seek and Solver.
//
// Both work on a model through a function that returns the model's outputs for
// a set of input values (the calc engine's what-if evaluation), so nothing in
// the workbook changes until the person keeps the answer.
//
//   goalSeek     one input, one output: secant steps, then a bracket search and
//                bisection when the secant method wanders off.
//   solveLinear  two-phase simplex with branch and bound for whole-number and
//                yes/no (binary) inputs ("Simplex LP").
//   solveSmooth  nonlinear models: penalty method with quasi-Newton (BFGS)
//                steps on numerical gradients, inputs kept inside their bounds
//                ("GRG Nonlinear" in Excel's Solver).

export type Op = '<=' | '>=' | '=';

// ── Goal Seek ───────────────────────────────────────────────────────────

export interface GoalSeekResult { ok: boolean; x: number; y: number; steps: number; message: string }

export function goalSeek(f: (x: number) => number, target: number, start: number, opts: { maxSteps?: number; tol?: number } = {}): GoalSeekResult {
  const maxSteps = opts.maxSteps ?? 200;
  const tol = opts.tol ?? 1e-9 * Math.max(1, Math.abs(target));
  let steps = 0;
  const g = (x: number) => { steps++; const y = f(x); return Number.isFinite(y) ? y - target : NaN; };
  const done = (x: number, gx: number): GoalSeekResult => ({ ok: true, x: tidy(x), y: gx + target, steps, message: 'Found a solution.' });

  let x0 = Number.isFinite(start) ? start : 0;
  let g0 = g(x0);
  if (Math.abs(g0) <= tol) return done(x0, g0);
  // 1. secant
  let x1 = x0 === 0 ? 0.01 : x0 * 1.01, g1 = g(x1);
  for (let i = 0; i < 60 && Number.isFinite(g0) && Number.isFinite(g1); i++) {
    if (Math.abs(g1) <= tol) return done(x1, g1);
    if (g1 === g0) break;
    const x2 = x1 - (g1 * (x1 - x0)) / (g1 - g0);
    if (!Number.isFinite(x2)) break;
    x0 = x1; g0 = g1; x1 = x2; g1 = g(x1);
  }
  // 2. look outwards from the start for a change of sign, then halve the gap
  const s0 = Number.isFinite(start) ? start : 0;
  const gs = g(s0);
  let lo = NaN, hi = NaN, glo = NaN;
  if (Number.isFinite(gs)) {
    let step = Math.max(1e-3, Math.abs(s0) * 0.1);
    for (let i = 0; i < 80 && Number.isNaN(lo); i++, step *= 1.6) {
      for (const x of [s0 + step, s0 - step]) {
        const gx = g(x);
        if (Number.isFinite(gx) && Math.sign(gx) !== Math.sign(gs)) { lo = s0; glo = gs; hi = x; break; }
      }
    }
  }
  if (!Number.isNaN(lo)) {
    for (let i = 0; i < 200 && steps < maxSteps + 400; i++) {
      const mid = (lo + hi) / 2, gm = g(mid);
      if (!Number.isFinite(gm)) break;
      if (Math.abs(gm) <= tol || Math.abs(hi - lo) <= 1e-12 * Math.max(1, Math.abs(mid))) return done(mid, gm);
      if (Math.sign(gm) === Math.sign(glo)) { lo = mid; glo = gm; } else hi = mid;
    }
  }
  return { ok: false, x: start, y: gs + target, steps, message: 'Goal Seek could not find a value that reaches the target. Try a different starting value or check that the formula depends on the input cell.' };
}

/** Drop floating point noise from an answer (0.1 + 0.2 shows as 0.3). */
export const tidy = (x: number) => (Number.isFinite(x) ? parseFloat(x.toPrecision(12)) : x);

// ── Linear programs ─────────────────────────────────────────────────────

export interface LinearProblem {
  /** objective coefficients and constant */
  c: number[];
  c0?: number;
  maximize: boolean;
  A: number[][];
  ops: Op[];
  b: number[];
  /** variables allowed below zero */
  free?: boolean[];
  /** whole-number variables */
  int?: boolean[];
}
export interface SolveResult { status: 'optimal' | 'infeasible' | 'unbounded' | 'stopped'; x: number[]; value: number; message: string }

const EPS = 1e-9;

/** Two-phase simplex for min c·x subject to rows, x ≥ 0. */
function simplex(c: number[], A: number[][], ops: Op[], b: number[]): { status: 'optimal' | 'infeasible' | 'unbounded'; x: number[] } {
  const n = c.length, m = A.length;
  const rows = A.map(r => r.slice()), rhs = b.slice(), op = ops.slice();
  for (let i = 0; i < m; i++) if (rhs[i] < 0) { rows[i] = rows[i].map(v => -v); rhs[i] = -rhs[i]; op[i] = op[i] === '<=' ? '>=' : op[i] === '>=' ? '<=' : '='; }
  const nSlack = op.filter(o => o !== '=').length, nArt = op.filter(o => o !== '<=').length;
  const W = n + nSlack + nArt;
  const T: number[][] = [];
  const basis: number[] = [];
  let si = n, ai = n + nSlack;
  const isArt = (j: number) => j >= n + nSlack;
  for (let i = 0; i < m; i++) {
    const row = new Array(W + 1).fill(0);
    for (let j = 0; j < n; j++) row[j] = rows[i][j] ?? 0;
    row[W] = rhs[i];
    if (op[i] === '<=') { row[si] = 1; basis.push(si++); }
    else if (op[i] === '>=') { row[si++] = -1; row[ai] = 1; basis.push(ai++); }
    else { row[ai] = 1; basis.push(ai++); }
    T.push(row);
  }
  const pivot = (pr: number, pc: number) => {
    const p = T[pr][pc];
    for (let j = 0; j <= W; j++) T[pr][j] /= p;
    for (let i = 0; i < m; i++) if (i !== pr && Math.abs(T[i][pc]) > EPS) { const f = T[i][pc]; for (let j = 0; j <= W; j++) T[i][j] -= f * T[pr][j]; }
    basis[pr] = pc;
  };
  const run = (cost: number[], allowArt: boolean): 'optimal' | 'unbounded' => {
    for (let iter = 0; iter < 5000; iter++) {
      // reduced costs; Bland's rule (lowest index) never cycles
      let enter = -1;
      for (let j = 0; j < W; j++) {
        if (!allowArt && isArt(j)) continue;
        if (basis.includes(j)) continue;
        let d = cost[j] ?? 0;
        for (let i = 0; i < m; i++) d -= (cost[basis[i]] ?? 0) * T[i][j];
        if (d < -1e-10) { enter = j; break; }
      }
      if (enter < 0) return 'optimal';
      let leave = -1, best = Infinity;
      for (let i = 0; i < m; i++) if (T[i][enter] > EPS) {
        const ratio = T[i][W] / T[i][enter];
        if (ratio < best - 1e-12 || (Math.abs(ratio - best) <= 1e-12 && leave >= 0 && basis[i] < basis[leave])) { best = ratio; leave = i; }
      }
      if (leave < 0) return 'unbounded';
      pivot(leave, enter);
    }
    return 'optimal';
  };
  if (nArt) {
    const cost1 = new Array(W).fill(0);
    for (let j = n + nSlack; j < W; j++) cost1[j] = 1;
    run(cost1, true);
    let infeas = 0;
    for (let i = 0; i < m; i++) if (isArt(basis[i])) infeas += T[i][W];
    if (infeas > 1e-7) return { status: 'infeasible', x: new Array(n).fill(0) };
    // move any artificial left in the basis (at zero) out of it
    for (let i = 0; i < m; i++) if (isArt(basis[i])) {
      const j = [...Array(n + nSlack).keys()].find(k => Math.abs(T[i][k]) > 1e-9);
      if (j !== undefined) pivot(i, j);
    }
  }
  const cost2 = new Array(W).fill(0);
  for (let j = 0; j < n; j++) cost2[j] = c[j];
  const st = run(cost2, false);
  const x = new Array(n).fill(0);
  for (let i = 0; i < m; i++) if (basis[i] < n) x[basis[i]] = T[i][W];
  return { status: st, x };
}

export function solveLinear(p: LinearProblem): SolveResult {
  const n = p.c.length;
  const free = p.free ?? [];
  // free variables become x = x⁺ − x⁻
  const cols: { j: number; s: 1 | -1 }[] = [];
  for (let j = 0; j < n; j++) { cols.push({ j, s: 1 }); if (free[j]) cols.push({ j, s: -1 }); }
  const sign = p.maximize ? -1 : 1;
  const value = (x: number[]) => (p.c0 ?? 0) + p.c.reduce((a, cj, j) => a + cj * x[j], 0);
  const lp = (extraA: number[][], extraOps: Op[], extraB: number[]) => {
    const A = [...p.A, ...extraA].map(row => cols.map(k => (row[k.j] ?? 0) * k.s));
    const r = simplex(cols.map(k => sign * p.c[k.j] * k.s), A, [...p.ops, ...extraOps], [...p.b, ...extraB]);
    const x = new Array(n).fill(0);
    cols.forEach((k, i) => { x[k.j] += k.s * r.x[i]; });
    return { status: r.status, x };
  };
  const ints = p.int ?? [];
  if (!ints.some(Boolean)) {
    const r = lp([], [], []);
    if (r.status !== 'optimal') return { status: r.status, x: r.x, value: NaN, message: r.status === 'infeasible' ? 'No values satisfy all the constraints.' : 'The objective can grow without limit. Add constraints that cap the inputs.' };
    const x = r.x.map(tidy);
    return { status: 'optimal', x, value: tidy(value(x)), message: 'Solver found a solution. All constraints are met.' };
  }
  // branch and bound on whole-number variables
  let best: number[] | null = null, bestVal = Infinity, nodes = 0, unbounded = false;
  const stack: { A: number[][]; ops: Op[]; b: number[] }[] = [{ A: [], ops: [], b: [] }];
  while (stack.length && nodes < 5000) {
    const node = stack.pop()!;
    nodes++;
    const r = lp(node.A, node.ops, node.b);
    if (r.status === 'infeasible') continue;
    if (r.status === 'unbounded') { unbounded = true; continue; }
    const v = sign * value(r.x);
    if (v >= bestVal - 1e-9) continue;
    const j = r.x.findIndex((x, k) => ints[k] && Math.abs(x - Math.round(x)) > 1e-6);
    if (j < 0) { best = r.x.map((x, k) => (ints[k] ? Math.round(x) : x)); bestVal = v; continue; }
    const row = new Array(n).fill(0); row[j] = 1;
    stack.push({ A: [...node.A, row], ops: [...node.ops, '>='], b: [...node.b, Math.ceil(r.x[j])] });
    stack.push({ A: [...node.A, row], ops: [...node.ops, '<='], b: [...node.b, Math.floor(r.x[j])] });
  }
  if (!best) return { status: unbounded ? 'unbounded' : 'infeasible', x: new Array(n).fill(0), value: NaN, message: unbounded ? 'The objective can grow without limit. Add constraints that cap the inputs.' : 'No whole-number values satisfy all the constraints.' };
  const x = best.map(tidy);
  return { status: nodes >= 5000 && stack.length ? 'stopped' : 'optimal', x, value: tidy(value(x)), message: nodes >= 5000 && stack.length ? 'Solver stopped after checking 5,000 branches. This is the best answer it found.' : 'Solver found a solution. All constraints are met.' };
}

// ── Nonlinear (smooth) models ───────────────────────────────────────────

export interface SmoothProblem {
  /** objective and constraint values g_k(x) (each compared with 0 by ops[k]) at x */
  evaluate(x: number[]): { f: number; g: number[] };
  ops: Op[];
  maximize: boolean;
  start: number[];
  lower: number[];   // -Infinity when none
  upper: number[];   // Infinity when none
  int?: boolean[];
}

export function solveSmooth(p: SmoothProblem): SolveResult {
  const n = p.start.length;
  const sign = p.maximize ? -1 : 1;
  const clamp = (x: number[]) => x.map((v, j) => Math.min(p.upper[j], Math.max(p.lower[j], v)));
  const viol = (g: number[]) => g.reduce((a, gk, k) => {
    const v = p.ops[k] === '<=' ? Math.max(0, gk) : p.ops[k] === '>=' ? Math.max(0, -gk) : Math.abs(gk);
    return a + v * v;
  }, 0);
  const maxViol = (g: number[]) => g.reduce((a, gk, k) => Math.max(a, p.ops[k] === '<=' ? gk : p.ops[k] === '>=' ? -gk : Math.abs(gk)), 0);
  let evals = 0;
  const ev = (x: number[]) => { evals++; const r = p.evaluate(x); return { f: r.f, g: r.g }; };
  const scale = Math.max(1, Math.abs(ev(clamp(p.start)).f));

  let x = clamp(p.start.map(v => (Number.isFinite(v) ? v : 0)));
  let mu = 10 / scale;
  const penalised = (y: number[], m: number) => { const r = ev(y); if (!Number.isFinite(r.f) || r.g.some(v => !Number.isFinite(v))) return Infinity; return sign * r.f / scale + m * viol(r.g); };
  const grad = (y: number[], m: number, fy: number) => y.map((v, j) => {
    const h = 1e-6 * Math.max(1, Math.abs(v));
    const up = y.slice(); up[j] = Math.min(p.upper[j], v + h);
    const dn = y.slice(); dn[j] = Math.max(p.lower[j], v - h);
    if (up[j] - dn[j] <= 0) return 0;
    const fu = up[j] === v ? fy : penalised(up, m), fd = dn[j] === v ? fy : penalised(dn, m);
    return (fu - fd) / (up[j] - dn[j]);
  });
  for (let outer = 0; outer < 12 && evals < 200000; outer++) {
    // quasi-Newton (BFGS) on the penalised objective, steps projected back inside the bounds
    let H: number[][] = Array.from({ length: n }, (_, i) => Array.from({ length: n }, (_, j) => (i === j ? 1 : 0)));
    let fx = penalised(x, mu), gx = grad(x, mu, fx);
    for (let it = 0; it < 300; it++) {
      const d = H.map(row => -row.reduce((a, h, j) => a + h * gx[j], 0));
      let slope = d.reduce((a, v, j) => a + v * gx[j], 0);
      if (slope >= 0) { H = H.map((row, i) => row.map((_, j) => (i === j ? 1 : 0))); for (let j = 0; j < n; j++) d[j] = -gx[j]; slope = -gx.reduce((a, v) => a + v * v, 0); }
      if (Math.abs(slope) < 1e-14) break;
      let t = 1, xn = x, fn = fx;
      for (let ls = 0; ls < 40; ls++, t /= 2) {
        xn = clamp(x.map((v, j) => v + t * d[j]));
        fn = penalised(xn, mu);
        if (fn <= fx + 1e-4 * t * slope) break;
      }
      if (!(fn < fx)) break;
      const gn = grad(xn, mu, fn);
      const s = xn.map((v, j) => v - x[j]), yv = gn.map((v, j) => v - gx[j]);
      const sy = s.reduce((a, v, j) => a + v * yv[j], 0);
      if (sy > 1e-12) {
        const Hy = H.map(row => row.reduce((a, h, j) => a + h * yv[j], 0));
        const yHy = yv.reduce((a, v, j) => a + v * Hy[j], 0);
        H = H.map((row, i) => row.map((h, j) => h + ((sy + yHy) * s[i] * s[j]) / (sy * sy) - (Hy[i] * s[j] + s[i] * Hy[j]) / sy));
      }
      const moved = Math.max(...s.map(Math.abs));
      x = xn; gx = gn;
      const drop = fx - fn; fx = fn;
      if (moved < 1e-12 || drop < 1e-15 * Math.max(1, Math.abs(fx))) break;
    }
    if (maxViol(ev(x).g) <= 1e-7 * Math.max(1, scale)) break;
    mu *= 10;
  }
  // whole-number inputs: round, then try one step either way while it helps
  const ints = p.int ?? [];
  if (ints.some(Boolean)) {
    x = clamp(x.map((v, j) => (ints[j] ? Math.round(v) : v)));
    const score = (y: number[]) => { const r = ev(y); return maxViol(r.g) > 1e-7 * Math.max(1, scale) ? Infinity : sign * r.f; };
    let cur = score(x);
    for (let pass = 0; pass < 50; pass++) {
      let improved = false;
      for (let j = 0; j < n; j++) if (ints[j]) for (const dlt of [1, -1]) {
        const y = clamp(x.map((v, k) => (k === j ? v + dlt : v)));
        const sc = score(y);
        if (sc < cur - 1e-12) { x = y; cur = sc; improved = true; }
      }
      if (!improved) break;
    }
  }
  const end = ev(x);
  const ok = maxViol(end.g) <= 1e-6 * Math.max(1, scale);
  const xs = x.map(tidy);
  return ok
    ? { status: 'optimal', x: xs, value: tidy(end.f), message: 'Solver found a solution. All constraints are met. For a nonlinear model this is the best answer near the starting values; try other starting values to look for a better one.' }
    : { status: 'infeasible', x: xs, value: tidy(end.f), message: 'Solver could not find values that meet every constraint.' };
}

/** Whether a model behaves linearly around x (so the simplex method gives the exact answer). */
export function looksLinear(evaluate: (x: number[]) => number[], x0: number[]): boolean {
  const n = x0.length;
  const base = evaluate(x0);
  if (base.some(v => !Number.isFinite(v))) return false;
  const steps = x0.map(v => Math.max(1, Math.abs(v)));
  const slopes = x0.map((_, j) => { const y = x0.slice(); y[j] += steps[j]; return evaluate(y).map((v, k) => (v - base[k]) / steps[j]); });
  for (const mult of [[2.5, -1.75], [-3, 4.5]]) {
    const y = x0.map((v, j) => v + steps[j] * mult[j % 2]);
    const got = evaluate(y);
    for (let k = 0; k < base.length; k++) {
      let want = base[k];
      for (let j = 0; j < n; j++) want += slopes[j][k] * steps[j] * mult[j % 2];
      if (!Number.isFinite(got[k]) || Math.abs(got[k] - want) > 1e-7 * Math.max(1, Math.abs(want), Math.abs(base[k]))) return false;
    }
  }
  return true;
}
