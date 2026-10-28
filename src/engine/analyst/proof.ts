// The proof behind an answer. Every answer is checked three ways before it is shown:
//  1. the sentences: "25.8% left (379 of 1,470)" is worked out again from 379 and 1,470;
//  2. the tables: rates are rechecked against their own counts, shares against 100%, and
//     where a table is split by a column of the data, each group's count, average and rate
//     is worked out again straight from the raw rows, by a separate route from the answer;
//  3. chance: rates across groups get a chi-square test, the riskiest group is tested against
//     everyone else, averages across groups get an ANOVA, and small groups are flagged.
// Nothing here knows a dataset: it reads the tables and the columns the answer says it used.

import { binaryOf, fmtNum, fmtPct, groupBy, kindOf, list, type Col, type Frame } from './frame';
import { anova, chiSquareRates, pMeaning, pText, twoProportions, welch } from './stats';
import type { Analysis, Cell, Proof, ProofCheck, ResultTable } from './types';

const isNum = (c: Cell | undefined): c is number => typeof c === 'number' && isFinite(c);
const n0 = (x: number) => fmtNum(x, 0);
const COUNT_HEAD = /^(people|rows|headcount|employees|staff|orders|customers|count|records|n|machines|items|members|accounts|students|patients|users|transactions|cases)$/i;
const MAX_CHECKS = 24;

function intCol(t: ResultTable, k: number): boolean {
  const v = t.rows.map(r => r[k]).filter(isNum);
  return v.length >= 2 && v.every(x => x >= 0 && Number.isInteger(x));
}
const isRateCol = (t: ResultTable, k: number) => !!t.formats?.[k]?.includes('%') || /rate|share|%/i.test(t.headers[k]);

/** The count, total and rate columns of a table, when the rate is the count over the total on every row. */
export function rateTriple(t: ResultTable): { k: number; n: number; r: number; rows: number } | null {
  const ints = t.headers.map((_, k) => k).filter(k => intCol(t, k));
  for (let r = 0; r < t.headers.length; r++) {
    if (!isRateCol(t, r)) continue;
    // the total column: preferably one named like a count of rows
    const totals = ints.slice().sort((a, b) => Number(COUNT_HEAD.test(t.headers[b])) - Number(COUNT_HEAD.test(t.headers[a])));
    for (const n of totals) for (const k of ints) {
      if (k === n) continue;
      let checked = 0, bad = 0;
      for (const row of t.rows) {
        const a = row[k], b = row[n], x = row[r];
        if (!isNum(a) || !isNum(b) || !isNum(x) || b <= 0) continue;
        checked++;
        if (Math.abs(a / b - (Math.abs(x) > 1.5 ? x / 100 : x)) > 0.0011) bad++;
      }
      if (checked >= 2 && !bad) return { k, n, r, rows: checked };
    }
  }
  return null;
}

/** "25.8% left (379 of 1,470)": each such sentence worked out again. */
function claimChecks(a: Analysis): ProofCheck[] {
  const out: ProofCheck[] = [];
  const seen = new Set<string>();
  const re = /(-?\d[\d,]*(?:\.(\d+))?)%([^%()]{0,70}?)\((\d[\d,]*) of (\d[\d,]*)\)/g;
  for (const s of [a.headline, ...a.findings]) {
    let m: RegExpExecArray | null;
    re.lastIndex = 0;
    while ((m = re.exec(s))) {
      const said = Number(m[1].replace(/,/g, '')), dec = m[2]?.length ?? 0;
      const k = Number(m[4].replace(/,/g, '')), n = Number(m[5].replace(/,/g, ''));
      if (!n || k > n) continue;
      const key = `${said}|${k}|${n}`;
      if (seen.has(key)) continue;
      seen.add(key);
      const real = (k / n) * 100;
      const ok = Math.abs(real - said) <= 0.5 * 10 ** -dec + 1e-9;
      out.push({ kind: 'claim', claim: `"${m[0].replace(/\s+/g, ' ').trim()}"`, how: `${n0(k)} ÷ ${n0(n)} = ${real.toFixed(Math.max(dec, 1) + 1)}%, which rounds to ${real.toFixed(dec)}%${ok ? '' : `, not ${m[1]}%`}.`, ok });
    }
  }
  return out;
}

/** The data column a table is split by, when its first column is one. */
function splitColumn(f: Frame, t: ResultTable, label: number): Col | undefined {
  const h = t.headers[label];
  const c = f.sheetCols.find(x => x.name === h);
  if (!c || c.virtual) return undefined;
  const groups = groupBy(f, c);
  if (groups.length < 2 || groups.length > 60) return undefined;
  const names = new Set(groups.map(g => g.label.toLowerCase()));
  const labels = t.rows.map(r => String(r[label] ?? '').toLowerCase()).filter(Boolean);
  return labels.length >= 2 && labels.filter(l => names.has(l)).length >= labels.length * 0.8 ? c : undefined;
}

/** Yes/no columns the answer used (attrition, returned, churned…). */
function usedFlags(f: Frame, a: Analysis): Col[] {
  const out: Col[] = [];
  for (const u of a.used) {
    const c = f.col(u.column);
    if (!c || c.virtual || out.includes(c)) continue;
    if (kindOf(c.p) === 'flag' || c.p.role === 'flag' || c.p.binary) out.push(c);
  }
  return out;
}

function tableChecks(f: Frame, a: Analysis, t: ResultTable, checks: ProofCheck[], tests: ProofCheck[], cols: Set<number>) {
  const label = t.chart?.label ?? 0;
  const tri = rateTriple(t);
  if (tri) { checks.push({ kind: 'recheck', claim: `${t.title}: ${t.headers[tri.r]} = ${t.headers[tri.k]} ÷ ${t.headers[tri.n]}`, how: `Worked out again on all ${tri.rows} rows of the table; every one matches.`, ok: true }); cols.add(tri.r); }
  // shares that should add up to 100%
  const shares = t.headers.map((h, k) => ({ h, k })).filter(x => /^%\s/.test(x.h)).map(x => x.k);
  if (shares.length >= 2) {
    const sums = t.rows.map(r => shares.reduce((s, k) => s + (isNum(r[k]) ? r[k] as number : 0), 0));
    if (sums.every(s => Math.abs(s - 1) <= 0.011)) shares.forEach(k => cols.add(k));
    if (sums.every(s => Math.abs(s - 1) <= 0.011)) checks.push({ kind: 'recheck', claim: `${t.title}: the shares (${list(shares.map(k => t.headers[k]).slice(0, 4))}) cover everyone`, how: `They add up to 100% on all ${t.rows.length} rows.`, ok: true });
  }
  // the same table worked out again from the raw rows
  const col = splitColumn(f, t, label);
  if (col) {
    const groups = new Map(groupBy(f, col).map(g => [g.label.toLowerCase(), g]));
    const countK = t.headers.findIndex((h, k) => k !== label && COUNT_HEAD.test(h.trim()) && intCol(t, k));
    if (countK >= 0) {
      let ok = 0, all = 0;
      for (const r of t.rows) { const g = groups.get(String(r[label] ?? '').toLowerCase()); if (!g || !isNum(r[countK])) continue; all++; if (g.idx.length === r[countK]) ok++; }
      if (all >= 2 && ok === all) cols.add(countK);
      if (all >= 2 && ok === all) checks.push({ kind: 'recompute', claim: `${t.title}: ${t.headers[countK]} in each ${col.name}`, how: `Counted again straight from the ${n0(f.n)} raw rows, one ${col.name} at a time; all ${all} counts match.`, ok: true });
    }
    // averages of a data column
    for (let k = 0; k < t.headers.length; k++) {
      const m = /^average\s+(.+)$/i.exec(t.headers[k]);
      const vc = m ? f.sheetCols.find(x => x.name.toLowerCase() === m[1].trim().toLowerCase()) : undefined;
      if (!vc) continue;
      const v = f.num(vc);
      let ok = 0, all = 0;
      const samples: number[][] = [];
      for (const r of t.rows) {
        const g = groups.get(String(r[label] ?? '').toLowerCase());
        if (!g || !isNum(r[k])) continue;
        const xs = g.idx.map(i => v[i]).filter(isFinite);
        if (!xs.length) continue;
        all++;
        samples.push(xs);
        const mean = xs.reduce((s, x) => s + x, 0) / xs.length;
        if (Math.abs(mean - (r[k] as number)) <= Math.max(0.006, Math.abs(mean) * 0.005)) ok++;
      }
      if (all >= 2 && ok === all) {
        cols.add(k);
        checks.push({ kind: 'recompute', claim: `${t.title}: average ${vc.name} in each ${col.name}`, how: `Averaged again straight from the raw rows; all ${all} averages match.`, ok: true });
        const an = anova(samples);
        if (an && tests.length < 6) tests.push({ kind: 'test', claim: `Is the gap in average ${vc.name} between ${col.name} groups real?`, how: `One-way ANOVA: F = ${fmtNum(an.F, 2)} (df ${an.df1}, ${an.df2}), ${pText(an.p)}; ${col.name} explains ${fmtPct(an.eta2)} of the spread in ${vc.name}. The differences are ${pMeaning(an.p)}.`, ok: null });
      }
    }
    // averages for one group within each row: "Average MonthlyIncome (Female)"
    const byGroup = t.headers.map((h, k) => ({ k, m: /^average\s+(.+?)\s*\((.+)\)\s*$/i.exec(h) })).filter(x => x.m);
    const pairs: { vc: Col; gc: Col; val: string; idx: number[] }[] = [];
    for (const { k, m } of byGroup) {
      const vc = f.sheetCols.find(x => x.name.toLowerCase() === m![1].trim().toLowerCase());
      const val = m![2].trim().toLowerCase();
      const gc = a.used.map(u => f.col(u.column)).find((c): c is Col => !!c && !c.virtual && c !== col && c.p.distinct <= 30 && f.txt(c).some(x => x.toLowerCase() === val));
      if (!vc || !gc) continue;
      const v = f.num(vc), gt = f.txt(gc);
      let ok = 0, all = 0;
      const pool: number[] = [];
      for (const r of t.rows) {
        const g = groups.get(String(r[label] ?? '').toLowerCase());
        if (!g || !isNum(r[k])) continue;
        const xs = g.idx.filter(i => gt[i].toLowerCase() === val).map(i => v[i]).filter(isFinite);
        if (!xs.length) continue;
        all++;
        pool.push(...g.idx.filter(i => gt[i].toLowerCase() === val));
        const mean = xs.reduce((s2, x) => s2 + x, 0) / xs.length;
        if (Math.abs(mean - (r[k] as number)) <= Math.max(0.51, Math.abs(mean) * 0.005)) ok++;
      }
      if (all >= 2 && ok === all) { cols.add(k); checks.push({ kind: 'recompute', claim: `${t.title}: ${t.headers[k]} in each ${col.name}`, how: `Averaged again from the raw rows where ${gc.name} is ${m![2].trim()}; all ${all} averages match.`, ok: true }); pairs.push({ vc, gc, val: m![2].trim(), idx: pool }); }
    }
    if (pairs.length >= 2 && pairs[0].vc === pairs[1].vc && tests.length < 6 && !tests.some(x => x.claim.includes(`between ${pairs[0].val} and ${pairs[1].val}`))) {
      const v = f.num(pairs[0].vc);
      const w = welch(pairs[0].idx.map(i => v[i]), pairs[1].idx.map(i => v[i]));
      if (w) tests.push({ kind: 'test', claim: `Is the gap in average ${pairs[0].vc.name} between ${pairs[0].val} and ${pairs[1].val} real?`, how: `Welch's t test on ${n0(pairs[0].idx.length)} and ${n0(pairs[1].idx.length)} rows: t = ${fmtNum(w.t, 2)}, df = ${fmtNum(w.df, 0)}, ${pText(w.p)}. The overall gap is ${pMeaning(w.p)}; the like-for-like rows of the table show where it comes from.`, ok: null });
    }
    // rates of a yes/no column the answer used
    if (tri) {
      for (const fc of usedFlags(f, a)) {
        const b = binaryOf(f, fc).v;
        let ok = 0, all = 0;
        for (const r of t.rows) {
          const g = groups.get(String(r[label] ?? '').toLowerCase());
          if (!g || !isNum(r[tri.r])) continue;
          let k = 0, n = 0;
          for (const i of g.idx) if (isFinite(b[i])) { n++; k += b[i]; }
          if (!n) continue;
          all++;
          const rate = r[tri.r] as number;
          if (Math.abs(k / n - (Math.abs(rate) > 1.5 ? rate / 100 : rate)) <= 0.0011) ok++;
        }
        if (all >= 2 && ok === all) { cols.add(tri.r); cols.add(tri.k); cols.add(tri.n); checks.push({ kind: 'recompute', claim: `${t.title}: ${t.headers[tri.r]} in each ${col.name}`, how: `Worked out again from ${fc.name} on the raw rows; all ${all} rates match.`, ok: true }); break; }
      }
    }
  }
  // chance: do the rates differ across groups more than luck would make them?
  if (tri && tests.length < 6) {
    const ks: number[] = [], ns: number[] = [], labels: string[] = [];
    for (const r of t.rows) { const k = r[tri.k], n = r[tri.n]; if (isNum(k) && isNum(n) && n > 0) { ks.push(k); ns.push(n); labels.push(String(r[label] ?? '')); } }
    const total = ns.reduce((s, x) => s + x, 0);
    const small = labels.filter((_, i) => ns[i] < 30);
    // groups that split the rows (no row in two groups): a chi-square across all of them
    if (col && total <= f.n && ks.length >= 2 && ks.length <= 60) {
      const chi = chiSquareRates(ks, ns);
      if (chi) tests.push({ kind: 'test', claim: `Do ${t.headers[tri.r]} really differ across ${col.name}?`, how: `Chi-square test on ${n0(chi.n)} rows: χ² = ${fmtNum(chi.stat, 1)}, df = ${chi.df}, ${pText(chi.p)} (effect size Cramér's V = ${fmtNum(chi.v, 2)}). The differences are ${pMeaning(chi.p)}.${small.length ? ` ${list(small.slice(0, 3))} ${small.length === 1 ? 'has' : 'have'} fewer than 30 rows, so ${small.length === 1 ? 'its' : 'their'} rate${small.length === 1 ? ' is' : 's are'} less certain.` : ''}`, ok: null });
    } else if (!col && ks.length >= 1) {
      // overlapping segments: the riskiest one against everyone else
      const flag = usedFlags(f, a)[0];
      if (flag) {
        const b = binaryOf(f, flag).v;
        let K = 0, N = 0;
        for (let i = 0; i < f.n; i++) if (isFinite(b[i])) { N++; K += b[i]; }
        const top = ks.map((k, i) => ({ k, n: ns[i], r: k / ns[i], l: labels[i] })).sort((x, y) => y.r - x.r)[0];
        const z = top && N > top.n ? twoProportions(top.k, top.n, K - top.k, N - top.n) : null;
        if (z) tests.push({ kind: 'test', claim: `Is the top group "${top.l.slice(0, 90)}" really different from everyone else?`, how: `${fmtPct(top.r)} (${n0(top.k)} of ${n0(top.n)}) against ${fmtPct((K - top.k) / (N - top.n))} for the other ${n0(N - top.n)} rows: two-proportion z = ${fmtNum(z.z, 2)}, ${pText(z.p)}. The gap is ${pMeaning(z.p)}.${top.n < 30 ? ' The group is small (under 30 rows), so treat its exact rate with care.' : ''}`, ok: null });
      }
    }
  }
}

/** The figures a sentence of the answer states, with what each was written as (years are labels, not figures). */
function figuresOf(text: string): { raw: string; v: number; frac?: number }[] {
  const out: { raw: string; v: number; frac?: number }[] = [];
  for (const m of text.matchAll(/(?<![\w.])(-?(?:\d{1,3}(?:,\d{3})+|\d+)(?:\.\d+)?)(\s?%)?/g)) {
    if (!m[2] && /^(19|20)\d\d$/.test(m[1])) continue;
    const v = Number(m[1].replace(/,/g, ''));
    if (Number.isFinite(v)) out.push({ raw: m[0].trim(), v, ...(m[2] ? { frac: v / 100 } : {}) });
  }
  return out;
}

/** Sentences of the answer with a figure that no check worked out again. */
function uncovered(a: Analysis, checks: ProofCheck[], verified: number[]): string[] {
  const claimed = new Set<string>();
  for (const c of checks) if (c.kind === 'claim') for (const x of figuresOf(c.claim)) claimed.add(x.raw);
  // a stated figure is covered when a check produced it, to the rounding it is written with
  const near = (x: number, raw: string) => {
    const dec = /\.(\d+)/.exec(raw)?.[1].length ?? 0;
    const tol = 0.5 * 10 ** -dec + 1e-9;
    return verified.some(y => Math.abs(y - x) <= Math.max(tol, Math.abs(y) * 1e-9));
  };
  // numbers that name a group ("JobLevel is 5", "0 to 2") are labels taken from the tables, not claims
  const labels = new Set<number>();
  for (const t of a.tables) {
    const lab = t.chart?.label ?? 0;
    for (const h of t.headers) for (const x of figuresOf(h)) labels.add(x.v);
    for (const r of t.rows) r.forEach((c, k) => {
      if (typeof c === 'string') for (const x of figuresOf(c)) if (x.frac === undefined) labels.add(x.v);
      if (k === lab && isNum(c)) labels.add(c);
    });
  }
  // "2.9 times the average": a ratio of two checked figures
  const pool = verified.slice(0, 400);
  const ratio = (x: number, raw: string) => {
    const tol = 0.5 * 10 ** -(/\.(\d+)/.exec(raw)?.[1].length ?? 0) + 1e-9;
    return pool.some(p => pool.some(q => q > 0 && p !== q && Math.abs(p / q - x) <= tol));
  };
  const out: string[] = [];
  for (const s of [a.headline, ...a.findings]) {
    const left = figuresOf(s).filter(x => !claimed.has(x.raw) && !near(x.v, x.raw)
      && !(x.frac === undefined && labels.has(x.v))
      && !(x.frac === undefined && new RegExp(`${x.raw.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')}\\s+times\\b`).test(s) && ratio(x.v, x.raw))
      && !(x.frac !== undefined && verified.some(y => Math.abs(y * 100 - x.v) <= 0.5 * 10 ** -(/\.(\d+)/.exec(x.raw)?.[1].length ?? 0) + 1e-9)));
    if (left.length) out.push(`${s.length > 160 ? `${s.slice(0, 157)}...` : s} (not checked: ${left.slice(0, 4).map(x => x.raw).join(', ')}${left.length > 4 ? ` and ${left.length - 4} more` : ''})`);
  }
  return out;
}

/** Check every number behind an answer, and test whether its differences could be chance. */
export function prove(a: Analysis, f: Frame): Proof {
  const checks: ProofCheck[] = [...claimChecks(a)];
  const tests: ProofCheck[] = [];
  const verified: number[] = [];
  for (const t of a.tables) {
    if (t.rows.length < 2 || checks.length >= MAX_CHECKS) continue;
    const cols = new Set<number>();
    try { tableChecks(f, a, t, checks, tests, cols); } catch { /* a table that cannot be checked is left as it is */ }
    for (const k of cols) for (const r of t.rows) if (isNum(r[k])) verified.push(r[k] as number);
  }
  // the overall rate in the sentence, counted again from the yes/no column
  for (const fc of usedFlags(f, a).slice(0, 1)) {
    const b = binaryOf(f, fc).v;
    let K = 0, N = 0;
    for (let i = 0; i < f.n; i++) if (isFinite(b[i])) { N++; K += b[i]; }
    const said = new RegExp(`\\(${n0(K).replace(/,/g, ',?')} of ${n0(N).replace(/,/g, ',?')}\\)`);
    if (N && said.test([a.headline, ...a.findings].join(' '))) { checks.push({ kind: 'recompute', claim: `The overall figure: ${n0(K)} of ${n0(N)}`, how: `Counted again from ${fc.name}: ${n0(K)} rows are "${binaryOf(f, fc).yes}" out of ${n0(N)} with a value.`, ok: true }); verified.push(K, N, K / N); }
  }
  // what the answer rests on: information, not a check that passed
  const usedCols = [...new Set(a.used.map(u => u.column))].map(n => f.col(n)).filter((c): c is Col => !!c && !c.virtual);
  if (usedCols.length) {
    const gaps = usedCols.filter(c => c.p.fillRate < 1);
    checks.push({ kind: 'coverage', claim: `Rows read: all ${n0(f.n)} in ${f.name}`, how: gaps.length ? `Columns used with blanks: ${list(gaps.slice(0, 4).map(c => `${c.name} (${fmtPct(1 - c.p.fillRate, 0)} blank)`))}; a blank is left out of that column's figures, not counted as zero.` : `Every column used (${list(usedCols.slice(0, 6).map(c => c.name))}) is filled on every row.`, ok: null });
  }
  verified.push(f.n);
  const notChecked = uncovered(a, checks, verified);
  const all = [...checks, ...tests];
  const passed = checks.filter(c => c.ok === true).length, failed = checks.filter(c => c.ok === false).length;
  const sig = tests.filter(t => /p < 0\.001|p = 0\.0[0-4]/.test(t.how)).length;
  const gap = notChecked.length ? ` ${notChecked.length} sentence${notChecked.length === 1 ? ' has figures' : 's have figures'} not checked.` : '';
  const verdict = !passed && !failed
    ? `Not checked: no number in this answer could be worked out a second way.${notChecked.length ? ` ${notChecked.length} sentence${notChecked.length === 1 ? '' : 's'} with figures ${notChecked.length === 1 ? 'is' : 'are'} unverified.` : ''}`
    : `${failed ? `${failed} of ${passed + failed} checks did not match; read those numbers with care.${passed ? ` ${passed} passed.` : ''}` : notChecked.length ? `Partly verified: ${passed} check${passed === 1 ? '' : 's'} passed, each worked out again a second way.` : `Verified: ${passed} check${passed === 1 ? '' : 's'} passed, ${passed === 1 ? 'it was' : 'each'} worked out again a second way.`}${gap}${tests.length ? ` ${sig} of ${tests.length} test${tests.length === 1 ? '' : 's'} of chance ${sig === 1 ? 'shows' : 'show'} a real difference (p < 0.05).` : ''}`;
  return { verdict, checks: all, passed, failed, notChecked };
}
