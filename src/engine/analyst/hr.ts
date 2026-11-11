// People analytics: attrition risk, engagement and quiet quitting, diversity
// and pay equity, pay versus performance, training payback and what-if
// scenarios. Every answer works from whatever the columns are called.

import {
  Frame, binaryOf, binsOf, correl, fmtMoney, fmtNum, fmtPct, groupBy, list, mean, median, ols, percentRank, plural, quantile, finite, yearOf, type Col,
} from './frame';
import { mentioned } from './generic';
import { candidateColumns, conditions, describeSegment, rateLine, segments } from './drivers';
import type { Analysis, Cell, Lacking } from './types';
import { highLowSentence } from '../ranking';

const base = (f: Frame, intent: string, title: string, question: string): Analysis => ({
  intent, title, question, table: f.name, headline: '', findings: [], actions: [], tables: [], used: [], gaps: [], assumptions: [],
});
const lacking = (f: Frame, intent: string, title: string, need: string[]): Lacking => ({ intent, title, table: f.name, need, have: f.sheetCols.slice(0, 30).map(c => c.name) });

/** the column that names each person (Employee ID, Name…) */
export function whoCol(f: Frame): Col | undefined {
  return f.find('employee', { kinds: ['key'] }) ?? (f.profile.idCol ? f.col(f.profile.idCol.name) : undefined) ?? f.cols.find(c => c.p.role === 'entity');
}

/** 1 = left, 0 = still here. From a yes/no column, a status column or a filled-in exit date. */
export function leftOf(f: Frame): { v: Float64Array; col: Col; yes: string } | null {
  const c = f.use('attrition', { kinds: ['flag', 'cat'] });
  if (c && c.p.distinct <= 8) { const b = binaryOf(f, c); return { v: b.v, col: c, yes: b.yes }; }
  const d = f.use('exitDate');
  if (d) {
    const v = new Float64Array(f.n);
    const nums = f.num(d);
    for (let i = 0; i < f.n; i++) v[i] = isFinite(nums[i]) ? 1 : 0;
    return { v, col: d, yes: 'has an exit date' };
  }
  return null;
}

// ── headcount year by year, rebuilt from joining and leaving dates ───────

/** Year of each row from a date column or a column of plain years (2019, 2020…); null when it holds neither. */
function yearsIn(f: Frame, c: Col): Float64Array | null {
  const v = f.num(c), out = new Float64Array(f.n).fill(NaN);
  let ok = 0, filled = 0;
  for (let i = 0; i < f.n; i++) {
    if (!isFinite(v[i])) continue;
    filled++;
    const y = c.p.role === 'date' || v[i] > 3000 ? yearOf(v[i]) : v[i];
    if (y >= 1900 && y <= 2100 && Number.isInteger(y)) { out[i] = y; ok++; }
  }
  return filled && ok >= filled * 0.9 ? out : null;
}

export interface YearView { hireCol: Col; exitCol?: Col; years: number[]; start: Map<number, number>; end: Map<number, number>; joined: Map<number, number>; left: Map<number, number>; activeAt: (y: number) => number[] }

/** Who was on the books each year, who joined and who left, from the hire and exit dates or years. */
export function yearView(f: Frame, left?: Float64Array): YearView | null {
  const pickYears = (id: string) => { for (const c of f.findAll(id, { kinds: ['date', 'num', 'cat'] })) { const y = yearsIn(f, c); if (y) return { c, y }; } return null; };
  const hire = pickYears('hireDate');
  if (!hire) return null;
  const exit = pickYears('exitDate');
  const hy = hire.y, ey = exit?.y;
  const lastData = Math.max(...finite(hy), ...(ey ? finite(ey) : []));
  const gone = (i: number) => (ey && isFinite(ey[i]) ? ey[i] : left && left[i] === 1 ? NaN : Infinity);
  let lo = Math.min(...finite(hy));
  const hi = lastData;
  if (!isFinite(lo) || !isFinite(hi) || hi - lo < 1) return null;
  lo = Math.max(lo, hi - 14);
  const years: number[] = []; for (let y = lo; y <= hi; y++) years.push(y);
  const start = new Map<number, number>(), end = new Map<number, number>(), joined = new Map<number, number>(), lft = new Map<number, number>();
  for (const y of years) { start.set(y, 0); end.set(y, 0); joined.set(y, 0); lft.set(y, 0); }
  for (let i = 0; i < f.n; i++) {
    const h = hy[i], g = gone(i);
    if (!isFinite(h) || Number.isNaN(g)) continue;
    for (const y of years) {
      if (h < y && g >= y) start.set(y, start.get(y)! + 1);
      if (h <= y && g > y) end.set(y, end.get(y)! + 1);
      if (h === y) joined.set(y, joined.get(y)! + 1);
      if (g === y) lft.set(y, lft.get(y)! + 1);
    }
  }
  if (exit) f.note('exit date', exit.c.name);
  f.note('hire date', hire.c.name);
  const activeAt = (y: number) => { const out: number[] = []; for (let i = 0; i < f.n; i++) { const h = hy[i], g = gone(i); if (isFinite(h) && !Number.isNaN(g) && h <= y && g > y) out.push(i); } return out; };
  return { hireCol: hire.c, exitCol: exit?.c, years, start, end, joined, left: lft, activeAt };
}

const INTERVENTION: Record<string, (c: string, g: string) => string> = {
  overtime: () => 'Cut or rotate overtime: review workload and staffing in the teams that rely on it, and add relief cover in peak weeks.',
  satisfaction: c => `Run stay interviews with people scoring low on ${c}, find the top two complaints and fix them within a quarter.`,
  engagement: c => `Give low ${c} teams a manager check-in rhythm (fortnightly one-to-ones) and track the score again next quarter.`,
  tenure: () => 'Strengthen the first two years: a buddy, 30/60/90 day check-ins, a clear growth plan and an early pay review.',
  experience: () => 'Pair early-career people with mentors and give them a visible growth path.',
  hireDate: () => 'Strengthen onboarding for recent joiners: a buddy, 30/60/90 day check-ins and a first-year plan.',
  salary: c => `Benchmark ${c} for the lowest band against the market and close gaps for strong performers first.`,
  salaryHike: () => 'Tie pay rises more clearly to performance and explain the decision to each person.',
  bonus: () => 'Use retention bonuses or stock for critical people in the riskiest group.',
  promotion: () => 'Publish career paths and review everyone with no promotion in the last few years.',
  travel: () => 'Limit frequent business travel or rotate it, and give recovery days after trips.',
  distance: () => 'Offer hybrid or remote days to people with long commutes.',
  level: (c, g) => `Give people at ${c} ${g} a visible next step: skills plans, stretch projects and promotion criteria.`,
  role: (c, g) => `Look closely at the ${g} role: workload, pay against the market and how its managers lead.`,
  department: (c, g) => `Hold skip-level conversations in ${g} to find what is pushing people out.`,
  manager: (c, g) => `Coach or support the manager ${g}; their team leaves more often than average.`,
  training: () => 'Offer learning budgets and internal moves so people can grow without leaving.',
  absence: () => 'Reach out early when absence rises; it often comes before a resignation.',
};
const PERSONAL = new Set(['gender', 'age', 'marital', 'ethnicity', 'education']);

function interventionFor(f: Frame, conds: { col: Col; label: string; concept?: string }[]): string[] {
  const out: string[] = [];
  for (const c of conds) {
    const k = c.concept ?? f.conceptOf(c.col);
    if (k && PERSONAL.has(k)) continue;
    const fn = k ? INTERVENTION[k] : undefined;
    out.push(fn ? fn(c.col.name, c.label) : `Find out why ${c.col.name} ${c.label} goes with more leavers, and fix that cause first.`);
  }
  return out;
}

const pctCell = (x: number) => (isFinite(x) ? Math.round(x * 10000) / 10000 : null);
const r2 = (x: number) => (isFinite(x) ? Math.round(x * 100) / 100 : null);

// ── attrition risk ────────────────────────────────────────────────────────

export function attritionRisk(f: Frame, q: string): Analysis | Lacking {
  const left = leftOf(f);
  if (!left) return lacking(f, 'attrition', 'Attrition risk', ['a column saying who left (Attrition, Status, Exit date)']);
  const y = left.v;
  const valid = finite(y);
  const k0 = valid.reduce((a, b) => a + b, 0), n0 = valid.length;
  const p0 = n0 ? k0 / n0 : 0;
  const a = base(f, 'attrition', 'Attrition risk', q);
  const minN = Math.max(8, Math.round(n0 * 0.02));
  const exclude = [left.col.name, ...f.findAll('exitDate', { kinds: ['date', 'num', 'cat'] }).map(c => c.name), ...f.cols.filter(c => /reason|exit|termination|leaving|separation/i.test(c.name)).map(c => c.name)];
  const factors = conditions(f, y, candidateColumns(f, exclude), minN);
  const segs = segments(f, y, factors, p0, minN);
  a.headline = `Overall ${fmtPct(p0)} of people left (${k0.toLocaleString('en-US')} of ${n0.toLocaleString('en-US')}).` +
    (segs[0] ? ` The highest risk group is where ${describeSegment(segs[0])}: ${rateLine(segs[0], p0, 'left')}.` : '');
  for (const s of segs.slice(1, 4)) a.findings.push(`Where ${describeSegment(s)}: ${rateLine(s, p0, 'left')}.`);
  const strong = factors.filter(fc => fc.worst.rate > p0 * 1.2).slice(0, 5);
  if (strong.length) a.findings.push(`On their own, the strongest signals are ${list(strong.map(fc => `${fc.col.name} (${fc.worst.label}: ${fmtPct(fc.worst.rate, 0)})`))}.`);
  const safe = factors.slice(0, 8).flatMap(fc => fc.conds.filter(c => c.n >= minN)).sort((x, z) => x.rate - z.rate)[0];
  if (safe && safe.rate < p0 * 0.7) a.findings.push(`The steadiest group is ${safe.desc}: only ${fmtPct(safe.rate, 0)} left.`);
  const seen = new Set<string>();
  for (const s of segs.slice(0, 4)) for (const t of interventionFor(f, s.conds)) if (!seen.has(t)) { seen.add(t); a.actions.push(t); }
  if (factors.some(fc => PERSONAL.has(f.conceptOf(fc.col) ?? '') && fc.worst.rate > p0 * 1.3)) a.actions.push('Some personal traits (like age or marital status) also go with leaving. Use them to understand the pattern, never to decide about a person; act on the work factors instead.');

  a.tables.push({
    title: 'Attrition risk segments', headers: ['Segment', 'People', 'Left', 'Attrition rate', 'Times average'],
    rows: segs.map(s => [describeSegment(s), s.n, s.k, pctCell(s.rate), r2(s.rate / Math.max(1e-9, p0))]),
    formats: [undefined, '#,##0', '#,##0', '0.0%', '0.0'], chart: { label: 0, value: 3, type: 'bar' },
  });
  a.tables.push({
    title: 'Attrition drivers', headers: ['Factor', 'Riskiest group', 'People', 'Attrition rate', 'Times average'],
    rows: factors.slice(0, 12).map(fc => [fc.col.name, fc.worst.label, fc.worst.n, pctCell(fc.worst.rate), r2(fc.worst.rate / Math.max(1e-9, p0))]),
    formats: [undefined, undefined, '#,##0', '0.0%', '0.0'], chart: { label: 0, value: 3, type: 'bar' },
  });
  // the two strongest factors crossed: a heatmap of the rate in each combination
  const pair = factors.map(fc => fc.col).filter(c => !c.virtual).slice(0, 2);
  if (pair.length === 2) {
    const grid = rateGrid(f, y, pair[0], pair[1], minN);
    if (grid) a.tables.push({ ...grid, title: `Attrition heatmap: ${pair[0].name} by ${pair[1].name}` });
  }
  // attrition year by year, when joining and leaving dates allow it
  const yv = yearView(f, y);
  if (yv) {
    const rows: Cell[][] = yv.years.map(yr => {
      const st = yv.start.get(yr)!, en = yv.end.get(yr)!, lf = yv.left.get(yr)!;
      const avg = (st + en) / 2;
      return [String(yr), st, yv.joined.get(yr)!, lf, en, pctCell(avg ? lf / avg : NaN)];
    }).filter(r => (r[1] as number) + (r[2] as number) > 0);
    // with no leaving date, nobody can be placed in a year of leaving: a table of 0% would mislead
    if (rows.length >= 2 && rows.some(r => (r[3] as number) > 0)) {
      a.tables.push({ title: 'Attrition by year', headers: ['Year', 'Headcount at start', 'Joined', 'Left', 'Headcount at end', 'Attrition rate'], rows, formats: [undefined, '#,##0', '#,##0', '#,##0', '#,##0', '0.0%'], chart: { label: 0, value: 5, type: 'line', also: [] } });
      const rated = rows.filter(r => typeof r[5] === 'number' && (r[1] as number) >= 5);
      if (rated.length >= 2) {
        const peak = rated.slice().sort((p, q2) => (q2[5] as number) - (p[5] as number))[0];
        const lastR = rated[rated.length - 1], firstR = rated[0];
        a.findings.unshift(`Year by year (rebuilt from ${yv.hireCol.name}${yv.exitCol ? ` and ${yv.exitCol.name}` : ''}): attrition went from ${fmtPct(firstR[5] as number)} in ${firstR[0]} to ${fmtPct(lastR[5] as number)} in ${lastR[0]}, peaking at ${fmtPct(peak[5] as number)} in ${peak[0]}.`);
      }
      if (rows.length < 5) a.gaps.push(`The dates cover only ${rows.length} years, fewer than five.`);
      // asked "by year": the yearly view leads
      if (/by\s*years?|per\s*year|yearly|each\s*year|over\s*the\s*years|year[\s-]*(on|over)[\s-]*year|trend|over\s*time/i.test(q) && rated.length >= 2) {
        a.headline = `${a.findings.shift()} Overall ${fmtPct(p0)} of people have left (${k0.toLocaleString('en-US')} of ${n0.toLocaleString('en-US')}).`;
        a.tables.unshift(a.tables.pop()!);
      }
      a.assumptions.push('Yearly attrition is leavers in the year divided by the average of the headcount at the start and end of that year.');
    }
  }
  // the breakdowns the question names: "by department, job role, tenure…" (a column that only restates who left is skipped)
  const isProxy = (c: Col) => {
    const t = f.txt(c);
    return [...new Set(t.filter(Boolean))].some(v => { let same = 0, n = 0; for (let i = 0; i < f.n; i++) if (isFinite(y[i]) && t[i]) { n++; if ((y[i] === 1) === (t[i] === v)) same++; } return n > 0 && same / n >= 0.98; });
  };
  const asked = mentioned(f, q).filter(c => c !== left.col && !exclude.includes(c.name) && !c.virtual && (c.p.role === 'category' || c.p.role === 'bucket' || c.p.role === 'flag' || c.p.role === 'measure') && (c.p.role === 'measure' || c.p.distinct <= 40) && !(c.p.distinct <= 2 && isProxy(c)));
  for (const c of asked.slice(0, 6)) {
    const groups = c.p.role === 'measure' && !c.p.binary
      ? binsOf(f, c, 4).map(b => { const v = f.num(c); const idx: number[] = []; for (let i = 0; i < f.n; i++) if (isFinite(v[i]) && b.test(v[i])) idx.push(i); return { label: b.label, idx }; })
      : groupBy(f, c);
    const rows: Cell[][] = groups.map(g => { let k = 0, n = 0; for (const i of g.idx) if (isFinite(y[i])) { n++; k += y[i]; } return [g.label, n, k, pctCell(n ? k / n : NaN)] as Cell[]; }).filter(r => (r[1] as number) > 0);
    if (c.p.role !== 'measure') rows.sort((p, q2) => (q2[3] as number) - (p[3] as number));
    if (rows.length < 2) continue;
    a.tables.push({ title: `Attrition by ${c.name}`, headers: [c.name, 'People', 'Left', 'Attrition rate'], rows, formats: [undefined, '#,##0', '#,##0', '0.0%'], chart: { label: 0, value: 3, type: 'column' } });
    const hiR = rows.slice().sort((p, q2) => (q2[3] as number) - (p[3] as number));
    a.findings.push(`By ${c.name}: highest ${hiR[0][0]} at ${fmtPct(hiR[0][3] as number)}, lowest ${hiR[hiR.length - 1][0]} at ${fmtPct(hiR[hiR.length - 1][3] as number)}.`);
  }
  // people still here who sit in a high-risk group
  const who = whoCol(f);
  const risky = segs.filter(s => s.rate >= p0 * 1.5).slice(0, 4);
  if (risky.length) {
    const rows: Cell[][] = [];
    const wt = who ? f.txt(who) : null;
    const extra = [...new Set(risky.flatMap(s => s.conds.map(c => c.col)))].slice(0, 4);
    for (let i = 0; i < f.n; i++) {
      if (y[i] !== 0) continue;
      const hit = risky.find(s => s.mask[i]);
      if (!hit) continue;
      rows.push([wt ? wt[i] : `Row ${i + 1}`, describeSegment(hit), pctCell(hit.rate), ...extra.map(c => c.raw[i] as Cell)]);
    }
    rows.sort((x, z) => (z[2] as number) - (x[2] as number));
    a.tables.push({ title: 'People at risk now', headers: [who?.name ?? 'Row', 'Risk group', 'Group attrition rate', ...extra.map(c => c.name)], rows, formats: [undefined, undefined, '0.0%'] });
    a.findings.push(`${plural(rows.length, 'person', 'people')} still here ${rows.length === 1 ? 'sits' : 'sit'} in one of the high-risk groups; they are listed so you can talk to them first.`);
  }
  a.used = f.usedColumns();
  a.assumptions.push(`${left.col.name} = ${left.yes} is read as "left".`, `Groups smaller than ${minN} people are ignored so a few cases can't look like a pattern.`);
  return a;
}

// ── engagement, productivity and quiet quitting ───────────────────────────

/** 0 to 100 from the engagement and satisfaction columns (each ranked, then averaged). */
export function engagementIndex(f: Frame, q = ''): { v: Float64Array; cols: Col[] } | null {
  let cols = [...f.findAll('engagement'), ...f.findAll('satisfaction')].filter((c, i, arr) => arr.indexOf(c) === i && finite(f.num(c)).length >= f.n * 0.3);
  // the columns the question lists, when it lists at least two of them
  const named = q ? mentioned(f, q, true).filter(c => cols.includes(c)) : [];
  if (named.length >= 2) cols = named;
  if (!cols.length) return null;
  const ranks = cols.map(c => percentRank(f.num(c)));
  const v = new Float64Array(f.n);
  for (let i = 0; i < f.n; i++) {
    let s = 0, n = 0;
    for (const r of ranks) if (isFinite(r[i])) { s += r[i]; n++; }
    v[i] = n ? Math.round((s / n) * 1000) / 10 : NaN;
  }
  f.note('engagement index', cols.map(c => c.name).join(', '));
  return { v, cols };
}

function lowMask(f: Frame, c: Col): (x: number) => boolean {
  const vals = finite(f.num(c)).sort((a, b) => a - b);
  const distinct = [...new Set(vals)];
  const med = quantile(vals, 0.5);
  if (distinct.length <= 5) { const top = distinct[distinct.length - 1]; return x => x < top && x <= med; }
  return x => x < med;
}

export function engagement(f: Frame, q: string): Analysis | Lacking {
  const idx = engagementIndex(f, q);
  const perf = f.use('productivity') ?? f.use('performance', { kinds: ['num'] });
  if (!idx || !perf) return lacking(f, 'engagement', 'Engagement and productivity', [...(!idx ? ['engagement or satisfaction scores'] : []), ...(!perf ? ['a productivity or performance measure'] : [])]);
  const a = base(f, 'engagement', 'Engagement and productivity', q);
  const p = f.num(perf);
  const { r, n } = correl(idx.v, p);
  const strength = Math.abs(r) < 0.1 ? 'almost no' : Math.abs(r) < 0.3 ? 'a weak' : Math.abs(r) < 0.5 ? 'a moderate' : 'a strong';
  a.headline = `The engagement index (built from ${list(idx.cols.map(c => c.name))}) has ${strength} ${r >= 0 ? 'positive' : 'negative'} link with ${perf.name} (correlation ${fmtNum(r, 2)} over ${n.toLocaleString('en-US')} people).`;
  // productivity by engagement quarter
  const bins = [0, 25, 50, 75, 100.01];
  const qRows: Cell[][] = [];
  for (let b = 0; b < 4; b++) {
    const sel: number[] = [];
    for (let i = 0; i < f.n; i++) if (isFinite(idx.v[i]) && idx.v[i] >= bins[b] && idx.v[i] < bins[b + 1] && isFinite(p[i])) sel.push(p[i]);
    qRows.push([['Lowest quarter', 'Second quarter', 'Third quarter', 'Highest quarter'][b], sel.length, r2(mean(sel))]);
  }
  a.tables.push({ title: 'Productivity by engagement', headers: ['Engagement', 'People', `Average ${perf.name}`], rows: qRows, formats: [undefined, '#,##0', '0.00'], chart: { label: 0, value: 2, type: 'column' } });
  const lo = qRows[0][2] as number, hi = qRows[3][2] as number;
  if (isFinite(lo) && isFinite(hi) && lo) a.findings.push(`The most engaged quarter averages ${fmtNum(hi)} on ${perf.name} against ${fmtNum(lo)} for the least engaged (${hi >= lo ? '+' : ''}${fmtPct((hi - lo) / Math.abs(lo), 0)}).`);
  // the other measures the question asks to compare with ("overtime, stock option level")
  if (perf) for (const c of mentioned(f, q).filter(c => c !== perf && !idx.cols.includes(c) && !c.virtual && !['engagement', 'satisfaction'].includes(f.conceptOf(c) ?? '') && (c.p.role === 'category' || c.p.role === 'flag' || c.p.role === 'bucket' || c.p.role === 'measure')).slice(0, 4)) {
    const groups = c.p.role === 'measure' && !c.p.binary && c.p.distinct > 6
      ? binsOf(f, c, 3).map(b => { const v = f.num(c); const ix: number[] = []; for (let i = 0; i < f.n; i++) if (isFinite(v[i]) && b.test(v[i])) ix.push(i); return { label: b.label, idx: ix }; })
      : groupBy(f, c).sort((x, z) => (isFinite(Number(x.label)) && isFinite(Number(z.label)) ? Number(x.label) - Number(z.label) : 0));
    const rows: Cell[][] = groups.filter(g => g.idx.length).map(g => [g.label, g.idx.length, r2(mean(g.idx.map(i => idx.v[i]))), r2(mean(g.idx.map(i => p[i])))]);
    if (rows.length < 2) continue;
    a.tables.push({ title: `Engagement index by ${c.name}`, headers: [c.name, 'People', 'Average engagement index', `Average ${perf.name}`], rows, formats: [undefined, '#,##0', '0.0', '0.00'], chart: { label: 0, value: 2, type: 'column' } });
    const sorted = rows.slice().sort((x, z) => (z[2] as number) - (x[2] as number));
    void sorted;
    a.findings.push(`By ${c.name}: engagement ${highLowSentence(rows.filter(r => typeof r[2] === 'number').map(r => ({ label: String(r[0]), value: r[2] as number })), v => fmtNum(v, 1))}.`);
  }
  // quiet quitting: long tenure, low engagement, low performance, still here
  const ten = f.use('tenure') ?? f.use('experience');
  const left = leftOf(f);
  const lowP = lowMask(f, perf);
  const t = ten ? f.num(ten) : null;
  const tMed = t ? median(t) : NaN;
  const eCut = quantile(finite(idx.v).sort((x, z) => x - z), 0.25);
  const who = whoCol(f);
  const dept = f.use('department') ?? f.use('role');
  const quiet: number[] = [];
  for (let i = 0; i < f.n; i++) {
    if (left && left.v[i] === 1) continue;
    if (!(idx.v[i] <= eCut) || !isFinite(p[i]) || !lowP(p[i])) continue;
    if (t && !(t[i] >= Math.max(tMed, 3))) continue;
    quiet.push(i);
  }
  const wt = who ? f.txt(who) : null;
  a.tables.push({
    title: 'Quiet quitting watch list', headers: [who?.name ?? 'Row', ...(dept ? [dept.name] : []), ...(ten ? [ten.name] : []), 'Engagement index', perf.name],
    rows: quiet.map(i => [wt ? wt[i] : `Row ${i + 1}`, ...(dept ? [f.txt(dept)[i]] : []), ...(t ? [t[i]] : []), idx.v[i], p[i]]),
    formats: [undefined, ...(dept ? [undefined] : []), ...(ten ? ['0'] : []), '0.0', '0.00'],
  });
  a.findings.push(`${plural(quiet.length, 'person', 'people')}${ten ? ` with ${ten.name} of ${fmtNum(Math.max(tMed, 3))} or more` : ''} ${quiet.length === 1 ? 'shows' : 'show'} the quiet quitting pattern: engagement in the bottom quarter and below-typical ${perf.name}.`);
  if (dept && quiet.length) {
    const rows: Cell[][] = groupBy(f, dept).map(g => {
      const qn = g.idx.filter(i => quiet.includes(i)).length;
      const { r: gr } = correl(idx.v, p, maskOf(f.n, g.idx));
      return [g.label, g.idx.length, qn, pctCell(qn / g.idx.length), r2(mean(g.idx.map(i => idx.v[i]))), r2(gr)];
    }).sort((x, z) => (z[3] as number) - (x[3] as number));
    a.tables.push({ title: `Quiet quitting by ${dept.name}`, headers: [dept.name, 'People', 'Quiet quitting', 'Share', 'Average engagement', 'Engagement vs performance'], rows, formats: [undefined, '#,##0', '#,##0', '0.0%', '0.0', '0.00'], chart: { label: 0, value: 3, type: 'bar' } });
    if (rows[0]) a.findings.push(`${rows[0][0]} has the highest share (${fmtPct(rows[0][3] as number, 0)}).`);
  }
  a.actions.push('Start with a one-to-one for everyone on the watch list: ask what changed, what would make work meaningful again, and agree one concrete goal.',
    'Refresh roles for long-tenured people (new projects, mentoring others, internal moves); boredom is a common cause.',
    'Re-run the engagement survey in a quarter and compare the same people.');
  a.used = f.usedColumns();
  a.assumptions.push('The engagement index ranks each person on every engagement or satisfaction column (0 is lowest, 100 is highest) and averages the ranks.', `"Long-tenured" means at or above the typical ${ten?.name ?? 'tenure'}, and at least 3.`);
  if (!ten) a.gaps.push('No tenure column was found, so everyone is considered for quiet quitting.');
  return a;
}

/** The rate of a yes/no outcome in every combination of two columns (measures are cut into thirds). */
function rateGrid(f: Frame, y: ArrayLike<number>, rowCol: Col, colCol: Col, minN: number): { headers: string[]; rows: Cell[][]; formats: (string | undefined)[]; chart: { label: number; value: number; also: number[]; type: 'heatmap'; why: string }; note: string } | null {
  const groupsOf = (c: Col) => c.p.role === 'measure' && !c.p.binary
    ? binsOf(f, c, 3).map(b => { const v = f.num(c); const idx: number[] = []; for (let i = 0; i < f.n; i++) if (isFinite(v[i]) && b.test(v[i])) idx.push(i); return { label: b.label, idx }; })
    : groupBy(f, c).slice(0, 8).sort((x, z) => levelOrder(x.label, z.label));
  const rs = groupsOf(rowCol), cs = groupsOf(colCol);
  if (rs.length < 2 || cs.length < 2 || rs.length > 8 || cs.length > 8) return null;
  const inCol = cs.map(g => maskOf(f.n, g.idx));
  const min = Math.max(5, Math.floor(minN / 2));
  const rows: Cell[][] = rs.map(r => [r.label, ...inCol.map(m => { let k = 0, n = 0; for (const i of r.idx) if (m[i] && isFinite(y[i])) { n++; k += y[i]; } return n >= min ? pctCell(k / n) : null; })]);
  if (rows.filter(r => r.slice(1).some(v => typeof v === 'number')).length < 2) return null;
  return {
    headers: [rowCol.name, ...cs.map(g => `${colCol.name}: ${g.label}`)], rows, formats: [undefined, ...cs.map(() => '0.0%')],
    chart: { label: 0, value: 1, also: cs.slice(1).map((_, k) => k + 2), type: 'heatmap', why: `A heatmap, because risk sits in combinations: each cell is the rate for people in that ${rowCol.name} and that ${colCol.name}, so the darkest cells are the groups to act on first. Blank cells have fewer than ${min} people.` },
    note: `Rate = people who left ÷ people in the cell.`,
  };
}

function maskOf(n: number, idx: number[]): Uint8Array { const m = new Uint8Array(n); for (const i of idx) m[i] = 1; return m; }

// ── diversity and pay equity ──────────────────────────────────────────────

export function payEquity(f: Frame, q: string): Analysis | Lacking {
  const wantsEth = /ethnic|race|minorit|caste/i.test(q);
  const grp = (wantsEth ? f.use('ethnicity') : undefined) ?? f.use('gender') ?? f.use('ethnicity');
  const pay = f.use('salary');
  if (!grp) return lacking(f, 'diversity', 'Diversity and pay equity', ['a gender or ethnicity column']);
  const a = base(f, 'diversity', 'Diversity and pay equity', q);
  const level = f.use('level') ?? f.use('role');
  const groups = groupBy(f, grp).slice(0, 5);
  const g0 = groups[0];
  // representation by level
  if (level) {
    const lv = groupBy(f, level).sort((x, z) => levelOrder(x.label, z.label));
    const gt = f.txt(grp);
    const rows: Cell[][] = lv.map(l => [l.label, l.idx.length, ...groups.map(g => pctCell(l.idx.filter(i => gt[i] === g.label).length / l.idx.length))]);
    a.tables.push({ title: `Diversity by ${level.name}`, headers: [level.name, 'People', ...groups.map(g => `% ${g.label}`)], rows, formats: [undefined, '#,##0', ...groups.map(() => '0.0%')], chart: { label: 0, value: 2, type: 'column' } });
    const minority = groups[1];
    if (minority && rows.length >= 2) {
      const first = rows[0][3] as number, last = rows[rows.length - 1][3] as number;
      a.findings.push(`${minority.label} make up ${fmtPct(first, 0)} at ${level.name} ${rows[0][0]} and ${fmtPct(last, 0)} at ${rows[rows.length - 1][0]}${Math.abs(first - last) > 0.05 ? `, so representation ${last < first ? 'thins out' : 'grows'} as roles get more senior` : ', about the same'}.`);
    }
  } else a.gaps.push('No job level, grade or role column, so representation is shown overall only.');
  // "gender, education field and marital status by job level and department": each trait across each named group
  const byAt = q.search(/\b(by|across|within|per|for\s+each)\b/i);
  if (byAt > 0) {
    const cats = (c: Col) => !c.virtual && (c.p.role === 'category' || c.p.role === 'bucket' || c.p.role === 'flag') && c.p.distinct <= 30;
    const traits = mentioned(f, q.slice(0, byAt)).filter(cats).filter(c => c !== grp).slice(0, 3);
    const over = mentioned(f, q.slice(byAt)).filter(cats).slice(0, 2);
    for (const t of traits) for (const d of over) {
      if (d === t || (d === level && t === grp)) continue;
      const vals = groupBy(f, t).slice(0, 6), tt = f.txt(t);
      const ds = groupBy(f, d).sort((x, z) => levelOrder(x.label, z.label));
      a.tables.push({ title: `${t.name} by ${d.name}`, headers: [d.name, 'People', ...vals.map(v => `% ${v.label}`)], rows: ds.map(g => [g.label, g.idx.length, ...vals.map(v => pctCell(g.idx.filter(i => tt[i] === v.label).length / g.idx.length))]), formats: [undefined, '#,##0', ...vals.map(() => '0.0%')], chart: { label: 0, value: 2, type: 'column' } });
    }
    if (!traits.length) for (const d of over.filter(d => d !== level && d !== grp)) {
      const gt = f.txt(grp), ds = groupBy(f, d);
      a.tables.push({ title: `${grp.name} by ${d.name}`, headers: [d.name, 'People', ...groups.map(g => `% ${g.label}`)], rows: ds.map(g => [g.label, g.idx.length, ...groups.map(x => pctCell(g.idx.filter(i => gt[i] === x.label).length / g.idx.length))]), formats: [undefined, '#,##0', ...groups.map(() => '0.0%')], chart: { label: 0, value: 2, type: 'column' } });
    }
  }
  const shares = groups.map(g => `${g.label} ${fmtPct(g.idx.length / f.n, 0)}`);
  a.headline = `The workforce is ${list(shares)}.`;
  // the mix year by year, rebuilt from joining and leaving dates
  const yv = /\byears?\b|yearly|annual|trend|over\s*time|stagnat|history|historic|composition/i.test(q) ? yearView(f, leftOf(f)?.v) : null;
  if (yv) {
    const gt = f.txt(grp);
    const rows: Cell[][] = yv.years.map(yr => { const act = yv.activeAt(yr); return [String(yr), act.length, ...groups.map(g => pctCell(act.length ? act.filter(i => gt[i] === g.label).length / act.length : NaN))] as Cell[]; }).filter(r => (r[1] as number) > 0);
    if (rows.length >= 2) {
      a.tables.push({ title: `${grp.name} mix by year`, headers: ['Year', 'Headcount', ...groups.map(g => `% ${g.label}`)], rows, formats: [undefined, '#,##0', ...groups.map(() => '0.0%')], chart: { label: 0, value: 2, type: 'line' } });
      const g1 = groups[1] ?? groups[0], col = groups.indexOf(g1) + 2;
      const firstV = rows[0][col] as number, lastV = rows[rows.length - 1][col] as number;
      const recent = rows.slice(-3).map(r => r[col] as number);
      const flat = Math.max(...recent) - Math.min(...recent) < 0.01;
      a.findings.unshift(`${g1.label} share of headcount moved from ${fmtPct(firstV)} in ${rows[0][0]} to ${fmtPct(lastV)} in ${rows[rows.length - 1][0]}${flat ? `, and has stalled over the last ${recent.length} years` : ''}.`);
      a.assumptions.push(`Headcount each year is everyone who had joined by then (${yv.hireCol.name}) and not yet left${yv.exitCol ? ` (${yv.exitCol.name})` : ''}.`);
    }
  }
  if (!pay) {
    a.gaps.push('No salary or pay column, so pay equity could not be checked.');
    a.used = f.usedColumns();
    return a;
  }
  const pv = f.num(pay);
  const avgOf = (idx: number[]) => mean(idx.map(i => pv[i]));
  const raw = groups.map(g => avgOf(g.idx));
  const other = groups[1];
  if (other) {
    const gap = (raw[0] - raw[1]) / raw[0];
    a.headline += ` On average ${other.label} earn ${fmtPct(Math.abs(gap), 1)} ${gap > 0 ? 'less' : 'more'} than ${g0.label} (${fmtMoney(raw[1])} against ${fmtMoney(raw[0])} ${pay.name}).`;
  }
  // like-for-like: same level, same performance, same tenure
  const perf = f.use('performance', { kinds: ['num'] });
  const ten = f.use('tenure') ?? f.use('experience');
  if (other) {
    const lvl = level ? f.txt(level) : null;
    const lvlKeys = level ? groupBy(f, level).map(g => g.label).slice(1, 25) : [];
    const gt = f.txt(grp);
    const X: number[][] = [], Y: number[] = [];
    const pn = perf ? f.num(perf) : null, tn = ten ? f.num(ten) : null;
    for (let i = 0; i < f.n; i++) {
      if (!(pv[i] > 0) || (gt[i] !== g0.label && gt[i] !== other.label)) continue;
      if (pn && !isFinite(pn[i])) continue;
      if (tn && !isFinite(tn[i])) continue;
      X.push([gt[i] === other.label ? 1 : 0, ...(pn ? [pn[i]] : []), ...(tn ? [tn[i]] : []), ...lvlKeys.map(k => (lvl![i] === k ? 1 : 0))]);
      Y.push(Math.log(pv[i]));
    }
    // when the controls already pin down the group (each rating held by one gender only, say), the
    // two cannot be told apart and the fitted gap is noise: check that first
    const tangled = (() => {
      if (X.length <= 30 || X[0].length < 2) return false;
      const g = X.map(r => r[0]), rest = X.map(r => r.slice(1));
      const bg = ols(rest, g);
      if (!bg) return true;
      const gm = mean(g);
      let ss = 0, sr = 0;
      for (let i = 0; i < g.length; i++) { const fit = bg[0] + rest[i].reduce((t, v, k) => t + v * bg[k + 1], 0); sr += (g[i] - fit) ** 2; ss += (g[i] - gm) ** 2; }
      return !ss || sr / ss < 0.01;
    })();
    if (tangled) a.gaps.push(`A like-for-like pay comparison is not possible: ${grp.name} lines up almost exactly with ${list([level?.name, perf?.name, ten?.name].filter(Boolean) as string[])}, so their effects cannot be separated.`);
    const b = X.length > 30 && !tangled ? ols(X, Y) : null;
    if (b && Number.isFinite(b[1])) {
      const adj = Math.exp(b[1]) - 1;
      const controls = [level?.name, perf?.name, ten?.name].filter(Boolean) as string[];
      a.findings.push(`Comparing like with like${controls.length ? ` (same ${list(controls)})` : ''}, ${other.label} are paid ${fmtPct(Math.abs(adj), 1)} ${adj < 0 ? 'less' : 'more'} than ${g0.label}. ${Math.abs(adj) < 0.02 ? 'That is within normal variation, so pay looks equitable once role and performance are counted.' : Math.abs(adj) < 0.05 ? 'That is a small gap worth watching.' : 'That gap is not explained by role or performance and should be reviewed.'}`);
      if (Math.abs(adj) >= 0.02) a.actions.push(`Run a pay review for ${adj < 0 ? other.label : g0.label} employees whose pay sits below peers at the same ${level?.name ?? 'level'} and rating, and budget to close the gap.`);
    }
  }
  if (level) {
    const lv = groupBy(f, level).sort((x, z) => levelOrder(x.label, z.label));
    const gt = f.txt(grp);
    const rows: Cell[][] = lv.map(l => {
      const avgs = groups.slice(0, 2).map(g => avgOf(l.idx.filter(i => gt[i] === g.label)));
      return [l.label, ...avgs.map(v => (isFinite(v) ? Math.round(v) : null)), avgs[1] !== undefined && isFinite(avgs[0]) && isFinite(avgs[1]) ? pctCell((avgs[1] - avgs[0]) / avgs[0]) : null];
    });
    a.tables.push({ title: `Pay by ${grp.name} and ${level.name}`, headers: [level.name, ...groups.slice(0, 2).map(g => `Average ${pay.name} (${g.label})`), 'Gap'], rows, formats: [undefined, '#,##0', '#,##0', '0.0%'], chart: { label: 0, value: rows[0]?.length ? rows[0].length - 1 : 1, type: 'column' } });
    const worst = rows.filter(r => typeof r[r.length - 1] === 'number').sort((x, z) => Math.abs(z[z.length - 1] as number) - Math.abs(x[x.length - 1] as number))[0];
    if (worst && Math.abs(worst[worst.length - 1] as number) > 0.05) a.findings.push(`The widest gap is at ${level.name} ${worst[0]}: ${fmtPct(Math.abs(worst[worst.length - 1] as number), 0)}.`);
  }
  // the pay equity heatmap: the gap between the two groups for the same job and the same rating
  const job = f.use('role') ?? level;
  if (other && job && perf) {
    const pn = f.num(perf), gt = f.txt(grp);
    const pr = [...new Set(finite(pn))].sort((x, z) => x - z);
    const jobs = groupBy(f, job).slice(0, 20);
    if (pr.length >= 2 && pr.length <= 7 && jobs.length >= 2) {
      const cell = (idx: number[]) => {
        const a0 = idx.filter(i => gt[i] === g0.label), a1 = idx.filter(i => gt[i] === other.label);
        if (a0.length < 3 || a1.length < 3) return null;
        const m0 = avgOf(a0), m1 = avgOf(a1);
        return isFinite(m0) && isFinite(m1) && m0 ? pctCell((m1 - m0) / m0) : null;
      };
      const rows: Cell[][] = jobs.map(j => [j.label, ...pr.map(r => cell(j.idx.filter(i => pn[i] === r))), cell(j.idx)]);
      const filled = rows.filter(r => r.slice(1).some(v => typeof v === 'number'));
      if (filled.length >= 2) {
        a.tables.push({
          title: `Pay equity heatmap: ${other.label} vs ${g0.label} by ${job.name} and ${perf.name}`,
          headers: [job.name, ...pr.map(r => `${perf.name} ${fmtNum(r)}`), 'All ratings'], rows: filled,
          formats: [undefined, ...pr.map(() => '0.0%'), '0.0%'],
          chart: { label: 0, value: 1, also: pr.map((_, k) => k + 2), type: 'heatmap', why: `A heatmap, because pay equity has to be judged like for like: each cell compares ${other.label} with ${g0.label} in the same ${job.name} with the same ${perf.name}. Red means ${other.label} are paid less, blue more; blank cells have fewer than 3 people on a side.` },
          note: `Each cell is (average ${pay.name} of ${other.label} minus that of ${g0.label}) divided by that of ${g0.label}.`,
        });
        // asked about pay rather than the mix: the heatmap leads
        if (/pay|salar|compensat|equit|earn/i.test(q) && !/divers|represent|mix|composition/i.test(q)) a.tables.unshift(a.tables.pop()!);
        const cells = filled.flatMap(r => pr.map((rt, k) => ({ job: r[0], rt, v: r[k + 1] }))).filter(x => typeof x.v === 'number') as { job: Cell; rt: number; v: number }[];
        const worst = cells.sort((x, z) => x.v - z.v)[0];
        if (worst && worst.v < -0.05) a.findings.push(`The heatmap's biggest like-for-like gap: ${other.label} ${job.name === level?.name ? `at ${job.name} ${worst.job}` : `working as ${worst.job}`} with ${perf.name} ${fmtNum(worst.rt)} are paid ${fmtPct(-worst.v, 1)} less than ${g0.label} in the same position.`);
      }
    }
  }
  if (perf) {
    const pn = f.num(perf);
    const pr = [...new Set(finite(pn))].sort((x, z) => x - z);
    if (pr.length <= 7) {
      const rows: Cell[][] = pr.map(r => [r, ...groups.slice(0, 2).map(g => { const v = avgOf(g.idx.filter(i => pn[i] === r)); return isFinite(v) ? Math.round(v) : null; })]);
      a.tables.push({ title: `Pay by ${perf.name} and ${grp.name}`, headers: [perf.name, ...groups.slice(0, 2).map(g => `Average ${pay.name} (${g.label})`)], rows, formats: ['0', '#,##0', '#,##0'] });
    }
  }
  a.actions.push('Track representation at each level every quarter and set hiring and promotion goals where a group thins out.', 'Publish pay bands per level so pay decisions can be checked.');
  a.used = f.usedColumns();
  a.assumptions.push('"Like with like" uses a regression on the logarithm of pay, so the gap reads as a percentage.');
  return a;
}

function levelOrder(a: string, b: string): number {
  const na = parseFloat(a.replace(/[^\d.]/g, '')), nb = parseFloat(b.replace(/[^\d.]/g, ''));
  if (isFinite(na) && isFinite(nb) && na !== nb) return na - nb;
  return a.localeCompare(b);
}

// ── performance against pay and promotion ─────────────────────────────────

export function payVsPerformance(f: Frame, q: string): Analysis | Lacking {
  const perf = f.use('performance', { kinds: ['num'] }) ?? f.use('productivity');
  const pay = f.use('salary') ?? f.use('bonus') ?? f.use('salaryHike');
  if (!perf || !pay) return lacking(f, 'payfit', 'Performance and pay', [...(!perf ? ['a performance rating'] : []), ...(!pay ? ['a salary, bonus or pay rise column'] : [])]);
  const a = base(f, 'payfit', 'Performance and pay alignment', q);
  const peer = f.use('level') ?? f.use('role');
  const pn = f.num(perf), pv = f.num(pay);
  const payR = percentRank(pv, peer ? f.txt(peer) : undefined);
  const perfR = percentRank(pn);
  const vals = [...new Set(finite(pn))].sort((x, z) => x - z);
  const top = vals[vals.length - 1], bottom = vals[0];
  const few = vals.length <= 5;
  const isHigh = (i: number) => (few ? pn[i] === top : perfR[i] >= 0.75);
  const isLow = (i: number) => (few ? pn[i] === bottom && top !== bottom : perfR[i] <= 0.25);
  const promo = f.use('promotion');
  const prv = promo ? f.num(promo) : null;
  const hike = pay.name !== f.find('salaryHike')?.name ? f.use('salaryHike') : undefined;
  const hv = hike ? f.num(hike) : null;
  const under: number[] = [], over: number[] = [];
  for (let i = 0; i < f.n; i++) {
    if (!isFinite(pn[i]) || !isFinite(payR[i])) continue;
    if (isHigh(i) && payR[i] <= 0.25) under.push(i);
    if (isLow(i) && payR[i] >= 0.75) over.push(i);
  }
  const { r } = correl(pn, pv);
  a.headline = `${plural(under.length, 'high performer')} ${under.length === 1 ? 'is' : 'are'} paid in the bottom quarter of their ${peer ? peer.name : 'peers'}, and ${plural(over.length, 'low performer')} in the top quarter. ${perf.name} and ${pay.name} have a correlation of ${fmtNum(r, 2)}${Math.abs(r) < 0.15 ? ', so pay barely follows performance' : ''}.`;
  const dept = f.use('department') ?? (peer && f.find('role')?.name !== peer.name ? f.use('role') : undefined) ?? peer;
  if (dept) {
    const us = new Set(under), os = new Set(over);
    const rows: Cell[][] = groupBy(f, dept).map(g => {
      const highs = g.idx.filter(isHigh);
      const u = g.idx.filter(i => us.has(i)).length, o = g.idx.filter(i => os.has(i)).length;
      return [g.label, g.idx.length, u, o, pctCell((u + o) / g.idx.length),
        prv ? r2(mean(highs.map(i => prv[i]))) : null, prv ? r2(mean(g.idx.filter(i => !isHigh(i)).map(i => prv[i]))) : null,
        hv ? r2(mean(highs.map(i => hv[i]))) : null, r2(correl(pn, pv, maskOf(f.n, g.idx)).r)];
    }).sort((x, z) => (z[4] as number) - (x[4] as number));
    const keep = [0, 1, 2, 3, 4, ...(prv ? [5, 6] : []), ...(hv ? [7] : []), 8];
    const headers = [dept.name, 'People', 'High performers underpaid', 'Low performers overpaid', 'Mismatch rate', `${promo?.name ?? ''} (high performers)`, `${promo?.name ?? ''} (others)`, `Average ${hike?.name ?? ''} (high performers)`, `${perf.name} vs ${pay.name}`];
    const formats = [undefined, '#,##0', '#,##0', '#,##0', '0.0%', '0.0', '0.0', '0.0', '0.00'];
    a.tables.push({ title: `Mismatches by ${dept.name}`, headers: keep.map(k => headers[k]), rows: rows.map(rw => keep.map(k => rw[k])), formats: keep.map(k => formats[k]), chart: { label: 0, value: 4, type: 'bar' } });
    if (rows[0]) a.findings.push(`${rows[0][0]} has the most mismatches: ${fmtPct(rows[0][4] as number, 0)} of its people are paid out of line with their rating.`);
    if (prv) {
      const slow = rows.filter(rw => typeof rw[5] === 'number' && typeof rw[6] === 'number' && (rw[5] as number) > (rw[6] as number) + 0.3);
      if (slow.length) a.findings.push(`In ${list(slow.slice(0, 3).map(rw => String(rw[0])))}, high performers have waited longer since their last promotion than everyone else.`);
    }
  }
  if (hv) {
    const rh = correl(pn, hv).r;
    a.findings.push(`${hike!.name} ${Math.abs(rh) < 0.15 ? 'hardly follows' : rh > 0 ? 'follows' : 'runs against'} ${perf.name} (correlation ${fmtNum(rh, 2)}).`);
  }
  const who = whoCol(f);
  const wt = who ? f.txt(who) : null;
  const list2 = [...under.map(i => [i, 'High performer, low pay'] as const), ...over.map(i => [i, 'Low performer, high pay'] as const)];
  a.tables.push({
    title: 'Pay mismatches', headers: [who?.name ?? 'Row', 'Issue', ...(peer ? [peer.name] : []), perf.name, pay.name, 'Pay rank among peers', ...(promo ? [promo.name] : [])],
    rows: list2.map(([i, why]) => [wt ? wt[i] : `Row ${i + 1}`, why, ...(peer ? [f.txt(peer)[i]] : []), pn[i], pv[i], pctCell(payR[i]), ...(prv ? [prv[i]] : [])]),
    formats: [undefined, undefined, ...(peer ? [undefined] : []), '0.0', '#,##0', '0%'],
  });
  a.actions.push('Review every "high performer, low pay" case in the next pay cycle; they are the people most likely to be hired away.',
    'For "low performer, high pay" cases, set clear goals before the next raise rather than cutting pay.',
    ...(prv ? ['Set a rule of thumb: any top-rated person without a promotion in 3 or more years gets a career conversation.'] : []));
  a.used = f.usedColumns();
  a.assumptions.push(`"High performer" means ${few ? `${perf.name} = ${fmtNum(top)}` : `the top quarter on ${perf.name}`}; pay is ranked ${peer ? `within each ${peer.name}` : 'across everyone'} so roles are compared fairly.`);
  return a;
}

// ── training payback ───────────────────────────────────────────────────────

export function trainingRoi(f: Frame, q: string): Analysis | Lacking {
  const tr = f.use('training');
  const perf = f.use('performance', { kinds: ['num'] }) ?? f.use('productivity');
  if (!tr || !perf) return lacking(f, 'training', 'Training impact', [...(!tr ? ['training hours or sessions'] : []), ...(!perf ? ['a performance or productivity measure'] : [])]);
  const a = base(f, 'training', 'Training impact', q);
  const tv = f.num(tr), pv = f.num(perf);
  const { r, n } = correl(tv, pv);
  const bins = binsOf(f, tr, 4);
  const rows: Cell[][] = bins.map(b => {
    const sel: number[] = [];
    for (let i = 0; i < f.n; i++) if (isFinite(tv[i]) && b.test(tv[i]) && isFinite(pv[i])) sel.push(pv[i]);
    return [b.label, sel.length, r2(mean(sel))];
  });
  a.tables.push({ title: `${perf.name} by ${tr.name}`, headers: [tr.name, 'People', `Average ${perf.name}`], rows, formats: [undefined, '#,##0', '0.00'], chart: { label: 0, value: 2, type: 'column' } });
  const first = rows[0]?.[2] as number, last = rows[rows.length - 1]?.[2] as number;
  a.headline = `${Math.abs(r) < 0.1 ? `${tr.name} shows almost no link with ${perf.name}` : `More ${tr.name} goes with ${r > 0 ? 'higher' : 'lower'} ${perf.name}`} (correlation ${fmtNum(r, 2)} over ${n.toLocaleString('en-US')} people).`;
  if (isFinite(first) && isFinite(last) && first) a.findings.push(`People with the most training average ${fmtNum(last)} against ${fmtNum(first)} for the least (${last >= first ? '+' : ''}${fmtPct((last - first) / Math.abs(first), 1)}).`);
  // lots of training, below-average results
  const tCut = quantile(finite(tv).sort((x, z) => x - z), 0.75);
  const pAvg = mean(pv);
  const who = whoCol(f);
  const wt = who ? f.txt(who) : null;
  const dept = f.use('department') ?? f.use('role');
  const flagged: number[] = [];
  for (let i = 0; i < f.n; i++) if (tv[i] >= tCut && tv[i] > 0 && pv[i] < pAvg) flagged.push(i);
  a.tables.push({ title: 'High training, low performance', headers: [who?.name ?? 'Row', ...(dept ? [dept.name] : []), tr.name, perf.name], rows: flagged.map(i => [wt ? wt[i] : `Row ${i + 1}`, ...(dept ? [f.txt(dept)[i]] : []), tv[i], pv[i]]) });
  a.findings.push(`${plural(flagged.length, 'person', 'people')} had ${tr.name} of ${fmtNum(tCut)} or more but ${perf.name} below the average of ${fmtNum(pAvg)}.`);
  if (dept) {
    const drows: Cell[][] = groupBy(f, dept).map(g => [g.label, g.idx.length, r2(mean(g.idx.map(i => tv[i]))), r2(mean(g.idx.map(i => pv[i]))), r2(correl(tv, pv, maskOf(f.n, g.idx)).r)]).sort((x, z) => ((z[4] as number) ?? 0) - ((x[4] as number) ?? 0));
    a.tables.push({ title: `Training impact by ${dept.name}`, headers: [dept.name, 'People', `Average ${tr.name}`, `Average ${perf.name}`, 'Training vs performance'], rows: drows, formats: [undefined, '#,##0', '0.0', '0.00', '0.00'], chart: { label: 0, value: 4, type: 'bar' } });
    const best = drows.find(d => typeof d[4] === 'number');
    if (best && (best[4] as number) > 0.15) a.findings.push(`Training pays off most in ${best[0]} (correlation ${fmtNum(best[4] as number, 2)}).`);
  }
  const cost = f.use('trainingCost');
  if (cost) a.findings.push(`Total ${cost.name}: ${fmtMoney(mean(f.num(cost)) * f.n)}.`);
  a.actions.push('Ask managers of the flagged people whether the training matched the job; switch them to on-the-job coaching if not.',
    'Measure performance before and after each course, so next year the payback can be measured per course.');
  a.used = f.usedColumns();
  a.assumptions.push(`${tr.name} is read as last year's training and ${perf.name} as current performance.`, 'A correlation shows the two move together; it does not prove training caused the change.');
  return a;
}

// ── what if ─────────────────────────────────────────────────────────────────

export interface Change { pct: number; points: boolean; up: boolean }

/** "rises by 10%", "drops 5 points", "doubles" */
export function parseChange(q: string): Change | null {
  const s = q.toLowerCase();
  const up = /\b(ris(e|es|ing)|increas\w*|grow\w*|go(es)?\s+up|jump\w*|climb\w*|doubl\w*|higher|more|up\s+by|add\w*|rais\w*|boost\w*)\b/.test(s);
  const down = /\b(fall\w*|drop\w*|decreas\w*|declin\w*|go(es)?\s+down|reduc\w*|cut\w*|lower|less|fewer|shrink\w*|halv\w*|down\s+by)\b/.test(s);
  if (/\bdoubl/.test(s)) return { pct: 1, points: false, up: true };
  if (/\bhalv/.test(s)) return { pct: 0.5, points: false, up: false };
  const m = /(\d+(?:\.\d+)?)\s*(%|percent|per\s*cent|pct|percentage\s*points?|points?|pp)\b/.exec(s) ?? /(\d+(?:\.\d+)?)\s*%/.exec(s);
  if (!m) return null;
  const points = /point|pp/.test(m[2] ?? '');
  return { pct: parseFloat(m[1]) / 100, points, up: up || !down };
}

/** a value in a text column that the question mentions ("in Sales", "for Research") */
export function segmentIn(f: Frame, q: string, skip: Col[] = []): { col: Col; value: string } | null {
  const s = ` ${q.toLowerCase().replace(/[^a-z0-9&\- ]+/g, ' ')} `;
  let best: { col: Col; value: string; score: number } | null = null;
  for (const c of f.cols) {
    if (skip.includes(c) || !(c.p.role === 'category' || c.p.role === 'flag' || c.p.role === 'bucket' || c.p.role === 'entity')) continue;
    for (const t of c.p.top.length < c.p.distinct ? groupBy(f, c).slice(0, 300).map(g => g.label) : c.p.top.map(t => t.label)) {
      const v = t.toLowerCase();
      if (v.length < 2 || /^(yes|no|y|n|true|false|1|0)$/.test(v)) continue;
      const at = s.indexOf(` ${v} `);
      if (at < 0) continue;
      const before = s.slice(Math.max(0, at - 6), at);
      const score = v.length + (/\b(in|for|of|at)\s*$/.test(before) ? 10 : 0) + (c.p.role === 'category' ? 3 : 0);
      if (!best || score > best.score) best = { col: c, value: t, score };
    }
  }
  return best ? { col: best.col, value: best.value } : null;
}

export function whatIfAttrition(f: Frame, q: string): Analysis | Lacking {
  const left = leftOf(f);
  if (!left) return lacking(f, 'whatif', 'What-if: attrition', ['a column saying who left']);
  const ch = parseChange(q) ?? { pct: 0.1, points: false, up: true };
  const a = base(f, 'whatif', 'What-if: attrition', q);
  const seg = segmentIn(f, q, [left.col]);
  const dept = seg?.col ?? f.use('department') ?? f.use('role');
  const st = seg ? f.txt(seg.col) : null;
  const inSeg = (i: number) => !seg || st![i].toLowerCase() === seg.value.toLowerCase();
  let n = 0, k = 0;
  for (let i = 0; i < f.n; i++) if (inSeg(i) && isFinite(left.v[i])) { n++; k += left.v[i]; }
  const rate = n ? k / n : 0;
  const sign = ch.up ? 1 : -1;
  const relRate = Math.max(0, Math.min(1, rate * (1 + sign * ch.pct)));
  const ptRate = Math.max(0, Math.min(1, rate + sign * ch.pct));
  const newRate = ch.points ? ptRate : relRate;
  const extra = Math.round((newRate - rate) * n);
  const where = seg ? `${seg.col.name} ${seg.value}` : 'the whole company';
  a.headline = `${where[0].toUpperCase()}${where.slice(1)} has ${plural(n, 'person', 'people')} and ${fmtPct(rate)} attrition today. If it ${ch.up ? 'rises' : 'falls'} ${ch.points ? `by ${fmtNum(ch.pct * 100)} points` : `by ${fmtPct(ch.pct, 0)}`} to ${fmtPct(newRate)}, that is about ${plural(Math.abs(extra), 'person', 'people')} ${extra >= 0 ? 'more' : 'fewer'} leaving.`;
  if (!ch.points) a.assumptions.push(`"${fmtPct(ch.pct, 0)}" is read as a relative change (${fmtPct(rate)} to ${fmtPct(relRate)}). As ${fmtNum(ch.pct * 100)} percentage points it would be ${fmtPct(ptRate)} and about ${plural(Math.abs(Math.round((ptRate - rate) * n)), 'person', 'people')}.`);
  // workforce composition before and after
  if (dept) {
    const groups = groupBy(f, dept);
    const active = groups.map(g => g.idx.filter(i => left.v[i] === 0).length);
    const totalA = active.reduce((x, z) => x + z, 0);
    const after = groups.map((g, gi) => active[gi] - (seg && g.label.toLowerCase() === seg.value.toLowerCase() ? extra : seg ? 0 : Math.round(extra * active[gi] / Math.max(1, totalA))));
    const totalB = after.reduce((x, z) => x + z, 0);
    a.tables.push({
      title: 'Workforce after the change', headers: [dept.name, 'Headcount now', 'Share now', 'Headcount after', 'Share after', 'Change'],
      rows: groups.map((g, gi) => [g.label, active[gi], pctCell(active[gi] / Math.max(1, totalA)), after[gi], pctCell(after[gi] / Math.max(1, totalB)), after[gi] - active[gi]]),
      formats: [undefined, '#,##0', '0.0%', '#,##0', '0.0%', '#,##0'], chart: { label: 0, value: 3, type: 'column' },
    });
  }
  // cost of replacing the extra leavers: the cost per leaver the question gives ("at 25,000 per leaver"), else half a year's pay
  const given = /(?:\$|₹|£|€|rs\.?\s*|inr\s*|usd\s*)?(\d[\d,]*(?:\.\d+)?)\s*(k|thousand|lakh|m|million)?\s*(?:\$|₹|£|€|rs|inr|usd)?\s*(?:per|each|a|for\s+each|for\s+every)\s+(?:leaver|departure|exit|person|employee|head|hire|replacement|resignation)/i.exec(q)
    ?? /(?:cost|costs|costing)\s+(?:per|of\s+(?:a|each|one))\s+(?:leaver|departure|exit|person|employee|replacement)\s*(?:is|of|=|at|:)?\s*(?:\$|₹|£|€|rs\.?\s*)?(\d[\d,]*(?:\.\d+)?)\s*(k|thousand|lakh|m|million)?/i.exec(q);
  const perLeaver = given ? Number(given[1].replace(/,/g, '')) * ({ k: 1e3, thousand: 1e3, lakh: 1e5, m: 1e6, million: 1e6 }[(given[2] ?? '').toLowerCase()] ?? 1) : 0;
  const pay = f.use('salary');
  if (perLeaver > 0) {
    const cost = Math.abs(extra) * perLeaver;
    a.findings.push(`At ${fmtMoney(perLeaver)} per leaver, ${plural(Math.abs(extra), 'person', 'people')} ${extra >= 0 ? 'more' : 'fewer'} leaving would ${extra >= 0 ? 'cost' : 'save'} about ${fmtMoney(cost)}.`);
    a.tables.push({ title: 'Cost estimate', headers: ['Item', 'Value'], rows: [['People in scope', n], ['Attrition now', pctCell(rate)], ['Attrition after', pctCell(newRate)], ['Extra leavers', extra], ['Cost per leaver (as given)', perLeaver], ['Total cost', Math.round(extra * perLeaver)]], formats: [undefined, '#,##0.##'] });
    a.assumptions.push(`The cost per leaver is the ${fmtMoney(perLeaver)} given in the question.`);
  } else if (pay) {
    const pv = f.num(pay);
    const avg = mean(Array.from({ length: f.n }, (_, i) => (inSeg(i) ? pv[i] : NaN)));
    const monthly = /month|mthly|per\s*month|pm\b/i.test(pay.name) || (avg > 0 && avg < 30000 && !/annual|year|ctc|lpa/i.test(pay.name) && median(pv) < 30000 && /income|salary|rate/i.test(pay.name));
    const annual = monthly ? avg * 12 : avg;
    const cost = Math.abs(extra) * annual * 0.5;
    a.findings.push(`Replacing ${plural(Math.abs(extra), 'person', 'people')} at about half a year's pay each (${fmtMoney(annual)} average yearly pay) would ${extra >= 0 ? 'cost' : 'save'} about ${fmtMoney(cost)}.`);
    a.tables.push({ title: 'Cost estimate', headers: ['Item', 'Value'], rows: [['People in scope', n], ['Attrition now', pctCell(rate)], ['Attrition after', pctCell(newRate)], ['Extra leavers', extra], ['Average yearly pay', Math.round(annual)], ['Replacement cost per leaver (50% of yearly pay)', Math.round(annual * 0.5)], ['Total cost', Math.round(extra * annual * 0.5)]], formats: [undefined, '#,##0.##'] });
    a.assumptions.push(`Replacing someone is assumed to cost half a year's pay (hiring, onboarding and lost output); studies put it between a third and twice yearly pay.${monthly ? ` ${pay.name} is read as monthly pay.` : ''}`);
  } else a.gaps.push('No pay column, so the cost could not be estimated.');
  a.actions.push('Use the attrition risk answer to see which groups would drive the rise, and act there first.');
  a.used = f.usedColumns();
  return a;
}

// ── what-if on the workforce mix and on a lever like pay rises ───────────

/** "How would gender balance shift if half of new hires were women?" from today's mix, each group's attrition and a stated hiring split. */
export function whatIfMix(f: Frame, q: string): Analysis | Lacking {
  const wantsEth = /ethnic|race|minorit|caste/i.test(q);
  const grp = mentioned(f, q).find(c => c.p.role === 'category' && c.p.distinct <= 8 && !c.virtual) ?? (wantsEth ? f.use('ethnicity') : undefined) ?? f.use('gender') ?? f.use('ethnicity');
  if (!grp) return lacking(f, 'whatif', 'What-if: workforce mix', ['a gender, ethnicity or similar group column']);
  const left = leftOf(f);
  const a = base(f, 'whatif', `What-if: ${grp.name} mix`, q);
  f.note('group', grp.name);
  const groups = groupBy(f, grp).slice(0, 6);
  const active = groups.map(g => g.idx.filter(i => !left || left.v[i] !== 1));
  const now = active.map(x => x.length), total = now.reduce((s, x) => s + x, 0);
  // each group keeps leaving at its own historical rate
  const rate = groups.map(g => { if (!left) return 0; let k = 0, n = 0; for (const i of g.idx) if (isFinite(left.v[i])) { n++; k += left.v[i]; } return n ? k / n : 0; });
  // hires: the stated number or share of headcount, else the yearly average from joining dates, else 15% of headcount
  const yv = yearView(f, left?.v);
  const avgHires = yv ? Math.round(mean(yv.years.slice(-5).map(y => yv.joined.get(y)!))) : NaN;
  const nHire = /(\d[\d,]*)\s*(new\s*)?(hires|joiners|recruits|people|employees)/i.exec(q);
  const hires = nHire ? parseInt(nHire[1].replace(/,/g, ''), 10) : isFinite(avgHires) && avgHires > 0 ? avgHires : Math.round(total * 0.15);
  // the hiring split: "50% women", "half of hires are female", else today's split of recent joiners or 50/50 for two groups
  const shareFor = (label: string) => {
    const l = label.toLowerCase(), alias = /^f(emale)?$|wom[ae]n/.test(l) ? '(women|woman|female|females)' : /^m(ale)?$|\bm[ae]n\b/.test(l) ? '(men|man|male|males)' : label.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    const m = new RegExp(`(\\d+(?:\\.\\d+)?)\\s*%\\s*(?:of\\s*(?:new\\s*)?hires\\s*(?:are|being)?\\s*)?${alias}|${alias}\\D{0,20}?(\\d+(?:\\.\\d+)?)\\s*%`, 'i').exec(q);
    if (m) return parseFloat(m[1] ?? m[3]) / 100;
    if (new RegExp(`half\\D{0,25}${alias}|${alias}\\D{0,25}half`, 'i').test(q)) return 0.5;
    return NaN;
  };
  let split = groups.map(g => shareFor(g.label));
  const stated = split.filter(isFinite);
  if (stated.length) {
    const rest = Math.max(0, 1 - stated.reduce((s, x) => s + x, 0)), open = split.filter(x => !isFinite(x)).length;
    split = split.map((x, k) => (isFinite(x) ? x : open ? rest * (now[k] / Math.max(1, groups.filter((_, j) => !isFinite(split[j])).reduce((s, _, j2) => s + now[j2], 0))) : 0));
  } else split = groups.length === 2 ? [0.5, 0.5] : groups.map(() => 1 / groups.length);
  const leave = groups.map((_, k) => Math.round(now[k] * rate[k]));
  const join = groups.map((_, k) => Math.round(hires * split[k]));
  const after = groups.map((_, k) => now[k] - leave[k] + join[k]);
  const totalAfter = after.reduce((s, x) => s + x, 0);
  a.tables.push({
    title: `${grp.name} mix after one year`, headers: [grp.name, 'Headcount now', 'Share now', 'Expected to leave', 'New hires', 'Headcount after', 'Share after', 'Change in share'],
    rows: groups.map((g, k) => [g.label, now[k], pctCell(now[k] / Math.max(1, total)), leave[k], join[k], after[k], pctCell(after[k] / Math.max(1, totalAfter)), pctCell(after[k] / Math.max(1, totalAfter) - now[k] / Math.max(1, total))]),
    formats: [undefined, '#,##0', '0.0%', '#,##0', '#,##0', '#,##0', '0.0%', '0.0%'], chart: { label: 0, value: 2, also: [6], type: 'column' },
  });
  const g1 = groups.length > 1 ? 1 : 0;
  a.headline = `Under these assumptions ${groups[g1].label} would go from ${fmtPct(now[g1] / Math.max(1, total))} to ${fmtPct(after[g1] / Math.max(1, totalAfter))} of the workforce in a year (${plural(hires, 'hire')}, ${list(groups.map((g, k) => `${fmtPct(split[k], 0)} ${g.label}`))}).`;
  // the hiring split that would bring the smaller group to parity, if any
  if (groups.length === 2 && left) {
    const need = (totalAfter / 2 - (now[g1] - leave[g1])) / Math.max(1, hires);
    a.findings.push(need <= 1 ? `To reach an even split in one year, about ${fmtPct(Math.max(0, need), 0)} of new hires would need to be ${groups[g1].label}.` : `Even hiring only ${groups[g1].label} would not reach an even split in one year at this hiring volume.`);
  }
  if (left) a.findings.push(`Leaving rates used: ${list(groups.map((g, k) => `${g.label} ${fmtPct(rate[k])}`))}, taken from who has left so far.`);
  a.assumptions.push('This is an illustration from stated assumptions, not a forecast: the data holds no hiring plan.', `Hires: ${plural(hires, 'person', 'people')} in the year${nHire ? ' (from the question)' : isFinite(avgHires) && avgHires > 0 ? `, the yearly average of recent joiners (${yv!.hireCol.name})` : ', assumed at 15% of headcount'}. Hiring split: ${stated.length ? 'from the question' : 'assumed even'}.`);
  a.actions.push(`Set a hiring target for ${groups[g1].label} share and review it every quarter against this baseline.`, 'Check that leaving rates are not higher for one group; fixing that is cheaper than hiring to make up for it.');
  a.used = f.usedColumns();
  return a;
}

/** "If pay rises go up by 2 points, how many more people stay?" from how leaving moves with that number today. */
export function whatIfLever(f: Frame, q: string): Analysis | Lacking {
  const left = leftOf(f);
  if (!left) return lacking(f, 'whatif', 'What-if', ['a column saying who left']);
  const lever = mentioned(f, q).find(c => c !== left.col && c.p.role === 'measure' && !c.p.binary && !c.virtual);
  if (!lever) return whatIfAttrition(f, q);
  const ch = parseChange(q);
  const x = f.num(lever), y = left.v;
  const X: number[][] = [], Y: number[] = [];
  for (let i = 0; i < f.n; i++) if (isFinite(x[i]) && isFinite(y[i])) { X.push([x[i]]); Y.push(y[i]); }
  const b = ols(X, Y);
  if (!b) return whatIfAttrition(f, q);
  const n = Y.length, rate = mean(Y);
  const sd = Math.sqrt(mean(X.map(r => (r[0] - mean(X.map(z => z[0]))) ** 2)));
  // the change: as stated, else one standard step of the lever
  const avgX = mean(X.map(r => r[0]));
  const delta = ch ? (ch.points || Math.abs(avgX) < 1.5 ? ch.pct * 100 * (Math.abs(avgX) < 1.5 ? 0.01 : 1) : avgX * ch.pct) * (ch.up ? 1 : -1) : sd;
  const newRate = Math.max(0, Math.min(1, rate + b[1] * delta));
  const diff = Math.round((rate - newRate) * n);
  const a = base(f, 'whatif', `What-if: ${lever.name}`, q);
  f.note('lever', lever.name);
  const { r } = correl(x, y);
  a.headline = `If ${lever.name} ${delta >= 0 ? 'rises' : 'falls'} by ${fmtNum(Math.abs(delta), 2)} for everyone, attrition would move from ${fmtPct(rate)} to about ${fmtPct(newRate)}: roughly ${plural(Math.abs(diff), 'person', 'people')} ${diff >= 0 ? 'more staying' : 'more leaving'} out of ${n.toLocaleString('en-US')}.`;
  a.findings.push(`Today ${lever.name} and leaving have a correlation of ${fmtNum(r, 2)}; each extra 1 of ${lever.name} goes with ${fmtNum(Math.abs(b[1]) * 100, 2)} points ${b[1] <= 0 ? 'less' : 'more'} attrition.`);
  const bins = binsOf(f, lever, 4);
  a.tables.push({ title: `Attrition by ${lever.name}`, headers: [lever.name, 'People', 'Left', 'Attrition rate'], rows: bins.map(bn => { let k = 0, m = 0; for (let i = 0; i < f.n; i++) if (isFinite(x[i]) && bn.test(x[i]) && isFinite(y[i])) { m++; k += y[i]; } return [bn.label, m, k, pctCell(m ? k / m : NaN)] as Cell[]; }), formats: [undefined, '#,##0', '#,##0', '0.0%'], chart: { label: 0, value: 3, type: 'column' } });
  a.tables.push({ title: 'Scenario', headers: ['Item', 'Value'], rows: [['People', n], [`Change in ${lever.name}`, r2(delta)], ['Attrition now', pctCell(rate)], ['Attrition after', pctCell(newRate)], ['Difference in leavers', -diff]], formats: [undefined, '#,##0.####'] });
  a.assumptions.push('Illustrative, not causal: it assumes leaving would follow the same straight-line link with this number that the data shows today.', ch ? '' : `No size of change was given, so one typical step (${fmtNum(sd, 2)}) is used.`);
  a.assumptions = a.assumptions.filter(Boolean);
  a.used = f.usedColumns();
  return a;
}
