// Questions about any columns: what drives a number or an outcome, and how
// two columns move together. These work on whatever the data is about.

import { Frame, CONCEPTS, binaryOf, binsOf, correl, fmtNum, fmtPct, groupBy, list, mean, plural, type Col } from './frame';
import { candidateColumns, conditions } from './drivers';
import type { Analysis, Cell, Lacking } from './types';

const base = (f: Frame, intent: string, title: string, question: string): Analysis => ({
  intent, title, question, table: f.name, headline: '', findings: [], actions: [], tables: [], used: [], gaps: [], assumptions: [],
});
const r2 = (x: number) => (isFinite(x) ? Math.round(x * 100) / 100 : null);
const split = (s: string) => s.replace(/([a-z])([A-Z])/g, '$1 $2').toLowerCase().replace(/[^a-z0-9]+/g, ' ').trim();
const stem = (w: string) => w.replace(/(ies)$/, 'y').replace(/(ing|ed|es|s)$/, '');

/** Columns the question names, in the order they appear (by name, or by a business word like "revenue"). */
export function mentioned(f: Frame, q: string): Col[] {
  const text = ` ${split(q)} `;
  const words = text.trim().split(' ').map(stem);
  const hits: { c: Col; at: number; len: number }[] = [];
  for (const c of f.cols) {
    const w = split(c.name).split(' ').filter(Boolean).map(stem);
    if (!w.length) continue;
    for (let i = 0; i + w.length <= words.length; i++) {
      if (w.every((x, k) => words[i + k] === x)) { hits.push({ c, at: i, len: w.length }); break; }
    }
  }
  // business words: "revenue" finds Sales, "pay" finds MonthlyIncome
  for (const cp of CONCEPTS) {
    const m = cp.name.exec(q);
    if (!m || (cp.not && cp.not.test(m[0]))) continue;
    const c = f.find(cp.id);
    if (c && !hits.some(h => h.c === c)) hits.push({ c, at: words.length + text.indexOf(m[0].toLowerCase()) / 1000, len: 1 });
  }
  hits.sort((a, b) => a.at - b.at || b.len - a.len);
  return hits.map(h => h.c).filter((c, i, arr) => arr.indexOf(c) === i);
}

export function drivers(f: Frame, q: string): Analysis | Lacking {
  // the outcome: what follows "drives / affects / why"
  const after = /(?:drives?|affects?|influences?|causes?|impacts?|determines?|explains?|behind|for|of|why)\s+(.*)$/i.exec(q)?.[1] ?? q;
  const target = mentioned(f, after).find(c => c.p.role === 'measure' || c.p.role === 'flag' || (c.p.role === 'category' && c.p.distinct <= 12)) ?? mentioned(f, q)[0];
  if (!target) return { intent: 'drivers', title: 'Key drivers', table: f.name, need: ['the name of the number or outcome to explain'], have: f.cols.slice(0, 30).map(c => c.name) };
  f.note('outcome', target.name);
  const a = base(f, 'drivers', `What drives ${target.name}`, q);
  const cands = candidateColumns(f, [target.name]);
  const binary = target.p.role === 'flag' || target.p.binary || (target.p.role === 'category' && target.p.distinct === 2);
  if (binary || target.p.role === 'category') {
    // a yes/no outcome, or one value of a category ("Status is Returned")
    let y: Float64Array, label: string;
    if (binary) { const b = binaryOf(f, target, false); y = b.v; label = `${target.name} is ${b.yes}`; }
    else {
      const top = target.p.top.find(t => new RegExp(`\\b${t.label.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')}\\b`, 'i').test(q)) ?? target.p.top[0];
      const t = f.txt(target);
      y = new Float64Array(f.n); for (let i = 0; i < f.n; i++) y[i] = t[i] ? (t[i].toLowerCase() === top.label.toLowerCase() ? 1 : 0) : NaN;
      label = `${target.name} is ${top.label}`;
    }
    let k = 0, n = 0; for (let i = 0; i < f.n; i++) if (isFinite(y[i])) { n++; k += y[i]; }
    const p0 = n ? k / n : 0;
    const minN = Math.max(5, Math.round(n * 0.02));
    const fs = conditions(f, y, cands, minN);
    a.headline = `Overall ${fmtPct(p0)} of rows have ${label}. ${fs[0] ? `The strongest signal is ${fs[0].col.name}: where ${fs[0].worst.desc}, it is ${fmtPct(fs[0].worst.rate, 0)}.` : ''}`;
    for (const fc of fs.slice(1, 4)) a.findings.push(`${fc.col.name}: where ${fc.worst.desc}, ${fmtPct(fc.worst.rate, 0)} (${plural(fc.worst.n, 'row')}).`);
    a.tables.push({ title: `Drivers of ${target.name}`, headers: ['Factor', 'Strength', 'Riskiest group', 'Rows', 'Rate', 'Times average'], rows: fs.slice(0, 15).map(fc => [fc.col.name, r2(fc.strength * 100), fc.worst.label, fc.worst.n, Math.round(fc.worst.rate * 10000) / 10000, r2(fc.worst.rate / Math.max(1e-9, p0))]), formats: [undefined, '0.0', undefined, '#,##0', '0.0%', '0.0'], chart: { label: 0, value: 1, type: 'bar' } });
  } else {
    const yv = f.num(target);
    const rows: { col: Col; strength: number; best: string; worst: string; dir?: number }[] = [];
    const overall = mean(yv);
    for (const c of cands) {
      if (c.p.role === 'measure' && !c.p.binary) {
        const { r, n } = correl(f.num(c), yv);
        if (n < 10 || !isFinite(r)) continue;
        const bins = binsOf(f, c, 3), cv = f.num(c);
        const avg = bins.map(b => mean(Array.from({ length: f.n }, (_, i) => (isFinite(cv[i]) && b.test(cv[i]) ? yv[i] : NaN))));
        const hiK = avg.indexOf(Math.max(...avg.filter(isFinite))), loK = avg.indexOf(Math.min(...avg.filter(isFinite)));
        rows.push({ col: c, strength: Math.abs(r), best: `${bins[hiK]?.label ?? ''}: ${fmtNum(avg[hiK])}`, worst: `${bins[loK]?.label ?? ''}: ${fmtNum(avg[loK])}`, dir: r });
      } else {
        const gs = groupBy(f, c).filter(g => g.idx.length >= 3);
        if (gs.length < 2) continue;
        // share of the variation that the groups explain (eta squared)
        let between = 0, totalV = 0;
        const means = gs.map(g => mean(g.idx.map(i => yv[i])));
        gs.forEach((g, k) => { if (isFinite(means[k])) between += g.idx.length * (means[k] - overall) ** 2; });
        for (let i = 0; i < f.n; i++) if (isFinite(yv[i])) totalV += (yv[i] - overall) ** 2;
        const eta = totalV ? Math.sqrt(between / totalV) : 0;
        const order = gs.map((g, k) => ({ g, m: means[k] })).filter(x => isFinite(x.m)).sort((x, y) => y.m - x.m);
        rows.push({ col: c, strength: eta, best: `${order[0].g.label}: ${fmtNum(order[0].m)}`, worst: `${order[order.length - 1].g.label}: ${fmtNum(order[order.length - 1].m)}` });
      }
    }
    rows.sort((x, y) => y.strength - x.strength);
    a.headline = rows[0] ? `${rows[0].col.name} explains ${target.name} best (strength ${fmtNum(rows[0].strength, 2)} out of 1). Highest: ${rows[0].best}; lowest: ${rows[0].worst}.` : `No column shows a clear link with ${target.name}.`;
    for (const r of rows.slice(1, 4)) a.findings.push(`${r.col.name} (strength ${fmtNum(r.strength, 2)}): highest ${r.best}, lowest ${r.worst}.`);
    a.tables.push({ title: `Drivers of ${target.name}`, headers: ['Factor', 'Strength (0 to 1)', 'Highest', 'Lowest'], rows: rows.slice(0, 15).map(r => [r.col.name, r2(r.strength), r.best, r.worst] as Cell[]), formats: [undefined, '0.00'], chart: { label: 0, value: 1, type: 'bar' } });
    a.assumptions.push('Strength is the correlation for number columns and the share of variation explained by the groups for text columns; it shows association, not proof of cause.');
  }
  a.used = f.usedColumns();
  return a;
}

export function relation(f: Frame, q: string): Analysis | Lacking {
  const cols = mentioned(f, q).filter(c => c.p.role === 'measure' || c.p.role === 'category' || c.p.role === 'flag' || c.p.role === 'bucket');
  if (cols.length < 2) return { intent: 'relation', title: 'Relationship', table: f.name, need: ['two column names to compare'], have: f.cols.slice(0, 30).map(c => c.name) };
  const [x, y] = cols;
  f.note('first', x.name); f.note('second', y.name);
  const a = base(f, 'relation', `${x.name} and ${y.name}`, q);
  const yNum = y.p.role === 'measure', xNum = x.p.role === 'measure';
  if (xNum && yNum) {
    const { r, n } = correl(f.num(x), f.num(y));
    const word = Math.abs(r) < 0.1 ? 'almost no' : Math.abs(r) < 0.3 ? 'a weak' : Math.abs(r) < 0.5 ? 'a moderate' : Math.abs(r) < 0.7 ? 'a strong' : 'a very strong';
    a.headline = `${x.name} and ${y.name} have ${word} ${r >= 0 ? 'positive' : 'negative'} relationship (correlation ${fmtNum(r, 2)} over ${n.toLocaleString('en-US')} rows)${Math.abs(r) >= 0.1 ? `: when ${x.name} is higher, ${y.name} tends to be ${r > 0 ? 'higher' : 'lower'}` : ''}.`;
  }
  const grp = xNum ? x : y, val = xNum ? y : x;
  if (val.p.role === 'measure') {
    const vv = f.num(val);
    const groups = grp.p.role === 'measure' ? binsOf(f, grp, 4).map(b => { const gv = f.num(grp); const idx: number[] = []; for (let i = 0; i < f.n; i++) if (isFinite(gv[i]) && b.test(gv[i])) idx.push(i); return { label: b.label, idx }; }) : groupBy(f, grp);
    const rows = groups.map(g => [g.label, g.idx.length, r2(mean(g.idx.map(i => vv[i])))] as Cell[]);
    a.tables.push({ title: `${val.name} by ${grp.name}`, headers: [grp.name, 'Rows', `Average ${val.name}`], rows, formats: [undefined, '#,##0', '#,##0.00'], chart: { label: 0, value: 2, type: 'column' } });
    if (!a.headline) {
      const s = rows.filter(r => typeof r[2] === 'number').sort((p, q2) => (q2[2] as number) - (p[2] as number));
      a.headline = s.length ? `${val.name} is highest where ${grp.name} is ${s[0][0]} (${fmtNum(s[0][2] as number)}) and lowest at ${s[s.length - 1][0]} (${fmtNum(s[s.length - 1][2] as number)}).` : '';
    }
  } else {
    // two text columns: a cross table of shares
    const xs = groupBy(f, x).slice(0, 15), ys = groupBy(f, y).slice(0, 8);
    const yt = f.txt(y);
    a.tables.push({ title: `${y.name} within each ${x.name}`, headers: [x.name, 'Rows', ...ys.map(g => g.label)], rows: xs.map(g => [g.label, g.idx.length, ...ys.map(h => Math.round(g.idx.filter(i => yt[i] === h.label).length / g.idx.length * 10000) / 10000)]), formats: [undefined, '#,##0', ...ys.map(() => '0.0%')] });
    a.headline = `Shares of ${y.name} for each ${x.name} are below; look for rows that differ from the rest.`;
  }
  a.findings.push(`Compared: ${list([x.name, y.name])}.`);
  a.assumptions.push('A relationship shows the two move together; other factors can explain both.');
  a.used = f.usedColumns();
  return a;
}
