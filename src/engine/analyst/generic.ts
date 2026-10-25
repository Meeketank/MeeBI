// Questions about any columns: what drives a number or an outcome, and how
// two columns move together. These work on whatever the data is about.

import { Frame, CONCEPTS, binaryOf, binsOf, correl, fmtNum, fmtPct, groupBy, list, mean, plural, type Col } from './frame';
import { candidateColumns, conditions } from './drivers';
import type { Analysis, Cell, Lacking } from './types';
import { relateDeep } from './deep';
import { summarizeRanking, listNames } from '../ranking';

const base = (f: Frame, intent: string, title: string, question: string): Analysis => ({
  intent, title, question, table: f.name, headline: '', findings: [], actions: [], tables: [], used: [], gaps: [], assumptions: [],
});
const r2 = (x: number) => (isFinite(x) ? Math.round(x * 100) / 100 : null);
const split = (s: string) => s.replace(/([a-z])([A-Z])/g, '$1 $2').toLowerCase().replace(/[^a-z0-9]+/g, ' ').trim();
const stem = (w: string) => w.replace(/(ies)$/, 'y').replace(/(ing|ed|es|s)$/, '');

/** Columns the question names, in the order they appear (by name, or by a business word like "revenue"). */
export function mentioned(f: Frame, q: string, namesOnly = false): Col[] {
  const raw = split(q).split(' ').filter(Boolean);
  const words = raw.map(stem);
  const hits: { c: Col; at: number; len: number }[] = [];
  const taken = new Uint8Array(words.length);
  for (const c of f.cols) {
    const w = split(c.name).split(' ').filter(Boolean).map(stem);
    if (!w.length) continue;
    for (let i = 0; i + w.length <= words.length; i++) {
      if (w.every((x, k) => words[i + k] === x)) { hits.push({ c, at: i, len: w.length }); for (let k = 0; k < w.length; k++) taken[i + k] = 1; break; }
    }
  }
  if (!namesOnly) {
    // business words: "revenue" finds Sales, "pay" finds MonthlyIncome, "profitability" finds the margin;
    // words already used by a column name ("stock option level") are not read again ("level")
    const rest = raw.map((w, i) => (taken[i] ? '_'.repeat(w.length) : w)).join(' ');
    const wordAt = (pos: number) => rest.slice(0, pos).split(' ').length - 1;
    const spans: [number, number][] = [];
    for (const cp of CONCEPTS) {
      const m = cp.name.exec(rest);
      if (!m || (cp.not && cp.not.test(m[0]))) continue;
      if (spans.some(([s0, e0]) => m.index < e0 && m.index + m[0].length > s0)) continue;
      const c = f.find(cp.id);
      if (!c) continue;
      spans.push([m.index, m.index + m[0].length]);
      if (!hits.some(h => h.c === c)) hits.push({ c, at: wordAt(m.index) + 0.5, len: 1 });
    }
  }
  hits.sort((a, b) => a.at - b.at || b.len - a.len);
  return hits.map(h => h.c).filter((c, i, arr) => arr.indexOf(c) === i);
}

export function drivers(f: Frame, q: string): Analysis | Lacking {
  // the outcome: what follows "drives / affects / why"
  const after = /(?:drives?|affects?|influences?|causes?|impacts?|determines?|explains?|behind|for|of|why)\s+(.*)$/i.exec(q)?.[1] ?? q;
  const target = mentioned(f, after).find(c => c.p.role === 'measure' || c.p.role === 'flag' || (c.p.role === 'category' && c.p.distinct <= 12)) ?? mentioned(f, q)[0];
  if (!target) return { intent: 'drivers', title: 'Key drivers', table: f.name, need: ['the name of the number or outcome to explain'], have: f.sheetCols.slice(0, 30).map(c => c.name) };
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
        const bins = binsOf(f, c, 3, isShare(f, c) ? (v: number) => fmtPct(v, 0) : fmtNum), cv = f.num(c);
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

/** a 0 to 1 share such as a discount rate or a margin, shown as a percent */
export function isShare(f: Frame, c: Col): boolean {
  return !!c.ratio || c.p.kind === 'percent' || ((f.conceptOf(c) === 'discount' || /rate|ratio|share|pct|percent/i.test(c.name)) && (c.p.max ?? 2) <= 1 && (c.p.min ?? -1) >= 0);
}

export function relation(f: Frame, q: string): Analysis | Lacking {
  const cols = mentioned(f, q).filter(c => c.p.role === 'measure' || c.p.role === 'category' || c.p.role === 'flag' || c.p.role === 'bucket');
  if (cols.length < 2) return { intent: 'relation', title: 'Relationship', table: f.name, need: ['two column names to compare'], have: f.sheetCols.slice(0, 30).map(c => c.name) };
  // the cause comes first: "is Y affected by X" and "does Y depend on X" name the cause second
  let [x, y] = cols;
  if (/\b(affected|driven|influenced|explained|impacted|caused|hurt|helped|shaped)\s+by\b|\bdepends?\s+on\b|\bdue\s+to\b|\bbecause\s+of\b/i.test(q)) [x, y] = [y, x];
  // the analyst's full look: strength, shape, break-even, mix effects, outliers, what it is worth
  const deep = relateDeep(f, x, y, q);
  if (deep) return deep;
  f.note('first', x.name); f.note('second', y.name);
  const a = base(f, 'relation', `${x.name} and ${y.name}`, q);
  const yNum = y.p.role === 'measure', xNum = x.p.role === 'measure';
  if (xNum && yNum) {
    const { r, n } = correl(f.num(x), f.num(y));
    const word = Math.abs(r) < 0.1 ? 'almost no' : Math.abs(r) < 0.3 ? 'a weak' : Math.abs(r) < 0.5 ? 'a moderate' : Math.abs(r) < 0.7 ? 'a strong' : 'a very strong';
    // a yes or no question gets a yes or no first: "is higher discount associated with lower profitability?"
    let lead = '';
    if (/^\s*(is|are|does|do|did|was|were|can|could|has|have)\b/i.test(q) && isFinite(r)) {
      const down = /\b(lower|less|fewer|reduc\w*|decreas\w*|drop\w*|fall\w*|hurt\w*|worse|damag\w*|eros\w*|erod\w*|negative)\b/i.test(q);
      const up = /\b(higher|more|increas\w*|rais\w*|boost\w*|better|improv\w*|positive)\b/i.test(q.replace(/^.*?\b(associated|linked|related|tied|connected)\b/i, ''));
      const expect = down ? -1 : up ? 1 : 0;
      lead = Math.abs(r) < 0.1 ? 'No clear link. ' : expect === 0 ? (Math.abs(r) >= 0.3 ? 'Yes. ' : 'Only weakly. ') : Math.sign(r) === expect ? (Math.abs(r) >= 0.3 ? 'Yes. ' : 'Yes, but only weakly. ') : 'No, it is the other way round. ';
    }
    a.headline = `${lead}${x.name} and ${y.name} have ${word} ${r >= 0 ? 'positive' : 'negative'} relationship (correlation ${fmtNum(r, 2)} over ${n.toLocaleString('en-US')} rows)${Math.abs(r) >= 0.1 ? `: when ${x.name} is higher, ${y.name} tends to be ${r > 0 ? 'higher' : 'lower'}` : ''}.`;
  }
  const grp = xNum ? x : y, val = xNum ? y : x;
  if (val.p.role === 'measure') {
    const vv = f.num(val);
    const groups = grp.p.role === 'measure' ? binsOf(f, grp, 4, isShare(f, grp) ? (v: number) => fmtPct(v, v * 100 % 1 ? 1 : 0) : fmtNum).map(b => { const gv = f.num(grp); const idx: number[] = []; for (let i = 0; i < f.n; i++) if (isFinite(gv[i]) && b.test(gv[i])) idx.push(i); return { label: b.label, idx }; }) : groupBy(f, grp);
    // a ratio (profit margin, return rate) is worked out per group from its totals, not averaged row by row
    const ratioOf = (idx: number[]) => { if (!val.ratio) return mean(idx.map(i => vv[i])); const nv = f.num(val.ratio.num), dv = f.num(val.ratio.den); let a1 = 0, b1 = 0; for (const i of idx) if (isFinite(nv[i]) && isFinite(dv[i])) { a1 += nv[i]; b1 += dv[i]; } return b1 ? a1 / b1 : NaN; };
    const pct = val.p.kind === 'percent' || !!val.ratio;
    const show = (v: number) => (pct ? fmtPct(v) : fmtNum(v));
    const rows = groups.map(g => [g.label, g.idx.length, pct ? (isFinite(ratioOf(g.idx)) ? Math.round(ratioOf(g.idx) * 10000) / 10000 : null) : r2(ratioOf(g.idx))] as Cell[]);
    const head = val.ratio ? val.name : `Average ${val.name}`;
    a.tables.push({ title: `${val.name} by ${grp.name}`, headers: [grp.name, 'Rows', head], rows, formats: [undefined, '#,##0', pct ? '0.0%' : '#,##0.00'], chart: { label: 0, value: 2, type: 'column' } });
    const s = rows.filter(r => typeof r[2] === 'number');
    if (grp.p.role === 'measure' && s.length >= 2) {
      // in the order of the cause: "margin is 20.6% at 0% and 4.5% at 25%"
      a.findings.unshift(`${val.name} is ${show(s[0][2] as number)} where ${grp.name} is ${s[0][0]} and ${show(s[s.length - 1][2] as number)} where it is ${s[s.length - 1][0]}.`);
    }
    if (!a.headline) {
      s.sort((p, q2) => (q2[2] as number) - (p[2] as number));
      const ranked = summarizeRanking(s.map(r => ({ label: String(r[0]), value: r[2] as number })));
      const at = (g: { label: string; value: number }[]) => `${listNames(g.map(x => x.label))} (${show(g[0].value)})`;
      a.headline = !s.length ? ''
        : ranked.allTied ? `${val.name} is the same, ${show(ranked.top[0].value)}, for every ${grp.name}, so none is highest or lowest.`
        : ranked.groups.length === 1 ? `${val.name} is ${show(ranked.top[0].value)} where ${grp.name} is ${ranked.top[0].label}.`
        : `${val.name} is highest where ${grp.name} is ${at(ranked.top)}${ranked.top.length > 1 ? ', tied' : ''} and lowest at ${at(ranked.bottom!)}${ranked.bottom!.length > 1 ? ', tied' : ''}.`;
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

/** "Are returns concentrated in a particular segment?": each group's share of a number against its share of the business. */
export function concentration(f: Frame, q: string): Analysis | Lacking {
  const named = mentioned(f, q);
  const target = named.find(c => c.p.role === 'measure' || c.p.role === 'flag' || c.p.binary);
  if (!target) return { intent: 'concentration', title: 'Where it is concentrated', table: f.name, need: ['the name of the number to look at'], have: f.sheetCols.slice(0, 30).map(c => c.name) };
  const minRows = Math.max(2, Math.round(f.n * 0.02));
  const dims = f.sheetCols.filter(c => c !== target && (c.p.role === 'category' || c.p.role === 'bucket' || c.p.role === 'flag') && !c.p.binary && c.p.distinct >= 2 && c.p.distinct <= 25 && f.n / c.p.distinct >= minRows);
  const asked = named.filter(c => dims.includes(c));
  if (!dims.length) return { intent: 'concentration', title: 'Where it is concentrated', table: f.name, need: ['a column to group by'], have: f.sheetCols.slice(0, 30).map(c => c.name) };
  f.note('measure', target.name);
  // the base to compare with: quantity sold, else sales, else rows
  const isMoney = (c: Col) => f.conceptOf(c) === 'sales';
  const baseCol = [f.find('quantity'), f.find('sales')].find(c => c && c !== target && !(isMoney(target) && isMoney(c)));
  const yes = target.p.role === 'flag' || target.p.binary ? binaryOf(f, target, false) : null;
  const yv = yes ? yes.v : f.num(target);
  const bv = baseCol ? f.num(baseCol) : null;
  const what = yes ? `${target.name} = ${yes.yes}` : target.name;
  const baseWord = baseCol ? baseCol.name : 'rows';
  let Y = 0, B = 0;
  for (let i = 0; i < f.n; i++) if (isFinite(yv[i])) { Y += yv[i]; B += bv ? (isFinite(bv[i]) ? bv[i] : 0) : 1; }
  if (!Y) return { intent: 'concentration', title: 'Where it is concentrated', table: f.name, need: [`some non-zero values in ${target.name}`], have: f.sheetCols.slice(0, 30).map(c => c.name) };
  const study = (d: Col) => {
    const gs = groupBy(f, d).map(g => {
      let y = 0, b = 0;
      for (const i of g.idx) if (isFinite(yv[i])) { y += yv[i]; b += bv ? (isFinite(bv[i]) ? bv[i] : 0) : 1; }
      return { label: g.label, n: g.idx.length, y, b, yShare: y / Y, bShare: B ? b / B : 0, index: B && b ? (y / Y) / (b / B) : NaN };
    }).filter(g => g.n >= minRows);
    // how far the split of the number is from the split of the business (0 means perfectly even)
    const gap = gs.reduce((s, g) => s + Math.abs(g.yShare - g.bShare), 0) / 2;
    return { d, gs: gs.sort((x, y) => (y.index || 0) - (x.index || 0)), gap };
  };
  const all = dims.map(study).filter(x => x.gs.length >= 2).sort((x, y) => y.gap - x.gap);
  if (!all.length) return { intent: 'concentration', title: 'Where it is concentrated', table: f.name, need: ['groups with enough rows'], have: f.sheetCols.slice(0, 30).map(c => c.name) };
  const main = (asked.length ? all.filter(x => asked.includes(x.d)) : all)[0] ?? all[0];
  const top = main.gs[0];
  const a = base(f, 'concentration', `Where ${what} is concentrated`, q);
  const strong = top.index >= 1.2 && top.yShare - top.bShare >= 0.03;
  const shareOf = baseCol ? `of ${baseWord}` : 'of rows';
  a.headline = strong
    ? `Yes. ${what} is concentrated in ${top.label} (${main.d.name}): ${fmtPct(top.yShare)} of all ${what} comes from ${fmtPct(top.bShare)} ${shareOf}, ${fmtNum(top.index, 2)} times its fair share.`
    : `Not really. ${what} is spread fairly evenly across ${main.d.name}: the highest is ${top.label} with ${fmtPct(top.yShare)} of ${what} against ${fmtPct(top.bShare)} ${shareOf} (${fmtNum(top.index, 2)} times its share).`;
  // "which channel has the highest return rate?": lead with the ranking itself
  const scale = bv && !yes ? 10 ** Math.max(0, Math.ceil(Math.log10(B / Y))) : 1;
  const perLabel = yes ? 'rate' : bv ? `${target.name} per ${scale.toLocaleString('en-US')} ${baseWord}` : `${target.name} per row`;
  const perOf = (g: typeof top) => (yes ? g.y / g.n : bv ? (g.b ? g.y / g.b * scale : NaN) : g.y / g.n);
  if (/\b(which|what|highest|lowest|most|least|worst|best|biggest)\b/i.test(q) && !/concentrat|spread|evenly/i.test(q)) {
    const lowAsk = /\b(lowest|least|best|fewest)\b/i.test(q);
    const ranked = main.gs.slice().sort((x, y) => (lowAsk ? perOf(x) - perOf(y) : perOf(y) - perOf(x)));
    const w = ranked[0], other2 = ranked[ranked.length - 1], overall = yes ? Y / B : bv ? Y / B * scale : Y / B;
    const show = (v: number) => (yes ? fmtPct(v) : fmtNum(v, 2));
    a.headline = `${w.label} has the ${lowAsk ? 'lowest' : 'highest'} ${what} ${yes ? 'rate' : bv ? `relative to ${baseWord}` : 'per row'} among ${main.d.name} groups: ${show(perOf(w))}${yes ? '' : ` ${perLabel.replace(`${target.name} `, '')}`}, against ${show(overall)} overall and ${show(perOf(other2))} for ${other2.label}. ${strong ? 'It is clearly above its share.' : 'The gap is small.'}`;
  }
  const low = main.gs[main.gs.length - 1];
  a.findings.push(`The lowest is ${low.label}: ${fmtPct(low.yShare)} of ${what} from ${fmtPct(low.bShare)} ${shareOf}.`);
  const other = all.find(x => x !== main && x.gap > main.gap + 0.02);
  if (other) {
    const o = other.gs[0];
    a.findings.push(`The most uneven split is by ${other.d.name}: ${o.label} has ${fmtPct(o.yShare)} of ${what} from ${fmtPct(o.bShare)} ${shareOf} (${fmtNum(o.index, 2)} times its share).`);
  }
  const H = [main.d.name, 'Rows', yes ? `Rows with ${what}` : `Total ${target.name}`, `Share of ${what}`, `Share ${shareOf}`, 'Times its share', yes ? 'Rate' : perLabel];
  const tableOf = (x: typeof main) => x.gs.map(g => [g.label, g.n, Math.round(g.y * 100) / 100, Math.round(g.yShare * 10000) / 10000, Math.round(g.bShare * 10000) / 10000, r2(g.index), yes ? Math.round(perOf(g) * 10000) / 10000 : r2(perOf(g))] as Cell[]);
  a.tables.push({ title: strong ? `${top.label} carries ${fmtPct(top.yShare, 0)} of ${what}` : `${what} by ${main.d.name}`, headers: H, rows: tableOf(main), formats: [undefined, '#,##0', '#,##0.##', '0.0%', '0.0%', '0.00', yes ? '0.0%' : '#,##0.00'], chart: { label: 0, value: 3, also: [4], type: 'column' } });
  if (other) a.tables.push({ title: `${what} by ${other.d.name}`, headers: [other.d.name, ...H.slice(1)], rows: tableOf(other), formats: [undefined, '#,##0', '#,##0.##', '0.0%', '0.0%', '0.00', yes ? '0.0%' : '#,##0.00'], chart: { label: 0, value: 3, also: [4], type: 'column' } });
  a.assumptions.push(`"Times its share" compares each group's share of ${what} with its share ${shareOf}; 1 means exactly its fair share.`);
  a.used = f.usedColumns();
  return a;
}
