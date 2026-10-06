// "Why" answers. A change between two periods (or two groups) is split by each category column
// to find where the difference came from, and the column whose few items explain most of it is
// reported. A group that stands out ("why is Turkey losing money") is compared with everything
// else: which of its other numbers are far from usual (discount twice as high), and how its mix
// differs (mostly one category). All of it from the open file's own columns.

import type { FieldRef, VisualFilter } from '../types';
import type { Model } from '../model';
import { runQuery } from '../query';
import { mainProfile } from './read';
import { fmt, pct, list, change, times, labelOf, cap } from './say';
import { addsUp } from './charts';

const num = (v: unknown) => (typeof v === 'number' && isFinite(v) ? v : 0);

/** Category columns worth splitting by, best first, leaving out ones already fixed by the filters. */
export function splitColumns(model: Model, table: string, filters: VisualFilter[], max = 6): FieldRef[] {
  const p = mainProfile(model, table);
  if (!p) return [];
  const fixed = new Set(filters.map(f => (f.field.column ?? '').toLowerCase()));
  const cols = [...p.categories, ...p.buckets, ...p.entities.slice(0, 2)]
    .filter((c, i, a) => a.indexOf(c) === i && !fixed.has(c.name.toLowerCase()) && c.distinct >= 2 && c.distinct <= 3000);
  return cols.slice(0, max).map(c => ({ table, column: c.name }));
}

export interface Driver { dim: FieldRef; items: { label: string; delta: number; from: number; to: number }[]; explained: number }

/** Where a difference between two filter contexts came from, split by each category column. */
export function deltaDrivers(model: Model, value: FieldRef, focus: VisualFilter[], base: VisualFilter[], table: string): { total: [number, number]; drivers: Driver[] } {
  const a = num(model.fieldValue(value, base)), b = num(model.fieldValue(value, focus));
  const delta = b - a;
  const out: Driver[] = [];
  if (!addsUp(model, value) || !delta) return { total: [a, b], drivers: out };
  for (const dim of splitColumns(model, table, [...focus, ...base])) {
    const ra = runQuery(model, { category: [dim], values: [value], filters: base, maxGroups: 5000 });
    const rb = runQuery(model, { category: [dim], values: [value], filters: focus, maxGroups: 5000 });
    if (ra.error || rb.error) continue;
    const m = new Map<string, { label: string; from: number; to: number }>();
    for (const r of ra.rows) m.set(r.keys[0].key, { label: r.keys[0].label, from: num(r.values[0]), to: 0 });
    for (const r of rb.rows) { const e = m.get(r.keys[0].key) ?? { label: r.keys[0].label, from: 0, to: 0 }; e.to = num(r.values[0]); m.set(r.keys[0].key, e); }
    const items = [...m.values()].map(e => ({ ...e, delta: e.to - e.from })).sort((x, y) => (delta < 0 ? x.delta - y.delta : y.delta - x.delta));
    const top = items.slice(0, 2).filter(i => Math.sign(i.delta) === Math.sign(delta));
    if (!top.length) continue;
    // how much of the change the top two explain, against how many items there are
    const explained = top.reduce((t, i) => t + i.delta, 0) / delta;
    out.push({ dim, items: top, explained: explained / Math.log2(2 + m.size / 4) });
  }
  return { total: [a, b], drivers: out.sort((x, y) => y.explained - x.explained) };
}

/** Sentences for a change: how big it was and what drove it. */
export function sayDelta(model: Model, value: FieldRef, fromLabel: string, toLabel: string, r: ReturnType<typeof deltaDrivers>, expected?: 'up' | 'down'): { lead: string; points: string[] } {
  const [a, b] = r.total;
  const label = labelOf(model, value);
  const f = (x: number) => fmt(model, value, x);
  const d = b - a;
  const lead = !d
    ? `${cap(label)} was the same in ${toLabel} as in ${fromLabel}, ${f(b)}.`
    : `${cap(label)} ${d > 0 ? 'rose' : 'fell'} from ${f(a)} in ${fromLabel} to ${f(b)} in ${toLabel}, ${d > 0 ? 'a rise' : 'a drop'} of ${f(Math.abs(d))} (${change(a, b)}).`;
  const points: string[] = [];
  // the question assumed the opposite direction: say so first
  const premise = expected && d && (expected === 'down') !== (d < 0) ? `It did not ${expected === 'down' ? 'fall' : 'rise'}. ` : '';
  for (const dr of r.drivers.slice(0, 3)) {
    const parts = dr.items.map(i => `${i.label} ${i.delta > 0 ? 'up' : 'down'} ${f(Math.abs(i.delta))}${Math.abs(d) ? ` (${pct(Math.abs(i.delta / d))} of the ${d > 0 ? 'rise' : 'drop'})` : ''}`);
    points.push(`By ${model.fieldLabel(dr.dim)}: ${list(parts)}.`);
  }
  if (!r.drivers.length && d) points.push('No single category explains most of it; the change is spread across the board.');
  return { lead: premise + lead, points };
}

/** What sets a group apart from the rest: its other numbers and its mix. */
export function standout(model: Model, value: FieldRef, focus: VisualFilter[], table: string, groupLabel: string): string[] {
  const p = mainProfile(model, table);
  if (!p) return [];
  const base = focus.filter(f => !f.values);   // keep time limits, drop the group itself
  const out: { s: string; w: number }[] = [];
  const vcol = (value.column ?? '').toLowerCase();
  for (const c of p.measures.slice(0, 8)) {
    if (c.name.toLowerCase() === vcol) continue;
    const f: FieldRef = { table, column: c.name, agg: 'avg' };
    const x = num(model.fieldValue(f, focus)), all = num(model.fieldValue(f, base));
    if (!all || !x) continue;
    const ratio = x / all;
    if (Math.sign(x) !== Math.sign(all)) { out.push({ s: `Average ${c.name.trim()} is ${fmt(model, f, x)} for ${groupLabel}, ${x < 0 ? 'below zero' : 'above zero'}, against ${fmt(model, f, all)} overall.`, w: 3 }); continue; }
    if (ratio >= 1.3 || ratio <= 0.7) out.push({ s: `Average ${c.name.trim()} is ${fmt(model, f, x)} for ${groupLabel} against ${fmt(model, f, all)} overall (${ratio >= 1 ? times(ratio) + ' as high' : pct(1 - ratio, 0) + ' lower'}).`, w: Math.abs(Math.log(ratio)) });
  }
  // mix: which category takes a very different share here than overall
  const count: FieldRef = { table, column: p.countCol.name, agg: 'count' };
  for (const dim of splitColumns(model, table, focus, 4)) {
    const here = runQuery(model, { category: [dim], values: [count], filters: focus, maxGroups: 500 });
    const all = runQuery(model, { category: [dim], values: [count], filters: base, maxGroups: 500 });
    if (here.error || all.error || all.rows.length > 40) continue;
    const ht = here.rows.reduce((t, r) => t + num(r.values[0]), 0), at = all.rows.reduce((t, r) => t + num(r.values[0]), 0);
    if (!ht || !at) continue;
    let best: { label: string; h: number; a: number } | null = null;
    for (const r of here.rows) {
      const a = all.rows.find(x => x.keys[0].key === r.keys[0].key);
      const hs = num(r.values[0]) / ht, as = a ? num(a.values[0]) / at : 0;
      if (!best || Math.abs(hs - as) > Math.abs(best.h - best.a)) best = { label: r.keys[0].label, h: hs, a: as };
    }
    if (best && Math.abs(best.h - best.a) >= 0.12) out.push({ s: `${best.label} is ${pct(best.h, 0)} of ${groupLabel}'s rows by ${model.fieldLabel(dim)}, against ${pct(best.a, 0)} overall.`, w: Math.abs(best.h - best.a) * 2 });
  }
  return out.sort((a, b) => b.w - a.w).slice(0, 3).map(o => o.s);
}
