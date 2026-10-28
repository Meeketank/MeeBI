// Scores one interpretation against an evaluation case. Shared by the test and the report script.

import type { Interpretation } from '../index';
import type { EvalCase } from './cases';

const same = (a?: string, b?: string) => (a ?? '').toLowerCase() === (b ?? '').toLowerCase();

/** Null when the reading is right; otherwise what differed. */
export function scoreCase(c: EvalCase, r: Interpretation): string | null {
  const e = c.expect;
  if (e.intent === 'ask') {
    if (!r.clarifications.length) return `expected a question back, got: ${r.readings.map(x => x.meaning).join(' | ')}`;
    if (e.options) {
      const offered = r.clarifications.flatMap(x => x.choices.map(ch => ch.label.toLowerCase()));
      const missing = e.options.filter(o => !offered.some(x => x.includes(o.toLowerCase())));
      if (missing.length) return `asked "${r.clarifications[0].question}" without offering ${missing.join(', ')}`;
    }
    return null;
  }
  if (r.clarifications.length) return `asked instead: ${r.clarifications.map(x => x.question).join(' | ')}`;
  if (e.intent === 'edit') {
    const acts = r.readings.flatMap(x => x.actions ?? []);
    for (const want of e.actions) {
      const hit = acts.find(a => Object.entries(want).every(([k, v]) => {
        const got = (a as Record<string, unknown>)[k];
        if (Array.isArray(v)) return Array.isArray(got) && got.length === v.length && v.every((x, i) => same(String(got[i]), String(x)));
        if (k === 'columns' && typeof got === 'string') return got.split(/\s*,\s*/).sort().join(',').toLowerCase() === String(v).split(/\s*,\s*/).sort().join(',').toLowerCase();
        return same(String(got), String(v));
      }));
      if (!hit) return `wanted ${JSON.stringify(want)}, got ${JSON.stringify(acts)}`;
    }
    return null;
  }
  const q = r.readings.find(x => x.query)?.query;
  if (!q) return `no query: ${r.readings.map(x => `${x.intent}: ${x.meaning}`).join(' | ')}`;
  const problems: string[] = [];
  if (e.intent === 'chart' && !q.chart) problems.push('no chart');
  if (e.chart && !same(q.chart, e.chart)) problems.push(`chart ${q.chart} not ${e.chart}`);
  if (e.intent === 'question' && q.chart) problems.push(`made a ${q.chart} chart`);
  if (e.table && !same(q.table, e.table)) problems.push(`table ${q.table}`);
  if (e.metrics) {
    const got = q.metrics.map(m => [m.rows ? '*' : m.field ?? m.measure, m.rows ? 'count' : m.agg]);
    const ok = got.length === e.metrics.length && e.metrics.every(([f, a]) => got.some(([gf, ga]) => same(gf, f) && (!a || same(ga, a))));
    if (!ok) problems.push(`metrics ${JSON.stringify(got)} not ${JSON.stringify(e.metrics)}`);
  }
  const groups = q.groupBy.map(g => [g.column, g.level]);
  const wantGroups = e.groupBy ?? [];
  if (groups.length !== wantGroups.length || !wantGroups.every(([col, lvl]) => groups.some(([gc, gl]) => same(gc, col) && (!lvl || same(gl, lvl))))) problems.push(`groups ${JSON.stringify(groups)} not ${JSON.stringify(wantGroups)}`);
  const wantFilters = e.filters ?? [];
  const eqLike = (op: string) => (op === 'in' || op === 'eq' ? 'eq' : op);
  if (q.filters.length !== wantFilters.length || !wantFilters.every(([col, op, val]) => q.filters.some(f => same(f.column, col) && eqLike(f.op) === eqLike(op) && (!val || same(f.value ?? f.values?.join(','), val))))) problems.push(`filters ${JSON.stringify(q.filters)} not ${JSON.stringify(wantFilters)}`);
  if ((e.topN ?? undefined) !== (q.topN ?? undefined)) problems.push(`topN ${q.topN} not ${e.topN}`);
  if (e.sort && e.sort !== q.sort) problems.push(`sort ${q.sort} not ${e.sort}`);
  return problems.length ? problems.join('; ') : null;
}
