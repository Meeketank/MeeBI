// Scores one interpretation against a semantic case as correct, clarified or wrong (see semantic.ts).

import type { Interpretation } from '../index';
import type { SemanticCase, SemanticExpect } from './semantic';

export type Outcome = 'correct' | 'clarified' | 'wrong';
const norm = (s?: string) => (s ?? '').trim().toLowerCase().replace(/_/g, ' ');
const same = (a?: string, b?: string) => norm(a) === norm(b);
const day = (iso: string) => (Date.UTC(+iso.slice(0, 4), +iso.slice(5, 7) - 1, +iso.slice(8, 10)) - Date.UTC(1899, 11, 30)) / 86400000;
const isIso = (s?: string) => !!s && /^\d{4}-\d\d-\d\d$/.test(s);

/** Null when the reading is the expected one; otherwise what differed. */
function differs(e: SemanticExpect, r: Interpretation): string | null {
  if (e.intent === 'ask') {
    if (!r.clarifications.length) return `ran instead of asking: ${r.readings.map(x => x.meaning).join(' | ')}`;
    if (e.options) {
      const offered = norm(r.clarifications.flatMap(x => [x.question, ...x.choices.map(ch => ch.label)]).join(' | '));
      const missing = e.options.filter(o => !offered.includes(o.toLowerCase()));
      if (missing.length) return `asked "${r.clarifications[0].question}" without offering ${missing.join(', ')}`;
    }
    return null;
  }
  if (e.intent === 'edit') {
    const kinds: string[] = r.plan.steps.map(s => (s.kind === 'prepare' ? s.action.kind : s.kind));
    let at = -1;
    for (const k of e.order) { const i = kinds.indexOf(k, at + 1); if (i < 0) return `steps ${kinds.join(' → ')} lack ${k} after step ${at + 1}`; at = i; }
    if (e.table) { const chart = r.plan.steps.find(s => s.kind === 'chart' || s.kind === 'query'); if (!chart || !('query' in chart) || !same(chart.query.table, e.table)) return `query table is not ${e.table}`; }
    return null;
  }
  const read = r.readings.find(x => x.query);
  const qy = read?.query;
  if (!qy) return `no query: ${r.readings.map(x => `${x.intent}: ${x.meaning}`).join(' | ')}`;
  const problems: string[] = [];
  if (e.intent === 'chart' && !qy.chart) problems.push('no chart');
  if (e.chart && !same(qy.chart, e.chart)) problems.push(`chart ${qy.chart} not ${e.chart}`);
  if (e.intent === 'question' && qy.chart && !e.chart) problems.push(`made a ${qy.chart} chart`);
  if (e.table && !same(qy.table, e.table)) problems.push(`table ${qy.table}`);
  if (e.metrics) {
    const got = qy.metrics.map(m => [m.rows ? '*' : m.field ?? m.measure, m.rows ? 'count' : m.agg]);
    const ok = got.length === e.metrics.length && e.metrics.every(([f, a]) => got.some(([gf, ga]) => same(gf, f) && (!a || same(ga, a))));
    if (!ok) problems.push(`metrics ${JSON.stringify(got)} not ${JSON.stringify(e.metrics)}`);
  }
  const groups = qy.groupBy.map(g => [g.column, g.level]);
  const wantGroups = e.groupBy ?? [];
  if (groups.length !== wantGroups.length || !wantGroups.every(([col, lvl]) => groups.some(([gc, gl]) => same(gc, col) && (!lvl || same(gl, lvl))))) problems.push(`groups ${JSON.stringify(groups)} not ${JSON.stringify(wantGroups)}`);
  const wantFilters = e.filters ?? [];
  const eqLike = (op: string) => (op === 'in' || op === 'eq' ? 'eq' : op);
  const fits = (f: Interpretation['readings'][number]['query'] extends infer Q ? Q extends { filters: (infer F)[] } ? F : never : never, [col, op, val, val2]: [string, string, string?, string?]) => {
    if (!same(f.column, col) || eqLike(f.op) !== eqLike(op)) return false;
    if (val === undefined) return true;
    if (isIso(val)) return Math.floor(Number(f.value)) === day(val) && (val2 === undefined || Math.floor(Number(f.value2)) === day(val2));
    return same(f.value ?? f.values?.join(','), val);
  };
  if (qy.filters.length !== wantFilters.length || !wantFilters.every(w => qy.filters.some(f => fits(f, w)))) problems.push(`filters ${JSON.stringify(qy.filters)} not ${JSON.stringify(wantFilters)}`);
  if ((e.topN ?? undefined) !== (qy.topN ?? undefined)) problems.push(`topN ${qy.topN} not ${e.topN}`);
  if (e.sort && e.sort !== qy.sort) problems.push(`sort ${qy.sort} not ${e.sort}`);
  if (e.note && !qy.assumptions.some(a => e.note!.test(a))) problems.push(`no note matching ${e.note} in ${JSON.stringify(qy.assumptions)}`);
  return problems.length ? problems.join('; ') : null;
}

export function judge(c: SemanticCase, r: Interpretation): { outcome: Outcome; why?: string } {
  const why = differs(c.expect, r);
  if (!why) return { outcome: 'correct' };
  for (const alt of c.alts ?? []) if (!differs(alt, r)) return { outcome: 'correct' };
  // asking back where a safe reading existed is a cost, not a wrong answer
  if (c.expect.intent !== 'ask' && r.clarifications.length) return { outcome: 'clarified', why };
  return { outcome: 'wrong', why };
}
