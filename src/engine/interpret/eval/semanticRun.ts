// Runs the semantic evaluation: opens each case's workbook with its definitions, reads the earlier
// request first when there is one, and scores the reading.

import type { Workbook } from '../../types';
import { saveDefinitions } from '../../definitions';
import { interpret, type Interpretation } from '../index';
import { openDataset, type DatasetName } from './datasets';
import { openSemantic } from './semanticData';
import { SEMANTIC, type SemanticCase } from './semantic';
import { judge, type Outcome } from './semanticScore';
import { useStore } from '../../../store/store';

function withDefinitions(wb: Workbook, c: SemanticCase): Workbook {
  let out = wb;
  if (c.fiscal) out = { ...out, settings: { ...out.settings, fiscalYearStart: c.fiscal } };
  if (c.defs) {
    for (const name of Object.keys(c.defs.tables ?? {})) if (!out.tables.some(x => x.name.toLowerCase() === name.toLowerCase())) throw new Error(`No table ${name} for case "${c.say}"`);
    out = saveDefinitions(out, c.defs);
  }
  return out;
}

export function openCase(c: SemanticCase) {
  const change = (wb: Workbook) => withDefinitions(wb, c);
  if (c.data === 'billing' || c.data === 'pair' || c.data === 'tickets') return openSemantic(c.data, change);
  const m = openDataset(c.data as DatasetName);
  if (c.fiscal || c.defs) useStore.getState().openWorkbook(change(useStore.getState().wb));
  return c.fiscal || c.defs ? useStore.getState().model : m;
}

export function runCase(c: SemanticCase): { outcome: Outcome; why?: string; read: Interpretation } {
  const model = openCase(c);
  const previous = c.after ? interpret(c.after, model) : undefined;
  const read = interpret(c.say, model, undefined, previous ? { previous } : undefined);
  return { ...judge(c, read), read };
}

export interface SemanticReport { total: number; correct: number; clarified: number; wrong: number; byTopic: Record<string, { total: number; correct: number; clarified: number; wrong: number }>; lines: string[] }

export function runSemantic(cases: SemanticCase[] = SEMANTIC): SemanticReport {
  const rep: SemanticReport = { total: 0, correct: 0, clarified: 0, wrong: 0, byTopic: {}, lines: [] };
  for (const c of cases) {
    let r: { outcome: Outcome; why?: string };
    try { r = runCase(c); } catch (e) { r = { outcome: 'wrong', why: `threw ${(e as Error).message}` }; }
    const t = (rep.byTopic[c.topic] ??= { total: 0, correct: 0, clarified: 0, wrong: 0 });
    rep.total++; t.total++; rep[r.outcome]++; t[r.outcome]++;
    if (r.outcome !== 'correct') rep.lines.push(`${r.outcome.toUpperCase()} [${c.topic}/${c.data}] "${c.after ? `${c.after} → ` : ''}${c.say}": ${r.why}`);
  }
  return rep;
}

export function summary(rep: SemanticReport): string {
  const pct = (n: number, d: number) => `${Math.round((n / Math.max(1, d)) * 100)}%`;
  return [
    `semantic: ${rep.correct} correct (${pct(rep.correct, rep.total)}), ${rep.clarified} clarified (${pct(rep.clarified, rep.total)}), ${rep.wrong} wrong (${pct(rep.wrong, rep.total)}) of ${rep.total}`,
    ...Object.entries(rep.byTopic).map(([k, t]) => `  ${k}: ${t.correct}/${t.total} correct, ${t.clarified} clarified, ${t.wrong} wrong`),
  ].join('\n');
}
