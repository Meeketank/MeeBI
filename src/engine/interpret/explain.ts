// Explain before acting, and pick up again after a question.
//
//   explain(read, model) says what will happen before anything runs: the steps in order, the tables
//   and columns they touch, how many rows each question uses, what was assumed and which business
//   definitions were used. Nothing runs to work this out except row counts.
//   resume(request, read, clarification, choice) puts the person's answer back into the request in
//   place of the sentence that was asked about, so the rest of the request carries on unchanged.

import type { Model } from '../model';
import { runQuery } from '../query';
import { queryInputFor } from '../taskPlan/queryInput';
import { describeAction } from '../prepBrief';
import type { TaskStep } from '../taskPlan/contracts';
import type { Clarification, Choice } from './query';
import type { Interpretation } from './index';

export interface Explanation {
  /** what will happen, in order */
  steps: string[];
  /** the tables and columns the plan reads or changes */
  tables: string[];
  columns: string[];
  /** rows each question or chart uses, when the workbook is open */
  rows: { step: string; inScope: number; total: number }[];
  /** what was assumed, said once each */
  assumptions: string[];
  /** business definitions and remembered words the reading used */
  definitions: string[];
  /** does running the plan change the workbook (as opposed to only answering) */
  changes: boolean;
}

const words = (s: string) => new Set(s.toLowerCase().match(/[a-z0-9]+/g) ?? []);

/**
 * The request with a question answered: the sentence the question was about is replaced by the
 * chosen wording. When the sentence cannot be found as written, the closest sentence is replaced.
 */
export function resume(request: string, read: Interpretation, c: Clarification, choice: Choice): string {
  const said = c.said ?? (read.readings.length === 1 ? read.readings[0].said : undefined);
  if (said && request.includes(said)) return request.replace(said, choice.ask);
  if (read.readings.length <= 1) return choice.ask;
  const want = words(choice.ask);
  let best = read.readings[0], score = -1;
  for (const r of read.readings) {
    const have = words(r.said);
    const s = [...have].filter(w => want.has(w)).length / Math.max(1, have.size);
    if (s > score) { score = s; best = r; }
  }
  return request.includes(best.said) ? request.replace(best.said, choice.ask) : `${request.trim()}\n${choice.ask}`;
}

function stepWords(s: TaskStep): string {
  if (s.kind === 'prepare') return describeAction(s.action);
  if (s.kind === 'profile') return `Profile ${s.columns.join(', ') || 'every column'} in ${s.table}`;
  if (s.kind === 'verify') return `Check ${s.actual} in ${s.table}`;
  const q = s.query;
  const what = q.metrics.map(m => (m.rows ? 'number of rows' : m.measure ?? `${m.aggregation ?? 'sum'} of ${m.column}`)).join(', ');
  return `${s.kind === 'chart' ? `Chart (${s.chartType ?? 'auto'})` : 'Answer'}: ${what} from ${q.table}${q.groupBy.length ? ` by ${q.groupBy.join(', ')}` : ''}${q.filters.length ? `, ${q.filters.length} filter${q.filters.length > 1 ? 's' : ''}` : ''}`;
}

function rowsOf(model: Model, s: TaskStep & { kind: 'query' | 'chart' }): { inScope: number; total: number } | null {
  try {
    const input = queryInputFor(model, { ...s.query, groupBy: [], levels: undefined, topN: undefined, sort: undefined, metrics: [{ rows: true, aggregation: 'count' }] });
    const count = (filters: typeof input.filters) => {
      const r = runQuery(model, { ...input, filters, category: [] });
      const v = r.error ? null : r.totals[0];
      return typeof v === 'number' ? v : null;
    };
    const inScope = count(input.filters), total = count([]);
    return inScope === null || total === null ? null : { inScope, total };
  } catch { return null; }
}

/** What running the reading would do, said before it runs. */
export function explain(read: Interpretation, model?: Model): Explanation {
  const steps = read.plan.steps.map(stepWords);
  const tables = new Set<string>(), columns = new Set<string>();
  const rows: Explanation['rows'] = [];
  let changes = false;
  for (const s of read.plan.steps) {
    if (s.kind === 'prepare') {
      changes = true;
      const a = s.action as unknown as Record<string, unknown>;
      if (typeof a.table === 'string') tables.add(a.table);
      for (const k of ['column', 'columns']) {
        const v = a[k];
        if (typeof v === 'string') columns.add(v);
        else if (Array.isArray(v)) v.filter(x => typeof x === 'string').forEach(x => columns.add(x as string));
      }
      continue;
    }
    if (s.kind === 'query' || s.kind === 'chart') {
      if (s.kind === 'chart') changes = true;
      tables.add(s.query.table);
      for (const m of s.query.metrics) if (m.column) columns.add(m.column);
      for (const g of s.query.groupBy) columns.add(g);
      for (const f of s.query.filters) columns.add(f.column);
      const r = model ? rowsOf(model, s) : null;
      if (r) rows.push({ step: stepWords(s), ...r });
    } else if (s.kind === 'profile' || s.kind === 'verify') tables.add(s.table);
  }
  const assumptions = [...new Set(read.readings.flatMap(r => r.query?.assumptions ?? []))];
  const definitions = [...new Set([
    ...assumptions.filter(a => /\b(?:definition|defined|means|remembered|reporting date|currency)\b/i.test(a)),
    ...read.readings.flatMap(r => (r.query?.define ?? []).map(d => `${d.name}: ${d.description ?? d.dax}`)),
  ])];
  return { steps, tables: [...tables], columns: [...columns], rows, assumptions: assumptions.filter(a => !definitions.includes(a)), definitions, changes };
}
