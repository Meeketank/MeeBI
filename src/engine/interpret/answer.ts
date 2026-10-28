// Answers with their working shown: what was read, how the number was calculated, how many rows
// it rests on, which blanks were left out, which filters applied, and what was assumed.

import { Model } from '../model';
import { newId } from '../address';
import { runQuery, type QueryInput } from '../query';
import { queryInputFor } from '../taskPlan/queryInput';
import { isError, type Value, type VisualType } from '../types';
import type { Reply } from '../assistant/types';
import { describeQuery, schemaOf, taskQuery } from './index';
import { readQuery, list, type QuerySpec, type Clarification } from './query';

export interface Evidence {
  /** the question as MeeBI read it */
  reading: string;
  /** how the figure was calculated, with numerator and denominator for averages and rates */
  calculation: string[];
  rowsInScope: number;
  rowsTotal: number;
  /** blank cells left out of each metric */
  blanks: { column: string; count: number }[];
  filters: string[];
  assumptions: string[];
  /** the calculation as written for the engine: table, groups, values and filters by name */
  query: string;
}

const num = (v: Value | undefined) => (typeof v === 'number' && Number.isFinite(v) ? v : null);
export function showValue(v: Value | undefined): string {
  if (v === null || v === undefined) return '(Blank)';
  if (typeof v === 'number') return v.toLocaleString('en-US', { maximumFractionDigits: Math.abs(v) < 10 ? 4 : 2 });
  if (isError(v)) return String((v as { error?: string }).error ?? 'error');
  return String(v);
}

function total(model: Model, input: QueryInput): Value | undefined {
  const r = runQuery(model, { ...input, category: [], topN: undefined, sort: undefined });
  return r.error ? undefined : r.totals[0];
}

/** The working behind a reading: rows in scope, blanks left out, and the parts of each average. */
export function evidenceFor(spec: QuerySpec, model: Model): Evidence {
  const tq = taskQuery(spec);
  const input = queryInputFor(model, tq);
  const rowsQ = queryInputFor(model, { ...tq, groupBy: [], metrics: [{ rows: true, aggregation: 'count' }] });
  const rowsInScope = num(total(model, rowsQ)) ?? 0;
  const rowsTotal = num(total(model, { ...rowsQ, filters: [] })) ?? 0;
  const calculation: string[] = [];
  const blanks: Evidence['blanks'] = [];
  spec.metrics.forEach((m, i) => {
    if (m.rows) { calculation.push(`Number of rows: every row counted once (${rowsInScope.toLocaleString('en-US')}).`); return; }
    if (m.measure) {
      const f = model.wb.measures.find(x => x.name.toLowerCase() === m.measure!.toLowerCase());
      calculation.push(`${m.measure} is a measure: ${f?.formula ?? 'its own formula'}.`);
      return;
    }
    const ref = input.values[i];
    const filled = num(total(model, { ...input, values: [{ ...ref, agg: 'count' }] })) ?? rowsInScope;
    const left = Math.max(0, rowsInScope - filled);
    blanks.push({ column: m.field!, count: left });
    const agg = m.agg ?? 'sum';
    if (agg === 'avg') {
      const sum = total(model, { ...input, values: [{ ...ref, agg: 'sum' }] });
      calculation.push(`Average ${m.field} = total ${showValue(sum)} / ${filled.toLocaleString('en-US')} filled rows = ${showValue(num(sum) !== null && filled ? num(sum)! / filled : null)}.`);
    } else if (agg === 'sum') calculation.push(`Total ${m.field} = sum of ${m.field} over ${filled.toLocaleString('en-US')} filled rows.`);
    else if (agg === 'count') calculation.push(`Count of ${m.field} = rows where ${m.field} is filled (${filled.toLocaleString('en-US')}).`);
    else if (agg === 'countDistinct') calculation.push(`Number of different ${m.field} = each value counted once, blanks left out.`);
    else calculation.push(`${agg} of ${m.field} over ${filled.toLocaleString('en-US')} filled rows.`);
  });
  const OP: Record<string, string> = { eq: 'is', neq: 'is not', blank: 'is blank', notBlank: 'is filled', gt: 'above', gte: 'at least', lt: 'below', lte: 'at most' };
  const filters = spec.filters.map(f => f.op === 'in' ? `${f.column} is ${list(f.values ?? [], 'or')}` : f.op === 'between' ? `${f.column} between ${f.value} and ${f.value2}` : `${f.column} ${OP[f.op] ?? f.op}${f.value !== undefined ? ` ${f.value}` : ''}`);
  const groups = spec.groupBy.map(g => g.level ? `${g.column} by ${g.level}` : g.column);
  const values = spec.metrics.map(m => m.rows ? 'COUNTROWS' : m.measure ? `[${m.measure}]` : `${(m.agg ?? 'sum').toUpperCase()}(${spec.table}[${m.field}])`);
  const query = [`FROM ${spec.table}`, groups.length ? `GROUP BY ${groups.join(', ')}` : '', `VALUES ${values.join(', ')}`, filters.length ? `WHERE ${filters.join(' AND ')}` : '', spec.topN ? `${spec.sort === 'asc' ? 'BOTTOM' : 'TOP'} ${spec.topN}` : ''].filter(Boolean).join(' ');
  return { reading: describeQuery(spec), calculation, rowsInScope, rowsTotal, blanks, filters, assumptions: spec.assumptions, query };
}

/** Evidence as plain sentences, for an answer's "how this was worked out" list. */
export function evidenceLines(e: Evidence): string[] {
  return [
    `Read as: ${e.reading}.`,
    ...e.calculation,
    e.rowsInScope === e.rowsTotal ? `Rows used: all ${e.rowsTotal.toLocaleString('en-US')} rows.` : `Rows used: ${e.rowsInScope.toLocaleString('en-US')} of ${e.rowsTotal.toLocaleString('en-US')} rows match the filters.`,
    ...e.blanks.filter(b => b.count > 0).map(b => `Blanks left out: ${b.count.toLocaleString('en-US')} rows have no ${b.column}; they are not counted as zero.`),
    ...(e.filters.length ? [`Filters: ${e.filters.join('; ')}.`] : []),
    ...e.assumptions.map(a => `Assumed: ${a}`),
    `Query: ${e.query}`,
  ];
}

function choicesOf(c: Clarification): Reply['choices'] { return c.choices.map(x => ({ label: x.label, ask: x.ask, ...(x.learn ? { learn: x.learn } : {}) })); }

/** The model with the reading's own formulas (weighted averages, margins, rates) added for this answer only. */
function withDefined(model: Model, spec: QuerySpec): Model {
  if (!spec.define?.length) return model;
  const t = model.wb.tables.find(x => x.name.toLowerCase() === spec.table.toLowerCase());
  const names = new Set(spec.define.map(d => d.name.toLowerCase()));
  const added = spec.define.map(d => ({ id: newId('m'), name: d.name, tableId: t?.id ?? '', formula: d.dax, description: d.description }));
  return new Model({ ...model.wb, measures: [...added, ...model.wb.measures.filter(m => !names.has(m.name.toLowerCase()))] }, model.engine);
}

/** A question answered from the shared reading, with its working shown; asks back when a word is ambiguous. */
export function answerQuestion(question: string, model: Model): Reply | null { return worked(question, model)?.reply ?? null; }

/** The reply, the figures it calculated, and whether anything had to be assumed. */
export function worked(question: string, model: Model): { reply: Reply; figures: number[]; sure: boolean } | null {
  if (!model.wb.tables.length) return null;
  let read;
  try { read = readQuery(question, schemaOf(model)); } catch { return null; }
  if ('clarify' in read) return { reply: { text: read.clarify.question, points: [], followUps: [], confidence: 0.4, choices: choicesOf(read.clarify) }, figures: [], sure: false };
  const spec = read.spec;
  if (!spec.metrics.length) return null;
  model = withDefined(model, spec);
  let input: QueryInput, evidence: Evidence;
  try { input = queryInputFor(model, taskQuery(spec)); evidence = evidenceFor(spec, model); } catch { return null; }
  const result = runQuery(model, input);
  if (result.error || result.totals.some(isError) || result.rows.some(r => r.values.some(isError))) return null;
  const label = evidence.reading.split(' from ')[0];
  let text: string;
  if (!spec.groupBy.length) text = `The ${label} is ${showValue(result.totals[0])}${evidence.filters.length ? ` (${evidence.filters.join('; ')})` : ''}.`;
  else if (!result.rows.length) text = `No rows match ${evidence.filters.join('; ') || 'this question'}.`;
  else {
    const top = result.rows.slice(0, 5).map(r => `${r.keys.map(k => k.label).join(' / ')} ${showValue(r.values[0])}`);
    text = `${label[0].toUpperCase()}${label.slice(1)} by ${spec.groupBy.map(g => g.column).join(' and ')}: ${top.join(', ')}${result.rows.length > 5 ? `, and ${result.rows.length - 5} more` : ''}.`;
  }
  const type: VisualType = (spec.chart as VisualType) ?? (spec.groupBy.length ? (spec.groupBy.some(g => g.level) ? 'line' : 'bar') : 'card');
  const figures = [...result.totals, ...result.rows.flatMap(r => r.values)].map(num).filter((x): x is number => x !== null);
  const reply: Reply = {
    text,
    points: [],
    evidence: evidenceLines(evidence),
    visual: { type, title: label[0].toUpperCase() + label.slice(1), category: input.category, values: input.values, filters: input.filters, format: {}, ...(input.sort ? { sort: input.sort } : {}), ...(input.topN ? { topN: input.topN } : {}) },
    followUps: [],
    confidence: spec.assumptions.length ? 0.7 : 0.85,
  };
  return { reply, figures, sure: !spec.assumptions.length };
}

/** Numbers as written in a sentence ("7,466", "1.2M", "45%"), as plain values. */
export function figuresIn(text: string): number[] {
  const out: number[] = [];
  for (const m of text.matchAll(/(-?\d[\d,]*(?:\.\d+)?)\s*([kmb%])?/gi)) {
    const v = Number(m[1].replace(/,/g, ''));
    if (!Number.isFinite(v)) continue;
    const unit = (m[2] ?? '').toLowerCase();
    out.push(unit === 'k' ? v * 1e3 : unit === 'm' ? v * 1e6 : unit === 'b' ? v * 1e9 : v);
    if (unit === '%') out.push(v / 100);
  }
  return out;
}

/** Two sets of figures agree when one stated number is one calculated number, to the rounding shown. */
export function agrees(stated: number[], calculated: number[]): boolean {
  return stated.some(a => calculated.some(b => Math.abs(a - b) <= Math.max(0.5, Math.abs(b) * 0.006)));
}
