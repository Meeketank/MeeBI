// Checking an answer against a second, independent reading of the same question.
//
// An answer's working is shown only when the second reading asked the same thing: the same
// table, the same metric (column and how it is summarised, or the same measure), the same split,
// the same period and the same filters. One matching number is not enough: "9 leavers" and
// "9 departments" share a number but not a question.
//
// Every answer then says which of its figures passed a check, which failed, and which were not
// checked at all, so nothing reads as verified that was not.

import type { Model } from '../model';
import type { FieldRef, Visual, VisualFilter } from '../types';
import type { Reply, Verification } from '../assistant/types';
import type { Proof } from '../analyst/types';

type Shape = Pick<Visual, 'category' | 'values' | 'filters'>;

const fmtFig = (x: number) => (Math.abs(x) < 1 && x !== 0 ? `${+(x * 100).toFixed(2)}%` : x.toLocaleString('en-US', { maximumFractionDigits: 2 }));
const close = (a: number, b: number) => Math.abs(a - b) <= Math.max(0.5, Math.abs(b) * 0.006);
/** A four-digit year ("in 2023") is a label, not a figure. */
const isYear = (raw: string) => /^(19|20)\d\d$/.test(raw);

/** The figures a sentence states, with the text they were written as (years left out). */
export function statedFigures(text: string): { raw: string; value: number; alt?: number }[] {
  const out: { raw: string; value: number; alt?: number }[] = [];
  // "1.2M" and "45%" carry a unit; "5 months" and "3 bars" do not
  for (const m of text.matchAll(/(?<![\w.])(-?(?:\d{1,3}(?:,\d{3})+|\d+)(?:\.\d+)?)(?:\s?([kmb])(?![a-z])|\s?(%))?/gi)) {
    const unit = (m[2] ?? m[3] ?? '').toLowerCase();
    if (!unit && isYear(m[1])) continue;
    const v = Number(m[1].replace(/,/g, ''));
    if (!Number.isFinite(v)) continue;
    const value = unit === 'k' ? v * 1e3 : unit === 'm' ? v * 1e6 : unit === 'b' ? v * 1e9 : v;
    const raw = m[0].trim();
    if (!out.some(x => x.raw === raw)) out.push({ raw, value, ...(unit === '%' ? { alt: v / 100 } : {}) });
  }
  return out;
}

function tableOf(model: Model, f: FieldRef): string | undefined {
  if (f.measure) return model.measure(f.measure)?.tableId;
  return f.table;
}

/**
 * A column counted where it is never blank counts the rows themselves, and so does a distinct count
 * of a column that is filled and different on every row (an ID).
 */
function countsRows(model: Model, f: FieldRef): boolean {
  if ((f.agg !== 'count' && f.agg !== 'countDistinct') || !f.table || !f.column) return false;
  const ds = model.dataset(f.table);
  const i = ds?.headers.indexOf(f.column) ?? -1;
  if (!ds || i < 0) return false;
  const col = ds.cols[i];
  if (!col.every(v => v !== null && v !== undefined && v !== '')) return false;
  return f.agg === 'count' || new Set(col.map(v => String(v).trim().toLowerCase())).size === col.length;
}

const DAY = (y: number, m: number, d: number) => Math.round((Date.UTC(y, m - 1, d) - Date.UTC(1899, 11, 30)) / 86400000);

/** A category key as a value: "syes" is the text yes, "n5" the number 5; a period key ("y2024") as its days. */
function keyValue(k: string): { text?: string; range?: [number, number] } {
  let m: RegExpExecArray | null;
  if ((m = /^y(\d{4})$/.exec(k))) return { range: [DAY(+m[1], 1, 1), DAY(+m[1] + 1, 1, 1) - 1] };
  if ((m = /^q(\d{4})-([1-4])$/.exec(k))) { const y = +m[1], q = +m[2]; return { range: [DAY(y, q * 3 - 2, 1), (q === 4 ? DAY(y + 1, 1, 1) : DAY(y, q * 3 + 1, 1)) - 1] }; }
  if ((m = /^ym(\d{4})-(\d{1,2})$/.exec(k))) { const y = +m[1], mo = +m[2]; return { range: [DAY(y, mo, 1), (mo === 12 ? DAY(y + 1, 1, 1) : DAY(y, mo + 1, 1)) - 1] }; }
  if ((m = /^d(\d+)$/.exec(k))) return { range: [+m[1], +m[1]] };
  if (/^[snb]/.test(k)) return { text: k.slice(1).toLowerCase() };
  return { text: k.toLowerCase() };
}

function metricKey(model: Model, f: FieldRef): string {
  if (f.measure) {
    // a measure that only adds up one column (Total Revenue = SUM(Sales[Revenue])) is that sum, so the two readings can be compared
    const m = model.measure(f.measure);
    const sumOf = m && /^\s*SUM\s*\(\s*'?[^'[]+?'?\s*\[([^\]]+)\]\s*\)\s*$/i.exec(m.formula);
    if (sumOf) return `sum of ${sumOf[1]}`;
    return `measure ${m?.name ?? f.measure}`;
  }
  if (countsRows(model, f)) return `number of rows of ${tableName(model, f.table)}`;
  return `${f.agg ?? 'sum'} of ${f.column}`;
}

const tableName = (model: Model, id?: string) => model.wb.tables.find(t => t.id === id)?.name ?? id ?? '?';

function groupKey(f: FieldRef): string { return `${f.column ?? f.measure}${f.dateLevel ? ` by ${f.dateLevel}` : ''}`; }

function filterKey(model: Model, f: VisualFilter): string {
  const col = f.field.column ?? model.measure(f.field.measure)?.name ?? '?';
  if (f.rel) return `${col} ${f.rel.when} ${f.rel.n} ${f.rel.unit}`;
  if (f.topN) return `${col} top ${f.topN.n}`;
  const span = (lo: number, hi: number) => `${col} from day ${Math.floor(lo)} to day ${Math.floor(hi)}`;
  if (f.values) {
    const vs = f.values.map(v => keyValue(String(v)));
    // one period ("in 2024") is the same rows as the dates between its first and last day
    if (vs.length === 1 && vs[0].range) return span(vs[0].range[0], vs[0].range[1]);
    const texts = vs.map(v => v.text ?? `day ${v.range![0]}-${v.range![1]}`).sort();
    return texts.length === 1 ? `${col} is ${texts[0]}` : `${col} is one of ${texts.join(', ')}`;
  }
  const v = String(f.value ?? '').trim().toLowerCase();
  if (f.op === 'between' && !f.and && Number.isFinite(Number(f.value)) && Number.isFinite(Number(f.value2))) return span(Number(f.value), Number(f.value2));
  if ((f.op ?? 'eq') === 'eq' && !f.and) return `${col} is ${v}`;
  return `${col} ${f.op} ${v}${f.value2 !== undefined ? ` and ${String(f.value2).toLowerCase()}` : ''}${f.and ? ` and ${f.and.op} ${f.and.value ?? ''}` : ''}`;
}

/** Filters that change which rows a figure is worked out from (a visual's own grouping filters do not). */
const rowFilters = (fs: VisualFilter[] | undefined) => (fs ?? []).filter(f => !f.group && !f.axis);

const sameSet = (a: string[], b: string[]) => a.length === b.length && [...a].sort().every((x, i) => x === [...b].sort()[i]);

/** What an answer calculated, read from its chart or, failing that, from what it was about. */
export function shapeOf(r: Reply): Shape | null {
  if (r.visual?.values?.length) return { category: r.visual.category ?? [], values: r.visual.values, filters: r.visual.filters ?? [] };
  if (r.topic?.values.length) return { category: r.topic.dim ? [r.topic.dim] : [], values: r.topic.values, filters: r.topic.filters };
  return null;
}

/**
 * How two readings of a question differ, in words. Empty when they ask for the same thing:
 * table, metric, split and period, and filters all match.
 */
export function readingDifferences(model: Model, answer: Shape, check: Shape): string[] {
  const out: string[] = [];
  const tablesOf = (s: Shape) => [...new Set(s.values.map(v => tableOf(model, v)).filter((x): x is string => !!x))].map(id => tableName(model, id));
  const ta = tablesOf(answer), tc = tablesOf(check);
  if (!sameSet(ta, tc)) out.push(`table: the answer used ${ta.join(', ') || 'no table'}, the check used ${tc.join(', ') || 'no table'}`);
  const ma = answer.values.map(v => metricKey(model, v)), mc = check.values.map(v => metricKey(model, v));
  // the answer may show more numbers than the check works out; its first one must be the check's
  if (!ma.length || !mc.length || ma[0] !== mc[0]) out.push(`metric: the answer shows ${ma[0] ?? 'nothing'}, the check worked out ${mc[0] ?? 'nothing'}`);
  const ga = answer.category.map(groupKey), gc = check.category.map(groupKey);
  if (!sameSet(ga, gc)) out.push(`split: the answer is ${ga.length ? `by ${ga.join(' and ')}` : 'one overall figure'}, the check is ${gc.length ? `by ${gc.join(' and ')}` : 'one overall figure'}`);
  const fa = rowFilters(answer.filters).map(f => filterKey(model, f)), fc = rowFilters(check.filters).map(f => filterKey(model, f));
  if (!sameSet(fa, fc)) out.push(`filters or period: the answer kept ${fa.length ? fa.join('; ') : 'every row'}, the check kept ${fc.length ? fc.join('; ') : 'every row'}`);
  return out;
}

/**
 * The verification of an answer that the shared reading also worked out. The working is trusted
 * only when the readings match; then each stated figure either matches a calculated one (passed),
 * or, for a single overall figure, contradicts it (failed), or is left as not checked.
 */
export function checkAgainstReading(model: Model, r: Reply, own: { reply: Reply; figures: number[] }): { match: boolean; verification: Verification } {
  const stated = figuresOfReply(r);
  const answer = shapeOf(r), check = own.reply.visual ? shapeOf(own.reply) : null;
  if (!answer || !check) {
    return { match: false, verification: { passed: [], failed: [], notChecked: stated.map(s => `${s.raw}: not worked out a second way (the answer does not say which table and column it used).`) } };
  }
  const diffs = readingDifferences(model, answer, check);
  if (diffs.length) {
    return { match: false, verification: { passed: [], failed: [], notChecked: stated.map(s => `${s.raw}: not checked, because the second reading asked something else (${diffs.join('; ')}).`) } };
  }
  const v: Verification = { passed: [], failed: [], notChecked: [] };
  const hit = (s: { value: number; alt?: number }) => own.figures.find(b => close(s.value, b) || (s.alt !== undefined && close(s.alt, b)));
  // gaps and shares between checked figures ("the lead is 431 (6.13%)", "25.6% of the total")
  const figs = own.figures.slice(0, 60);
  // a plain figure can be a gap between two checked ones; a percentage can be a gap or a share
  const gaps: { v: number; how: string }[] = [], pcts: { v: number; how: string }[] = [];
  for (const a of figs) for (const b of figs) {
    if (a === b) continue;
    if (a > b) gaps.push({ v: a - b, how: `${fmtFig(a)} - ${fmtFig(b)}` });
    if (b) pcts.push({ v: ((a - b) / Math.abs(b)) * 100, how: `the gap between ${fmtFig(a)} and ${fmtFig(b)}, as a share of ${fmtFig(b)}` });
    if (b > a && b) pcts.push({ v: (a / b) * 100, how: `${fmtFig(a)} as a share of ${fmtFig(b)}` });
  }
  const pctClose = (raw: string, x: number, y: number) => Math.abs(x - y) <= 0.5 * 10 ** -(/\.(\d+)/.exec(raw)?.[1].length ?? 0) + 1e-9;
  for (const s of stated) {
    const b = hit(s);
    const d = b !== undefined ? undefined : s.alt !== undefined ? pcts.find(x => pctClose(s.raw, s.value, x.v)) : gaps.find(x => Math.abs(x.v) >= 1 && close(s.value, x.v));
    if (b !== undefined) v.passed.push(`${s.raw}: worked out again from the same table, metric, split, period and filters (${fmtFig(b)}).`);
    else if (d) v.passed.push(`${s.raw}: follows from figures that were checked (${d.how}).`);
    else v.notChecked.push(`${s.raw}: not among the figures the check worked out.`);
  }
  // one overall figure, read the same way both times: a stated figure that is not it is a contradiction
  if (!check.category.length && new Set(own.figures).size === 1 && !v.passed.length && stated.length) {
    const s = stated[0];
    v.notChecked = v.notChecked.filter(x => !x.startsWith(`${s.raw}:`));
    v.failed.push(`${s.raw}: the same reading works out ${fmtFig(own.figures[0])}.`);
  }
  return { match: v.passed.length > 0 && !v.failed.length, verification: v };
}

/** Each figure a reply states, once. */
function figuresOfReply(r: Reply) {
  const seen = new Set<string>();
  return [r.text, ...r.points].flatMap(statedFigures).filter(x => !seen.has(x.raw) && !!seen.add(x.raw));
}

/** The verification of an answer whose working is its own single calculation: shown, not recomputed. */
export function workedOnce(r: Reply): Verification {
  return { passed: [], failed: [], notChecked: figuresOfReply(r).map(s => `${s.raw}: worked out once, as shown under "How this was worked out"; not recomputed a second way.`) };
}

/** An answer with no working at all: every figure it states is not checked. */
export function unchecked(r: Reply): Verification {
  return { passed: [], failed: [], notChecked: figuresOfReply(r).map(s => `${s.raw}: not checked a second way.`) };
}

/** The verification of the analyst's answers, from their proofs. */
export function fromProofs(proofs: Proof[]): Verification {
  const v: Verification = { passed: [], failed: [], notChecked: [] };
  for (const p of proofs) {
    for (const c of p.checks) {
      if (c.ok === true) v.passed.push(`${c.claim}: ${c.how}`);
      else if (c.ok === false) v.failed.push(`${c.claim}: ${c.how}`);
    }
    v.notChecked.push(...(p.notChecked ?? []));
  }
  return v;
}

/** "3 passed, 1 failed, 2 not checked" */
export function verificationSummary(v: Verification): string {
  const n = (k: number, w: string) => `${k} ${w}`;
  return [n(v.passed.length, 'passed'), n(v.failed.length, 'failed'), n(v.notChecked.length, 'not checked')].join(', ');
}
