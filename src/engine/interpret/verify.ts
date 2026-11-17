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
import { runQuery } from '../query';

type Shape = Pick<Visual, 'category' | 'values' | 'filters'>;

const fmtFig = (x: number) => (Math.abs(x) < 1 && x !== 0 ? `${+(x * 100).toFixed(2)}%` : x.toLocaleString('en-US', { maximumFractionDigits: 2 }));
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
  // a figure matches when it is the calculated one as rounded for the sentence ("4.13" is 4.125 to 4.135,
  // never any figure within half a unit, which would let every average of 4-point ratings pass)
  const near = (raw: string, a: number, b: number) => {
    const m = /(-?[\d,]*\d)(?:\.(\d+))?\s?([kmb%])?/i.exec(raw);
    const dec = m?.[2]?.length ?? 0, unit = (m?.[3] ?? '').toLowerCase();
    const scale = unit === 'k' ? 1e3 : unit === 'm' ? 1e6 : unit === 'b' ? 1e9 : 1;
    return Math.abs(a - b) <= 0.5 * 10 ** -dec * scale + Math.abs(b) * 1e-6 + 1e-9;
  };
  const hit = (s: { raw: string; value: number; alt?: number }) => own.figures.find(b => near(s.raw, s.value, b) || (s.alt !== undefined && near(s.raw.replace('%', ''), s.alt * 100, b * 100)));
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
    const d = b !== undefined ? undefined : s.alt !== undefined ? pcts.find(x => pctClose(s.raw, s.value, x.v)) : gaps.find(x => Math.abs(x.v) >= 1 && near(s.raw, s.value, x.v));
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

/**
 * A second, independent working of an answer's own chart: each group's figure is worked out on its
 * own, by filtering the rows to that group (the way a person would with a filter in Excel), not by
 * the grouped pass that made the answer. Where the numbers' table reaches a group only through
 * another table, the filter is let through every link both ways, which is how Power BI would get it.
 * Null when the answer has no chart or table behind it to work out again.
 */
export function recheck(model: Model, r: Reply, opts: { maxGroups?: number } = {}): Verification | null {
  const shape = shapeOf(r);
  if (!shape || shape.category.length > 1 || !shape.values.length) return null;
  const v = shape.values[0];
  const dim = shape.category[0];
  const filters = shape.filters ?? [];
  const vt = tableOf(model, v);
  if (!vt) return null;
  // a group or filter the numbers' table cannot reach by its own links: let filters through every link both ways
  const reach = model.reachable(vt);
  const far = [dim?.table, ...filters.map(f => f.field.table)].some(t => t && !t.startsWith('\u0000') && model.table(t) && !reach.has(t) && !model.reachable(t).has(vt));
  const both: VisualFilter[] = far ? model.wb.relationships.filter(x => x.active).map(x => ({ field: { table: '\u0000rel', column: x.id }, value: 'both' })) : [];
  const figures: number[] = [];
  const num = (x: unknown) => (typeof x === 'number' && Number.isFinite(x) ? x : null);
  // the figures the answer's own chart shows, group by group, to hold each one against its second working:
  // a group whose two workings differ is a failed check, even when its figure happens to equal another group's
  const shown = new Map<string, number | null>();
  let shownTotal: number | null = null;
  try {
    const res = runQuery(model, { category: dim ? [dim] : [], values: [v], filters });
    if (!res.error) {
      shownTotal = num(res.totals[0]);
      if (dim) for (const row of res.rows) if (row.keys[0]) shown.set(row.keys[0].key, num(row.values[0]));
    }
  } catch { /* nothing to compare with */ }
  const differ = (a: number, b: number) => Math.abs(a - b) > Math.max(1e-9, Math.abs(b) * 1e-9);
  const failed: string[] = [];
  const total = num(model.fieldValue(v, [...filters, ...both]));
  if (total !== null) figures.push(total);
  if (total !== null && shownTotal !== null && differ(shownTotal, total)) failed.push(`Total: the answer works out ${fmtFig(shownTotal)}, but counting the rows again on their own gives ${fmtFig(total)}.`);
  if (dim) {
    if (!dim.table || !dim.column) return null;
    const keys = (() => {
      const ds = model.dataset(dim.table);
      const fc = model.fieldCodes(dim);
      return ds && fc ? fc.keys.slice(0, 5000) : [];
    })();
    const big = [...model.wb.tables].reduce((s, t) => s + (model.dataset(t.id)?.rowCount ?? 0), 0) > 1_000_000;
    const max = opts.maxGroups ?? (big ? 12 : 40);
    // the groups the answer names first are the ones checked
    const said = [r.text, ...r.points].join(' ').toLowerCase();
    const named = keys.filter(k => k.label && said.includes(String(k.label).toLowerCase()));
    const order = [...named, ...keys.filter(k => !named.includes(k))].slice(0, max);
    for (const k of order) {
      const x = num(model.fieldValue(v, [...filters, { field: { table: dim.table, column: dim.column, ...(dim.dateLevel ? { dateLevel: dim.dateLevel } : {}) }, values: [k.key] }, ...both]));
      if (x !== null) figures.push(x);
      const a = shown.get(k.key);
      if (a !== undefined && a !== null && x !== null && differ(a, x)) failed.push(`${k.label || '(blank)'}: the answer works out ${fmtFig(a)}, but filtering the rows to ${k.label || '(blank)'} on their own gives ${fmtFig(x)}.`);
      else if ((a === undefined || a === null) && x !== null && x !== 0 && shown.size) failed.push(`${k.label || '(blank)'}: the answer leaves it out, but filtering the rows to it on their own gives ${fmtFig(x)}.`);
    }
    figures.push(keys.length);
  }
  if (!figures.length) return null;
  const c = checkAgainstReading(model, r, { reply: r, figures });
  c.verification.failed.push(...failed);
  // the second working was done here: say so in words a reader follows
  c.verification.passed = c.verification.passed.map(s => s.replace(/worked out again from the same table, metric, split, period and filters/, 'worked out again by filtering the rows to it on their own'));
  c.verification.notChecked = c.verification.notChecked.map(s => s.replace(/not among the figures the check worked out\./, 'not worked out a second way (it is not one of the group totals).'));
  return c.verification;
}
