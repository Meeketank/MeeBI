// Follow-ups: "same chart for Enterprise only", "and in 2025?", "what about by country instead",
// "now exclude Starter", "for all segments", "as a pie", "and profit?".
//
// The new words are read against the same table with the last request's measure, then merged into
// the last reading: what the new words change is replaced, what they add is added, and everything
// else (the measure, the groups, the filters, the chart) carries on. The reading says so.

import type { Schema } from './schema';
import { readQuery, chartOf, list, type QuerySpec, type QueryReading, type QueryFilter } from './query';

const CUE = /^(?:and|but|now|then|also|ok(?:ay)?|so|what\s+about|how\s+about|same|instead|only|just|for\s+(?:all|every|any)|all|as\s+an?|show\s+(?:it|that|this|them)|make\s+it|do\s+(?:it|that|the\s+same)|exclude|excluding|without|except|leave\s+out|in\s+(?:19|20)\d\d|for\s+(?:19|20)\d\d|last|this|previous|by|per|split\s+by|broken\s+down\s+by)\b/i;
const MIDDLE = /\b(?:instead|same\s+(?:chart|thing|again|but|as\s+before)|as\s+well|too|rather\s+than)\b/i;
const STRIP = /^(?:(?:ok(?:ay)?|and|but|now|then|so|also)[\s,]+)*(?:(?:what|how)\s+about\s+|(?:show|do|make)\s+(?:it|that|this|them|the\s+same)\s+|(?:the\s+)?same\s+(?:chart|thing|graph|again|as\s+before)?\s*(?:but\s+)?)?/i;
const ADD = /\b(?:also|as\s+well|too|both|plus|along\s+with)\b/i;
const REPLACE = /\b(?:instead|rather)\b/i;
const ALL = /\b(?:for\s+)?(?:all|every|any)\s+([a-z][\w-]*(?:\s+[a-z][\w-]*)?)\b|\b(?:remove|drop|clear)\s+(?:the\s+)?([a-z][\w-]*)\s+filter\b|\bwithout\s+(?:any\s+)?filters?\b|\bno\s+filters?\b/i;

/** Does this sentence read as a change to the last request rather than a request of its own? */
export function looksLikeFollowUp(said: string): boolean {
  const s = said.trim();
  return CUE.test(s) || MIDDLE.test(s) || s.split(/\s+/).length <= 3;
}

const sameFilterKind = (a: QueryFilter, b: QueryFilter) => a.column === b.column && (a.op === 'between' || a.op === 'gte' || a.op === 'lt' || a.op === 'gt') === (b.op === 'between' || b.op === 'gte' || b.op === 'lt' || b.op === 'gt');
const positive = (f: QueryFilter) => f.op === 'in' || f.op === 'eq';

/** The last reading changed by a follow-up, or null when the words are a request of their own. */
export function readFollowUp(said: string, prev: QuerySpec, schema: Schema): QueryReading | null {
  let delta = said.replace(/[?!.]+$/, '').replace(STRIP, '').replace(/\binstead\b|\brather\b/gi, ' ').replace(/\s+/g, ' ').trim();
  const table = schema.table(prev.table);
  if (!table) return null;
  // "for all segments", "remove the plan filter", "without filters": filters taken off
  const dropCols = new Set<string>();
  let dropAll = false;
  for (let k = 0, m = ALL.exec(delta); m && k < 3; k++, m = ALL.exec(delta)) {
    if (!m[1] && !m[2]) dropAll = true;
    else {
      const col = schema.link(m[1] ?? m[2], { table: table.name, want: 'category', min: 0.7 })[0]?.field;
      if (!col) break;
      dropCols.add(col.name);
    }
    delta = delta.replace(m[0], ' ').replace(/\s+/g, ' ').trim();
  }
  const chart = chartOf(delta.toLowerCase());
  // the new words alone: do they name a number of their own ("and profit?")?
  const alone = delta ? readQuery(delta, schema) : null;
  const ownMetric = alone && 'spec' in alone && alone.spec.table === table.name && alone.spec.metrics.some(m => m.measure || (m.field && table.fields.find(f => f.name === m.field)?.isNumber)) ? alone.spec : null;
  // the new words read with the last measure, so a value or a period lands on the right table
  const carrier = `${prev.metrics.map(m => (m.rows ? 'number of rows' : m.measure ? m.measure : `${m.agg === 'avg' ? 'average' : m.agg === 'countDistinct' ? 'number of different' : 'total'} ${m.field}`)).join(' and ')} ${schema.tables.length > 1 ? `in ${table.name} ` : ''}${delta}`.trim();
  const withPrev = delta ? readQuery(carrier, schema) : { spec: { ...prev, filters: [], groupBy: [], assumptions: [] } as QuerySpec };
  if ('clarify' in withPrev) return ownMetric ? null : withPrev;
  const d = withPrev.spec;
  if (d.table !== prev.table) return null;
  const spec: QuerySpec = { ...prev, assumptions: [], filters: [...prev.filters], groupBy: [...prev.groupBy] };
  // the measure: replaced when the new words name one ("and profit?"), added when they say "also"
  if (ownMetric) spec.metrics = ADD.test(said) ? [...prev.metrics, ...ownMetric.metrics.filter(m => !prev.metrics.some(p => (p.field ?? p.measure) === (m.field ?? m.measure)))] : ownMetric.metrics;
  if (ownMetric?.define) spec.define = [...(prev.define ?? []), ...ownMetric.define];
  // groups: new ones replace the old with "instead" or a new "by"; dates carry their grain
  const newGroups = d.groupBy.filter(g => !prev.groupBy.some(p => p.column === g.column && p.level === g.level));
  if (newGroups.length) spec.groupBy = REPLACE.test(said) || /\b(?:by|per)\b/i.test(delta) ? d.groupBy : [...prev.groupBy, ...newGroups];
  // filters: a new condition on a column replaces the old one of the same kind; exclusions add up
  if (dropAll) spec.filters = [];
  spec.filters = spec.filters.filter(f => !dropCols.has(f.column));
  for (const f of d.filters) {
    if (positive(f) || f.op === 'between' || f.op === 'gte' || f.op === 'lt' || f.op === 'gt') spec.filters = spec.filters.filter(x => !(sameFilterKind(x, f) && (positive(x) || x.op === 'between' || x.op === 'gte' || x.op === 'lt' || x.op === 'gt')));
    if (!spec.filters.some(x => JSON.stringify(x) === JSON.stringify(f))) spec.filters.push(f);
  }
  if (chart.chart) spec.chart = chart.chart;
  if (d.topN !== undefined || d.sort) { spec.topN = d.topN; spec.sort = d.sort; }
  const kept = [prev.metrics.length && !ownMetric ? 'the measure' : '', prev.groupBy.length && !newGroups.length ? 'the groups' : '', prev.filters.some(f => spec.filters.includes(f)) ? 'the filters' : '', prev.chart && !chart.chart ? 'the chart' : ''].filter(Boolean);
  spec.assumptions = [...(kept.length ? [`Carried on from the last request: ${list(kept, 'and')}.`] : []), ...d.assumptions.filter(a => !/^I did not use/.test(a))];
  return { spec };
}
