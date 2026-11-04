// "sales by category and segment" when Category is in Products and Segment is in Customers: the
// question splits by two fields from two linked tables. The one-table readers keep only the first
// field, so this puts the second one back and answers with every combination.

import type { Model } from '../model';
import type { FieldRef } from '../types';
import type { Reply } from './types';
import { answer as chartAnswer } from '../nlq';
import { runQuery } from '../query';
import { fmt, list, pct } from './say';

const same = (a: FieldRef, b: FieldRef) => a.table === b.table && a.column === b.column;

export function crossTableSplit(question: string, r: Reply, model: Model): Reply {
  const v = r.visual;
  if (!v || v.category.length !== 1 || v.series || !v.values.length) return r;
  if (!/\b(by|per|across)\b[^?]*\b(and|by)\b/i.test(question)) return r;
  let a;
  try { a = chartAnswer(question, model); } catch { return r; }
  const cats = (a?.visual.category ?? []).filter(c => c.column && !c.dateLevel);
  if (cats.length < 2) return r;
  // only the case the one-table readers cannot see: the fields come from different tables
  if (new Set(cats.map(c => c.table)).size < 2) return r;
  if (!cats.some(c => same(c, v.category[0]))) return r;
  const pair = cats.slice(0, 2);
  const value = v.values[0];
  let res;
  try { res = runQuery(model, { category: pair, values: [value], filters: v.filters ?? [] }); } catch { return r; }
  if (res.error || res.rows.length < 2) return r;
  const rows = res.rows
    .map(x => ({ label: x.keys.map(k => k.label).join(' / '), n: typeof x.values[0] === 'number' ? x.values[0] : null }))
    .filter((x): x is { label: string; n: number } => x.n !== null)
    .sort((p, q) => q.n - p.n);
  if (rows.length < 2) return r;
  const total = rows.reduce((s, x) => s + x.n, 0);
  const label = value.column && (value.agg ?? 'sum') === 'sum' ? `total ${value.column}` : model.fieldLabel(value);
  const names = pair.map(c => c.column as string);
  const top = rows[0], low = rows[rows.length - 1];
  const share = total > 0 && top.n > 0 ? ` (${pct(top.n / total)} of the total)` : '';
  return {
    ...r,
    text: `By ${list(names)}, the highest ${label} is ${top.label} at ${fmt(model, value, top.n)}${share}, and the lowest is ${low.label} at ${fmt(model, value, low.n)}.`,
    points: [
      `${rows.length} ${names.join(' / ')} combinations. ${names[0]} and ${names[1]} are in different tables, joined through their relationships.`,
      ...rows.slice(0, 5).map((x, i) => `${i + 1}. ${x.label}: ${fmt(model, value, x.n)}`),
    ],
    visual: { ...v, type: 'stackedColumn', category: [pair[0]], series: pair[1], values: [value], title: `${label} by ${names[0]} and ${names[1]}`, sort: { by: 'value', dir: 'desc' } },
  };
}
