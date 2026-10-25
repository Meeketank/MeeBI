// "Summarise this data" / "how are we doing": the short briefing an analyst would give after
// a first look. What each row is, the key total, how it moved year by year, where most of it
// comes from, what loses money, and the strongest findings from the insight search.

import type { Model } from '../model';
import { runQuery } from '../query';
import { findInsights } from '../insights';
import { mainProfile, mainDate } from './read';
import type { Reply } from './types';
import { fmt, list, change, pct, cap, labelOf } from './say';
import { pointsOf } from './charts';
import { splitFor, marginPair } from './solve';
import type { FieldRef } from '../types';
import { realRows } from '../bigStats';
import { highLowSentence } from '../ranking';

export function overview(model: Model): Reply | null {
  const p = mainProfile(model);
  if (!p) return null;
  const table = p.table.id;
  const main = model.wb.measures.find(m => m.tableId === table && /^\s*=?\s*SUM\s*\(/i.test(m.formula));
  const col = p.money ?? p.sums[0];
  const value: FieldRef | undefined = main ? { measure: main.id } : col ? { table, column: col.name, agg: 'sum' } : undefined;
  const points: string[] = [];
  const many = p.subject.many === 'rows' ? 'rows' : p.subject.many;
  let text = `${model.table(table)?.name ?? 'The table'} has ${realRows(model, table).toLocaleString('en-US')} ${many}.`;
  if (p.story && p.subject.many !== 'rows') text += ' ' + p.story.replace(/\s+$/, '').replace(/([^.])$/, '$1.');
  if (value) {
    const label = labelOf(model, value);
    const total = model.fieldValue(value, []);
    text += ` ${cap(label)} comes to ${fmt(model, value, total as number)}.`;
    const date = mainDate(model, table);
    if (date) {
      const years = pointsOf(runQuery(model, { category: [{ ...date, dateLevel: 'year' }], values: [value], filters: [], sort: { by: 'category', dir: 'asc' } }));
      if (years.length >= 2) points.push(`By year: ${list(years.map((y, i) => (i ? `${y.label} ${fmt(model, value, y.x)} (${change(years[i - 1].x, y.x)})` : `${y.label} ${fmt(model, value, y.x)}`)))}.`);
    }
    const dim = splitFor(model, table);
    if (dim) {
      const pts = pointsOf(runQuery(model, { category: [dim], values: [value], filters: [], sort: { by: 'value', dir: 'desc' } }));
      const t = pts.reduce((s, x) => s + x.x, 0);
      if (pts.length >= 2 && t > 0) points.push(`By ${model.fieldLabel(dim)}, ${highLowSentence(pts.map(p => ({ label: p.label, value: p.x })), v => pct(v / t), { high: 'largest', low: 'smallest' })}.`);
    }
    const margin = marginPair(model, table);
    if (margin) {
      const pr = model.fieldValue(margin.profit, []) as number, sa = model.fieldValue(margin.sales, []) as number;
      if (sa) points.push(`Overall margin is ${pct(pr / sa)} (${fmt(model, margin.profit, pr)} of ${model.fieldLabel(margin.profit).replace(/^Sum of /, '').toLowerCase()} on ${fmt(model, margin.sales, sa)} of ${model.fieldLabel(margin.sales).replace(/^Sum of /, '').toLowerCase()}).`);
    }
  }
  for (const i of findInsights(model.wb, model, [], 6).filter(i => i.kind !== 'summary' && i.kind !== 'quality').slice(0, 3)) points.push(`${i.title.replace(/\.$/, '')}. ${i.detail}`);
  const label = value ? labelOf(model, value) : 'it';
  return { text, points, followUps: [`${label} trend`, `where are we losing money?`, `what drives ${label}?`], confidence: 0.9, topic: value ? { values: [value], filters: [] } : undefined };
}
