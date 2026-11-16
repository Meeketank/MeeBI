// Working out a plan's answer from the data and saying it: the direct answer first, in one
// sentence with the real figure, then the context a good analyst adds without being asked
// (share of the whole, change on the previous period, the runner-up, the trend), and a chart
// of it that can be added to a report.

import type { FieldRef, Visual, VisualFilter } from '../types';
import type { Model } from '../model';
import { runQuery } from '../query';
import { serialToParts } from '../values';
import type { Plan, TimeSel } from './read';
import { mainDate, timeFilter, labelOfKey, profitColumn, mainProfile as mainProfileCache } from './read';
import type { Reply, Topic } from './types';
import { fmt, pct, list, change, cap, labelOf, times, sayScope, friendlyLabel } from './say';
import { describeTrend, describeRanking, pointsOf, addsUp, partialLast, pearson, strength } from './charts';
import { deltaDrivers, sayDelta, standout } from './why';
import { solveRecords, listRecords } from './records';
import { askBig } from '../bigStats';
import { reachPlan, type Reach } from './reach';

const num = (v: unknown) => (typeof v === 'number' && isFinite(v) ? v : NaN);
const where = (p: Plan) => {
  const sc = p.scope.filter(s => !(/(leavers?|attrition)/i.test(p.values[0]?.label ?? '') && /^who left/i.test(s)));
  return sayScope(sc);
};

function chart(p: Plan, type: Visual['type'], extra: Partial<Visual> = {}): Omit<Visual, 'id' | 'layout'> {
  return { type, category: p.dim ? [p.dim] : [], values: p.values.slice(0, type === 'scatter' ? 1 : 2), secondary: type === 'scatter' ? p.values.slice(1, 2) : undefined, filters: p.filters, format: { showLegend: true, showLabels: type === 'bar' }, title: '', ...extra };
}

/** The period just before a time filter (2023 for 2024, Feb 2024 for Mar 2024). */
function previousPeriod(f: VisualFilter): { filter: VisualFilter; label: string } | null {
  if (f.op !== 'between') return null;
  const a = Math.floor(Number(f.value)), b = Math.floor(Number(f.value2));
  const pa = serialToParts(a), pb = serialToParts(b);
  const serial = (y: number, m: number, d: number) => Math.round((Date.UTC(y, m - 1, d) - Date.UTC(1899, 11, 30)) / 86400000);
  const MON = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
  let from: number, to: number, label: string;
  if (pa.m === 1 && pa.d === 1 && pb.m === 12 && pb.d === 31 && pa.y === pb.y) { from = serial(pa.y - 1, 1, 1); to = serial(pa.y - 1, 12, 31); label = String(pa.y - 1); }
  else if (pa.d === 1 && pa.y === pb.y && pb.m - pa.m === 2) { const m = pa.m - 3 < 1 ? pa.m + 9 : pa.m - 3, y = pa.m - 3 < 1 ? pa.y - 1 : pa.y; from = serial(y, m, 1); to = serial(m + 2 === 12 ? y + 1 : y, m + 2 === 12 ? 1 : m + 3, 1) - 1; label = `Q${Math.ceil(m / 3)} ${y}`; }
  else if (pa.d === 1 && pa.y === pb.y && pa.m === pb.m) { const m = pa.m === 1 ? 12 : pa.m - 1, y = pa.m === 1 ? pa.y - 1 : pa.y; from = serial(y, m, 1); to = a - 1; label = `${MON[m - 1]} ${y}`; }
  else return null;
  return { filter: { ...f, value: String(from), value2: String(to + 0.99999) }, label };
}

const BRIEF = /\b(?:tell\s+me\s+(?:more\s+)?about|how\s+(?:is|are|was|were|did|does|do|has|have)\b.*\b(?:doing|performing|perform(?:ed)?|going|done|faring)|performance\s+(?:of|for)|\bperformance\b|overview\s+(?:of|for)|summary\s+(?:of|for)|summari[sz]e|deep\s*-?dive|profile\s+(?:of|for)|everything\s+about|status\s+of|report\s+(?:on|for)|scorecard)\b/i;

/** The facts a manager wants on one slice: profit and margin, how many and how big, the trend, and what sits inside it. */
function sliceBrief(p: Plan, model: Model, value: FieldRef, x: number): string[] {
  const out: string[] = [];
  const vf = p.filters.find(fl => fl.values?.length === 1);
  if (!vf || !p.table) return out;
  const prof = mainProfileCache(model, p.table);
  if (!prof) return out;
  const rest = p.filters.filter(fl => fl !== vf);
  const name = labelOfKey(model, vf.field, vf.values![0]);
  const f = (v: FieldRef, n: number) => fmt(model, v, n);
  const all = num(model.fieldValue(value, rest));
  // profit and margin, against the whole
  const pc = profitColumn(prof.sums);
  if (pc && pc.name !== value.column) {
    const pf: FieldRef = { table: p.table, column: pc.name, agg: 'sum' };
    const py = num(model.fieldValue(pf, p.filters)), pAll = num(model.fieldValue(pf, rest));
    if (isFinite(py) && x) {
      const m = py / x, mAll = isFinite(pAll) && all ? pAll / all : NaN;
      out.push(`${pc.name} is ${f(pf, py)}, a ${pct(m)} margin${isFinite(mAll) ? ` against ${pct(mAll)} overall (${Math.abs(m - mAll) < 0.005 ? 'about the same' : m > mAll ? 'better' : 'worse'})` : ''}.`);
    }
  }
  // how many rows, and how big each one is
  const cnt: FieldRef = { table: p.table, column: prof.countCol.name, agg: 'count' };
  const n = num(model.fieldValue(cnt, p.filters)), nAll = num(model.fieldValue(cnt, rest));
  if (n > 0 && nAll > 0) {
    const each = x / n, eachAll = all / nAll;
    out.push(`It has ${n.toLocaleString('en-US')} ${n === 1 ? prof.subject.one : prof.subject.many} (${pct(n / nAll)} of them), averaging ${f(value, each)} each against ${f(value, eachAll)} overall.`);
  }
  // the latest two years
  const d = mainDate(model, p.table);
  // a joining or birth date says when each row started, not when the amount happened: no trend from it
  if (d && !/hire|join|birth|dob|start|enrol|open(?:ed|ing)?\s*date|since/i.test(d.column ?? '') && !p.filters.some(fl => fl.op === 'between')) {
    const yrs = pointsOf(runQuery(model, { category: [{ ...d, dateLevel: 'year' }], values: [value], filters: p.filters, sort: { by: 'category', dir: 'asc' } }));
    if (yrs.length >= 2) {
      const a = yrs[yrs.length - 2], b = yrs[yrs.length - 1];
      out.push(`By year it went from ${f(value, a.x)} in ${a.label} to ${f(value, b.x)} in ${b.label} (${change(a.x, b.x)}).`);
    }
  }
  // what sits inside it: the best and the weakest of the next category
  const inner = prof.categories.find(c => c.name !== vf.field.column);
  if (inner) {
    const g = pointsOf(runQuery(model, { category: [{ table: p.table, column: inner.name }], values: [value], filters: p.filters, sort: { by: 'value', dir: 'desc' }, maxGroups: 500 }));
    if (g.length >= 2 && x) out.push(`Inside ${name}, the biggest ${inner.name} is ${g[0].label} (${f(value, g[0].x)}, ${pct(g[0].x / x)}) and the smallest ${g[g.length - 1].label} (${f(value, g[g.length - 1].x)}).`);
  }
  return out;
}

/**
 * Work out a plan's answer. Numbers on one table split by a column on another that it does not
 * point to (sales on Orders by product category) are first moved to the table that reaches both.
 */
export function solvePlan(p: Plan, model: Model): Reply | null {
  let reach: Reach;
  try { reach = reachPlan(p, model); } catch { reach = { plan: p }; }
  const r = solvePlanAt(reach.plan, model);
  if (!r || (!reach.note && !reach.bridged)) return r;
  if (reach.bridged) {
    const res = r.visual ? runQuery(model, { category: r.visual.category, values: r.visual.values, filters: r.visual.filters ?? [] }) : null;
    r.caveats = [...(r.caveats ?? []), ...(res?.notes ?? [])];
  }
  if (reach.note) r.evidence = [reach.note, ...(r.evidence ?? [])];
  return r;
}

function solvePlanAt(p: Plan, model: Model): Reply | null {
  if (p.records) {
    const prof = mainProfileCache(model, p.table);
    const r = prof ? (p.records === 'rank' ? solveRecords(p, model, prof) : listRecords(p, model, prof)) : null;
    if (r) return r;
  }
  if (p.rate) { const r = solveRate(p, model); if (r) return r; }
  const value = p.values[0];
  const label = labelOf(model, value);
  const f = (x: number) => fmt(model, value, x);
  const adds = !p.overlaps && addsUp(model, value);
  const reply = (text: string, points: string[], visual?: Omit<Visual, 'id' | 'layout'>, followUps: string[] = [], lead?: Topic['lead']): Reply => ({
    text, points: points.filter(Boolean), visual, followUps, confidence: Math.min(1, 0.45 + p.found * 0.15), topic: { values: p.values, dim: p.dim, filters: p.filters, plan: p, lead },
  });
  const dimLabel = p.dim ? friendlyLabel(model.fieldLabel(p.dim).replace(/\s*\(.*\)$/, '')).toLowerCase() : '';

  switch (p.op) {
    case 'value': {
      const x = num(model.fieldValue(value, p.filters));
      if (!isFinite(x)) return reply(`There is no ${label}${where(p)} in the data.`, []);
      const points: string[] = [];
      // the period before, for a year, quarter or month
      const tf = p.filters.find(fl => fl.op === 'between');
      const prev = tf && previousPeriod(tf);
      if (prev) {
        const before = num(model.fieldValue(value, p.filters.map(fl => (fl === tf ? prev.filter : fl))));
        if (isFinite(before) && before) points.push(`That is ${change(before, x)} on ${prev.label} (${f(before)}).`);
      }
      // a slice of the whole: its share, and where it ranks among its peers
      if (adds) {
        // the "who left" filter behind a count of leavers is no slice to rank
        for (const vf of p.filters.filter(fl => fl.values?.length === 1 && !(value.label === 'leavers' && /attrition|status/i.test(fl.field.column ?? '')))) {
          const rest = p.filters.filter(fl => fl !== vf);
          const all = num(model.fieldValue(value, rest));
          const peers = runQuery(model, { category: [vf.field], values: [value], filters: rest, sort: { by: 'value', dir: 'desc' }, maxGroups: 3000 });
          const rank = peers.rows.findIndex(r => r.keys[0].key === vf.values![0]) + 1;
          if (all > 0) points.push(`That is ${pct(x / all)} of all ${label.replace(/^number of /, '')}${rank ? `, ${ordinal(rank)} of ${peers.rows.length} by ${model.fieldLabel(vf.field)}` : ''}.`);
        }
        if (tf && !p.filters.some(fl => fl.values)) {
          const all = num(model.fieldValue(value, []));
          if (all > 0 && all !== x) points.push(`Across all years it is ${f(all)}, so this is ${pct(x / all)} of it.`);
        }
      }
      if (p.values.length > 1) {
        const colVals = p.values.map(v => ({ v, val: num(model.fieldValue(v, p.filters)), label: labelOf(model, v) }));
        const isMultiSum = /\b(sum|total|combine|combined|overall|together|marks|score|all)\b/i.test(p.question ?? '') || p.values.length > 2;
        if (isMultiSum) {
          const totalSum = colVals.reduce((sum, cv) => sum + (isFinite(cv.val) ? cv.val : 0), 0);
          const multiText = `Total${where(p)} across ${list(colVals.map(cv => cv.label))} is ${f(totalSum)}.`;
          const multiPoints = colVals.map(cv => `${cap(cv.label)}${where(p)} is ${fmt(model, cv.v, cv.val)}.`);
          if (/\b(?:sheet|tab|macro)\b/i.test(p.question ?? '')) {
            multiPoints.push('To generate a sheet with these details, you can use the same instruction in Macros.');
          }
          return reply(multiText, multiPoints, chart(p, 'multiCard'), [`${label} by month${where(p)}`, `what drives ${label}?`]);
        }
      }
      const second = p.values[1];
      if (second) { const y = num(model.fieldValue(second, p.filters)); if (isFinite(y)) points.push(`${cap(labelOf(model, second))}${where(p)} is ${fmt(model, second, y)}${adds && x ? `, ${pct(y / x)} of ${label}` : ''}.`); }
      // "tell me about Furniture", "how is Central doing": a short brief on that one slice, not just its total
      const brief = BRIEF.test(p.said ?? '') || BRIEF.test(p.question ?? '');
      if (adds && brief) points.push(...sliceBrief(p, model, value, x));
      const assumed = p.assumedValue && !brief ? ` (I took ${label} as the main number; name another column to change it)` : '';
      const isCountOfThings = (value.agg === 'count' || /^(leavers?|attrition|attrition\s*count|employees?|staff|workers?|customers?|orders?|products?|items?|users?|members?)$/i.test(label)) && !label.toLowerCase().startsWith('average') && !label.toLowerCase().startsWith('percent');
      const pluralWord = /^(attrition|attrition\s*count)$/i.test(label) ? 'leavers'
        : label.toLowerCase().endsWith('s') ? label.toLowerCase()
        : `${label.toLowerCase()}s`;
      // people counted by their ID ("how many customers"): say the people, and how they were counted
      const named = value.agg === 'countDistinct' && value.column && value.label?.startsWith('number of ') && !value.label.startsWith('number of different ');
      if (named) points.unshift(`Counted as different ${value.column!.trim()}s.`);
      const text = named ? `There are ${f(x)} ${value.label!.slice(10)}${where(p)}.`
        : value.agg === 'countDistinct' && value.column ? `There are ${f(x)} different ${value.column.trim().replace(/s?$/, x === 1 ? '' : 's')}${where(p)}.`
        : value.agg === 'count' && value.label?.startsWith('number of ') ? `There are ${f(x)} ${value.label.slice(10)}${where(p)}.`
        : isCountOfThings ? `There are ${f(x)} ${pluralWord}${where(p)}.`
        : `${cap(label)}${where(p)} is ${f(x)}${assumed}.`;
      return reply(text, points, chart(p, p.values.length > 1 ? 'multiCard' : 'card'),
        [`${label} by month${where(p)}`, `what drives ${label}?`]);
    }

    case 'breakdown': case 'rank': {
      if (!p.dim) return null;
      if (p.having && !p.dim.dateLevel) return solveHaving(p, model, reply);
      if (p.dim.dateLevel && p.op === 'breakdown' && p.dim.dateLevel !== 'weekday') return solvePlan({ ...p, op: 'trend' }, model);
      const res = runQuery(model, { category: [p.dim], values: p.values, filters: p.filters, sort: p.dim.dateLevel ? { by: 'category', dir: 'asc' } : { by: 'value', dir: 'desc' }, maxGroups: 5000 });
      if (res.error) return reply(res.error, []);
      const pts = pointsOf(res);
      if (!pts.length) return reply(`There is no ${label}${where(p)}.`, []);
      const sorted = [...pts].sort((a, b) => (p.dir === 'asc' ? a.x - b.x : b.x - a.x));
      const total = pts.reduce((t, x) => t + x.x, 0);
      const shareOf = (x: number) => (adds && total > 0 && x >= 0 ? `, ${pct(x / total)} of the total` : '');
      if (p.negativeOnly) {
        const neg = sorted.filter(x => x.x < 0);
        if (!neg.length) return reply(`No ${dimLabel} has ${label} below zero${where(p)}. The lowest is ${sorted[0].label} at ${f(sorted[0].x)}.`, [], undefined, []);
        const loss = neg.reduce((t, x) => t + x.x, 0);
        const shown = neg.slice(0, Math.min(p.n ?? 10, 10));
        const pts2 = [`Together the ${neg.length} lose ${f(Math.abs(loss))}${adds && total ? `, while the rest make ${f(total - loss)}` : ''}.`];
        if (neg.length > shown.length) pts2.push(`The other ${neg.length - shown.length} lose less than ${f(Math.abs(shown[shown.length - 1].x))} each.`);
        return reply(`${neg.length} of ${pts.length} ${dimPlural(dimLabel, pts.length)} have ${label} below zero${where(p)}. The worst ${shown.length === 1 ? 'is' : 'are'} ${list(shown.map(x => `${x.label} (${f(x.x)})`))}.`, pts2,
          chart(p, 'bar', { sort: { by: 'value', dir: 'asc' }, topN: -Math.min(neg.length, 15) }), [`why is ${neg[0].label} losing money?`], { field: p.dim, key: neg[0].key.split('\u0001')[0], label: neg[0].label });
      }
      const n = Math.min(p.n ?? 1, sorted.length);
      const word = p.dir === 'asc' ? 'lowest' : 'highest';
      let text: string;
      const points: string[] = [];
      if (p.op === 'rank' && n > 1) {
        text = `The ${n} ${dimPlural(dimLabel, n)} with the ${word} ${label}${where(p)} are ${list(sorted.slice(0, n).map(x => `${x.label} (${f(x.x)})`))}.`;
        if (adds && total > 0) points.push(`Together they make up ${pct(sorted.slice(0, n).reduce((t, x) => t + x.x, 0) / total)} of the total across ${pts.length} ${dimPlural(dimLabel, pts.length)}.`);
      } else {
        const d = describeRanking(model, value, pts, dimLabel, { adds, dir: p.op === 'rank' ? p.dir : 'desc' });
        text = p.op === 'rank' ? `${sorted[0].label} has the ${word} ${label}${where(p)}, at ${f(sorted[0].x)}${shareOf(sorted[0].x)}.` : d.lead.replace(/\.$/, `${where(p)}.`);
        points.push(...d.points);
        // "count of employees per customer": a short breakdown is wanted in full, not just its ends
        if (!p.dim.dateLevel && sorted.length > 2 && sorted.length <= 15 && /\b(?:per|each|every|by|wise|according\s+to|as\s+per|based\s+on|group(?:ed)?|break\s*down|breakdown|split|and|with|where|whose|having)\b/i.test(p.question ?? '')) {
          points.unshift(`By ${model.fieldLabel(p.dim).replace(/\s*\(.*\)$/, '')}: ${list(sorted.map(x => `${x.label} ${f(x.x)}`))}${adds && total > 0 ? `, ${f(total)} in all` : ''}.`);
        }
        // Ask only reads the data; a sheet is made by the same sentence in Macros
        if (/\b(?:new\s+(?:sheet|tab)|(?:sheet|tab)\s+(?:called|named))\b/i.test(p.question ?? '')) points.push('To get this table as its own sheet, type the same sentence in Macros. Your data stays as it is.');
      }
      // a month that ranks first: say whether the same calendar month leads every year
      if (p.dim.dateLevel === 'yearMonth' && p.op === 'rank') {
        const calendar = runQuery(model, { category: [{ ...p.dim, dateLevel: 'month' }], values: [value], filters: p.filters });
        const best = pointsOf(calendar).sort((a, b) => (p.dir === 'asc' ? a.x - b.x : b.x - a.x))[0];
        if (best) points.push(`Taking all years together, ${best.label} is the ${word} calendar month (${f(best.x)}).`);
      }
      if (p.values[1]) {
        const p2 = pointsOf(res, 1);
        const lead2 = p2.find(x => x.key === sorted[0].key);
        if (lead2) points.push(`${sorted[0].label} has ${labelOf(model, p.values[1])} of ${fmt(model, p.values[1], lead2.x)}.`);
      }
      const visual = chart(p, p.dim.dateLevel ? 'column' : sorted.length > 12 ? 'bar' : 'column', { sort: p.dim.dateLevel ? { by: 'category', dir: 'asc' } : { by: 'value', dir: p.dir ?? 'desc' }, topN: p.dim.dateLevel ? undefined : Math.min(p.n && p.n > 1 ? p.n : 10, sorted.length) * (p.dir === 'asc' ? -1 : 1) });
      const leadItem = { field: p.dim, key: res.rows.find(r => r.keys.map(k => k.key).join('\u0001') === sorted[0].key)?.keys[0].key ?? '', label: sorted[0].label };
      return reply(text, points, visual, [`why is ${sorted[0].label} ${p.dir === 'asc' ? 'so low' : 'the highest'}?`, ...(p.overlaps ? [] : [`${label} by ${dimLabel} as a share`]), `${label} trend for ${sorted[0].label}`], leadItem);
    }

    case 'share': {
      const vf = p.filters.find(fl => fl.values?.length);
      if (vf && !p.dim) {
        const rest = p.filters.filter(fl => fl !== vf);
        const part = num(model.fieldValue(value, p.filters)), all = num(model.fieldValue(value, rest));
        if (!isFinite(part) || !all) return reply(`There is no ${label} to take a share of${where(p)}.`, []);
        const who = list(vf.values!.map(k => labelOfKey(model, vf.field, k)), 'or');
        const peers = runQuery(model, { category: [vf.field], values: [value], filters: rest, sort: { by: 'value', dir: 'desc' } });
        const ps = pointsOf(peers);
        const points = ps.length > 1 && ps.length <= 12 ? [`All ${model.fieldLabel(vf.field)} values: ${list(ps.map(x => `${x.label} ${pct(x.x / all)}`))}.`] : [];
        const scope = p.scope.filter(s => /^in /.test(s)).join(' ');
        return reply(`${who} ${vf.values!.length > 1 ? 'make' : 'makes'} up ${pct(part / all)} of ${label}${scope ? ' ' + scope : ''}: ${f(part)} out of ${f(all)}.`, points,
          { type: 'donut', category: [vf.field], values: [value], filters: rest, format: { showLegend: true, showLabels: true }, title: '' }, [`${label} by ${model.fieldLabel(vf.field)} over time`]);
      }
      if (p.dim) {
        const res = runQuery(model, { category: [p.dim], values: [value], filters: p.filters, sort: { by: 'value', dir: 'desc' } });
        const pts = pointsOf(res); const total = pts.reduce((t, x) => t + x.x, 0);
        if (!pts.length || !total) return null;
        const top = pts.slice(0, 6).map(x => `${x.label} ${pct(x.x / total)}`);
        return reply(`Share of ${label} by ${dimLabel}${where(p)}: ${list(top)}${pts.length > 6 ? `, and ${pts.length - 6} more` : ''}.`, [], chart(p, pts.length <= 8 ? 'donut' : 'bar', { values: [value] }), []);
      }
      return null;
    }

    case 'trend': {
      const date = p.dim?.dateLevel ? p.dim : (() => { const d = mainDate(model, p.table); return d ? { ...d, dateLevel: 'yearMonth' as const } : undefined; })();
      if (!date) return reply(`${model.table(p.table)?.name} has no date column, so there is no trend to show.`, []);
      const plan = { ...p, dim: date };
      const res = runQuery(model, { category: [date], values: [value], filters: p.filters, sort: { by: 'category', dir: 'asc' }, maxGroups: 5000 });
      if (res.error) return reply(res.error, []);
      const pts = pointsOf(res);
      const step = date.dateLevel === 'year' ? 'year' : date.dateLevel === 'quarter' ? 'quarter' : date.dateLevel === 'day' ? 'day' : 'month';
      const d = describeTrend(model, value, pts, { periodWord: step, partialLast: partialLast(model, date, res) });
      // a monthly view also says how each full year did
      if (date.dateLevel === 'yearMonth') {
        const years = pointsOf(runQuery(model, { category: [{ ...date, dateLevel: 'year' }], values: [value], filters: p.filters, sort: { by: 'category', dir: 'asc' } }));
        if (years.length >= 2 && adds) d.points.unshift(`By year: ${list(years.map((y, i) => (i ? `${y.label} ${f(y.x)} (${change(years[i - 1].x, y.x)})` : `${y.label} ${f(y.x)}`)))}.`);
      }
      return reply(d.lead.replace(/^(\S+(?: \S+)*?) (rose|fell|held)/, `$1${where(p)} $2`), d.points, chart(plan, 'line', { sort: { by: 'category', dir: 'asc' } }),
        [`forecast ${label}`, `which ${step} had the highest ${label}`]);
    }

    case 'compare': {
      if (!p.compare) return null;
      const { field, keys, labels } = p.compare;
      const vals = keys.map(k => num(model.fieldValue(value, [...p.filters, { field, values: [k] }])));
      const order = vals.map((x, i) => ({ x, label: labels[i], key: keys[i] })).sort((a, b) => b.x - a.x);
      const [hi, lo] = order;
      if (!hi || !lo || !isFinite(hi.x)) return reply(`I could not find ${label} for ${list(labels)}.`, []);
      const text = order.length === 2
        ? `${hi.label} has the higher ${label}${where(p)}: ${f(hi.x)} against ${f(lo.x)} for ${lo.label}${lo.x > 0 ? `, ${pct((hi.x - lo.x) / lo.x)} more` : ''} (${f(hi.x - lo.x)} apart).`
        : `${cap(label)}${where(p)}: ${list(order.map(o => `${o.label} ${f(o.x)}`))}.`;
      const points: string[] = [];
      // the same comparison for the other key numbers of the table
      const others = otherValues(model, p.table, value).slice(0, 2);
      for (const o of others) {
        const xs = order.map(it => ({ label: it.label, x: num(model.fieldValue(o, [...p.filters, { field, values: [it.key] }])) }));
        if (xs.every(x => isFinite(x.x))) points.push(`${cap(labelOf(model, o))}: ${list(xs.map(x => `${x.label} ${fmt(model, o, x.x)}`))}.`);
      }
      // margin when there is a profit and a sales column
      const margin = marginPair(model, p.table);
      if (margin) {
        const ms = order.map(it => { const fl = [...p.filters, { field, values: [it.key] }]; const pr = num(model.fieldValue(margin.profit, fl)), sa = num(model.fieldValue(margin.sales, fl)); return { label: it.label, m: sa ? pr / sa : NaN }; });
        if (ms.every(m => isFinite(m.m))) points.push(`Margin: ${list(ms.map(m => `${m.label} ${pct(m.m)}`))}.`);
      }
      return reply(text, points, { type: 'column', category: [field], values: [value], filters: [...p.filters, { field, values: keys }], format: { showLegend: true, showLabels: true }, title: '' }, [`why is ${lo.label} lower?`, `${label} trend for ${list(labels)}`]);
    }

    case 'growth': {
      if (!p.periods) return null;
      const { field, from, to } = p.periods;
      const fFrom = [...p.filters, timeFilter(field, from)], fTo = [...p.filters, timeFilter(field, to)];
      const r = deltaDrivers(model, value, fTo, fFrom, p.table);
      const s = sayDelta(model, value, from.label, to.label, r, expectedDirection(p));
      return reply(s.lead, s.points, { type: 'column', category: [{ ...field, dateLevel: levelFor(from) }], values: [value], filters: [...p.filters, { field, op: 'between', value: String(Math.min(from.range[0], to.range[0])), value2: String(Math.max(from.range[1], to.range[1]) + 0.99999) }], format: { showLegend: true, showLabels: true }, title: '', sort: { by: 'category', dir: 'asc' } }, []);
    }

    case 'correlate': {
      const other = p.values[1];
      if (!other) return null;
      const points: string[] = [];
      // row by row
      const t = p.table;
      const a = other.table && value.table && !value.measure && !other.measure ? model.column(t, value.column!) : null;
      const b = a ? model.column(t, other.column!) : null;
      let rowR: number | null = null;
      // a big table: row by row over every row, in DuckDB
      const big = a && b ? askBig(model, model.table(t), { kind: 'corr', a: value.column!, b: other.column!, filters: p.filters }) : undefined;
      if (big) { if (big.n >= 10) rowR = big.r; }
      else if (a && b) {
        const mask = model.masksFor(p.filters).get(t);
        const xs: number[] = [], ys: number[] = [];
        const ca = a.ds.cols[a.idx], cb = b.ds.cols[b.idx];
        for (let i = 0; i < ca.length; i++) if ((!mask || mask[i]) && typeof ca[i] === 'number' && typeof cb[i] === 'number') { xs.push(ca[i] as number); ys.push(cb[i] as number); }
        if (xs.length >= 10) rowR = pearson(xs, ys);
      }
      // group by group, along the best category
      const dim = p.dim ?? splitFor(model, t);
      let groupR: number | null = null;
      if (dim) {
        const res = runQuery(model, { category: [dim], values: [value, other], filters: p.filters, maxGroups: 3000 });
        const pts = res.rows.map(r => [num(r.values[0]), num(r.values[1])]).filter(([x, y]) => isFinite(x) && isFinite(y));
        if (pts.length >= 5) groupR = pearson(pts.map(x => x[0]), pts.map(x => x[1]));
      }
      const r = rowR ?? groupR;
      if (r === null) return reply(`There are not enough rows with both ${label} and ${labelOf(model, other)} to tell.`, []);
      const l2 = labelOf(model, other);
      const text = `${cap(label)} and ${l2} show ${strength(r)} ${r >= 0 ? 'positive' : 'negative'} relationship${rowR !== null ? ' row by row' : ` across ${model.fieldLabel(dim!)}`} (r = ${r.toFixed(2)}).${Math.abs(r) >= 0.4 ? ` When ${label} is higher, ${l2} tends to be ${r > 0 ? 'higher' : 'lower'} too.` : ''}`;
      if (rowR !== null && groupR !== null && dim) points.push(`Grouped by ${model.fieldLabel(dim)}, the relationship is ${strength(groupR)} (r = ${groupR.toFixed(2)}).`);
      points.push('A relationship like this shows the two move together; it does not prove one causes the other.');
      return reply(text, points, dim ? { type: 'scatter', category: [dim], values: [value], secondary: [other], filters: p.filters, format: { showLegend: false }, title: '' } : undefined, []);
    }
  }
  return null;
}

/** "attrition rate by department": the share of the rows with one value, overall or in each group. */
function solveRate(p: Plan, model: Model): Reply | null {
  const rt = p.rate!, count = p.values[0];
  const yes: VisualFilter = { field: rt.field, values: [rt.key] };
  const reply = (text: string, points: string[], visual?: Omit<Visual, 'id' | 'layout'>, lead?: Topic['lead']): Reply => ({ text, points, visual, followUps: [], confidence: Math.min(1, 0.5 + p.found * 0.15), topic: { values: p.values, dim: p.dim, filters: p.filters, plan: p, lead } });
  const all = num(model.fieldValue(count, p.filters)), left = num(model.fieldValue(count, [...p.filters, yes]));
  const scope = sayScope(p.scope);
  if (!all) return reply(`There are no rows${scope} to work out the ${rt.label} from.`, []);
  const overall = left / all;
  if (!p.dim) {
    const base = p.filters.length ? num(model.fieldValue(count, [yes])) / num(model.fieldValue(count, [])) : NaN;
    return reply(`The ${rt.label}${scope} is ${pct(overall)}: ${fmt(model, count, left)} of ${fmt(model, count, all)} ${rt.verb ?? 'left'}.`,
      isFinite(base) ? [`Across everyone it is ${pct(base)}, so this is ${overall >= base ? 'higher' : 'lower'}.`] : [], { type: 'card', category: [], values: [count], filters: [...p.filters, yes], format: {}, title: '' });
  }
  const dim = p.dim;
  const tot = runQuery(model, { category: [dim], values: [count], filters: p.filters, maxGroups: 3000 });
  const lft = runQuery(model, { category: [dim], values: [count], filters: [...p.filters, yes], maxGroups: 3000 });
  if (tot.error) return reply(tot.error, []);
  const leftBy = new Map(lft.rows.map(r => [r.keys.map(k => k.key).join('\u0001'), num(r.values[0])]));
  const groups = tot.rows.map(r => { const k = r.keys.map(x => x.key).join('\u0001'); const n = num(r.values[0]); const l = leftBy.get(k) ?? 0; return { key: r.keys[0].key, label: r.keys.map(x => x.label).join(' / '), n, l, x: n ? l / n : NaN }; })
    .filter(g => isFinite(g.x)).sort((a, b) => (p.dir === 'asc' ? a.x - b.x : b.x - a.x));
  if (!groups.length) return null;
  const dimWord = model.fieldLabel(dim).replace(/\s*\(.*\)$/, '').replace(/([a-z])([A-Z])/g, '$1 $2').toLowerCase();
  const top = groups[0];
  const word = p.dir === 'asc' ? 'lowest' : 'highest';
  const text = `${top.label} has the ${word} ${rt.label}${scope}, at ${pct(top.x)} (${fmt(model, count, top.l)} of ${fmt(model, count, top.n)}), against ${pct(overall)} overall.`;
  const points = groups.length <= 15 ? [`By ${dimWord}: ${list(groups.map(g => `${g.label} ${pct(g.x)}`))}.`] : [`${groups.length} ${dimPlural(dimWord, groups.length)} in all; the ${p.dir === 'asc' ? 'highest' : 'lowest'} is ${groups[groups.length - 1].label} at ${pct(groups[groups.length - 1].x)}.`];
  // the chart beside the answer counts the rows (a rate needs a measure); its title says so, and adding it to the
  // report makes the rate itself as a measure, so the report shows the same numbers as the sentence
  const r = reply(text, points, { type: 'column', category: [dim], values: [count], filters: [...p.filters, yes], format: { showLegend: true, showLabels: true }, title: `Number that ${rt.verb ?? 'left'} by ${model.fieldLabel(dim)} (the rate is in the measure added to the report)`, sort: { by: 'value', dir: 'desc' } }, { field: dim, key: top.key, label: top.label });
  const t = model.table(rt.field.table ?? '');
  const ds = t ? model.dataset(t.id) : undefined;
  if (t && ds && rt.field.column) {
    const qt = /^[A-Za-z_][A-Za-z0-9_]*$/.test(t.name) ? t.name : `'${t.name.replace(/'/g, "''")}'`;
    const type = ds.types[ds.headers.indexOf(rt.field.column)];
    const yesLabel = labelOfKey(model, rt.field, rt.key);
    const lit = type === 'bool' ? (/^true$/i.test(yesLabel) ? 'TRUE ()' : 'FALSE ()') : type === 'number' && Number.isFinite(Number(yesLabel)) ? yesLabel : `"${yesLabel.replace(/"/g, '""')}"`;
    const name = rt.label.replace(/(^|\s)([a-z])/g, (_, a, b) => a + b.toUpperCase());
    const dax = `DIVIDE ( CALCULATE ( COUNTROWS ( ${qt} ), ${qt}[${rt.field.column}] = ${lit} ), COUNTROWS ( ${qt} ) )`;
    r.build = { tableId: t.id, columns: [], measures: [{ name, formula: dax, format: '0.0%', folder: 'KPIs' }], visuals: [{ type: 'column', title: `${name} by ${model.fieldLabel(dim)}`, category: [dim], values: [{ measure: `@${name}`, label: name }], filters: p.filters, format: { showLabels: true }, sort: { by: 'value', dir: 'desc' } } as unknown as import('./measureAsk').BuildVisual] };
  }
  return r;
}

/** "departments with more than 500 employees": the groups whose own number meets the condition. */
function solveHaving(p: Plan, model: Model, reply: (text: string, points: string[], visual?: Omit<Visual, 'id' | 'layout'>, followUps?: string[], lead?: Topic['lead']) => Reply): Reply | null {
  const h = p.having!, dim = p.dim!;
  const hv = h.value;
  const sameValue = JSON.stringify(hv) === JSON.stringify(p.values[0]);
  const vals = sameValue ? [hv] : [hv, p.values[0]];
  const res = runQuery(model, { category: [dim], values: vals, filters: p.filters, sort: { by: 'value', dir: p.dir ?? 'desc' }, maxGroups: 5000 });
  if (res.error) return reply(res.error, []);
  const groups = res.rows.map(r => ({ key: r.keys[0].key, label: r.keys.map(k => k.label).join(' / '), x: num(r.values[0]), y: sameValue ? NaN : num(r.values[1]) })).filter(g => isFinite(g.x));
  const meets = (x: number) => (h.op === 'gt' ? x > h.n : h.op === 'gte' ? x >= h.n : h.op === 'lt' ? x < h.n : x <= h.n);
  const ok = groups.filter(g => meets(g.x)).sort((a, b) => (h.op === 'lt' || h.op === 'lte' ? a.x - b.x : b.x - a.x));
  const dimWord = model.fieldLabel(dim).replace(/\s*\(.*\)$/, '').replace(/([a-z])([A-Z])/g, '$1 $2').replace(/_+/g, ' ').toLowerCase();
  const hLabel = labelOf(model, hv);
  const fh = (x: number) => fmt(model, hv, x);
  const opWord = { gt: 'more than', gte: 'at least', lt: 'fewer than', lte: 'at most' }[h.op];
  const isCount = hv.agg === 'count' || hv.agg === 'countDistinct' || (!!hv.label && /^(number of|leavers)/.test(hv.label));
  const noun = isCount ? (hv.label ?? hLabel).replace(/^number of /, '') : '';
  const cond = isCount ? `${opWord.replace('fewer', h.op === 'lt' && !isCount ? 'less' : 'fewer')} ${fmt(model, hv, h.n)} ${noun}` : `${hLabel} ${{ gt: 'above', gte: 'of at least', lt: 'below', lte: 'of at most' }[h.op]} ${fh(h.n)}`;
  const has = (n: number) => (n === 1 ? 'has' : 'have');
  const say = (g: typeof groups[number]) => `${g.label} (${fh(g.x)}${!sameValue && isFinite(g.y) ? `, ${labelOf(model, p.values[0])} ${fmt(model, p.values[0], g.y)}` : ''})`;
  const scope = sayScope(p.scope.filter(s => !(/(leavers?|attrition)/i.test(hv.label ?? '') && /^who left/i.test(s))));
  if (!ok.length) {
    const top = [...groups].sort((a, b) => (h.op === 'lt' || h.op === 'lte' ? a.x - b.x : b.x - a.x))[0];
    return reply(`No ${dimWord} ${has(1)} ${cond}${scope}.${top ? ` The ${h.op === 'lt' || h.op === 'lte' ? 'fewest' : 'most'} is ${top.label} with ${fh(top.x)}.` : ''}`,
      groups.length && groups.length <= 15 ? [`By ${model.fieldLabel(dim)}: ${list(groups.map(g => `${g.label} ${fh(g.x)}`))}.`] : [], undefined, []);
  }
  const shown = ok.slice(0, 12);
  const text = ok.length === groups.length
    ? `All ${groups.length} ${dimPlural(dimWord, groups.length)} ${has(groups.length)} ${cond}${scope}: ${list(shown.map(say))}${ok.length > shown.length ? ` and ${ok.length - shown.length} more` : ''}.`
    : `${ok.length === 1 ? 'Only one' : `${ok.length} of ${groups.length}`} ${dimPlural(dimWord, ok.length === 1 ? 1 : groups.length)} ${has(ok.length)} ${cond}${scope}: ${list(shown.map(say))}${ok.length > shown.length ? ` and ${ok.length - shown.length} more` : ''}.`;
  const rest = groups.filter(g => !meets(g.x));
  const points: string[] = [];
  if (rest.length && rest.length <= 12) points.push(`The other${rest.length === 1 ? '' : 's'}: ${list(rest.map(g => `${g.label} ${fh(g.x)}`))}.`);
  else if (rest.length) points.push(`${rest.length} other ${dimPlural(dimWord, rest.length)} do not.`);
  const keys = ok.map(g => g.key);
  const visual: Omit<Visual, 'id' | 'layout'> = { type: ok.length > 12 ? 'bar' : 'column', category: [dim], values: [sameValue ? hv : p.values[0]], filters: [...p.filters, { field: { table: dim.table, column: dim.column }, values: keys }], format: { showLegend: true, showLabels: true }, title: '', sort: { by: 'value', dir: 'desc' } };
  return reply(text, points, visual, [`${hLabel} by ${dimWord}`, `why is ${ok[0].label} the highest?`], { field: dim, key: ok[0].key, label: ok[0].label });
}

/** Why something stands out, or why a period changed. */
export function solveWhy(p: Plan, model: Model, lead?: { field: FieldRef; key: string; label: string }): Reply | null {
  const value = p.values[0];
  const label = labelOf(model, value);
  // a period: compare with the one before
  const tf = p.filters.find(fl => fl.op === 'between');
  if (p.periods) return solvePlan({ ...p, op: 'growth' }, model);
  if (tf) {
    const prev = previousPeriod(tf);
    if (prev) {
      const r = deltaDrivers(model, value, p.filters, p.filters.map(fl => (fl === tf ? prev.filter : fl)), p.table);
      const thisLabel = p.scope.find(s => /^in /.test(s))?.slice(3) ?? 'this period';
      const s = sayDelta(model, value, prev.label, thisLabel, r, expectedDirection(p));
      return { text: s.lead, points: s.points, followUps: [], confidence: 0.8, topic: { values: p.values, filters: p.filters, plan: p } };
    }
  }
  // a group: what sets it apart
  const vf = p.filters.find(fl => fl.values?.length === 1) ?? (lead ? { field: lead.field, values: [lead.key] } : undefined);
  if (vf) {
    const name = lead?.key === vf.values![0] ? lead.label : labelOfKey(model, vf.field, vf.values![0]);
    const focus = p.filters.some(fl => fl === vf) ? p.filters : [...p.filters, vf];
    const x = num(model.fieldValue(value, focus));
    const all = num(model.fieldValue(value, focus.filter(fl => fl !== vf)));
    const peers = runQuery(model, { category: [vf.field], values: [value], filters: focus.filter(fl => fl !== vf) });
    const avg = peers.rows.length ? peers.rows.reduce((t, r) => t + (num(r.values[0]) || 0), 0) / peers.rows.length : NaN;
    const points = standout(model, value, focus, p.table, name);
    const margin = marginPair(model, p.table);
    if (margin) {
      const pr = num(model.fieldValue(margin.profit, focus)), sa = num(model.fieldValue(margin.sales, focus));
      const pa = num(model.fieldValue(margin.profit, focus.filter(fl => fl !== vf))), sb = num(model.fieldValue(margin.sales, focus.filter(fl => fl !== vf)));
      if (sa && sb) points.unshift(`Its margin is ${pct(pr / sa)} against ${pct(pa / sb)} overall.`);
    }
    // what inside it makes up the number
    const split = splitFor(model, p.table, [vf.field]);
    if (split) {
      const inside = pointsOf(runQuery(model, { category: [split], values: [value], filters: focus, sort: { by: 'value', dir: x < 0 ? 'asc' : 'desc' } }));
      if (inside.length >= 2) points.push(`Inside ${name}, by ${model.fieldLabel(split)}: ${list(inside.slice(0, 3).map(i => `${i.label} ${fmt(model, value, i.x)}`))}${inside.length > 3 ? ` and ${inside.length - 3} more` : ''}.`);
    }
    const text = isFinite(x) && x < 0 && avg > 0
      ? `${name} has ${label} of ${fmt(model, value, x)}, below zero, while the average ${model.fieldLabel(vf.field)} has ${fmt(model, value, avg)}.${points.length ? ' Here is what sets it apart.' : ''}`
      : isFinite(x) && isFinite(avg) && avg
      ? `${name} has ${label} of ${fmt(model, value, x)}, ${x >= avg ? times(x / avg) + ' the' : pct(1 - x / avg, 0) + ' below the'} average ${model.fieldLabel(vf.field)} (${fmt(model, value, avg)})${addsUp(model, value) && all ? `, and ${pct(x / all)} of the total` : ''}.${points.length ? ' Here is what sets it apart.' : ''}`
      : `Here is what sets ${name} apart.`;
    return { text, points, followUps: [`${label} trend for ${name}`], confidence: 0.75, topic: { values: p.values, filters: focus, plan: p, lead: { field: vf.field, key: vf.values![0], label: name } } };
  }
  return null;
}

/** "why did profit drop" expects a fall; the answer says so when the data shows the opposite. */
function expectedDirection(p: Plan): 'up' | 'down' | undefined {
  const q = p.question ?? '';
  if (/\b(drop|dropp\w*|fall|fell|falling|declin\w*|decreas\w*|down|lower|worse|shrink|shrank|slump\w*|dip\w*)\b/i.test(q)) return 'down';
  if (/\b(rise|rose|rising|grow|grew|growing|increas\w*|up|higher|better|jump\w*|spike\w*|surg\w*)\b/i.test(q)) return 'up';
  return undefined;
}

function levelFor(t: TimeSel) { return t.level === 'yearMonth' ? 'yearMonth' as const : t.level === 'quarter' ? 'quarter' as const : 'year' as const; }
const ordinal = (n: number) => `${n}${n % 100 >= 11 && n % 100 <= 13 ? 'th' : n % 10 === 1 ? 'st' : n % 10 === 2 ? 'nd' : n % 10 === 3 ? 'rd' : 'th'}`;
const dimPlural = (w: string, n: number) => (n === 1 ? w : /(s|x|ch|sh)$/.test(w) ? w + 'es' : /[^aeiou]y$/.test(w) ? w.slice(0, -1) + 'ies' : w + 's');

/** The other key numbers of a table (money and totals first), for side-by-side comparisons. */
export function otherValues(model: Model, table: string, not: FieldRef): FieldRef[] {
  const notCol = (not.column ?? (not.measure ? model.measure(not.measure) && model.simpleMeasure(model.measure(not.measure)!)?.column : '') ?? '').toLowerCase();
  const prof = (mainProfileCache(model, table));
  if (!prof) return [];
  return [...prof.sums.filter(c => c.kind === 'money'), ...prof.sums.filter(c => c.kind !== 'money')]
    .filter(c => c.name.toLowerCase() !== notCol).map(c => ({ table, column: c.name, agg: 'sum' as const }));
}

/** A profit column and a sales column, when the table has both (for margins). */
export function marginPair(model: Model, table: string): { profit: FieldRef; sales: FieldRef } | null {
  const prof = mainProfileCache(model, table);
  if (!prof) return null;
  const profit = profitColumn(prof.sums);
  const sales = prof.sums.find(c => /sales|revenue|turnover|amount|gmv/i.test(c.name) && c !== profit);
  return profit && sales ? { profit: { table, column: profit.name, agg: 'sum' }, sales: { table, column: sales.name, agg: 'sum' } } : null;
}

/** The best category to split by (a small, useful one), leaving some columns out. */
export function splitFor(model: Model, table: string, not: FieldRef[] = []): FieldRef | undefined {
  const prof = mainProfileCache(model, table);
  const skip = new Set(not.map(n => (n.column ?? '').toLowerCase()));
  const c = prof?.categories.find(x => !skip.has(x.name.toLowerCase()) && x.distinct >= 2 && x.distinct <= 40);
  return c ? { table, column: c.name } : undefined;
}

