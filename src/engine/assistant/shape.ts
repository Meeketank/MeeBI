// The kind of chart a question asks for, in its own words: "make a waterfall of profit by month",
// "heat map of sales with respect to region and category", "plot quantity against sales",
// "sales by category split by region as stacked columns". The answer keeps its words and
// numbers; the chart it comes with is drawn the way that was asked, from the file's own
// headings, with a second column taken from the sentence when the chart needs one.

import type { FieldRef, Visual, VisualType } from '../types';
import type { Model } from '../model';
import type { Plan } from './read';
import type { Reply } from './types';
import { phrasesFor, norm } from './read';
import { matchPhrases } from '../nlq';
import { runQuery } from '../query';
import { profileWorkbook } from '../understand';
import { fmt, labelOf, list, cap } from './say';

/** Words for each kind of chart, most specific first. */
const KINDS: [RegExp, VisualType][] = [
  [/\bwater\s*fall\b|\bbridge\s+chart\b|\bwalk\s+chart\b|\b(?:adds?|added|adding|builds?|built|building|stacks?)\s+up\b|\bstep\s+by\s+step\b/, 'waterfall'],
  [/\bheat\s*-?\s*maps?\b|\bhighlight\s+table\b|\bhot\s*spots?\b|\bheat\s+(?:chart|model|table|grid)\b|\bcolou?r(?:ed|ful)?\s+(?:grid|table|map)\b|\bgrid\s+of\b/, 'heatmap'],
  [/\bmatrix\b|\bcross\s*-?\s*tab(?:ulation)?\b|\bpivot(?:\s+table)?\b|\btwo\s*-?\s*way\s+table\b/, 'matrix'],
  [/\b(?:100\s*%|percent(?:age)?)\s+stacked\b|\bstacked\s+(?:100|percent)/, 'percentColumn'],
  [/\bstacked\s+bars?\b/, 'stackedBar'],
  [/\bstacked\b/, 'stackedColumn'],
  [/\btree\s*-?\s*map\b/, 'treemap'],
  [/\b(?:decompos\w*|decomp(?:\s+tree)?|break\s*down\s+tree|decision\s+tree|chain\s+tree|tree\s+break\s*down)(?:\s+(?:chart|tree|visual|plot))?\b/, 'decomposition'],
  [/\bfunnel\b|\bpipeline\b|\bstage\s+conversion\b/, 'funnel'],
  [/\b(?:donut|doughnut|ring)\b/, 'donut'],
  [/\bpie\b/, 'pie'],
  [/\bscatter|\bbubble\b|\bdot\s+plot\b/, 'scatter'],
  [/\bhistogram\b|\bdistribution\b|\bfrequency\s+chart\b/, 'histogram'],
  [/\bbox\s*-?\s*(?:plot|and\s+whisker|whisker)\b/, 'boxPlot'],
  [/\bradar\b|\bspider\b/, 'radar'],
  [/\bribbon\b/, 'ribbon'],
  [/\bgauge\b|\bdial\b/, 'gauge'],
  [/\bcombo\b|\bcombined\s+chart\b/, 'combo'],
  [/\barea\s+(?:chart|graph)\b|\bas\s+(?:an?\s+)?area\b/, 'area'],
  [/\bline\s+(?:chart|graph)\b|\bas\s+(?:a\s+)?line\b|\btrend\s*line\b/, 'line'],
  [/\b(?:horizontal|sideways)\s+bars?\b|\bbar\s+(?:chart|graph)\b|\bas\s+bars?\b/, 'bar'],
  [/\bcolumn\s+(?:chart|graph)\b|\bvertical\s+bars?\b|\bas\s+columns?\b/, 'column'],
  [/\b(?:kpi|card|big\s+number)\b/, 'card'],
  [/\btable\b/, 'table'],
];

/** The chart type a question names, if it names one. */
export function askedChart(q: string): VisualType | null {
  const s = ` ${q.toLowerCase()} `;
  for (const [re, t] of KINDS) if (re.test(s)) return t;
  return null;
}

/** "a against b", "a vs b", "relationship between a and b": two numbers set against each other. */
const AGAINST = /\b(?:against|versus|vs\.?|relationship\s+between|correlat\w*|relation\s+between)\b/;

/** "split by", "broken down by", "coloured by", "stacked by", "for each": a second split inside the first. */
const SPLIT = /\b(?:split|broken\s+(?:down|out)|break\s*(?:down|up)|colou?red|stacked|segmented|divided|separated|sub\s*-?\s*divided)\s+(?:by|into|per|on)\b|\bwithin\s+each\b/;

const twoDims = new Set<VisualType>(['heatmap', 'matrix', 'stackedColumn', 'stackedBar', 'percentColumn', 'ribbon']);

/** Columns the question names that split the numbers (text and dates), in the order said. */
function dimsSaid(q: string, model: Model, table: string): FieldRef[] {
  const tokens = norm(q).split(' ').filter(Boolean);
  const hits = matchPhrases(tokens, phrasesFor(model)).filter(h => h.p.kind === 'column' && h.p.ref.table === table).sort((a, b) => a.start - b.start);
  const prof = profileWorkbook(model).find(p => p.table.id === table);
  const out: FieldRef[] = [];
  for (const h of hits) {
    const c = prof?.columns.find(x => x.name === h.p.ref.column);
    if (!c || (c.type === 'number' && c.role !== 'id' && c.role !== 'bucket') || c.role === 'empty') continue;
    if (!out.some(o => o.column === h.p.ref.column)) out.push({ table, column: h.p.ref.column });
  }
  return out;
}

/** Numbers the question names, in the order said. */
function numbersSaid(q: string, model: Model, table: string): FieldRef[] {
  const tokens = norm(q).split(' ').filter(Boolean);
  const hits = matchPhrases(tokens, phrasesFor(model)).sort((a, b) => a.start - b.start);
  const prof = profileWorkbook(model).find(p => p.table.id === table);
  const out: FieldRef[] = [];
  for (const h of hits) {
    if (h.p.kind === 'measure') { out.push(h.p.ref); continue; }
    if (h.p.kind !== 'column' || h.p.ref.table !== table) continue;
    const c = prof?.columns.find(x => x.name === h.p.ref.column);
    if (c?.type === 'number' && c.role === 'measure' && !out.some(o => o.column === c.name)) out.push({ table, column: c.name, agg: c.agg ?? 'sum' });
  }
  return out;
}

const CHART_NAME: Partial<Record<VisualType, string>> = {
  waterfall: 'waterfall', heatmap: 'heatmap', matrix: 'matrix', stackedColumn: 'stacked column chart', stackedBar: 'stacked bar chart', percentColumn: '100% stacked column chart',
  treemap: 'treemap', decomposition: 'decomposition tree', funnel: 'funnel', donut: 'donut chart', pie: 'pie chart', scatter: 'scatter chart', histogram: 'histogram', boxPlot: 'box plot', radar: 'radar chart',
  ribbon: 'ribbon chart', gauge: 'gauge', combo: 'combo chart', area: 'area chart', line: 'line chart', bar: 'bar chart', column: 'column chart', card: 'card', table: 'table',
};

/**
 * Draws the answer's chart the way the question asked. Leaves the reply as it is when no chart
 * kind is named; when one is, the reply's chart is replaced, a second column is added for charts
 * that need two, and a sentence says what the chart shows (the hottest cell of a heatmap, the
 * biggest rise and fall of a waterfall).
 */
export function shapeChart(q: string, r: Reply, p: Plan | null, model: Model): Reply {
  let kind = askedChart(q);
  const against = AGAINST.test(q.toLowerCase());
  const twoSplits = /\b(?:per|by|each|wise)\b.+\b(?:per|by|and|each)\s+(?:each\s+)?\w/.test(q.toLowerCase());
  if (!kind && !against && !twoSplits && !SPLIT.test(q.toLowerCase())) return r;
  if (!p) return r;
  const table = p.table;
  const values = p.values.length ? p.values : r.visual?.values ?? [];
  if (!values.length) return r;
  const dims = dimsSaid(q, model, table);
  // the plan's own split comes first (it carries "by month"); other columns said come next
  const first = p.dim ?? r.visual?.category[0] ?? dims[0];
  const second = dims.find(d => d.column !== first?.column);
  // "sales by category split by region": a column chart stacked by the second column
  if ((!kind || kind === 'column' || kind === 'bar') && second && SPLIT.test(q.toLowerCase())) kind = kind === 'bar' ? 'stackedBar' : 'stackedColumn';
  const value = values[0];
  const label = labelOf(model, value);
  const points: string[] = [];
  let visual: Omit<Visual, 'id' | 'layout'> | undefined;
  const base = { filters: p.filters, format: { showLegend: true }, title: '' };

  // two numbers against each other: a scatter with one dot per item of the column named (or the rows' label)
  if (kind === 'scatter' || (!kind && against)) {
    const nums = numbersSaid(q, model, table);
    if (nums.length >= 2) {
      const prof = profileWorkbook(model).find(x => x.table.id === table);
      const dot = prof?.entities[0] ?? prof?.idCol ?? prof?.categories[0];
      const by = dims[0] ?? (dot ? { table, column: dot.name } : undefined);
      if (by) {
        const [x, y] = [nums[0], nums[1]];
        const lx = labelOf(model, x), ly = labelOf(model, y);
        visual = { ...base, type: 'scatter', category: [by], values: [x], secondary: [y], title: `${lx} against ${ly} by ${by.column}` };
        const res = runQuery(model, { category: [by], values: [x, y], filters: p.filters });
        const pts = res.rows.map(rw => [rw.values[0], rw.values[1]]).filter((v): v is [number, number] => typeof v[0] === 'number' && typeof v[1] === 'number');
        const c = corr(pts);
        const text = c === null
          ? `Here is ${lx} against ${ly}, one dot per ${by.column}.`
          : `${cap(lx)} and ${ly} ${Math.abs(c) < 0.2 ? 'barely move together' : c > 0 ? `rise together${Math.abs(c) >= 0.7 ? ' closely' : ''}` : `move in opposite directions${Math.abs(c) >= 0.7 ? ' closely' : ''}`} across ${pts.length} ${by.column} values (correlation ${c.toFixed(2)}).`;
        return { ...r, text, visual, points: [`The scatter chart has one dot per ${by.column}, with ${lx} across and ${ly} up.`] };
      }
    }
    return r;
  }
  // "sales per customer per region", "profit by region and segment": the second split as side-by-side bars
  if (!kind && r.visual && (r.visual.type === 'column' || r.visual.type === 'bar') && !r.visual.series && r.visual.category.length === 1 && second && second.column !== r.visual.category[0].column
    && twoSplits) {
    return { ...r, visual: { ...r.visual, series: second, title: `${r.visual.title || label} and ${second.column}` }, points: [`Each ${r.visual.category[0].column} is split by ${second.column}.`, ...r.points] };
  }
  if (!kind) return r;

  if (kind === 'heatmap' || kind === 'matrix') {
    const prof = profileWorkbook(model).find(x => x.table.id === table);
    // nothing to split by was said: the table's best category, unless a filter already holds it to one value
    const held = new Set(p.filters.filter(f => f.values?.length === 1).map(f => f.field.column));
    const first = p.dim ?? r.visual?.category[0] ?? dims[0] ?? (() => { const c = prof?.categories.find(x => !held.has(x.name)) ?? prof?.categories[0]; return c ? { table, column: c.name } : undefined; })();
    if (!first) return r;
    // a heatmap needs two sides: the second column said, else months of the main date
    const date = prof?.dates[0];
    const across: FieldRef | undefined = second ?? (date && first.column !== date.name ? { table, column: date.name, dateLevel: 'month' } : undefined);
    if (!across) return r;
    visual = { ...base, type: kind, category: [first], series: across, values: [value], title: `${label} by ${first.column} and ${across.column}${across.dateLevel ? ' month' : ''}` };
    const res = runQuery(model, { category: [first], series: across, values: [value], filters: p.filters });
    const cells = res.rows.filter(x => typeof x.values[0] === 'number').map(x => ({ a: x.keys[0]?.label ?? '', b: x.series?.label ?? '', v: x.values[0] as number }));
    if (cells.length) {
      cells.sort((a, b) => b.v - a.v);
      const hi = cells[0], lo = cells[cells.length - 1];
      points.unshift(`In the ${CHART_NAME[kind]} of ${label} by ${first.column} and ${across.column}${across.dateLevel ? ' month' : ''}, the highest cell is ${hi.a} with ${hi.b} at ${fmt(model, value, hi.v)}${cells.length > 1 ? ` and the lowest is ${lo.a} with ${lo.b} at ${fmt(model, value, lo.v)}` : ''}.`);
    }
  } else if (kind === 'waterfall') {
    const by = first ?? (profileWorkbook(model).find(x => x.table.id === table)?.dates[0] ? { table, column: profileWorkbook(model).find(x => x.table.id === table)!.dates[0].name, dateLevel: 'yearMonth' as const } : undefined);
    if (!by) return r;
    const isDate = model.columnType(by) === 'date';
    const cat: FieldRef = isDate && !by.dateLevel ? { ...by, dateLevel: 'yearMonth' } : by;
    visual = { ...base, type: 'waterfall', category: [cat], values: [value], sort: isDate ? { by: 'category', dir: 'asc' } : { by: 'value', dir: 'desc' }, title: `${label} by ${cat.column}` };
    const res = runQuery(model, { category: [cat], values: [value], filters: p.filters, sort: visual.sort });
    const steps = res.rows.filter(x => typeof x.values[0] === 'number').map(x => ({ k: x.keys[0]?.label ?? '', v: x.values[0] as number }));
    if (steps.length) {
      const total = steps.reduce((t, x) => t + x.v, 0);
      const up = steps.reduce((a, b) => (b.v > a.v ? b : a)), down = steps.reduce((a, b) => (b.v < a.v ? b : a));
      points.unshift(`The waterfall builds ${label} step by step across ${steps.length} ${cat.dateLevel ? 'periods' : `${cat.column} values`} to ${fmt(model, value, total)}. The biggest step is ${up.k} (${fmt(model, value, up.v)})${down.v < 0 ? ` and the biggest drop is ${down.k} (${fmt(model, value, down.v)})` : `, the smallest ${down.k} (${fmt(model, value, down.v)})`}.`);
    }
  } else if (kind === 'decomposition') {
    const prof = profileWorkbook(model).find(x => x.table.id === table);
    const cats: FieldRef[] = [];
    if (first) cats.push(first);
    if (second && second.column && second.column !== first?.column) cats.push(second);
    for (const d of dims) {
      if (d.column && !cats.some(c => c.column === d.column)) cats.push(d);
    }
    if (cats.length < 2 && prof?.categories) {
      for (const c of prof.categories) {
        if (!cats.some(x => (x.column ?? '').toLowerCase() === c.name.toLowerCase())) {
          cats.push({ table, column: c.name });
          if (cats.length >= 3) break;
        }
      }
    }
    const catNames = cats.map(c => c.column ?? '').filter(Boolean);
    visual = { ...base, type: 'decomposition', category: cats, values: [value], title: `${label} Decomposition Tree${catNames[0] ? ` by ${catNames.join(' → ')}` : ''}` };
    points.unshift(`The decomposition tree breaks down ${label} across ${catNames.join(' and ')}.`);
  } else if (twoDims.has(kind)) {
    if (!first) return r;
    visual = { ...base, type: kind, category: [first], series: second, values: [value], title: `${label} by ${first.column}${second ? ` and ${second.column}` : ''}` };
    if (second) points.push(`The ${CHART_NAME[kind]} splits each ${first.column} by ${second.column}.`);
  } else if (kind === 'histogram' || kind === 'boxPlot') {
    const col = value.column ? { table: value.table, column: value.column } : value;
    visual = { ...base, type: kind, category: kind === 'boxPlot' && first ? [first] : [], values: [col], title: `${kind === 'histogram' ? 'Spread' : 'Range'} of ${value.column ?? label}${kind === 'boxPlot' && first ? ` by ${first.column}` : ''}` };
  } else if (kind === 'card' || kind === 'gauge') {
    visual = { ...base, type: kind, category: [], values: [value], title: label };
  } else {
    // one split charts: pie, donut, treemap, funnel, line, area, bar, column, radar, combo, table
    const cat = first;
    if (!cat && kind !== 'table') return r;
    const isDate = cat ? model.columnType(cat) === 'date' : false;
    const c: FieldRef | undefined = cat && isDate && !cat.dateLevel ? { ...cat, dateLevel: 'yearMonth' } : cat;
    visual = { ...base, type: kind, category: c ? [c] : [], series: kind === 'line' || kind === 'area' || kind === 'column' || kind === 'bar' ? second : undefined, values: kind === 'combo' || kind === 'radar' || kind === 'table' ? values.slice(0, 3) : [value], sort: isDate ? { by: 'category', dir: 'asc' } : { by: 'value', dir: 'desc' }, title: `${label}${c ? ` by ${c.column}` : ''}${second && (kind === 'line' || kind === 'area' || kind === 'column' || kind === 'bar') ? ` and ${second.column}` : ''}` };
  }
  if (!visual) return r;
  if (!points.length) points.push(`Drawn as a ${CHART_NAME[kind] ?? kind}${visual.category[0] ? ` of ${label} by ${list([visual.category[0].column ?? '', visual.series?.column ?? ''].filter(Boolean))}` : ''}.`);
  return { ...r, visual, points: [...points, ...r.points] };
}

/** Pearson correlation of pairs, or null when there are too few or no spread. */
function corr(pts: [number, number][]): number | null {
  if (pts.length < 3) return null;
  const n = pts.length;
  const mx = pts.reduce((t, p) => t + p[0], 0) / n, my = pts.reduce((t, p) => t + p[1], 0) / n;
  let sxy = 0, sxx = 0, syy = 0;
  for (const [a, b] of pts) { sxy += (a - mx) * (b - my); sxx += (a - mx) ** 2; syy += (b - my) ** 2; }
  return sxx && syy ? sxy / Math.sqrt(sxx * syy) : null;
}

/** "range of profit", "how spread out are sales", "min and max sales": the lowest, typical and highest single value. */
const SPREAD = /\b(?:range|spread(?:\s+out)?|vary|varies|variation|min(?:imum)?\s+(?:and|&|to)\s+max(?:imum)?|lowest\s+(?:and|&|to)\s+highest|smallest\s+(?:and|&|to)\s+(?:largest|biggest)|from\s+lowest\s+to\s+highest)\b/i;

export function spreadAnswer(q: string, r: Reply, p: Plan | null, model: Model): Reply {
  // a macro's own steps are not a data question: "name the range A1:A3 MyNames" should not be
  // read as asking for the spread of a "Sales" column just because it contains the word "range"
  if (r.macro || !p || (p.dim && !p.records) || !SPREAD.test(q)) return r;
  const v = p.values[0];
  if (!v?.column || model.columnType(v) !== 'number') return r;
  const col = { table: v.table, column: v.column };
  const res = runQuery(model, { category: [], values: [{ ...col, agg: 'min' }, { ...col, agg: 'median' }, { ...col, agg: 'max' }, { ...col, agg: 'avg' }], filters: p.filters });
  const [lo, mid, hi, avg] = (res.rows[0]?.values ?? []) as number[];
  if (typeof lo !== 'number' || typeof hi !== 'number') return r;
  const f = (x: number) => fmt(model, { ...col, agg: 'sum' }, x);
  const scope = p.scope.length ? ` (${p.scope.join(', ')})` : '';
  return {
    ...r,
    text: `${v.column}${scope} runs from ${f(lo)} to ${f(hi)}, a range of ${f(hi - lo)}.`,
    points: [`The middle value is ${f(mid)} and the average is ${f(avg)}.`],
    visual: { filters: p.filters, format: { showLegend: false }, title: `Spread of ${v.column}`, type: 'histogram', category: [], values: [col] },
  };
}
