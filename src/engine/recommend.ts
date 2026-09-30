// Dashboard recommendations: looks at the whole data model (tables, column
// types and cardinality, relationships, measures) and proposes complete,
// ready-to-use dashboards — each with a reason, the questions it answers, and
// any measures it needs (e.g. last-year and YoY % for a growth dashboard).

import type { Workbook, Visual, FieldRef, Measure, Table } from './types';
import type { Model } from './model';

export interface PlannedMeasure { key: string; name: string; formula: string; format?: string }
export interface DashboardPlan {
  id: string;
  title: string;
  summary: string;
  why: string;
  answers: string[];
  score: number;
  visuals: Visual[];
  measures: PlannedMeasure[];   // created when the dashboard is added (refs use measure: '@new:<key>')
}

interface ColInfo { name: string; type: string; distinct: number; format?: string; money: boolean; sum: number }
export interface TableInfo { t: Table; rows: number; cols: ColInfo[] }

const ID_RE = /(^|[_\s])(id|code|no|number|zip|pin|phone|key|sku)$/i;
const ID_LIKE = { test: (h: string) => ID_RE.test(h) || /[a-z](ID|Id|No|Code)$/.test(h) || /^(id|uuid|guid)$/i.test(h) };
const MONEY = /revenue|sales|amount|total|value|profit|income|cost|price|spend|balance|margin|gmv/i;
const ENTITY = /customer|client|product|item|employee|agent|vendor|supplier|store|name|account|city|country|region|brand|partner|user/i;

export const NEW_MEASURE = '@new:';
const qt = (t: string) => (/^[A-Za-z_][A-Za-z0-9_]*$/.test(t) ? t : `'${t.replace(/'/g, "''")}'`);
export const colRef = (table: string, col: string) => `${qt(table)}[${col}]`;

function profileTable(model: Model, t: Table): TableInfo | null {
  const ds = model.dataset(t.id);
  if (!ds) return null;
  const cols: ColInfo[] = ds.headers.map((h, i) => {
    const seen = new Set<unknown>();
    let sum = 0;
    for (const v of ds.cols[i]) { if (v !== null && v !== '') seen.add(typeof v === 'string' ? v.toLowerCase() : v); if (typeof v === 'number') sum += Math.abs(v); }
    return { name: h, type: ds.types[i], distinct: seen.size, format: ds.formats[i], money: MONEY.test(h) || /[₹$€£¥]/.test(ds.formats[i] ?? ''), sum };
  });
  return { t, rows: ds.rowCount, cols };
}

let seq = 0;
const vid = () => `rv${Date.now().toString(36)}${(seq++).toString(36)}`;

export interface ValueField { ref: FieldRef; label: string; measure?: Measure; col?: string }
export interface DimField { ref: FieldRef; label: string; distinct: number; entity: boolean }
export interface ModelAnalysis {
  F: Table; factRows: number; values: ValueField[]; main?: ValueField; countRef: FieldRef;
  dateCol?: { name: string }; monthRef?: FieldRef; dims: DimField[]; small: DimField[]; entities: DimField[];
  infos: TableInfo[]; fact: TableInfo;
}

/** Finds the main (fact) table, its key numbers, date column and useful dimensions. */
export function analyzeModel(wb: Workbook, model: Model): ModelAnalysis | null {
  const infos = wb.tables.map(t => profileTable(model, t)).filter((x): x is TableInfo => !!x && x.rows > 0);
  if (!infos.length) return null;

  // the fact table: many rows, has numbers, sits on the "many" side of relationships
  const factScore = (i: TableInfo) => i.rows * (1 + wb.relationships.filter(r => r.fromTable === i.t.id).length) * (i.cols.some(c => c.type === 'number' && !ID_LIKE.test(c.name)) ? 2 : 0.2) * (i.cols.some(c => c.type === 'date') ? 1.5 : 1);
  const fact = [...infos].sort((a, b) => factScore(b) - factScore(a))[0];
  const F = fact.t;

  // values: existing measures first, then numeric columns (money first, then by magnitude)
  const numCols = fact.cols.filter(c => c.type === 'number' && !ID_LIKE.test(c.name) && !/^year$/i.test(c.name) && !(c.format ?? '').includes('%'))
    .sort((a, b) => (+b.money - +a.money) || b.sum - a.sum);
  const factMeasures = wb.measures.filter(m => m.tableId === F.id || /\[/.test(m.formula));
  const values: ValueField[] = [
    ...factMeasures.map(m => ({ ref: { measure: m.id }, label: m.name, measure: m })),
    ...numCols.filter(c => !factMeasures.some(m => new RegExp(`\\[${c.name.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')}\\]`, 'i').test(m.formula) && /^SUM\(/i.test(m.formula.trim())))
      .map(c => ({ ref: { table: F.id, column: c.name, agg: 'sum' as const }, label: `Total ${c.name}`, col: c.name })),
  ];
  const countRef: FieldRef = { table: F.id, column: fact.cols[0].name, agg: 'count' };
  const dateCol = fact.cols.find(c => c.type === 'date');

  // dimensions: text columns of the fact table and of tables it relates to
  const dims: DimField[] = [];
  const addDims = (info: TableInfo) => {
    for (const c of info.cols) {
      if (c.type !== 'text' || ID_LIKE.test(c.name) || c.distinct < 2) continue;
      if (c.distinct >= info.rows && info.t.id === F.id) continue;          // unique per row (e.g. order id)
      if (dims.some(d => d.label.toLowerCase() === c.name.toLowerCase())) continue;
      dims.push({ ref: { table: info.t.id, column: c.name }, label: c.name, distinct: c.distinct, entity: ENTITY.test(c.name) && c.distinct > 8 });
    }
  };
  addDims(fact);
  for (const r of wb.relationships.filter(r => r.fromTable === F.id && r.active)) { const d = infos.find(i => i.t.id === r.toTable); if (d) addDims(d); }
  const small = dims.filter(d => d.distinct <= 12).sort((a, b) => a.distinct - b.distinct);      // good for bars, donuts, slicers
  const entities = dims.filter(d => d.entity || (d.distinct > 12 && d.distinct <= 5000)).sort((a, b) => b.distinct - a.distinct);

  const main = values[0];
  const monthRef: FieldRef | undefined = dateCol ? { table: F.id, column: dateCol.name, dateLevel: 'yearMonth' } : undefined;
  return { F, factRows: fact.rows, values, main, countRef, dateCol, monthRef, dims, small, entities, infos, fact };
}

export function recommendDashboards(wb: Workbook, model: Model): DashboardPlan[] {
  const a = analyzeModel(wb, model);
  if (!a) return [];
  const { F, fact, values, main, countRef, dateCol, small, entities } = a;
  const plans: DashboardPlan[] = [];
  const mk = (v: Omit<Visual, 'id' | 'filters' | 'format'> & { format?: Visual['format'] }): Visual => ({ id: vid(), filters: [], ...v, format: { showLegend: true, ...(v.format ?? {}) } });
  const valLabel = main?.label ?? `${F.name} rows`;
  const mainRef = main?.ref ?? countRef;
  const monthRef = dateCol ? { table: F.id, column: dateCol.name, dateLevel: 'yearMonth' as const } : undefined;

  // ── 1. Executive overview ──
  {
    const vis: Visual[] = [];
    const kpis = values.slice(0, 3);
    const cards: { ref: FieldRef; title: string }[] = [...kpis.map(k => ({ ref: k.ref, title: k.label })), { ref: countRef, title: `${F.name} (rows)` }].slice(0, 4);
    const cw = 12 / cards.length;
    cards.forEach((c, i) => vis.push(mk({ type: 'card', title: c.title, category: [], values: [c.ref], layout: { x: i * cw, y: 0, w: cw, h: 3 } })));
    let y = 3;
    if (monthRef) vis.push(mk({ type: 'area', title: `${valLabel} over time`, category: [monthRef], values: [mainRef], layout: { x: 0, y, w: small[0] ? 8 : 12, h: 7 }, format: { trend: true } }));
    if (small[0]) vis.push(mk({ type: 'slicer', title: small[0].label, category: [small[0].ref], values: [], layout: { x: monthRef ? 8 : 0, y, w: 4, h: 7 }, format: { slicerStyle: 'buttons' } }));
    y += 7;
    if (small[0]) vis.push(mk({ type: 'bar', title: `${valLabel} by ${small[0].label}`, category: [small[0].ref], values: [mainRef], sort: { by: 'value', dir: 'desc' }, layout: { x: 0, y, w: 6, h: 7 }, format: { showLabels: true } }));
    const donut = small.find(d => d !== small[0] && d.distinct <= 8);
    if (donut) vis.push(mk({ type: 'donut', title: `${valLabel} by ${donut.label}`, category: [donut.ref], values: [mainRef], layout: { x: 6, y, w: 6, h: 7 } }));
    y += 7;
    if (entities[0]) vis.push(mk({ type: 'table', title: `Top 10 ${entities[0].label}`, category: [entities[0].ref], values: values.slice(0, 4).map(v => v.ref), sort: { by: 'value', dir: 'desc' }, topN: 10, layout: { x: 0, y, w: 8, h: 8 }, format: { colorScale: true } }));
    vis.push(mk({ type: 'narrative', title: 'What the data says', category: [], values: [], layout: { x: entities[0] ? 8 : 0, y, w: entities[0] ? 4 : 12, h: 8 } }));
    plans.push({
      id: 'overview', title: 'Executive overview', score: 100 + (main ? 20 : 0) + (dateCol ? 10 : 0),
      summary: `Headline numbers for ${F.name}, how they move over time and where they come from.`,
      why: `${F.name} is your main table (${fact.rows.toLocaleString()} rows)${main ? ` and ${main.label} looks like the key number` : ''}.`,
      answers: [`How much ${valLabel.replace(/^Total /, '')} in total?`, dateCol ? 'Is it going up or down?' : 'How does it split?', small[0] ? `Which ${small[0].label} contributes most?` : 'What are the biggest groups?', entities[0] ? `Who are the top 10 ${entities[0].label}?` : ''].filter(Boolean),
      visuals: vis, measures: [],
    });
  }

  // ── 2. Trends & growth (needs a date) ──
  if (dateCol && main) {
    const measures: PlannedMeasure[] = [];
    let baseName: string;
    let baseRef: FieldRef;
    if (main.measure) { baseName = main.measure.name; baseRef = main.ref; }
    else {
      baseName = main.label;
      measures.push({ key: 'base', name: baseName, formula: `SUM(${colRef(F.name, main.col!)})`, format: fact.cols.find(c => c.name === main.col)?.format });
      baseRef = { measure: NEW_MEASURE + 'base' };
    }
    const ly = `${baseName} last year`, yoy = `${baseName} YoY %`;
    measures.push({ key: 'ly', name: ly, formula: `CALCULATE([${baseName}], SAMEPERIODLASTYEAR(${colRef(F.name, dateCol.name)}))`, format: main.measure?.format });
    measures.push({ key: 'yoy', name: yoy, formula: `DIVIDE([${baseName}] - [${ly}], [${ly}])`, format: '0.0%' });
    measures.push({ key: 'ytd', name: `${baseName} YTD`, formula: `TOTALYTD([${baseName}], ${colRef(F.name, dateCol.name)})`, format: main.measure?.format });
    const lyRef = { measure: NEW_MEASURE + 'ly' }, yoyRef = { measure: NEW_MEASURE + 'yoy' }, ytdRef = { measure: NEW_MEASURE + 'ytd' };
    const vis: Visual[] = [
      mk({ type: 'card', title: baseName, category: [], values: [baseRef], secondary: [lyRef], layout: { x: 0, y: 0, w: 3, h: 3 } }),
      mk({ type: 'card', title: 'Same period last year', category: [], values: [lyRef], layout: { x: 3, y: 0, w: 3, h: 3 } }),
      mk({ type: 'card', title: 'Growth vs last year', category: [], values: [yoyRef], layout: { x: 6, y: 0, w: 3, h: 3 } }),
      mk({ type: 'card', title: 'Year to date', category: [], values: [ytdRef], layout: { x: 9, y: 0, w: 3, h: 3 } }),
      mk({ type: 'line', title: `${baseName} by month, with trend and 3-month forecast`, category: [monthRef!], values: [baseRef], layout: { x: 0, y: 3, w: 12, h: 8 }, format: { trend: true, forecast: 3 } }),
      mk({ type: 'line', title: 'Seasonality: each year by month', category: [{ table: F.id, column: dateCol.name, dateLevel: 'month' }], series: { table: F.id, column: dateCol.name, dateLevel: 'year' }, values: [baseRef], layout: { x: 0, y: 11, w: 7, h: 8 } }),
      mk({ type: 'column', title: `${baseName} by quarter`, category: [{ table: F.id, column: dateCol.name, dateLevel: 'quarter' }], values: [baseRef], layout: { x: 7, y: 11, w: 5, h: 8 }, format: { showLabels: true } }),
    ];
    if (small[0]) vis.push(mk({ type: 'table', title: `Growth by ${small[0].label}`, category: [small[0].ref], values: [baseRef, lyRef, yoyRef], sort: { by: 'value', dir: 'desc' }, layout: { x: 0, y: 19, w: 12, h: 7 }, format: { colorScale: true } }));
    plans.push({
      id: 'trends', title: 'Trends & growth', score: 95,
      summary: `Month-by-month ${baseName} with a trend line, a forecast, seasonality and growth versus last year.`,
      why: `${F.name} has dates (${dateCol.name}), so growth and seasonality can be tracked. Last-year, YoY % and YTD measures are created for you.`,
      answers: ['Are we growing compared with last year?', 'What will the next 3 months look like?', 'Which months are always strong or weak?', small[0] ? `Which ${small[0].label} is growing fastest?` : 'How do quarters compare?'],
      visuals: vis, measures,
    });
  }

  // ── 3. Breakdown & mix (needs two small dimensions) ──
  if (small.length >= 2) {
    const [a, b] = small;
    const vis: Visual[] = [
      mk({ type: 'treemap', title: `${valLabel} by ${a.label}`, category: [a.ref], values: [mainRef], layout: { x: 0, y: 0, w: 6, h: 8 } }),
      mk({ type: 'bar', title: `${valLabel} by ${b.label}`, category: [b.ref], values: [mainRef], sort: { by: 'value', dir: 'desc' }, layout: { x: 6, y: 0, w: 6, h: 8 }, format: { showLabels: true } }),
      mk({ type: 'stackedColumn', title: `${a.label} split by ${b.label}`, category: [a.ref], series: b.ref, values: [mainRef], layout: { x: 0, y: 8, w: 7, h: 8 } }),
      mk({ type: 'percentColumn', title: `Mix of ${b.label} within each ${a.label}`, category: [a.ref], series: b.ref, values: [mainRef], layout: { x: 7, y: 8, w: 5, h: 8 } }),
      mk({ type: 'matrix', title: `${a.label} × ${b.label}`, category: [a.ref], series: b.ref, values: [mainRef], layout: { x: 0, y: 16, w: 12, h: 8 } }),
    ];
    const c = small[2];
    if (c) vis.push(mk({ type: 'slicer', title: c.label, category: [c.ref], values: [], layout: { x: 0, y: 24, w: 12, h: 3 }, format: { slicerStyle: 'buttons' } }));
    plans.push({
      id: 'mix', title: 'Breakdown & mix', score: 80 + Math.min(small.length, 4) * 2,
      summary: `Where ${valLabel} comes from, across ${a.label} and ${b.label} and their combinations.`,
      why: `${a.label} (${a.distinct} values) and ${b.label} (${b.distinct} values) are good ways to slice the data.`,
      answers: [`Which ${a.label} is biggest?`, `How does the ${b.label} mix differ by ${a.label}?`, `Which ${a.label} × ${b.label} combinations matter most?`],
      visuals: vis, measures: [],
    });
  }

  // ── 4. Top performers (needs an entity like customer / product) ──
  if (entities.length) {
    const e = entities[0];
    const vis: Visual[] = [
      mk({ type: 'bar', title: `Top 10 ${e.label} by ${valLabel}`, category: [e.ref], values: [mainRef], sort: { by: 'value', dir: 'desc' }, topN: 10, layout: { x: 0, y: 0, w: 6, h: 9 }, format: { showLabels: true } }),
      mk({ type: 'bar', title: `Bottom 10 ${e.label}`, category: [e.ref], values: [mainRef], sort: { by: 'value', dir: 'asc' }, topN: -10, layout: { x: 6, y: 0, w: 6, h: 9 }, format: { showLabels: true, color: '#e34948' } }),
    ];
    if (values.length >= 2) vis.push(mk({ type: 'scatter', title: `${values[0].label} vs ${values[1].label} per ${e.label}`, category: [e.ref], values: [values[0].ref], secondary: [values[1].ref], layout: { x: 0, y: 9, w: 6, h: 8 } }));
    vis.push(mk({ type: 'table', title: `All ${e.label} ranked`, category: [e.ref], values: values.slice(0, 4).map(v => v.ref).concat(values.length ? [] : [countRef]), sort: { by: 'value', dir: 'desc' }, layout: { x: values.length >= 2 ? 6 : 0, y: 9, w: values.length >= 2 ? 6 : 12, h: 8 }, format: { colorScale: true } }));
    if (small[0]) vis.push(mk({ type: 'slicer', title: small[0].label, category: [small[0].ref], values: [], layout: { x: 0, y: 17, w: 12, h: 3 }, format: { slicerStyle: 'buttons' } }));
    plans.push({
      id: 'leaders', title: 'Top performers', score: 75 + (e.entity ? 10 : 0),
      summary: `Leaderboard of ${e.label}: best, worst, and how they compare.`,
      why: `${e.label} has ${e.distinct.toLocaleString()} different values — a leaderboard shows who drives results.`,
      answers: [`Who are the top 10 ${e.label}?`, `Who is under-performing?`, values.length >= 2 ? `Do high ${values[0].label} ${e.label} also have high ${values[1].label}?` : `How are ${e.label} ranked?`],
      visuals: vis, measures: [],
    });
  }

  return plans.sort((a, b) => b.score - a.score);
}
