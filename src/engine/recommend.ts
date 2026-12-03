import { readPlaces } from './geo';
// Dashboard recommendations: reads the whole data model first (what each row
// is, which numbers add up and which are averaged, yes/no flags, ordered
// buckets, dates, the best ways to slice) and then proposes complete,
// ready-to-use dashboards — each with a reason, the questions it answers, and
// any measures it needs (e.g. "% Critical", last-year and YoY % for growth).

import { statementPlans } from './statements';
import { flowPlansFor } from './moneyFlows';
import type { Workbook, Visual, FieldRef, Measure, Table, Sheet, VisualFilter } from './types';
import type { Model } from './model';
import { profileWorkbook, asOfSerial, periodLabel, type ColumnProfile, type TableProfile } from './understand';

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
  /** other charts from the same data, used in place of charts another page already shows (their measures are in `measures`) */
  spares?: Visual[];
}

interface ColInfo { name: string; type: string; distinct: number; format?: string; money: boolean; sum: number }
export interface TableInfo { t: Table; rows: number; cols: ColInfo[]; profile: TableProfile }

const MONEY = /revenue|sales|amount|total|value|profit|income|cost|price|spend|balance|margin|gmv/i;

export const NEW_MEASURE = '@new:';
const TIME_MEASURE = /\b(DATESYTD|DATESMTD|DATESQTD|SAMEPERIODLASTYEAR|DATEADD|PREVIOUS(DAY|MONTH|QUARTER|YEAR)|NEXT(DAY|MONTH|QUARTER|YEAR)|PARALLELPERIOD|TOTAL[YQM]TD|DATESINPERIOD|DATESBETWEEN|OPENINGBALANCE\w*|CLOSINGBALANCE\w*)\s*\(/i;
const qt = (t: string) => (/^[A-Za-z_][A-Za-z0-9_]*$/.test(t) ? t : `'${t.replace(/'/g, "''")}'`);
export const colRef = (table: string, col: string) => `${qt(table)}[${col.trim()}]`;
const strLit = (s: string) => `"${s.replace(/"/g, '""')}"`;
const cap = (s: string) => s.charAt(0).toUpperCase() + s.slice(1);

function toInfo(p: TableProfile, model: Model): TableInfo {
  const ds = model.dataset(p.table.id);
  return {
    t: p.table, rows: p.rows, profile: p,
    cols: p.columns.map(c => ({ name: c.name, type: c.type, distinct: c.distinct, format: ds?.formats[c.index], money: c.kind === 'money' || MONEY.test(c.name), sum: Math.abs(c.sum ?? 0) })),
  };
}

/** Whether a formula reads a column of the table named `name` (Table[Col] or 'Table name'[Col]). */
function readsOther(formula: string, name: string): boolean {
  const low = formula.toLowerCase(), n = name.toLowerCase();
  return low.includes(`${n}[`) || low.includes(`'${n.replace(/'/g, "''")}'[`);
}

let seq = 0;
const vid = () => `rv${Date.now().toString(36)}${(seq++).toString(36)}`;

export interface ValueField { ref: FieldRef; label: string; measure?: Measure; col?: string; profile?: ColumnProfile; planned?: PlannedMeasure }
export interface DimField { ref: FieldRef; label: string; distinct: number; entity: boolean; profile?: ColumnProfile }
export interface ModelAnalysis {
  F: Table; factRows: number; values: ValueField[]; main?: ValueField; countRef: FieldRef;
  dateCol?: { name: string }; monthRef?: FieldRef; dims: DimField[]; small: DimField[]; entities: DimField[];
  infos: TableInfo[]; fact: TableInfo; profile: TableProfile;
  /** the row count as a value ("Requisitions") */
  count: ValueField;
  /** averaged numbers (days open, prices, rates) */
  averages: ValueField[];
  /** share of rows with a flag value ("% Critical"), as planned measures */
  rates: ValueField[];
  buckets: DimField[];
}

const dimOf = (tid: string, c: ColumnProfile): DimField => ({ ref: { table: tid, column: c.name }, label: c.name.trim(), distinct: c.distinct, entity: c.role === 'entity', profile: c });

/** Finds the main (fact) table and understands it: what each row is, its key numbers, its date and the best ways to slice it. */
export function analyzeModel(wb: Workbook, model: Model, tableId?: string): ModelAnalysis | null {
  const profiles = profileWorkbook(model);
  if (!profiles.length) return null;
  const infos = profiles.map(p => toInfo(p, model));

  // the fact table: many rows, has numbers or dates, sits on the "many" side of relationships
  const factScore = (i: TableInfo) => i.rows * (1 + wb.relationships.filter(r => r.fromTable === i.t.id).length) * (i.profile.measures.length ? 2 : 0.6) * (i.profile.trendDate ? 1.5 : 1) * (wb.relationships.some(r => r.toTable === i.t.id) ? 0.5 : 1);
  const fact = (tableId && infos.find(i => i.t.id === tableId)) || [...infos].sort((a, b) => factScore(b) - factScore(a))[0];
  const F = fact.t, P = fact.profile;

  const countLabel = P.subject.many === 'rows' ? `${F.name} rows` : cap(P.subject.many);
  const countRef: FieldRef = { table: F.id, column: P.countCol.name, agg: 'count', label: countLabel };
  const count: ValueField = { ref: countRef, label: countLabel, col: P.countCol.name, profile: P.countCol };

  // measures over time (last year, year to date, growth) describe one value at another time, so
  // they are left out of the values compared across customers or products: they would repeat the
  // value they come from, and working them out per customer is slow on big tables
  const overTime = new Set(wb.measures.filter(m => TIME_MEASURE.test(m.formula)));
  for (let grew = true; grew;) {
    grew = false;
    for (const m of wb.measures) if (!overTime.has(m) && [...overTime].some(t => m.formula.toLowerCase().includes(`[${t.name.toLowerCase()}]`))) { overTime.add(m); grew = true; }
  }
  // the table's own measures, and measures that read its columns (not every measure of the workbook: "% Parent" of
  // another sheet says nothing about this one)
  const readsF = (f: string) => { const low = f.toLowerCase(), n = F.name.toLowerCase(); return low.includes(`${n}[`) || low.includes(`'${n.replace(/'/g, "''")}'[`); };
  const factMeasures = wb.measures.filter(m => (m.tableId === F.id ? !wb.tables.some(t => t.id !== F.id && readsOther(m.formula, t.name)) || readsF(m.formula) : readsF(m.formula)) && !overTime.has(m));
  const esc = (s: string) => s.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
  const coveredBy = (c: ColumnProfile) => factMeasures.some(m => new RegExp(`\\[${esc(c.name.trim())}\\]`, 'i').test(m.formula) && /^(SUM|AVERAGE)\(/i.test(m.formula.trim()));
  const colValue = (c: ColumnProfile): ValueField => {
    const agg = c.agg ?? 'sum';
    const label = c.binary ? cap(c.name.trim()) : `${agg === 'avg' ? 'Average' : 'Total'} ${c.name.trim()}`;
    return { ref: { table: F.id, column: c.name, agg, label }, label, col: c.name, profile: c };
  };
  const money = P.sums.filter(c => c.kind === 'money' && !coveredBy(c)).map(colValue);
  const averages = P.averages.filter(c => !coveredBy(c) && c.fillRate >= 0.3).map(colValue);
  const otherSums = P.sums.filter(c => c.kind !== 'money' && !coveredBy(c) && c.fillRate >= 0.3).map(colValue);

  // values: existing measures first, then money, the row count, averages and other totals
  const values: ValueField[] = [
    ...factMeasures.map(m => ({ ref: { measure: m.id }, label: m.name, measure: m })),
    // one row per period: the row count is just the number of periods, not a figure worth showing
    ...money, ...(P.timeSeries ? [] : [count]), ...averages, ...otherSums,
  ];
  // one row per period: counting rows counts periods, so the headline is the first series on the sheet
  const firstSeries = P.timeSeries?.series.map(c => [...money, ...averages, ...otherSums].find(v => v.col === c.name)).find(Boolean);
  const main = factMeasures.length ? values[0] : (P.timeSeries ? firstSeries : undefined) ?? money[0] ?? count;

  // yes/no shares as measures: "% Critical", "Offered rate"
  const T = qt(F.name);
  const rates: ValueField[] = [];
  for (const f of P.flags.slice(0, 3)) {
    const key = `rate:${f.name}`;
    const name = /^(yes|y|true)$/i.test(f.flagValue ?? '') ? `% ${f.name.trim()}` : `% ${f.flagValue}`;
    const planned: PlannedMeasure = { key, name, formula: `DIVIDE(CALCULATE(COUNTROWS(${T}), ${colRef(F.name, f.name)} = ${f.type === 'bool' && /^(true|false)$/i.test(f.flagValue ?? '') ? (f.flagValue ?? '').toUpperCase() : strLit(f.flagValue ?? '')}), COUNTROWS(${T}))`, format: '0%' };
    rates.push({ ref: { measure: NEW_MEASURE + key }, label: name, planned, profile: f });
  }
  for (const b of P.sums.filter(c => c.binary).slice(0, 2)) {
    const key = `rate:${b.name}`;
    const name = `${b.name.trim()} rate`;
    rates.push({ ref: { measure: NEW_MEASURE + key }, label: name, planned: { key, name, formula: `DIVIDE(SUM(${colRef(F.name, b.name)}), COUNTROWS(${T}))`, format: '0%' }, profile: b });
  }

  // dimensions: flags, buckets and categories of the fact table, then related tables
  const dims: DimField[] = [];
  const seen = new Set<string>();
  const add = (tid: string, cs: ColumnProfile[]) => { for (const c of cs) { const k = c.name.trim().toLowerCase(); if (seen.has(k)) continue; seen.add(k); dims.push(dimOf(tid, c)); } };
  add(F.id, [...P.buckets, ...P.categories, ...P.flags]);
  for (const r of wb.relationships.filter(r => r.fromTable === F.id && r.active)) {
    const d = infos.find(i => i.t.id === r.toTable);
    if (d) add(d.t.id, [...d.profile.buckets, ...d.profile.categories, ...d.profile.flags]);
  }
  const small = dims.filter(d => d.distinct <= 12 && d.profile?.role !== 'bucket').sort((a, b) => (b.profile?.useful ?? 0) - (a.profile?.useful ?? 0));
  const buckets = dims.filter(d => d.profile?.role === 'bucket');
  const entities: DimField[] = [];
  const seenE = new Set<string>();
  const addE = (tid: string, cs: ColumnProfile[]) => { for (const c of cs) { const k = c.name.trim().toLowerCase(); if (seenE.has(k)) continue; seenE.add(k); entities.push(dimOf(tid, c)); } };
  // a name that is on one row each, with nothing to add up, ranks nothing (every count is 1)
  const ranks = (c: ColumnProfile) => P.sums.length + P.averages.length > 0 || c.distinct < P.rows * 0.8;
  addE(F.id, [...P.entities, ...P.categories.filter(c => c.distinct > 12)].filter(ranks));
  for (const r of wb.relationships.filter(r => r.fromTable === F.id && r.active)) {
    const d = infos.find(i => i.t.id === r.toTable);
    if (d) addE(d.t.id, [...d.profile.entities, ...d.profile.categories.filter(c => c.distinct > 12)]);
  }
  entities.sort((a, b) => (b.profile?.useful ?? 0) - (a.profile?.useful ?? 0));
  // a dimension table's own name column ("Customer") beats a long tail of the fact table
  const dateCol = P.trendDate ? { name: P.trendDate.name } : undefined;
  // a column of years (every date 1 January) is grouped by year: months would invent a January peak
  const monthRef: FieldRef | undefined = dateCol ? { table: F.id, column: dateCol.name, dateLevel: P.trendDate?.yearly ? 'year' : 'yearMonth' } : undefined;
  return { F, factRows: fact.rows, values, main, countRef, dateCol, monthRef, dims, small, entities, infos, fact, profile: P, count, averages, rates, buckets };
}

export function recommendDashboards(wb: Workbook, model: Model, tableId?: string): DashboardPlan[] {
  // statements (line items down, periods across) read as long tables get pages of their own
  const statements = statementPlans(wb, model, tableId);
  const others = profileWorkbook(model).filter(p => !p.table.readFrom);
  if (statements.length && (tableId ? !others.some(p => p.table.id === tableId) : !others.length)) return statements;
  const general = recommendFor(wb, model, tableId);
  // a table that tells a story of money (balances, limits, money in and out, rates, a schedule) gets the
  // pages a finance team reads first: position and exposure, the bridge of money in and out, rates and cost
  const fact = tableId ?? analyzeModel(wb, model)?.F.id;
  const flows = fact ? moneyPlans(wb, model, fact) : [];
  return [...flows, ...general, ...statements];
}

/** The money pages of one table, as dashboard plans laid out on the grid. */
export function moneyPlans(wb: Workbook, model: Model, tableId: string): DashboardPlan[] {
  return flowPlansFor(wb, model, tableId).map(p => ({ ...p, visuals: packLayout(p.visuals) }));
}

function recommendFor(wb: Workbook, model: Model, tableId?: string): DashboardPlan[] {
  const a = analyzeModel(wb, model, tableId);
  if (!a) return [];
  const { F, fact, values, main, countRef, dateCol, small, entities, infos, profile: P, averages, rates, buckets, count } = a;
  const plans: DashboardPlan[] = [];
  const mk = (v: Omit<Visual, 'id' | 'filters' | 'format'> & { format?: Visual['format'] }): Visual => ({ id: vid(), filters: [], ...v, format: { showLegend: true, ...(v.format ?? {}) } });
  const valLabel = main?.label ?? `${F.name} rows`;
  const mainRef = main?.ref ?? countRef;
  const monthRef = dateCol ? { table: F.id, column: dateCol.name, dateLevel: P.trendDate?.yearly ? 'year' as const : 'yearMonth' as const } : undefined;
  const avg = averages[0];
  const many = P.subject.many;
  const kpiMeasures = (vs: ValueField[]) => vs.map(v => v.planned).filter((m): m is PlannedMeasure => !!m);

  // ── 1. Executive overview ──
  {
    const vis: Visual[] = [];
    const kpis: ValueField[] = [];
    const push = (v?: ValueField) => { if (v && !kpis.some(k => k.label === v.label)) kpis.push(v); };
    push(main);
    if (main !== count && !P.timeSeries) push(count);
    push(avg);
    rates.slice(0, 2).forEach(push);
    values.filter(v => v !== main && v !== count && v !== avg).forEach(push);
    const cards = kpis.slice(0, 4);
    cards.forEach(c => vis.push(mk({ type: 'card', title: c.label, category: [], values: [c.ref], layout: { x: 0, y: 0, w: 3, h: 3 } })));
    // filters: the best slicing fields
    small.slice(0, 2).forEach(d => vis.push(mk({ type: 'slicer', title: d.label, category: [d.ref], values: [], layout: { x: 0, y: 0, w: 3, h: 2 } })));
    if (monthRef) vis.push(mk({ type: main === count ? 'column' : 'area', title: `${valLabel} by month (${dateCol!.name.replace(/\s*\(.*\)\s*$/, '')})`, category: [monthRef], values: [mainRef], layout: { x: 0, y: 0, w: 12, h: 7 }, format: { trend: true, showLabels: main === count } }));
    if (buckets[0]) vis.push(mk({ type: 'column', title: `${valLabel} by ${buckets[0].label}`, category: [buckets[0].ref], values: [mainRef], sort: { by: 'category', dir: 'asc' }, layout: { x: 0, y: 0, w: 6, h: 7 }, format: { showLabels: true } }));
    const cat = small.find(d => d.profile?.role === 'category') ?? small[0];
    if (cat) vis.push(mk({ type: 'bar', title: `${valLabel} by ${cat.label}`, category: [cat.ref], values: [mainRef], sort: { by: 'value', dir: 'desc' }, layout: { x: 0, y: 0, w: 6, h: 7 }, format: { showLabels: true } }));
    const cat2 = small.find(d => d !== cat && d.profile?.role === 'category');
    if (avg && (cat2 ?? cat)) vis.push(mk({ type: 'bar', title: `${avg.label} by ${(cat2 ?? cat)!.label}`, category: [(cat2 ?? cat)!.ref], values: [avg.ref], sort: { by: 'value', dir: 'desc' }, layout: { x: 0, y: 0, w: 6, h: 7 }, format: { showLabels: true } }));
    const donut = small.find(d => d !== cat && d !== cat2 && d.distinct <= 6) ?? small.find(d => d !== cat && d.distinct <= 8);
    if (donut) vis.push(mk({ type: 'donut', title: `${valLabel} by ${donut.label}`, category: [donut.ref], values: [mainRef], layout: { x: 0, y: 0, w: 6, h: 7 }, format: { showLabels: true } }));
    // where it happens: a map of the main place column (countries and states shaded, cities as bubbles)
    const place0 = P.places[0] ?? (P.subPlaces ?? []).find(c => c.geo === 'area') ?? (P.subPlaces ?? [])[0];
    if (place0) vis.push(mk({ type: place0.geo === 'city' ? 'map' : 'filledMap', title: `${valLabel} by ${place0.name.trim()}`, category: [{ table: F.id, column: place0.name }], values: [mainRef], layout: { x: 0, y: 0, w: 6, h: 8 } }));
    if (entities[0]) vis.push(mk({ type: 'table', title: `Top 10 ${entities[0].label} by ${valLabel}`, category: [entities[0].ref], values: [mainRef, ...values.filter(v => v !== main).slice(0, 3).map(v => v.ref)], sort: { by: 'value', dir: 'desc' }, topN: 10, layout: { x: 0, y: 0, w: 8, h: 8 }, format: { colorScale: true } }));
    const profit = values.find(v => /profit|margin|variance|net/i.test(v.label));
    if (profit && cat) {
      vis.push(mk({ type: 'waterfall', title: `${profit.label} by ${cat.label}`, category: [cat.ref], values: [profit.ref], layout: { x: 0, y: 0, w: 6, h: 8 } }));
    }
    const stage = small.find(d => /stage|status|pipeline|funnel|step|phase/i.test(d.label));
    if (stage) {
      vis.push(mk({ type: 'funnel', title: `${valLabel} by ${stage.label}`, category: [stage.ref], values: [mainRef], sort: { by: 'value', dir: 'desc' }, layout: { x: 0, y: 0, w: 6, h: 8 } }));
    }
    if (small.length >= 2 && !stage) {
      vis.push(mk({ type: 'decomposition', title: `${valLabel} Breakdown Tree`, category: small.slice(0, 3).map(d => d.ref), values: [mainRef], layout: { x: 0, y: 0, w: 12, h: 8 } }));
    }
    vis.push(mk({ type: 'narrative', title: 'What the data says', category: [], values: [], layout: { x: 0, y: 0, w: 12, h: 8 }, format: { narrativeTable: F.id } }));
    const usedRates = rates.filter(r => cards.includes(r));
    plans.push({
      id: 'overview', title: 'Executive overview', score: 100 + (main ? 20 : 0) + (dateCol ? 10 : 0),
      summary: `Headline numbers for the ${many}, how they move over time and where they come from.`,
      why: P.story,
      answers: [
        main === count ? `How many ${many} are there?` : `How much ${valLabel.replace(/^Total /, '')} in total?`,
        avg ? `What is the ${avg.label.toLowerCase()}, and where is it worst?` : dateCol ? 'Is it going up or down?' : 'How does it split?',
        buckets[0] ? `How are the ${many} spread across ${buckets[0].label}?` : cat ? `Which ${cat.label} has the most?` : 'What are the biggest groups?',
        entities[0] ? `Which ${entities[0].label} matter most?` : '',
      ].filter(Boolean),
      visuals: vis, measures: kpiMeasures(usedRates),
    });
  }

  // ── Health & risk: averages, buckets, flags and overdue dates ──
  if ((avg && avg.profile?.kind !== 'percent') || buckets.length || rates.length || P.dueDates.length) {
    const vis: Visual[] = [];
    const measures: PlannedMeasure[] = [];
    const T = qt(F.name);
    const due = P.dueDates.find(d => d.fillRate >= 0.5);
    let overdueRef: FieldRef | undefined;
    if (due) {
      const asOf = asOfSerial(P);
      const today = Math.floor((Date.now() - Date.UTC(1899, 11, 30)) / 86400000);
      const ref = asOf < today - 1 ? (() => { const d = new Date(Date.UTC(1899, 11, 30) + asOf * 86400000); return `DATE(${d.getUTCFullYear()}, ${d.getUTCMonth() + 1}, ${d.getUTCDate()})`; })() : 'TODAY()';
      measures.push({ key: 'overdue', name: `${cap(many)} past ${due.name.replace(/\s*\(.*\)\s*$/, '')}`, formula: `CALCULATE(COUNTROWS(${T}), ${colRef(F.name, due.name)} < ${ref})`, format: '#,##0' });
      overdueRef = { measure: NEW_MEASURE + 'overdue' };
    }
    vis.push(mk({ type: 'card', title: count.label, category: [], values: [count.ref], layout: { x: 0, y: 0, w: 3, h: 3 } }));
    if (avg) vis.push(mk({ type: 'card', title: avg.label, category: [], values: [avg.ref], layout: { x: 0, y: 0, w: 3, h: 3 } }));
    if (overdueRef) vis.push(mk({ type: 'card', title: measures[0].name, category: [], values: [overdueRef], layout: { x: 0, y: 0, w: 3, h: 3 } }));
    for (const r of rates.slice(0, overdueRef ? 1 : 2)) { vis.push(mk({ type: 'card', title: r.label, category: [], values: [r.ref], layout: { x: 0, y: 0, w: 3, h: 3 } })); measures.push(r.planned!); }
    if (buckets[0]) {
      const flag = small.find(d => d.profile?.role === 'flag');
      vis.push(mk({ type: flag ? 'stackedColumn' : 'column', title: `${count.label} by ${buckets[0].label}${flag ? ` and ${flag.label}` : ''}`, category: [buckets[0].ref], series: flag?.ref, values: [count.ref], sort: { by: 'category', dir: 'asc' }, layout: { x: 0, y: 0, w: 12, h: 7 }, format: { showLabels: !flag } }));
    }
    const cats = small.filter(d => d.profile?.role === 'category').slice(0, 2);
    if (avg) for (const c of cats) vis.push(mk({ type: 'bar', title: `${avg.label} by ${c.label}`, category: [c.ref], values: [avg.ref], sort: { by: 'value', dir: 'desc' }, layout: { x: 0, y: 0, w: 6, h: 8 }, format: { showLabels: true } }));
    const flagDim = small.find(d => d.profile?.role === 'flag');
    if (flagDim && cats[0]) vis.push(mk({ type: 'percentColumn', title: `${flagDim.label} mix within each ${cats[0].label}`, category: [cats[0].ref], series: flagDim.ref, values: [count.ref], layout: { x: 0, y: 0, w: 6, h: 8 } }));
    if (avg && entities[0]) vis.push(mk({ type: 'table', title: `${entities[0].label} with the highest ${avg.label.replace(/^Average /, '').toLowerCase()}`, category: [entities[0].ref], values: [avg.ref, count.ref], sort: { by: 'value', dir: 'desc' }, topN: 10, layout: { x: 0, y: 0, w: 6, h: 8 }, format: { colorScale: true } }));
    small.slice(0, 2).forEach(d => vis.push(mk({ type: 'slicer', title: d.label, category: [d.ref], values: [], layout: { x: 0, y: 0, w: 3, h: 2 } })));
    if (vis.length >= 5) plans.push({
      id: 'health', title: (avg?.profile?.kind === 'duration' && !/^\s*age\s*$/i.test(avg.profile.name)) || P.dueDates.length || buckets.some(b => /ag(e)?ing|overdue|days?|delay|pending|tat|age\b(?! ?group)/i.test(b.label) && !/age ?group/i.test(b.label)) ? 'Ageing & risk' : 'Health check', score: 98,
      summary: `Where ${many} are waiting longest, how they spread across ${buckets[0]?.label ?? 'groups'}${due ? ` and how many are past ${due.name.replace(/\s*\(.*\)\s*$/, '')}` : ''}.`,
      why: avg ? `${avg.profile?.name.trim()} is ${avg.profile?.kind === 'duration' ? 'a length of time' : 'a rate'}, so it is averaged, never added up.` : `${F.name} has yes/no and grouped columns that show where attention is needed.`,
      answers: [avg ? `Where is ${avg.label.toLowerCase()} highest?` : '', buckets[0] ? `How many ${many} sit in each ${buckets[0].label}?` : '', due ? `How many are overdue?` : '', rates[0] ? `What share is ${rates[0].label.replace(/^% /, '')}?` : ''].filter(Boolean),
      visuals: vis, measures,
    });
  }

  // ── 2. Trends & growth (needs a date) ──
  // money added up by a joining or start date means little (salary by joining month): count the joiners instead
  const trendMain = main && P.trendDate?.dateMeaning === 'start' && !main.measure ? count : main;
  if (dateCol && trendMain) {
    const measures: PlannedMeasure[] = [];
    let baseName: string;
    let baseRef: FieldRef;
    if (trendMain.measure) { baseName = trendMain.measure.name; baseRef = trendMain.ref; }
    else {
      // a measure may not share its name with a table ("Employees")
      baseName = model.wb.tables.some(t => t.name.toLowerCase() === trendMain.label.toLowerCase()) ? `Number of ${trendMain.label.toLowerCase()}` : trendMain.label;
      const agg = trendMain.ref.agg;
      const formula = agg === 'count' ? `COUNTROWS(${qt(F.name)})` : `${agg === 'avg' ? 'AVERAGE' : 'SUM'}(${colRef(F.name, trendMain.col!)})`;
      measures.push({ key: 'base', name: baseName, formula, format: agg === 'count' ? '#,##0' : fact.cols.find(c => c.name === trendMain.col)?.format });
      baseRef = { measure: NEW_MEASURE + 'base' };
    }
    const span = (P.trendDate?.max ?? 0) - (P.trendDate?.min ?? 0);
    const vis: Visual[] = [];
    if (span >= 365) {
      const ly = `${baseName} last year`, yoy = `${baseName} YoY %`;
      const calTable = model.wb.tables.find(t => t.dateTable);
      const dRef = calTable?.dateTable?.column ? `'${calTable.name}'[${calTable.dateTable.column}]` : colRef(F.name, dateCol.name);
      measures.push({ key: 'ly', name: ly, formula: `CALCULATE([${baseName}], SAMEPERIODLASTYEAR(${dRef}))`, format: trendMain.measure?.format });
      measures.push({ key: 'yoy', name: yoy, formula: `DIVIDE([${baseName}] - [${ly}], [${ly}])`, format: '0.0%' });
      measures.push({ key: 'ytd', name: `${baseName} YTD`, formula: `TOTALYTD([${baseName}], ${dRef})`, format: trendMain.measure?.format });
      const lyRef = { measure: NEW_MEASURE + 'ly' }, yoyRef = { measure: NEW_MEASURE + 'yoy' }, ytdRef = { measure: NEW_MEASURE + 'ytd' };
      vis.push(
        mk({ type: 'card', title: baseName, category: [], values: [baseRef], secondary: [lyRef], layout: { x: 0, y: 0, w: 3, h: 3 } }),
        mk({ type: 'card', title: 'Same period last year', category: [], values: [lyRef], layout: { x: 3, y: 0, w: 3, h: 3 } }),
        mk({ type: 'card', title: 'Growth vs last year', category: [], values: [yoyRef], layout: { x: 6, y: 0, w: 3, h: 3 } }),
        mk({ type: 'card', title: 'Year to date', category: [], values: [ytdRef], layout: { x: 9, y: 0, w: 3, h: 3 } }),
        mk({ type: 'line', title: `${baseName} by month, with trend and 3-month forecast`, category: [monthRef!], values: [baseRef], layout: { x: 0, y: 3, w: 12, h: 8 }, format: { trend: true, forecast: 3 } }),
        mk({ type: 'line', title: 'Seasonality: each year by month', category: [{ table: F.id, column: dateCol.name, dateLevel: 'month' }], series: { table: F.id, column: dateCol.name, dateLevel: 'year' }, values: [baseRef], layout: { x: 0, y: 11, w: 7, h: 8 } }),
        mk({ type: 'column', title: `${baseName} by quarter`, category: [{ table: F.id, column: dateCol.name, dateLevel: 'quarter' }], values: [baseRef], layout: { x: 7, y: 11, w: 5, h: 8 }, format: { showLabels: true } }),
      );
      if (small[0]) vis.push(mk({ type: 'table', title: `Growth by ${small[0].label}`, category: [small[0].ref], values: [baseRef, lyRef, yoyRef], sort: { by: 'value', dir: 'desc' }, layout: { x: 0, y: 19, w: 12, h: 7 }, format: { colorScale: true } }));
    } else {
      // less than a year of dates: month by month, by week day, and by the trendMain split
      vis.push(
        mk({ type: 'card', title: baseName, category: [], values: [baseRef], layout: { x: 0, y: 0, w: 4, h: 3 } }),
        mk({ type: 'line', title: `${baseName} by month, with trend and 3-month forecast`, category: [monthRef!], values: [baseRef], layout: { x: 0, y: 3, w: 12, h: 8 }, format: { trend: true, forecast: 3 } }),
      );
      if (avg) vis.push(mk({ type: 'card', title: avg.label, category: [], values: [avg.ref], layout: { x: 0, y: 0, w: 4, h: 3 } }), mk({ type: 'line', title: `${avg.label} by month`, category: [monthRef!], values: [avg.ref], layout: { x: 0, y: 0, w: 6, h: 7 } }));
      if (small[0]) vis.push(mk({ type: 'stackedColumn', title: `${baseName} by month and ${small[0].label}`, category: [monthRef!], series: small[0].ref, values: [baseRef], layout: { x: 0, y: 0, w: 6, h: 7 } }));
      vis.push(mk({ type: 'column', title: `${baseName} by day of the week`, category: [{ table: F.id, column: dateCol.name, dateLevel: 'weekday' }], values: [baseRef], sort: { by: 'category', dir: 'asc' }, layout: { x: 0, y: 0, w: 6, h: 7 }, format: { showLabels: true } }));
    }
    plans.push({
      id: 'trends', title: span >= 365 ? 'Trends & growth' : 'Trends over time', score: 95,
      summary: span >= 365 ? `Month-by-month ${baseName} with a trend line, a forecast, seasonality and growth versus last year.` : `Month-by-month ${baseName} with a trend line and forecast, and how each ${small[0]?.label ?? 'group'} contributes.`,
      why: span >= 365 ? `${F.name} has dates (${dateCol.name}), so growth and seasonality can be tracked. Last-year, YoY % and YTD measures are created for you.` : `${F.name} has dates (${dateCol.name}) covering less than a year, so it shows the monthly trend (a year-on-year comparison needs more than a year).`,
      answers: span >= 365 ? ['Are we growing compared with last year?', 'What will the next 3 months look like?', 'Which months are always strong or weak?', small[0] ? `Which ${small[0].label} is growing fastest?` : 'How do quarters compare?'] : ['Is it going up or down?', 'What will the next 3 months look like?', 'Which days of the week are busiest?'],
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
      mk({ type: 'decomposition', title: `${valLabel} Hierarchy Tree (${a.label} & ${b.label})`, category: small.slice(0, 4).map(d => d.ref), values: [mainRef], layout: { x: 0, y: 16, w: 12, h: 8 } }),
      mk({ type: 'funnel', title: `${a.label} Funnel by ${valLabel}`, category: [a.ref], values: [mainRef], sort: { by: 'value', dir: 'desc' }, layout: { x: 0, y: 24, w: 6, h: 8 } }),
    ];
    const mixProfit = values.find(v => /profit|margin|variance|net/i.test(v.label));
    if (mixProfit) {
      vis.push(mk({ type: 'waterfall', title: `${mixProfit.label} by ${a.label}`, category: [a.ref], values: [mixProfit.ref], layout: { x: 6, y: 24, w: 6, h: 8 } }));
    } else {
      vis.push(mk({ type: 'waterfall', title: `${valLabel} Contribution by ${a.label}`, category: [a.ref], values: [mainRef], layout: { x: 6, y: 24, w: 6, h: 8 } }));
    }
    vis.push(mk({ type: 'matrix', title: `${a.label} × ${b.label}`, category: [a.ref], series: b.ref, values: [mainRef], layout: { x: 0, y: 32, w: 12, h: 8 } }));
    const c = small[2];
    if (c) vis.push(mk({ type: 'slicer', title: c.label, category: [c.ref], values: [], layout: { x: 0, y: 40, w: 12, h: 3 }, format: { slicerStyle: 'buttons' } }));
    plans.push({
      id: 'mix', title: 'Breakdown & mix', score: 80 + Math.min(small.length, 4) * 2,
      summary: `Where ${valLabel} comes from, across ${a.label} and ${b.label} and their combinations.`,
      why: `${a.label} (${a.distinct} values) and ${b.label} (${b.distinct} values) are good ways to slice the data.`,
      answers: [`Which ${a.label} is biggest?`, `How does the ${b.label} mix differ by ${a.label}?`, `Which ${a.label} × ${b.label} combinations matter most?`],
      visuals: vis, measures: [],
    });
  }

  // ── KPI scorecard: every key number, with last-year comparison when there are dates ──
  if (values.length >= 2) {
    const vis: Visual[] = values.slice(0, 8).map(v => mk({ type: 'card', title: v.label, category: [], values: [v.ref], layout: { x: 0, y: 0, w: 3, h: 3 } }));
    if (monthRef) vis.push(mk({ type: 'line', title: `${values[0].label} and ${values[1].label} by month`, category: [monthRef], values: values.slice(0, 2).map(v => v.ref), layout: { x: 0, y: 0, w: 12, h: 7 } }));
    if (small[0]) vis.push(mk({ type: 'table', title: `Scorecard by ${small[0].label}`, category: [small[0].ref], values: values.slice(0, 6).map(v => v.ref), sort: { by: 'value', dir: 'desc' }, layout: { x: 0, y: 0, w: 12, h: 8 }, format: { colorScale: true } }));
    vis.push(mk({ type: 'narrative', title: 'Summary', category: [], values: [], layout: { x: 0, y: 0, w: 12, h: 6 } }));
    plans.push({ id: 'scorecard', title: 'KPI scorecard', score: 70 + Math.min(values.length, 8),
      summary: `All ${Math.min(values.length, 8)} key numbers at a glance, with a written summary.`, why: `${F.name} has ${values.length} numbers worth tracking.`,
      answers: ['What are the headline numbers?', small[0] ? `How does each ${small[0].label} score?` : 'How do the numbers relate?'], visuals: vis, measures: [] });
  }

  // ── a deep-dive per important category ──
  for (const d of small.slice(0, 3)) {
    const vis: Visual[] = [
      mk({ type: 'slicer', title: d.label, category: [d.ref], values: [], layout: { x: 0, y: 0, w: 12, h: 2 } }),
      mk({ type: 'card', title: valLabel, category: [], values: [mainRef], layout: { x: 0, y: 0, w: 4, h: 3 } }),
    ];
    if (mainRef !== count.ref && mainRef !== countRef) vis.push(mk({ type: 'card', title: count.label, category: [], values: [count.ref], layout: { x: 0, y: 0, w: 4, h: 3 } }));
    if (values[1]) vis.push(mk({ type: 'card', title: values[1].label, category: [], values: [values[1].ref], layout: { x: 0, y: 0, w: 4, h: 3 } }));
    if (monthRef) vis.push(mk({ type: 'line', title: `${valLabel} by month for each ${d.label}`, category: [monthRef], series: d.ref, values: [mainRef], layout: { x: 0, y: 0, w: 12, h: 7 } }));
    vis.push(mk({ type: d.distinct <= 6 ? 'donut' : 'bar', title: `Share of ${valLabel} by ${d.label}`, category: [d.ref], values: [mainRef], sort: { by: 'value', dir: 'desc' }, layout: { x: 0, y: 0, w: 6, h: 8 }, format: { showLabels: true } }));
    const other = small.find(x => x !== d) ?? entities[0];
    if (other) vis.push(mk({ type: 'stackedBar', title: `${d.label} by ${other.label}`, category: [other.ref], series: d.ref, values: [mainRef], sort: { by: 'value', dir: 'desc' }, topN: 12, layout: { x: 0, y: 0, w: 6, h: 8 } }));
    plans.push({ id: `dim:${d.label}`, title: `${d.label} deep-dive`, score: 60 - small.indexOf(d) * 3,
      summary: `Everything about ${d.label}: share, trend per ${d.label} and how it combines with ${other?.label ?? 'other fields'}.`, why: `${d.label} (${d.distinct} values) is one of the main ways to split ${F.name}.`,
      answers: [`Which ${d.label} is biggest?`, dateCol ? `How is each ${d.label} trending?` : `How does ${d.label} split?`, `Pick one ${d.label} and see only its numbers`], visuals: vis, measures: [] });
  }

  // ── detail explorer: filters + the rows themselves ──
  {
    const filters = small.slice(0, 4).map(d => mk({ type: 'slicer', title: d.label, category: [d.ref], values: [], layout: { x: 0, y: 0, w: 3, h: 2 } }));
    const detailCols = [...(dateCol ? [{ table: F.id, column: dateCol.name, dateLevel: 'day' as const }] : []), ...(entities[0] ? [entities[0].ref] : []), ...small.slice(0, 2).map(d => d.ref)].slice(0, 4);
    const vis: Visual[] = [...filters,
      mk({ type: 'card', title: valLabel, category: [], values: [mainRef], layout: { x: 0, y: 0, w: 6, h: 3 } }),
      ...(mainRef !== count.ref && mainRef !== countRef && !P.timeSeries ? [mk({ type: 'card', title: count.label, category: [], values: [count.ref], layout: { x: 0, y: 0, w: 6, h: 3 } })] : []),
      mk({ type: 'table', title: `${F.name} details`, category: detailCols.length ? detailCols : [countRef], values: values.slice(0, 4).map(v => v.ref), sort: { by: 'value', dir: 'desc' }, layout: { x: 0, y: 0, w: 12, h: 12 } }),
    ];
    plans.push({ id: 'explorer', title: 'Detail explorer', score: 55,
      summary: 'Filter by anything and look at the underlying rows, for checking and exporting.', why: 'Handy when you need the actual records behind a number.',
      answers: ['Which records make up this total?', 'Export the filtered rows to CSV'], visuals: vis, measures: [] });
  }

  // ── other tables get their own overview ──
  for (const other of a.infos.filter(i => i.t.id !== F.id && i.rows > 1).slice(0, 3)) {
    const sub = analyzeModel(wb, model, other.t.id);
    if (!sub?.main && !sub?.small.length) continue;
    const vis: Visual[] = [mk({ type: 'card', title: `${other.t.name} rows`, category: [], values: [sub.countRef], layout: { x: 0, y: 0, w: 4, h: 3 } })];
    sub.values.slice(0, 2).forEach(v => vis.push(mk({ type: 'card', title: v.label, category: [], values: [v.ref], layout: { x: 0, y: 0, w: 4, h: 3 } })));
    for (const d of sub.small.slice(0, 2)) vis.push(mk({ type: 'bar', title: `${sub.main?.label ?? 'Rows'} by ${d.label}`, category: [d.ref], values: [sub.main?.ref ?? sub.countRef], sort: { by: 'value', dir: 'desc' }, layout: { x: 0, y: 0, w: 6, h: 8 }, format: { showLabels: true } }));
    if (sub.entities[0]) vis.push(mk({ type: 'table', title: `${other.t.name} list`, category: [sub.entities[0].ref, ...sub.small.slice(0, 2).map(d => d.ref)], values: sub.values.slice(0, 3).map(v => v.ref).concat(sub.values.length ? [] : [sub.countRef]), layout: { x: 0, y: 0, w: 12, h: 9 } }));
    if (vis.length > 2) plans.push({ id: `table:${other.t.id}`, title: `${other.t.name} overview`, score: 40, summary: `A page about the ${other.t.name} table on its own.`, why: `${other.t.name} has ${other.rows.toLocaleString()} rows.`, answers: [`What's in ${other.t.name}?`], visuals: vis, measures: [] });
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
      why: `${e.label} has ${e.distinct.toLocaleString()} different values, and a leaderboard shows who drives results.`,
      answers: [`Who are the top 10 ${e.label}?`, `Who is under-performing?`, values.length >= 2 ? `Do high ${values[0].label} ${e.label} also have high ${values[1].label}?` : `How are ${e.label} ranked?`],
      visuals: vis, measures: [],
    });
  }

  // ── Where: Regional Analytics (places on a map, regional hierarchy tree, funnel and waterfall) ──
  {
    const placeIn: { tid: string; c: ColumnProfile }[] = [...P.places.map(c => ({ tid: F.id, c }))];
    for (const r of wb.relationships.filter(r => r.fromTable === F.id && r.active)) {
      const d = infos.find(i => i.t.id === r.toTable);
      if (d) placeIn.push(...d.profile.places.map(c => ({ tid: d.t.id, c })));
    }
    const subs = (P.subPlaces ?? []).map(c => ({ tid: F.id, c }));
    for (const r of wb.relationships.filter(r => r.fromTable === F.id && r.active)) {
      const d = infos.find(i => i.t.id === r.toTable);
      if (d) subs.push(...(d.profile.subPlaces ?? []).map(c => ({ tid: d.t.id, c })));
    }
    const allCols: { tid: string; c: ColumnProfile }[] = [];
    for (const c of P.columns) allCols.push({ tid: F.id, c });
    for (const r of wb.relationships.filter(r => r.fromTable === F.id && r.active)) {
      const d = infos.find(i => i.t.id === r.toTable);
      if (d) for (const c of d.profile.columns) allCols.push({ tid: d.t.id, c });
    }
    const regionCol = allCols.find(x => /^(region|market|territory|zone|continent)\b/i.test(x.c.name))
      ?? placeIn.find(x => /^(region|market|territory)\b/i.test(x.c.name))
      ?? placeIn[0] ?? subs.find(x => x.c.geo === 'area') ?? subs[0];
    const countryCol = placeIn.find(x => x.c.geo === 'country' || /^country\b/i.test(x.c.name)) ?? allCols.find(x => /^country\b/i.test(x.c.name));
    const stateCol = subs.find(x => x.c.geo === 'state' || x.c.geo === 'area' || /^state\b/i.test(x.c.name)) ?? allCols.find(x => /^state\b/i.test(x.c.name));
    const cityCol = subs.find(x => x.c.geo === 'city' || /^city\b/i.test(x.c.name)) ?? allCols.find(x => /^city\b/i.test(x.c.name));
    const coords = P.coords;

    if (regionCol || placeIn.length || subs.length || coords) {
      const vis: Visual[] = [];
      const primaryGeo = regionCol ?? countryCol ?? placeIn[0] ?? subs[0];
      const geoRef: FieldRef = { table: primaryGeo.tid, column: primaryGeo.c.name };
      const geoName = primaryGeo.c.name.trim();

      // Slicers: Region and Country filter bar
      vis.push(mk({ type: 'slicer', title: geoName, category: [geoRef], values: [], layout: { x: 0, y: 0, w: 3, h: 2 } }));
      if (countryCol && countryCol.c.name !== primaryGeo.c.name) {
        vis.push(mk({ type: 'slicer', title: countryCol.c.name.trim(), category: [{ table: countryCol.tid, column: countryCol.c.name }], values: [], layout: { x: 3, y: 0, w: 3, h: 2 } }));
      }

      // Regional Headline KPI cards
      vis.push(mk({ type: 'card', title: `Total ${valLabel.replace(/^Total\s+/i, '')}`, category: [], values: [mainRef], layout: { x: 0, y: 0, w: 3, h: 3 } }));
      if (mainRef !== countRef && count) {
        vis.push(mk({ type: 'card', title: count.label, category: [], values: [count.ref], layout: { x: 3, y: 0, w: 3, h: 3 } }));
      }
      const regProfit = values.find(v => /profit|margin|variance|net/i.test(v.label));
      if (regProfit) {
        vis.push(mk({ type: 'card', title: regProfit.label, category: [], values: [regProfit.ref], layout: { x: 6, y: 0, w: 3, h: 3 } }));
      } else if (avg) {
        vis.push(mk({ type: 'card', title: avg.label, category: [], values: [avg.ref], layout: { x: 6, y: 0, w: 3, h: 3 } }));
      }
      vis.push(mk({ type: 'card', title: `${geoName} Count`, category: [], values: [{ table: primaryGeo.tid, column: primaryGeo.c.name, agg: 'countDistinct', label: `${geoName} Count` }], layout: { x: 9, y: 0, w: 3, h: 3 } }));

      // Map Visual (built-in filled map or bubble map)
      const mapCol = countryCol ?? placeIn[0] ?? stateCol ?? subs[0] ?? primaryGeo;
      // only when the values are places a map can draw (not E / W, or East / West)
      const mapAt = model.column(mapCol.tid, mapCol.c.name);
      if (mapAt && readPlaces(mapAt.ds.cols[mapAt.idx], mapCol.c.name)) vis.push(mk({ type: 'filledMap', title: `${valLabel} by ${mapCol.c.name.trim()}`, category: [{ table: mapCol.tid, column: mapCol.c.name }], values: [mainRef], layout: { x: 0, y: 0, w: 8, h: 10 } }));

      // Regional Funnel Chart
      vis.push(mk({ type: 'funnel', title: `${geoName}s Ranked by ${valLabel}`, category: [geoRef], values: [mainRef], sort: { by: 'value', dir: 'desc' }, layout: { x: 8, y: 0, w: 4, h: 10 } }));

      // Regional Waterfall Chart
      if (regProfit) {
        vis.push(mk({ type: 'waterfall', title: `${regProfit.label} by ${geoName}`, category: [geoRef], values: [regProfit.ref], layout: { x: 0, y: 0, w: 6, h: 8 } }));
      } else {
        vis.push(mk({ type: 'waterfall', title: `${valLabel} Contribution by ${geoName}`, category: [geoRef], values: [mainRef], layout: { x: 0, y: 0, w: 6, h: 8 } }));
      }

      // Decomposition Tree ("chain tree")
      const chainCols: { table: string; column: string }[] = [];
      const addChain = (t?: string, col?: string) => {
        if (!t || !col) return;
        if (!chainCols.some(x => x.column.toLowerCase() === col.toLowerCase())) {
          chainCols.push({ table: t, column: col });
        }
      };
      if (primaryGeo) addChain(primaryGeo.tid, primaryGeo.c.name);
      if (countryCol) addChain(countryCol.tid, countryCol.c.name);
      if (stateCol) addChain(stateCol.tid, stateCol.c.name);
      if (cityCol) addChain(cityCol.tid, cityCol.c.name);
      for (const d of small) {
        if (d.ref?.table && d.ref?.column) addChain(d.ref.table, d.ref.column);
        if (chainCols.length >= 4) break;
      }
      if (chainCols.length < 2 && entities[0]?.ref?.table && entities[0]?.ref?.column) {
        addChain(entities[0].ref.table, entities[0].ref.column);
      }

      if (chainCols.length >= 2) {
        vis.push(mk({
          type: 'decomposition',
          title: `${valLabel} Regional Hierarchy Tree`,
          category: chainCols.slice(0, 4),
          values: [mainRef],
          layout: { x: 6, y: 0, w: 6, h: 8 },
        }));
      }

      // Top Regions Bar Chart
      vis.push(mk({ type: 'bar', title: `Top ${geoName}s by ${valLabel}`, category: [geoRef], values: [mainRef], sort: { by: 'value', dir: 'desc' }, topN: 15, layout: { x: 0, y: 0, w: 6, h: 9 }, format: { showLabels: true } }));

      // Regional Performance Detail Table
      const tableChain = chainCols.slice(0, 2);
      vis.push(mk({
        type: 'table',
        title: 'Regional Performance Breakdown',
        category: tableChain,
        values: [mainRef, ...values.filter(v => v !== main).slice(0, 3).map(v => v.ref)],
        sort: { by: 'value', dir: 'desc' },
        layout: { x: 6, y: 0, w: 6, h: 9 },
        format: { colorScale: true },
      }));

      // Extra map for coordinates or cities if available
      // Extra maps: state/area and city
      const area = subs.find(x => (x.c.geo === 'state' || x.c.geo === 'area' || /^state\b/i.test(x.c.name)) && x.c.name !== mapCol.c.name) ?? (stateCol && stateCol.c.name !== mapCol.c.name ? stateCol : undefined);
      if (area) {
        vis.push(mk({ type: 'filledMap', title: `${valLabel} by ${area.c.name.trim()}`, category: [{ table: area.tid, column: area.c.name }], values: [mainRef], layout: { x: 0, y: 0, w: 6, h: 10 } }));
      }
      const city = subs.find(x => (x.c.geo === 'city' || /^city\b/i.test(x.c.name)) && x.c.name !== mapCol.c.name) ?? (cityCol && cityCol.c.name !== mapCol.c.name ? cityCol : undefined);
      if (city) {
        vis.push(mk({ type: 'map', title: `${valLabel} by ${city.c.name.trim()}`, category: [{ table: city.tid, column: city.c.name }], values: [mainRef], layout: { x: 0, y: 0, w: 6, h: 10 } }));
      }
      if (coords) {
        const detail = entities[0]?.ref ?? small[0]?.ref;
        vis.push(mk({ type: 'map', title: `${valLabel} on the map`, category: detail ? [detail] : [], values: main ? [mainRef] : [], secondary: [{ table: F.id, column: coords.lat.name, agg: 'avg' }, { table: F.id, column: coords.lon.name, agg: 'avg' }], layout: { x: 0, y: 0, w: 12, h: 10 } }));
      }

      plans.push({
        id: 'where',
        title: 'Regional Analytics',
        score: 96,
        summary: `Complete regional and geographic analytics across ${geoName}, countries and territories, with map, hierarchy tree, funnel and performance breakdown.`,
        why: `${geoName} and geographic dimensions enable spatial analysis, regional waterfall contributions and hierarchical drilldowns.`,
        answers: [`Which ${geoName} leads on ${valLabel}?`, `How does ${valLabel} break down by region and country in the hierarchy tree?`, 'How do regions rank on the funnel and contribution waterfall?'],
        visuals: vis,
        measures: [],
      });
    }
  }

  // ── Only numbers: nothing to split them by, so how each spreads and which move together ──
  if (!P.timeSeries && !dateCol && !small.length && !entities.length && !buckets.length) {
    const nums = P.measures.filter(c => !c.binary && c.geo !== 'lat' && c.geo !== 'lon').slice(0, 8);
    const ds = model.dataset(F.id);
    if (nums.length && ds) {
      const vis: Visual[] = [];
      for (const c of nums.slice(0, 4)) vis.push(mk({ type: 'card', title: `Average ${c.name.trim()}`, category: [], values: [{ table: F.id, column: c.name, agg: 'avg', label: `Average ${c.name.trim()}` }], layout: { x: 0, y: 0, w: 3, h: 3 } }));
      // the two that move together most closely
      const col = (c: ColumnProfile) => ds.cols[c.index].map(v => (typeof v === 'number' && isFinite(v) ? v : null));
      let best: { a: ColumnProfile; b: ColumnProfile; r: number } | null = null;
      for (let i = 0; i < nums.length; i++) for (let j = i + 1; j < nums.length; j++) {
        const A = col(nums[i]), B = col(nums[j]), xa: number[] = [], xb: number[] = [];
        A.forEach((x, k) => { const y = B[k]; if (x !== null && y !== null) { xa.push(x); xb.push(y); } });
        const r = pearsonR(xa, xb);
        if (!best || Math.abs(r) > Math.abs(best.r)) best = { a: nums[i], b: nums[j], r };
      }
      if (best && Math.abs(best.r) >= 0.3) vis.push(mk({ type: 'scatter', title: `${best.b.name.trim()} against ${best.a.name.trim()} (r = ${best.r.toFixed(2)})`, category: [{ table: F.id, column: best.a.name }], values: [{ table: F.id, column: best.a.name, agg: 'avg', label: best.a.name.trim() }], secondary: [{ table: F.id, column: best.b.name, agg: 'avg', label: best.b.name.trim() }], layout: { x: 0, y: 0, w: 12, h: 8 } }));
      for (const c of nums.slice(0, 6)) vis.push(mk({ type: 'histogram', title: `How ${c.name.trim()} spreads`, category: [], values: [{ table: F.id, column: c.name }], layout: { x: 0, y: 0, w: 6, h: 7 } }));
      vis.push(mk({ type: 'narrative', title: 'What the data says', category: [], values: [], layout: { x: 0, y: 0, w: 12, h: 8 }, format: { narrativeTable: F.id } }));
      plans.push({
        id: 'numbers', title: 'Numbers at a glance', score: 135,
        summary: `How each of the ${nums.length} numbers spreads${best && Math.abs(best.r) >= 0.3 ? `, and the two that move together most` : ''}.`,
        why: 'The table has numbers but no date or grouping column, so they are compared with each other: their averages, their spread and how they relate.',
        answers: ['What is typical for each number?', 'Are there unusual values?', 'Which numbers move together?'], visuals: vis, measures: [],
      });
    }
  }

  // ── Series over time: one row per period, many numbers (prices, rates, indices, readings) ──
  const ts = timeSeriesPlan(F.id, P);
  if (ts) plans.push(ts);

  // distinct values per slicer field, to size the filter bar
  const distinctOf = (v: Visual) => { const f = v.category[0]; const i = infos.find(x => x.t.id === f?.table); return i?.cols.find(c => c.name === f?.column)?.distinct ?? 99; };
  for (const p of plans) p.visuals = packLayout(p.visuals, distinctOf);
  return tidyPlans(plans, P, P.measures.length > 0, fact.rows).sort((a, b) => b.score - a.score);
}

/** Pearson correlation of two equally long lists. */
function pearsonR(a: number[], b: number[]): number {
  const n = a.length; if (n < 5) return 0;
  const ma = a.reduce((x, y) => x + y, 0) / n, mb = b.reduce((x, y) => x + y, 0) / n;
  let s = 0, sa = 0, sb = 0;
  for (let i = 0; i < n; i++) { s += (a[i] - ma) * (b[i] - mb); sa += (a[i] - ma) ** 2; sb += (b[i] - mb) ** 2; }
  return sa && sb ? s / Math.sqrt(sa * sb) : 0;
}

// ── series over time ─────────────────────────────────────────────────────

/** The date level a chart of the series uses: years for yearly rows, days for a short run of days, else months. */
export function seriesLevel(P: TableProfile): FieldRef['dateLevel'] {
  const t = P.timeSeries!;
  const span = (t.dates[t.dates.length - 1] ?? 0) - (t.dates[0] ?? 0);
  return t.grain === 'year' ? 'year' : (t.grain === 'hour' || t.grain === 'day' || t.grain === 'week') && span <= 120 ? 'day' : 'yearMonth';
}

/**
 * A page for a table of series over time (one row per period, many numbers), worked out from the
 * values alone: the latest reading of each, each series on its own line (their scales differ), the
 * series that share a scale drawn together, and their yearly averages side by side.
 */
export function timeSeriesPlan(tid: string, P: TableProfile): DashboardPlan | null {
  const t = P.timeSeries;
  if (!t || !t.series.length) return null;
  const mk = (v: Omit<Visual, 'id' | 'filters' | 'format'> & { filters?: VisualFilter[]; format?: Visual['format'] }): Visual => ({ id: vid(), filters: [], ...v, format: { showLegend: true, ...(v.format ?? {}) } });
  const when: FieldRef = { table: tid, column: t.date.name, dateLevel: seriesLevel(P) };
  const per = t.grain;
  const ref = (c: ColumnProfile, agg: FieldRef['agg'] = c.agg ?? 'sum', label?: string): FieldRef => ({ table: tid, column: c.name, agg, label: label ?? `${agg === 'avg' ? 'Average' : agg === 'last' ? 'Latest' : 'Total'} ${c.name.trim()}` });
  const vis: Visual[] = [];
  const shown = t.series.slice(0, 12);
  // the latest reading of the first four (an amount per period shows its total instead)
  // (the latest date the series has a value for, whatever order the rows are in)
  const dateLabel = (d: number) => periodLabel(d, t.grain);
  for (const c of shown.slice(0, 4)) {
    const ys = t.values.get(c.name) ?? [];
    let k = ys.length - 1;
    while (k >= 0 && ys[k] === null) k--;
    if (c.level && k >= 0) vis.push(mk({ type: 'card', title: `${c.name.trim()}, ${dateLabel(t.dates[k])}`, category: [], values: [ref(c, 'avg', c.name.trim())], filters: [{ field: { table: tid, column: t.date.name }, values: ['n' + t.dates[k]] }], layout: { x: 0, y: 0, w: 3, h: 3 } }));
    else vis.push(mk({ type: 'card', title: ref(c).label!, category: [], values: [ref(c)], layout: { x: 0, y: 0, w: 3, h: 3 } }));
  }
  // series whose values are of the same size can share a chart; others would be flattened by the biggest
  const size = (c: ColumnProfile) => Math.floor(Math.log10(Math.max(1e-9, Math.abs(c.mean ?? 0))));
  const groups = new Map<number, ColumnProfile[]>();
  for (const c of shown) { const k = size(c); groups.set(k, [...(groups.get(k) ?? []), c]); }
  for (const g of [...groups.values()].filter(g => g.length >= 2 && g.length <= 6).slice(0, 2)) vis.push(mk({ type: 'line', title: `${g.map(c => c.name.trim()).join(', ')} by ${per}`, category: [when], values: g.map(c => ref(c)), layout: { x: 0, y: 0, w: 12, h: 7 } }));
  // each series on its own, with its trend
  for (const c of shown) vis.push(mk({ type: c.agg === 'sum' ? 'column' : 'line', title: `${c.agg === 'sum' ? 'Total ' : ''}${c.name.trim()} by ${per}`, category: [when], values: [ref(c)], layout: { x: 0, y: 0, w: 6, h: 7 }, format: { trend: true } }));
  // year by year, side by side
  if (t.grain !== 'year' && (t.dates[t.dates.length - 1] - t.dates[0]) >= 730) vis.push(mk({ type: 'table', title: `Each series by year`, category: [{ table: tid, column: t.date.name, dateLevel: 'year' }], values: shown.slice(0, 8).map(c => ref(c)), layout: { x: 0, y: 0, w: 12, h: 9 }, format: { colorScale: true } }));
  vis.push(mk({ type: 'narrative', title: 'What the data says', category: [], values: [], layout: { x: 0, y: 0, w: 12, h: 8 } }));
  const names = t.series.map(c => c.name.trim());
  return {
    id: 'series', title: 'Series over time', score: 140,
    summary: `${names.length} series by ${per}: the latest reading of each, how each one moved, and their yearly averages.`,
    why: `Each row of ${P.table.name} is one ${per} (${t.date.name}), so every number is a series over time.${t.series.some(c => c.level) ? ' Series that move smoothly from one period to the next are readings (an index, a rate, a price), so they are averaged and shown at their latest value, never added up.' : ''}`,
    answers: [`Where does each series stand now?`, `Which series rose or fell the most?`, `Which series move together?`, `Which ones swing the most?`],
    visuals: vis, measures: [],
  };
}

// ── gap-free layout ────────────────────────────────────────────────────────

const PREF_H: Partial<Record<Visual['type'], number>> = { table: 9, matrix: 9, narrative: 8, treemap: 8, scatter: 8, line: 7, area: 7, filledMap: 10, map: 10, heatmap: 9, sankey: 9, gantt: 9, kpi: 3, card: 3, multiCard: 3, gauge: 4, bullet: 3, decomposition: 9, waterfall: 8, funnel: 8 };

/**
 * Lays visuals out on the 12-column grid with no holes: slicers become a compact filter
 * bar, cards/KPIs form a headline metric row at top, a time trend gets the full width,
 * everything else is paired so each row spans exactly 12 columns with matching heights.
 */
export function packLayout(visuals: Visual[], distinctOf?: (v: Visual) => number): Visual[] {
  const isCardLike = (v: Visual) => v.type === 'card' || v.type === 'kpi' || v.type === 'multiCard' || v.type === 'gauge' || v.type === 'bullet';
  const slicers = visuals.filter(v => v.type === 'slicer');
  const cards = visuals.filter(isCardLike);
  const rest = visuals.filter(v => !slicers.includes(v) && !cards.includes(v));
  const out: Visual[] = [];
  let y = 0;
  const row = (items: Visual[], h: number) => {
    const n = items.length;
    const base = Math.floor(12 / n), extra = 12 - base * n;
    let x = 0;
    items.forEach((v, i) => { const w = base + (i < extra ? 1 : 0); out.push({ ...v, layout: { x, y, w, h } }); x += w; });
    y += h;
  };
  // filter bar: up to 4 slicers per row, dropdowns unless there are only a few options
  for (let i = 0; i < slicers.length; i += 4) {
    const group = slicers.slice(i, i + 4);
    row(group.map(v => ({ ...v, format: { ...v.format, slicerStyle: (distinctOf?.(v) ?? 99) <= 5 && group.length <= 2 ? 'buttons' : 'dropdown' } })), 2);
  }
  for (let i = 0; i < cards.length; i += 4) row(cards.slice(i, i + 4), 3);
  // a time trend reads best across the full width
  const trendIdx = rest.findIndex(v => (v.type === 'line' || v.type === 'area') && v.category[0]?.dateLevel && !v.series);
  const queue = [...rest];
  if (trendIdx >= 0) { const [t] = queue.splice(trendIdx, 1); row([t], PREF_H[t.type] ?? 7); }
  while (queue.length) {
    const a = queue.shift()!;
    const wide = a.type === 'matrix' || a.type === 'gantt' || (a.type === 'table' && a.values.length > 3) || (a.type === 'map' && !!a.secondary?.length);
    if (wide || !queue.length) { row([a], PREF_H[a.type] ?? 8); continue; }
    const b = queue.shift()!;
    row([a, b], Math.max(PREF_H[a.type] ?? 8, PREF_H[b.type] ?? 8));
  }
  return out;
}

/**
 * "Describe your dashboard": each phrase ("revenue by region, monthly trend, top 10 customers")
 * becomes a visual; KPI cards for the numbers mentioned go on top.
 */
export function planFromDescription(text: string, wb: Workbook, model: Model, answer: (q: string, m: Model) => { visual: Omit<Visual, 'id' | 'layout'> & Partial<Pick<Visual, 'layout'>>; interpretation: string } | null): { plan: DashboardPlan | null; unmatched: string[] } {
  const a = analyzeModel(wb, model);
  const parts = text.split(/[,;\n]|\band\b(?=[^,;]*\b(by|per|top|trend|over|monthly|share|count|average|total)\b)/i).map(p => (p ?? '').trim()).filter(p => p.length > 2 && !/^(by|per|top|trend|over|monthly|share|count|average|total)$/i.test(p));
  const visuals: Visual[] = [];
  const unmatched: string[] = [];
  const usedValues = new Map<string, FieldRef>();
  for (const part of parts) {
    if (/^(a |with |and )?(summary|narrative|story|filters?|slicers?|cards?|kpis?|totals?|headline numbers?)$/i.test(part.trim())) continue;   // layout words, handled below
    let q = part;
    // friendly shortcuts
    if (a?.main && /^(monthly )?trend|over time|by month$/i.test(q.trim())) q = `${a.main.label} by month`;
    const res = answer(q, model);
    if (!res) { unmatched.push(part); continue; }
    const v: Visual = { layout: { x: 0, y: 0, w: 6, h: 8 }, ...res.visual, id: vid(), filters: res.visual.filters ?? [], format: { showLegend: true, ...(res.visual.format ?? {}) } } as Visual;
    if (/\btrend|forecast/i.test(part) && (v.type === 'line' || v.type === 'area')) v.format = { ...v.format, trend: true, ...(/forecast/i.test(part) ? { forecast: 3 } : {}) };
    visuals.push(v);
    for (const f of v.values) usedValues.set(JSON.stringify(f), f);
  }
  // what the description asks for as a whole ("debt dashboard with money coming in and going out", "full MIS"):
  // the recommended pages that answer it add their charts, so Build makes a complete dashboard, not one chart per phrase
  const extra = intentVisuals(text, wb, model, visuals);
  if (!visuals.length && !extra.visuals.length) return { plan: null, unmatched };
  if (extra.visuals.length) {
    const have = new Set(visuals.map(v => (v.title ?? '').toLowerCase()));
    for (const v of extra.visuals) if (!have.has((v.title ?? '').toLowerCase())) { visuals.push(v); have.add((v.title ?? '').toLowerCase()); }
    // a phrase the pages answered is not reported as unmatched
    if (unmatched.length && extra.visuals.length >= 4) unmatched.length = 0;
  }
  if (/\b(cards?|kpis?|totals?|headline)\b/i.test(text) || usedValues.size) {
    for (const f of [...usedValues.values()].slice(0, 4)) visuals.unshift({ id: vid(), type: 'card', title: model.fieldLabel(f), category: [], values: [f], filters: [], format: {}, layout: { x: 0, y: 0, w: 3, h: 4 } });
  }
  if (/\b(filter|slicer)s?\b/i.test(text) && a) for (const d of a.small.slice(0, 2)) visuals.unshift({ id: vid(), type: 'slicer', title: d.label, category: [d.ref], values: [], filters: [], format: {}, layout: { x: 0, y: 0, w: 6, h: 2 } });
  if (/\b(summary|narrative|explain|story)\b/i.test(text)) visuals.push({ id: vid(), type: 'narrative', title: 'Summary', category: [], values: [], filters: [], format: {}, layout: { x: 0, y: 0, w: 12, h: 6 } });
  if (!visuals.some(v => v.type === 'narrative')) visuals.push({ id: vid(), type: 'narrative', title: 'What the data says', category: [], values: [], filters: [], format: { narrativeTable: extra.table }, layout: { x: 0, y: 0, w: 12, h: 6 } });
  // at most 6 headline cards: more read as noise
  let cards = 0;
  const trimmed = visuals.filter(v => v.type !== 'card' || ++cards <= 6);
  return {
    plan: { id: 'custom', title: 'Your dashboard', score: 1000, summary: text, why: `Built from your description${unmatched.length ? `. Couldn't match: ${unmatched.join(', ')}` : ''}.`, answers: [], visuals: packLayout(trimmed), measures: extra.measures },
    unmatched,
  };
}

/** Which recommended pages a description asks for, by the words it uses (any data: money words pick the money pages). */
const INTENTS: [RegExp, RegExp][] = [
  [/^flow:moves/, /\b(in\s*(?:and|&|\/)\s*out|flows?|inflows?|outflows?|cash\s*flow|drawals?|drawdowns?|repay\w*|bridge|net|movements?|coming|going|receipts?|payments?|money)\b/i],
  [/^flow:position/, /\b(exposure|position|outstanding|balances?|limits?|sanction\w*|lenders?|banks?|concentrat\w*|debt|loans?|borrow\w*|utili[sz]\w*|headroom|mis)\b/i],
  [/^flow:cost/, /\b(rates?|interest|cost|roi|yield|coupon|pricing|wair|expensive|cheap\w*)\b/i],
  [/^flow:schedule/, /\b(schedule|due|maturit\w*|timeline|calendar|upcoming|repayment\s*plan)\b/i],
  [/^trends$/, /\b(trends?|monthly|over\s*time|growth|forecast|seasonal\w*)\b/i],
  [/^(health|where|leaders|mix)$/, /\b(breakdown|mix|split|top|leaders?|ranking|regions?|risk|ageing|aging)\b/i],
  [/^overview$/, /./],
];

const HEAT = /\b(heat\s*-?\s*maps?|highlight\s+tables?)\b/i;
function intentVisuals(text: string, wb: Workbook, model: Model, have: Visual[]): { visuals: Visual[]; measures: PlannedMeasure[]; table?: string } {
  let plans: DashboardPlan[];
  try { plans = recommendDashboards(wb, model); } catch { return { visuals: [], measures: [] }; }
  if (!plans.length) return { visuals: [], measures: [] };
  const broad = /\b(dashboard|overview|everything|full|complete|whole|insights?|analysis|analyse|analyze|mis|report|best|powerful|deep)\b/i.test(text);
  const scored = plans.map((p, i) => {
    const hit = INTENTS.findIndex(([id, words]) => id.test(p.id) && words.test(text));
    return { p, s: hit < 0 ? -1 : (INTENTS.length - hit) * 10 - i * 0.01 + (p.id.startsWith('flow:') ? 5 : 0) };
  }).filter(x => x.s > 0 || broad).sort((a, b) => b.s - a.s);
  // a precise request (two or more phrases matched) gets a few supporting charts; a broad one a full page
  const haveCharts = have.filter(v => v.type !== 'card').length;
  const want = broad ? Math.max(0, 12 - haveCharts) : haveCharts < 3 ? 5 - haveCharts : 0;
  const visuals: Visual[] = [];
  const key = (v: Visual) => `${v.type === 'card' ? 'card' : (v.title ?? '').toLowerCase()}|${JSON.stringify(v.values)}|${JSON.stringify(v.category)}`;
  const titles = new Set(have.map(v => (v.title ?? '').toLowerCase()));
  const seen = new Set(have.map(key));
  const picked: DashboardPlan[] = [];
  const top = scored.slice(0, broad ? 3 : 2).map(x => x.p);
  const take = (p: DashboardPlan, v: Visual) => { titles.add((v.title ?? '').toLowerCase()); seen.add(key(v)); visuals.push({ ...v, id: vid() }); if (!picked.includes(p)) picked.push(p); };
  const fresh = (v: Visual) => !titles.has((v.title ?? '').toLowerCase()) && !seen.has(key(v));
  // headline cards from the best page first (up to six on the page in all), then charts from each page by turns
  const cardsHave = have.filter(v => v.type === 'card').length;
  for (const p of top) for (const v of p.visuals) if (v.type === 'card' && fresh(v) && cardsHave + visuals.length < 6) take(p, v);
  let charts = 0;
  for (let round = 0; charts < want && round < 20; round++) {
    let added = false;
    for (const p of top) {
      const v = p.visuals.find(x => x.type !== 'card' && x.type !== 'slicer' && x.type !== 'narrative' && fresh(x));
      if (!v || charts >= want) continue;
      take(p, v); charts++; added = true;
    }
    if (!added) break;
  }
  // a heat map (rows × columns, coloured by the value) when asked for, or on any broad request: two different
  // groupings of the same table and the page's main value
  if ((broad || HEAT.test(text)) && !have.some(v => v.type === 'heatmap')) {
    const pool = [...have, ...visuals, ...plans.flatMap(p => p.visuals)].filter(v => v.category.length && v.values.length && !v.series);
    const a = pool.find(v => v.category[0].column && !v.category[0].dateLevel);
    const b = a && pool.find(v => v.category[0].column && v.category[0].table === a.category[0].table && v.category[0].column !== a.category[0].column);
    const main = a?.values[0];
    if (a && b && main) {
      const h: Visual = { id: vid(), type: 'heatmap', title: `${model.fieldLabel(main)} by ${model.fieldLabel(a.category[0])} and ${model.fieldLabel(b.category[0])}`, category: [a.category[0]], series: b.category[0], values: [main], filters: [], format: { showLabels: true }, layout: { x: 0, y: 0, w: 6, h: 8 } };
      if (fresh(h)) { visuals.push(h); const pl = plans.find(p => p.visuals.includes(a)); if (pl && !picked.includes(pl)) picked.push(pl); }
    }
  }
  const refs = new Set(visuals.flatMap(v => [...v.values, ...(v.secondary ?? [])]).map(f => f.measure).filter(Boolean));
  const all = picked.flatMap(p => p.measures);
  const measures = all.filter((m, i) => all.findIndex(x => x.key === m.key) === i);
  // a measure another one refers to comes along; only measures the charts use (or need) are made
  const need = measures.filter(m => refs.has(NEW_MEASURE + m.key));
  for (let grew = true; grew;) { grew = false; const t = need.map(m => m.formula).join('\n'); for (const m of measures) if (!need.includes(m) && t.includes(`[${m.name}]`)) { need.push(m); grew = true; } }
  const table = visuals.flatMap(v => [...v.values, ...v.category]).find(f => f.table)?.table ?? picked[0]?.visuals.find(v => v.format.narrativeTable)?.format.narrativeTable;
  return { visuals, measures: need, table };
}

/**
 * Builds a single consolidated analytics report plan combining headline KPIs,
 * key trends, breakdowns, and an executive narrative across all data sheets.
 */
export function buildConsolidatedReportPlan(wb: Workbook, model: Model, dataSheets?: Sheet[]): DashboardPlan | null {
  const sheets = (dataSheets && dataSheets.length ? dataSheets : wb.sheets.filter(s => !s.hidden && wb.tables.some(t => t.sheetId === s.id)));
  if (!sheets.length && !wb.tables.length) return null;

  interface SheetMetric {
    sheet: Sheet;
    table: Table;
    analysis: ModelAnalysis;
    main: ValueField;
  }

  const sheetMetrics: SheetMetric[] = [];
  const allMeasures: PlannedMeasure[] = [];

  for (const sh of sheets) {
    const table = wb.tables.find(t => t.sheetId === sh.id);
    if (!table) continue;
    const a = analyzeModel(wb, model, table.id);
    if (!a) continue;
    const m = a.main ?? a.count;
    sheetMetrics.push({ sheet: sh, table, analysis: a, main: m });
  }

  if (!sheetMetrics.length) {
    const fallback = analyzeModel(wb, model);
    if (!fallback) return null;
    const primary = recommendDashboards(wb, model)[0];
    if (primary) return { ...primary, id: 'consolidated-analytics', title: 'Consolidated Analytics' };
    return null;
  }

  const visuals: Visual[] = [];
  const mk = (v: Omit<Visual, 'id' | 'filters' | 'format' | 'layout'> & { filters?: VisualFilter[]; format?: Visual['format']; layout?: Visual['layout'] }): Visual => ({
    id: vid(), filters: [], format: { showLegend: true, ...(v.format ?? {}) }, layout: v.layout ?? { x: 0, y: 0, w: 6, h: 8 }, ...v,
  });

  // 1. Slicers: check for date and key categories
  let addedDateSlicer = false;
  for (const item of sheetMetrics) {
    if (item.analysis.dateCol && !addedDateSlicer) {
      visuals.push(mk({
        type: 'slicer',
        title: sheetMetrics.length > 1 ? `${item.sheet.name}: ${item.analysis.dateCol.name}` : item.analysis.dateCol.name,
        category: [{ table: item.table.id, column: item.analysis.dateCol.name, dateLevel: 'year' }],
        values: [],
      }));
      addedDateSlicer = true;
    }
  }

  // Also add one category slicer if available
  for (const item of sheetMetrics) {
    if (item.analysis.small[0]) {
      visuals.push(mk({
        type: 'slicer',
        title: sheetMetrics.length > 1 ? `${item.sheet.name}: ${item.analysis.small[0].label}` : item.analysis.small[0].label,
        category: [item.analysis.small[0].ref],
        values: [],
      }));
      break;
    }
  }

  // 2. Headline KPI Cards from each sheet
  for (const item of sheetMetrics) {
    const cardTitle = sheetMetrics.length > 1 ? `${item.sheet.name}: ${item.main.label}` : item.main.label;
    visuals.push(mk({
      type: 'card',
      title: cardTitle,
      category: [],
      values: [item.main.ref],
    }));

    // If item has a distinct count or average, add it too
    if (item.main !== item.analysis.count && item.analysis.count) {
      visuals.push(mk({
        type: 'card',
        title: sheetMetrics.length > 1 ? `${item.sheet.name}: ${item.analysis.count.label}` : item.analysis.count.label,
        category: [],
        values: [item.analysis.count.ref],
      }));
    } else if (item.analysis.averages[0]) {
      visuals.push(mk({
        type: 'card',
        title: sheetMetrics.length > 1 ? `${item.sheet.name}: ${item.analysis.averages[0].label}` : item.analysis.averages[0].label,
        category: [],
        values: [item.analysis.averages[0].ref],
      }));
    }
  }

  // 3. Consolidated Trends (across sheets with dates)
  for (const item of sheetMetrics) {
    if (item.analysis.monthRef) {
      visuals.push(mk({
        type: 'line',
        title: sheetMetrics.length > 1 ? `${item.sheet.name}: ${item.main.label} Trend & Forecast` : `${item.main.label} Trend & Forecast`,
        category: [item.analysis.monthRef],
        values: [item.main.ref],
        format: { trend: true, forecast: 3 },
      }));
      break; // one full-width trend line is ideal
    }
  }

  // 4. Breakdown & Distribution Visuals
  for (const item of sheetMetrics) {
    const s0 = item.analysis.small[0];
    if (s0) {
      visuals.push(mk({
        type: s0.distinct <= 6 ? 'donut' : 'treemap',
        title: sheetMetrics.length > 1 ? `${item.sheet.name}: ${item.main.label} by ${s0.label}` : `${item.main.label} by ${s0.label}`,
        category: [s0.ref],
        values: [item.main.ref],
        sort: { by: 'value', dir: 'desc' },
      }));
    }
    const s1 = item.analysis.small[1];
    if (s1) {
      visuals.push(mk({
        type: 'bar',
        title: sheetMetrics.length > 1 ? `${item.sheet.name}: ${item.main.label} by ${s1.label}` : `${item.main.label} by ${s1.label}`,
        category: [s1.ref],
        values: [item.main.ref],
        sort: { by: 'value', dir: 'desc' },
        topN: 12,
        format: { showLabels: true },
      }));
    }
    // Limit breakdowns so page doesn't get overloaded
    if (visuals.filter(v => v.type === 'bar' || v.type === 'treemap' || v.type === 'donut').length >= 4) break;
  }

  // 5. Top Entities / Concentration Table
  for (const item of sheetMetrics) {
    const ent = item.analysis.entities[0];
    if (ent) {
      visuals.push(mk({
        type: 'table',
        title: sheetMetrics.length > 1 ? `${item.sheet.name}: Top ${ent.label}s` : `Top ${ent.label}s`,
        category: [ent.ref],
        values: [item.main.ref, item.analysis.count.ref],
        sort: { by: 'value', dir: 'desc' },
        topN: 10,
        format: { colorScale: true },
      }));
      break;
    }
  }

  // 6. Consolidated Executive Narrative / Summary
  visuals.push(mk({
    type: 'narrative',
    title: 'Consolidated Executive Summary',
    category: [],
    values: [],
  }));

  const answers = [
    'What are the consolidated headline numbers across all sheets?',
    'What are the primary drivers and highest-volume categories?',
    sheetMetrics.some(m => m.analysis.dateCol) ? 'How is the consolidated trend performing over time?' : 'How do groups compare across sheets?',
  ];

  return {
    id: 'consolidated-analytics',
    title: 'Consolidated Analytics',
    summary: `Consolidated executive analytics across ${sheetMetrics.length} sheet${sheetMetrics.length > 1 ? 's' : ''} (${sheetMetrics.map(m => m.sheet.name).join(', ')}).`,
    why: 'Synthesizes key metrics, trends and breakdowns across all data sheets into one unified executive view.',
    answers,
    score: 100,
    visuals: packLayout(visuals),
    measures: allMeasures,
  };
}

/**
 * Last checks on the suggested dashboards, from the data: nothing for a table of one or two rows; no
 * funnel or waterfall of plain row counts; and for a column of years, charts by year only (no months,
 * quarters, week days, year-to-date or "same period last year" of a single date a year).
 */
function tidyPlans(plans: DashboardPlan[], P: TableProfile, hasNumbers: boolean, rows: number): DashboardPlan[] {
  if (rows < 3) return [];
  const yearly = !!P.trendDate?.yearly;
  for (const p of plans) {
    p.visuals = p.visuals.filter(v => {
      if (!yearly) return true;
      if (v.category.some(c => c.dateLevel && c.dateLevel !== 'year') || (v.series && v.series.dateLevel && v.series.dateLevel !== 'year')) return false;
      if (/year to date|same period last year/i.test(v.title ?? '')) return false;
      return true;
    }).map(v => {
      let out = v;
      if (!hasNumbers && (v.type === 'funnel' || v.type === 'waterfall')) out = { ...out, type: 'bar' };
      if (yearly && out.title) out = { ...out, title: out.title.replace(/\bby month\b/g, 'by year').replace(/3-month forecast/g, 'forecast') };
      return out;
    });
  }
  return plans.filter(p => p.visuals.some(v => v.type !== 'narrative' && v.type !== 'slicer'));
}
