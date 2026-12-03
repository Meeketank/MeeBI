// Autopilot's reading of a whole workbook before it builds anything: which sheets hold the
// events (orders, payments, tickets), which are lookups that only describe them (customers,
// products, couriers), which is a calendar, which are copies of another sheet's columns and
// which stand alone. From that it plans a short set of pages: two for the main table, one shared
// page for every two or three tables linked to it, one for each unlinked table and one
// consolidated page. Lookups and the calendar get no pages of their own: their fields already
// split the charts of the tables they describe. What it cannot settle from the data, it asks.

import type { Workbook, Table, Relationship, Visual, FieldRef } from './types';
import type { Model } from './model';
import { profileTable, type TableProfile } from './understand';
import { recommendDashboards, buildConsolidatedReportPlan, packLayout, moneyPlans, NEW_MEASURE, type DashboardPlan } from './recommend';
import { crossTablePlan, flowPlansFor, flowSignature } from './moneyFlows';

export type SheetRole = 'fact' | 'lookup' | 'calendar' | 'reference' | 'copy';

export interface SheetReading {
  sheetId: string;
  tableId: string;
  name: string;
  rows: number;
  role: SheetRole;
  /** a short reason, shown next to the sheet ("describes Orders through Customer_ID") */
  why: string;
  /** for a copy: the sheet it has the same columns as */
  copyOf?: string;
  /** a data table linked (directly or through another) to the main one */
  nearMain?: boolean;
  /** pages of its money story (position, money in and out, rates, schedule): 0 when it tells none */
  money?: number;
  /** which money pages (plan ids) are its own */
  moneyIds?: string[];
  /** a sheet whose balances and flows are the same as this one's (it only adds its own pages) */
  echoOf?: string;
}

export interface PilotOption { id: string; label: string; detail: string }
export interface PilotQuestion { id: string; text: string; detail: string; options: PilotOption[]; recommended: string }
export type PilotAnswers = Record<string, string>;

export interface WorkbookReading {
  sheets: SheetReading[];
  /** the main table, when one stands out (most links to the other data tables) */
  hub?: string;
  questions: PilotQuestion[];
}

/** One page Autopilot will make: from one table, or a shared page of a few linked tables. */
export interface PilotPage {
  title: string;
  kind: 'main' | 'mainExtra' | 'linked' | 'single' | 'consolidated' | 'flow';
  tableIds: string[];
  /** a money page of the table (kind 'flow'): which of its money plans */
  flowIndex?: number;
  /** the table's own money plans (ids), when only some of them are its own */
  moneyIds?: string[];
}

const CAL_NAME = /^(dim_?)?(calendar|dates?|date_?dim(ension)?|time_?dim(ension)?)$/i;
const CAL_COL = /^(year|month|month_?name|month_?no|quarter|qtr|week|week_?day|weekday|day|day_?name|is_?weekend|fiscal)/i;

const MAX_PAGES = 12;
const PER_SHARED_PAGE = 3;

function signature(model: Model, t: Table): string {
  const ds = model.dataset(t.id);
  return ds ? ds.headers.map(h => h.trim().toLowerCase()).sort().join('\u0001') : '';
}

function isCalendar(name: string, p: TableProfile | null): boolean {
  if (CAL_NAME.test(name.trim())) return true;
  if (!p || !p.dates.length) return false;
  const d = p.dates[0];
  const dateParts = p.columns.filter(c => CAL_COL.test(c.name.trim())).length;
  return d.distinct >= p.rows * 0.95 && dateParts >= 2 && p.sums.filter(c => !CAL_COL.test(c.name.trim())).length === 0;
}

/** Reads the chosen sheets (all sheets with data when none are given) and decides what each one is. */
export function readWorkbook(wb: Workbook, model: Model, sheetIds?: string[]): WorkbookReading {
  const hidden = new Set(wb.sheets.filter(s => s.hidden).map(s => s.id));
  const pickSet = sheetIds ? new Set(sheetIds) : null;
  const tables: Table[] = [];
  for (const sh of wb.sheets) {
    if (hidden.has(sh.id) || (pickSet && !pickSet.has(sh.id))) continue;
    // one table per sheet: the first one on it (as Autopilot always did)
    const t = wb.tables.find(x => x.sheetId === sh.id);
    if (t) tables.push(t);
  }
  const ids = new Set(tables.map(t => t.id));
  const rels = wb.relationships.filter(r => r.active !== false && ids.has(r.fromTable) && ids.has(r.toTable));
  const prof = new Map(tables.map(t => [t.id, profileTable(model, t)]));
  const rowsOf = (t: Table) => prof.get(t.id)?.rows ?? 0;
  const nameOf = (id: string) => tables.find(t => t.id === id)?.name ?? '';
  const sheetName = (t: Table) => wb.sheets.find(s => s.id === t.sheetId)?.name ?? t.name;

  const out = new Map<string, SheetReading>();
  const read = (t: Table, role: SheetRole, why: string, copyOf?: string, nearMain?: boolean) => out.set(t.id, { sheetId: t.sheetId, tableId: t.id, name: sheetName(t), rows: rowsOf(t), role, why, copyOf, nearMain });

  // 1. copies: the same columns as a bigger sheet (one per month, region or year)
  const bySig = new Map<string, Table[]>();
  for (const t of tables) { const s = signature(model, t); if (s) bySig.set(s, [...(bySig.get(s) ?? []), t]); }
  for (const group of bySig.values()) {
    if (group.length < 2) continue;
    const [first, ...rest] = [...group].sort((a, b) => rowsOf(b) - rowsOf(a));
    for (const t of rest) read(t, 'copy', `same columns as ${sheetName(first)}`, first.id);
  }

  // 2. calendars, then lookups (only ever looked up by other tables) and stand-alone short lists
  for (const t of tables) {
    if (out.has(t.id)) continue;
    const p = prof.get(t.id) ?? null;
    if (isCalendar(t.name, p) || isCalendar(sheetName(t), p)) { read(t, 'calendar', 'a date table: its months and years split the other sheets'); continue; }
    const looksUp = rels.filter(r => r.fromTable === t.id && !CAL_NAME.test(nameOf(r.toTable)));
    const lookedUpBy = rels.filter(r => r.toTable === t.id);
    if (lookedUpBy.length && !looksUp.length) {
      const by = [...new Set(lookedUpBy.map(r => sheetName(tables.find(x => x.id === r.fromTable)!)))];
      read(t, 'lookup', `describes ${by.slice(0, 2).join(' and ')}${by.length > 2 ? ` and ${by.length - 2} more` : ''} through ${lookedUpBy[0].toColumn}`);
      continue;
    }
    if (!lookedUpBy.length && !looksUp.length && (rowsOf(t) <= 200 || (!p?.measures.length && !p?.trendDate))) {
      read(t, 'reference', rowsOf(t) <= 200 ? `a short list (${rowsOf(t)} rows), not linked to the other sheets` : 'no numbers or dates to chart, not linked to the other sheets');
      continue;
    }
  }
  const facts = tables.filter(t => !out.has(t.id));
  // nothing but lookups and lists (a single sheet, or a workbook of short lists): chart them as data
  if (!facts.length) {
    for (const t of tables) if (out.get(t.id)?.role !== 'copy') { out.delete(t.id); facts.push(t); }
  }

  // 3. the main table: linked to the most other data tables, then the most rows
  const factIds = new Set(facts.map(t => t.id));
  const factLinks = (id: string) => rels.filter(r => (r.fromTable === id && factIds.has(r.toTable)) || (r.toTable === id && factIds.has(r.fromTable))).length;
  const hubT = facts.length > 1 ? [...facts].sort((a, b) => factLinks(b.id) - factLinks(a.id) || rowsOf(b) - rowsOf(a))[0] : facts[0];
  const hub = hubT && (facts.length === 1 || factLinks(hubT.id) > 0) ? hubT.id : undefined;
  const near = linkedTo(hub, rels, factIds);
  for (const t of facts) {
    const p = prof.get(t.id);
    const what = p && p.subject.many !== 'rows' ? `${rowsOf(t).toLocaleString()} ${p.subject.many}` : `${rowsOf(t).toLocaleString()} rows`;
    read(t, 'fact', t.id === hub ? `the main table: ${what}, linked to ${factLinks(t.id)} other data sheet${factLinks(t.id) === 1 ? '' : 's'}` : near.has(t.id) ? `${what}, linked to ${sheetName(hubT!)}` : `${what}, on its own`, undefined, near.has(t.id));
  }

  // 4. what only the person can settle
  const questions: PilotQuestion[] = [];
  const copies = [...out.values()].filter(s => s.role === 'copy');
  if (copies.length) {
    const groups = [...new Set(copies.map(c => c.copyOf!))];
    const sample = groups.slice(0, 2).map(g => `${sheetName(tables.find(t => t.id === g)!)} (${copies.filter(c => c.copyOf === g).length + 1} sheets)`).join(', ');
    questions.push({
      id: 'copies',
      text: `${copies.length} sheet${copies.length > 1 ? 's have' : ' has'} the same columns as another sheet`,
      detail: `For example ${sample}. They look like the same data split by month, region or year.`,
      options: [
        { id: 'one', label: 'One set of pages per group', detail: 'Build from the biggest sheet of each group and leave the copies out, so the dashboards are not repeated.' },
        { id: 'each', label: 'Pages for every sheet', detail: 'Treat each copy as its own data and give it a page.' },
      ],
      recommended: 'one',
    });
  }
  const refs = [...out.values()].filter(s => s.role === 'reference');
  if (refs.length && facts.length) {
    questions.push({
      id: 'reference',
      text: `${refs.map(r => r.name).slice(0, 3).join(', ')}${refs.length > 3 ? ` and ${refs.length - 3} more` : ''} ${refs.length > 1 ? 'are' : 'is'} not linked to the other sheets`,
      detail: refs.length > 1 ? 'They are short lists with no column that matches the other sheets, so no chart can link them to the rest.' : `${refs[0].name} has no column that matches the other sheets, so no chart can link it to the rest.`,
      options: [
        { id: 'skip', label: refs.length > 1 ? 'Leave them out' : 'Leave it out', detail: 'It stays in the workbook; no dashboard page is made for it.' },
        { id: 'page', label: refs.length > 1 ? 'Give them a page' : 'Give it a page', detail: 'A small page of its own headline numbers and splits.' },
      ],
      recommended: 'skip',
    });
  }
  const order: SheetRole[] = ['fact', 'lookup', 'calendar', 'reference', 'copy'];
  // the money pages of each data sheet; a sheet that repeats another sheet's balances and flows (the same
  // facilities with a schedule added) keeps only the pages that are its own, such as the schedule
  const sigs = new Map<string, string>();
  const ordered = [...out.values()].filter(s => s.role === 'fact').sort((a, b) => (a.tableId === hub ? -1 : b.tableId === hub ? 1 : 0) || tables.findIndex(t => t.id === a.tableId) - tables.findIndex(t => t.id === b.tableId));
  for (const s of ordered) {
    try {
      let ids = flowPlansFor(wb, model, s.tableId).map(p => p.id);
      const sig = flowSignature(wb, model, s.tableId);
      const echo = sig ? sigs.get(sig) : undefined;
      if (echo) { ids = ids.filter(id => id.startsWith('flow:schedule:')); s.echoOf = echo; }
      else if (sig) sigs.set(sig, s.tableId);
      s.moneyIds = ids; s.money = ids.length;
    } catch { s.money = 0; }
  }
  const sheets = tables.map(t => out.get(t.id)!).sort((a, b) => order.indexOf(a.role) - order.indexOf(b.role) || (a.tableId === hub ? -1 : b.tableId === hub ? 1 : 0) || b.rows - a.rows);
  return { sheets, hub, questions };
}

/** Data tables reachable from the main one through relationships (directly or through another data table). */
function linkedTo(hub: string | undefined, rels: Relationship[], factIds: Set<string>): Set<string> {
  const seen = new Set<string>();
  if (!hub) return seen;
  const todo = [hub];
  while (todo.length) {
    const id = todo.pop()!;
    for (const r of rels) {
      const other = r.fromTable === id ? r.toTable : r.toTable === id ? r.fromTable : null;
      if (other && factIds.has(other) && other !== hub && !seen.has(other)) { seen.add(other); todo.push(other); }
    }
  }
  return seen;
}

const joinNames = (names: string[]) => (names.length <= 1 ? names.join('') : `${names.slice(0, -1).join(', ')} & ${names[names.length - 1]}`);

/** The pages to build, from the reading and the person's answers, and the data sheets that did not fit. */
export function planPilotPages(r: WorkbookReading, answers: PilotAnswers = {}): { pages: PilotPage[]; leftOut: string[] } {
  const ans = (q: string) => answers[q] ?? r.questions.find(x => x.id === q)?.recommended;
  const facts = r.sheets.filter(s => s.role === 'fact' || (s.role === 'copy' && ans('copies') === 'each'));
  const refs = r.sheets.filter(s => s.role === 'reference');
  const pages: PilotPage[] = [];
  const hub = facts.find(s => s.tableId === r.hub);
  // a sheet that tells a story of money gets pages of its own, never a share of a page
  const near = hub ? facts.filter(s => s !== hub && s.nearMain && !s.money) : [];
  const alone = facts.filter(s => s !== hub && !near.includes(s));
  const moneyPages = (s: SheetReading, from: number): PilotPage[] => Array.from({ length: Math.max(0, (s.money ?? 0) - from) }, (_, i) => ({ title: `${s.name}: money ${from + i}`, kind: 'flow' as const, tableIds: [s.tableId], flowIndex: from + i, moneyIds: s.moneyIds }));
  if (hub) {
    pages.push({ title: `${hub.name}: overview`, kind: 'main', tableIds: [hub.tableId], moneyIds: hub.moneyIds });
    pages.push({ title: `${hub.name}: trends & regions`, kind: 'mainExtra', tableIds: [hub.tableId], moneyIds: hub.moneyIds });
    // the main page shows its first money page, the second page its next one; the rest follow
    pages.push(...moneyPages(hub, 2));
  }
  const refPage = refs.length && ans('reference') === 'page';
  // what is left for the other data sheets: the consolidated page and a reference page come out of it
  let budget = MAX_PAGES - pages.length - 1 - (refPage ? 1 : 0);
  // linked tables share pages, three to a page (four when there are many), biggest first
  const share = (list: SheetReading[]): PilotPage[] => {
    const per = Math.min(4, Math.max(PER_SHARED_PAGE, Math.ceil(list.length / Math.max(1, budget))));
    const n = Math.ceil(list.length / per), out: PilotPage[] = [];
    for (let i = 0; i < n; i++) {
      const part = list.slice(Math.round((i * list.length) / n), Math.round(((i + 1) * list.length) / n));
      if (part.length === 1) out.push({ title: `${part[0].name}: overview`, kind: 'single', tableIds: [part[0].tableId] });
      else if (part.length) out.push({ title: joinNames(part.map(p => p.name)), kind: 'linked', tableIds: part.map(p => p.tableId) });
    }
    return out;
  };
  // tables on their own come first (nothing else shows them); a page each while there are few
  const ownPages = (s: SheetReading): PilotPage[] => [{ title: `${s.name}: overview`, kind: 'single', tableIds: [s.tableId], moneyIds: s.moneyIds }, ...moneyPages(s, 1)];
  const moneyAlone = alone.filter(s => s.money), plainAlone = alone.filter(s => !s.money);
  const own = [...moneyAlone.flatMap(ownPages), ...(plainAlone.length <= 4 ? plainAlone.flatMap(ownPages) : share(plainAlone))];
  const keepOwn = own.slice(0, Math.max(0, budget));
  budget -= keepOwn.length;
  const linked = budget > 0 ? share(near).slice(0, budget) : [];
  pages.push(...linked, ...keepOwn);
  if (refPage) pages.push({ title: refs.length === 1 ? `${refs[0].name}: overview` : 'Reference lists', kind: refs.length === 1 ? 'single' : 'linked', tableIds: refs.map(s => s.tableId) });
  const shown = new Set(pages.flatMap(p => p.tableIds));
  const leftOut = facts.filter(s => !shown.has(s.tableId)).map(s => s.name);
  // one page across the data tables (not lookups): the main one first, at most six
  const across = [hub, ...near, ...alone].filter((s): s is SheetReading => !!s).slice(0, 6);
  if (across.length > 1) pages.push({ title: 'Consolidated Analytics', kind: 'consolidated', tableIds: across.map(s => s.tableId) });
  return { pages, leftOut };
}

const SKIP_ON_SHARED = new Set(['slicer', 'narrative', 'decomposition', 'funnel', 'waterfall', 'table', 'matrix']);

/** Measures a plan makes, keyed per table so two tables' "% Express" do not clash on a shared page. */
function rekey(plan: DashboardPlan, tid: string): DashboardPlan {
  const k = (key: string) => `${tid}:${key}`;
  const fix = (f: FieldRef): FieldRef => (f.measure?.startsWith(NEW_MEASURE) ? { ...f, measure: NEW_MEASURE + k(f.measure.slice(NEW_MEASURE.length)) } : f);
  return {
    ...plan,
    measures: plan.measures.map(m => ({ ...m, key: k(m.key) })),
    visuals: plan.visuals.map(v => ({ ...v, values: v.values.map(fix), secondary: v.secondary?.map(fix), category: v.category.map(fix), series: v.series && fix(v.series) })),
  };
}

/** Works out one planned page as a dashboard (the slow part: run it between frames, a page at a time). */
export function buildPilotPage(wb: Workbook, model: Model, page: PilotPage): DashboardPlan | null {
  const sheetOf = (tid: string) => wb.sheets.find(s => s.id === wb.tables.find(t => t.id === tid)?.sheetId);
  if (page.kind === 'consolidated') {
    const sheets = page.tableIds.map(sheetOf).filter((s): s is NonNullable<typeof s> => !!s);
    const p = buildConsolidatedReportPlan(wb, model, sheets);
    // sheets of one money story: their headline figures side by side, through the dimension they share
    let across: DashboardPlan | null = null;
    try { const x = crossTablePlan(wb, model, page.tableIds); across = x && { ...x, visuals: packLayout(x.visuals) }; } catch { across = null; }
    if (across) return { ...across, title: page.title, measures: [...across.measures, ...(p?.measures ?? [])], spares: p?.visuals.filter(v => v.type !== 'card' && v.type !== 'slicer' && v.type !== 'narrative') };
    return p && { ...p, title: page.title };
  }
  if (page.kind === 'flow') {
    const tid = page.tableIds[0];
    const money = moneyPlans(wb, model, tid).filter(p => !page.moneyIds || page.moneyIds.includes(p.id)).map(p => rekey(p, tid));
    const plan = money[page.flowIndex ?? 0];
    if (!plan) return null;
    return withSpares(plan, recommendDashboards(wb, model, tid).map(p => rekey(p, tid)).filter(p => !p.id.startsWith('flow:')));
  }
  if (page.kind === 'linked') {
    const visuals: Visual[] = [];
    const measures: DashboardPlan['measures'] = [];
    const answers: string[] = [];
    const spareLists: { visuals: Visual[]; measures: DashboardPlan['measures'] }[] = [];
    const splitsOnPage = new Set<string>();
    for (const tid of page.tableIds) {
      const plans = recommendDashboards(wb, model, tid).map(p => rekey(p, tid));
      const p = plans.find(x => x.id === 'overview') ?? plans[0];
      if (!p) continue;
      const name = sheetOf(tid)?.name ?? '';
      const cards = p.visuals.filter(v => v.type === 'card').slice(0, 2);
      // two charts, preferring splits the page does not use yet (not every table "by Delay_Band")
      const charts = pickVaried(p.visuals.filter(v => v.type !== 'card' && !SKIP_ON_SHARED.has(v.type)), 2, splitsOnPage);
      for (const v of charts) splitsOnPage.add(splitOf(v));
      for (const v of [...cards, ...charts]) visuals.push({ ...v, title: `${name}: ${v.title ?? ''}`.trim() });
      const rest = sparesOf(plans, new Set([...cards, ...charts]), v => !SKIP_ON_SHARED.has(v.type));
      spareLists.push({ visuals: rest.visuals.map(v => ({ ...v, title: `${name}: ${v.title ?? ''}`.trim() })), measures: rest.measures });
      const used = new Set([...cards, ...charts].flatMap(v => [...v.values, ...(v.secondary ?? [])]).map(f => f.measure).filter(Boolean));
      measures.push(...p.measures.filter(m => used.has(NEW_MEASURE + m.key)));
      answers.push(...p.answers.slice(0, 1));
    }
    if (!visuals.length) return null;
    // the other charts of these tables, by turns, stand in for any chart another page already shows
    const spares = interleave(spareLists.map(l => l.visuals));
    const usedKeys = new Set(measures.map(m => m.key));
    for (const l of spareLists) for (const m of l.measures) if (!usedKeys.has(m.key)) { usedKeys.add(m.key); measures.push(m); }
    return { id: `pilot:${page.tableIds.join('+')}`, title: page.title, summary: `Headline numbers and main splits of ${page.title}, side by side.`, why: 'These tables are linked to the main one, so they share a page instead of getting pages of their own.', answers, score: 80, visuals: packLayout(visuals), measures, spares };
  }
  const tid = page.tableIds[0];
  const plans = recommendDashboards(wb, model, tid).map(p => rekey(p, tid));
  if (!plans.length) return null;
  // a money story leads with its position (or money in and out) page; the general overview follows as spares
  const money = plans.filter(p => p.id.startsWith('flow:') && (!page.moneyIds || page.moneyIds.includes(p.id)));
  const overview = money[0] ?? plans.find(p => p.id === 'overview') ?? plans[0];
  if (page.kind === 'mainExtra') {
    const extra = money[1] ?? ['where', 'trends', 'health', 'leaders', 'mix'].map(id => plans.find(p => p.id === id)).find(p => p && p !== overview);
    if (extra && money[1]) return withSpares(extra, plans.filter(p => p !== extra && p !== overview && !p.id.startsWith('flow:')));
    if (!extra) return null;
    return withSpares({ ...extra, title: `${sheetOf(tid)?.name ?? ''}: ${extra.title.replace(/^Executive\s+/i, '')}` }, plans.filter(p => p !== extra && p !== overview));
  }
  return withSpares(money[0] ? overview : { ...overview, title: page.title }, plans.filter(p => p !== overview && !p.id.startsWith('flow:')));
}

/** The charts of other plans (not cards, slicers or text), with the measures they need. */
function sparesOf(plans: DashboardPlan[], skip: Set<Visual>, keep: (v: Visual) => boolean = () => true): { visuals: Visual[]; measures: DashboardPlan['measures'] } {
  const visuals = interleave(plans.map(p => p.visuals.filter(v => !skip.has(v) && keep(v) && !NOT_SPARE.has(v.type))));
  const want = new Set(visuals.flatMap(v => [...v.values, ...(v.secondary ?? []), ...v.category, ...(v.series ? [v.series] : [])]).map(f => f.measure).filter(Boolean));
  const measures = plans.flatMap(p => p.measures).filter((m, i, all) => want.has(NEW_MEASURE + m.key) && all.findIndex(x => x.key === m.key) === i);
  return { visuals, measures };
}

function withSpares(plan: DashboardPlan, others: DashboardPlan[]): DashboardPlan {
  const rest = sparesOf(others, new Set(plan.visuals));
  const have = new Set(plan.measures.map(m => m.key));
  return { ...plan, spares: rest.visuals, measures: [...plan.measures, ...rest.measures.filter(m => !have.has(m.key))] };
}

/** What a chart splits its number by: "Delay_Band", or "Order_Date|yearMonth" for a trend. */
const splitOf = (v: Visual) => v.category.map(f => `${(f.column ?? '').trim().toLowerCase()}|${f.dateLevel ?? ''}`).sort().join(',');

/** Up to n charts in their order, those split by a field not yet on the page first (a trend over time always counts as new). */
function pickVaried(charts: Visual[], n: number, used: Set<string>): Visual[] {
  const fresh = charts.filter(v => v.category.some(f => f.dateLevel) || !used.has(splitOf(v)));
  const out = fresh.slice(0, n);
  for (const v of charts) if (out.length < n && !out.includes(v)) out.push(v);
  return charts.filter(v => out.includes(v));
}

/** One from each list in turn, so the spares cover every angle before a second chart of one. */
function interleave<T>(lists: T[][]): T[] {
  const out: T[] = [];
  for (let i = 0; lists.some(l => i < l.length); i++) for (const l of lists) if (i < l.length) out.push(l[i]);
  return out;
}

const NOT_SPARE = new Set(['card', 'multiCard', 'kpi', 'gauge', 'slicer', 'narrative', 'text', 'shape', 'image', 'button']);
