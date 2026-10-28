// Runs a whole brief pasted into Ask, every part of it for real, with progress as it goes:
//   1. data preparation: Power Query and Data view steps, DAX measures, calculated columns and tables
//      (store/prepBrief.ts does each step),
//   2. derived fields written in words ("Engagement Index = average of A + B + C"), made as
//      calculated columns, with a measure for each number,
//   3. report pages described visual by visual ("Page 1 - ...", "KPI Cards: ..."), built with the
//      brief's own measures,
//   4. business questions in numbered sections: each answered from the data, on a page of its own
//      with the findings, the recommendations and the charts behind them, plus a live dashboard
//      and, when the brief asks for one, a what-if calculator with its assumptions stated,
//   5. a check that every visual on every page made shows numbers,
// then one summary that says what was done and what could not be done, and why.
// Everything is in the model, so the Power BI (.pbix / .pbip) export carries it.
// The whole brief is one undo step.

import { useStore } from './store';
import { applyBuild } from './askBuild';
import { isPrepBrief, runPrepBriefAsync, buildBriefDashboard, addPrepToReport, nextFrame, PREP_TITLE, type PrepItem, type PrepReport } from './prepBrief';
import { derivedFormula } from '../engine/derivedField';
import { splitBrief, type BriefParts, type BriefSection, type DerivedField } from '../engine/briefParts';
import { answerSpec } from '../engine/assistant/pageSpec';
import { analyze, type Analysis, type ResultTable } from '../engine/analyst';
import { whatIfParts, colRef, tableRef } from '../engine/quickMeasures';
import { runQuery } from '../engine/query';
import { formatValue } from '../engine/format';
import { newId } from '../engine/address';
import { isError, type Measure, type Raw, type Report, type Table, type Value, type Visual, type VisualType } from '../engine/types';
import { effectiveFilters, visualQueryInput } from '../ui/report/visualData';

export interface BriefProgress { done: number; total: number; label: string }
export interface BriefGroup { title: string; items: PrepItem[] }
export interface BriefPage { name: string; visuals: number; withValues: number; empty: string[] }
export interface BriefRunReport {
  /** "All changes done: ..." or what was done and how many steps could not be */
  headline: string;
  allDone: boolean;
  groups: BriefGroup[];
  /** notes read from the brief that needed no change (shown folded away) */
  notes: string[];
  pages: BriefPage[];
  made: { measures: number; columns: number; tables: number; pages: number; visuals: number };
  failed: number;
  /** requests in the brief that no step did or checked */
  unchecked: number;
  ms: number;
}

const st = () => useStore.getState();
const fmtN = (n: number) => n.toLocaleString('en-US');
const plural = (n: number, one: string, many = `${one}s`) => `${fmtN(n)} ${n === 1 ? one : many}`;

/** Is this paste a brief the runner should do (rather than one question)? */
export function isWholeBriefText(text: string): BriefParts | null {
  if (text.trim().length < 40) return null;
  const parts = splitBrief(text);
  const plan = isPrepBrief(parts.prep);
  const prepWork = !!plan && plan.steps.some(s => s.action.kind !== 'note');
  if (prepWork || parts.questions.length >= 2 || parts.derived.length >= 2 || (parts.questions.length >= 1 && parts.derived.length >= 1)) return parts;
  return null;
}

// ── the main table and its columns ──────────────────────────────────────

function mainTable(): Table | undefined {
  const ts = st().wb.tables.filter(t => !t.dateTable && !t.calcTable && !st().wb.calcTables?.some(c => c.id === t.calcTable));
  // the brief's facts live in the biggest table that is not a parameter or a result sheet
  return ts.filter(t => !t.name.startsWith('BQ ') && !/ Value$/.test(t.name)).sort((a, b) => (b.endRow - b.headerRow) * (b.c2 - b.c1 + 1) - (a.endRow - a.headerRow) * (a.c2 - a.c1 + 1))[0];
}
const datasetOf = (t: Table) => st().model.dataset(t.id);
const headersOf = (t: Table) => datasetOf(t)?.headers ?? [];
const fresh = (t: Table) => st().wb.tables.find(x => x.id === t.id) ?? t;

function makeDerived(f: DerivedField): PrepItem {
  const t = mainTable();
  if (!t) return { status: 'failed', text: `${f.name}: there is no table to add it to.` };
  if (t.big) return { status: 'failed', text: `${f.name}: ${t.name} is a big table held in DuckDB; add the column from the Data view.` };
  const d = derivedFormula(st().model, t, f);
  if ('error' in d) return { status: 'failed', text: `Make ${f.name}: ${d.error}.` };
  const have = headersOf(t).find(h => h.toLowerCase() === f.name.toLowerCase());
  if (have) return { status: 'same', text: `${t.name} already has ${have}; it is used as it is.` };
  const err = st().addCalculatedColumn(t.id, f.name, d.formula);
  if (err) return { status: 'failed', text: `Make ${f.name} on ${t.name}: ${err}` };
  const ds = datasetOf(fresh(t))!;
  const i = ds.headers.findIndex(h => h.toLowerCase() === f.name.toLowerCase());
  const vals = i >= 0 ? ds.cols[i] : [];
  const errs = vals.filter(isError).length;
  let measure = '';
  if (d.measure && !st().wb.measures.some(m => m.name.toLowerCase() === d.measure!.name.toLowerCase())) {
    const m = st().addMeasure({ name: d.measure.name, tableId: t.id, formula: d.measure.dax, format: d.measure.format, folder: 'Derived', description: `Average of the ${f.name} column (made from the brief)` });
    const v = st().model.evalMeasure(m, []);
    measure = ` Also made the measure ${m.name} = ${m.formula}${isError(v) ? '' : `, which gives ${formatValue(v, m.format).text}`}.`;
  }
  const sample = d.numeric
    ? (() => { const xs = vals.filter((v): v is number => typeof v === 'number'); return xs.length ? `values from ${formatValue(Math.min(...xs), '#,##0.0').text} to ${formatValue(Math.max(...xs), '#,##0.0').text}` : ''; })()
    : (() => { const c = new Map<string, number>(); for (const v of vals) if (typeof v === 'string' && v) c.set(v, (c.get(v) ?? 0) + 1); return [...c.entries()].sort((a, b) => b[1] - a[1]).map(([k, n]) => `${k} ${fmtN(n)}`).join(', '); })();
  return { status: errs === vals.length && vals.length ? 'failed' : 'done', text: `Made the calculated column ${f.name} on ${t.name}: ${d.how}. Formula ${d.formula}${sample ? `; ${sample}` : ''}${errs ? `; ${plural(errs, 'row')} give an error` : ''}.${measure}` };
}

// ── business questions ──────────────────────────────────────────────────

/** Put one result table on its own sheet, for the charts of a question page. */
function tableToSheet(t: ResultTable, prefix: string): Table | null {
  if (!t.rows.length) return null;
  const grid: Raw[][] = [t.headers, ...t.rows.map(r => r.map(c => (c === undefined ? null : c)))];
  const formats: Record<string, string | undefined> = {};
  t.headers.forEach((h, i) => { if (t.formats?.[i]) formats[h.toLowerCase()] = t.formats[i]; });
  let name = `${prefix} ${t.title}`.replace(/[\\/?*[\]:]/g, ' ').replace(/\s+/g, ' ').trim().slice(0, 31).trim();
  for (let k = 2; st().wb.sheets.some(s => s.name.toLowerCase() === name.toLowerCase()); k++) name = `${name.slice(0, 28)} ${k}`;
  const before = st().activeSheetId;
  const made = st().createTableFromGrid(name, grid, formats);
  useStore.setState({ activeSheetId: before });
  return made;
}

/** The visual for a result table: the chart its numbers call for, else the table itself. */
function visualFor(t: ResultTable, table: Table, layout: Visual['layout']): Omit<Visual, 'id'> {
  const ref = (h: string) => ({ table: table.id, column: h, agg: 'sum' as const, label: h });
  const c = t.chart;
  if (c && t.rows.length > 1) {
    const label = t.headers[c.label], cols = [c.value, ...(c.also ?? [])].map(k => t.headers[k]);
    const type: VisualType = c.type === 'line' ? 'line' : c.type === 'column' ? 'column' : 'bar';
    return { type, title: t.title, category: [{ table: table.id, column: label }], values: cols.map(ref), filters: [], sort: c.type === 'line' || c.type === 'column' || c.also?.length ? { by: 'category', dir: 'asc' } : { by: 'value', dir: 'desc' }, ...(c.type === 'line' ? {} : { topN: 15 }), format: { showLegend: cols.length > 1, showLabels: true, numberFormat: t.formats?.[c.value] }, layout };
  }
  const label = t.headers[0];
  const vals = t.headers.filter((_, i) => i > 0 && t.rows.some(r => typeof r[i] === 'number')).slice(0, 5);
  return { type: 'table', title: t.title, category: [{ table: table.id, column: label }], values: vals.map(ref), filters: [], format: {}, layout };
}

const textBox = (title: string, text: string, layout: Visual['layout']): Omit<Visual, 'id'> => ({ type: 'text', title, category: [], values: [], filters: [], format: { text, showLegend: false, showLabels: false }, layout });

/** One page per business question section: the answers in words, then the charts behind them. */
function questionPage(sec: BriefSection, k: number, rep: Report): { item: PrepItem; page?: string; missing?: PrepItem[] } {
  const model = st().model;
  const asks = sec.bullets.length ? sec.bullets : [sec.title];
  const res = analyze(asks.join('\n'), model);
  const found: Analysis[] = res?.analyses ?? [];
  if (!found.length) {
    const lack = res?.lacking[0];
    return { item: { status: 'failed', text: `${sec.title}: the data does not hold what this needs${lack?.need.length ? ` (it needs ${lack.need.join(', ')})` : ''}.` } };
  }
  const findings = [...new Set(found.flatMap(a => [a.headline, ...a.findings.slice(0, 3)]))].slice(0, 8);
  const actions = [...new Set(found.flatMap(a => a.actions))].slice(0, 5);
  const assumptions = [...new Set(found.flatMap(a => a.assumptions))].slice(0, 3);
  const words = [
    `What the data shows`,
    ...findings.map(x => `• ${x}`),
    ...(actions.length ? ['', 'Recommendations', ...actions.map(x => `• ${x}`)] : []),
    ...(assumptions.length ? ['', `Assumptions: ${assumptions.join(' ')}`] : []),
  ].join('\n');
  const tables = found.flatMap(a => a.tables).filter(t => t.rows.length > 1);
  const charted = [...tables.filter(t => t.chart), ...tables.filter(t => !t.chart)].slice(0, 3);
  const visuals: Visual[] = [{ ...textBox(sec.title, words, { x: 0, y: 0, w: 12, h: Math.min(9, 3 + Math.ceil((findings.length + actions.length) / 2)) }), id: newId('vz') }];
  const top = visuals[0].layout.h;
  charted.forEach((t, j) => {
    const sheet = tableToSheet(t, `Q${k + 1}`);
    if (sheet) visuals.push({ ...visualFor(t, sheet, { x: (j % 2) * 6, y: top + Math.floor(j / 2) * 8, w: 6, h: 8 }), id: newId('vz') });
  });
  const name = uniquePage(rep, `${k + 1}. ${sec.title}`.slice(0, 48));
  st().updateReport(rep.id, r => ({ ...r, pages: [...r.pages, { id: newId('pg'), name, visuals, filters: [] }] }), 'Brief: question page');
  // parts of the section the data could not answer stay listed, so the page is not taken for the whole answer
  const missing: PrepItem[] = (res?.lacking ?? []).map(l => ({ status: 'failed', text: `${sec.title}: "${l.title}" was not answered: the data does not hold ${l.need.length ? l.need.join(', ') : 'what it needs'}.` }));
  return { item: { status: 'done', text: `Answered "${sec.title}" on the page ${name}${missing.length ? ` (in part: ${plural(missing.length, 'part')} not answered, listed below)` : ''}: ${found.map(a => a.headline).join(' ')} ${plural(visuals.length - 1, 'chart')}, ${plural(actions.length, 'recommendation')}.` }, page: name, missing };
}

function uniquePage(rep: Report, want: string): string {
  const pages = st().wb.reports.find(r => r.id === rep.id)?.pages ?? rep.pages;
  let name = want;
  for (let k = 2; pages.some(p => p.name.toLowerCase() === name.toLowerCase()); k++) name = `${want} ${k}`;
  return name;
}

// ── the what-if calculator ──────────────────────────────────────────────

function ensureMeasure(name: string, tableId: string, formula: string, format: string, folder = 'What-if'): Measure {
  return st().wb.measures.find(m => m.name.toLowerCase() === name.toLowerCase()) ?? st().addMeasure({ name, tableId, formula, format, folder, description: 'Made by the brief runner' });
}

function parameter(name: string, min: number, max: number, step: number, value: number): { table: Table; measure: Measure } | null {
  const have = st().wb.tables.find(t => t.name.toLowerCase() === name.toLowerCase());
  const parts = whatIfParts({ name, min, max, step, value });
  if (parts.error) return null;
  const before = st().activeSheetId;
  const t = have ?? st().createTableFromGrid(name, parts.grid);
  useStore.setState({ activeSheetId: before });
  if (!t) return null;
  return { table: t, measure: ensureMeasure(parts.measureName, t.id, parts.formula(t.name), '#,##0.##', 'Parameters') };
}

/** The leaver count of a people table: an Attrition Yes/No column, else a filled leaving date. */
function leaverDax(t: Table): string | null {
  const ds = datasetOf(t);
  if (!ds) return null;
  const T = tableRef(t.name);
  const yes = ds.headers.findIndex((h, i) => /attrition|^left$|leaver|terminated|resigned|exited/i.test(h) && ds.types[i] !== 'date' && ds.cols[i].some(v => /^(yes|y|true|1)$/i.test(String(v))));
  if (yes >= 0) {
    const v = ds.cols[yes].find(x => /^(yes|y|true|1)$/i.test(String(x)));
    return `CALCULATE ( COUNTROWS ( ${T} ), ${colRef(t.name, ds.headers[yes])} = ${typeof v === 'number' ? v : `"${v}"`} )`;
  }
  const date = ds.headers.findIndex((h, i) => ds.types[i] === 'date' && /leav|living|exit|termination|resign|end|left/i.test(h));
  return date >= 0 ? `CALCULATE ( COUNTROWS ( ${T} ), NOT ISBLANK ( ${colRef(t.name, ds.headers[date])} ) )` : null;
}

/** An interactive what-if page: sliders for the assumptions, the projected figures, and the assumptions in words. */
function whatIfPage(rep: Report, words: string): { item: PrepItem; page?: string } {
  const t = mainTable();
  if (!t) return { item: { status: 'failed', text: 'What-if calculator: there is no table.' } };
  const T = tableRef(t.name);
  const ds = datasetOf(t)!;
  const pct = Number(/(\d+(?:\.\d+)?)\s*%/.exec(words)?.[1] ?? 10);
  const leavers = leaverDax(t);
  const dept = ds.headers.find(h => /^(department|dept|division|business\s*unit|team|function)$/i.test(h)) ?? ds.headers.find((h, i) => ds.types[i] === 'text' && new Set(ds.cols[i]).size <= 12 && new Set(ds.cols[i]).size >= 2);
  const visuals: Visual[] = [];
  const v = (x: Omit<Visual, 'id'>) => visuals.push({ ...x, id: newId('vz') } as Visual);
  let assumption: string;
  let made: string[];
  if (leavers) {
    const change = parameter('Attrition Change %', 0, 100, 5, pct);
    const cost = parameter('Cost per Departure', 5000, 100000, 5000, 25000);
    if (!change || !cost) return { item: { status: 'failed', text: 'What-if calculator: the parameter tables could not be made.' } };
    const head = ensureMeasure('Headcount', t.id, `COUNTROWS ( ${T} )`, '#,##0', 'KPIs');
    const left = ensureMeasure('Attrition Count', t.id, leavers, '#,##0', 'KPIs');
    ensureMeasure('Attrition Rate %', t.id, 'DIVIDE ( [Attrition Count], [Headcount] )', '0.0%', 'KPIs');
    const active = ensureMeasure('Active Headcount', t.id, `[${head.name}] - [${left.name}]`, '#,##0');
    const extra = ensureMeasure('Projected Extra Leavers', t.id, `ROUND ( [${left.name}] * [${change.measure.name}] / 100, 0 )`, '#,##0');
    const proj = ensureMeasure('Projected Headcount', t.id, `[${active.name}] - [${extra.name}]`, '#,##0');
    const projRate = ensureMeasure('Projected Attrition Rate %', t.id, `DIVIDE ( [${left.name}] + [${extra.name}], [${head.name}] )`, '0.0%');
    const costM = ensureMeasure('Estimated Cost Impact', t.id, `[${extra.name}] * [${cost.measure.name}]`, '#,##0');
    assumption = `Assumption-based, illustrative only (not a statistical forecast). Projected extra leavers = current leavers × the attrition change you pick; each extra departure costs the cost per departure you pick (default 25,000, a stated assumption: the data has no cost field). Pick a ${dept ?? 'group'} in the slicer (for example Sales) to see the scenario for that group only.`;
    v({ type: 'slicer', title: 'Attrition change %', category: [{ table: change.table.id, column: headersOf(change.table)[0] ?? change.table.name }], values: [], filters: [], format: { slicerStyle: 'dropdown' }, layout: { x: 0, y: 0, w: 4, h: 2 } });
    v({ type: 'slicer', title: 'Cost per departure', category: [{ table: cost.table.id, column: headersOf(cost.table)[0] ?? cost.table.name }], values: [], filters: [], format: { slicerStyle: 'dropdown' }, layout: { x: 4, y: 0, w: 4, h: 2 } });
    if (dept) v({ type: 'slicer', title: dept, category: [{ table: t.id, column: dept }], values: [], filters: [], format: { slicerStyle: 'dropdown' }, layout: { x: 8, y: 0, w: 4, h: 2 } });
    [active, proj, extra, projRate, costM].forEach((m, k) => v({ type: 'card', title: m.name, category: [], values: [{ measure: m.id }], filters: [], format: {}, layout: { x: k < 3 ? k * 4 : (k - 3) * 6, y: k < 3 ? 2 : 5, w: k < 3 ? 4 : 6, h: 3 } }));
    if (dept) v({ type: 'bar', title: `Headcount now and projected by ${dept}`, category: [{ table: t.id, column: dept }], values: [{ measure: active.id }, { measure: proj.id }], filters: [], format: { showLegend: true, showLabels: true }, layout: { x: 0, y: 8, w: 7, h: 8 } });
    v(textBox('What-If Calculator (assumption-based)', assumption, { x: dept ? 7 : 0, y: 8, w: dept ? 5 : 12, h: 8 }));
    made = [change.table.name, cost.table.name, active.name, extra.name, proj.name, projRate.name, costM.name];
  } else {
    const money = st().wb.measures.find(m => /total\s*sales|revenue/i.test(m.name)) ?? null;
    const col = ds.headers.find((h, i) => ds.types[i] === 'number' && /sales|revenue|amount|value/i.test(h));
    if (!money && !col) return { item: { status: 'failed', text: 'What-if calculator: there is no leaver column and no sales column to build a scenario on.' } };
    const base = money ?? ensureMeasure(`Total ${col}`, t.id, `SUM ( ${colRef(t.name, col!)} )`, '#,##0', 'KPIs');
    const change = parameter('Change %', -50, 50, 5, pct);
    if (!change) return { item: { status: 'failed', text: 'What-if calculator: the parameter table could not be made.' } };
    const proj = ensureMeasure(`Projected ${base.name}`, t.id, `[${base.name}] * ( 1 + [${change.measure.name}] / 100 )`, '#,##0');
    const diff = ensureMeasure(`${base.name} Change`, t.id, `[${proj.name}] - [${base.name}]`, '#,##0');
    assumption = `Assumption-based, illustrative only: ${base.name} moves by the change you pick, the same for every group, with nothing else changing.`;
    v({ type: 'slicer', title: 'Change %', category: [{ table: change.table.id, column: headersOf(change.table)[0] ?? change.table.name }], values: [], filters: [], format: { slicerStyle: 'dropdown' }, layout: { x: 0, y: 0, w: 4, h: 2 } });
    [base, proj, diff].forEach((m, k) => v({ type: 'card', title: m.name, category: [], values: [{ measure: m.id }], filters: [], format: {}, layout: { x: k * 4, y: 2, w: 4, h: 3 } }));
    if (dept) v({ type: 'bar', title: `${base.name} now and projected by ${dept}`, category: [{ table: t.id, column: dept }], values: [{ measure: base.id }, { measure: proj.id }], filters: [], format: { showLegend: true }, layout: { x: 0, y: 5, w: 7, h: 8 } });
    v(textBox('What-If Calculator (assumption-based)', assumption, { x: dept ? 7 : 0, y: 5, w: dept ? 5 : 12, h: 8 }));
    made = [change.table.name, proj.name, diff.name];
  }
  const name = uniquePage(rep, 'What-If Calculator');
  st().updateReport(rep.id, r => ({ ...r, pages: [...r.pages, { id: newId('pg'), name, visuals, filters: [] }] }), 'Brief: what-if page');
  return { item: { status: 'done', text: `Built the interactive what-if calculator on the page ${name}: ${made.join(', ')}. ${assumption}` }, page: name };
}

// ── checking the pages ──────────────────────────────────────────────────

const NO_QUERY: VisualType[] = ['text', 'slicer', 'button', 'image', 'shape', 'narrative', 'qa', 'python', 'rScript', 'decomposition', 'keyInfluencers', 'boxPlot', 'histogram'];

/** Does each visual on the page show numbers? */
export function checkPage(rep: Report, pageName: string): BriefPage | null {
  const s = st();
  const r = s.wb.reports.find(x => x.id === rep.id) ?? rep;
  const page = r.pages.find(p => p.name === pageName);
  if (!page) return null;
  let withValues = 0;
  const empty: string[] = [];
  for (const v of page.visuals) {
    if (NO_QUERY.includes(v.type)) { withValues++; continue; }
    let ok = false;
    try {
      const filters = effectiveFilters(page, v, undefined, undefined, r);
      // a matrix is drawn from its rows, columns and values grouped together
      const q = v.type === 'matrix' ? (v.values.length ? { category: v.category, series: v.series, values: v.values, filters, sort: { by: 'category' as const, dir: 'asc' as const }, maxGroups: 5000 } : null) : visualQueryInput(s.model, v, filters);
      const res = q ? runQuery(s.model, q) : null;
      const vals: Value[] = res && !res.error ? [...res.totals, ...res.rows.flatMap(x => (x as { values?: Value[] }).values ?? [])] : [];
      ok = !!res && !res.error && (res.rows.length > 0 || res.totals.length > 0) && vals.some(x => typeof x === 'number' || typeof x === 'string') && !res.totals.every(x => isError(x));
      if (!ok) empty.push(`${v.title || v.type}${res?.error ? ` (${res.error})` : res?.totals.find(isError) ? ` (${(res.totals.find(isError) as { detail?: string }).detail ?? 'error'})` : ''}`);
    } catch (e) { empty.push(`${v.title || v.type} (${(e as Error).message})`); }
    if (ok) withValues++;
  }
  return { name: page.name, visuals: page.visuals.length, withValues, empty };
}

// ── running it all ──────────────────────────────────────────────────────

/** Do every part of a brief, reporting progress, and say what was done. Null when the text is not a brief. */
export async function runBrief(text: string, onProgress?: (p: BriefProgress) => void, given?: BriefParts): Promise<BriefRunReport | null> {
  const parts = given ?? isWholeBriefText(text);
  if (!parts) return null;
  const t0 = Date.now();
  const startWb = st().wb, startUndo = st().undoStack;
  const before = { measures: st().wb.measures.length, tables: st().wb.tables.length, columns: new Map(st().wb.tables.map(t => [t.id, headersOf(t)])) };
  const plan = isPrepBrief(parts.prep);
  const prepWork = plan ? plan.steps.filter(s => s.action.kind !== 'note').length : 0;
  const whatIf = [...parts.questions, ...parts.deliverables].some(sc => /what[\s-]*if|scenario|calculator/i.test(`${sc.title} ${sc.bullets.join(' ')}`));
  const total = prepWork + parts.derived.length + (parts.spec ? 1 : 0) + (parts.questions.length ? parts.questions.length + 1 : 0) + (whatIf ? 1 : 0) + 1;
  let done = 0;
  const tick = async (label: string) => { onProgress?.({ done, total, label }); done++; await nextFrame(); };
  const groups: BriefGroup[] = [];
  const notes: string[] = [];
  const pagesMade: string[] = [];
  if (!st().wb.reports.length) st().addReport();
  const rep = () => st().wb.reports.find(r => r.id === st().activeReportId) ?? st().wb.reports[0];

  // 1. data preparation, measures, calculated columns and tables
  let prep: PrepReport | null = null;
  if (plan) {
    const base = done;
    const pagesBefore = new Set(rep().pages.map(p => p.name));
    // a brief with its own pages or questions gets those, not the standard dashboard
    prep = await runPrepBriefAsync(parts.prep, { addToReport: false, buildDashboard: !parts.spec && !parts.questions.length }, p => { done = base + p.done; onProgress?.({ done, total, label: p.label }); });
    done = base + prepWork;
    if (prep) {
      const kinds = (x: PrepItem) => x.status !== 'noted';
      const steps = prep.items.filter(kinds);
      const isModel = (x: PrepItem) => /^(?:Made|Updated|Remade) the (?:measure|calculated column|table)\b|^(?:Made|Updated) the measure|gives #|^Make the (?:measure|calculated column)/.test(x.text);
      groups.push({ title: 'Data preparation', items: steps.filter(x => !isModel(x)) });
      const model = steps.filter(isModel);
      if (model.length) groups.push({ title: 'Measures, calculated columns and tables', items: model });
      notes.push(...prep.items.filter(x => x.status === 'noted').map(x => x.text));
      for (const p of rep().pages) if (!pagesBefore.has(p.name)) pagesMade.push(p.name);
    }
  }

  // 2. derived fields written in words
  if (parts.derived.length) {
    const items: PrepItem[] = [];
    for (const f of parts.derived) { await tick(`Making ${f.name}`); try { items.push(makeDerived(f)); } catch (e) { items.push({ status: 'failed', text: `${f.name}: ${(e as Error).message}` }); } }
    groups.push({ title: 'Derived fields', items });
  }

  // 3. the report pages the brief describes
  if (parts.spec) {
    await tick('Building the report pages');
    const items: PrepItem[] = [];
    try {
      const reply = answerSpec(parts.spec, st().model);
      if (!reply?.build) items.push({ status: 'failed', text: 'The page descriptions could not be read into visuals.' });
      else {
        const res = applyBuild(reply.build, { pageName: reply.build.page, newPage: true });
        const names = [reply.build.page, ...(reply.build.pages ?? []).map(p => p.name)].filter((x): x is string => !!x);
        const r = st().wb.reports.find(x => x.id === rep().id)!;
        // the pages as named after building (a second run gets "Overview 2")
        const madeNames = r.pages.slice(-names.length).map(p => p.name);
        pagesMade.push(...madeNames);
        items.push({ status: 'done', text: `Built ${plural(madeNames.length, 'page')} with ${plural(res.visuals.length, 'visual')}: ${madeNames.join(', ')}.${res.measures ? ` Made ${plural(res.measures, 'more measure')} the visuals needed.` : ''}` });
        for (const p of res.problems) items.push({ status: 'failed', text: p });
        for (const pt of reply.points) if (/^Makes \d+ new measure/.test(pt)) notes.push(pt);
      }
    } catch (e) { items.push({ status: 'failed', text: `Building the pages: ${(e as Error).message}` }); }
    groups.push({ title: 'Report pages', items });
  }

  // 4. business questions, a live dashboard and the what-if calculator
  if (parts.questions.length) {
    const items: PrepItem[] = [];
    await tick('Building the live dashboard');
    try {
      const pagesBefore = new Set(rep().pages.map(p => p.name));
      const built = buildBriefDashboard();
      if (built) {
        const now = rep().pages.filter(p => !pagesBefore.has(p.name) || built.pages.includes(p.name)).map(p => p.name);
        pagesMade.push(...now.filter(n => !pagesMade.includes(n)));
        items.push({ status: 'done', text: `Built the live dashboard pages ${built.pages.join(', ')}: they use measures, so slicers and filters work on them.` });
      } else items.push({ status: 'failed', text: 'The live dashboard was not built: the data did not hold what its pages need.' });
    } catch (e) { items.push({ status: 'failed', text: `The dashboard: ${(e as Error).message}` }); }
    for (const [k, sec] of parts.questions.entries()) {
      await tick(`Answering ${sec.title}`);
      try { const r = questionPage(sec, k, rep()); items.push(r.item, ...(r.missing ?? [])); if (r.page) pagesMade.push(r.page); } catch (e) { items.push({ status: 'failed', text: `${sec.title}: ${(e as Error).message}` }); }
    }
    if (whatIf) {
      await tick('Building the what-if calculator');
      const words = [...parts.questions, ...parts.deliverables].filter(sc => /what[\s-]*if|scenario|calculator/i.test(`${sc.title} ${sc.bullets.join(' ')}`)).flatMap(sc => sc.bullets).join(' ');
      try { const r = whatIfPage(rep(), words); items.push(r.item); if (r.page) pagesMade.push(r.page); } catch (e) { items.push({ status: 'failed', text: `What-if calculator: ${(e as Error).message}` }); }
    }
    groups.push({ title: 'Business questions', items });
  } else if (whatIf) {
    await tick('Building the what-if calculator');
    const r = whatIfPage(rep(), parts.deliverables.flatMap(sc => sc.bullets).join(' '));
    groups.push({ title: 'What-if', items: [r.item] });
    if (r.page) pagesMade.push(r.page);
  }

  // 5. every visual on every page made shows numbers
  await tick('Checking every visual shows numbers');
  const pages = [...new Set(pagesMade)].map(n => checkPage(rep(), n)).filter((x): x is BriefPage => !!x);
  // 6. every deliverable the brief lists gets an outcome: checked, not done, or not checked
  if (parts.deliverables.length) groups.push({ title: 'Deliverables', items: deliverableOutcomes(parts.deliverables, pages, groups) });
  if (pages.length) {
    groups.push({ title: 'Check of the pages', items: pages.map(p => (p.empty.length
      ? { status: 'failed' as const, text: `${p.name}: ${p.withValues} of ${plural(p.visuals, 'visual')} show values; empty: ${p.empty.join(', ')}.` }
      : { status: 'checked' as const, text: `${p.name}: all ${plural(p.visuals, 'visual')} show values.` })) });
  }
  // the first page of the report keeps the record of every step, as the brief asks
  const all = groups.flatMap(g => g.items);
  const failed = all.filter(x => (x.status === 'failed' || x.status === 'blocked' || x.status === 'ask')).length;
  const unchecked = all.filter(x => x.status === 'unchecked').length;
  const steps = all.filter(x => x.status !== 'noted').length;
    // new columns on the tables that were there before (a new table's own columns are not counted)
  const newCols = st().wb.tables.reduce((n, t) => { const had = before.columns.get(t.id); return had ? n + headersOf(t).filter(h => !had.includes(h)).length : n; }, 0);
  const made = { measures: Math.max(0, st().wb.measures.length - before.measures), tables: Math.max(0, st().wb.tables.length - before.tables), columns: newCols, pages: pages.length, visuals: pages.reduce((n, p) => n + p.visuals, 0) };
  const what = [
    made.measures && plural(made.measures, 'measure'),
    made.columns && plural(made.columns, 'new column'),
    made.tables && plural(made.tables, 'table'),
    made.pages && `${plural(made.pages, 'report page')} with ${plural(made.visuals, 'visual')}`,
  ].filter(Boolean).join(', ');
  const changes = all.filter(x => x.status === 'done').length;
  const notChecked = unchecked ? ` ${plural(unchecked, 'request')} in the brief ${unchecked === 1 ? 'was' : 'were'} not checked; ${unchecked === 1 ? 'it is' : 'they are'} listed below.` : '';
  const headline = failed
    ? `Partly done: ${fmtN(steps - failed - unchecked)} of ${plural(steps, 'step')} done, ${fmtN(failed)} not done${what ? `; made ${what}` : ''}. The steps not done say why below.${notChecked}`
    : unchecked
      ? `Changes done, not all checked: ${plural(changes, 'change')} made${what ? ` (${what})` : ''}.${notChecked}`
      : `All changes done: ${plural(changes, 'change')} made${what ? ` (${what})` : ''}, and every step checked.`;
  const lines = [`Data preparation: ${headline}`, ...all.map((x, i) => `${i + 1}. ${LABEL[x.status]}: ${x.text}`)];
  // the record goes on a page of its own at the front when the first page is one the brief described
  const r0 = st().wb.reports.length ? rep() : undefined;
  if (r0?.pages[0] && pages.some(p => p.name === r0.pages[0].name) && !r0.pages[0].visuals.some(v => v.title === PREP_TITLE)) {
    st().updateReport(r0.id, r => ({ ...r, pages: [{ id: newId('pg'), name: PREP_TITLE, visuals: [], filters: [] }, ...r.pages] }), 'Data preparation');
  }
  try { addPrepToReport(lines, false); } catch { /* the record is a convenience */ }
  // open the first page made
  const first = rep().pages.find(p => p.name === pages[0]?.name);
  if (first) useStore.setState({ activeReportId: rep().id, activePageId: first.id });
  if (st().wb !== startWb) useStore.setState({ undoStack: [...startUndo, { wb: startWb, label: 'Brief' }], redoStack: [] });
  onProgress?.({ done: total, total, label: 'Done' });
  return { headline, allDone: !failed && !unchecked, groups: groups.filter(g => g.items.length), notes, pages, made, failed, unchecked, ms: Date.now() - t0 };
}

const LABEL: Record<PrepItem['status'], string> = { done: 'Done', same: 'Already so', checked: 'Checked', noted: 'Noted', failed: 'Not done', blocked: 'Blocked', ask: 'Needs your answer', unchecked: 'Not checked' };

const NO_CONTENT: VisualType[] = ['text', 'slicer', 'button', 'image', 'shape'];

/**
 * What became of each deliverable the brief lists. A bullet is checked when something the run made
 * covers it (the what-if page, a count of visual types it names, the question pages), and is
 * otherwise listed as not checked: nothing is left out of the summary because no step did it.
 */
function deliverableOutcomes(sections: BriefSection[], pages: BriefPage[], groups: BriefGroup[]): PrepItem[] {
  const rp = st().wb.reports.find(r => r.id === st().activeReportId) ?? st().wb.reports[0];
  const made = new Set(pages.map(p => p.name));
  const visuals = (rp?.pages ?? []).filter(p => made.has(p.name)).flatMap(p => p.visuals);
  const types = [...new Set(visuals.map(v => v.type).filter(t => !NO_CONTENT.includes(t)))];
  const doneText = (re: RegExp) => groups.flatMap(g => g.items).find(x => (x.status === 'done' || x.status === 'checked') && re.test(x.text));
  const out: PrepItem[] = [];
  for (const sec of sections) {
    for (const b of sec.bullets) {
      const said = `${sec.title}: "${b.length > 140 ? `${b.slice(0, 137)}...` : b}"`;
      const n = /\bat\s+least\s+(\d+)\s+(?:different\s+)?(?:visuali[sz]ation|visual|chart)\s+types?\b/i.exec(b);
      if (n) {
        const want = Number(n[1]);
        out.push(types.length >= want
          ? { status: 'checked', text: `${said}: the pages made use ${types.length} visual types (${types.join(', ')}).` }
          : { status: 'failed', text: `${said}: the pages made use only ${types.length} visual type${types.length === 1 ? '' : 's'} (${types.join(', ') || 'none'}), not ${want}.` });
        continue;
      }
      if (/what[\s-]*if|scenario/i.test(b)) {
        const w = doneText(/what-if calculator/i);
        out.push(w ? { status: 'checked', text: `${said}: covered by the What-If Calculator page, which states its assumptions.` } : { status: 'failed', text: `${said}: no what-if page was made.` });
        continue;
      }
      if (/recommendation|polic(?:y|ies)/i.test(b)) {
        const q = groups.find(g => g.title === 'Business questions')?.items.filter(x => x.status === 'done' && /\d+ recommendations?\b/.test(x.text) && !/\b0 recommendations\b/.test(x.text)) ?? [];
        out.push(q.length ? { status: 'checked', text: `${said}: ${plural(q.length, 'question page')} carry recommendations worked out from the data.` } : { status: 'unchecked', text: `${said}: no step wrote recommendations for this, so it was not checked.` });
        continue;
      }
      out.push({ status: 'unchecked', text: `${said}: no step of the run does or checks this, so it is listed here rather than counted as done.` });
    }
  }
  return out;
}
