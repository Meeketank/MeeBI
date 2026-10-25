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
import { splitBrief, type BriefParts, type BriefSection, type DerivedField } from '../engine/briefParts';
import { answerSpec } from '../engine/assistant/pageSpec';
import { analyze, type Analysis, type ResultTable } from '../engine/analyst';
import { whatIfParts, colRef, tableRef } from '../engine/quickMeasures';
import { daxFromEnglish } from '../engine/daxFromEnglish';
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
const squash = (s: string) => s.toLowerCase().replace(/[^a-z0-9]/g, '');

/** The columns a sentence names, in the order it names them. */
function columnsNamed(t: Table, text: string): { name: string; type: string; at: number }[] {
  const ds = datasetOf(t);
  if (!ds) return [];
  const flat = text.toLowerCase();
  const out: { name: string; type: string; at: number }[] = [];
  const taken: [number, number][] = [];
  const hs = ds.headers.map((h, i) => ({ h, i })).sort((a, b) => b.h.length - a.h.length);
  for (const { h, i } of hs) {
    const forms = [h.toLowerCase(), h.toLowerCase().replace(/([a-z])([A-Z])/g, '$1 $2'), h.replace(/([a-z])([A-Z])/g, '$1 $2').toLowerCase()];
    for (const f of forms) {
      if (f.length < 3) continue;
      const re = new RegExp(`(?<![a-z0-9])${f.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')}(?![a-z0-9])`, 'i');
      const m = re.exec(flat);
      if (m && !taken.some(([a, b]) => m.index < b && a < m.index + f.length)) {
        taken.push([m.index, m.index + f.length]);
        out.push({ name: h, type: ds.types[i], at: m.index });
        break;
      }
    }
  }
  return out.sort((a, b) => a.at - b.at);
}

function numbersOf(t: Table, col: string): number[] {
  const ds = datasetOf(t);
  const i = ds?.headers.indexOf(col) ?? -1;
  return i < 0 ? [] : (ds!.cols[i].filter(v => typeof v === 'number' && isFinite(v)) as number[]);
}
const quantile = (xs: number[], q: number) => { const s = [...xs].sort((a, b) => a - b); return s.length ? s[Math.min(s.length - 1, Math.max(0, Math.floor(q * (s.length - 1))))] : 0; };
/** A round number near x (5,000 rather than 4,873). */
function nice(x: number): number {
  if (!isFinite(x) || x === 0) return 0;
  const p = Math.pow(10, Math.floor(Math.log10(Math.abs(x))) - (Math.abs(x) >= 100 ? 1 : 0));
  return Math.round(x / p) * p;
}

// ── derived fields in words ─────────────────────────────────────────────

interface Derived { formula: string; how: string; numeric: boolean; measure?: { name: string; dax: string; format: string } }

/** A calculated column for a field the brief defines in words, or why it cannot be made. */
export function derivedFormula(t: Table, f: DerivedField): Derived | { error: string } {
  const text = f.text;
  const lower = text.toLowerCase();
  const named = columnsNamed(t, text).filter(c => squash(c.name) !== squash(f.name));
  const nums = named.filter(c => c.type === 'number');
  const dates = named.filter(c => c.type === 'date');
  const ref = (c: string) => `[@[${c}]]`;
  const T = tableRef(t.name);
  const avgMeasure = (name: string) => ({ name: `Avg ${name}`, dax: `AVERAGE ( ${colRef(t.name, name)} )`, format: '0.00' });
  void T;

  // "Dateofliving - Dateofjoining (leavers) / CurrentDate - Dateofjoining (current staff)": time between two dates
  if (dates.length >= 1 && (/[-−–]|minus|difference|between|until|since|to\s+(?:today|now)/i.test(text) || /tenure|age|duration|days|length/i.test(f.name))) {
    const end = dates.length >= 2 ? dates[0].name : undefined;
    const start = dates.length >= 2 ? dates[1].name : dates[0].name;
    const now = /current\s*date|today|now|active|current/i.test(text) || !end;
    const unit = /month/i.test(`${f.name} ${text}`) ? 'months' : /\bdays?\b/i.test(`${f.name} ${text}`) && !/year/i.test(`${f.name} ${text}`) ? 'days' : 'years';
    const endExpr = end ? (now ? `IF(ISBLANK(${ref(end)}),TODAY(),${ref(end)})` : ref(end)) : 'TODAY()';
    const span = `(${endExpr}-${ref(start)})`;
    // BLANK() rather than "" keeps the column a number column (Power BI refuses a column of mixed types)
    const formula = unit === 'days' ? `=IF(ISBLANK(${ref(start)}),BLANK(),${span})` : `=IF(ISBLANK(${ref(start)}),BLANK(),ROUND(${span}/${unit === 'months' ? '30.4375' : '365.25'},1))`;
    return { formula, numeric: true, how: `${unit} from ${start} to ${end ?? 'today'}${end && now ? ` (today when ${end} is blank, for people still here)` : ''}`, measure: { name: `Avg ${f.name}`, dax: `AVERAGE ( ${colRef(t.name, f.name)} )`, format: '0.0' } };
  }
  // "average of A + B + C + D"
  if (/\b(?:average|mean|avg)\b/.test(lower) && nums.length >= 2) {
    const cols = nums.map(c => c.name);
    // written as (A + B + C) / n: the same on every row in MeeBI and in Power BI's DAX
    return { formula: `=ROUND((${cols.map(ref).join('+')})/${cols.length},2)`, numeric: true, how: `the average of ${cols.join(', ')} on each row`, measure: avgMeasure(f.name) };
  }
  if (/\b(?:sum|total|add(?:ed)?|plus|combined)\b/.test(lower) && nums.length >= 2) {
    const cols = nums.map(c => c.name);
    return { formula: `=${cols.map(ref).join('+')}`, numeric: true, how: `${cols.join(' + ')} on each row`, measure: avgMeasure(f.name) };
  }
  // "categorize MonthlyIncome into slabs": bands at round numbers near the quartiles
  if (/\b(?:band|slab|bucket|bin|tier|categori[sz]e|group|bracket|range)s?\b/.test(`${lower} ${f.name.toLowerCase()}`) && nums.length >= 1) {
    const c = nums[0].name;
    const xs = numbersOf(t, c);
    if (!xs.length) return { error: `${c} has no numbers to band` };
    const cuts = [...new Set([0.25, 0.5, 0.75].map(q => nice(quantile(xs, q))))].filter(x => x > Math.min(...xs) && x < Math.max(...xs)).sort((a, b) => a - b);
    if (!cuts.length) return { error: `${c} has too few different values to band` };
    const label = (k: number) => (k === 0 ? `Up to ${fmtN(cuts[0])}` : k === cuts.length ? `Over ${fmtN(cuts[cuts.length - 1])}` : `${fmtN(cuts[k - 1] + (Number.isInteger(cuts[k - 1]) ? 1 : 0))} to ${fmtN(cuts[k])}`);
    let out = `"${label(cuts.length)}"`;
    for (let k = cuts.length - 1; k >= 0; k--) out = `IF(${ref(c)}<=${cuts[k]},"${label(k)}",${out})`;
    return { formula: `=IF(ISBLANK(${ref(c)}),"(Blank)",${out})`, numeric: false, how: `${c} in ${cuts.length + 1} bands: ${Array.from({ length: cuts.length + 1 }, (_, k) => label(k)).join(', ')} (cut at round numbers near the quartiles)` };
  }
  // "a flag based on combinations (e.g., Tenure < 2 years, OverTime = Yes, low JobSatisfaction)"
  if (/\b(?:flag|risk|combination|based\s+on|when|if)\b/.test(`${lower} ${f.name.toLowerCase()}`)) {
    const inner = /\(([^()]*)\)/.exec(text)?.[1] ?? text;
    const parts = inner.replace(/^\s*(?:e\.?\s*g\.?|for\s+example|such\s+as|i\.?\s*e\.?)[,:]?\s*/i, '').split(/\s*(?:,|;|\+|\band\b|\bor\b)\s*/i).map(x => x.trim()).filter(Boolean);
    const conds: { expr: string; said: string }[] = [];
    for (const p of parts) {
      const cmp = /^(.+?)\s*(<=|>=|<>|!=|<|>|=)\s*(.+)$/.exec(p);
      if (cmp) {
        const col = columnsNamed(t, cmp[1])[0];
        if (!col) continue;
        const raw = cmp[3].trim().replace(/^["']|["']$/g, '');
        const n = Number(raw.replace(/[,%]|\s*(?:years?|yrs?|months?|days?)\s*$/i, ''));
        const op = cmp[2] === '!=' ? '<>' : cmp[2];
        conds.push({ expr: `${ref(col.name)}${op}${isFinite(n) && col.type === 'number' ? n : `"${raw}"`}`, said: `${col.name} ${op} ${raw}` });
        continue;
      }
      const lvl = /^(low|lower|poor|short|few|little|high|higher|long|many|frequent)\s+(.+)$/i.exec(p);
      if (lvl) {
        const col = columnsNamed(t, lvl[2])[0];
        if (!col || col.type !== 'number') continue;
        const xs = numbersOf(t, col.name);
        if (!xs.length) continue;
        const lo = Math.min(...xs), hi = Math.max(...xs), distinct = new Set(xs).size;
        const low = /^(low|lower|poor|short|few|little)$/i.test(lvl[1]);
        // a 1 to 4 score: low is the bottom third of the scale; a measure with many values: the bottom quarter
        const cut = distinct <= 10 ? (low ? Math.floor(lo + (hi - lo) / 3) : Math.ceil(hi - (hi - lo) / 3)) : nice(quantile(xs, low ? 0.25 : 0.75));
        conds.push({ expr: `${ref(col.name)}${low ? '<=' : '>='}${cut}`, said: `${col.name} ${low ? '<=' : '>='} ${cut}` });
      }
    }
    if (!conds.length) return { error: `I could not read the conditions in "${inner}"; write them like "Tenure < 2, OverTime = Yes, JobSatisfaction <= 2"` };
    const count = conds.map(c => `IF(${c.expr},1,0)`).join('+');
    const high = conds.length >= 3 ? 2 : conds.length;
    const formula = conds.length === 1 ? `=IF(${conds[0].expr},"High risk","Low risk")` : `=IF(${count}>=${high},"High risk",IF(${count}>=1,"Medium risk","Low risk"))`;
    return { formula, numeric: false, how: conds.length === 1 ? `High risk when ${conds[0].said}` : `High risk when at least ${high} of ${conds.map(c => c.said).join(', ')} hold, Medium risk when one does, Low risk otherwise` };
  }
  // anything else: the plain-English DAX writer
  const draft = daxFromEnglish(st().model, `new column ${f.name} = ${text}`);
  if (draft?.kind === 'column' && draft.formula) return { formula: draft.formula.startsWith('=') ? draft.formula : `=${draft.formula}`, numeric: true, how: draft.explain };
  return { error: `I could not work out a formula from "${text}" with the columns of ${t.name}` };
}

function makeDerived(f: DerivedField): PrepItem {
  const t = mainTable();
  if (!t) return { status: 'failed', text: `${f.name}: there is no table to add it to.` };
  if (t.big) return { status: 'failed', text: `${f.name}: ${t.name} is a big table held in DuckDB; add the column from the Data view.` };
  const d = derivedFormula(t, f);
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
function questionPage(sec: BriefSection, k: number, rep: Report): { item: PrepItem; page?: string } {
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
  return { item: { status: 'done', text: `Answered "${sec.title}" on the page ${name}: ${found.map(a => a.headline).join(' ')} ${plural(visuals.length - 1, 'chart')}, ${plural(actions.length, 'recommendation')}.` }, page: name };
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
      }
    } catch (e) { items.push({ status: 'failed', text: `The dashboard: ${(e as Error).message}` }); }
    for (const [k, sec] of parts.questions.entries()) {
      await tick(`Answering ${sec.title}`);
      try { const r = questionPage(sec, k, rep()); items.push(r.item); if (r.page) pagesMade.push(r.page); } catch (e) { items.push({ status: 'failed', text: `${sec.title}: ${(e as Error).message}` }); }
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
  if (pages.length) {
    groups.push({ title: 'Check of the pages', items: pages.map(p => (p.empty.length
      ? { status: 'failed' as const, text: `${p.name}: ${p.withValues} of ${plural(p.visuals, 'visual')} show values; empty: ${p.empty.join(', ')}.` }
      : { status: 'checked' as const, text: `${p.name}: all ${plural(p.visuals, 'visual')} show values.` })) });
  }
  // the first page of the report keeps the record of every step, as the brief asks
  const all = groups.flatMap(g => g.items);
  const failed = all.filter(x => x.status === 'failed').length;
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
  const headline = failed
    ? `Done, except ${plural(failed, 'step')}: ${plural(changes, 'change')} made${what ? ` (${what})` : ''}. The steps not done say why below.`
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
  return { headline, allDone: !failed, groups: groups.filter(g => g.items.length), notes, pages, made, failed, ms: Date.now() - t0 };
}

const LABEL: Record<PrepItem['status'], string> = { done: 'Done', same: 'Already so', checked: 'Checked', noted: 'Noted', failed: 'Not done' };
