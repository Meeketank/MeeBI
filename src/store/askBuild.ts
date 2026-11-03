// Making what Ask answered: the measures (DAX), the calculated columns (bands) and the visuals,
// added to the report so they follow slicers and filters like anything built by hand.
//
// Nothing is reported as made until it has been checked against the model:
//   - calculated columns first, each read back from the table (and taken out again if every row fails);
//   - measures in the order of what they use, so [Gross Margin %] is made after [Gross Profit] and
//     [Total Revenue]; a measure whose prerequisite failed, that names something the model does not
//     have, or that is part of a loop of definitions is not made at all (blocked);
//   - each measure is worked out once by the engine; one that gives an error is taken out again, so a
//     failed step never leaves a broken object behind and never undoes the steps that worked;
//   - a measure already there with the same formula is reused, one made by Ask earlier is updated, and
//     one the person wrote with another formula is kept as it is (Ask's version gets a name of its own);
//   - each visual's fields are checked to exist and its numbers are queried: an error takes it out
//     again, a blank result is kept and said to be blank (no rows match), never filled in;
//   - the same visual already on the page is not added a second time.
// Every object gets an entry in `items` with its true outcome.

import { useStore } from './store';
import { packLayout } from '../engine/recommend';
import { newId } from '../engine/address';
import { isError, CellError, type Value, type FieldRef, type Visual, type VisualFilter, type Workbook } from '../engine/types';
import { formatValue } from '../engine/format';
import { runQuery } from '../engine/query';
import { orderByDependencies, daxRefs, daxShapeProblems } from '../engine/daxRefs';
import type { Build, BuildVisual, BuildMeasure } from '../engine/assistant/measureAsk';

export type ExecStatus = 'verified' | 'existing' | 'updated' | 'failed' | 'blocked' | 'skipped';
export interface ExecItem { kind: 'measure' | 'column' | 'visual' | 'page' | 'rename' | 'edit'; name: string; status: ExecStatus; detail: string }
export interface BuildResult { measures: number; columns: number; visuals: Visual[]; pageId?: string; problems: string[]; items: ExecItem[] }

const st = () => useStore.getState();
const MADE_BY_ASK = 'Made by Ask';
const sameFormula = (a: string, b: string) => a.replace(/^\s*=/, '').replace(/\s+/g, '').toLowerCase() === b.replace(/^\s*=/, '').replace(/\s+/g, '').toLowerCase();

/** A point to come back to: the workbook as it was and the undo history up to it. */
interface Checkpoint { wb: Workbook; undo: number }
const checkpoint = (): Checkpoint => ({ wb: st().wb, undo: st().undoStack.length });
/** Put the workbook back as it was at the checkpoint (only the step since then is lost). */
function rollback(cp: Checkpoint) {
  const s = st();
  if (s.wb === cp.wb) return;
  s.engine.update(cp.wb);
  s.model.setWorkbook(cp.wb);
  useStore.setState({ wb: cp.wb, gen: s.engine.generation, undoStack: s.undoStack.slice(0, cp.undo) });
}

/** Make the measures and columns of a build; returns the id of each measure by its name, and what happened to each. */
export function makeMeasures(build: Build): { ids: Map<string, string>; made: number; columns: number; problems: string[]; items: ExecItem[]; renamed: Map<string, string> } {
  const items: ExecItem[] = [];
  const ids = new Map<string, string>();
  const renamed = new Map<string, string>();
  let columns = 0, made = 0;
  const t = st().wb.tables.find(x => x.id === build.tableId);
  if (!t) {
    const why = 'the table this answer was worked out on is no longer there';
    return { ids, made, columns, renamed, problems: [`The table this answer was worked out on is no longer there.`], items: [...build.columns.map(c => ({ kind: 'column' as const, name: c.name, status: 'blocked' as const, detail: why })), ...build.measures.map(m => ({ kind: 'measure' as const, name: m.name, status: 'blocked' as const, detail: why }))] };
  }

  // ── calculated columns ──
  for (const col of build.columns) {
    const headers = st().model.dataset(t.id)?.headers ?? [];
    const have = headers.find(h => h.toLowerCase() === col.name.toLowerCase());
    if (have) {
      const recipe = (st().wb.recipes?.[t.id] ?? []).find(r => r.kind === 'calc' && r.name.toLowerCase() === col.name.toLowerCase());
      items.push({ kind: 'column', name: col.name, status: 'existing', detail: recipe && recipe.kind === 'calc' && !sameFormula(recipe.formula, col.formula) ? `${t.name} already has a calculated column ${have} with another formula; it was kept as it is` : `${t.name} already has ${have}; used as it is` });
      continue;
    }
    const cp = checkpoint();
    const err = st().addCalculatedColumn(t.id, col.name, col.formula);
    if (err) { rollback(cp); items.push({ kind: 'column', name: col.name, status: 'failed', detail: err }); continue; }
    const ds = st().model.dataset(t.id);
    const i = ds?.headers.findIndex(h => h.toLowerCase() === col.name.toLowerCase()) ?? -1;
    if (!ds || i < 0) { rollback(cp); items.push({ kind: 'column', name: col.name, status: 'failed', detail: 'the column did not appear in the table after it was added' }); continue; }
    const vals = ds.cols[i];
    const errs = vals.filter(v => isError(v)).length;
    if (vals.length && errs === vals.length) {
      const e = vals[0] as { code: string; detail?: string };
      rollback(cp);
      items.push({ kind: 'column', name: col.name, status: 'failed', detail: `every row gave ${e.code}${e.detail ? ` (${e.detail})` : ''}, so it was taken out again` });
      continue;
    }
    columns++;
    const distinct = new Set(vals.filter(v => !isError(v) && v !== null && v !== '').map(String));
    items.push({ kind: 'column', name: col.name, status: 'verified', detail: `on ${t.name}: ${distinct.size} distinct value${distinct.size === 1 ? '' : 's'}${errs ? `; ${errs} row${errs === 1 ? '' : 's'} give an error` : ''}` });
  }

  // ── measures, prerequisites first ──
  const existing = st().wb.measures;
  // a measure the person wrote, under the same name with another formula: kept, and Ask's gets a name of its own
  const nameFor = (m: BuildMeasure) => {
    const have = existing.find(x => x.name.toLowerCase() === m.name.toLowerCase());
    if (!have || sameFormula(have.formula, m.formula) || have.description === MADE_BY_ASK) return m.name;
    let k = 2;
    while (existing.some(x => x.name.toLowerCase() === `${m.name} ${k}`.toLowerCase())) k++;
    return `${m.name} ${k}`;
  };
  for (const m of build.measures) { const n = nameFor(m); if (n !== m.name) renamed.set(m.name, n); }
  const reword = (f: string) => { let out = f; for (const [a, b] of renamed) out = out.replace(new RegExp(`\\[${a.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')}\\]`, 'gi'), `[${b}]`); return out; };
  const defs = build.measures.map(m => ({ ...m, name: renamed.get(m.name) ?? m.name, formula: reword(m.formula), asked: m.name }));
  const headers = st().model.dataset(t.id)?.headers ?? [];
  const deps = orderByDependencies(defs.map(d => ({ name: d.name, formula: d.formula })), existing.map(x => x.name), headers);
  const inCycle = new Map<string, string[]>();
  for (const c of deps.cycles) for (const n of c) inCycle.set(n, c);
  const outcome = new Map<string, ExecStatus>();
  for (const name of deps.order) {
    const d = defs.find(x => x.name === name)!;
    const say = (status: ExecStatus, detail: string) => { outcome.set(name, status); items.push({ kind: 'measure', name, status, detail }); };
    const loop = inCycle.get(name);
    if (loop) { say('blocked', `its definition goes round in a loop (${[...loop, loop[0]].map(x => `[${x}]`).join(' uses ')}), so it was not made`); continue; }
    const gone = deps.missing.get(name);
    if (gone?.length) { say('blocked', `it uses ${gone.map(g => `[${g}]`).join(', ')}, which ${gone.length === 1 ? 'is' : 'are'} not a measure or column in the model`); continue; }
    const badPre = (deps.uses.get(name) ?? []).filter(u => outcome.get(u) === 'failed' || outcome.get(u) === 'blocked');
    if (badPre.length) { say('blocked', `it needs ${badPre.map(u => `[${u}]`).join(' and ')}, which could not be made`); continue; }
    const shape = daxShapeProblems(d.formula);
    if (shape.length) { say('failed', `the formula is not complete: ${shape.join('; ')}`); continue; }
    const refs = daxRefs(d.formula);
    const tableGone = refs.tables.filter(n => !st().wb.tables.some(x => x.name.toLowerCase() === n.toLowerCase()));
    const colGone = refs.columns.filter(c => { const tb = st().wb.tables.find(x => x.name.toLowerCase() === c.table.toLowerCase()); return tb && !(st().model.dataset(tb.id)?.headers ?? []).some(h => h.toLowerCase() === c.column.toLowerCase()); });
    if (tableGone.length || colGone.length) { say('failed', `it names ${[...tableGone.map(x => `the table ${x}`), ...colGone.map(c => `${c.table}[${c.column}]`)].join(' and ')}, which the model does not have`); continue; }
    const have = st().wb.measures.find(x => x.name.toLowerCase() === name.toLowerCase());
    if (have && sameFormula(have.formula, d.formula)) {
      ids.set(d.asked, have.id);
      const v = st().model.evalMeasure(have, []);
      say(isError(v) ? 'failed' : 'existing', isError(v) ? `already in the model but gives ${v.code}${v.detail ? `: ${v.detail}` : ''}` : `already in the model with the same formula; it gives ${formatValue(v, have.format).text || '(blank)'}`);
      continue;
    }
    const cp = checkpoint();
    let id: string;
    if (have) { st().updateMeasure(have.id, { formula: d.formula, format: d.format ?? have.format, folder: d.folder ?? have.folder }); id = have.id; }
    else id = st().addMeasure({ name, tableId: t.id, formula: d.formula, format: d.format, folder: d.folder, description: MADE_BY_ASK }).id;
    const now = st().wb.measures.find(x => x.id === id);
    if (!now || !sameFormula(now.formula, d.formula)) { rollback(cp); say('failed', 'the model did not keep the formula'); continue; }
    let v: Value;
    try { v = st().model.evalMeasure(now, []); } catch (e) { v = new CellError('#VALUE!', (e as Error).message); }
    if (isError(v)) {
      rollback(cp);
      say('failed', `the engine could not work it out (${v.code}${v.detail ? `: ${v.detail}` : ''}), so it was ${have ? 'put back as it was' : 'taken out again'}`);
      continue;
    }
    ids.set(d.asked, id);
    if (!have) made++;
    const shown = formatValue(v, now.format).text;
    say(have ? 'updated' : 'verified', `${have ? 'updated (it was made by Ask before)' : `made on ${t.name}`}${renamed.has(d.asked) ? `, named ${name} because your own ${d.asked} has another formula and was kept` : ''}; over all the data it gives ${shown || '(blank: no rows to work it out on)'}`);
  }
  const problems = items.filter(i => i.status === 'failed' || i.status === 'blocked').map(i => `${i.name}: ${i.detail}.`);
  return { ids, made, columns, problems, items, renamed };
}

/** A visual with its "@Measure name" placeholders swapped for the measures' ids. */
export function resolveVisual(v: BuildVisual, ids: Map<string, string>): Omit<Visual, 'id' | 'layout'> & { layout?: Visual['layout'] } {
  const fix = (f: FieldRef): FieldRef => (f.measure?.startsWith('@') ? { ...f, measure: ids.get(f.measure.slice(1)) ?? f.measure, label: undefined } : f);
  const fixFilter = (x: VisualFilter): VisualFilter => ({ ...x, field: fix(x.field), ...(x.topN ? { topN: { ...x.topN, by: fix(x.topN.by) } } : {}) });
  return {
    ...v, category: v.category.map(fix), values: v.values.map(fix), filters: v.filters.map(fixFilter),
    ...(v.series ? { series: fix(v.series) } : {}), ...(v.secondary ? { secondary: v.secondary.map(fix) } : {}),
    ...(v.size ? { size: fix(v.size) } : {}), ...(v.tooltips ? { tooltips: v.tooltips.map(fix) } : {}),
  };
}

const visualName = (v: Omit<Visual, 'id' | 'layout'>) => v.title || `${v.type}${v.category[0]?.column ? ` by ${v.category[0].column}` : ''}`;

/** Fields of a visual that are not in the model (a column gone, a measure that was not made). */
export function missingFields(v: Omit<Visual, 'id' | 'layout'>): string[] {
  const s = st();
  const out: string[] = [];
  const check = (f?: FieldRef) => {
    if (!f) return;
    if (f.measure) { if (!s.wb.measures.some(m => m.id === f.measure)) out.push(f.measure.startsWith('@') ? `the measure ${f.measure.slice(1)}` : 'a measure that is no longer there'); return; }
    if (f.table && f.column) {
      const t = s.wb.tables.find(x => x.id === f.table);
      if (!t) { out.push(`the table of ${f.column}`); return; }
      if (!(s.model.dataset(t.id)?.headers ?? []).some(h => h.toLowerCase() === f.column!.toLowerCase())) out.push(`${t.name}[${f.column}]`);
    }
  };
  [...v.category, ...v.values, ...(v.secondary ?? []), v.series, v.size, ...(v.tooltips ?? [])].forEach(check);
  v.filters.forEach(f => check(f.field));
  return [...new Set(out)];
}

/** Query a visual's numbers: an error, blank (no rows match), or how many rows it shows. */
export function checkVisualData(v: Omit<Visual, 'id' | 'layout'>): { error?: string; blank: boolean; rows: number } {
  // pictures, text, buttons and slicers have no numbers to check
  if (!v.values.length && !v.category.length) return { blank: false, rows: 0 };
  if (/^(text|image|shape|button|slicer|narrative|decomposition|keyInfluencers|qna|goals)$/.test(v.type)) return { blank: false, rows: 0 };
  try {
    const values = [...v.values, ...(v.secondary ?? [])];
    const res = runQuery(st().model, { category: v.category.filter(c => c.table && c.column), series: v.series, values, filters: v.filters, maxGroups: 200 });
    if (res.error) return { error: res.error, blank: true, rows: 0 };
    const cellErr = res.rows.flatMap(r => r.values).find(x => isError(x)) ?? res.totals.find(x => isError(x));
    if (cellErr && isError(cellErr) && res.rows.every(r => r.values.every(x => isError(x) || x === null))) return { error: `${cellErr.code}${cellErr.detail ? `: ${cellErr.detail}` : ''}`, blank: true, rows: 0 };
    const hasValue = res.rows.some(r => r.values.some(x => x !== null && x !== '' && !isError(x))) || res.totals.some(x => x !== null && x !== '' && !isError(x));
    return { blank: !hasValue, rows: res.rows.length };
  } catch (e) { return { error: (e as Error).message, blank: true, rows: 0 }; }
}

const fieldKey = (f?: FieldRef) => (f ? `${f.table ?? ''}|${f.column ?? ''}|${f.measure ?? ''}|${f.agg ?? ''}|${f.dateLevel ?? ''}` : '');
/** Two visuals that show the same thing the same way. */
export const sameVisual = (a: Omit<Visual, 'id' | 'layout'>, b: Omit<Visual, 'id' | 'layout'>) =>
  a.type === b.type && a.category.map(fieldKey).join() === b.category.map(fieldKey).join() && a.values.map(fieldKey).join() === b.values.map(fieldKey).join()
  && (a.secondary ?? []).map(fieldKey).join() === (b.secondary ?? []).map(fieldKey).join() && fieldKey(a.series) === fieldKey(b.series)
  && JSON.stringify(a.filters.map(f => ({ ...f, field: fieldKey(f.field) }))) === JSON.stringify(b.filters.map(f => ({ ...f, field: fieldKey(f.field) })));

/** Check each visual before it is placed: fields there, numbers that work. Returns the ones to place and an entry for each. */
function vetVisuals(vs: (Omit<Visual, 'id' | 'layout'> & { layout?: Visual['layout'] })[], items: ExecItem[]) {
  const keep: typeof vs = [];
  for (const v of vs) {
    const gone = missingFields(v);
    const name = visualName(v);
    if (gone.length) { items.push({ kind: 'visual', name, status: 'blocked', detail: `not added: it needs ${gone.join(' and ')}, which ${gone.length === 1 ? 'is' : 'are'} not in the model` }); continue; }
    const q = checkVisualData(v);
    if (q.error) { items.push({ kind: 'visual', name, status: 'failed', detail: `not added: its numbers give an error (${q.error})` }); continue; }
    keep.push(v);
    items.push({ kind: 'visual', name, status: 'verified', detail: q.blank ? 'added; it is blank because no rows match its fields and filters (nothing was filled in)' : `added; its query returns ${q.rows || 1} row${q.rows === 1 ? '' : 's'}` });
  }
  return keep;
}

/** Make everything in a build and put its visuals on the report: on a new page when there are several or one is asked for. */
export function applyBuild(build: Build, opts: { pageName?: string; newPage?: boolean; only?: number } = {}): BuildResult {
  const { ids, made, columns, items } = makeMeasures(build);
  const s = st();
  const chosen = opts.only !== undefined ? build.visuals.slice(opts.only, opts.only + 1) : build.visuals;
  const visuals = vetVisuals(chosen.map(v => resolveVisual(v, ids)), items);
  if (!s.wb.reports.length) s.addReport();
  let rep = st().wb.reports.find(r => r.id === st().activeReportId) ?? st().wb.reports[0];
  // a second build of the same brief gets "Dashboard 2", not a second page of the same name
  const asked = opts.pageName ?? build.page;
  const taken = (n: string) => rep.pages.some(p => p.name.toLowerCase() === n.toLowerCase() && (rep.pages.length > 1 || p.visuals.length));
  let pageName = asked;
  for (let k = 2; pageName && taken(pageName); k++) pageName = `${asked} ${k}`;
  const added: Visual[] = [];
  let pageId: string | undefined;
  const fresh = (opts.newPage ?? !!pageName) || chosen.length > 2;
  if (fresh && visuals.length) {
    const laid = visuals.some(v => v.layout) ? visuals.map(v => ({ ...v, id: newId('vz'), layout: v.layout ?? { x: 0, y: 0, w: 6, h: 7 } }) as Visual) : packLayout(visuals.map(v => ({ ...v, id: newId('vz'), layout: { x: 0, y: 0, w: 6, h: 7 } }) as Visual));
    const page = rep.pages.length === 1 && !rep.pages[0].visuals.length
      ? { ...rep.pages[0], name: pageName ?? rep.pages[0].name, visuals: laid }
      : { id: newId('pg'), name: pageName ?? `Page ${rep.pages.length + 1}`, visuals: laid, filters: [] };
    st().updateReport(rep.id, r => ({ ...r, pages: r.pages.some(p => p.id === page.id) ? r.pages.map(p => (p.id === page.id ? page : p)) : [...r.pages, page] }), 'Ask: build page');
    useStore.setState({ view: 'report', activeReportId: rep.id, activePageId: page.id, selectedVisualId: undefined, crossFilter: undefined });
    added.push(...laid);
    pageId = page.id;
    items.push({ kind: 'page', name: page.name, status: 'verified', detail: `holds ${laid.length} visual${laid.length === 1 ? '' : 's'}` });
  } else if (visuals.length) {
    rep = st().wb.reports.find(r => r.id === rep.id)!;
    useStore.setState({ view: 'report', activeReportId: rep.id, activePageId: st().activePageId && rep.pages.some(p => p.id === st().activePageId) ? st().activePageId : rep.pages[0].id });
    for (const v of visuals) {
      // asked again: the same visual already on the page is not added twice
      const page = st().wb.reports.find(r => r.id === rep.id)?.pages.find(p => p.id === st().activePageId);
      const twin = page?.visuals.find(x => sameVisual(x, v));
      if (twin) {
        const it = [...items].reverse().find(i => i.kind === 'visual' && i.name === visualName(v));
        if (it) { it.status = 'existing'; it.detail = 'already on this page, so it was not added again'; }
        continue;
      }
      const x = st().addVisual(v);
      if (x) added.push(x);
    }
    pageId = st().activePageId;
  }
  // further pages of the build (a second report page, a drill-through or tooltip page)
  for (const bp of opts.only === undefined ? build.pages ?? [] : []) {
    const vs = vetVisuals(bp.visuals.map(v => resolveVisual(v, ids)), items);
    if (!vs.length) { items.push({ kind: 'page', name: bp.name, status: 'skipped', detail: 'not made: none of its visuals could be built' }); continue; }
    const laid = vs.some(v => v.layout) ? vs.map(v => ({ ...v, id: newId('vz'), layout: v.layout ?? { x: 0, y: 0, w: 6, h: 7 } }) as Visual) : packLayout(vs.map(v => ({ ...v, id: newId('vz'), layout: { x: 0, y: 0, w: 6, h: 7 } }) as Visual));
    const page = { id: newId('pg'), name: bp.name, visuals: laid, filters: [], ...(bp.drillThrough ? { drillThrough: bp.drillThrough } : {}), ...(bp.tooltip ? { tooltip: true } : {}) };
    st().updateReport(rep.id, r => ({ ...r, pages: [...r.pages, page] }), 'Ask: build page');
    added.push(...laid);
    items.push({ kind: 'page', name: bp.name, status: 'verified', detail: `holds ${laid.length} visual${laid.length === 1 ? '' : 's'}` });
  }
  const problems = items.filter(i => i.status === 'failed' || i.status === 'blocked').map(i => `${i.name}: ${i.detail}.`);
  return { measures: made, columns, visuals: added, pageId, problems, items };
}

/** One line per outcome group, for the answer: what was made and checked, what was there, what failed or waits. */
export function summariseItems(items: ExecItem[]): string[] {
  const groups: [ExecStatus, string][] = [['verified', 'Made and checked'], ['updated', 'Updated and checked'], ['existing', 'Already there'], ['failed', 'Tried but failed'], ['blocked', 'Not made (waiting on something else)'], ['skipped', 'Skipped']];
  const out: string[] = [];
  for (const [status, label] of groups) {
    const xs = items.filter(i => i.status === status);
    if (xs.length) out.push(`${label}: ${xs.map(i => `${i.kind} ${i.name} (${i.detail})`).join('; ')}.`);
  }
  return out;
}

/** Do a rename Ask was asked for, then read the model again to check it took. */
export function applyRename(r: { kind: 'table' | 'column' | 'measure'; tableId: string; from: string; to: string }): ExecItem {
  const s = st();
  const name = `${r.from} to ${r.to}`;
  if (r.kind === 'table') {
    const t = s.wb.tables.find(x => x.id === r.tableId);
    if (!t) return { kind: 'rename', name, status: 'failed', detail: 'the table is no longer there' };
    if (s.wb.tables.some(x => x.id !== t.id && x.name.toLowerCase() === r.to.toLowerCase())) return { kind: 'rename', name, status: 'failed', detail: `another table is already called ${r.to}` };
    s.renameTable(t.id, r.to);
    const now = st().wb.tables.find(x => x.id === t.id)?.name;
    if (now !== r.to) return { kind: 'rename', name, status: now && now !== t.name ? 'updated' : 'failed', detail: now && now !== t.name ? `the table is now called ${now} (${r.to} is not a name a table can have as written)` : 'the table kept its old name' };
    const broken = st().wb.measures.filter(m => new RegExp(`(^|[^\\w'])'?${t.name.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')}'?\\s*\\[`, 'i').test(m.formula));
    return { kind: 'rename', name, status: broken.length ? 'failed' : 'verified', detail: broken.length ? `renamed, but ${broken.map(m => m.name).join(', ')} still name ${t.name}` : `checked: the table is now ${r.to}; measures that named it were updated` };
  }
  if (r.kind === 'column') {
    s.renameTableColumn(r.tableId, r.from, r.to);
    const hs = st().model.dataset(r.tableId)?.headers ?? [];
    const ok = hs.some(h => h === r.to) && !hs.some(h => h.toLowerCase() === r.from.toLowerCase());
    return { kind: 'rename', name, status: ok ? 'verified' : 'failed', detail: ok ? `checked: the column is now ${r.to}` : 'the column kept its old name' };
  }
  const m = s.wb.measures.find(x => x.name === r.from);
  if (!m) return { kind: 'rename', name, status: 'failed', detail: 'the measure is no longer there' };
  if (s.wb.measures.some(x => x.id !== m.id && x.name.toLowerCase() === r.to.toLowerCase())) return { kind: 'rename', name, status: 'failed', detail: `another measure is already called ${r.to}` };
  const re = new RegExp(`\\[${r.from.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')}\\]`, 'gi');
  s.commit('Rename measure', wb => ({ ...wb, measures: wb.measures.map(x => (x.id === m.id ? { ...x, name: r.to } : { ...x, formula: x.formula.replace(re, `[${r.to}]`) })) }));
  const ok = st().wb.measures.some(x => x.id === m.id && x.name === r.to);
  return { kind: 'rename', name, status: ok ? 'verified' : 'failed', detail: ok ? `checked: the measure is now ${r.to}; measures that used it were updated` : 'the measure kept its old name' };
}
