// Making what Ask answered: the measures (DAX), the calculated columns (bands) and the visuals,
// added to the report so they follow slicers and filters like anything built by hand. Measures
// that already exist under the same name are reused, so asking twice never makes duplicates.

import { useStore } from './store';
import { packLayout } from '../engine/recommend';
import { newId } from '../engine/address';
import type { Build, BuildVisual } from '../engine/assistant/measureAsk';
import type { FieldRef, Visual, VisualFilter } from '../engine/types';

export interface BuildResult { measures: number; columns: number; visuals: Visual[]; pageId?: string; problems: string[] }

/** Make the measures and columns of a build; returns the id of each measure by its name. */
export function makeMeasures(build: Build): { ids: Map<string, string>; made: number; columns: number; problems: string[] } {
  const s = useStore.getState();
  const problems: string[] = [];
  const t = s.wb.tables.find(x => x.id === build.tableId);
  const ids = new Map<string, string>();
  let columns = 0, made = 0;
  if (!t) return { ids, made, columns, problems: ['The table this answer was worked out on is no longer there.'] };
  for (const col of build.columns) {
    const headers = useStore.getState().model.dataset(t.id)?.headers ?? [];
    if (headers.some(h => h.toLowerCase() === col.name.toLowerCase())) continue;
    const err = useStore.getState().addCalculatedColumn(t.id, col.name, col.formula);
    if (err) problems.push(`${col.name}: ${err}`); else columns++;
  }
  for (const m of build.measures) {
    const have = useStore.getState().wb.measures.find(x => x.name.toLowerCase() === m.name.toLowerCase());
    if (have) { ids.set(m.name, have.id); continue; }
    const made1 = useStore.getState().addMeasure({ name: m.name, tableId: t.id, formula: m.formula, format: m.format, folder: m.folder, description: 'Made by Ask' });
    ids.set(m.name, made1.id);
    made++;
  }
  return { ids, made, columns, problems };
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

/** Make everything in a build and put its visuals on the report: on a new page when there are several or one is asked for. */
export function applyBuild(build: Build, opts: { pageName?: string; newPage?: boolean; only?: number } = {}): BuildResult {
  const { ids, made, columns, problems } = makeMeasures(build);
  const s = useStore.getState();
  const chosen = opts.only !== undefined ? build.visuals.slice(opts.only, opts.only + 1) : build.visuals;
  const visuals = chosen.map(v => resolveVisual(v, ids));
  if (!s.wb.reports.length) s.addReport();
  let rep = useStore.getState().wb.reports.find(r => r.id === useStore.getState().activeReportId) ?? useStore.getState().wb.reports[0];
  // a second build of the same brief gets "Dashboard 2", not a second page of the same name
  const asked = opts.pageName ?? build.page;
  const taken = (n: string) => rep.pages.some(p => p.name.toLowerCase() === n.toLowerCase() && (rep.pages.length > 1 || p.visuals.length));
  let pageName = asked;
  for (let k = 2; pageName && taken(pageName); k++) pageName = `${asked} ${k}`;
  const added: Visual[] = [];
  let pageId: string | undefined;
  const fresh = (opts.newPage ?? !!pageName) || visuals.length > 2;
  if (fresh) {
    const laid = visuals.some(v => v.layout) ? visuals.map(v => ({ ...v, id: newId('vz'), layout: v.layout ?? { x: 0, y: 0, w: 6, h: 7 } }) as Visual) : packLayout(visuals.map(v => ({ ...v, id: newId('vz'), layout: { x: 0, y: 0, w: 6, h: 7 } }) as Visual));
    const page = rep.pages.length === 1 && !rep.pages[0].visuals.length
      ? { ...rep.pages[0], name: pageName ?? rep.pages[0].name, visuals: laid }
      : { id: newId('pg'), name: pageName ?? `Page ${rep.pages.length + 1}`, visuals: laid, filters: [] };
    useStore.getState().updateReport(rep.id, r => ({ ...r, pages: r.pages.some(p => p.id === page.id) ? r.pages.map(p => (p.id === page.id ? page : p)) : [...r.pages, page] }), 'Ask: build page');
    useStore.setState({ view: 'report', activeReportId: rep.id, activePageId: page.id, selectedVisualId: undefined, crossFilter: undefined });
    added.push(...laid);
    pageId = page.id;
  } else {
    rep = useStore.getState().wb.reports.find(r => r.id === rep.id)!;
    useStore.setState({ view: 'report', activeReportId: rep.id, activePageId: useStore.getState().activePageId && rep.pages.some(p => p.id === useStore.getState().activePageId) ? useStore.getState().activePageId : rep.pages[0].id });
    for (const v of visuals) { const x = useStore.getState().addVisual(v); if (x) added.push(x); }
    pageId = useStore.getState().activePageId;
  }
  // further pages of the build (a second report page, a drill-through or tooltip page)
  for (const bp of opts.only === undefined ? build.pages ?? [] : []) {
    const vs = bp.visuals.map(v => resolveVisual(v, ids));
    const laid = vs.some(v => v.layout) ? vs.map(v => ({ ...v, id: newId('vz'), layout: v.layout ?? { x: 0, y: 0, w: 6, h: 7 } }) as Visual) : packLayout(vs.map(v => ({ ...v, id: newId('vz'), layout: { x: 0, y: 0, w: 6, h: 7 } }) as Visual));
    const page = { id: newId('pg'), name: bp.name, visuals: laid, filters: [], ...(bp.drillThrough ? { drillThrough: bp.drillThrough } : {}), ...(bp.tooltip ? { tooltip: true } : {}) };
    useStore.getState().updateReport(rep.id, r => ({ ...r, pages: [...r.pages, page] }), 'Ask: build page');
    added.push(...laid);
  }
  return { measures: made, columns, visuals: added, pageId, problems };
}
