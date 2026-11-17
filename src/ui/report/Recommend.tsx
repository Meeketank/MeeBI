import { keepUseful } from '../../engine/visualCheck';
import { useEffect, useMemo, useRef, useState } from 'react';
import { Sparkles, Check, LayoutDashboard, Wand2 } from 'lucide-react';
import { useStore } from '../../store/store';
import { Modal, Btn, EmptyState, TextInput, cx } from '../common';
import { recommendDashboards, analyzeModel, planFromDescription, packLayout, NEW_MEASURE, type DashboardPlan } from '../../engine/recommend';
import { ReportMemory, dedupePage } from '../../engine/reportDedupe';
import { answer } from '../../engine/nlq';
import type { Visual, FieldRef, Measure, ReportPage } from '../../engine/types';
import { newId } from '../../engine/address';
import { VisualBody } from './VisualBody';
import { showMe, type Suggestion } from '../../engine/showMe';
import { profileWorkbook, type ColumnProfile } from '../../engine/understand';
import { VISUAL_LABEL } from './visualData';
import { ensureReport } from './quick';
import { useBigTotals } from './bigVisual';
import { bigTotalsVersion } from '../../engine/bigStats';

const BASE_W = 1000, ROW = 34, GAP = 8;

/** A scaled-down, non-interactive rendering of a dashboard page with real data. */
export function MiniDashboard({ visuals, height = 220 }: { visuals: Visual[]; height?: number }) {
  const ref = useRef<HTMLDivElement>(null);
  const [w, setW] = useState(360);
  useEffect(() => {
    const el = ref.current; if (!el) return;
    const ro = new ResizeObserver(() => setW(el.clientWidth));
    ro.observe(el); setW(el.clientWidth);
    return () => ro.disconnect();
  }, []);
  const rows = Math.max(...visuals.map(v => v.layout.y + v.layout.h), 1);
  const fullH = rows * ROW + GAP;
  const scale = Math.min(w / BASE_W, height / fullH);
  const col = (BASE_W - GAP) / 12;
  const pending = (f?: FieldRef) => !!f?.measure?.startsWith(NEW_MEASURE);
  return (
    <div ref={ref} className="relative w-full overflow-hidden rounded-lg bg-slate-100" style={{ height }} aria-hidden>
      <div className="pointer-events-none absolute left-0 top-0 origin-top-left" style={{ width: BASE_W, height: fullH, transform: `scale(${scale})`, left: Math.max(0, (w - BASE_W * scale) / 2) }}>
        {visuals.map(v => (
          <div key={v.id} className="absolute flex flex-col overflow-hidden rounded-md border border-slate-200 bg-white"
            style={{ left: GAP + v.layout.x * col, top: GAP + v.layout.y * ROW, width: v.layout.w * col - GAP, height: v.layout.h * ROW - GAP }}>
            {v.type !== 'card' && <div className="truncate px-2 pt-1 text-[12px] font-semibold text-slate-700">{v.title}</div>}
            <div className="min-h-0 flex-1">
              {v.values.some(pending) || v.secondary?.some(pending)
                ? <div className="flex h-full flex-col items-center justify-center gap-1 p-2"><div className="anim-shimmer h-3 w-2/3 rounded" /><div className="text-[10px] text-slate-400">{v.title}</div></div>
                : <VisualBody visual={v} filters={v.type === 'slicer' ? [] : v.filters.filter(f => f.values?.length || f.op)} onCross={() => undefined} />}
            </div>
          </div>
        ))}
      </div>
    </div>
  );
}

/** Adds a recommended dashboard as a new report page (creating the measures it needs). */
export function applyPlan(plan: DashboardPlan, opts: { navigate?: boolean } = {}): string | null {
  const s = useStore.getState();
  const fact = s.wb.tables.find(t => plan.visuals.some(v => v.values.some(f => f.table === t.id) || v.category.some(f => f.table === t.id)));
  // create (or reuse by name) the measures the plan needs
  const ids = new Map<string, string>();
  for (const m of plan.measures) {
    const existing = useStore.getState().wb.measures.find(x => x.name.toLowerCase() === m.name.toLowerCase());
    ids.set(m.key, existing ? existing.id : s.addMeasure({ name: m.name, formula: m.formula, format: m.format, tableId: fact?.id ?? s.wb.tables[0].id }).id);
  }
  const fix = (f: FieldRef): FieldRef => (f.measure?.startsWith(NEW_MEASURE) ? { ...f, measure: ids.get(f.measure.slice(NEW_MEASURE.length)) } : f);
  const all: Visual[] = plan.visuals.map(v => fixVisual(v, fix));
  // charts that say nothing (every bar the same, one group with a value, a total of SKU numbers) are left out
  const kept = keepUseful(useStore.getState().model, all);
  const st = useStore.getState();
  let rep = st.wb.reports.find(r => r.id === st.activeReportId) ?? st.wb.reports[0];
  if (!rep) rep = st.addReport();
  // a chart the report already shows (here or on another page) is not drawn twice
  const memory = new ReportMemory(measureLookup(), tableNameLookup());
  memory.seed(rep.pages);
  const spares = (plan.spares ?? []).map(v => fixVisual(v, fix));
  const d = dedupePage(kept.length ? kept : all, memory, spares, dedupeOptions());
  const visuals = !d.visuals.length ? all : d.repeats.length || d.added.length || d.reshaped.length ? packLayout(d.visuals) : d.visuals;
  // analytics already made are kept as they are: the new dashboard always gets a page of its own,
  // with a name of its own ("Executive overview 2"), and only a brand-new empty report's blank page is reused
  const taken = new Set(rep.pages.map(p => p.name.trim().toLowerCase()));
  let name = plan.title, k = 2;
  while (taken.has(name.trim().toLowerCase())) name = `${plan.title} ${k++}`;
  const page = { id: newId('pg'), name, visuals, filters: [] };
  const cur = rep.pages.find(p => p.id === useStore.getState().activePageId) ?? rep.pages[0];
  const replaceEmpty = !!cur && !cur.visuals.length && rep.pages.every(p => !p.visuals.length);
  const pageId = replaceEmpty ? cur.id : page.id;
  useStore.getState().updateReport(rep.id, r => ({ ...r, pages: replaceEmpty ? r.pages.map(p => (p.id === cur.id ? { ...page, id: p.id } : p)) : [...r.pages, page] }), `Add "${plan.title}" dashboard`);
  if (opts.navigate !== false) useStore.setState({ view: 'report', activeReportId: rep.id, activePageId: pageId, selectedVisualId: undefined, crossFilter: undefined });
  return pageId;
}

function fixVisual(v: Visual, fix: (f: FieldRef) => FieldRef): Visual {
  return { ...v, id: newId('vz'), values: v.values.map(fix), secondary: v.secondary?.map(fix), category: v.category.map(fix), series: v.series && fix(v.series), size: v.size && fix(v.size) };
}

/** The chart check and field names the report's memory uses when it changes or adds a chart. */
function dedupeOptions() {
  return {
    check: (v: Visual) => keepUseful(useStore.getState().model, [v])[0] ?? null,
    labelOf: (f: FieldRef) => { try { return useStore.getState().model.fieldLabel(f); } catch { return ''; } },
  };
}

/** Reads a measure (by id) from the workbook as it is now. */
function tableNameLookup() {
  const byId = new Map(useStore.getState().wb.tables.map(t => [t.id, t.name]));
  return (id: string) => byId.get(id);
}

function measureLookup() {
  const byId = new Map(useStore.getState().wb.measures.map(m => [m.id, m]));
  return (id: string) => byId.get(id);
}

/**
 * Adds many dashboards as pages in two undo steps, without blocking the page: the measures they
 * need in one change, then each page's charts checked between frames (a few milliseconds at a
 * time), then every page at once. One change to the report instead of one per page means the
 * open report draws once, not forty times. Returns the new pages' ids.
 */
export async function applyPlansGently(plans: DashboardPlan[], yieldNow: (done: number, label: string) => Promise<void>): Promise<{ id: string; title: string }[]> {
  if (!plans.length) return [];
  const s = useStore.getState();
  const fact = (p: DashboardPlan) => s.wb.tables.find(t => p.visuals.some(v => v.values.some(f => f.table === t.id) || v.category.some(f => f.table === t.id)));
  const ids = new Map<string, string>();
  const fresh: Measure[] = [];
  for (const p of plans) for (const m of p.measures) {
    if (ids.has(m.key)) continue;
    const existing = [...s.wb.measures, ...fresh].find(x => x.name.toLowerCase() === m.name.toLowerCase());
    if (existing) { ids.set(m.key, existing.id); continue; }
    const made: Measure = { id: newId('ms'), name: m.name, formula: m.formula, format: m.format, tableId: (fact(p) ?? s.wb.tables[0]).id };
    fresh.push(made); ids.set(m.key, made.id);
  }
  if (fresh.length) s.commit(`Add ${fresh.length} measure${fresh.length > 1 ? 's' : ''} for the dashboards`, wb => ({ ...wb, measures: [...wb.measures, ...fresh] }));
  const fix = (f: FieldRef): FieldRef => (f.measure?.startsWith(NEW_MEASURE) ? { ...f, measure: ids.get(f.measure.slice(NEW_MEASURE.length)) } : f);
  const pages: ReportPage[] = [];
  const st0 = useStore.getState();
  let rep = st0.wb.reports.find(r => r.id === st0.activeReportId) ?? st0.wb.reports[0];
  if (!rep) rep = st0.addReport();
  // the report's memory: a chart shown on one page (or already in the report) is not drawn again on
  // another, whatever its chart type, title or source table; spare charts take the freed places
  const memory = new ReportMemory(measureLookup(), tableNameLookup());
  memory.seed(rep.pages);
  let at = performance.now();
  for (let i = 0; i < plans.length; i++) {
    const plan = plans[i];
    await yieldNow(i / plans.length, `Checking the charts of "${plan.title}"`);
    at = performance.now();
    const all: Visual[] = plan.visuals.map(v => fixVisual(v, fix));
    const kept: Visual[] = [];
    for (const v of all) {
      kept.push(...keepUseful(useStore.getState().model, [v]));
      // a slow chart check gives the page a frame before the next one
      if (performance.now() - at > 30) { await yieldNow(i / plans.length, `Checking the charts of "${plan.title}"`); at = performance.now(); }
    }
    const spares = (plan.spares ?? []).map(v => fixVisual(v, fix));
    const d = dedupePage(kept.length ? kept : all, memory, spares, dedupeOptions());
    // a page that only repeats other pages is left out
    if (!d.addsSomething && plans.length > 1) continue;
    const visuals = !d.visuals.length ? all : d.repeats.length || d.added.length || d.reshaped.length ? packLayout(d.visuals) : d.visuals;
    pages.push({ id: newId('pg'), name: plan.title, visuals, filters: [] });
  }
  if (!pages.length) return [];
  // measures made only for spare charts that were not needed are taken out again
  const used = new Set(pages.flatMap(p => p.visuals.flatMap(v => [...v.values, ...(v.secondary ?? []), ...v.category, ...(v.series ? [v.series] : []), ...(v.size ? [v.size] : [])]).map(f => f.measure)));
  // (a measure another measure's formula refers to, [Name], stays too)
  const all = useStore.getState().wb.measures;
  for (let grew = true; grew;) {
    grew = false;
    const text = all.filter(m => used.has(m.id)).map(m => m.formula.toLowerCase()).join('\n');
    for (const m of fresh) if (!used.has(m.id) && text.includes(`[${m.name.toLowerCase()}]`)) { used.add(m.id); grew = true; }
  }
  const unused = new Set(fresh.filter(m => !used.has(m.id)).map(m => m.id));
  if (unused.size) useStore.getState().commit('Add the measures the dashboards use', wb => ({ ...wb, measures: wb.measures.filter(m => !unused.has(m.id)) }));
  rep = useStore.getState().wb.reports.find(r => r.id === rep!.id) ?? rep;
  const taken = new Set(rep.pages.map(p => p.name.trim().toLowerCase()));
  for (const p of pages) { let name = p.name, k = 2; while (taken.has(name.trim().toLowerCase())) name = `${p.name} ${k++}`; taken.add(name.trim().toLowerCase()); p.name = name; }
  // a brand-new report's single empty page is replaced by the first dashboard
  const empty = rep.pages.length === 1 && !rep.pages[0].visuals.length ? rep.pages[0] : null;
  if (empty) pages[0] = { ...pages[0], id: empty.id };
  useStore.getState().updateReport(rep.id, r => ({ ...r, pages: empty ? pages : [...r.pages, ...pages] }), `Add ${pages.length} dashboard page${pages.length > 1 ? 's' : ''}`);
  return pages.map(p => ({ id: p.id, title: p.name }));
}

export function RecommendDialog({ onClose }: { onClose: () => void }) {
  const wb = useStore(s => s.wb);
  const model = useStore(s => s.model);
  // statements (line items down, years across) are read as line, period and value, so their pages follow each line
  useEffect(() => { useStore.getState().prepareStatements(); }, []);
  // a big table is profiled from the totals of all its rows, so the plans wait for them
  const ready = useBigTotals();
  const plans = useMemo(() => (ready ? recommendDashboards(wb, model) : []), [wb.tables, wb.relationships, wb.measures, model, ready, bigTotalsVersion()]); // eslint-disable-line react-hooks/exhaustive-deps
  const [done, setDone] = useState<Set<string>>(new Set());
  const [desc, setDesc] = useState('');
  const [pickFields, setPickFields] = useState(false);
  const [custom, setCustom] = useState<{ plan: DashboardPlan | null; unmatched: string[] } | null>(null);
  const [cat, setCat] = useState<'all' | 'summary' | 'trend' | 'breakdown' | 'detail'>('all');
  const catOf = (p: DashboardPlan) => (p.id === 'overview' || p.id === 'scorecard' ? 'summary' : p.id === 'trends' || p.id.startsWith('statement-') ? 'trend' : p.id === 'mix' || p.id.startsWith('dim:') || p.id === 'leaders' ? 'breakdown' : 'detail');
  const build = (text = desc) => { setDesc(text); setCustom(text.trim() ? planFromDescription(text, wb, model, answer) : null); };
  const examples = useMemo(() => {
    const p = plans[0]; if (!p) return [];
    const v = p.visuals.find(x => x.type === 'card')?.title ?? 'total';
    // group by the main splits; "top 10" only for names (clients, products), never for buckets
    const a = analyzeModel(wb, model);
    const groups = (a?.small ?? []).filter(d => d.profile?.role === 'category' || d.profile?.role === 'bucket').map(d => d.label);
    const named = a?.entities[0]?.label;
    const g0 = groups[0] ?? 'category', g1 = groups[1] ?? g0;
    return [`${v} by ${g0}, monthly trend${named ? `, top 10 ${named}` : ''}, summary`, `${v} by ${g1} as a pie, ${v} by month with forecast, filters`];
  }, [plans, wb, model]);
  const create = (p: DashboardPlan, navigate = true) => { applyPlan(p, { navigate }); setDone(d => new Set(d).add(p.id)); };
  const createAll = () => {
    const todo = plans.filter(p => !done.has(p.id));
    todo.forEach((p, i) => create(p, i === 0));
    useStore.getState().toast(`${todo.length} dashboard${todo.length > 1 ? 's' : ''} created, one page each.`, 'success');
    onClose();
  };
  return (
    <Modal title={<span className="flex items-center gap-2"><Wand2 className="h-4 w-4 text-blue-600" />Recommended dashboards</span>} onClose={onClose} width={1080}
      footer={plans.length ? <><span className="mr-auto self-center text-xs text-slate-500">Built from your tables, relationships and measures. Everything stays editable.</span><Btn onClick={onClose}>Close</Btn><Btn variant="primary" onClick={createAll} disabled={plans.every(p => done.has(p.id))}><Sparkles className="h-4 w-4" />Create all {plans.length}</Btn></> : undefined}>
      {plans.length > 0 && (
        <div className="mb-4 rounded-xl border border-blue-200 bg-gradient-to-br from-blue-50 to-violet-50 p-3">
          <label className="text-sm font-semibold text-slate-800" htmlFor="dash-desc">Describe the dashboard you want</label>
          <form className="mt-1.5 flex gap-2" onSubmit={e => { e.preventDefault(); build(); }}>
            <TextInput id="dash-desc" value={desc} onChange={e => setDesc(e.target.value)} placeholder="e.g. revenue by region, monthly trend with forecast, top 10 customers, summary" />
            <Btn variant="primary" type="submit" disabled={!desc.trim()}><Wand2 className="h-4 w-4" />Build</Btn>
          </form>
          <div className="mt-2 flex flex-wrap gap-1.5">{examples.map(e => <button type="button" key={e} onClick={() => build(e)} className="rounded-full bg-white/80 px-2.5 py-0.5 text-xs text-slate-600 ring-1 ring-slate-200 hover:text-blue-700 hover:ring-blue-300">{e}</button>)}
            <button type="button" onClick={() => setPickFields(x => !x)} className="rounded-full bg-blue-600 px-2.5 py-0.5 text-xs text-white hover:bg-blue-700">{pickFields ? 'Hide Show me' : 'Show me: pick fields, get the best visuals'}</button></div>
          {pickFields && <div className="mt-3 rounded-lg bg-white p-3"><ShowMePanel onAdded={onClose} /></div>}
          {custom && !custom.plan && <p className="mt-2 text-sm text-amber-800">Couldn't match that to your data. Mention a number (e.g. a measure or column) and what to split it by.</p>}
          {custom?.plan && (
            <div className="anim-rise mt-3 rounded-lg bg-white p-3 shadow-sm">
              <MiniDashboard visuals={custom.plan.visuals} height={240} />
              <div className="mt-2 flex items-center gap-2">
                <span className="flex-1 text-xs text-slate-500">{custom.plan.visuals.length} visuals{custom.unmatched.length ? ` · couldn't use: ${custom.unmatched.join(', ')}` : ''}</span>
                <Btn variant="primary" size="sm" onClick={() => { create(custom.plan!); onClose(); }}>Create this dashboard</Btn>
              </div>
            </div>
          )}
        </div>
      )}
      {plans.length > 0 && (
        <div className="mb-3 flex flex-wrap gap-1 text-sm">
          {([['all', 'All'], ['summary', 'Summaries'], ['trend', 'Trends'], ['breakdown', 'Breakdowns'], ['detail', 'Details & tables']] as const).map(([k, l]) => (
            <button type="button" key={k} onClick={() => setCat(k)} className={cx('rounded-full px-3 py-1 transition-colors', cat === k ? 'bg-slate-900 text-white' : 'bg-slate-100 text-slate-700 hover:bg-slate-200')}>{l} ({k === 'all' ? plans.length : plans.filter(p => catOf(p) === k).length})</button>
          ))}
        </div>
      )}
      {!ready ? (
        <div className="space-y-3 py-2" role="status" aria-label="Reading the data">
          <div className="text-sm text-slate-500">Reading all {wb.tables.reduce((n, t) => n + (t.big?.rows ?? 0), 0).toLocaleString()} rows to design dashboards for them…</div>
          <div className="grid grid-cols-2 gap-4">{Array.from({ length: 2 }, (_, i) => <div key={i} className="h-56 rounded-xl mb-skeleton" />)}</div>
        </div>
      ) : !plans.length ? (
        <EmptyState icon={<LayoutDashboard className="h-6 w-6" />} title="Nothing to recommend yet">Open or import data first. As soon as there is a table, MeeBI designs dashboards for it.</EmptyState>
      ) : (
        <div className="grid gap-4 md:grid-cols-2">
          {plans.filter(p => cat === 'all' || catOf(p) === cat).map((p, i) => (
            <div key={p.id} className="anim-rise flex flex-col rounded-xl border border-slate-200 bg-white p-3 shadow-sm transition-shadow hover:shadow-md" style={{ animationDelay: `${i * 60}ms`, animationFillMode: 'backwards' }}>
              <MiniDashboard visuals={p.visuals} />
              <div className="mt-3 flex items-start gap-2">
                <div className="min-w-0 flex-1">
                  <div className="flex items-center gap-2">
                    <h3 className="font-semibold text-slate-900">{p.title}</h3>
                    {i === 0 && <span className="rounded-full bg-blue-50 px-2 py-0.5 text-[10px] font-semibold uppercase tracking-wide text-blue-700">Best match</span>}
                  </div>
                  <p className="mt-0.5 text-sm text-slate-600">{p.summary}</p>
                  <p className="mt-1 text-xs text-slate-500">{p.why}</p>
                </div>
              </div>
              <ul className="mt-2 flex flex-wrap gap-1.5">
                {p.answers.map(a => <li key={a} className="rounded-full bg-slate-100 px-2.5 py-0.5 text-xs text-slate-700">{a}</li>)}
              </ul>
              <div className="mt-3 flex items-center justify-between gap-2 border-t border-slate-100 pt-3">
                <span className="text-xs text-slate-500">{p.visuals.length} visuals{p.measures.length ? ` · creates ${p.measures.length} measure${p.measures.length > 1 ? 's' : ''}` : ''}</span>
                <Btn size="sm" variant={done.has(p.id) ? 'secondary' : 'primary'} onClick={() => { create(p); onClose(); }} className={cx(done.has(p.id) && 'text-emerald-700')}>
                  {done.has(p.id) ? <><Check className="h-3.5 w-3.5" />Created</> : 'Create dashboard'}
                </Btn>
              </div>
            </div>
          ))}
        </div>
      )}
    </Modal>
  );
}

/**
 * "Show me": tick some fields and see the visuals that suit them, best first, each drawn with
 * the real data and a reason. One click puts it on the report page.
 */
export function ShowMePanel({ onAdded, initial }: { onAdded?: () => void; initial?: FieldRef[] }) {
  const wb = useStore(s => s.wb);
  const model = useStore(s => s.model);
  const [picked, setPicked] = useState<FieldRef[]>(initial ?? []);
  const [q, setQ] = useState('');
  const profiles = useMemo(() => profileWorkbook(model), [model, wb.tables]); // eslint-disable-line react-hooks/exhaustive-deps
  const suggestions = useMemo(() => { try { return showMe(model, picked); } catch { return []; } }, [model, picked]);
  const same = (a: FieldRef, b: FieldRef) => (a.measure ? a.measure === b.measure : a.table === b.table && a.column === b.column);
  const toggle = (f: FieldRef) => setPicked(p => (p.some(x => same(x, f)) ? p.filter(x => !same(x, f)) : [...p, f]));
  const match = (s: string) => !q.trim() || s.toLowerCase().includes(q.trim().toLowerCase());
  const tag = (p?: ColumnProfile, type?: string) => (p?.geo === 'country' || p?.geo === 'state' ? 'place' : p?.geo === 'lat' || p?.geo === 'lon' ? 'coordinate' : type === 'date' ? 'date' : type === 'number' && p?.role === 'measure' ? 'number' : 'text');
  const add = (s: Suggestion) => {
    ensureReport();
    useStore.getState().addVisual({ ...s.visual } as Partial<Visual> & Pick<Visual, 'type'>);
    useStore.setState({ view: 'report' });
    useStore.getState().toast(`${VISUAL_LABEL[s.type]} added to the page. Change its fields in the pane on the right.`, 'success');
    onAdded?.();
  };
  return (
    <div className="flex min-h-[420px] flex-col gap-3 md:flex-row">
      <div className="flex w-full shrink-0 flex-col md:w-60">
        <TextInput value={q} onChange={e => setQ(e.target.value)} placeholder="Find a field" aria-label="Find a field" />
        <div className="mt-2 max-h-[52vh] min-h-0 flex-1 overflow-auto pr-1 text-sm">
          {wb.tables.map(t => {
            const ds = model.dataset(t.id);
            const prof = profiles.find(p => p.table.id === t.id);
            const cols = (ds?.headers ?? []).map((h, i) => ({ h, type: ds!.types[i], p: prof?.columns[i] })).filter(c => c.h && match(c.h));
            const ms = wb.measures.filter(m => m.tableId === t.id && match(m.name));
            if (!cols.length && !ms.length) return null;
            return (
              <div key={t.id} className="mb-2">
                <div className="sticky top-0 bg-white py-0.5 text-[11px] font-semibold uppercase tracking-wide text-slate-500">{t.name}</div>
                {ms.map(m => (
                  <label key={m.id} className="flex cursor-pointer items-center gap-2 rounded px-1 py-0.5 hover:bg-slate-50">
                    <input type="checkbox" className="accent-blue-600" checked={picked.some(x => x.measure === m.id)} onChange={() => toggle({ measure: m.id })} />
                    <span className="flex-1 truncate">{m.name}</span><span className="text-[10px] text-amber-600">measure</span>
                  </label>
                ))}
                {cols.map(c => (
                  <label key={c.h} className="flex cursor-pointer items-center gap-2 rounded px-1 py-0.5 hover:bg-slate-50">
                    <input type="checkbox" className="accent-blue-600" checked={picked.some(x => x.table === t.id && x.column === c.h)} onChange={() => toggle({ table: t.id, column: c.h })} />
                    <span className="flex-1 truncate">{c.h}</span><span className="text-[10px] text-slate-400">{tag(c.p, c.type)}</span>
                  </label>
                ))}
              </div>
            );
          })}
        </div>
        {picked.length > 0 && <button type="button" className="mt-1 self-start text-xs text-slate-500 hover:underline" onClick={() => setPicked([])}>Clear the {picked.length} picked</button>}
      </div>
      <div className="min-w-0 flex-1">
        {!picked.length ? (
          <EmptyState icon={<Sparkles className="h-6 w-6" />} title="Pick a few fields">Tick a number and a way to split it (a category, a date or a place). The visuals that suit them appear here, best first.</EmptyState>
        ) : (
          <div className="grid gap-3 sm:grid-cols-2">
            {suggestions.slice(0, 8).map((s, i) => (
              <div key={s.type} className="anim-rise flex flex-col rounded-xl border border-slate-200 bg-white p-2.5 shadow-sm" style={{ animationDelay: `${i * 40}ms`, animationFillMode: 'backwards' }}>
                <div className="flex items-center gap-2">
                  <span className="truncate text-sm font-semibold text-slate-900">{VISUAL_LABEL[s.type]}</span>
                  {i === 0 && <span className="rounded-full bg-blue-50 px-2 py-0.5 text-[10px] font-semibold uppercase tracking-wide text-blue-700">Best fit</span>}
                </div>
                <div className="pointer-events-none mt-1.5 h-40 overflow-hidden rounded-md border border-slate-100" aria-hidden>
                  {i < 6 ? <VisualBody visual={{ ...s.visual, id: `showme-${s.type}`, layout: { x: 0, y: 0, w: 6, h: 6 } } as Visual} filters={[]} onCross={() => undefined} /> : <div className="flex h-full items-center justify-center text-xs text-slate-400">{s.title}</div>}
                </div>
                <p className="mt-1.5 text-xs text-slate-600">{s.why}</p>
                <div className="mt-auto flex justify-end pt-2"><Btn size="sm" variant={i === 0 ? 'primary' : 'secondary'} onClick={() => add(s)}>Add to page</Btn></div>
              </div>
            ))}
          </div>
        )}
      </div>
    </div>
  );
}

export function ShowMeDialog({ onClose }: { onClose: () => void }) {
  return (
    <Modal title={<span className="flex items-center gap-2"><Sparkles className="h-4 w-4 text-blue-600" />Show me</span>} onClose={onClose} width={1080}>
      <ShowMePanel onAdded={onClose} />
    </Modal>
  );
}
