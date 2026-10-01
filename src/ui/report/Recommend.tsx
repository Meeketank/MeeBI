import { useEffect, useMemo, useRef, useState } from 'react';
import { Sparkles, Check, LayoutDashboard, Wand2 } from 'lucide-react';
import { useStore } from '../../store/store';
import { Modal, Btn, EmptyState, TextInput, cx } from '../common';
import { recommendDashboards, analyzeModel, planFromDescription, NEW_MEASURE, type DashboardPlan } from '../../engine/recommend';
import { answer } from '../../engine/nlq';
import type { Visual, FieldRef } from '../../engine/types';
import { newId } from '../../engine/address';
import { VisualBody } from './VisualBody';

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
                : <VisualBody visual={v} filters={[]} onCross={() => undefined} />}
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
  const visuals: Visual[] = plan.visuals.map(v => ({ ...v, id: newId('vz'), values: v.values.map(fix), secondary: v.secondary?.map(fix), category: v.category.map(fix), series: v.series && fix(v.series) }));
  const st = useStore.getState();
  let rep = st.wb.reports.find(r => r.id === st.activeReportId) ?? st.wb.reports[0];
  if (!rep) rep = st.addReport();
  const page = { id: newId('pg'), name: plan.title, visuals, filters: [] };
  const cur = rep.pages.find(p => p.id === useStore.getState().activePageId) ?? rep.pages[0];
  const replaceEmpty = !!cur && !cur.visuals.length;
  const pageId = replaceEmpty ? cur.id : page.id;
  useStore.getState().updateReport(rep.id, r => ({ ...r, pages: replaceEmpty ? r.pages.map(p => (p.id === cur.id ? { ...page, id: p.id } : p)) : [...r.pages, page] }), `Add "${plan.title}" dashboard`);
  if (opts.navigate !== false) useStore.setState({ view: 'report', activeReportId: rep.id, activePageId: pageId, selectedVisualId: undefined, crossFilter: undefined });
  return pageId;
}

export function RecommendDialog({ onClose }: { onClose: () => void }) {
  const wb = useStore(s => s.wb);
  const model = useStore(s => s.model);
  const plans = useMemo(() => recommendDashboards(wb, model), [wb.tables, wb.relationships, wb.measures, model]); // eslint-disable-line react-hooks/exhaustive-deps
  const [done, setDone] = useState<Set<string>>(new Set());
  const [desc, setDesc] = useState('');
  const [custom, setCustom] = useState<{ plan: DashboardPlan | null; unmatched: string[] } | null>(null);
  const [cat, setCat] = useState<'all' | 'summary' | 'trend' | 'breakdown' | 'detail'>('all');
  const catOf = (p: DashboardPlan) => (p.id === 'overview' || p.id === 'scorecard' ? 'summary' : p.id === 'trends' ? 'trend' : p.id === 'mix' || p.id.startsWith('dim:') || p.id === 'leaders' ? 'breakdown' : 'detail');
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
    useStore.getState().toast(`${todo.length} dashboard${todo.length > 1 ? 's' : ''} created — one page each.`, 'success');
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
          <div className="mt-2 flex flex-wrap gap-1.5">{examples.map(e => <button type="button" key={e} onClick={() => build(e)} className="rounded-full bg-white/80 px-2.5 py-0.5 text-xs text-slate-600 ring-1 ring-slate-200 hover:text-blue-700 hover:ring-blue-300">{e}</button>)}</div>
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
      {!plans.length ? (
        <EmptyState icon={<LayoutDashboard className="h-6 w-6" />} title="Nothing to recommend yet">Open or import data first — as soon as there is a table, MeeBI designs dashboards for it.</EmptyState>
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
