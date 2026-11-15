import { keepUseful } from '../../engine/visualCheck';
import { useMemo, useState } from 'react';
import { Lightbulb, TrendingUp, TrendingDown, Zap, Crown, PieChart, Link2, AlertTriangle, CalendarClock, Plus, Check, LayoutDashboard, BookOpen, BarChart3, Gauge, Percent, Clock, Target, ListOrdered } from 'lucide-react';
import { useScheduled } from '../report/schedule';
import { useStore } from '../../store/store';
import { Modal, Btn, EmptyState, cx } from '../common';
import { findInsights, type Insight, type InsightKind } from '../../engine/insights';
import { profileWorkbook, type ColumnProfile } from '../../engine/understand';
import { MiniDashboard } from '../report/Recommend';
import { packLayout } from '../../engine/recommend';
import { bigTotalsVersion } from '../../engine/bigStats';
import { framesOf } from '../../engine/analyst/frame';
import { blankMeanings } from '../../engine/analyst/blanks';
import { newId } from '../../engine/address';
import type { Visual } from '../../engine/types';

const ICON: Record<InsightKind, JSX.Element> = {
  trend: <TrendingUp className="h-4 w-4" />, change: <CalendarClock className="h-4 w-4" />, spike: <Zap className="h-4 w-4" />, dip: <TrendingDown className="h-4 w-4" />,
  top: <Crown className="h-4 w-4" />, concentration: <PieChart className="h-4 w-4" />, rising: <TrendingUp className="h-4 w-4" />, falling: <TrendingDown className="h-4 w-4" />,
  correlation: <Link2 className="h-4 w-4" />, quality: <AlertTriangle className="h-4 w-4" />,
  summary: <BookOpen className="h-4 w-4" />, bucket: <BarChart3 className="h-4 w-4" />, average: <Gauge className="h-4 w-4" />, share: <Percent className="h-4 w-4" />,
  overdue: <Clock className="h-4 w-4" />, outlier: <Target className="h-4 w-4" />, list: <ListOrdered className="h-4 w-4" />,
};
const TONE = { good: 'bg-emerald-50 text-emerald-700 ring-emerald-200', bad: 'bg-red-50 text-red-700 ring-red-200', neutral: 'bg-blue-50 text-blue-700 ring-blue-200' };

/** Adds visuals to the current report page (or a new page) and opens it. */
export function addVisualsToReport(visuals: Visual[], newPageName?: string) {
  const s = useStore.getState();
  let rep = s.wb.reports.find(r => r.id === s.activeReportId) ?? s.wb.reports[0];
  if (!rep) rep = s.addReport();
  // a page of insights leaves out charts that say nothing (equal bars, one group, totals of codes)
  const kept = newPageName ? keepUseful(s.model, visuals) : visuals;
  const laid = packLayout((kept.length ? kept : visuals).map(v => ({ ...v, id: newId('vz') })));
  if (newPageName) {
    const page = { id: newId('pg'), name: newPageName, visuals: laid, filters: [] };
    s.updateReport(rep.id, r => ({ ...r, pages: [...r.pages, page] }), 'Add insights page');
    // the new page goes at the end; the analytics open on their first page, as built
    const first = rep.pages.find(p => p.visuals.length && !p.hidden && !p.tooltip);
    useStore.setState({ view: 'report', activeReportId: rep.id, activePageId: first?.id ?? page.id, selectedVisualId: undefined, crossFilter: undefined });
    if (first) {
      const repId = rep.id;
      useStore.getState().toast(`Added the "${newPageName}" page at the end of the analytics.`, 'success', { label: 'Show it', run: () => useStore.setState({ view: 'report', activeReportId: repId, activePageId: page.id, selectedVisualId: undefined, crossFilter: undefined }) });
    }
    return;
  }
  useStore.setState({ view: 'report', activeReportId: rep.id, activePageId: useStore.getState().activePageId ?? rep.pages[0].id });
  for (const v of visuals) { const { id: _id, layout: _layout, ...rest } = v; void _id; void _layout; s.addVisual(rest); }
}

export function InsightsDialog({ onClose }: { onClose: () => void }) {
  const wb = useStore(s => s.wb);
  const model = useStore(s => s.model);
  // on a big table every finding is worked out over all its rows (DuckDB answers between passes)
  const job = useScheduled('insights16', () => findInsights(wb, model, [], 16), true, { big: 6 });
  const insights = job.value ?? [];
  const bigRows = wb.tables.reduce((n, t) => n + (t.big?.rows ?? 0), 0);
  const [added, setAdded] = useState<Set<string>>(new Set());
  const [tone, setTone] = useState<'all' | 'good' | 'bad'>('all');
  const shown = insights.filter(i => tone === 'all' || i.tone === tone);
  const add = (i: Insight) => { if (!i.visual) return; addVisualsToReport([{ ...i.visual, title: i.title }]); setAdded(a => new Set(a).add(i.id)); useStore.getState().toast('Added to the report.', 'success'); };
  return (
    <Modal title={<span className="flex items-center gap-2"><Lightbulb className="h-4 w-4 text-amber-500" />Insights</span>} onClose={onClose} width={1040}
      footer={insights.length ? <>
        <span className="mr-auto self-center text-xs text-slate-500">Found automatically in {wb.tables.length} table{wb.tables.length === 1 ? '' : 's'} · refreshes when the data changes</span>
        <Btn onClick={onClose}>Close</Btn>
        <Btn variant="primary" onClick={() => { addVisualsToReport(insights.filter(i => i.visual).slice(0, 8).map(i => ({ ...i.visual!, title: i.title })), 'Insights'); onClose(); }}><LayoutDashboard className="h-4 w-4" />Put top insights on a page</Btn>
      </> : undefined}>
      {job.value === undefined ? (
        <div className="space-y-3 py-2" role="status" aria-label="Looking for insights">
          <div className="text-sm text-slate-500">Looking through {bigRows ? `all ${bigRows.toLocaleString()} rows${wb.tables.length > 1 ? ` of ${wb.tables.length} tables` : ''}` : wb.tables.length === 1 ? 'the table' : `${wb.tables.length} tables`} for trends, spikes and top contributors…</div>
          <div className="grid grid-cols-2 gap-3">{Array.from({ length: 4 }, (_, i) => <div key={i} className="h-40 rounded-xl mb-skeleton" />)}</div>
        </div>
      ) : !insights.length ? (
        <EmptyState icon={<Lightbulb className="h-6 w-6" />} title="No insights yet">Import data with numbers (and ideally dates) and MeeBI will find trends, spikes, top contributors and changes for you.</EmptyState>
      ) : (
        <>
          <DataUnderstanding />
          <div className="mb-3 flex gap-1 text-sm">
            {(['all', 'good', 'bad'] as const).map(t => (
              <button type="button" key={t} onClick={() => setTone(t)} className={cx('rounded-full px-3 py-1 transition-colors', tone === t ? 'bg-slate-900 text-white' : 'bg-slate-100 text-slate-700 hover:bg-slate-200')}>
                {t === 'all' ? `All (${insights.length})` : t === 'good' ? `Good news (${insights.filter(i => i.tone === 'good').length})` : `Needs attention (${insights.filter(i => i.tone === 'bad').length})`}
              </button>
            ))}
          </div>
          <div className="grid gap-3 md:grid-cols-2">
            {shown.map((i, k) => (
              <div key={i.id} className="anim-rise flex flex-col rounded-xl border border-slate-200 bg-white p-3 shadow-sm" style={{ animationDelay: `${k * 40}ms`, animationFillMode: 'backwards' }}>
                <div className="flex items-start gap-2.5">
                  <span className={cx('mt-0.5 flex h-7 w-7 shrink-0 items-center justify-center rounded-lg ring-1', TONE[i.tone])}>{ICON[i.kind]}</span>
                  <div className="min-w-0 flex-1">
                    <div className="font-semibold leading-snug text-slate-900">{i.title}</div>
                    <p className="mt-0.5 text-sm text-slate-600">{i.detail}</p>
                  </div>
                </div>
                {i.visual && <div className="mt-2"><MiniDashboard visuals={[{ ...i.visual, layout: { x: 0, y: 0, w: 12, h: 6 } }]} height={150} /></div>}
                {i.visual && (
                  <div className="mt-2 flex justify-end">
                    <Btn size="sm" variant="ghost" onClick={() => add(i)} disabled={added.has(i.id)}>{added.has(i.id) ? <><Check className="h-3.5 w-3.5" />Added</> : <><Plus className="h-3.5 w-3.5" />Add to report</>}</Btn>
                  </div>
                )}
              </div>
            ))}
          </div>
        </>
      )}
    </Modal>
  );
}

/** What MeeBI understood about each table: what a row is, and how every column is used. */
function DataUnderstanding() {
  const model = useStore(s => s.model);
  const gen = useStore(s => s.gen);
  const wb = useStore(s => s.wb);
  const profiles = useMemo(() => profileWorkbook(model), [model, gen, wb.tables, bigTotalsVersion()]); // eslint-disable-line react-hooks/exhaustive-deps
  const [open, setOpen] = useState(false);
  const p = profiles[0] && [...profiles].sort((a, b) => b.rows - a.rows)[0];
  // what the blank cells of the main table mean (a blank leaving date is a current employee)
  const blankReads = useMemo(() => {
    if (!p) return [];
    try { const f = framesOf(model).find(x => x.profile === p); return f ? blankMeanings(f) : []; } catch { return []; }
  }, [p, model]);
  if (!p) return null;
  const names = (cs: ColumnProfile[]) => cs.map(c => c.name.trim()).join(', ');
  const groups: [string, ColumnProfile[]][] = [
    ['Totalled', p.sums], ['Averaged', p.averages], ['Dates', p.dates], ['Yes / no', p.flags], ['Ordered groups', p.buckets],
    ['Groups', p.categories], ['Names', p.entities], ['Lists in one cell', p.multis], ['Identifiers', p.columns.filter(c => c.role === 'id')], ['Left out', p.ignored],
  ];
  return (
    <div className="mb-3 rounded-xl border border-violet-200 bg-violet-50/60 p-3 text-sm">
      <div className="flex items-start gap-2">
        <BookOpen className="mt-0.5 h-4 w-4 shrink-0 text-violet-600" />
        <div className="min-w-0 flex-1">
          <div className="font-semibold text-slate-900">What MeeBI understood{profiles.length > 1 ? ` about ${p.table.name}` : ''}</div>
          <p className="text-slate-700">{p.story}</p>
          {open && (
            <dl className="mt-2 grid gap-x-3 gap-y-1 sm:grid-cols-[140px_1fr]">
              {groups.filter(([, cs]) => cs.length).map(([label, cs]) => (
                <div key={label} className="contents"><dt className="font-medium text-slate-600">{label}</dt><dd className="text-slate-800" title={cs.map(c => `${c.name.trim()}: ${c.note}`).join('\n')}>{names(cs)}</dd></div>
              ))}
              {blankReads.length > 0 && (
                <div className="contents"><dt className="font-medium text-slate-600">Blank cells mean</dt><dd className="text-slate-800">
                  <ul className="space-y-0.5">{blankReads.slice(0, 8).map(m => <li key={m.column} title={[m.why, ...m.evidence].join('\n')}><span className="font-medium">{m.column.trim()}</span>: {m.meaning} <span className="text-xs text-slate-500">({m.blanks.toLocaleString()} blank, {m.confidence === 'low' ? 'unsure' : `${m.confidence} confidence`})</span></li>)}</ul>
                </dd></div>
              )}
            </dl>
          )}
        </div>
        <button type="button" onClick={() => setOpen(o => !o)} className="shrink-0 rounded px-2 py-0.5 text-xs font-medium text-violet-700 hover:bg-violet-100">{open ? 'Hide columns' : 'Show columns'}</button>
      </div>
    </div>
  );
}
