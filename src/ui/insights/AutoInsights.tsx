import { useMemo, useState } from 'react';
import { Lightbulb, TrendingUp, TrendingDown, Zap, Crown, PieChart, Link2, AlertTriangle, CalendarClock, Plus, Check, LayoutDashboard } from 'lucide-react';
import { useStore } from '../../store/store';
import { Modal, Btn, EmptyState, cx } from '../common';
import { findInsights, type Insight, type InsightKind } from '../../engine/insights';
import { MiniDashboard } from '../report/Recommend';
import { newId } from '../../engine/address';
import type { Visual } from '../../engine/types';

const ICON: Record<InsightKind, JSX.Element> = {
  trend: <TrendingUp className="h-4 w-4" />, change: <CalendarClock className="h-4 w-4" />, spike: <Zap className="h-4 w-4" />, dip: <TrendingDown className="h-4 w-4" />,
  top: <Crown className="h-4 w-4" />, concentration: <PieChart className="h-4 w-4" />, rising: <TrendingUp className="h-4 w-4" />, falling: <TrendingDown className="h-4 w-4" />,
  correlation: <Link2 className="h-4 w-4" />, quality: <AlertTriangle className="h-4 w-4" />,
};
const TONE = { good: 'bg-emerald-50 text-emerald-700 ring-emerald-200', bad: 'bg-red-50 text-red-700 ring-red-200', neutral: 'bg-blue-50 text-blue-700 ring-blue-200' };

/** Adds visuals to the current report page (or a new page) and opens it. */
export function addVisualsToReport(visuals: Visual[], newPageName?: string) {
  const s = useStore.getState();
  let rep = s.wb.reports.find(r => r.id === s.activeReportId) ?? s.wb.reports[0];
  if (!rep) rep = s.addReport();
  const laid = visuals.map((v, i) => ({ ...v, id: newId('vz'), layout: { x: (i % 2) * 6, y: Math.floor(i / 2) * 8, w: 6, h: 8 } }));
  if (newPageName) {
    const page = { id: newId('pg'), name: newPageName, visuals: laid, filters: [] };
    s.updateReport(rep.id, r => ({ ...r, pages: [...r.pages, page] }), 'Add insights page');
    useStore.setState({ view: 'report', activeReportId: rep.id, activePageId: page.id, selectedVisualId: undefined, crossFilter: undefined });
    return;
  }
  useStore.setState({ view: 'report', activeReportId: rep.id, activePageId: useStore.getState().activePageId ?? rep.pages[0].id });
  for (const v of visuals) { const { id: _id, layout: _layout, ...rest } = v; void _id; void _layout; s.addVisual(rest); }
}

export function InsightsDialog({ onClose }: { onClose: () => void }) {
  const wb = useStore(s => s.wb);
  const model = useStore(s => s.model);
  const gen = useStore(s => s.gen);
  const insights = useMemo(() => findInsights(wb, model, [], 16), [wb.tables, wb.measures, wb.relationships, model, gen]); // eslint-disable-line react-hooks/exhaustive-deps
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
      {!insights.length ? (
        <EmptyState icon={<Lightbulb className="h-6 w-6" />} title="No insights yet">Import data with numbers (and ideally dates) — MeeBI will find trends, spikes, top contributors and changes for you.</EmptyState>
      ) : (
        <>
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
