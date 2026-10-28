// What a whole brief did, shown in Ask: one headline ("All changes done ..."), then each part
// (data preparation, measures and columns, derived fields, report pages, business questions,
// the check of every page) with each step marked done, already so, checked or not done and why.
// Notes read from the brief that needed no change are folded away. While the brief runs, the
// progress bar says which step is being done.

import { useState } from 'react';
import { CheckCircle2, Check, AlertCircle, Info, LayoutDashboard, Download, ChevronDown, ChevronRight, Loader2, CircleDashed } from 'lucide-react';
import { Btn, cx } from '../common';
import { useStore } from '../../store/store';
import { exportPowerBiFile } from '../shell/fileActions';
import type { BriefRunReport, BriefProgress } from '../../store/briefRun';
import type { PrepItem } from '../../store/prepBrief';

const ICON: Record<PrepItem['status'], [typeof CheckCircle2, string, string]> = {
  done: [CheckCircle2, 'text-emerald-600 bg-emerald-50', 'Done'],
  same: [Check, 'text-slate-500 bg-slate-50', 'Already so'],
  checked: [CheckCircle2, 'text-blue-600 bg-blue-50', 'Checked'],
  noted: [Info, 'text-slate-400 bg-slate-50', 'Noted'],
  failed: [AlertCircle, 'text-red-600 bg-red-50', 'Not done'],
  blocked: [AlertCircle, 'text-amber-600 bg-amber-50', 'Blocked'],
  ask: [Info, 'text-violet-600 bg-violet-50', 'Needs your answer'],
  unchecked: [CircleDashed, 'text-slate-500 bg-slate-100', 'Not checked'],
};

export function BriefProgressBar({ p }: { p: BriefProgress }) {
  const pct = p.total ? Math.min(100, Math.round((p.done / p.total) * 100)) : 0;
  return (
    <div className="rounded-xl border border-blue-200 bg-blue-50/60 px-4 py-3" role="status" aria-live="polite">
      <div className="flex items-center gap-2 text-sm font-medium text-slate-800">
        <Loader2 className="h-4 w-4 animate-spin text-blue-600" />
        Working through the brief: step {Math.min(p.done + 1, p.total)} of {p.total}
        <span className="ml-auto text-xs font-semibold text-blue-700">{pct}%</span>
      </div>
      <div className="mt-2 h-1.5 overflow-hidden rounded-full bg-blue-100">
        <div className="h-full rounded-full bg-blue-600 transition-[width] duration-200" style={{ width: `${pct}%` }} />
      </div>
      <p className="mt-1.5 truncate text-xs text-slate-600">{p.label}…</p>
    </div>
  );
}

export function BriefReportView({ report }: { report: BriefRunReport }) {
  const [open, setOpen] = useState<Record<number, boolean>>(() => Object.fromEntries(report.groups.map((g, i) => [i, g.items.some(x => x.status === 'failed' || x.status === 'unchecked') || report.groups.length <= 2])));
  const [notes, setNotes] = useState(false);
  const viewReport = () => {
    const s = useStore.getState();
    s.setView('report');
    const rep = s.wb.reports.find(r => r.id === s.activeReportId) ?? s.wb.reports[0];
    const page = rep?.pages.find(p => p.name === report.pages[0]?.name);
    if (rep && page) useStore.setState({ activeReportId: rep.id, activePageId: page.id });
  };
  return (
    <div className="mt-1 overflow-hidden rounded-xl border border-slate-200 bg-white shadow-sm">
      <div className={cx('flex items-start gap-2 border-b px-4 py-3', report.allDone ? 'border-emerald-100 bg-emerald-50/70' : 'border-amber-100 bg-amber-50/70')}>
        <span className={cx('mt-0.5 flex h-5 w-5 shrink-0 items-center justify-center rounded-full text-white', report.allDone ? 'bg-emerald-600' : 'bg-amber-500')}>
          {report.allDone ? <Check className="h-3.5 w-3.5 stroke-[3]" /> : <AlertCircle className="h-3.5 w-3.5" />}
        </span>
        <div className="min-w-0 flex-1">
          <p className="text-sm font-semibold text-slate-900">{report.headline}</p>
          <p className="mt-0.5 text-[11px] text-slate-500">Took {(report.ms / 1000).toFixed(1)} s. Everything is in the model, so the Power BI export includes it. Undo takes the whole brief back in one step.</p>
        </div>
      </div>
      {report.pages.length > 0 && (
        <div className="flex flex-wrap gap-1.5 border-b border-slate-100 px-4 py-2">
          {report.pages.map(p => (
            <span key={p.name} className={cx('rounded-full px-2.5 py-0.5 text-[11px] font-medium', p.empty.length ? 'bg-amber-100 text-amber-800' : 'bg-emerald-100 text-emerald-800')} title={p.empty.length ? `Empty: ${p.empty.join(', ')}` : 'Every visual shows values'}>
              {p.name} · {p.withValues}/{p.visuals}
            </span>
          ))}
        </div>
      )}
      <div className="max-h-96 divide-y divide-slate-100 overflow-auto">
        {report.groups.map((g, gi) => {
          const bad = g.items.filter(x => x.status === 'failed').length;
          return (
            <div key={gi}>
              <button type="button" onClick={() => setOpen(o => ({ ...o, [gi]: !o[gi] }))} aria-expanded={!!open[gi]} className="flex w-full items-center gap-1.5 px-4 py-2 text-left text-xs font-semibold uppercase tracking-wide text-slate-600 hover:bg-slate-50">
                {open[gi] ? <ChevronDown className="h-3.5 w-3.5" /> : <ChevronRight className="h-3.5 w-3.5" />}
                {g.title}
                <span className={cx('ml-auto rounded-full px-2 py-0.5 text-[10px] normal-case', bad ? 'bg-red-100 text-red-700' : 'bg-slate-100 text-slate-600')}>{bad ? `${bad} not done` : `${g.items.length} ${g.items.length === 1 ? 'step' : 'steps'}`}</span>
              </button>
              {open[gi] && (
                <ol className="space-y-1.5 px-4 pb-3">
                  {g.items.map((x, i) => {
                    const [Icon, cls, label] = ICON[x.status];
                    return (
                      <li key={i} className="flex items-start gap-2.5 text-xs leading-5">
                        <span className={cx('mt-0.5 flex h-4 w-4 shrink-0 items-center justify-center rounded-full p-0.5', cls)}><Icon className="h-3 w-3 stroke-[2.5]" /></span>
                        <span className="min-w-0 flex-1 break-words"><span className="font-semibold text-slate-900">{label}:</span> <span className="text-slate-700">{x.text}</span></span>
                      </li>
                    );
                  })}
                </ol>
              )}
            </div>
          );
        })}
        {report.notes.length > 0 && (
          <div>
            <button type="button" onClick={() => setNotes(x => !x)} aria-expanded={notes} className="flex w-full items-center gap-1.5 px-4 py-2 text-left text-xs text-slate-500 hover:bg-slate-50">
              {notes ? <ChevronDown className="h-3.5 w-3.5" /> : <ChevronRight className="h-3.5 w-3.5" />}
              {report.notes.length} notes read from the brief (descriptions and guidance; nothing to change)
            </button>
            {notes && <ul className="space-y-1 px-4 pb-3 text-xs text-slate-600">{report.notes.map((n, i) => <li key={i} className="flex gap-2"><Info className="mt-0.5 h-3 w-3 shrink-0 text-slate-400" />{n}</li>)}</ul>}
          </div>
        )}
      </div>
      <div className="flex flex-wrap items-center gap-2 border-t border-slate-100 bg-slate-50/70 p-3">
        {report.pages.length > 0 && <Btn size="sm" variant="primary" onClick={viewReport}><LayoutDashboard className="h-3.5 w-3.5" />Open the report</Btn>}
        <Btn size="sm" onClick={() => exportPowerBiFile()}><Download className="h-3.5 w-3.5" />Export to Power BI (.pbix)</Btn>
      </div>
    </div>
  );
}
