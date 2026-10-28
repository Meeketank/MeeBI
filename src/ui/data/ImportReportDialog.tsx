import { useState } from 'react';
import { FileCheck2, Copy, Download, ChevronRight } from 'lucide-react';
import { useStore } from '../../store/store';
import { Modal, Btn, cx } from '../common';
import { summarize, reportToMarkdown, STATUS_LABEL, type CompatStatus, type AreaSummary } from '../../io/compat';
import { downloadBlob } from '../../io/exporter';

const TONE: Record<CompatStatus, string> = {
  preserved: 'bg-emerald-50 text-emerald-700 dark:bg-emerald-900/30 dark:text-emerald-300',
  changed: 'bg-amber-50 text-amber-700 dark:bg-amber-900/30 dark:text-amber-300',
  unsupported: 'bg-red-50 text-red-700 dark:bg-red-900/30 dark:text-red-300',
  skipped: 'bg-slate-100 text-slate-600 dark:bg-slate-800 dark:text-slate-300',
};
const VERDICT: Record<AreaSummary['verdict'], { text: string; cls: string }> = {
  kept: { text: 'Kept', cls: 'text-emerald-700 dark:text-emerald-300' },
  changed: { text: 'Kept with changes', cls: 'text-amber-700 dark:text-amber-300' },
  partial: { text: 'Partly kept', cls: 'text-red-700 dark:text-red-300' },
};

/** What each imported file kept: per area, what came in as it was, changed, isn't supported or was left out. */
export function ImportReportDialog({ onClose, id }: { onClose: () => void; id?: string }) {
  const reports = useStore(s => s.wb.importReports) ?? [];
  const [pick, setPick] = useState(id ?? reports[reports.length - 1]?.id);
  const report = reports.find(r => r.id === pick) ?? reports[reports.length - 1];
  const areas = report ? summarize(report) : [];
  // areas that need a look start open
  const [open, setOpen] = useState<Set<string>>(() => new Set(areas.filter(a => a.verdict !== 'kept').map(a => a.area)));
  const toggle = (a: string) => setOpen(o => { const n = new Set(o); if (n.has(a)) n.delete(a); else n.add(a); return n; });
  const fc = report?.formulaCheck;

  const copy = async () => {
    if (!report) return;
    try { await navigator.clipboard.writeText(reportToMarkdown(report)); useStore.getState().toast('Copied the report as text.', 'success'); }
    catch { useStore.getState().toast('The clipboard is not available here; use Download instead.', 'error'); }
  };
  const download = () => {
    if (!report) return;
    const name = `${report.file.replace(/\.[^.]+$/, '') || 'import'} - import report.md`;
    downloadBlob(new Blob([reportToMarkdown(report)], { type: 'text/markdown' }), name);
  };

  return (
    <Modal title={<span className="flex items-center gap-2"><FileCheck2 className="h-4 w-4 text-blue-600" />What the file kept</span>} onClose={onClose} width={680}
      footer={<>{report && <><Btn className="mr-auto" onClick={() => { void copy(); }}><Copy className="h-3.5 w-3.5" />Copy as text</Btn><Btn onClick={download}><Download className="h-3.5 w-3.5" />Download</Btn></>}<Btn variant="primary" onClick={onClose}>Close</Btn></>}>
      {!report ? (
        <p className="text-sm text-slate-600 dark:text-slate-300">No file has been opened or imported into this workbook yet. Open an Excel, OpenDocument or CSV file and its report shows here.</p>
      ) : (
        <div className="space-y-3 text-sm">
          {reports.length > 1 && (
            <label className="flex items-center gap-2 text-xs text-slate-600 dark:text-slate-300">File
              <select aria-label="Imported file" className="rounded border border-slate-300 bg-white px-2 py-1 text-xs dark:border-slate-600 dark:bg-slate-800" value={report.id} onChange={e => setPick(e.target.value)}>
                {[...reports].reverse().map(r => <option key={r.id} value={r.id}>{r.file || 'Imported file'} · {new Date(r.at).toLocaleString()}</option>)}
              </select>
            </label>
          )}
          <p className="text-slate-600 dark:text-slate-300">
            <b className="text-slate-800 dark:text-slate-100">{report.file || 'Imported file'}</b>: {report.format.toUpperCase()}, {report.sheets} sheet{report.sheets === 1 ? '' : 's'}, opened {new Date(report.at).toLocaleString()}.
            {fc && fc.checked > 0 && <> MeeBI worked out <b>{fc.checked.toLocaleString()}</b> formula{fc.checked === 1 ? '' : 's'}: <b className={fc.matched === fc.checked ? 'text-emerald-700 dark:text-emerald-300' : 'text-amber-700 dark:text-amber-300'}>{fc.matched === fc.checked ? 'all match' : `${fc.matched.toLocaleString()} match`}</b> the values Excel saved.</>}
          </p>
          <div className="divide-y divide-slate-200 rounded-md border border-slate-200 dark:divide-slate-700 dark:border-slate-700">
            {areas.map(a => (
              <div key={a.area}>
                <button type="button" aria-expanded={open.has(a.area)} onClick={() => toggle(a.area)} className="flex w-full items-center gap-2 px-3 py-2 text-left hover:bg-slate-50 dark:hover:bg-slate-800/60">
                  <ChevronRight className={cx('h-3.5 w-3.5 shrink-0 text-slate-400 transition-transform', open.has(a.area) && 'rotate-90')} />
                  <span className="flex-1 font-medium text-slate-800 dark:text-slate-100">{a.label}</span>
                  <span className={cx('text-xs font-medium', VERDICT[a.verdict].cls)}>{VERDICT[a.verdict].text}</span>
                  <span className="ml-2 hidden gap-1 sm:flex">
                    {(Object.keys(a.counts) as CompatStatus[]).filter(st => a.counts[st]).map(st => <span key={st} className={cx('rounded px-1.5 py-0.5 text-[11px]', TONE[st])} title={STATUS_LABEL[st]}>{STATUS_LABEL[st]} {a.counts[st].toLocaleString()}</span>)}
                  </span>
                </button>
                {open.has(a.area) && (
                  <ul className="space-y-1.5 px-3 pb-3 pl-8">
                    {a.items.map((i, k) => (
                      <li key={k} className="text-xs">
                        <span className={cx('mr-1.5 rounded px-1.5 py-0.5 font-medium', TONE[i.status])}>{STATUS_LABEL[i.status]}</span>
                        <span className="font-medium text-slate-800 dark:text-slate-100">{i.label}</span>
                        {i.count !== undefined && <span className="text-slate-500"> ({i.count.toLocaleString()})</span>}
                        {i.detail && <span className="text-slate-600 dark:text-slate-300">. {i.detail}</span>}
                        {!!i.where?.length && <div className="mt-0.5 truncate text-slate-500" title={i.where.join('\n')}>{i.where.slice(0, 6).join(' · ')}{i.where.length > 6 ? ` and ${i.where.length - 6} more` : ''}</div>}
                      </li>
                    ))}
                  </ul>
                )}
              </div>
            ))}
          </div>
          <p className="text-xs text-slate-500">Kept: came in as it was. Changed: came in, but differently. Not supported: in the file, but MeeBI can't do it. Left out: not brought in.</p>
        </div>
      )}
    </Modal>
  );
}
