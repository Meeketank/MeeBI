// The report of a data preparation brief: one line per step, marked done, already so, checked,
// noted or not done (with the reason), and buttons to view the dashboard, export to Power BI (.pbix) or put on report page.

import { useState } from 'react';
import { FileText, CheckCircle2, Check, AlertCircle, Info, LayoutDashboard, Download } from 'lucide-react';
import { Btn, cx } from '../common';
import { useStore } from '../../store/store';
import { addPrepToReport, PREP_TITLE } from '../../store/prepBrief';
import { exportPowerBiFile } from '../shell/fileActions';

const STATUS_ICONS: [RegExp, typeof CheckCircle2, string][] = [
  [/^\d+\.\s+Done:/, CheckCircle2, 'text-emerald-600 bg-emerald-50'],
  [/^\d+\.\s+Already so:/, Check, 'text-slate-500 bg-slate-50'],
  [/^\d+\.\s+Checked:/, CheckCircle2, 'text-blue-600 bg-blue-50'],
  [/^\d+\.\s+Noted:/, Info, 'text-slate-400 bg-slate-50'],
  [/^\d+\.\s+Not done:/, AlertCircle, 'text-red-600 bg-red-50'],
  [/^\d+\.\s+Blocked:/, AlertCircle, 'text-amber-600 bg-amber-50'],
  [/^\d+\.\s+Needs your answer:/, Info, 'text-violet-600 bg-violet-50'],
];

/** True for the output of wb.prepare (the first line is the report's heading). */
export const isPrepOutput = (lines: string[]) => lines.length > 1 && lines[0].startsWith(`${PREP_TITLE}:`);

export function PrepReportView({ lines }: { lines: string[] }) {
  const [placed, setPlaced] = useState<string | null>(() => lines.some(l => /^The report is on the page /.test(l)) ? 'yes' : null);

  const viewReport = () => {
    const s = useStore.getState();
    s.setView('report');
    if (s.wb.reports.length) {
      const rep = s.wb.reports[0];
      s.setActiveReport(rep.id);
      // If Executive Overview exists, make it active
      const execIdx = rep.pages.findIndex(p => p.name === 'Executive Overview');
      if (execIdx >= 0) {
        s.updateReport(rep.id, r => ({ ...r, activePageIndex: execIdx }), 'View Executive Overview');
      }
    }
  };

  return (
    <div className="mt-2.5 overflow-hidden rounded-xl border border-slate-200 bg-white shadow-sm">
      <div className="flex items-center justify-between border-b border-slate-100 bg-gradient-to-r from-emerald-50/70 to-blue-50/50 px-4 py-2.5">
        <div className="flex items-center gap-2">
          <span className="flex h-5 w-5 items-center justify-center rounded-full bg-emerald-600 text-white">
            <Check className="h-3.5 w-3.5 stroke-[3]" />
          </span>
          <span className="font-semibold text-slate-800 text-sm">{lines[0]}</span>
        </div>
        <span className="rounded-full bg-emerald-100 px-2.5 py-0.5 text-[11px] font-semibold text-emerald-800">
          Ready
        </span>
      </div>

      <ol className="max-h-72 space-y-1.5 overflow-auto p-3.5 divide-y divide-slate-100/60">
        {lines.slice(1).map((l, i) => {
          const m = /^(\d+\.\s+)([^:]+:)\s*(.*)$/.exec(l);
          const iconEntry = STATUS_ICONS.find(([re]) => re.test(l));
          const IconComponent = iconEntry ? iconEntry[1] : Check;
          const badgeClass = iconEntry ? iconEntry[2] : 'text-slate-600 bg-slate-50';

          return (
            <li key={i} className="flex items-start gap-2.5 pt-1.5 first:pt-0 leading-5 text-xs">
              <span className={cx('mt-0.5 flex h-4 w-4 shrink-0 items-center justify-center rounded-full p-0.5', badgeClass)}>
                <IconComponent className="h-3 w-3 stroke-[2.5]" />
              </span>
              <div className="min-w-0 flex-1">
                {m ? (
                  <>
                    <span className="font-semibold text-slate-900">{m[2]}</span>{' '}
                    <span className="text-slate-700">{m[3]}</span>
                  </>
                ) : (
                  <span className="text-slate-700">{l}</span>
                )}
              </div>
            </li>
          );
        })}
      </ol>

      <div className="flex flex-wrap items-center gap-2 border-t border-slate-100 bg-slate-50/70 p-3">
        <Btn size="sm" variant="primary" onClick={viewReport}>
          <LayoutDashboard className="h-3.5 w-3.5" />View Dashboards
        </Btn>
        <Btn size="sm" onClick={() => exportPowerBiFile()}>
          <Download className="h-3.5 w-3.5" />Export to Power BI (.pbix)
        </Btn>
        {!placed && (
          <Btn size="sm" variant="ghost" onClick={() => {
            const page = addPrepToReport(lines.filter(l => !/^The report is on the page /.test(l)), true);
            if (page) {
              setPlaced(page);
              useStore.getState().toast(`The data preparation report is on page ${page} as a text box.`, 'success');
            }
          }}>
            <FileText className="h-3.5 w-3.5" />Add to report
          </Btn>
        )}
      </div>
    </div>
  );
}

