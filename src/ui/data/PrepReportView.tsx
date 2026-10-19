// The report of a data preparation brief: one line per step, marked done, already so, checked,
// noted or not done (with the reason), and a button that puts it on a report page as a text box.

import { useState } from 'react';
import { FileText } from 'lucide-react';
import { Btn, cx } from '../common';
import { useStore } from '../../store/store';
import { addPrepToReport, PREP_TITLE } from '../../store/prepBrief';

const TONE: [RegExp, string][] = [
  [/^\d+\.\s+Done:/, 'text-emerald-700'],
  [/^\d+\.\s+Already so:/, 'text-slate-600'],
  [/^\d+\.\s+Checked:/, 'text-blue-700'],
  [/^\d+\.\s+Noted:/, 'text-slate-500'],
  [/^\d+\.\s+Not done:/, 'text-red-700'],
];

/** True for the output of wb.prepare (the first line is the report's heading). */
export const isPrepOutput = (lines: string[]) => lines.length > 1 && lines[0].startsWith(`${PREP_TITLE}:`);

export function PrepReportView({ lines }: { lines: string[] }) {
  const [placed, setPlaced] = useState<string | null>(() => lines.some(l => /^The report is on the page /.test(l)) ? 'yes' : null);
  return (
    <div className="mt-2 rounded border border-slate-200 bg-white p-2 text-xs">
      <div className="mb-1 font-semibold text-slate-800">{lines[0]}</div>
      <ol className="max-h-64 space-y-0.5 overflow-auto">
        {lines.slice(1).map((l, i) => {
          const m = /^(\d+\.\s+)([^:]+:)\s*(.*)$/.exec(l);
          const tone = TONE.find(([re]) => re.test(l))?.[1] ?? 'text-slate-700';
          return <li key={i} className="leading-5">{m ? <><span className="text-slate-400">{m[1]}</span><span className={cx('font-medium', tone)}>{m[2]}</span> <span className="text-slate-700">{m[3]}</span></> : <span className="text-slate-700">{l}</span>}</li>;
        })}
      </ol>
      {!placed && (
        <Btn size="sm" className="mt-2" onClick={() => {
          const page = addPrepToReport(lines.filter(l => !/^The report is on the page /.test(l)), true);
          if (page) { setPlaced(page); useStore.getState().toast(`The data preparation report is on the page ${page} as a text box.`, 'success'); }
        }}><FileText className="h-3.5 w-3.5" />Add to the report as a text box</Btn>
      )}
    </div>
  );
}
