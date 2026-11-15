// The Autopilot button with its sheet picker (the arrow beside it), and the question Autopilot
// asks when the workbook leaves something to decide (copies of a sheet, a list linked to
// nothing). Both show what Autopilot read: which sheets are data, lookups or a calendar, and
// the pages it is about to build, so a 40-sheet workbook gets a handful of pages, not 160.

import { useMemo, useRef, useState } from 'react';
import { ChevronDown, Rocket, Check } from 'lucide-react';
import { useStore } from '../../store/store';
import { Modal, Btn, Popover, cx, type AnchorRect } from '../common';
import { readWorkbook, planPilotPages, type SheetRole, type PilotAnswers, type WorkbookReading } from '../../engine/autopilotPlan';
import { autopilot } from './Automation';

const ROLE_LABEL: Record<SheetRole, string> = { fact: 'Data', lookup: 'Lookup', calendar: 'Calendar', reference: 'List', copy: 'Copy' };
const ROLE_TONE: Record<SheetRole, string> = {
  fact: 'bg-blue-50 text-blue-700 ring-blue-200', lookup: 'bg-violet-50 text-violet-700 ring-violet-200', calendar: 'bg-emerald-50 text-emerald-700 ring-emerald-200',
  reference: 'bg-amber-50 text-amber-800 ring-amber-200', copy: 'bg-slate-100 text-slate-600 ring-slate-200',
};

const PLURAL: Record<SheetRole, [string, string]> = { fact: ['data sheet', 'data sheets'], lookup: ['lookup', 'lookups'], calendar: ['calendar', 'calendars'], reference: ['unlinked list', 'unlinked lists'], copy: ['copy', 'copies'] };

/** Sheets left out of Autopilot, per workbook (all sheets are in by default). */
const leftOut = new Map<string, Set<string>>();
export const autopilotSheets = (wbId: string, sheetIds: string[]) => sheetIds.filter(id => !leftOut.get(wbId)?.has(id));

/** Sheets that can be analysed: visible, with something on them. */
function dataSheets() {
  const { wb } = useStore.getState();
  return wb.sheets.filter(s => !s.hidden && (wb.tables.some(t => t.sheetId === s.id) || s.rows.some(r => r?.some(v => v !== null && v !== undefined && v !== ''))));
}

/** "Clean & build dashboards", with an arrow that picks the sheets to include. */
export function AutopilotSplitTile() {
  const arrow = useRef<HTMLButtonElement>(null);
  const [anchor, setAnchor] = useState<AnchorRect | null>(null);
  const run = () => {
    const { wb } = useStore.getState();
    void autopilot({ sheetIds: autopilotSheets(wb.id, dataSheets().map(s => s.id)) });
  };
  const n = useStore(s => s.wb.sheets.length);
  const wbId = useStore(s => s.wb.id);
  const out = leftOut.get(wbId)?.size ?? 0;
  return (
    <span className="mx-0.5 flex h-[30px] shrink-0 items-stretch overflow-hidden rounded-md text-xs font-medium text-violet-700 ring-1 ring-violet-200">
      <button type="button" onClick={run} title="Autopilot: read the workbook, clean the data, build dashboards and show what stands out" aria-label="Autopilot: clean the data, build dashboards and show what stands out"
        className="flex items-center gap-1.5 whitespace-nowrap bg-violet-50 px-2.5 hover:bg-violet-100">
        <Rocket className="h-4 w-4" /><span>Clean & build dashboards</span>
        {out > 0 && <span className="rounded bg-violet-200/70 px-1 text-[10px]">{Math.max(0, n - out)} sheets</span>}
      </button>
      <button ref={arrow} type="button" aria-haspopup="dialog" aria-expanded={!!anchor} title="Choose the sheets Autopilot uses" aria-label="Choose the sheets Autopilot uses"
        onClick={() => { if (anchor) { setAnchor(null); return; } const r = arrow.current!.getBoundingClientRect(); setAnchor({ left: r.left, right: r.right, top: r.top, bottom: r.bottom }); }}
        className="flex items-center border-l border-violet-200 bg-violet-50 px-1 hover:bg-violet-100">
        <ChevronDown className="h-3.5 w-3.5" />
      </button>
      {anchor && <Popover anchor={anchor} onClose={() => setAnchor(null)} ignore={arrow} className="w-[340px] p-0"><SheetPicker onDone={() => setAnchor(null)} /></Popover>}
    </span>
  );
}

function SheetPicker({ onDone }: { onDone: () => void }) {
  const wb = useStore(s => s.wb);
  const model = useStore(s => s.model);
  const sheets = useMemo(() => dataSheets(), [wb.sheets]); // eslint-disable-line react-hooks/exhaustive-deps
  const [off, setOff] = useState<Set<string>>(() => new Set(leftOut.get(wb.id) ?? []));
  // roles only for sheets that already have a table (reading them is quick: profiles are kept per sheet)
  const roles = useMemo(() => {
    try { return new Map(readWorkbook(wb, model).sheets.map(s => [s.sheetId, s])); } catch { return new Map(); }
  }, [wb, model]);
  const on = sheets.filter(s => !off.has(s.id));
  const save = (next: Set<string>) => { setOff(next); leftOut.set(wb.id, next); };
  const toggle = (id: string) => { const next = new Set(off); if (next.has(id)) next.delete(id); else next.add(id); save(next); };
  return (
    <div className="flex max-h-[70vh] flex-col">
      <div className="flex items-center justify-between border-b border-slate-100 px-3 py-2">
        <div className="text-[13px] font-semibold text-slate-800">Sheets to use</div>
        <div className="flex gap-2 text-[11px]">
          <button type="button" className="text-blue-600 hover:underline" onClick={() => save(new Set())}>All</button>
          <button type="button" className="text-blue-600 hover:underline" onClick={() => save(new Set(sheets.map(s => s.id)))}>None</button>
          <button type="button" className="text-blue-600 hover:underline" title="Only the sheets with data to chart: lookups, calendars and copies stay out" onClick={() => save(new Set(sheets.filter(s => { const r = roles.get(s.id)?.role; return r && r !== 'fact'; }).map(s => s.id)))}>Data only</button>
        </div>
      </div>
      <div className="min-h-0 flex-1 overflow-y-auto py-1" role="group" aria-label="Sheets to use">
        {sheets.map(s => {
          const r = roles.get(s.id);
          return (
            <label key={s.id} className="flex cursor-pointer items-center gap-2 px-3 py-1 text-[13px] hover:bg-slate-50" title={r?.why}>
              <input type="checkbox" checked={!off.has(s.id)} onChange={() => toggle(s.id)} className="h-3.5 w-3.5 rounded border-slate-300 accent-violet-600" />
              <span className="min-w-0 flex-1 truncate text-slate-700">{s.name}</span>
              {r && <span className={cx('shrink-0 rounded px-1.5 text-[10px] ring-1', ROLE_TONE[r.role as SheetRole])}>{ROLE_LABEL[r.role as SheetRole]}</span>}
            </label>
          );
        })}
      </div>
      <div className="flex items-center justify-between gap-2 border-t border-slate-100 px-3 py-2">
        <span className="text-[11px] text-slate-500">{on.length} of {sheets.length} sheets</span>
        <Btn size="sm" variant="primary" disabled={!on.length} onClick={() => { onDone(); void autopilot({ sheetIds: on.map(s => s.id) }); }}><Rocket className="h-3.5 w-3.5" />Build with {on.length} sheet{on.length === 1 ? '' : 's'}</Btn>
      </div>
    </div>
  );
}

/** Asks what the workbook leaves open, shows the plan, then builds. */
export function AutopilotAskDialog({ onClose, sheetIds }: { onClose: () => void; sheetIds?: string[] }) {
  const wb = useStore(s => s.wb);
  const model = useStore(s => s.model);
  const reading: WorkbookReading = useMemo(() => readWorkbook(wb, model, sheetIds), [wb, model, sheetIds]);
  const [answers, setAnswers] = useState<PilotAnswers>(() => Object.fromEntries(reading.questions.map(q => [q.id, q.recommended])));
  const { pages, leftOut } = useMemo(() => planPilotPages(reading, answers), [reading, answers]);
  const count = (r: SheetRole) => reading.sheets.filter(s => s.role === r).length;
  const kinds = (['fact', 'lookup', 'calendar', 'reference', 'copy'] as SheetRole[]).filter(count);
  const build = () => { onClose(); void autopilot({ sheetIds, answers }); };
  return (
    <Modal title={reading.questions.length ? 'Autopilot: a few things to check' : 'Autopilot: the plan'} onClose={onClose} width={620}
      footer={<><Btn onClick={onClose}>Cancel</Btn><Btn variant="primary" onClick={build}><Rocket className="h-4 w-4" />Build {pages.length} page{pages.length === 1 ? '' : 's'}</Btn></>}>
      <div className="space-y-4 text-sm">
        <div className="text-slate-600">
          Read {reading.sheets.length} sheet{reading.sheets.length === 1 ? '' : 's'}: {kinds.map(r => `${count(r)} ${PLURAL[r][count(r) === 1 ? 0 : 1]}`).join(', ')}.
          {count('lookup') + count('calendar') > 0 && ' Lookups and the calendar get no pages of their own: their columns split the charts of the data they describe.'}
        </div>
        {reading.questions.map(q => (
          <fieldset key={q.id} className="rounded-lg border border-slate-200 p-3">
            <legend className="px-1 text-[13px] font-semibold text-slate-800">{q.text}</legend>
            <p className="mb-2 text-[12px] text-slate-500">{q.detail}</p>
            <div className="space-y-1.5">
              {q.options.map(o => (
                <label key={o.id} className={cx('flex cursor-pointer gap-2 rounded-md p-2 ring-1', answers[q.id] === o.id ? 'bg-violet-50 ring-violet-300' : 'ring-slate-200 hover:bg-slate-50')}>
                  <input type="radio" name={q.id} checked={answers[q.id] === o.id} onChange={() => setAnswers(a => ({ ...a, [q.id]: o.id }))} className="mt-0.5 accent-violet-600" />
                  <span><span className="font-medium text-slate-800">{o.label}{o.id === q.recommended && <span className="ml-1.5 text-[11px] font-normal text-violet-700">recommended</span>}</span><span className="block text-[12px] text-slate-500">{o.detail}</span></span>
                </label>
              ))}
            </div>
          </fieldset>
        ))}
        <div>
          <div className="mb-1 text-[12px] font-semibold uppercase tracking-wide text-slate-500">Pages it will build</div>
          <ul className="space-y-0.5 text-[13px] text-slate-700">
            {pages.map(p => <li key={p.title} className="flex items-center gap-1.5"><Check className="h-3.5 w-3.5 text-emerald-600" />{p.title}</li>)}
          </ul>
          {leftOut.length > 0 && <p className="mt-2 text-[12px] text-amber-700">No room for {leftOut.slice(0, 4).join(', ')}{leftOut.length > 4 ? ` and ${leftOut.length - 4} more` : ''} in {pages.length} pages. Untick other sheets with the arrow beside the button to build them instead.</p>}
        </div>
      </div>
    </Modal>
  );
}
