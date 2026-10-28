// Automate > Automations: every automation in the workbook with an on/off switch, its last run
// and a Run now button, a box to make a new one in plain English, and the log of recent runs.

import { useMemo, useState } from 'react';
import { Play, Trash2, ShieldCheck, Zap } from 'lucide-react';
import { useStore } from '../../store/store';
import { Modal, Btn, cx, dateStamp } from '../common';
import { describeAutomation, refreshesData } from '../../engine/automation';
import { translateMore } from '../../macros/more-english';
import { runMacro } from '../../macros/runtime';
import { useAutomationLog, runAutomation, setAutomationEnabled, deleteAutomation } from '../../macros/automate';
import { automationsWaiting, allowAutomations } from '../../macros/automationWatch';
import { askConfirm } from '../ask';

const EXAMPLES = [
  'when Status changes to Done, copy the row to Archive',
  'when the workbook opens, send me a reminder to check the numbers',
  'every 30 minutes, export a csv',
  'add a button called Archive done that copies rows where Status is Done to Archive',
];

export function AutomationsDialog({ onClose }: { onClose: () => void }) {
  const list = useStore(s => s.wb.automations) ?? [];
  const wb = useStore(s => s.wb);
  const log = useAutomationLog(s => s.entries);
  const [text, setText] = useState('');
  const [busy, setBusy] = useState(false);
  const plan = useMemo(() => (text.trim() ? translateMore(text) : null), [text]);
  const waiting = automationsWaiting(wb);

  const make = async () => {
    if (!plan?.steps.length) return;
    setBusy(true);
    try {
      const r = await runMacro({ name: 'New automation', code: plan.code }, { typed: true });
      if (!r.ok) useStore.getState().toast(r.error ?? 'That automation could not be made', 'error');
      else setText('');
    } finally { setBusy(false); }
  };
  const runNow = async (id: string) => {
    const a = useStore.getState().wb.automations?.find(x => x.id === id);
    if (!a) return;
    const r = await runAutomation(a, { reason: 'Run by hand' });
    useStore.getState().toast(r.message, r.ok ? 'success' : 'error');
  };

  return (
    <Modal title="Automations" onClose={onClose} width={760}>
      {waiting && (
        <div className="mb-3 flex flex-wrap items-center gap-2 rounded-md border border-amber-300 bg-amber-50 px-3 py-2 text-sm text-amber-900">
          <ShieldCheck className="h-4 w-4" aria-hidden />
          <span className="flex-1">This workbook came with automations. They wait until you allow them, since someone else may have made them.</span>
          <Btn size="sm" variant="primary" onClick={() => allowAutomations()}>Allow them</Btn>
        </div>
      )}
      <label className="mb-1 block text-xs font-semibold uppercase tracking-wide text-slate-500" htmlFor="auto-english">Say what should happen</label>
      <div className="mb-1 flex gap-2">
        <input id="auto-english" value={text} onChange={e => setText(e.target.value)} onKeyDown={e => { if (e.key === 'Enter') void make(); }}
          placeholder={EXAMPLES[0]} className="h-9 flex-1 rounded-md border border-slate-300 px-2 text-sm focus:outline-none focus:ring-2 focus:ring-blue-500/40" />
        <Btn variant="primary" disabled={!plan?.steps.length || busy} onClick={() => void make()}><Zap className="h-3.5 w-3.5" />Make it</Btn>
      </div>
      <p className="mb-4 min-h-[1.25rem] text-xs text-slate-500" aria-live="polite">
        {text.trim() ? (plan?.steps.length ? plan.steps.map(s => s.say).join('. ') : plan?.problems[0] ?? 'I did not follow that. Start with when, every, or add a button.') : <>Try: {EXAMPLES.slice(1).map((e, i) => <button key={i} type="button" className="mr-2 underline decoration-dotted hover:text-blue-700" onClick={() => setText(e)}>{e}</button>)}</>}
      </p>

      <p className="mb-4 rounded-md bg-slate-50 px-3 py-2 text-xs text-slate-600">Automations run only while this workbook is open in MeeBI. Timers do not run, and missed runs are not made up, after the tab or app is closed.</p>
      <h3 className="mb-1 text-sm font-semibold text-slate-800">In this workbook</h3>
      {!list.length && <p className="mb-4 rounded-md border border-slate-200 px-3 py-4 text-center text-sm text-slate-500">No automations yet.</p>}
      <ul className="mb-4 divide-y divide-slate-100 rounded-md border border-slate-200">
        {list.map(a => (
          <li key={a.id} className="flex flex-wrap items-center gap-3 px-3 py-2 text-sm">
            <label className="flex items-center gap-2">
              <input type="checkbox" checked={a.enabled} onChange={e => setAutomationEnabled(a.id, e.target.checked)} aria-label={`${a.name} on`} className="h-4 w-4 accent-blue-600" />
              <span className="sr-only">On</span>
            </label>
            <div className="min-w-0 flex-1">
              <div className={cx('font-medium', !a.enabled && 'text-slate-400')}>{a.name}</div>
              <div className="text-xs text-slate-500">{describeAutomation(a)}{refreshesData(a) ? ' It refreshes data because you asked it to.' : ''}</div>
              <div className="text-xs text-slate-400">{a.lastRun ? `Last run ${dateStamp(a.lastRun)}${a.lastResult ? `: ${a.lastResult}` : ''}` : 'Not run yet'}</div>
            </div>
            <Btn size="sm" onClick={() => void runNow(a.id)} title="Run it now"><Play className="h-3.5 w-3.5" />Run now</Btn>
            <Btn size="sm" variant="ghost" aria-label={`Delete ${a.name}`} title="Delete" onClick={async () => { if (await askConfirm(`Delete the automation "${a.name}"?`)) deleteAutomation(a.id); }}><Trash2 className="h-3.5 w-3.5" /></Btn>
          </li>
        ))}
      </ul>

      <h3 className="mb-1 text-sm font-semibold text-slate-800">Run log</h3>
      <ol className="max-h-48 overflow-auto rounded-md border border-slate-200 text-xs" aria-label="Run log">
        {!log.length && <li className="px-3 py-2 text-slate-500">Runs since MeeBI opened show here.</li>}
        {log.map(e => (
          <li key={e.id} className={cx('border-b border-slate-100 px-3 py-1.5', e.ok ? 'text-slate-600' : 'text-red-700')}>
            <span className="mr-2 font-mono text-slate-400">{dateStamp(e.at)}</span><span className="font-medium">{e.name}</span>: {e.message}
          </li>
        ))}
      </ol>
    </Modal>
  );
}
