import { useState } from 'react';
import { useStore } from '../../store/store';
import { compileLocalTasks } from '../../engine/localTaskPlan';
import { workbookContext } from '../../engine/taskPlan/context';
import { executeTaskPlan } from '../../engine/taskPlan/execute';
import type { TaskPlan, TaskRun, WorkbookContext } from '../../engine/taskPlan/contracts';
import type { Workbook } from '../../engine/types';
import { describeAction } from '../../engine/prepBrief';
import { Btn } from '../common';

export function LocalTaskPanel({ initial }: { initial?: string }) {
  const [text, setText] = useState(initial ?? '');
  const [proposal, setProposal] = useState<{ plan: TaskPlan; context: WorkbookContext; workbook: Workbook } | null>(null);
  const [result, setResult] = useState<TaskRun | null>(null);
  const [error, setError] = useState('');
  const [busy, setBusy] = useState(false);
  const preview = () => {
    setError(''); setResult(null); setProposal(null);
    try { const state = useStore.getState(), context = workbookContext(state.model); setProposal({ plan: compileLocalTasks(text, context), context, workbook: state.wb }); }
    catch (e) { setError((e as Error).message); }
  };
  const apply = async () => {
    if (!proposal) return;
    setBusy(true); setError('');
    try { setResult(await executeTaskPlan(proposal.plan, proposal.context, { workbook: proposal.workbook })); setProposal(null); }
    catch (e) { setError((e as Error).message); }
    finally { setBusy(false); }
  };
  return <div className="space-y-3 text-sm">
    <p>Preparation tasks are interpreted inside MeeBI. No AI service, model download or API key is used. Unsupported instructions pause the whole plan. Use Ask for questions and charts.</p>
    <textarea aria-label="Preparation instructions" className="min-h-32 w-full rounded border p-3" value={text} disabled={busy} onChange={e => { setText(e.target.value); setProposal(null); }} placeholder="Load Orders; rename table Sales. Set Revenue to Decimal." />
    <Btn onClick={preview} disabled={busy || !text.trim()}>Preview task plan</Btn>
    {error && <p role="alert">{error}</p>}
    {proposal && <div className="space-y-2">
      {proposal.plan.clarifications.map((q, i) => <p key={i} className="rounded bg-amber-50 p-2">{q}</p>)}
      {proposal.plan.steps.map(s => <p key={s.id}>{s.id}: {s.kind === 'prepare' ? describeAction(s.action) : s.kind}</p>)}
      {!proposal.plan.clarifications.length && <Btn disabled={busy} onClick={() => void apply()}>Run reviewed plan</Btn>}
    </div>}
    {result && <div aria-live="polite">{result.outcomes.map(o => <div key={o.id}><p>{o.status}: {o.detail}</p>{o.evidence?.map((e, i) => <p key={i}>{e}</p>)}</div>)}</div>}
  </div>;
}
