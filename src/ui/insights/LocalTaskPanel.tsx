import { useState } from 'react';
import { useStore } from '../../store/store';
import { interpret, resume, explain, type Interpretation, type Choice, type Clarification } from '../../engine/interpret';
import { applyLearning } from '../../engine/definitions';
import { workbookContext } from '../../engine/taskPlan/context';
import { executeTaskPlan } from '../../engine/taskPlan/execute';
import type { TaskRun, TaskStep, WorkbookContext } from '../../engine/taskPlan/contracts';
import type { Workbook } from '../../engine/types';
import { describeAction } from '../../engine/prepBrief';
import { Btn } from '../common';

function stepText(s: TaskStep): string {
  if (s.kind === 'prepare') return describeAction(s.action);
  if ('query' in s) return `${s.kind === 'chart' ? `Chart (${s.chartType ?? 'bar'})` : 'Answer'}: ${s.title ?? s.query.table}`;
  if (s.kind === 'verify') return `Check every row of ${s.actual} in ${s.table} against its formula`;
  return `Profile ${'table' in s ? s.table : ''}: blanks and duplicate rows`;
}

/** Understand → check → act: the reading is shown first, questions are asked back, then it runs as one undo step. */
export function LocalTaskPanel({ initial }: { initial?: string }) {
  const [text, setText] = useState(initial ?? '');
  const [proposal, setProposal] = useState<{ read: Interpretation; context: WorkbookContext; workbook: Workbook } | null>(null);
  const [result, setResult] = useState<TaskRun | null>(null);
  const [error, setError] = useState('');
  const [busy, setBusy] = useState(false);
  const [undone, setUndone] = useState(false);
  // the last request that ran, so "now only Enterprise" carries on from it
  const [previous, setPrevious] = useState<Interpretation | undefined>(undefined);
  const [remembered, setRemembered] = useState<string[]>([]);
  const preview = (request = text) => {
    setError(''); setResult(null); setProposal(null); setUndone(false);
    try {
      const state = useStore.getState(), context = workbookContext(state.model);
      setProposal({ read: interpret(request, state.model, context, { previous }), context, workbook: state.wb });
    } catch (e) { setError((e as Error).message); }
  };
  const choose = (q: Clarification, c: Choice) => {
    if (!proposal) return;
    const next = resume(text, proposal.read, q, c);
    setText(next); preview(next);
  };
  // a correction is kept only when the person asks for it, and can be changed in Definitions
  const remember = (c: Choice) => {
    if (!c.learn) return;
    try {
      useStore.getState().commit('Remember definition', wb => applyLearning(wb, c.learn!));
      setRemembered(r => [...r, c.learn!.note]);
    } catch (e) { setError((e as Error).message); }
  };
  const apply = async () => {
    if (!proposal) return;
    setBusy(true); setError('');
    try { setResult(await executeTaskPlan(proposal.read.plan, proposal.context, { workbook: proposal.workbook })); setPrevious(proposal.read); setProposal(null); }
    catch (e) { setError((e as Error).message); }
    finally { setBusy(false); }
  };
  const undo = () => { useStore.getState().undo(); setUndone(true); };
  const plan = proposal?.read.plan;
  const why = proposal && !proposal.read.clarifications.length ? explain(proposal.read, useStore.getState().model) : null;
  return <div className="space-y-3 text-sm">
    <p>Requests are understood inside MeeBI. No AI service, model download or API key is used. MeeBI shows what it understood and asks when a word could mean more than one thing. Nothing changes until you run the plan, and the whole run is one undo step.</p>
    <textarea aria-label="Instructions" className="min-h-32 w-full rounded border p-3" value={text} disabled={busy} onChange={e => { setText(e.target.value); setProposal(null); }} placeholder="Load Orders; rename table Sales. Set Revenue to Decimal. Total sales by region as a bar chart." />
    <Btn onClick={() => preview()} disabled={busy || !text.trim()}>Preview</Btn>
    {error && <p role="alert">{error}</p>}
    {remembered.length > 0 && <p className="text-emerald-700">Remembered: {remembered.join(' ')} You can change or remove this under Definitions.</p>}
    {proposal && plan && <div className="space-y-2">
      <div>
        <p className="text-xs font-semibold uppercase tracking-wide text-slate-600">What MeeBI understood</p>
        <ul className="mt-1 space-y-1">{proposal.read.readings.map((r, i) => <li key={i}><span className="text-slate-500">{r.said}</span>{' → '}{r.meaning}</li>)}</ul>
      </div>
      {proposal.read.clarifications.map((q, i) => <div key={i} className="rounded bg-amber-50 p-2">
        <p>{q.question}</p>
        {q.choices.length > 0 && <div className="mt-1 flex flex-wrap gap-1">{q.choices.map((c, j) => <span key={j} className="inline-flex gap-0.5">
          <Btn size="sm" variant="ghost" onClick={() => choose(q, c)}>{c.label}</Btn>
          {c.learn && !remembered.includes(c.learn.note) && <Btn size="sm" variant="ghost" title={`Remember: ${c.learn.note}`} onClick={() => { remember(c); choose(q, c); }}>and remember</Btn>}
        </span>)}</div>}
      </div>)}
      {!proposal.read.clarifications.length && <>
        <p className="text-xs font-semibold uppercase tracking-wide text-slate-600">Plan</p>
        <ol className="list-decimal space-y-0.5 pl-5">{plan.steps.map(s => <li key={s.id}>{stepText(s)}</li>)}</ol>
        {why && <div className="space-y-0.5 text-slate-600">
          {why.tables.length > 0 && <p>Tables: {why.tables.join(', ')}{why.columns.length ? `. Columns: ${why.columns.join(', ')}` : ''}.</p>}
          {why.rows.map((r, i) => <p key={i}>Rows used: {r.inScope.toLocaleString('en-US')} of {r.total.toLocaleString('en-US')}.</p>)}
          {why.definitions.map((d, i) => <p key={`d${i}`}>Definition used: {d}</p>)}
          {why.assumptions.map((a, i) => <p key={`a${i}`}>Assumed: {a}</p>)}
          <p>{why.changes ? 'Applying changes the workbook as one undo step.' : 'Applying only answers; the workbook does not change.'}</p>
        </div>}
        <Btn disabled={busy || !plan.steps.length} onClick={() => void apply()}>Apply</Btn>
      </>}
    </div>}
    {result && <div aria-live="polite" className="space-y-1">
      {result.outcomes.map(o => <div key={o.id}><p>{o.status}: {o.detail}</p>{o.evidence?.map((e, i) => <p key={i} className="pl-3 text-slate-600">{e}</p>)}</div>)}
      {result.changed && (undone ? <p className="text-emerald-700">Undone. The workbook is back as it was.</p> : <Btn size="sm" variant="ghost" onClick={undo}>Undo this run</Btn>)}
    </div>}
  </div>;
}
