import { aiRequestHeaders } from '../../engine/ai/access';
import { AIAccessControl } from './AIAccessControl';
import { useState } from 'react';
import { useStore } from '../../store/store';
import { interpret, type Interpretation, type Choice } from '../../engine/interpret';
import { workbookContext } from '../../engine/taskPlan/context';
import { executeTaskPlan } from '../../engine/taskPlan/execute';
import type { TaskRun, TaskStep, WorkbookContext } from '../../engine/taskPlan/contracts';
import type { Workbook } from '../../engine/types';
import { describeAction } from '../../engine/prepBrief';
import { Btn } from '../common';
import { proposeAgentTask, explainOutcome } from '../../engine/ai/agent';

function stepText(s: TaskStep): string {
  if (s.kind === 'prepare') return describeAction(s.action);
  if ('query' in s) return `${s.kind === 'chart' ? `Chart (${s.chartType ?? 'bar'})` : 'Answer'}: ${s.title ?? s.query.table}`;
  if (s.kind === 'verify') return `Check every row of ${s.actual} in ${s.table} against its formula`;
  return `Profile ${'table' in s ? s.table : ''}: blanks and duplicate rows`;
}

const words = (s: string) => new Set(s.toLowerCase().match(/[a-z0-9]+/g) ?? []);

/** The request with one sentence said the way the chosen answer says it. */
function withChoice(text: string, reading: Interpretation['readings'], c: Choice): string {
  if (reading.length <= 1) return c.ask;
  const want = words(c.ask);
  let best = reading[0], score = -1;
  for (const r of reading) {
    const have = words(r.said);
    const s = [...have].filter(w => want.has(w)).length / Math.max(1, have.size);
    if (s > score) { score = s; best = r; }
  }
  return text.includes(best.said) ? text.replace(best.said, c.ask) : `${text.trim()}\n${c.ask}`;
}

/** Understand → check → act: the reading is shown first, questions are asked back, then it runs as one undo step. */
export function LocalTaskPanel({ initial }: { initial?: string }) {
  const [text, setText] = useState(initial ?? '');
  const [proposal, setProposal] = useState<{ read: Interpretation; context: WorkbookContext; workbook: Workbook } | null>(null);
  const [result, setResult] = useState<TaskRun | null>(null);
  const [error, setError] = useState('');
  const [busy, setBusy] = useState(false);
  const [source, setSource] = useState<'local' | 'online'>('local');
  const [explanation, setExplanation] = useState('');
  const [undone, setUndone] = useState(false);
  const preview = (request = text) => {
    setSource('local'); setExplanation('');
    setError(''); setResult(null); setProposal(null); setUndone(false);
    try {
      const state = useStore.getState(), context = workbookContext(state.model);
      setProposal({ read: interpret(request, state.model, context), context, workbook: state.wb });
    } catch (e) { setError((e as Error).message); }
  };

  const previewOnline = async () => {
    setError(''); setResult(null); setProposal(null); setUndone(false); setExplanation(''); setBusy(true);
    try {
      const state = useStore.getState(), context = workbookContext(state.model);
      const workbook = state.wb;
      const agent = await proposeAgentTask(text, context, workbook);
      const plan = agent.plan;
      if (useStore.getState().wb !== workbook) throw new Error('Workbook changed during planning. Try again.');
      setSource('online');
      setProposal({ read: {
        readings: [{ said: text, intent: 'question', meaning: plan.summary + (agent.warnings.length ? ' (' + agent.warnings.join(' ') + ')' : '') }],
        clarifications: plan.clarifications.map(question => ({ question, choices: [] })),
        plan,
      }, context, workbook });
    } catch (e) { setError((e as Error).message); }
    finally { setBusy(false); }
  };
  const choose = (c: Choice) => {
    if (!proposal) return;
    const next = withChoice(text, proposal.read.readings, c);
    setText(next); preview(next);
  };
  const apply = async () => {
    if (!proposal) return;
    setBusy(true); setError('');
    try {
      const completed = await executeTaskPlan(proposal.read.plan, proposal.context, { workbook: proposal.workbook });
      setResult(completed); setExplanation(explainOutcome(completed)); setProposal(null);
      if (source === 'online' && completed.outcomes.length) {
        const controller = new AbortController();
        const timer = setTimeout(() => controller.abort(), 12000);
        try {
          const res = await fetch('/api/ai-explain', { method: 'POST', headers: aiRequestHeaders(),
            signal:controller.signal, body:JSON.stringify({ question:text.slice(0,6000), evidence:explainOutcome(completed).slice(0,30000) }) });
          const data = await res.json() as {status?:string;answer?:string};
          if(res.ok && data.status==='ok' && typeof data.answer==='string') setExplanation(data.answer);
        } catch { /* deterministic evidence remains available when inference fails */ }
        finally { clearTimeout(timer); }
      }
    }
    catch (e) { setError((e as Error).message); }
    finally { setBusy(false); }
  };
  const undo = () => { useStore.getState().undo(); setUndone(true); };
  const plan = proposal?.read.plan;
  return <div className="space-y-3 text-sm">
    <p>Preview with built-in understanding, or use MeeBI's optional online AI model for natural English and complex planning. The online option sends the request and workbook schema (not cell values) to the configured inference service. Every action is validated and requires your approval before execution.</p>
    <textarea aria-label="Instructions" className="min-h-32 w-full rounded border p-3" value={text} disabled={busy} onChange={e => { setText(e.target.value); setProposal(null); }} placeholder="Load Orders; rename table Sales. Set Revenue to Decimal. Total sales by region as a bar chart." />
    <AIAccessControl />
    <div className="flex flex-wrap gap-2"><Btn onClick={() => preview()} disabled={busy || !text.trim()}>Preview locally</Btn><Btn onClick={() => void previewOnline()} disabled={busy || !text.trim()}>Understand with online AI</Btn></div>
    {error && <p role="alert">{error}</p>}
    {proposal && plan && <div className="space-y-2">
      <div>
        <p className="text-xs font-semibold uppercase tracking-wide text-slate-600">What MeeBI understood ({source === 'online' ? 'online AI proposal' : 'built-in interpreter'})</p>
        <ul className="mt-1 space-y-1">{proposal.read.readings.map((r, i) => <li key={i}><span className="text-slate-500">{r.said}</span>{' → '}{r.meaning}</li>)}</ul>
      </div>
      {proposal.read.clarifications.map((q, i) => <div key={i} className="rounded bg-amber-50 p-2">
        <p>{q.question}</p>
        {q.choices.length > 0 && <div className="mt-1 flex flex-wrap gap-1">{q.choices.map((c, j) => <Btn key={j} size="sm" variant="ghost" onClick={() => choose(c)}>{c.label}</Btn>)}</div>}
      </div>)}
      {!proposal.read.clarifications.length && <>
        <p className="text-xs font-semibold uppercase tracking-wide text-slate-600">Plan</p>
        <ol className="list-decimal space-y-0.5 pl-5">{plan.steps.map(s => <li key={s.id}>{stepText(s)}</li>)}</ol>
        <Btn disabled={busy || !plan.steps.length} onClick={() => void apply()}>Apply</Btn>
      </>}
    </div>}
    {result && <div aria-live="polite" className="space-y-1">
      {explanation && <p className="whitespace-pre-wrap rounded border bg-slate-50 p-3">{explanation}</p>}
      {result.outcomes.map(o => <div key={o.id}><p>{o.status}: {o.detail}</p>{o.evidence?.map((e, i) => <p key={i} className="pl-3 text-slate-600">{e}</p>)}</div>)}
      {result.changed && (undone ? <p className="text-emerald-700">Undone. The workbook is back as it was.</p> : <Btn size="sm" variant="ghost" onClick={undo}>Undo this run</Btn>)}
    </div>}
  </div>;
}
