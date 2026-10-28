import { reviewWritePolicy } from '../../engine/ai/policy';
import { AIAccessControl } from './AIAccessControl';
import { hasAIAccessKey } from '../../engine/ai/access';
import { useEffect, useRef, useState } from 'react';
import { useStore } from '../../store/store';
import { workbookContext } from '../../engine/taskPlan/context';
import { executeTaskPlan } from '../../engine/taskPlan/execute';
import { validateTaskPlan } from '../../engine/taskPlan/validate';
import { converseWithAI, type ChatAnswer } from '../../engine/ai/runtime';
import { explainOutcome } from '../../engine/ai/agent';
import { conversationHistory } from '../../engine/ai/memory';
import type { TaskPlan } from '../../engine/taskPlan/contracts';
import type { Workbook } from '../../engine/types';

interface Turn { request:string; reply:ChatAnswer }
interface Awaiting { plan:TaskPlan; workbook:Workbook; text:string }
const sessions=new Map<string,Turn[]>();
/**
 * The UI is an ordinary chat backed by verified read-only tool calls.
 * Writes are proposals only; approving them invokes MeeBI's checked executor.
 */
export function OnlineAIChat() {
 const workbookId=useStore(s=>s.wb.id);
 const [turns,setTurns]=useState<Turn[]>(()=>sessions.get(workbookId)??[]);
 const [text,setText]=useState('');
 const [working,setWorking]=useState('');
 const [consent,setConsent]=useState(false);
 const [error,setError]=useState('');
 const [pending,setPending]=useState<Awaiting|null>(null);
 const [outcome,setOutcome]=useState('');
 const controller=useRef<AbortController|null>(null);
 useEffect(()=>{
   controller.current?.abort();
   setTurns(sessions.get(workbookId)??[]);setPending(null);setError('');setOutcome('');setConsent(false);
   return ()=>controller.current?.abort();
 },[workbookId]);
 const send=async(q=text)=>{
   const asked=q.trim();if(!asked||working)return;
   if(!hasAIAccessKey()){setError('Enter the private AI access code first.');return;}
   if(!consent){setError('Approve sending workbook schema and calculation results to the configured inference server before using Online MeeBI AI.');return;}
   setText('');setError('');setOutcome('');setPending(null);
   const ctrl=new AbortController();controller.current=ctrl;
   setWorking('Thinking about your data…');
   try{
     const history=conversationHistory(workbookId,turns.map(t=>({
       question:t.request,answer:t.reply.message,sourceWorkbookId:workbookId,
       lastQuery:t.reply.lastQuery,lastProfile:t.reply.lastProfile,
     })));
     const reply=await converseWithAI(asked,history,ctrl.signal,setWorking);
     if(ctrl.signal.aborted)return;
     const next=[...turns,{request:asked,reply}].slice(-30);
     sessions.set(workbookId,next);setTurns(next);
     if(reply.proposal){
       const state=useStore.getState(),context=workbookContext(state.model);
       const checked=validateTaskPlan(reply.proposal,context);
       if(!checked.plan)throw Error('Model proposal no longer matches the workbook.');
       setPending({plan:checked.plan,workbook:state.wb,text:asked});
     }
   }catch(e){if(!ctrl.signal.aborted)setError((e as Error).message);}
   finally{if(controller.current===ctrl)controller.current=null;setWorking('');}
 };
 const apply=async()=>{
   if(!pending||working)return;
   setWorking('Executing approved task…');setError('');
   try{
     const state=useStore.getState();
     if(state.wb!==pending.workbook)throw Error('Workbook changed. Request a fresh plan.');
     const context=workbookContext(state.model);
     const checked=validateTaskPlan(pending.plan,context);
     if(!checked.plan)throw Error('Plan is no longer valid.');
     const permission=reviewWritePolicy(pending.text,checked.plan);
     if(!permission.allowed)throw Error(permission.reason);
     const result=await executeTaskPlan(checked.plan,context,{workbook:pending.workbook});
     setOutcome(explainOutcome(result));
     setPending(null);
   }catch(e){setError((e as Error).message);}
   finally{setWorking('');}
 };
 return <div className="flex h-[min(72vh,760px)] flex-col gap-3 text-sm">
   <p className="text-xs text-slate-600">Online MeeBI AI uses a separately hosted language model. It reads workbook metadata, runs validated calculations and answers from evidence. Requests, schema, and calculated results (which may include sensitive group labels and values) are sent to the configured inference server. Editing requires your approval.</p>
   <AIAccessControl />
   <label className="flex items-start gap-2 rounded border border-amber-200 bg-amber-50 p-2 text-xs text-slate-700">
     <input type="checkbox" className="mt-0.5" checked={consent} onChange={e=>setConsent(e.target.checked)}/>
     <span>I agree to send my questions, sheet and column names, measures, and tool results (which can contain actual values and labels) to MeeBI's configured AI inference server. I have permission to share this workbook's information.</span>
   </label>
   <div className="min-h-0 flex-1 overflow-auto space-y-4">
     {!turns.length&&<p className="rounded-lg bg-slate-50 p-4 text-slate-600">Ask freely: “Why did profit fall last year?”, “Which regions drive our revenue?”, or “Build a monthly sales chart.”</p>}
     {turns.map((t,i)=><div key={i} className="space-y-1">
       <p className="ml-auto max-w-[90%] rounded-lg bg-blue-50 p-3 text-slate-900">{t.request}</p>
       <div className="rounded-lg border p-3">
         <p className="whitespace-pre-wrap">{t.reply.message}</p>
         {!!t.reply.citations?.length&&<p className="mt-2 text-xs text-slate-500">Evidence references: {t.reply.citations.join(', ')}</p>}
         {t.reply.incomplete&&<p className="mt-2 text-xs text-amber-700">This answer is incomplete or not fully verified.</p>
         {t.reply.observations.length>0&&<details className="mt-2 text-xs text-slate-600">
           <summary className="cursor-pointer">Verified tool evidence ({t.reply.observations.length})</summary>
           {t.reply.observations.map((o,j)=><pre key={j} className="overflow-auto whitespace-pre-wrap border-b py-2">{o.summary}</pre>)}
         </details>}
       </div>
     </div>)}
     {pending&&<div className="rounded-lg border border-amber-300 bg-amber-50 p-3 space-y-2">
       <p className="font-semibold">Review and approve this plan</p>
       <p>{pending.plan.summary}</p>
       {pending.plan.steps.some(s=>s.kind==='prepare'&&(s.action.kind==='remove'||s.action.kind==='removeRows'))&&<p className="font-semibold text-red-700">Warning: this plan includes destructive data removal. Review the exact operations before approving.</p>}
       <ol className="list-decimal pl-5 space-y-1">
         {pending.plan.steps.map(s=><li key={s.id}>{s.kind} {s.kind==='prepare'?s.action.kind:'table'in s?s.table:'query'in s?s.query.table:''}</li>)}
       </ol>
       {pending.plan.clarifications.length>0
         ? <p>{pending.plan.clarifications.join(' ')}</p>
         : <div className="flex gap-2">
             <button type="button" disabled={!!working} className="rounded bg-blue-700 px-3 py-2 text-white disabled:opacity-50" onClick={()=>void apply()}>Approve and apply</button>
             <button type="button" className="rounded border px-3 py-2" onClick={()=>setPending(null)}>Reject</button>
           </div>}
     </div>}
     {outcome&&<pre className="whitespace-pre-wrap rounded-lg bg-slate-50 p-3">{outcome}</pre>}
     {working&&<p role="status" className="text-blue-700">{working}</p>}
     {error&&<p role="alert" className="rounded bg-red-50 p-2 text-red-700">{error}</p>}
   </div>
   <form className="flex items-end gap-2" onSubmit={e=>{e.preventDefault();void send();}}>
     <textarea className="min-h-[42px] flex-1 rounded-lg border p-2" rows={2} value={text} disabled={!!working}
       onChange={e=>setText(e.target.value)} placeholder="Ask MeeBI AI about this workbook…"
       onKeyDown={e=>{if(e.key==='Enter'&&!e.shiftKey){e.preventDefault();void send();}}}/>
     {working?<button className="rounded border p-2" type="button" onClick={()=>controller.current?.abort()}>Cancel</button>
       :<button type="submit" className="rounded bg-blue-700 p-2 text-white" disabled={!text.trim()||!consent}>Send</button>}
   </form>
 </div>;
}
