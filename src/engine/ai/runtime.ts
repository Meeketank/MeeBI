import { reviewWritePolicy } from './policy';
import { aiRequestHeaders } from './access';
import { useStore } from '../../store/store';
import { workbookContext } from '../taskPlan/context';
import { executeTaskPlan } from '../taskPlan/execute';
import { selectSchema } from './retrieval';
import { reviewGroundedAnswer } from './grounding';
import { CHAT_LIMITS, observationFor, parseTurnAction, readOnlyPlan, type ChatTurnResponse, type Observation, type TurnAction } from './conversation';
import type { AIHistoryTurn } from './protocol';
import type { TaskPlan, TaskQuery } from '../taskPlan/contracts';

export interface ChatAnswer {
  message:string;
  observations:Observation[];
  proposal?:TaskPlan;
  clarifying?:boolean;
  incomplete?:boolean;
  lastQuery?:TaskQuery;
  lastProfile?:{table:string;columns:string[]};
  citations?:string[];
}
export type AgentProgress = (message:string)=>void;

/** Bounded tool loop, with locally validated execution and no implicit mutations. */
export async function converseWithAI(
  request:string, history:AIHistoryTurn[]=[], signal?:AbortSignal, progress?:AgentProgress
):Promise<ChatAnswer>{
  const state=useStore.getState(), identity=state.wb;
  const fullContext=workbookContext(state.model);
  const picked=selectSchema(request,fullContext,history.filter(x=>x.role==='user').map(x=>x.text));
  const observations:Observation[]=[];
  const fingerprints=new Set<string>();
  let lastRead: Extract<TurnAction,{kind:'query'|'profile'}>|undefined;
  for(let round=0;round<CHAT_LIMITS.rounds;round++){
    if(signal?.aborted)throw Error('AI conversation cancelled.');
    if(useStore.getState().wb!==identity)throw Error('Workbook changed while AI was working. Please retry.');
    progress?.(round?'Reviewing verified results…':'Understanding your question…');
    const response=await fetch('/api/ai-chat',{method:'POST',headers:aiRequestHeaders(),
      signal,body:JSON.stringify({request,context:picked.context,
        history:history.slice(-CHAT_LIMITS.maxHistory),observations})});
    const body=await response.json() as ChatTurnResponse;
    if(body.status!=='ok')throw Error(body.reason);
    const action:TurnAction=parseTurnAction(body.action,picked.context);
    if(action.kind==='answer'){
      const references=action.citations??[];
      const unknown=references.filter(id=>id!=='schema'&&!observations.some(o=>o.id===id));
      if(unknown.length)
        return {message:'The model cited evidence that was never produced by MeeBI. Please retry the question.',observations,incomplete:true};
      if(observations.length && !references.some(id=>observations.some(o=>o.id===id)))
        return {message:'The model answered without citing its calculations. I will not present that answer as verified. The actual tool evidence is available below.',observations,incomplete:true};
      const cited=observations.filter(o=>references.includes(o.id));
      const check=reviewGroundedAnswer(action.text,cited.map(o=>o.summary));
      if(!check.accepted)
        return {message:'I could not verify all statements in this generated answer: '+check.issues.slice(0,3).join(' ')+' Review the source calculations below.',
          observations,incomplete:true,citations:references};
      return {message:action.text,observations,citations:references,
        ...(lastRead?.kind==='query'?{lastQuery:lastRead.query}:lastRead?.kind==='profile'?{lastProfile:{table:lastRead.table,columns:lastRead.columns}}:{})};
    }
    if(action.kind==='clarify')
      return {message:action.question,observations,clarifying:true};
    if(action.kind==='proposal'){
      // Never auto execute even if the model called it a read-only operation.
      const decision=reviewWritePolicy(request,action.plan);
      if(!decision.allowed)return {message:decision.reason||'Please clarify whether you want to edit the workbook.',observations,clarifying:true};
      return {message:action.plan.summary,observations,proposal:action.plan};
    }
    const fingerprint=JSON.stringify(action);
    if(fingerprints.has(fingerprint))
      return {message:'I could not complete this safely: the model repeatedly requested the same calculation. Try specifying the field, table or grouping.',observations,incomplete:true};
    fingerprints.add(fingerprint);
    lastRead=action;
    progress?.('Calculating from workbook data…');
    const plan=readOnlyPlan(action);
    const run=await executeTaskPlan(plan,fullContext,{workbook:identity,signal});
    if(run.changed)throw Error('Read-only AI step unexpectedly modified the workbook.');
    const outcome=run.outcomes[0];
    if(!outcome)throw Error('Data tool returned no result.');
    observations.push(observationFor(action.kind,`read-${round+1}`,`${outcome.status}: ${outcome.detail}`,outcome.evidence??[]));
    if(observations.length>=CHAT_LIMITS.observations)break;
  }
  return {message:'I reached the safe reasoning limit before completing your request. The calculations below are available, but I cannot yet give a fully verified answer.',observations,incomplete:true};
}
