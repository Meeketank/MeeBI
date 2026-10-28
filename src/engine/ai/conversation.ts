import type { TaskPlan, TaskQuery, WorkbookContext } from '../taskPlan/contracts';
import { validateTaskPlan } from '../taskPlan/validate';
import { AI_LIMITS, validateAIRequest, type AIHistoryTurn } from './protocol';

export const CHAT_LIMITS = {
  rounds: 6, observations: 8, observationChars: 3400,
  answerChars: 6500, maxHistory: 6, maxTotalEvidence: 18000,
} as const;

export interface Observation {
  tool: 'query' | 'profile';
  id: string;
  summary: string;
}
export type TurnAction =
 | { kind:'query'; query:TaskQuery }
 | { kind:'profile'; table:string; columns:string[] }
 | { kind:'proposal'; plan:TaskPlan }
 | { kind:'answer'; text:string; citations?:string[] }
 | { kind:'clarify'; question:string };

export interface ChatTurnRequest {
  request:string;
  context:WorkbookContext;
  history:AIHistoryTurn[];
  observations:Observation[];
}
export type ChatTurnResponse =
 | {status:'ok'; action:TurnAction}
 | {status:'unavailable'|'error'; reason:string};

const object=(v:unknown):v is Record<string,unknown>=>v!==null&&typeof v==='object'&&!Array.isArray(v);
const plain=(v:unknown,max:number=CHAT_LIMITS.answerChars):v is string=>
  typeof v==='string'&&v.trim().length>0&&v.length<=max;
const keys=(v:Record<string,unknown>,names:string[])=>Object.keys(v).every(k=>names.includes(k));

export function validateChatTurn(value:unknown):{value?:ChatTurnRequest;error?:string}{
  if(!object(value))return {error:'Invalid chat request.'};
  const base=validateAIRequest({request:value.request,context:value.context,history:value.history});
  if(!base.value)return {error:base.error};
  if(!Array.isArray(value.observations)||value.observations.length>CHAT_LIMITS.observations)
    return {error:'Too many tool observations.'};
  const observations:Observation[]=[];
  for(const obs of value.observations){
    if(!object(obs)||!keys(obs,['tool','id','summary'])||
      (obs.tool!=='query'&&obs.tool!=='profile')||
      !plain(obs.id,80)||!plain(obs.summary,CHAT_LIMITS.observationChars))
      return {error:'Invalid tool observation.'};
    observations.push({tool:obs.tool,id:obs.id,summary:obs.summary});
  }
  if(observations.reduce((n,x)=>n+x.summary.length,0)>CHAT_LIMITS.maxTotalEvidence)
    return {error:'Tool evidence exceeded the context limit.'};
  return {value:{request:base.value.request,context:base.value.context,history:base.value.history??[],observations}};
}

/** Model output is untrusted. Reject unknown tool names, invalid schema refs and extra fields. */
export function parseTurnAction(value:unknown,context:WorkbookContext):TurnAction{
  if(!object(value)||typeof value.kind!=='string')throw Error('AI response must be a structured action.');
  if(value.kind==='answer'){
    if(!keys(value,['kind','text','citations'])||!plain(value.text))throw Error('Invalid AI answer.');
    if(value.citations!==undefined && (!Array.isArray(value.citations) ||
        value.citations.length>CHAT_LIMITS.observations ||
        !value.citations.every(x=>typeof x==='string'&&/^(?:read-[1-8]|schema)$/.test(x)) ||
        new Set(value.citations).size!==value.citations.length))
       throw Error('Invalid evidence citations.');
    return {kind:'answer',text:value.text,citations:value.citations as string[]|undefined};
  }
  if(value.kind==='clarify'){
    if(!keys(value,['kind','question'])||!plain(value.question,1000))throw Error('Invalid clarification.');
    return {kind:'clarify',question:value.question};
  }
  if(value.kind==='proposal'){
    if(!keys(value,['kind','plan']))throw Error('Unsupported proposal properties.');
    const test=validateTaskPlan(value.plan,context);
    if(!test.plan||test.plan.steps.length>AI_LIMITS.maxSteps)
      throw Error('AI proposal failed validation: '+test.problems.slice(0,3).map(p=>p.message).join(' '));
    return {kind:'proposal',plan:test.plan};
  }
  if(value.kind==='query'||value.kind==='profile'){
    const step=value.kind==='query'
      ?{id:'read1',dependsOn:[],kind:'query',query:value.query}
      :{id:'read1',dependsOn:[],kind:'profile',table:value.table,columns:value.columns};
    if(value.kind==='query'&&!keys(value,['kind','query']))throw Error('Unexpected query properties.');
    if(value.kind==='profile'&&!keys(value,['kind','table','columns']))throw Error('Unexpected profile properties.');
    const plan={version:1,summary:'Read workbook for the user',clarifications:[],steps:[step]};
    const test=validateTaskPlan(plan,context);
    if(!test.plan)throw Error('AI selected an invalid tool: '+test.problems.slice(0,3).map(p=>p.message).join(' '));
    return value.kind==='query'
      ? {kind:'query',query:test.plan.steps[0].kind==='query'?test.plan.steps[0].query:value.query as TaskQuery}
      : {kind:'profile',table:value.table as string,columns:value.columns as string[]};
  }
  throw Error('AI requested a tool that MeeBI does not support.');
}

export function observationFor(tool:'query'|'profile',id:string,detail:string,evidence:string[]):Observation{
  const summary=[detail,...evidence].join('\n').slice(0,CHAT_LIMITS.observationChars);
  return {tool,id,summary:summary||'No data returned.'};
}

export function readOnlyPlan(action:Extract<TurnAction,{kind:'query'|'profile'}>):TaskPlan{
  const step=action.kind==='query'
    ? {kind:'query' as const,query:action.query,id:'observe',dependsOn:[]}
    : {kind:'profile' as const,table:action.table,columns:action.columns,id:'observe',dependsOn:[]};
  return {version:1,summary:'Observe workbook data',clarifications:[],steps:[step]};
}
