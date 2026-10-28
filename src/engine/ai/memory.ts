import type { AIHistoryTurn } from './protocol';
import type { TaskQuery } from '../taskPlan/contracts';

export interface ConversationRecord {
  question: string;
  answer: string;
  lastQuery?: TaskQuery;
  lastProfile?: {table:string;columns:string[]};
  sourceWorkbookId: string;
}

const trim=(value:string,max:number)=>value.length>max?value.slice(0,max-1)+'…':value;

/** Carry the structured query into follow-ups, not merely a previous piece of prose. */
export function conversationHistory(
  workbookId:string,records:ConversationRecord[],maxTurns=3
):AIHistoryTurn[]{
  return records.filter(r=>r.sourceWorkbookId===workbookId).slice(-maxTurns).flatMap(record=>{
    const context=record.lastQuery
      ?'Previous validated query: '+JSON.stringify(record.lastQuery)
      :record.lastProfile?'Previous validated profile: '+JSON.stringify(record.lastProfile)
      :'';
    return [
      {role:'user' as const,text:trim(record.question,800)},
      {role:'assistant' as const,text:trim([record.answer,context].filter(Boolean).join('\n'),800)},
    ];
  });
}
export function matchFollowUp(request:string):boolean{
 return /\b(?:what about|how about|and for|now|instead|same|compare that|that chart|those|them|it|previous|also|versus)\b/i.test(request.trim());
}
/**
 * A safe, deterministic description of what the prior query meant.
 * This is *context*, not an inferred new query or a command.
 */
export function lastAnalyticalContext(records:ConversationRecord[],workbookId:string):string{
 const relevant=[...records].reverse().find(r=>r.sourceWorkbookId===workbookId&&(r.lastQuery||r.lastProfile));
 if(!relevant)return '';
 if(relevant.lastQuery){
   const q=relevant.lastQuery;
   const measures=q.metrics.map(m=>m.measure??(m.rows?'rows':m.column)).filter(Boolean).join(', ');
   return ['Previous table: '+q.table,'Previous metrics: '+measures,
     'Previous grouping: '+(q.groupBy.join(', ')||'none'),
     'Previous filters: '+JSON.stringify(q.filters)].join('\n');
 }
 return 'Previous profile table: '+relevant.lastProfile!.table;
}
