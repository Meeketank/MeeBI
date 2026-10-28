import {describe,it,expect} from 'vitest';
import {parseTurnAction,validateChatTurn,observationFor,readOnlyPlan} from '../ai/conversation';
import type {WorkbookContext} from '../taskPlan/contracts';
const context:WorkbookContext={
  workbookId:'b',sheets:['SaaS'],tables:[{name:'SaaS',rows:500,preview:false,columns:[
    {name:'Period Date',type:'date'},{name:'Net Revenue',type:'decimal'},{name:'Subscription ID',type:'text'}]}],
  measures:[],relationships:[],
};
describe('MeeBI conversational agent',()=>{
 it('validates structured analytical tool calls',()=>{
   const query={table:'SaaS',groupBy:['Period Date'],metrics:[{column:'Net Revenue',aggregation:'sum'}],
      filters:[],levels:{'Period Date':'yearMonth'}};
   const action=parseTurnAction({kind:'query',query},context);
   expect(action.kind).toBe('query');
   if(action.kind==='query')expect(readOnlyPlan(action).steps[0].kind).toBe('query');
 });
 it('blocks invented fields and executable commands',()=>{
   expect(()=>parseTurnAction({kind:'query',query:{table:'SaaS',groupBy:[],
     metrics:[{column:'API Key',aggregation:'sum'}],filters:[]}},context)).toThrow();
   expect(()=>parseTurnAction({kind:'shell',command:'rm -rf /'},context)).toThrow();
   expect(()=>parseTurnAction({kind:'answer',text:'Done',extra:'unapproved'},context)).toThrow();
 });
 it('rejects attempts to sum identifiers',()=>{
   expect(()=>parseTurnAction({kind:'query',query:{table:'SaaS',groupBy:[],
     metrics:[{column:'Subscription ID',aggregation:'sum'}],filters:[]}},context)).toThrow();
 });
 it('allows explicit clarifications and valid proposal',()=>{
   expect(parseTurnAction({kind:'clarify',question:'Which period?'},context).kind).toBe('clarify');
   const p={version:1,summary:'Revenue total',clarifications:[],steps:[{
    id:'s1',dependsOn:[],kind:'query',
    query:{table:'SaaS',groupBy:[],metrics:[{column:'Net Revenue',aggregation:'sum'}],filters:[]}}]};
   expect(parseTurnAction({kind:'proposal',plan:p},context).kind).toBe('proposal');
 });
 it('rejects large or forged observation buffers',()=>{
   const base={request:'Show revenue',context,history:[],observations:[]};
   expect(validateChatTurn(base).value).toBeDefined();
   expect(validateChatTurn({...base,observations:[{tool:'shell',id:'x',summary:'hi'}]}).error).toBeTruthy();
   expect(validateChatTurn({...base,observations:[{tool:'query',id:'x',summary:'a'.repeat(3500)}]}).error).toBeTruthy();
   expect(observationFor('query','x','Done',['x'.repeat(5000)]).summary.length).toBeLessThanOrEqual(3400);
 });
});
