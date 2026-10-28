import { describe, expect, it } from 'vitest';
import { hasExplicitWriteIntent, reviewWritePolicy } from '../ai/policy';
import { conversationHistory, lastAnalyticalContext } from '../ai/memory';
import { inferenceEndpoint, authorizeAIRequest } from '../ai/serverGateway';
import { aiRequestHeaders, clearAIAccessKey, hasAIAccessKey, setAIAccessKey } from '../ai/access';
import type { TaskPlan, TaskQuery } from '../taskPlan/contracts';

const query:TaskQuery={
 table:'SaaS', groupBy:['Period Date'],
 metrics:[{column:'Net Revenue',aggregation:'sum'}],filters:[],
 levels:{'Period Date':'yearMonth'},
};
const readOnly:TaskPlan={version:1,summary:'Calculate revenue',clarifications:[],
 steps:[{id:'s1',dependsOn:[],kind:'query',query}]};
const writing:TaskPlan={version:1,summary:'Create chart',clarifications:[],
 steps:[{id:'s1',dependsOn:[],kind:'chart',chartType:'line',title:'Revenue trend',query}]};

describe('MeeBI AI tool permission policy',()=>{
 it('allows a user-requested chart but not a surprise chart',()=>{
  expect(reviewWritePolicy('Create a line chart of revenue by month',writing).allowed).toBe(true);
  expect(reviewWritePolicy('Why did revenue fall?',writing).allowed).toBe(false);
  expect(reviewWritePolicy('Which chart might explain the fall?',writing).allowed).toBe(false);
 });
 it('permits read-only data queries without asking for write access',()=>{
  expect(reviewWritePolicy('Why did revenue fall?',readOnly)).toEqual({
   allowed:true,requiresApproval:false,destructive:false});
 });
 it('does not mistake negated edit requests for permission',()=>{
  expect(hasExplicitWriteIntent('Do not delete the duplicate rows')).toBe(false);
  expect(hasExplicitWriteIntent('Can you create a revenue dashboard?')).toBe(true);
  expect(hasExplicitWriteIntent('What is the best chart to build?')).toBe(false);
 });
});

describe('Context memory',()=>{
 it('retains exact previously validated metric and grouping for follow-ups',()=>{
  const records=[{question:'Show sales by month',answer:'Total 55',sourceWorkbookId:'w1',lastQuery:query}];
  const hist=conversationHistory('w1',records);
  expect(hist).toHaveLength(2);
  expect(hist[1].text).toContain('Net Revenue');
  expect(lastAnalyticalContext(records,'w1')).toContain('Period Date');
  expect(conversationHistory('other',records)).toHaveLength(0);
 });
});

describe('Inference gateway hardening',()=>{
 it('blocks loopback and non-chat inference URLs',()=>{
  for(const url of ['http://models.example.com/v1/chat/completions',
   'https://127.0.0.1/v1/chat/completions',
   'https://local.internal/v1/chat/completions',
   'https://models.example.com/v1/embeddings',
   'https://user:secret@models.example.com/v1/chat/completions']) {
   expect(()=>inferenceEndpoint(url)).toThrow();
  }
  expect(inferenceEndpoint('https://models.example.com/v1/chat/completions').hostname).toBe('models.example.com');
 });
 it('does not persist client access codes',()=>{
  clearAIAccessKey();expect(hasAIAccessKey()).toBe(false);
  setAIAccessKey('a'.repeat(40));
  expect(aiRequestHeaders()['x-meebi-ai-access']).toBe('a'.repeat(40));
  clearAIAccessKey();expect(aiRequestHeaders()['x-meebi-ai-access']).toBeUndefined();
 });
 it('fails closed if the AI access code is not configured',async()=>{
  const prev=process.env.MEEBI_AI_ACCESS_KEY;
  delete process.env.MEEBI_AI_ACCESS_KEY;
  try {
   const req=new Request('https://meebi.example/api/ai-chat',{method:'POST',
     headers:{'content-type':'application/json'},body:'{}'});
   const response=await authorizeAIRequest(req);
   expect(response?.status).toBe(503);
  } finally {
   if(prev===undefined)delete process.env.MEEBI_AI_ACCESS_KEY;
   else process.env.MEEBI_AI_ACCESS_KEY=prev;
  }
 });
});
