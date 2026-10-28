import type { TaskPlan } from '../taskPlan/contracts';
/**
 * Secondary, user-intent-based permission gate. Model text cannot authorize a
 * mutation on its own. This gate complements human confirmation; it does not
 * replace permission checks on the actual workbook.
 */
const WRITE_LEAD=/^(?:please\s+|can\s+you\s+|could\s+you\s+|would\s+you\s+|i(?:'d|\s+would)\s+like\s+you\s+to\s+)*\s*(?:make|create|build|add|generate|insert|draw|plot|rename|remove|delete|drop|clean|fix|modify|update|change|format|convert|transform|replace|set|load|import|relate|join|split|merge|sort|filter|hide|unhide|mark|write|produce|calculate\s+and\s+save)\b/i;
const WRITE_CLAUSE=/\b(?:then|and|also|next|after\s+that)\s+(?:please\s+)?(?:make|create|build|add|draw|rename|remove|delete|clean|fix|update|change|format|convert|replace|save|insert|generate)\b/i;
const NEGATION=/\b(?:do\s+not|don'?t|without|never|avoid)\s+(?:actually\s+)?(?:make|create|build|add|draw|rename|remove|delete|change|modify|edit|save|update|format|convert|replace)\b/i;
const QUESTION=/^(?:what|why|which|who|where|when|how|tell\s+me|show\s+me\s+(?:whether|if)|explain|describe|compare|is\s+it|are\s+there|can\s+you\s+(?:tell|explain|describe))\b/i;

export function hasExplicitWriteIntent(request:string):boolean{
 if(NEGATION.test(request)&&!WRITE_CLAUSE.test(request))return false;
 if(QUESTION.test(request)&&!WRITE_CLAUSE.test(request))return false;
 return WRITE_LEAD.test(request)||WRITE_CLAUSE.test(request);
}
export function taskPlanHasMutation(plan:TaskPlan):boolean{
 return plan.steps.some(step=>step.kind==='prepare'||step.kind==='chart');
}
export interface PolicyDecision {allowed:boolean;reason?:string;requiresApproval:boolean;destructive:boolean}
export function reviewWritePolicy(request:string,plan:TaskPlan):PolicyDecision{
 const mutating=taskPlanHasMutation(plan);
 const destructive=plan.steps.some(s=>s.kind==='prepare'&&
  (s.action.kind==='remove'||s.action.kind==='removeRows'));
 if(mutating&&!hasExplicitWriteIntent(request))
  return {allowed:false,reason:'The proposal would change the workbook, but your request did not explicitly authorize editing. Ask MeeBI to create or edit the desired item first.',requiresApproval:true,destructive};
 return {allowed:true,requiresApproval:mutating,destructive};
}
