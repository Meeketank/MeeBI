import { reviewWritePolicy } from './policy';
import { selectSchema, type SchemaSelection } from './retrieval';
import { requestAIPlan } from './client';
import { validateTaskPlan } from '../taskPlan/validate';
import { executeTaskPlan } from '../taskPlan/execute';
import type { WorkbookContext, TaskPlan, TaskRun } from '../taskPlan/contracts';
import type { Workbook } from '../types';
import type { AIHistoryTurn } from './protocol';

export interface AgentProposal {
  originalRequest: string;
  schema: SchemaSelection;
  plan: TaskPlan;
  fullContext: WorkbookContext;
  workbook: Workbook;
  requiresApproval: boolean;
  warnings: string[];
}
export interface AgentResult { proposal: AgentProposal; outcome: TaskRun }
const mutation=(p:TaskPlan)=>p.steps.some(s=>s.kind==='prepare'||s.kind==='chart');
/**
 * The planner is a proposal engine, not an omnipotent executor.
 * It retrieves schema, checks the model result against the FULL schema,
 * and requires explicit approval for every workspace change.
 */
export async function proposeAgentTask(
  request:string, context:WorkbookContext, workbook:Workbook,
  history:AIHistoryTurn[]=[], signal?:AbortSignal
):Promise<AgentProposal>{
  const schema=selectSchema(request,context,history.filter(t=>t.role==='user').map(t=>t.text));
  const plan=await requestAIPlan(request,schema.context,history,signal);
  const full=validateTaskPlan(plan,context);
  if(!full.plan) throw new Error('The proposed plan could not be verified against the current workbook: '+full.problems.map(p=>p.message).join(' '));
  const policy=reviewWritePolicy(request,full.plan);
  if(!policy.allowed)throw Error(policy.reason);
  const warnings:string[]=[];
  if(schema.omittedTables||schema.omittedColumns)
    warnings.push('Planning used a relevant subset of the workbook schema. Check that the chosen fields and tables are appropriate.');
  if(plan.clarifications.length)
    warnings.push('The AI needs clarification; no operations can be executed.');
  return {
    originalRequest:request,schema,plan:full.plan,fullContext:context,workbook,
    requiresApproval:mutation(full.plan),warnings,
  };
}

/** Only called after the UI obtains explicit confirmation for a proposed write. */
export async function runAgentTask(
  proposal:AgentProposal, currentWorkbook:Workbook,
  approved:boolean, signal?:AbortSignal
):Promise<AgentResult>{
  if(!approved && proposal.requiresApproval)
    throw new Error('This plan changes your workbook. Review it and approve Apply before running.');
  if(currentWorkbook!==proposal.workbook)
    throw new Error('The workbook changed since planning. Request a new plan.');
  if(proposal.plan.clarifications.length)
    throw new Error('Answer the clarification before running the plan.');
  const outcome=await executeTaskPlan(proposal.plan,proposal.fullContext,{workbook:proposal.workbook,signal});
  return {proposal,outcome};
}

/** Grounded, deterministic explanation of results, never hallucinated from the model. */
export function explainOutcome(run:TaskRun):string{
  const done=run.outcomes.filter(x=>x.status==='done');
  const failed=run.outcomes.filter(x=>x.status==='failed');
  const blocked=run.outcomes.filter(x=>x.status==='blocked');
  const header=failed.length||blocked.length
    ? `Completed ${done.length} steps; ${failed.length} failed and ${blocked.length} blocked.`
    : `Completed ${done.length} validated steps.`;
  return [header,...run.outcomes.map(x=>`${x.status.toUpperCase()}: ${x.detail}`),
    ...done.flatMap(x=>(x.evidence??[]).slice(0,12).map(s=>`Evidence: ${s}`))].join('\n');
}
