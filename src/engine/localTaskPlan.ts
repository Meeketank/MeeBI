import { parseArithmetic } from './taskPlan/arithmetic';
import { planBrief } from './prepBrief';
import { validateTaskPlan } from './taskPlan/validate';
import type { TaskPlan, WorkbookContext } from './taskPlan/contracts';

/** Deterministic compiler, not a neural model. Unknown clauses block the entire plan. */
export function compileLocalTasks(request: string, context: WorkbookContext): TaskPlan {
  const parsed = planBrief(request, { singleTask: true });
  const plan: TaskPlan = { version: 1, summary: 'Locally interpreted preparation tasks', clarifications: [], steps: [] };
  if (!request.trim() || request.length > 24000 || !parsed?.steps.length) {
    plan.clarifications.push('Enter a preparation task of at most 24,000 characters.'); return plan;
  }
  let subject: string | undefined;
  const schemas = new Map(context.tables.map(t => [t.name, t.columns.map(c => c.name)]));
  for (const step of parsed.steps) {
    const a = { ...step.action };
    if (a.kind === 'note' && /^(?:mandatory data preparation|base dax(?: \(create separately in model view\))?|required dax \/ analytical logic)$/i.test(a.text.trim())) continue;
    if (a.kind === 'note' || a.kind === 'unknown') {
      // Never silently discard prose: it may contain constraints or an unsupported task.
      plan.clarifications.push(`I cannot safely compile this instruction: "${step.said}". Rephrase it as an explicit supported action.`);
      continue;
    }
    if (a.kind === 'load') subject = a.source;
    if (a.kind === 'rename') { a.from ??= subject; if (a.from && schemas.has(a.from)) { schemas.set(a.to, schemas.get(a.from)!); schemas.delete(a.from); } subject = a.to; }
    const id = `step${plan.steps.length + 1}`;
    if (a.kind === 'audit') {
      const columns = subject ? schemas.get(subject) : undefined;
      const dependsOn = plan.steps.length ? [plan.steps.at(-1)!.id] : [];
      if (!subject || !columns) { plan.clarifications.push('Load a specific table before auditing it.'); continue; }
      if (a.mode !== 'identity') plan.steps.push({ id, dependsOn, kind: 'profile', table: subject, columns: a.columns ?? columns });
      else {
        const parts = a.expression?.split('=');
        const actual = parts && columns.find(c => c.toLowerCase() === parts[0].trim().toLowerCase());
        if (!parts || parts.length !== 2 || !actual) { plan.clarifications.push(`Specify a target column for ${a.expression}.`); continue; }
        try { plan.steps.push({ id, dependsOn, kind: 'verify', table: subject, actual, expected: parseArithmetic(parts[1], columns), tolerance: a.tolerance ?? 0.01 }); }
        catch (e) { plan.clarifications.push((e as Error).message); }
      }
      continue;
    }
    plan.steps.push({ id, dependsOn: plan.steps.length ? [plan.steps.at(-1)!.id] : [], kind: 'prepare', action: a });
  }
  if (!plan.clarifications.length) {
    const checked = validateTaskPlan(plan, context);
    plan.clarifications.push(...checked.problems.map(p => p.message));
  }
  if (plan.clarifications.length) plan.steps = [];
  return plan;
}
