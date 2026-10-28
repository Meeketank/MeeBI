import { aiRequestHeaders } from './access';
import { validateTaskPlan } from '../taskPlan/validate';
import { AI_LIMITS, validateAIRequest, type AIHistoryTurn, type AIPlanResponse } from './protocol';
import type { WorkbookContext, TaskPlan } from '../taskPlan/contracts';

/** Online model is optional. It never executes generated code or receives dataset rows. */
export async function requestAIPlan(
  request: string, context: WorkbookContext,
  history: AIHistoryTurn[] = [], signal?: AbortSignal,
): Promise<TaskPlan> {
  const checked = validateAIRequest({ request, context, history: history.slice(-AI_LIMITS.history) });
  if (!checked.value) throw new Error(checked.error ?? 'Invalid AI request.');
  if (typeof window === 'undefined' || !/^https?:$/.test(location.protocol))
    throw new Error('Online planning requires the deployed MeeBI website.');
  const ctrl = new AbortController();
  const stop = () => ctrl.abort();
  signal?.addEventListener('abort', stop, { once: true });
  const timer = setTimeout(stop, 25000);
  try {
    const res = await fetch('/api/ai-plan', {
      method: 'POST', headers: aiRequestHeaders(),
      body: JSON.stringify(checked.value), signal:ctrl.signal,
    });
    const body = await res.json() as AIPlanResponse;
    if (body.status !== 'ok') throw new Error(body.reason || 'Online model is unavailable.');
    if (!res.ok) throw new Error('AI request failed.');
    // Validation is repeated on the client before any workspace operation.
    const check = validateTaskPlan(body.plan, context);
    if (!check.plan) throw new Error(check.problems.map(p => p.message).join(' '));
    if (check.plan.steps.length > AI_LIMITS.maxSteps) throw new Error('Plan is too long.');
    return check.plan;
  } catch (error) {
    if (ctrl.signal.aborted) throw new Error('AI request timed out or was cancelled.');
    throw error;
  } finally {
    clearTimeout(timer);
    signal?.removeEventListener('abort', stop);
  }
}
