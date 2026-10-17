// Automations: a trigger and the steps it runs, like Power Automate or Apps Script but local.
// Triggers: the workbook opening, a cell or column changing (optionally only when it becomes a
// value, "when Status becomes Done"), a query refreshed by the user, a button on the sheet, or a
// timer while the app is open. Nothing here runs by itself: the app calls these helpers when
// something happens. Data is never refreshed unless the person made an automation that says so.

import type { Automation, AutomationAction, AutomationTrigger, CondOp, Value } from './types';
import { isError } from './types';
import { makeConditionTest } from './model';
import { parseRange } from './address';

const say = (v: string) => (/^-?\d+(\.\d+)?$/.test(v) ? v : `"${v}"`);
const OP_WORDS: Partial<Record<CondOp, string>> = { eq: 'becomes', neq: 'is no longer', gt: 'goes above', gte: 'reaches', lt: 'drops below', lte: 'falls to', contains: 'comes to contain', blank: 'is cleared', notBlank: 'is filled in' };

/** The trigger in plain words. */
export function describeTrigger(t: AutomationTrigger): string {
  switch (t.kind) {
    case 'open': return 'When the workbook opens';
    case 'refresh': return t.queries?.length ? `When you refresh ${t.queries.join(', ')}` : 'When you refresh any query';
    case 'button': return `When the "${t.label}" button on ${t.sheet} is clicked`;
    case 'timer': return `Every ${t.minutes >= 60 && t.minutes % 60 === 0 ? `${t.minutes / 60 === 1 ? '' : t.minutes / 60 + ' '}hour${t.minutes === 60 ? '' : 's'}` : `${t.minutes} minute${t.minutes === 1 ? '' : 's'}`} while MeeBI is open`;
    case 'change': {
      const what = t.column ? t.column : t.range ? t.range : 'a cell';
      const where = t.sheet ? ` on ${t.sheet}` : '';
      if (!t.op) return `When ${what}${where} changes`;
      if (t.op === 'blank' || t.op === 'notBlank') return `When ${what}${where} ${OP_WORDS[t.op]}`;
      return `When ${what}${where} ${OP_WORDS[t.op] ?? 'changes to'} ${say(t.value ?? '')}`;
    }
  }
}

/** One step in plain words. */
export function describeAction(a: AutomationAction): string {
  switch (a.kind) {
    case 'macro': return `run the macro ${a.macro}`;
    case 'refresh': return a.queries.length ? `refresh ${a.queries.join(', ')}` : 'refresh every query';
    case 'copyRow': return `${a.move ? 'move' : 'copy'} the row to ${a.to}`;
    case 'copyRows': return `copy ${a.where ? `rows where ${a.where.column} ${a.where.op === 'eq' ? 'is' : a.where.op} ${say(a.where.value)}` : 'all rows'}${a.from ? ` of ${a.from}` : ''} to ${a.to}`;
    case 'setValue': return `set ${a.column ?? a.cell ?? 'the cell'} to ${say(a.value)}`;
    case 'notify': return `send a notification: ${a.message}`;
    case 'export': return `export ${a.format === 'xlsx' ? 'an Excel file' : a.format.toUpperCase()}${a.folder ? ` to ${a.folder}` : ''}`;
    case 'steps': return a.english;
  }
}

export function describeAutomation(a: Pick<Automation, 'trigger' | 'actions'>): string {
  const steps = a.actions.map(describeAction);
  const list = steps.length > 1 ? `${steps.slice(0, -1).join(', ')} and ${steps[steps.length - 1]}` : steps[0] ?? 'do nothing';
  return `${describeTrigger(a.trigger)}, ${list}.`;
}

/** Does this automation refresh data? (Only ever true when a person put a refresh step in it.) */
export const refreshesData = (a: Pick<Automation, 'actions'>) => a.actions.some(x => x.kind === 'refresh');

const norm = (v: Value) => (v === null || v === undefined ? '' : isError(v) ? v.code : typeof v === 'string' ? v.trim().toLowerCase() : String(v));

/**
 * Rows (positions in the lists) that a change should fire for. Without a condition, every row
 * whose value changed; with one, rows whose new value meets it and whose old value did not
 * ("becomes Done" fires once, not again on every later edit of a Done row).
 */
export function firedRows(before: Value[], after: Value[], op?: CondOp, value?: string): number[] {
  const test = op ? makeConditionTest(op, value ?? '') : null;
  const out: number[] = [];
  const n = Math.max(before.length, after.length);
  for (let i = 0; i < n; i++) {
    const a = before[i] ?? null, b = after[i] ?? null;
    if (norm(a) === norm(b)) continue;
    if (!test) { out.push(i); continue; }
    if (test(b) && !test(a)) out.push(i);
  }
  return out;
}

/** The cells a "change" trigger with a range watches, or null for a whole column. */
export function watchedRange(t: AutomationTrigger) {
  return t.kind === 'change' && t.range ? parseRange(t.range) : null;
}

/** The trigger's timer in milliseconds (never faster than once a minute). */
export const timerMs = (t: AutomationTrigger) => (t.kind === 'timer' ? Math.max(1, t.minutes) * 60_000 : 0);

export interface RunLogEntry { id: string; automation: string; name: string; at: number; ok: boolean; message: string }
