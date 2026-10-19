// Plain English for automations, the data model extras and the app's own helpers:
//
//   when Status changes to Done, copy the row to Archive
//   every 30 minutes refresh the Sales query and send me a notification
//   add a hierarchy Category, Subcategory, Product
//   make a role North team that only sees Region North, then view as North team
//   start the tour / open the HR sample / turn on high contrast
//
// Each sentence becomes ordinary macro code (wb.automate, wb.model, wb.app), so it can be read,
// saved and run again like any English macro. Names are matched when the code runs.

import type { EnglishProgram, EnglishStep } from './english';
import type { AutomationAction, AutomationTrigger, CondOp } from '../engine/types';
import { describeAction, describeTrigger } from '../engine/automation';
import { planBrief, describeAction as describePrep } from '../engine/prepBrief';

const J = JSON.stringify;
const Q = '\u0001';

/** Quoted text lifted out, so commas and words inside quotes are never read as commands. */
function lift(text: string) {
  const vals: string[] = [];
  const t = text.replace(/"([^"]*)"|“([^”]*)”|'([^']*)'/g, (_m, a, b, c) => { vals.push(a ?? b ?? c ?? ''); return `${Q}${vals.length - 1}${Q}`; });
  const put = (s: string) => s.replace(new RegExp(`${Q}(\\d+)${Q}`, 'g'), (_m, i) => vals[+i]).trim();
  // DAX keeps its quotes: SUMMARIZECOLUMNS(Sales[Region], "Total", ...)
  const raw = (s: string) => s.replace(new RegExp(`${Q}(\\d+)${Q}`, 'g'), (_m, i) => `"${vals[+i]}"`).trim();
  return { t, put, raw };
}

const clean = (s: string) => s.trim().replace(/^(?:the|a|an)\s+/i, '').replace(/\s+(?:sheet|tab)$/i, '').replace(/^(?:sheet|tab)\s+/i, '').replace(/[.!]+$/, '').trim();
/** "A, B and C" as a list. */
const listOf = (s: string) => s.split(/\s*,\s*(?:and\s+|or\s+)?|\s+(?:and|or|then)\s+/i).map(clean).filter(Boolean);

// Triggers

const NUM = String.raw`(-?[\d,]+(?:\.\d+)?)`;
const OPS: [RegExp, CondOp][] = [
  [/^(?:goes|rises|climbs)\s+(?:above|over)|^exceeds|^is\s+(?:more|greater|higher)\s+than|^gets\s+(?:above|over)/i, 'gt'],
  [/^(?:drops|falls|goes|dips)\s+(?:below|under)|^is\s+(?:less|lower)\s+than/i, 'lt'],
  [/^(?:reaches|hits|gets\s+to)/i, 'gte'],
  [/^(?:is\s+cleared|is\s+emptied|becomes\s+(?:empty|blank))/i, 'blank'],
  [/^(?:is\s+filled(?:\s+in)?|gets\s+a\s+value)/i, 'notBlank'],
  [/^(?:changes\s+to|becomes|is\s+changed\s+to|is\s+set\s+to|turns(?:\s+to|\s+into)?|is\s+marked(?:\s+as)?|is\s+updated\s+to|=|is|equals|says)/i, 'eq'],
];

/** The trigger at the start of a sentence, and the rest (the steps). */
function readTrigger(t: string, put: (s: string) => string): { trigger: AutomationTrigger; rest: string } | null {
  let m: RegExpExecArray | null;
  const after = (s: string) => s.replace(/^\s*(?:,|:|then|do|,\s*then)\s*/i, '');
  if ((m = /^(?:when(?:ever)?|each\s+time|every\s+time|once|as\s+soon\s+as)\s+(?:i\s+open\s+)?(?:the\s+|this\s+|my\s+)?(?:workbook|file|app|meebi)\s*(?:opens|is\s+opened|loads|starts)?\b(.*)$/i.exec(t)) || (m = /^on\s+open(?:ing)?(?:\s+the\s+(?:workbook|file))?\b(.*)$/i.exec(t)))
    return { trigger: { kind: 'open' }, rest: after(m[1]) };
  if ((m = /^every\s+(\d+|an?|one)?\s*(minutes?|mins?|hours?|hrs?)\b(?:\s+while\s+(?:meebi|the\s+app|it)\s+is\s+open)?(.*)$/i.exec(t))) {
    const n = !m[1] || /^(an?|one)$/i.test(m[1]) ? 1 : Number(m[1]);
    return { trigger: { kind: 'timer', minutes: /^h/i.test(m[2]) ? n * 60 : n }, rest: after(m[3]) };
  }
  if ((m = /^(?:when(?:ever)?|after|each\s+time|every\s+time)\s+(?:i\s+refresh|you\s+refresh|i've\s+refreshed)\s+(.+?)(?=,|\s+then\s|$)(.*)$/i.exec(t)) || (m = /^(?:when(?:ever)?|after|each\s+time|every\s+time)\s+(.+?)\s+(?:is|are|gets|get|has\s+been|have\s+been)\s+refreshed\b(.*)$/i.exec(t))) {
    const what = clean(put(m[1]).replace(/\b(?:the\s+)?(?:queries|query|data)\b/gi, ' ').replace(/\s+/g, ' '));
    const queries = !what || /^(?:any|all|every|a|anything|everything)$/i.test(what) ? [] : listOf(what);
    return { trigger: { kind: 'refresh', queries }, rest: after(m[2]) };
  }
  if ((m = /^(?:add|make|create|put|place|give\s+me)\s+(?:a\s+)?button\s+(?:on\s+(?:the\s+)?(?:sheet\s+)?(\S+)\s+)?(?:called|named|labelled|labeled|saying|that\s+says)?\s*(.+?)\s+(?:that|which|to|so\s+it|so\s+that\s+it)\s+(.*)$/i.exec(t))) {
    const label = clean(put(m[2])) || 'Run';
    return { trigger: { kind: 'button', sheet: m[1] ? clean(put(m[1])) : '', label }, rest: m[3].replace(/^(?:will\s+|can\s+|should\s+)/i, '') };
  }
  if ((m = /^(?:when(?:ever)?|each\s+time|every\s+time|if\s+ever)\s+(?:a\s+cell\s+in\s+|anything\s+in\s+|any\s+cell\s+in\s+|cells?\s+)?([A-Z]{1,3}\d+(?::[A-Z]{1,3}\d+)?)\s+(?:on\s+(?:sheet\s+)?(.+?)\s+)?(?:changes|is\s+changed|is\s+edited|is\s+updated|changes\s+value)\b(.*)$/i.exec(t)))
    return { trigger: { kind: 'change', sheet: m[2] ? clean(put(m[2])) : '', range: m[1].toUpperCase() }, rest: after(m[3]) };
  if ((m = /^(?:when(?:ever)?|each\s+time|every\s+time)\s+(?:a\s+|the\s+|any\s+)?(.+?)\s+(changes\s+to|becomes|is\s+changed\s+to|is\s+set\s+to|turns(?:\s+to|\s+into)?|is\s+marked(?:\s+as)?|is\s+updated\s+to|goes\s+(?:above|over|below|under)|rises\s+above|climbs\s+above|drops\s+below|falls\s+below|dips\s+below|exceeds|is\s+(?:more|greater|higher|less|lower)\s+than|reaches|hits|is\s+cleared|is\s+emptied|is\s+filled(?:\s+in)?|=|equals|is)\s*(.*)$/i.exec(t))) {
    let subject = m[1], sheet = '';
    const on = /^(.+?)\s+(?:on|in)\s+(?:the\s+)?(?:sheet\s+)?(.+?)(?:\s+sheet)?$/i.exec(subject);
    if (on) { subject = on[1]; sheet = clean(put(on[2])); }
    subject = subject.replace(/\s+(?:column|field)$/i, '').replace(/^(?:column|field)\s+/i, '').replace(/^(?:value\s+(?:of|in)\s+)/i, '');
    if (/^(?:row|rows|cell|cells|value|anything)$/i.test(subject)) return null;
    const op = OPS.find(([re]) => re.test(m![2]))?.[1] ?? 'eq';
    if (op === 'blank' || op === 'notBlank') return { trigger: { kind: 'change', sheet, column: clean(put(subject)), op }, rest: after(m[3]) };
    // the value runs up to the comma or "then" that starts the steps
    const vm = op === 'eq' ? /^(.+?)(?:\s*,\s*|\s+then\s+|\s*:\s*|$)(.*)$/i.exec(m[3]) : new RegExp(`^${NUM}\\s*(?:,\\s*|\\s+then\\s+|$)(.*)$`, 'i').exec(m[3]);
    if (!vm) return null;
    const value = op === 'eq' ? clean(put(vm[1])) : vm[1].replace(/,/g, '');
    return { trigger: { kind: 'change', sheet, column: clean(put(subject)), op, value }, rest: vm[2] };
  }
  if ((m = /^(?:when(?:ever)?|each\s+time|every\s+time)\s+(?:a\s+|the\s+|any\s+)?(.+?)\s+(?:value\s+)?(?:changes|is\s+changed|is\s+edited|is\s+updated)\b(.*)$/i.exec(t))) {
    let subject = m[1], sheet = '';
    const on = /^(.+?)\s+(?:on|in)\s+(?:the\s+)?(?:sheet\s+)?(.+?)(?:\s+sheet)?$/i.exec(subject);
    if (on) { subject = on[1]; sheet = clean(put(on[2])); }
    subject = subject.replace(/\s+(?:column|field)$/i, '').replace(/^(?:column|field)\s+/i, '');
    if (/^(?:row|rows|cell|cells|anything|something|data)$/i.test(subject)) return { trigger: { kind: 'change', sheet }, rest: after(m[2]) };
    return { trigger: { kind: 'change', sheet, column: clean(put(subject)) }, rest: after(m[2]) };
  }
  return null;
}

// Steps

function readAction(raw: string, put: (s: string) => string): AutomationAction {
  const s = raw.trim().replace(/^(?:and\s+|then\s+|also\s+|please\s+)+/i, '').replace(/[.!]+$/, '')
    // "a button that copies rows", "every hour it sends me a reminder"
    .replace(/^(?:it\s+)?(cop|notif)ies\b/i, '$1y').replace(/^(?:it\s+)?(refresh|reload)es\b/i, '$1')
    .replace(/^(?:it\s+)?(send|run|move|set|export|put|archive|save|download|mark|stamp|write|show|start|play|alert|tell|remind|warn|update|change|make)s\b/i, '$1');
  let m: RegExpExecArray | null;
  if ((m = /^(copy|send|archive|move|put)\s+(?:the\s+|that\s+|this\s+|it\s+|its\s+)?(?:changed\s+|whole\s+|same\s+)?(?:row|rows|record|line|entry)?\s*(?:over\s+)?(?:to|into|in|onto)\s+(?:the\s+)?(?:sheet\s+)?(.+?)(?:\s+sheet)?$/i.exec(s)) && !/\bwhere\b/i.test(s))
    return { kind: 'copyRow', to: clean(put(m[2])), ...(/^move$/i.test(m[1]) ? { move: true } : {}) };
  if ((m = /^copy\s+(?:all\s+)?(?:the\s+)?rows\s+(?:where|whose|with)\s+(.+?)\s+(?:is|=|equals)\s+(.+?)\s+(?:to|into)\s+(?:the\s+)?(?:sheet\s+)?(.+)$/i.exec(s)))
    return { kind: 'copyRows', to: clean(put(m[3])), where: { column: clean(put(m[1])), op: 'eq', value: clean(put(m[2])) } };
  if ((m = /^copy\s+(?:all\s+)?(?:the\s+)?rows\s+(?:of|from|on)\s+(?:the\s+)?(?:sheet\s+)?(.+?)\s+(?:to|into)\s+(?:the\s+)?(?:sheet\s+)?(.+)$/i.exec(s)))
    return { kind: 'copyRows', from: clean(put(m[1])), to: clean(put(m[2])) };
  if ((m = /^(?:run|start|play)\s+(?:the\s+)?(?:macro|script)\s+(.+)$/i.exec(s)) || (m = /^(?:run|start|play)\s+(?:the\s+)?(.+?)\s+(?:macro|script)$/i.exec(s)))
    return { kind: 'macro', macro: clean(put(m[1])) };
  if ((m = /^(?:refresh|reload|update)\s+(?:all|everything|all\s+(?:the\s+)?(?:queries|data)|the\s+data|data|every\s+query)$/i.exec(s))) return { kind: 'refresh', queries: [] };
  if ((m = /^(?:refresh|reload)\s+(?:the\s+)?(?:query\s+|queries\s+)?(.+?)(?:\s+(?:query|queries|data))?$/i.exec(s))) return { kind: 'refresh', queries: listOf(put(m[1])) };
  if ((m = /^(?:set|change|make|update)\s+(?:the\s+)?(?:cell\s+)?([A-Z]{1,3}\d+)\s+(?:on\s+(?:sheet\s+)?(.+?)\s+)?(?:to|=|as)\s+(.+)$/i.exec(s)))
    return { kind: 'setValue', cell: m[1].toUpperCase(), ...(m[2] ? { sheet: clean(put(m[2])) } : {}), value: clean(put(m[3])) };
  if ((m = /^(?:set|change|make|update|mark)\s+(?:the\s+|its\s+|their\s+)?(.+?)\s+(?:to|=|as)\s+(.+)$/i.exec(s)))
    return { kind: 'setValue', column: clean(put(m[1])), value: clean(put(m[2])) };
  if ((m = /^(?:put|write|stamp|add)\s+(.+?)\s+(?:in|into)\s+(?:the\s+)?(.+?)(?:\s+column)?$/i.exec(s)) && !/^button\b/i.test(m[1]))
    return { kind: 'setValue', column: clean(put(m[2])), value: clean(put(m[1])) };
  if ((m = /^(?:send|show|pop\s+up|give)\s+(?:me\s+)?(?:a\s+|an\s+)?(?:desktop\s+)?(?:notification|alert|message|reminder)(?:\s+(?:saying|that\s+says|with|:)\s*|\s+)?(.*)$/i.exec(s)) || (m = /^(?:notify|alert|tell|remind|warn)\s+(?:me|us|the\s+user)?\s*(?:that|saying|:|about|to)?\s*(.*)$/i.exec(s)))
    return { kind: 'notify', message: put(m[1]).replace(/^["']|["']$/g, '').trim() || 'Your automation ran' };
  if ((m = /^(?:export|save|download)\s+(?:it\s+|this\s+|the\s+workbook\s+|the\s+sheet\s+|the\s+report\s+|a\s+copy\s+)?(?:as\s+|to\s+|in\s+)?(?:an?\s+)?(pdf|excel|xlsx|csv)(?:\s+file|\s+copy)?(?:\s+(?:to|into|in)\s+(?:the\s+)?(?:folder\s+)?(.+?)(?:\s+folder)?)?$/i.exec(s))) {
    const f = m[1].toLowerCase();
    return { kind: 'export', format: f === 'excel' ? 'xlsx' : (f as 'pdf' | 'csv' | 'xlsx'), ...(m[2] ? { folder: put(m[2]) } : {}) };
  }
  return { kind: 'steps', english: put(s) };
}

/** Steps after the trigger: "copy the row to Archive and send me a notification". */
function readActions(rest: string, put: (s: string) => string): AutomationAction[] {
  const parts = rest.split(/\s*[,;]\s*(?:and\s+|then\s+)?|\s+(?:and\s+)?then\s+|\s+and\s+(?=(?:copy|move|send|archive|run|start|refresh|reload|set|change|mark|put|write|stamp|notify|alert|tell|remind|warn|show|export|save|download|update)\b)/i).filter(x => x.trim());
  return parts.map(p => readAction(p, put));
}

function automation(text: string): EnglishStep | null {
  const { t, put } = lift(text.trim().replace(/\s+/g, ' ').replace(/[.!]+$/, ''));
  const tr = readTrigger(t, put);
  if (!tr) return null;
  const actions = readActions(tr.rest, put);
  if (!actions.length) return { say: `${describeTrigger(tr.trigger)}: what should happen? Add a step after a comma, e.g. "copy the row to Archive"`, code: '' };
  const spec = { trigger: tr.trigger, actions, english: text.trim() };
  return { say: `Make an automation: ${describeTrigger(tr.trigger)}, ${actions.map(describeAction).join(', then ')}`, code: `wb.automate.add(${J(spec)});` };
}

// Model extras and the app

type Reader = (s: string, put: (x: string) => string, raw: (x: string) => string) => EnglishStep | null;

const READERS: Reader[] = [
  // hierarchies
  (s, put) => {
    const m = /^(?:add|create|make|build|set\s+up)\s+(?:a\s+|the\s+)?(?:drill\s+)?hierarchy(?:\s+(?:called|named)\s+(.+?))?(?:\s+(?:for|of|with|from|using|on|:)\s*|\s+)(?:levels\s+)?(.+?)(?:\s+(?:in|on|from)\s+(?:the\s+)?(?:table\s+)?(\S+)(?:\s+table)?)?$/i.exec(s);
    if (!m || !/,|\s(?:and|then)\s/i.test(m[2])) return null;
    const levels = listOf(put(m[2]));
    const name = m[1] ? clean(put(m[1])) : '';
    return { say: `Add a hierarchy ${levels.join(', then ')}`, code: `wb.model.addHierarchy(${J(name)}, ${m[3] ? J(clean(put(m[3]))) : 'undefined'}, ${J(levels)});` };
  },
  s => /^(?:find|suggest|detect|make|build|add|create)\s+(?:the\s+|all\s+(?:the\s+)?|my\s+)?(?:natural\s+)?hierarchies$/i.test(s) ? { say: 'Find the hierarchies in the data', code: 'wb.model.findHierarchies();' } : null,
  // roles
  (s, put) => {
    const m = /^(?:add|create|make|set\s+up)\s+(?:a\s+)?(?:security\s+|rls\s+)?role\s+(?:called\s+|named\s+)?(.+?)\s+(?:that|which|who|so\s+it|so\s+they)?\s*(?:can\s+)?(?:only\s+)?(?:sees?|shows?|views?|is\s+limited\s+to|gets?)\s+(?:only\s+)?(?:the\s+)?(.+)$/i.exec(s);
    if (!m) return null;
    const name = clean(put(m[1]));
    const what = m[2];
    let r: RegExpExecArray | null;
    if ((r = /^(?:their|his|her|my)\s+own\s+(?:rows|data|records)\s+(?:by|using|in|from|where)\s+(?:the\s+)?(.+?)(?:\s+column)?$/i.exec(what)))
      return { say: `Add a role ${name} that sees only the rows where ${clean(put(r[1]))} is the person viewing`, code: `wb.model.addRole(${J(name)}, ${J(clean(put(r[1])))}, "@user");` };
    if ((r = /^rows\s+where\s+(.+?)\s+(is\s+not|isn't|is|=|equals)\s+(.+)$/i.exec(what)) || (r = /^(.+?)\s+(is\s+not|isn't|is|=|equals)\s+(.+)$/i.exec(what)))
      return { say: `Add a role ${name} that sees only rows where ${clean(put(r[1]))} ${/not|n't/i.test(r[2]) ? 'is not' : 'is'} ${clean(put(r[3]))}`, code: `wb.model.addRole(${J(name)}, ${J(clean(put(r[1])))}, ${J((/not|n't/i.test(r[2]) ? 'not ' : '') + clean(put(r[3])))});` };
    // "sees Region North" or "sees North rows": a column then a value, or a value and the column found when it runs
    if ((r = /^(.+?)\s+(\S+)(?:\s+rows)?$/i.exec(what)))
      return { say: `Add a role ${name} that sees only rows where ${clean(put(r[1]))} is ${clean(put(r[2]))}`, code: `wb.model.addRole(${J(name)}, ${J(clean(put(r[1])))}, ${J(clean(put(r[2])))});` };
    return null;
  },
  (s, put, raw) => {
    const m = /^(?:add|create|make)\s+(?:a\s+)?(?:security\s+)?role\s+(?:called\s+|named\s+)?(.+?)\s+(?:with|using)\s+(?:the\s+)?(?:filter|rule|dax)\s+(.+)$/i.exec(s);
    return m ? { say: `Add a role ${clean(put(m[1]))} with the filter ${raw(m[2])}`, code: `wb.model.addRole(${J(clean(put(m[1])))}, "", "", ${J(raw(m[2]))});` } : null;
  },
  s => /^(?:stop\s+view(?:ing)?\s+as(?:\s+(?:a|the)\s+role)?|view\s+as\s+(?:myself|me|everyone|no\s+role|all)|see\s+(?:all|everything)\s+again|exit\s+view\s+as)$/i.test(s) ? { say: 'Stop viewing as a role', code: 'wb.model.stopViewAs();' } : null,
  (s, put) => {
    const m = /^(?:view|see|show|test|look\s+at)\s+(?:the\s+|my\s+)?(?:report|reports|dashboard|data|it|this)?\s*(?:as|for)\s+(?:the\s+)?(?:role\s+)?(.+?)(?:\s+role)?(?:\s+(?:as|for)\s+(?:user\s+)?(\S+@\S+|.+))?$/i.exec(s) ?? /^test\s+(?:the\s+)?role\s+(.+?)(?:\s+as\s+(.+))?$/i.exec(s);
    if (!m) return null;
    return { say: `View the reports as ${clean(put(m[1]))}${m[2] ? ` (${put(m[2])})` : ''}`, code: `wb.model.viewAs(${J(clean(put(m[1])))}${m[2] ? `, ${J(put(m[2]).trim())}` : ''});` };
  },
  // field parameters
  (s, put) => {
    const m = /^(?:add|create|make)\s+(?:a\s+)?field\s+parameter(?:\s+(?:called|named)\s+(.+?))?(?:\s+(?:for|with|of|to\s+(?:switch|pick|choose)\s+between|that\s+switches\s+between|between|:)\s*|\s+)(.+)$/i.exec(s);
    if (!m) return null;
    const fields = listOf(put(m[2]));
    return { say: `Add a field parameter to switch between ${fields.join(', ')}`, code: `wb.model.addFieldParameter(${J(m[1] ? clean(put(m[1])) : '')}, ${J(fields)});` };
  },
  (s, put) => {
    const m = /^(?:switch|set|change)\s+(?:the\s+)?(?:field\s+)?parameter\s+(.+?)\s+to\s+(.+)$/i.exec(s);
    return m ? { say: `Show ${clean(put(m[2]))} in ${clean(put(m[1]))}`, code: `wb.model.pick(${J(clean(put(m[1])))}, ${J(clean(put(m[2])))});` } : null;
  },
  // perspectives
  (s, put) => {
    const m = /^(?:add|create|make)\s+(?:a\s+)?perspective\s+(?:called\s+|named\s+)?(.+?)\s+(?:with|for|showing|that\s+shows|including|of)\s+(?:only\s+)?(?:the\s+)?(?:tables?\s+)?(.+?)(?:\s+tables?)?$/i.exec(s);
    if (!m) return null;
    const tables = listOf(put(m[2]));
    return { say: `Add a perspective ${clean(put(m[1]))} with ${tables.join(', ')}`, code: `wb.model.addPerspective(${J(clean(put(m[1])))}, ${J(tables)});` };
  },
  // calculated tables
  (s, put, raw) => {
    const m = /^(?:add|create|make|new)\s+(?:a\s+)?(?:new\s+)?calculated\s+table(?:\s+(?:called|named))?\s+(.+?)\s*(?:=|as|with|:|from)\s*(.+)$/i.exec(s);
    return m ? { say: `Add a calculated table ${clean(put(m[1]))}`, code: `wb.model.addCalcTable(${J(clean(put(m[1])))}, ${J(raw(m[2]))});` } : null;
  },
  s => /^(?:refresh|recalculate|update|rebuild)\s+(?:the\s+|all\s+(?:the\s+)?)?calculated\s+tables$/i.test(s) ? { say: 'Work out the calculated tables again', code: 'wb.model.refreshCalcTables();' } : null,
  (s, put) => {
    const m = /^(?:put|move|place)\s+(?:the\s+)?(?:column\s+|measure\s+|field\s+)?(.+?)\s+(?:in|into|under)\s+(?:the\s+|a\s+)?(?:display\s+)?folder\s+(?:called\s+|named\s+)?(.+)$/i.exec(s);
    return m ? { say: `Put ${clean(put(m[1]))} in the folder ${clean(put(m[2]))}`, code: `wb.model.setFolder(${J(clean(put(m[1])))}, ${J(clean(put(m[2])))});` } : null;
  },
  // automations by name
  s => /^(?:show|open|manage|list|see)\s+(?:my\s+|the\s+|all\s+)?automations?(?:\s+manager)?$/i.test(s) ? { say: 'Open the Automations manager', code: 'wb.app.automations();' } : null,
  (s, put) => {
    const m = /^(turn\s+off|switch\s+off|disable|pause|stop|turn\s+on|switch\s+on|enable|resume|run|delete|remove)\s+(?:the\s+)?automation\s+(?:called\s+|named\s+)?(.+?)(?:\s+now)?$/i.exec(s);
    if (!m) return null;
    const name = clean(put(m[2]));
    const verb = m[1].toLowerCase();
    if (verb === 'run') return { say: `Run the automation ${name} now`, code: `console.log(await wb.automate.run(${J(name)}));` };
    if (/delete|remove/.test(verb)) return { say: `Delete the automation ${name}`, code: `wb.automate.remove(${J(name)});` };
    const on = /on|enable|resume/.test(verb);
    return { say: `Turn ${on ? 'on' : 'off'} the automation ${name}`, code: `wb.automate.enable(${J(name)}, ${on});` };
  },
  // the app's helpers
  (s, put) => {
    const m = /^(?:open\s+|show\s+(?:me\s+)?)?(?:the\s+)?help(?:\s+cent(?:re|er))?(?:\s+(?:on|about|for|with)\s+(.+))?$/i.exec(s) ?? /^how\s+(?:do|can|would)\s+i\s+(.+?)\??$/i.exec(s);
    return m ? { say: m[1] ? `Open the help on "${put(m[1])}"` : 'Open the help centre', code: `wb.app.help(${J(m[1] ? put(m[1]) : '')});` } : null;
  },
  s => /^(?:start|take|show|run|begin|give\s+me|replay|restart)\s+(?:me\s+)?(?:the\s+|a\s+)?(?:guided\s+|product\s+|app\s+|quick\s+|welcome\s+)?tour$/i.test(s) ? { say: 'Start the guided tour', code: 'wb.app.tour();' } : null,
  s => /^(?:show|open|list|see)\s+(?:me\s+)?(?:the\s+|all\s+(?:the\s+)?)?(?:keyboard\s+)?shortcuts(?:\s+(?:sheet|list))?$/i.test(s) ? { say: 'Show the keyboard shortcuts', code: 'wb.app.shortcuts();' } : null,
  s => /^(?:show|open|see)\s+(?:me\s+)?(?:the\s+|my\s+)?(?:undo\s+)?history(?:\s+panel)?$|^what\s+did\s+i\s+(?:do|change)\??$/i.test(s) ? { say: 'Show the undo history', code: 'wb.app.history();' } : null,
  s => {
    const m = /^(turn\s+on|switch\s+on|use|enable|turn\s+off|switch\s+off|disable|stop\s+using)\s+(?:the\s+)?high[\s-]contrast(?:\s+(?:mode|theme|colours|colors))?$/i.exec(s);
    if (!m) return null;
    const on = !/off|disable|stop/i.test(m[1]);
    return { say: `Turn ${on ? 'on' : 'off'} high contrast`, code: `wb.app.highContrast(${on});` };
  },
  s => {
    const m = /^(?:open|load|show|give\s+me|try|start\s+with)\s+(?:me\s+)?(?:the\s+|a\s+|an\s+)?(sales|hr|people|staff|employees?|finance|financial|budget|inventory|stock)\s+(?:sample|example|demo)(?:\s+(?:workbook|file|data))?$/i.exec(s)
      ?? /^(?:open|load|show|give\s+me|try)\s+(?:me\s+)?(?:the\s+|a\s+|an\s+)?(?:sample|example|demo)(?:\s+(?:workbook|file|data))?\s+(?:for|of|about|on)\s+(\w+)$/i.exec(s);
    return m ? { say: `Open the ${m[1].toLowerCase()} sample workbook`, code: `await wb.app.sample(${J(m[1].toLowerCase())});` } : null;
  },
];

/**
 * A data preparation brief (Power Query and Data view steps with DAX definitions after them) runs
 * as one step that does every part and reports on each: wb.prepare(text).
 */
export function translateBrief(input: string): EnglishProgram | null {
  const plan = planBrief(input);
  if (!plan) return null;
  const steps = plan.steps.filter(s => s.action.kind !== 'note').map(s => ({ say: describePrep(s.action), code: '' }));
  const code = ['// A data preparation brief: every step is done and reported.', `for (const line of wb.prepare(${J(input.trim())})) console.log(line);`].join('\n');
  // the steps are shown before running; the last one carries the code that does them all
  return { steps: steps.map((st, i) => ({ ...st, code: i === steps.length - 1 ? code : '' })), code, problems: [] };
}

/** A program for these sentences, or null when they are not about automations, the model extras or the app. */
export function translateMore(input: string): EnglishProgram | null {
  const text = input.trim();
  if (!text) return null;
  const brief = translateBrief(text);
  if (brief) return brief;
  // an automation takes the whole sentence (its steps have commas and "then")
  const auto = automation(text.split('\n')[0]);
  if (auto && text.split('\n').filter(l => l.trim()).length === 1) return program(input, [auto]);
  const sentences = text.split(/\n+|(?<=[^\d])\.\s+|;\s*|\s*,?\s+then\s+/i).map(x => x.trim().replace(/[.!?]+$/, '').replace(/^(?:please|pls|kindly|can\s+you|could\s+you|i\s+want\s+to|i'd\s+like\s+to|let's|lets)\s+/i, '').replace(/\s+please$/i, '')).filter(Boolean);
  const steps: EnglishStep[] = [];
  for (const s of sentences) {
    const a = automation(s);
    if (a) { steps.push(a); continue; }
    const { t, put, raw } = lift(s);
    let hit: EnglishStep | null = null;
    for (const read of READERS) { hit = read(t, put, raw); if (hit) break; }
    if (!hit) return null;
    steps.push(hit);
  }
  return steps.length ? program(input, steps) : null;
}

function program(input: string, steps: EnglishStep[]): EnglishProgram {
  const problems = steps.filter(st => !st.code).map(st => st.say);
  const code = [
    '// Written in plain English:',
    ...input.trim().split('\n').map(l => `//   ${l}`),
    '',
    ...steps.filter(st => st.code).map((st, i) => `// ${i + 1}. ${st.say}\n${st.code}`),
  ].join('\n');
  return { steps: steps.filter(st => st.code), code, problems };
}
