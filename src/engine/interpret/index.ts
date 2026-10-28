// One interpreter for every request: a question, a chart, an edit, or a brief of many steps.
//
//   understand  → each sentence is classified (question, chart, edit, definition, note) and read
//                 into a typed reading: data, metric, filters, dates, operation and output
//   resolve     → every table, column, measure and value is matched against the open workbook
//                 (schema.ts), with short forms, typos and everyday words allowed
//   check       → the reading is validated as a task plan before anything changes; a word that
//                 fits two columns, a missing name or an instruction with no safe action is asked
//                 back as one short question with the real choices
//   act         → the caller previews the plan, runs it (one undo step) or answers from it
//
// Ask, the task tab, briefs and English macros all go through here, so they read English the same way.

import type { Model } from '../model';
import type { DateLevel } from '../types';
import { normalizeLanguage } from '../languageInput';
import { tidyQuestion } from '../english';
import { domainWords } from '../vocabulary';
import { planBrief, describeAction, stripListPrefix, PHASE, type PrepAction } from '../prepBrief';
import { workbookContext } from '../taskPlan/context';
import { validateTaskPlan } from '../taskPlan/validate';
import type { TaskPlan, TaskStep, TaskQuery, WorkbookContext } from '../taskPlan/contracts';
import { parseArithmetic } from '../taskPlan/arithmetic';
import { Schema, type Field } from './schema';
import { readQuery, chartOf, list, type QuerySpec, type Clarification } from './query';
import { tokenize, STOP } from './lexicon';
import { looksLikeFollowUp, readFollowUp } from './followup';

export { Schema } from './schema';
export type { QuerySpec, Clarification, Choice, Learn } from './query';
export { resume, explain, type Explanation } from './explain';

export type Intent = 'question' | 'chart' | 'edit' | 'note';
export interface Reading {
  /** the sentence as written */
  said: string;
  intent: Intent;
  /** what MeeBI understood, in plain words */
  meaning: string;
  query?: QuerySpec;
  actions?: PrepAction[];
}
export interface Interpretation {
  readings: Reading[];
  /** questions to answer before anything runs */
  clarifications: Clarification[];
  /** the checked plan (empty while a clarification is open) */
  plan: TaskPlan;
}

const EDIT_LEAD = /^(?:rename|re-name|call|name|set|change|convert|cast|format|remove|delete|drop|exclude|get\s+rid\s+of|trim|clean|tidy|upper[\s-]?case|lower[\s-]?case|capitali[sz]e|proper[\s-]?case|do\s+not|don'?t|never|avoid|summari[sz]e|create|add|build|generate|define|write|relate|link|connect|join|mark|sort\s+\S+(?:\s+\S+)*\s+by|hide|unhide|load|import|bring\s+in|validate|verify|preserve|keep\s+(?:the\s+)?blanks|leave\s+(?:the\s+)?blanks|replace|fill|split|merge|make\s+(?!a\s+(?:\w+\s+)?(?:chart|graph|plot|visual|card|pie|table\s+of))|turn)\b/i;
const TYPE_END = /\b(?:date\s*\/\s*time|datetime|dates?|fixed\s+decimal(?:\s+number)?|currency|decimals?(?:\s+numbers?)?|whole(?:\s+numbers?)?|integers?|percent(?:age)?s?|text|string|true\s*\/\s*false|boolean)(?:\s+(?:type|format|values?|columns?))?\s*\.?$/i;
const DEFINITION = /^[A-Za-z%][\w %&#/'-]{0,60}?\s*(?:\([^)]*\)\s*)?=\s*(?:[A-Za-z_][\w.]*\s*\(|'[^']+'\[|\[|[A-Za-z_]\w*\[)/;
const HEADING = /^(?:mandatory\s+data\s+preparation|data\s+preparation|base\s+dax.*|required\s+dax.*|dax\s+measures?|measures|steps?|tasks?|notes?|instructions?|deliverables?)$/i;
const EXPLAIN = /^(?:explain|describe|say|state|note|mention|document|justify)\b/i;

/** Question, chart, edit, or a note that asks for nothing to be done. */
export function classify(sentence: string): Intent {
  const s = stripListPrefix(sentence).trim();
  if (!s) return 'note';
  if (DEFINITION.test(s)) return 'edit';
  if (HEADING.test(s.replace(/[.:]+$/, ''))) return 'note';
  if (EXPLAIN.test(s)) return 'note';
  const lower = s.toLowerCase();
  // "make a bar chart …", "show … as a pie" are charts even though they start with a verb
  if (chartOf(lower).asked && !/^(?:rename|remove|delete|drop|hide)\b/i.test(s)) return 'chart';
  if (EDIT_LEAD.test(s)) {
    // "check total sales by region" is a question; "check X = Y + Z" or "check the types" is an edit
    if (/^(?:check|verify|validate)\b/i.test(s) && !/=|grain|duplicates?|blanks?|types?/i.test(s)) return 'question';
    return 'edit';
  }
  if (/^(?:check|verify|inspect)\s+(?:the\s+)?(?:grain|duplicates|data\s+types)/i.test(s)) return 'edit';
  // "Quantity = Whole Number", "counts to whole number", "Order Date as date"
  if (TYPE_END.test(s) && /\s(?:=|to|as|into|:|->|→)\s|^\S.*\s(?:should|must)\s+be\s/i.test(s)) return 'edit';
  return 'question';
}

/** The schema of the open workbook, cached per workbook state. */
const schemas = new WeakMap<object, Schema>();
export function schemaOf(model: Model): Schema {
  const hit = schemas.get(model.wb);
  if (hit) return hit;
  const s = Schema.fromModel(model, workbookContext(model));
  schemas.set(model.wb, s);
  return s;
}

/**
 * Read any request against the open workbook. With no model (only the outline of a workbook) the
 * same reading runs on names and types, without values.
 */
export interface InterpretOptions { /** the request before this one, so a follow-up keeps what still applies */ previous?: Interpretation }
export function interpret(request: string, model?: Model, ctx?: WorkbookContext, opts: InterpretOptions = {}): Interpretation {
  const context = ctx ?? (model ? workbookContext(model) : undefined);
  const schema = model ? schemaOf(model) : context ? Schema.fromContext(context) : undefined;
  const out: Interpretation = { readings: [], clarifications: [], plan: { version: 1, summary: 'Interpreted request', clarifications: [], steps: [] } };
  let text = normalizeLanguage(request ?? '').replace(/\r/g, '').trim();
  if (!text) { out.clarifications.push({ question: 'What would you like me to do?', choices: [] }); return finish(out, context); }
  if (text.length > 24000) { out.clarifications.push({ question: 'That request is longer than 24,000 characters. Split it into smaller parts.', choices: [] }); return finish(out, context); }
  if (!schema || !schema.tables.length && !(context?.sheets.length)) { out.clarifications.push({ question: 'There is no data open yet. Load a file or a sheet first.', choices: [] }); return finish(out, context); }
  const domain = model ? domainWords(model) : new Set<string>();
  text = exclusionIntoQuestion(text);
  text = sentencesOnLines(text);

  // One sentence, or several lines/steps. A brief of preparation steps is read by the shared brief
  // grammar (it keeps DAX definitions whole); everything else is read sentence by sentence.
  const lines = text.split('\n').map(l => l.trim()).filter(Boolean);
  // a follow-up to the last request ("same chart for Enterprise only", "and in 2025?") carries it on
  const prev = opts.previous?.readings.filter(r => r.query).at(-1)?.query;
  if (prev && lines.length === 1 && schema.tables.length) {
    const said = stripListPrefix(text);
    const tidy = tidyQuestion(said, domain).text;
    const cue = looksLikeFollowUp(tidy);
    const own = cue ? null : readQuery(tidy, schema);
    if (cue || (own && 'clarify' in own)) {
      const f = readFollowUp(tidy, prev, schema);
      if (f && 'spec' in f) { out.readings.push({ said, intent: f.spec.chart ? 'chart' : 'question', meaning: describeQuery(f.spec), query: f.spec }); return finish(out, context); }
      if (f && cue) { out.clarifications.push(f.clarify); out.readings.push({ said, intent: 'question', meaning: f.clarify.question }); return finish(out, context); }
    }
  }
  const multi = lines.length > 1 || /;\s*\S|\.\s+[A-Z]/.test(text);
  const editLike = lines.some(l => classify(l) === 'edit');
  if (multi && editLike) readBrief(text, schema, domain, out);
  else for (const line of lines.length > 1 ? lines : [text]) readSentence(line, schema, domain, out);
  return finish(out, context);
}

/**
 * "Don't count cancelled accounts. How many accounts?" is one question with an exclusion, not a rule
 * plus a question: it is read as "how many accounts excluding cancelled accounts". Briefs of several
 * steps keep their rules as rules.
 */
const RULE_FIRST = /^(?:please\s+)?(?:do\s+not|don'?t|never)\s+(?:count|include|consider|use)\s+(.+?)\s*[.;,]\s+(.+)$/is;
const RULE_LAST = /^(.+?)\s*[.;,]?\s+(?:but\s+|and\s+)?(?:do\s+not|don'?t)\s+(?:count|include|consider|use)\s+(.+?)[.!]?$/is;
export function exclusionIntoQuestion(text: string): string {
  if (text.includes('\n')) return text;
  const first = RULE_FIRST.exec(text);
  if (first && classify(first[2]) !== 'edit' && classify(first[2]) !== 'note') return `${first[2].replace(/[?.!]+$/, '')} excluding ${first[1]}`;
  const last = RULE_LAST.exec(text);
  if (last && classify(last[1]) !== 'edit' && classify(last[1]) !== 'note') return `${last[1].replace(/[?.!]+$/, '')} excluding ${last[2]}`;
  return text;
}

/**
 * One line with several sentences ("set Invoice Date to date. load Billing"; "chart billed by month.
 * before that set Billed to decimal") is read as one step per line. Words that only say the order
 * ("before that", "first", "then") are dropped: steps run in the order their dependencies need
 * (load, rename, types, calculations, checks, then questions and charts), whatever order they came in.
 */
const ABBREV = /\b(?:no|nos|vs|e\.g|i\.e|etc|mr|mrs|dr|st|approx|incl|excl|qty|amt)\.$/i;
const ORDER_WORDS = /^(?:before\s+(?:that|this|doing\s+that)|but\s+first|first(?:ly)?|then|after\s+(?:that|this)|afterwards|finally|next|and\s+then|also)[,:]?\s+/i;
export function sentencesOnLines(text: string): string {
  if (text.includes('\n')) return text.split('\n').map(l => l.replace(ORDER_WORDS, '')).join('\n');
  const parts: string[] = [];
  let start = 0;
  for (const m of text.matchAll(/(;\s+|\.\s+(?=[a-z]))/gi)) {
    const end = m.index!;
    const piece = text.slice(start, end + (m[0].startsWith('.') ? 1 : 0));
    if (m[0].startsWith('.') && ABBREV.test(piece)) continue;
    parts.push(piece.replace(/[;.]\s*$/, '').trim());
    start = end + m[0].length;
  }
  parts.push(text.slice(start).trim());
  const steps = parts.filter(Boolean).map(p => p.replace(ORDER_WORDS, ''));
  // each step keeps its full stop, so a brief reader does not join it to the next line
  return steps.length > 1 ? steps.map(p => (/[.!?:]$/.test(p) ? p : `${p}.`)).join('\n') : text;
}

function readSentence(sentence: string, schema: Schema, domain: ReadonlySet<string>, out: Interpretation) {
  const said = stripListPrefix(sentence);
  const intent = classify(said);
  if (intent === 'note') { out.readings.push({ said, intent, meaning: noteMeaning(said) }); return; }
  if (intent === 'edit') { readEdits(said, schema, out, true); return; }
  const tidy = tidyQuestion(said, domain).text;
  const r = readQuery(tidy, schema);
  if ('clarify' in r) { out.clarifications.push(r.clarify); out.readings.push({ said, intent, meaning: r.clarify.question }); return; }
  const q = r.spec;
  if (intent === 'chart' && !q.chart) q.chart = q.groupBy.some(g => g.level) ? 'line' : q.groupBy.length ? 'column' : 'card';
  out.readings.push({ said, intent: q.chart ? 'chart' : 'question', meaning: describeQuery(q), query: q });
}

/** A brief: the shared brief grammar first, each step then checked against the workbook. */
function readBrief(text: string, schema: Schema, domain: ReadonlySet<string>, out: Interpretation) {
  const plan = planBrief(text, { singleTask: true });
  if (!plan) { for (const l of text.split('\n')) if (l.trim()) readSentence(l, schema, domain, out); return; }
  let subject: string | undefined;
  /** tables renamed earlier in the brief: new name → the name the workbook has now */
  const was = new Map<string, string>();
  for (const step of plan.steps) {
    const a = step.action;
    if (a.kind === 'note' || a.kind === 'unknown') {
      const intent = classify(step.said);
      if (intent === 'question' || intent === 'chart') {
        const before = out.clarifications.length;
        // the brief reader drops a trailing "(higher is better)"; the question keeps it
        const line = text.split('\n').map(l => stripListPrefix(l).trim().replace(/\.$/, '')).find(l => l.startsWith(step.said) && /^\s*\([^)]*\)\s*$/.test(l.slice(step.said.length)));
        readSentence(line ?? step.said, schema, domain, out);
        // prose that is not a question after all is a note, not a blocker
        if (a.kind === 'note' && out.clarifications.length > before && !/^(?:which|what|who|whose|how|where|when|is|are|does|do|did|can)\b|\?\s*$/i.test(step.said.trim())) { out.clarifications.length = before; out.readings.pop(); out.readings.push({ said: step.said, intent: 'note', meaning: noteMeaning(step.said) }); }
        continue;
      }
      if (a.kind === 'note' || intent === 'note') { out.readings.push({ said: step.said, intent: 'note', meaning: noteMeaning(step.said) }); continue; }
      out.clarifications.push({ question: `I cannot tell what to change for "${step.said}". Say it as one action, for example "set Quantity to Whole Number" or "remove the Notes column".`, choices: [] });
      out.readings.push({ said: step.said, intent: 'edit', meaning: 'Not understood' });
      continue;
    }
    const resolved = resolveAction(a, schema, subject, subject ? was.get(subject.toLowerCase()) : undefined);
    if ('clarify' in resolved) { out.clarifications.push(resolved.clarify); out.readings.push({ said: step.said, intent: 'edit', meaning: resolved.clarify.question }); continue; }
    // a step about "the table" before any table was named works on the only (or named) table
    if (!subject && resolved.actions.some(needsTable)) {
      const home = tableFor(resolved.actions.find(needsTable)!, schema);
      if (home) { resolved.actions.unshift({ kind: 'load', source: home }); }
      else if (schema.tables.length > 1) { const c = whichTable(step.said, schema); out.clarifications.push(c); out.readings.push({ said: step.said, intent: 'edit', meaning: c.question }); continue; }
    }
    for (const act of resolved.actions) {
      if (act.kind === 'load') subject = schema.table(act.source)?.name ?? act.source;
      if (act.kind === 'rename' && (!act.from || act.from === subject)) { const origin = (subject && was.get(subject.toLowerCase())) ?? act.from ?? subject; if (origin) was.set(act.to.toLowerCase(), origin); subject = act.to; }
    }
    out.readings.push({ said: step.said, intent: 'edit', meaning: resolved.actions.map(describeAction).join('; '), actions: resolved.actions });
  }
}

/** One edit sentence (or a few joined by "and then"), each action resolved. */
function readEdits(said: string, schema: Schema, out: Interpretation, single: boolean) {
  const plan = planBrief(said, { singleTask: single });
  const steps = plan?.steps.filter(s => !(s.action.kind === 'note' && /^(?:create|add|make|write|define)\s+(?:a\s+|an\s+|the\s+)?(?:new\s+)?(?:calculated\s+)?(?:measure|column|table)s?$/i.test(s.said))) ?? [];
  if (!steps.length) { out.clarifications.push({ question: `I cannot tell what to change for "${said}".`, choices: [] }); return; }
  const actions: PrepAction[] = [];
  for (const s of steps) {
    if (s.action.kind === 'note') { out.readings.push({ said: s.said, intent: 'note', meaning: noteMeaning(s.said) }); continue; }
    if (s.action.kind === 'unknown') {
      out.clarifications.push({ question: editHelp(s.said, schema), choices: [] });
      out.readings.push({ said: s.said, intent: 'edit', meaning: 'Not understood' });
      continue;
    }
    const r = resolveAction(s.action, schema, undefined);
    if ('clarify' in r) { out.clarifications.push(r.clarify); out.readings.push({ said: s.said, intent: 'edit', meaning: r.clarify.question }); continue; }
    let asked = false;
    for (const a of r.actions) {
      const loose = !actions.some(x => x.kind === 'load') && needsTable(a);
      const home = loose ? tableFor(a, schema) : undefined;
      if (loose && !home && schema.tables.length > 1) { const c = whichTable(s.said, schema); out.clarifications.push(c); out.readings.push({ said: s.said, intent: 'edit', meaning: c.question }); asked = true; break; }
      if (home) actions.push({ kind: 'load', source: home });
      actions.push(a);
    }
    if (asked) continue;
  }
  if (actions.length) out.readings.push({ said, intent: 'edit', meaning: actions.map(describeAction).join('; '), actions });
}

function editHelp(said: string, schema: Schema): string {
  if (/^rename\b/i.test(said)) {
    const cols = /\bcolumn\b/i.test(said);
    return cols ? `Which column should I rename, and to what? For example "rename ${schema.fields.find(f => f.kind === 'column')?.name ?? 'Amount'} to Revenue".` : 'What should the new name be? For example "rename the table to Sales".';
  }
  return `I cannot tell what to change for "${said}". Say it as one action, for example "set Quantity to Whole Number" or "remove the Notes column".`;
}

/** Actions that work on "the current table". */
function needsTable(a: PrepAction): boolean {
  return ['types', 'summarize', 'text', 'hierarchy', 'remove', 'removeRows', 'audit', 'column', 'measure', 'countAs'].includes(a.kind) || (a.kind === 'calendar' && !!a.on);
}
/** The table such an action is about: the one its DAX names, else the only table. */
function tableFor(a: PrepAction, schema: Schema): string | undefined {
  if ((a.kind === 'measure' || a.kind === 'column') && a.dax) {
    const ref = /(?:'([^']+)'|([A-Za-z_][\w ]*?))\s*\[/.exec(a.dax);
    const t = ref && schema.table(ref[1] ?? ref[2]);
    if (t) return t.name;
  }
  if (schema.tables.length === 1) return schema.tables[0].name;
  // several tables: the one holding every column the action names; never the largest by default
  const named = actionColumns(a);
  const fits = schema.tables.filter(t => t.fields.some(f => f.kind === 'column') && named.length > 0 && named.every(n => t.fields.some(f => f.name.toLowerCase() === n.toLowerCase())));
  return fits.length === 1 ? fits[0].name : undefined;
}
function actionColumns(a: PrepAction): string[] {
  const x = a as Record<string, unknown>;
  const out: string[] = [];
  for (const k of ['columns', 'levels', 'on']) {
    const v = x[k];
    if (typeof v === 'string') out.push(...v.split(/\s*,\s*/).filter(Boolean));
    else if (Array.isArray(v)) out.push(...v.filter((s): s is string => typeof s === 'string'));
  }
  return out;
}
/** "Which table should I change?", with each table as a choice that names it. */
function whichTable(said: string, schema: Schema): Clarification {
  const ts = schema.tables.filter(t => t.fields.some(f => f.kind === 'column'));
  return { question: `Which table should "${said}" change: ${list(ts.map(t => t.name))}?`, choices: ts.slice(0, 6).map(t => ({ label: t.name, ask: `load ${t.name}. ${said}` })) };
}

type Resolved = { actions: PrepAction[] } | { clarify: Clarification };

/** Names in an action made exact: tables, columns and groups of columns ("the dates", "amounts"). */
export function resolveAction(a: PrepAction, schema: Schema, subject: string | undefined, origin?: string): Resolved {
  const home = ((origin ?? subject) ? schema.table((origin ?? subject)!) : undefined) ?? (schema.tables.length === 1 ? schema.tables[0] : undefined);
  /** the table as the workbook knows it now (before a rename earlier in the same brief) */
  const tableName = origin ?? subject ?? home?.name;
  /** the table as later steps call it */
  const shownName = subject ?? home?.name;
  const col = (phrase: string, table = tableName): { name?: string; clarify?: Clarification } => {
    const p = phrase.trim().replace(/^(?:the|a|an)\s+/i, '').replace(/\s+(?:columns?|fields?)$/i, '');
    const ref = /^'?(.+?)'?\s*\[(.+)\]$/.exec(p);
    if (ref) {
      const renamed = shownName && ref[1].toLowerCase() === shownName.toLowerCase() && tableName ? tableName : undefined;
      const t = schema.table(renamed ?? ref[1]) ?? schema.linkTable(ref[1])[0]?.table;
      if (!t) return { name: p };
      const inner = col(ref[2], t.name);
      return inner.name ? { name: `${renamed ? ref[1] : t.name}[${inner.name}]` } : inner;
    }
    const fields = schema.fields.filter(f => f.kind === 'column' && (!table || f.table.toLowerCase() === table.toLowerCase()));
    const exact = fields.find(f => f.name.toLowerCase() === p.toLowerCase());
    if (exact) return { name: exact.name };
    if (!fields.length) return { name: p };
    const c = schema.link(p, { table: fields[0].table, min: 0.72 }).filter(x => x.field.kind === 'column');
    if (!c.length) return { clarify: { question: `There is no column "${p}"${table ? ` in ${table}` : ''}. Which column do you mean?`, choices: fields.slice(0, 6).map(f => ({ label: f.name, ask: f.name })) } };
    const near = c.filter(x => x.score >= c[0].score - 0.04 && x.field !== c[0].field);
    if (near.length) return { clarify: { question: `Which column is "${p}": ${list([c[0], ...near].slice(0, 4).map(x => x.field.name))}?`, choices: [c[0], ...near].slice(0, 4).map(x => ({ label: x.field.name, ask: x.field.name })) } };
    return { name: c[0].field.name };
  };
  const cols = (phrases: string[]): { names: string[]; clarify?: Clarification } => {
    const names: string[] = [];
    for (const p of phrases) {
      const group = schema.group(p, tableName);
      if (group) { if (!group.length) return { names, clarify: { question: `${tableName ?? 'The table'} has no ${p} columns. Which columns do you mean?`, choices: [] } }; names.push(...group.map(f => f.name)); continue; }
      const r = col(p);
      if (r.clarify) return { names, clarify: r.clarify };
      if (r.name) names.push(r.name);
    }
    return { names: [...new Set(names)] };
  };
  const split = (s: string) => s.split(/\s*,\s*(?:and\s+|&\s+)?|\s+(?:and|&)\s+/i).map(x => x.trim()).filter(Boolean);

  switch (a.kind) {
    case 'load': {
      const t = schema.table(a.source) ?? schema.linkTable(a.source)[0]?.table;
      return { actions: [{ ...a, source: t?.name ?? a.source }] };
    }
    case 'rename': {
      let from = a.from;
      if (from) { const t = schema.table(from) ?? schema.linkTable(from)[0]?.table; if (t) from = t.name; }
      else if (subject) from = subject;
      else if (schema.tables.length === 1) from = schema.tables[0].name;
      else return { clarify: { question: `Which table should be renamed to ${a.to}: ${list(schema.tables.map(t => t.name))}?`, choices: schema.tables.map(t => ({ label: t.name, ask: `rename ${t.name} to ${a.to}` })) } };
      return { actions: [{ ...a, from }] };
    }
    case 'types': {
      const r = cols(split(a.columns));
      return r.clarify ? { clarify: r.clarify } : { actions: [{ ...a, columns: r.names.join(', ') }] };
    }
    case 'remove': case 'summarize': case 'text': {
      const r = cols(a.columns.flatMap(split));
      return r.clarify ? { clarify: r.clarify } : { actions: [{ ...a, columns: r.names }] };
    }
    case 'hierarchy': {
      const r = cols(a.levels);
      return r.clarify ? { clarify: r.clarify } : { actions: [{ ...a, levels: r.names }] };
    }
    case 'calendar': {
      if (!a.on) return { actions: [a] };
      const r = col(a.on);
      return r.clarify ? { clarify: r.clarify } : { actions: [{ ...a, on: r.name }] };
    }
    case 'relate': {
      const side = (s: string) => (/\[/.test(s) ? col(s) : (() => { const t = schema.table(s); if (t) return { name: s }; const r = col(s); return r.name && shownName ? { name: `${shownName}[${r.name}]` } : r; })());
      const x = side(a.a), y = side(a.b);
      if (x.clarify) return { clarify: x.clarify };
      if (y.clarify) return { clarify: y.clarify };
      return { actions: [{ ...a, a: x.name ?? a.a, b: y.name ?? a.b }] };
    }
    case 'markDate': {
      const t = schema.table(a.table) ?? schema.linkTable(a.table)[0]?.table;
      return { actions: [{ ...a, table: t?.name ?? a.table }] };
    }
    case 'sortBy': {
      const t = a.table ?? tableName;
      const c1 = col(a.column, t), c2 = col(a.by, t);
      if (c1.clarify) return { clarify: c1.clarify };
      if (c2.clarify) return { clarify: c2.clarify };
      return { actions: [{ ...a, table: a.table ?? shownName, column: c1.name ?? a.column, by: c2.name ?? a.by }] };
    }
    case 'audit': {
      if (a.mode === 'blanks') { const r = cols(a.columns ?? []); return r.clarify ? { clarify: r.clarify } : { actions: [{ ...a, columns: r.names }] }; }
      if (a.mode === 'identity' && a.expression && tableName) {
        const t = schema.table(tableName);
        const names = t?.fields.filter(f => f.kind === 'column').map(f => f.name) ?? [];
        for (const side of a.expression.split('=')) {
          try { parseArithmetic(side.trim(), names); } catch (e) { return { clarify: { question: `${(e as Error).message} Name the columns as they are in ${tableName}.`, choices: [] } }; }
        }
      }
      return { actions: [a] };
    }
    default: return { actions: [a] };
  }
}

/** Plain words for a reading ("Net Revenue (total) by Plan, Enterprise only, as a bar chart"). */
export function describeQuery(q: QuerySpec): string {
  const aggWord: Record<string, string> = { sum: 'total', avg: 'average', count: 'count', countDistinct: 'number of different', min: 'lowest', max: 'highest', median: 'median' };
  const m = q.metrics.map(x => x.rows ? 'number of rows' : x.measure ? x.measure : x.agg === 'countDistinct' ? `number of different ${x.field}` : `${aggWord[x.agg ?? 'sum'] ?? x.agg} ${x.field}`);
  const g = q.groupBy.map(x => (x.level ? `${x.column} (${x.level})` : x.column));
  const f = q.filters.map(x => x.op === 'in' ? `${x.column} is ${list(x.values ?? [], 'or')}` : x.op === 'between' ? `${x.column} in the chosen period` : x.op === 'blank' ? `${x.column} is blank` : x.op === 'notBlank' ? `${x.column} is filled` : `${x.column} ${({ eq: 'is', neq: 'is not', gt: 'above', gte: 'at least', lt: 'below', lte: 'at most' } as Record<string, string>)[x.op] ?? x.op} ${x.value}`);
  const rank = q.topN ? `${q.sort === 'asc' ? 'bottom' : 'top'} ${q.topN}` : q.sort ? `sorted ${q.sort === 'asc' ? 'lowest' : 'highest'} first` : '';
  return [`${list(m, 'and')} from ${q.table}`, g.length ? `by ${list(g, 'and')}` : '', f.length ? `where ${list(f, 'and')}` : '', rank, q.chart ? `as a ${q.chart} chart` : ''].filter(Boolean).join(', ');
}

function noteMeaning(s: string): string {
  if (HEADING.test(s.replace(/[.:]+$/, ''))) return 'Heading';
  if (/zero[\s-]*fill|fill\w*\s+(?:them|blanks?|with\s+zero)/i.test(s)) return 'Explained with the blank check: a blank means not recorded, while zero is a real value. Filling blanks with zero would pull averages down and make missing dates look like real ones.';
  if (/^(?:do\s+not|don'?t|never|avoid)\b/i.test(s)) return 'Kept as a rule; any measure that breaks it is flagged.';
  return 'Noted; nothing to change.';
}

/** The query of a reading as a task step (validated with the rest of the plan). */
export function taskQuery(q: QuerySpec): TaskQuery {
  const levels: Record<string, DateLevel> = {};
  for (const g of q.groupBy) if (g.level) levels[g.column] = g.level;
  return {
    table: q.table,
    groupBy: q.groupBy.map(g => g.column),
    metrics: q.metrics.map(m => m.rows ? { rows: true, aggregation: 'count' as const } : m.measure ? { measure: m.measure } : { column: m.field!, aggregation: m.agg }),
    filters: q.filters.map(f => ({ column: f.column, op: f.op, ...(f.value !== undefined ? { value: f.value } : {}), ...(f.value2 !== undefined ? { value2: f.value2 } : {}), ...(f.values ? { values: f.values } : {}) })),
    ...(q.topN ? { topN: q.topN } : {}),
    ...(Object.keys(levels).length ? { levels } : {}),
    ...(q.sort ? { sort: q.sort } : {}),
  };
}

const DATA_ACTIONS = new Set(['audit']);

function finish(out: Interpretation, context: WorkbookContext | undefined): Interpretation {
  // each question back knows the sentence it is about, so answering it changes only that sentence
  for (const c of out.clarifications) c.said ??= out.readings.find(r => r.meaning === c.question)?.said;
  const steps: TaskStep[] = [];
  const dep = () => (steps.length ? [steps[steps.length - 1].id] : []);
  // edits run in the same order a brief runs in (tables, types, calendar, relationships, measures, checks)
  const actions = out.readings.flatMap(r => r.actions ?? []).map((a, i) => ({ a, i })).sort((x, y) => PHASE[x.a.kind] - PHASE[y.a.kind] || x.i - y.i).map(x => x.a);
  for (const [i, a] of actions.entries()) {
    // the same table loaded twice in a row (once by the brief, once for a step about it) is one load
    const before = actions[i - 1];
    if (a.kind === 'load' && before?.kind === 'load' && before.source.toLowerCase() === a.source.toLowerCase()) continue;
    steps.push({ id: `step${steps.length + 1}`, dependsOn: dep(), kind: 'prepare', action: a, ...(a.kind === 'table' ? { outputColumns: tableColumns(a.dax) } : {}) });
  }
  // metrics a reading works out by a formula of its own are made as measures first (once each)
  const made = new Set((context?.measures ?? []).map(m => m.name.toLowerCase()));
  for (const r of out.readings) for (const d of r.query?.define ?? []) {
    if (made.has(d.name.toLowerCase())) continue;
    made.add(d.name.toLowerCase());
    steps.push({ id: `step${steps.length + 1}`, dependsOn: dep(), kind: 'prepare', action: { kind: 'measure', name: d.name, dax: d.dax } });
  }
  // questions run after the edits, so a table renamed by them is asked under its new name
  const renamed = new Map<string, string>();
  for (const a of actions) if (a.kind === 'rename' && a.from) renamed.set(a.from.toLowerCase(), a.to);
  const named = (q: QuerySpec): QuerySpec => { let t = q.table; for (let k = 0; k < 8 && renamed.has(t.toLowerCase()); k++) t = renamed.get(t.toLowerCase())!; return t === q.table ? q : { ...q, table: t }; };
  for (const r0 of out.readings) {
    const r = r0.query ? { ...r0, query: named(r0.query) } : r0;
    if (r.query) steps.push({ id: `step${steps.length + 1}`, dependsOn: dep(), kind: r.query.chart ? 'chart' : 'query', query: taskQuery(r.query), ...(r.query.chart ? { chartType: chartType(r.query.chart), title: title(r.query) } : {}) });
  }
  out.plan.summary = out.readings.filter(r => r.intent !== 'note').map(r => r.meaning).join(' · ').slice(0, 2000) || 'Nothing to do';
  out.plan.clarifications = out.clarifications.map(c => c.question);
  out.plan.steps = out.clarifications.length ? [] : steps;
  if (!out.clarifications.length && steps.length && context) {
    const check = validateTaskPlan(out.plan, context);
    if (check.problems.length) {
      out.clarifications.push(...check.problems.map(p => ({ question: p.message, choices: [] })));
      out.plan.clarifications = out.clarifications.map(c => c.question);
      out.plan.steps = [];
    }
  }
  if (!steps.length && !out.clarifications.length) out.plan.summary = 'Only notes: nothing to change or calculate.';
  void DATA_ACTIONS;
  return out;
}

function chartType(c: string): Extract<TaskStep, { kind: 'chart' }>['chartType'] {
  return (['bar', 'column', 'line', 'pie', 'donut', 'table', 'matrix', 'card', 'scatter', 'area'].includes(c) ? c : 'column') as never;
}
function title(q: QuerySpec): string {
  const m = q.metrics.map(x => x.rows ? 'Rows' : x.measure ?? (x.agg === 'countDistinct' ? `Count of ${x.field}` : x.agg === 'avg' ? `Average ${x.field}` : x.field)).join(' and ');
  return `${m}${q.groupBy.length ? ` by ${q.groupBy.map(g => g.level ? g.level[0].toUpperCase() + g.level.slice(1) : g.column).join(' and ')}` : ''}`;
}
/** Columns a DAX table definition makes: CALENDAR gives Date; ADDCOLUMNS adds its quoted names. */
function tableColumns(dax: string): string[] {
  const out: string[] = [];
  if (/\bCALENDAR(?:AUTO)?\s*\(/i.test(dax)) out.push('Date');
  for (const m of dax.matchAll(/"([^"]+)"\s*,/g)) if (!/^(?:MMM|MMMM|YYYY|yyyy|mmm|q|Q)$/.test(m[1]) && !out.includes(m[1])) out.push(m[1]);
  return out.length ? out : ['Value'];
}

/** Words of a request that matched nothing in the data (for the "I did not use" note). */
export function unusedWords(text: string, schema: Schema): string[] {
  return tokenize(text).filter(w => !STOP.has(w) && !schema.link(w, { min: 0.7 }).length);
}

/** Columns of a group word, for callers outside the interpreter (prep briefs). */
export function groupColumns(model: Model, phrase: string, table?: string): Field[] | null {
  return schemaOf(model).group(phrase, table);
}
