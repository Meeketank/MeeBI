import { normalizeLanguage } from '../languageInput';
// The assistant behind Ask: a conversation about the open data, worked out entirely in the app.
// It reads the question the way a person would (typos, short forms, "last year", "Q3 2024"),
// remembers what the last answer was about so follow-ups like "what about Furniture?", "and in
// 2023?" or "why?" carry on from it, reads the charts on the page being looked at, and answers
// in plain sentences with the real figures, the context around them and a chart.

import { compositeIndex, bareChartQuestion, derivedColumnAsk, measureAsk, rateChartAsk, honourChart } from './askCommands';
import type { Model } from '../model';
import { answerQuestion, worked } from '../interpret/answer';
import { checkAgainstReading, fromProofs, unchecked, workedOnce, recheck } from '../interpret/verify';
import type { Verification } from './types';
import type { FieldRef, VisualFilter } from '../types';
import { analyze, intentsOf } from '../analyst';
import { CONCERN } from '../analyst/index';
import { answer as chartAnswer, describeAnswer, matchPhrases, valueSynonyms } from '../nlq';
import { readQuestion } from '../vocabulary';
import { readPlan, norm, labelOfKey, phrasesFor, type Plan } from './read';
import { solvePlan, solveWhy } from './solve';
import { overview } from './overview';
import { readVisual, pointsOf, addsUp } from './charts';
import { fmt, pct, list, cap, tidy as clean } from './say';
import type { Reply, PageSeen, SeenVisual, Topic, AskContext } from './types';
import { translateEnglish } from '../../macros/english';
import { appAnswer } from './appAsk';
import { shapeChart, spreadAnswer } from './shape';
import { asksForList, asksForGraphOf, answerList, graphOfLast } from './lists';
import { englishToSql } from '../textToSql';
import { answerMeasures, MAKE_VERB } from './measureAsk';
import { answerSpec } from './pageSpec';
import { deepen } from './deepen';
import { aboutBlanks } from './blanks';
import { unknownMetric, whichDate, renameAsk, describeSchemaAsk } from './clarify';
import { rephrase, everydayAnswer, noActivityAnswer } from './everyday';
import { simplifySentence } from './sentence';
import { beforeAnswer, afterAnswer } from './guard';
import { crossTableSplit } from './crossSplit';
import { statsAnswer } from './statsAsk';
import { findBridge } from '../bridge';
import { linkOffers } from '../autoRelate';

export type { Reply, PageSeen, Turn, SeenVisual, Topic, AskContext } from './types';
export { readVisual } from './charts';

const WHY = /^\s*(and\s+)?why\b|\bwhy\s+(is|are|was|were|did|does|do|has|have|so)\b|\b(reason|reasons|cause[ds]?|caused|explain\s+why|what\s+happened|how\s+come)\b/i;
const SMALL = /^\s*(hi|hello|hey|hiya|good\s+(morning|afternoon|evening)|thanks|thank\s+you|thx|ok(ay)?|cool|great|nice|awesome)\b[\s!.]*$/i;
const HELP = /\b(what\s+can\s+you\s+do|help(\s+me)?$|how\s+do\s+i\s+use|what\s+(should|can)\s+i\s+ask|examples?)\b/i;
const OVERVIEW = /\b(summar(y|ise|ize)\s*(of\s*)?(the\s+|this\s+|my\s+)?(data|file|sheet|table|workbook|business)?|overview|tell\s+me\s+about\s+(the|this|my)\s+(data|file|sheet|table|business)|what('?s|\s+is)\s+(in\s+)?(this|the|my)\s+(data|file|sheet)|how\s+(are|is)\s+(we|the\s+business|business|it|things|sales)\s+(doing|going)|key\s+(insights?|takeaways?|points|findings)|highlights?|anything\s+interesting|what\s+stands\s+out|give\s+me\s+(the\s+)?(insights|summary))\b/i;
const PAGE = /\b(this|the|current|whole|my)\s+(page|dashboard|report|screen)\b|\b(summar(y|ise|ize)|explain|describe|walk\s+me\s+through)\s+(the\s+|this\s+)?(page|dashboard|report|charts|visuals)\b|\b(these|all\s+the|the)\s+(charts|visuals|graphs)\b/i;
// a command for the sheets ("make a new sheet with all the data", "rename the sheet Orders to Sales2024"):
// checked early too, so a metric-lookup guess never intercepts a rename or copy command first
const SHEET_BASE = /\b(?:make|create|add)\s+(?:a\s+|an\s+)?(?:new\s+)?(?:sheet|tab)\b|\b(?:in|into|to|on)\s+(?:a\s+)?new\s+(?:sheet|tab)\b|\b(?:copy|save|add)\s+all\s+(?:the\s+)?data\b|\bwrite\s+in\s+format\b|^\s*(?:please\s+)?(?:go\s+to|open|switch\s+to)\s+(?:the\s+)?(?:sheet|tab)\b|\brename\s+(?:the\s+)?(?:sheet|tab)\b|\b(?:freeze|lock|pin|fix|stick)\s+(?:the\s+)?(?:top\s+row|header(?:\s+row)?|heading(?:\s+row)?|headings|first\s+row|first\s+column|panes?)\b|\badd\s+(?:a\s+)?totals?\s+row\b|\bhighlight\s+(?:cells?|rows?)\b|\bhighlight\b.*\b(?:above|below|over|under|greater\s+than|less\s+than|more\s+than)\b|\b(?:duplicate|clone|(?:make\s+(?:a\s+)?copy\s+of))\s+(?:the\s+|this\s+|that\s+)?(?:sheet|tab)\b|\b(?:duplicate|clone|(?:make\s+(?:a\s+)?copy\s+of))\s+(?:it|this(?:\s+sheet)?)\b|\b(?:hide|unhide|protect|unprotect)\s+(?:the\s+)?(?:sheet|tab|worksheet)\b|\b(?:hide|unhide|protect|unprotect)\s+(?:it|this(?:\s+sheet)?)\b|\bmove\s+(?:the\s+)?(?:sheet|tab|worksheet)\b.*\bto\s+the\s+(?:start|beginning|front|end|back|last|first)\b|\bmove\s+(?:it|this(?:\s+sheet)?)\s+to\s+the\s+(?:start|beginning|front|end|back|last|first)\b|\bun-?freeze\b|\bremove\s+the\s+freeze\b|\b(?:unlock|unpin|unfix|unstick)\s+(?:the\s+)?(?:top\s+row|header(?:s|\s+row)?|heading(?:s|\s+row)?|first\s+row|first\s+column|panes?)\b|\b(?:bold|italic(?:ize|ise)?|underlin(?:e|ed|ing))\b.*\b(?:header(?:s|\s+row)?|heading(?:s|\s+row)?|first\s+row|titles?|top\s+row)\b|\b(?:merge|unmerge|split)\s+(?:the\s+)?(?:merged\s+)?cells?\b|\bcolumn\s+width\b|\bwidth\s+of\s+(?:the\s+)?\S+\s+column\b|\btab\s+colou?r\b|\binsert\s+(?:(?:a|an)\s+|\d+\s+)?rows?\s+(?:at|above|below)\b|\binsert\s+(?:a\s+)?column\s+(?:before|after)\b|\brow\s+height\b|\bauto-?filter\b|\b(?:protect|unprotect)\s+(?:the\s+)?workbook\b|\b(?:wrap|unwrap)\s+text\b|\b(?:hide|unhide|show)\s+column\b|\b(?:hide|unhide|show)\s+(?:the\s+)?\S+\s+column\b|\b(?:hide|unhide|show)\s+row\s+\d+\b|\b(?:find\s+and\s+)?replace\s+(?:all\s+)?\S+.*\bwith\b|\b(?:left|center|centre|right)[\s-]?align\b|\balign\s+(?:the\s+)?\S+\s+column\s+(?:left|center|centre|right)\b|\b(?:add|put|draw)\s+(?:a\s+)?border\s+around\b|\badd\s+(?:a\s+)?note\s+(?:to|on|saying)\b|\b(?:remove|delete)\s+(?:the\s+)?note\s+(?:from|on)\b|^link\s+\S+\s+to\s+\S+$|\badd\s+(?:a\s+)?(?:hyper-?)?link\s+(?:in|on|at)\b|\b(?:remove|delete)\s+(?:the\s+)?(?:hyper-?)?link\s+(?:from|on)\b|\b(?:add|insert)\s+(?:a\s+)?checkboxe?s?\b|^name\s+(?:the\s+range\s+)?\S+\s*(?:to|through|:)\s*\S+\s+(?:as\s+)?\S+$|\b(?:remove|delete)\s+(?:the\s+)?name(?:d\s+range)?\s+\S+\b|\badd\s+(?:a\s+)?drop-?down(?:\s+list)?\s+(?:to|in|on)\b|\b(?:remove|delete)\s+(?:the\s+)?drop-?down(?:\s+list)?\s+(?:from|on)\b|^(?:tidy\s+up|auto-?format|clean\s+up)\s+(?:the|this)\s+sheet$|\badd\s+(?:a\s+)?colou?r\s+scale\s+(?:to|on|in)\b|\badd\s+data\s+bars\s+(?:to|on|in)\b|\b(?:remove|delete|clear)\s+(?:the\s+)?conditional\s+format(?:ting)?\s+(?:from|on)\b|\badd\s+(?:a\s+)?comment\s+(?:to|on|saying)\b|\b(?:resolve|reopen)\s+(?:the\s+)?comment\s+(?:on|at)\b|\b(?:remove|delete)\s+(?:the\s+)?comment\s+(?:from|on)\b|\bsplit\s+(?:the\s+text\s+in\s+)?\S+.*\binto\s+columns\b|\bsplit\s+(?:the\s+text\s+in\s+)?\S+.*\b(?:using|by)\s+(?:a\s+)?(?:comma|space|tab|semicolon|pipe)\b|^(?:unlock|lock)\s+(?:the\s+range\s+)?\S+\s*(?:to|through|:)\s*\S+$|^auto-?fit\s+(?:all\s+)?(?:the\s+)?columns?\b|\b(?:insert|add|remove|delete)\s+(?:a\s+)?page\s*-?break\b|^(?:remove|delete|reset)\s+all\s+page\s*-?breaks$|\b(?:create|make|show|rename|duplicate)\s+(?:a\s+|the\s+)?filter\s+view\b|^close\s+(?:the\s+)?filter\s+view$|\b(?:remove|delete)\s+(?:the\s+)?filter\s+view\b/i;
// "sort by sales descending", "filter region east": a change to the sheet, done by the macro steps
const SORT_CMD = /^(?:please\s+)?sort\s+(?:the\s+(?:sheet|table|data|rows)\s+)?(?:by\s+\S+|\S+(?:\s+\S+)?\s+(?:desc(?:ending)?|asc(?:ending)?|high(?:est)?\s+to\s+low(?:est)?|low(?:est)?\s+to\s+high(?:est)?|largest\s+(?:to|first)|smallest\s+(?:to|first)|a\s*(?:to|-)\s*z|z\s*(?:to|-)\s*a))\b/i;
const FILTER_CMD = /^(?:please\s+)?(?:filter|show\s+only|keep\s+only)\s+(?:the\s+(?:sheet|table|data|rows)\s+)?(?:to\s+|where\s+|by\s+|on\s+|for\s+)?\S+/i;
const SHEET_COMMAND = { test: (s: string) => SHEET_BASE.test(s) || SORT_CMD.test(s) || FILTER_CMD.test(s) };
const CHART = /\b(this|that|the|selected|current|first|second|third|last|top|bottom)\s+(chart|graph|visual|plot|line\s+chart|bar\s+chart|column\s+chart|pie|donut|card|kpi|table|matrix|treemap)\b|\b(in|on|from)\s+(the|this)\s+(chart|graph|visual|plot)\b|\bchart\b/i;

/** Answer a question about the open data, in the context of the page and the conversation so far. */
export function converse(question: string, model: Model, ctx: AskContext = {}): Reply | null {
  const r = converseRaw(question, model, ctx);
  if (r) unlinkedFilters(r, model);
  if (r) offerLink(r, model);
  return r;
}

/**
 * "No relationship path from Orders to Products" is a dead end for someone who does not know what
 * a relationship is. Say it plainly and offer the link the data supports, one click, instead.
 */
function offerLink(r: Reply, model: Model): void {
  const m = /^No relationship path from (.+?) to (.+?)\. Add one in Data > Relationships\.$/.exec(r.text);
  const pair = m ? [m[1], m[2]].map(n => model.wb.tables.find(t => t.name === n)?.id) : unlinkedPair.get(r);
  if (!pair || !pair[0] || !pair[1]) return;
  const [a, b] = pair as [string, string];
  const name = (id: string) => model.table(id)?.name ?? id;
  let offers: ReturnType<typeof linkOffers> = [];
  try { offers = linkOffers(model, a, [b]); } catch { offers = []; }
  r.visual = undefined;
  r.points = [];
  r.confidence = Math.min(r.confidence, 0.5);
  if (offers.length) {
    const o = offers[0];
    r.text = `${name(a)} and ${name(b)} are not linked yet, so I can't put their numbers together. They look like they match on ${name(o.fromTable)} ${o.fromColumn} and ${name(o.toTable)} ${o.toColumn} (${Math.round(o.overlap * 100)}% of the values are found). Link them and I'll answer straight away.`;
    r.link = offers;
  } else {
    r.text = `${name(a)} and ${name(b)} are not linked, and I could not find a column they share (like an ID that appears in both). If they do belong together, open Data model and link them on the column they have in common, then ask again.`;
    r.open = [{ label: 'Open Data model', command: 'view:data' }];
  }
}

const unlinkedPair = new WeakMap<Reply, [string, string]>();

/**
 * A filter on a table with no link to the numbers' table does not filter them (as in Power BI), so
 * an answer "for Corporate" would really be the total of everything. Say so instead of a wrong figure.
 */
function unlinkedFilters(r: Reply, model: Model): void {
  const v = r.visual;
  if (!v?.filters?.length) return;
  const bases = [...new Set(v.values.map(f => f.table).filter((t): t is string => !!t))];
  if (!bases.length) return;
  const name = (id: string) => model.table(id)?.name ?? id;
  for (const f of v.filters) {
    const t = f.field.table;
    if (!t) continue;
    // a table reached through another that points at both (Orders and Products through the order lines) is linked
    const base = bases.find(b => b !== t && !model.rowMapper(b, t) && !model.reachable(t).has(b) && !findBridge(model, b, [t, ...v.category.map(c => c.table ?? '')]));
    if (!base) continue;
    const val = v.values.find(x => x.table === base)?.column ?? 'the numbers';
    r.text = `${f.field.column} is in ${name(t)} and ${val} is in ${name(base)}, but the two tables are not linked, so ${f.field.column} cannot filter ${val}. Link them in Data > Relationships (usually on an ID column both share), then ask again.`;
    unlinkedPair.set(r, [base, t]);
    r.points = [];
    r.visual = undefined;
    r.confidence = Math.min(r.confidence, 0.5);
    return;
  }
}

let restating = false;

function converseRaw(question: string, model: Model, ctx: AskContext = {}): Reply | null {
  const said = normalizeLanguage(question).trim();
  if (!said) return null;
  // everyday forms ("region wise", "in loss", "last 3 months", "customer 5") in the words Ask reads best
  const asked = (() => { try { return rephrase(said, model) || said; } catch { return said; } })();
  // a long or roundabout sentence ("I'm curious which region is our strongest performer in terms of sales"):
  // read the whole sentence for its measure, split, filters, period and ask, and restate it plainly
  const restated = restating || said.includes('\n') ? null : (() => { try { return simplifySentence(said, model); } catch { return null; } })();
  if (restated && restated !== said) {
    restating = true;
    try {
      const r = converseRaw(restated, model, ctx);
      if (r && r.confidence >= 0.5) return r;
    } finally { restating = false; }
  }
  // "customers who never bought Technology"
  // "customers who never ordered": list rows with no rows in the table that points to them
  const idle = noActivityAnswer(said, model) ?? (asked !== said ? noActivityAnswer(asked, model) : null);
  if (idle) return idle;
  // "build a dashboard", "clean my data", "export to Excel": a part of the app, opened from the answer
  const app = appAnswer(said, model) ?? (asked !== said ? appAnswer(asked, model) : null);
  if (app) return app;
  const never = everydayAnswer(asked, model);
  if (never) return never;
  // the shape of the numbers: spread, outliers, top-N share, 80/20, seasons, weekends, growth by group
  const shape = SHEET_COMMAND.test(asked) ? null : statsAnswer(asked, model);
  if (shape) return shape;
  // questions the usual reading gets wrong, worked out from the data (and questions that are not about it)
  const early = (() => {
    try {
      const first = beforeAnswer(said, model);
      // "aov" or a Hindi word is unknown as typed, but known once rephrased: judge the rephrased words
      if (first && first.confidence <= 0.1 && asked !== said) return beforeAnswer(asked, model);
      return first ?? (asked !== said ? beforeAnswer(asked, model) : null);
    } catch { return null; }
  })();
  if (early) return early;
  // "make a line chart of sales" is read as "show a line chart of sales" (the verb is not a value to look for)
  const plain = asked.replace(MAKE_VERB, 'show');
  const tidy = readQuestion(plain, model).text || plain;
  // Meaning/missingness is a separate intent. Do not reinterpret it as a metric,
  // or decorate the diagnosis with an unrelated churn chart afterwards.
  const blankAnswer = aboutBlanks(asked, tidy, model, ctx);
  if (blankAnswer) return blankAnswer;
  // a page (or pages) described one visual a line: built as written, not charted again
  const spec = answerSpec(asked, model);
  if (spec) return spec;
  // "describe the schema", "what columns are there": the model as read, facts kept apart from assumptions
  const schema = describeSchemaAsk(asked, model);
  if (schema) return schema;
  // "rename the table to SaaS": which table, checked against the model (asked back when there are several).
  // "rename the sheet/tab ..." is a workbook command, not a table/column/measure rename: left to route()
  const rename = SHEET_COMMAND.test(asked) ? null : renameAsk(asked, model);
  if (rename) return rename;
  // "create a composite Engagement Index combining A, B and C": a calculated column, or which columns are missing
  const index = compositeIndex(asked, model);
  if (index) return index;
  // "add a column Pass that is Pass when grade is at least 60 else Fail", "create a measure attrition rate"
  // ("insert a column before Sales" / "set the Sales column width" are workbook commands, not derived
  // columns: left to route(), which already recognizes them)
  const column = SHEET_COMMAND.test(asked) ? null : derivedColumnAsk(asked, model) ?? measureAsk(asked, model) ?? rateChartAsk(asked, model);
  if (column) return column;
  // "make a composite tree chart": the chart, with a measure and fields picked from the data
  const bare = bareChartQuestion(asked, model);
  if (bare) { const r = converse(bare.question, model, { ...ctx, history: [] }); if (r) { r.points = [bare.picked, ...r.points]; return r; } }
  const last = [...(ctx.history ?? [])].reverse().find(t => t.reply.topic)?.reply.topic;
  // before answering, the things a guess would get wrong: a number the data does not have under that
  // name, and a time question on a table with several dates of different meaning (asked back, with the
  // real column names as choices; a choice carries on with the same question)
  const pendingChoice = [...(ctx.history ?? [])].reverse()[0]?.reply.choices?.length;
  if (!pendingChoice && !(last && isFollowUp(tidy, model)) && !SHEET_COMMAND.test(asked)) {
    const plan0 = (() => { try { return readPlan(tidy, model); } catch { return null; } })();
    const ask = unknownMetric(asked, plan0, model) ?? whichDate(asked, plan0, model);
    if (ask) return ask;
  }
  const routed = route(asked, tidy, model, ctx, last);
  // nothing else answered: the shared reading answers it with its working shown, or asks which was meant
  if (!routed) {
    if (pendingChoice || (last && isFollowUp(tidy, model))) return null;
    const own = answerQuestion(asked, model);
    if (own && !own.choices) own.verification = workedOnce(own);
    if (own) { try { afterAnswer(own, asked, readPlan(tidy, model), model); } catch { /* the answer stands */ } }
    return own;
  }
  // "show it as a pie chart" after a list: the chart is of the last answer's numbers
  const plan = (last?.plan && asksForGraphOf(tidy, model) ? last.plan : null) ?? readPlan(tidy, model);
  // a "concern" answer is the analyst's own story with its own charts: the words of the question are not a chart to draw
  const concern = !!routed.analyst && (CONCERN.test(asked.toLowerCase()) || CONCERN.test(tidy));
  const r = concern ? routed : crossTableSplit(asked, deepen(spreadAnswer(asked, shapeChart(asked, routed, plan, model), plan, model), asked, tidy, plan, model), model);
  const missing = notInData(tidy, plan, model);
  if (missing && !r.choices && !/^There is no /.test(r.text)) r.points = [`I could not find "${missing}" in this data, so this covers all of it.`, ...r.points];
  honourChart(asked, r, model);
  if (!r.choices) verify(r, asked, model);
  try { afterAnswer(r, asked, plan, model); } catch { /* the answer stands */ }
  r.text = clean(r.text);
  r.points = r.points.map(clean);
  if (r.actions) r.actions = r.actions.map(clean);
  if (r.caveats) r.caveats = r.caveats.map(clean);
  return r;
}

/**
 * Says which figures of the answer passed a check, which failed and which were not checked.
 * The shared reading's working is shown only when it read the question the same way (table,
 * metric, split, period and filters) and calculated the figure the answer states.
 */
function verify(r: Reply, asked: string, model: Model) {
  if (r.verification) return;
  const proofs = (r.analyst?.analyses ?? []).map(a => a.proof).filter((p): p is NonNullable<typeof p> => !!p);
  if (proofs.length) { r.verification = fromProofs(proofs); return; }
  // the answer's own chart, worked out again group by group with plain row filters
  const again = (() => { try { return recheck(model, r); } catch { return null; } })();
  const better = (v: Verification | null | undefined) => !!v && (v.passed.length > 0 || v.failed.length > 0);
  if (r.evidence) { r.verification = better(again) ? again! : workedOnce(r); return; }
  const own = (() => { try { return worked(asked, model); } catch { return null; } })();
  if (!own?.reply.evidence || own.reply.choices) { r.verification = better(again) ? again! : unchecked(r); return; }
  const c = checkAgainstReading(model, r, own);
  if (c.match) r.evidence = own.reply.evidence;
  r.verification = c.match || !better(again) ? c.verification : again!;
}

const NOT_A_VALUE = new Set('it this that them these those all everything data file sheet table time times year years month months week weeks day days quarter quarters today yesterday now total totals sum average each every one ones items things stuff business company us me you numbers values rows records last next previous current latest recent first second third top bottom best worst year-to-date ytd mtd qtd concern concerns problem problems issue issues risk risks worry worries weakness weaknesses attention improvement focus importance trouble'.split(' '));

/** A thing the question names that is not in the data ("the sales of mobile" when nothing is called Mobile). */
function notInData(q: string, plan: Plan | null, model: Model): string | null {
  const m = /\b(?:of|for|on|about)\s+(?:the\s+|our\s+|my\s+|all\s+)?([a-z][a-z-]{2,}(?:\s+[a-z][a-z-]{2,})?)\s*(?:[?.!]|$|\s+(?:by|in|over|across|per|during|from|this|last|and|as|with)\b)/i.exec(q.toLowerCase());
  if (!m) return null;
  const words = m[1].split(/\s+/).filter(w => !NOT_A_VALUE.has(w));
  if (!words.length || words.some(w => /^(jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec)/.test(w))) return null;
  const said = words.join(' ');
  if (plan?.filters.length || matchPhrases(norm(said).split(' '), phrasesFor(model)).length) return null;
  // a word people use for things that are sold, kept, or counted ("mobile"), or a plain noun that is not about time
  return valueSynonyms(said).length || valueSynonyms(words[words.length - 1]).length ? said : null;
}

function route(asked: string, q: string, model: Model, ctx: AskContext, last?: Topic): Reply | null {
  // a command for the sheets, checked ahead of every reading below: "highlight cells in Sales
  // above 300" or "highlight rows where ..." would otherwise match OVERVIEW's "highlights?" word
  // and "add a total row" would read as a question about the Sales measure
  const isSheetCommand = SHEET_COMMAND.test(asked);
  if (SMALL.test(asked)) return { text: /thank|thx/i.test(asked) ? 'You are welcome. Ask me anything else about this data.' : 'Hello. Ask me anything about this data: totals, trends, comparisons, why something changed, or what a chart on the page shows.', points: [], followUps: starters(model), confidence: 1 };
  if (!isSheetCommand && HELP.test(asked) && asked.split(/\s+/).length <= 8) return { text: 'I read your data and answer in plain words with the real figures. I can total or average anything, rank and compare, follow a trend over months or years, say what share something makes up, explain why a number changed, read the charts on your report page, and carry on from my last answer when you ask a follow-up.', points: [], followUps: starters(model), confidence: 1 };


  // the report page being looked at ("make a …" asks for something new, not about what is there)
  if (ctx.page?.visuals.length && !MAKE_VERB.test(asked)) {
    const target = chartTarget(q, ctx.page);
    if (target) { const a = aboutChart(q, model, target, ctx.page); if (a) return a; }
    if (PAGE.test(q)) return aboutPage(model, ctx.page);
  }
  // "help me understand this data": every column's type, part and meaning, and the questions it can answer
  if (intentsOf(asked)[0]?.id === 'guide' || intentsOf(q)[0]?.id === 'guide') {
    const g = analyze(asked, model);
    const a = g?.analyses.find(x => x.intent === 'guide');
    if (a) return { text: a.headline, points: a.findings.slice(0, 6), actions: a.actions, analyst: { analyses: [a], lacking: [] }, followUps: (a.asks ?? []).slice(0, 6), confidence: 0.9 };
  }
  if (!isSheetCommand && OVERVIEW.test(q) && !/\bby\b/.test(q)) { const o = overview(model); if (o) return o; }

  const measureAnswer = isSheetCommand ? null : aboutMeasure(q, model);
  if (measureAnswer) return measureAnswer;

  if (isSheetCommand) {
    const sheetNames = model.wb.sheets.map(s => s.name);
    // the tables on the named sheet; with no sheet named, every table (the first heading of a name wins)
    const tablesOn = (sheet: string | null) => {
      const sh = sheet ? model.wb.sheets.find(x => x.name.toLowerCase() === sheet.toLowerCase()) : undefined;
      const on = sh ? model.wb.tables.filter(t => t.sheetId === sh.id) : [];
      return on.length ? on : model.wb.tables;
    };
    const headersOf = (sheet: string | null) => [...new Set(tablesOn(sheet).flatMap(t => model.dataset(t.id)?.headers ?? []))];
    const valuesOf = (sheet: string | null) => {
      // distinct values only, at most 400 a column, as the Macros dialog reads them (a million-row column stays cheap)
      const res: Record<string, { numeric: boolean; values: string[] }> = {};
      for (const t of tablesOn(sheet)) {
        const ds = model.dataset(t.id);
        if (!ds) continue;
        ds.headers.forEach((h, c) => {
          if (res[h]) return;
          const seen = new Set<string>();
          for (const v of ds.cols[c] ?? []) {
            if (v === null || v === undefined || v === '') continue;
            seen.add(String(v).trim());
            if (seen.size >= 400) break;
          }
          res[h] = { numeric: ds.types[c] === 'number', values: [...seen] };
        });
      }
      return res;
    };
    const prog = translateEnglish(asked, sheetNames, headersOf, valuesOf);
    if (prog.steps.length > 0) {
      // a plain rename or navigate carries no data question; reading one from it (a stray column name
      // fuzzy-matching the new name, say) would show an unrelated number above the real steps
      const pureNav = SORT_CMD.test(asked) || /\brename\s+(?:the\s+)?(?:sheet|tab)\b|^\s*(?:please\s+)?(?:go\s+to|open|switch\s+to)\s+(?:the\s+)?(?:sheet|tab)\b|\b(?:freeze|lock|pin|fix|stick)\s+(?:the\s+)?(?:top\s+row|header(?:\s+row)?|heading(?:\s+row)?|headings|first\s+row|first\s+column|panes?)\b|\badd\s+(?:a\s+)?totals?\s+row\b|\bhighlight\s+(?:cells?|rows?)\b|\bhighlight\b.*\b(?:above|below|over|under|greater\s+than|less\s+than|more\s+than)\b|\b(?:duplicate|clone|(?:make\s+(?:a\s+)?copy\s+of))\s+(?:the\s+|this\s+|that\s+)?(?:sheet|tab)\b|\b(?:duplicate|clone|(?:make\s+(?:a\s+)?copy\s+of))\s+(?:it|this(?:\s+sheet)?)\b|\b(?:hide|unhide|protect|unprotect)\s+(?:the\s+)?(?:sheet|tab|worksheet)\b|\b(?:hide|unhide|protect|unprotect)\s+(?:it|this(?:\s+sheet)?)\b|\bmove\s+(?:the\s+)?(?:sheet|tab|worksheet)\b.*\bto\s+the\s+(?:start|beginning|front|end|back|last|first)\b|\bmove\s+(?:it|this(?:\s+sheet)?)\s+to\s+the\s+(?:start|beginning|front|end|back|last|first)\b|\bun-?freeze\b|\bremove\s+the\s+freeze\b|\b(?:unlock|unpin|unfix|unstick)\s+(?:the\s+)?(?:top\s+row|header(?:s|\s+row)?|heading(?:s|\s+row)?|first\s+row|first\s+column|panes?)\b|\b(?:bold|italic(?:ize|ise)?|underlin(?:e|ed|ing))\b.*\b(?:header(?:s|\s+row)?|heading(?:s|\s+row)?|first\s+row|titles?|top\s+row)\b|\b(?:merge|unmerge|split)\s+(?:the\s+)?(?:merged\s+)?cells?\b|\bcolumn\s+width\b|\bwidth\s+of\s+(?:the\s+)?\S+\s+column\b|\btab\s+colou?r\b|\binsert\s+(?:(?:a|an)\s+|\d+\s+)?rows?\s+(?:at|above|below)\b|\binsert\s+(?:a\s+)?column\s+(?:before|after)\b|\brow\s+height\b|\bauto-?filter\b|\b(?:protect|unprotect)\s+(?:the\s+)?workbook\b|\b(?:wrap|unwrap)\s+text\b|\b(?:hide|unhide|show)\s+column\b|\b(?:hide|unhide|show)\s+(?:the\s+)?\S+\s+column\b|\b(?:hide|unhide|show)\s+row\s+\d+\b|\b(?:find\s+and\s+)?replace\s+(?:all\s+)?\S+.*\bwith\b|\b(?:left|center|centre|right)[\s-]?align\b|\balign\s+(?:the\s+)?\S+\s+column\s+(?:left|center|centre|right)\b|\b(?:add|put|draw)\s+(?:a\s+)?border\s+around\b|\badd\s+(?:a\s+)?note\s+(?:to|on|saying)\b|\b(?:remove|delete)\s+(?:the\s+)?note\s+(?:from|on)\b|^link\s+\S+\s+to\s+\S+$|\badd\s+(?:a\s+)?(?:hyper-?)?link\s+(?:in|on|at)\b|\b(?:remove|delete)\s+(?:the\s+)?(?:hyper-?)?link\s+(?:from|on)\b|\b(?:add|insert)\s+(?:a\s+)?checkboxe?s?\b|^name\s+(?:the\s+range\s+)?\S+\s*(?:to|through|:)\s*\S+\s+(?:as\s+)?\S+$|\b(?:remove|delete)\s+(?:the\s+)?name(?:d\s+range)?\s+\S+\b|\badd\s+(?:a\s+)?drop-?down(?:\s+list)?\s+(?:to|in|on)\b|\b(?:remove|delete)\s+(?:the\s+)?drop-?down(?:\s+list)?\s+(?:from|on)\b|^(?:tidy\s+up|auto-?format|clean\s+up)\s+(?:the|this)\s+sheet$|\badd\s+(?:a\s+)?colou?r\s+scale\s+(?:to|on|in)\b|\badd\s+data\s+bars\s+(?:to|on|in)\b|\b(?:remove|delete|clear)\s+(?:the\s+)?conditional\s+format(?:ting)?\s+(?:from|on)\b|\badd\s+(?:a\s+)?comment\s+(?:to|on|saying)\b|\b(?:resolve|reopen)\s+(?:the\s+)?comment\s+(?:on|at)\b|\b(?:remove|delete)\s+(?:the\s+)?comment\s+(?:from|on)\b|\bsplit\s+(?:the\s+text\s+in\s+)?\S+.*\binto\s+columns\b|\bsplit\s+(?:the\s+text\s+in\s+)?\S+.*\b(?:using|by)\s+(?:a\s+)?(?:comma|space|tab|semicolon|pipe)\b|^(?:unlock|lock)\s+(?:the\s+range\s+)?\S+\s*(?:to|through|:)\s*\S+$|^auto-?fit\s+(?:all\s+)?(?:the\s+)?columns?\b|\b(?:insert|add|remove|delete)\s+(?:a\s+)?page\s*-?break\b|^(?:remove|delete|reset)\s+all\s+page\s*-?breaks$|\b(?:create|make|show|rename|duplicate)\s+(?:a\s+|the\s+)?filter\s+view\b|^close\s+(?:the\s+)?filter\s+view$|\b(?:remove|delete)\s+(?:the\s+)?filter\s+view\b/i.test(asked);
      // the numbers the command works with, when the sentence also reads as a question ("count of employees per customer")
      const plan = pureNav ? null : readPlan(q, model);
      const s = plan && plan.found >= 1 && !(plan.op === 'value' && plan.assumedValue && !plan.filters.length) ? solvePlan(plan, model) : null;
      return {
        // a part of the command that could not be read is said plainly: the steps do not cover it
        text: `${s ? `${s.text} ` : ''}${prog.problems.length
          ? `Here are ${prog.steps.length === 1 ? 'the step' : `the ${prog.steps.length} steps`} I could read. ${prog.problems.length === 1 ? 'One part of the request is' : `${prog.problems.length} parts of the request are`} not in them (see "Not done" below), so running them does only part of what you asked.`
          : 'Here are the steps for that.'} Press "Run in Macros" to do them on your workbook.`,
        points: [
          ...(s ? s.points.filter(x => !/type the same sentence in Macros/.test(x)) : []),
          ...prog.steps.map((st, i) => `Step ${i + 1}: ${st.say}`),
          ...prog.problems.map(p => `Not done: ${p}`),
        ],
        ...(s?.visual ? { visual: s.visual } : {}),
        followUps: starters(model),
        confidence: prog.problems.length ? 0.7 : 0.95,
        macro: asked,
      };
    }
  }

  // "the most important area of concern", "biggest concern", "what is going wrong": a request to find the
  // problem, answered by the analyst, never by looking for a value called "concern"
  if (CONCERN.test(q) || CONCERN.test(asked.toLowerCase())) {
    const deep = analyze(CONCERN.test(asked.toLowerCase()) ? asked : q, model);
    if (deep?.analyses.length) {
      const a = deep.analyses[0];
      return { text: a.headline, points: a.findings.slice(0, 4), analyst: deep, followUps: deep.analyses.slice(1, 3).map(x => x.title), confidence: 0.8 };
    }
  }

  // business measures read from their parts: margins, ratios, YoY, late share, bands, ranks, and the
  // reasoning exam questions ask for (where it turns negative, which split explains it, a plan)
  if (!(last && isFollowUp(q, model))) { const m = answerMeasures(asked, model); if (m) return m; }

  // the last answer asked which one was meant, and this names one of them ("total")
  const asked0 = [...(ctx.history ?? [])].reverse()[0]?.reply.choices;
  if (asked0?.length) {
    const said = norm(q);
    const pick = asked0.filter((c: { label: string; ask: string }) => norm(c.label) === said || (said.length >= 3 && norm(c.label).split(' ').some(w => w === said || (said.length >= 4 && w.startsWith(said)))));
    if (pick.length === 1) return route(pick[0].ask, pick[0].ask, model, { ...ctx, history: [] }, undefined);
  }
  // a word that fits several headings ("experience"): ask which, rather than guess
  const early = readPlan(q, model);
  if (early?.choose) {
    const c = early.choose;
    const labels = c.options.map(o => model.fieldLabel(o));
    return {
      text: `Which ${c.said} do you mean: ${labels.slice(0, -1).join(', ')} or ${labels[labels.length - 1]}?`,
      points: [`"${cap(c.said)}" fits more than one column, so pick one and I'll answer with it.`],
      followUps: [], confidence: 0.6,
      choices: c.options.map((o, i) => ({ label: labels[i], ask: c.asks[i] })),
    };
  }

  // "give graphical representation", "show it as a chart": the last answer, drawn
  if (last && asksForGraphOf(q, model)) { const g = graphOfLast(q, last, model); if (g) return g; }
  // "name the products", "list the regions": the names alone, no chart
  if (asksForList(asked) || asksForList(q)) { const l = answerList(q, model); if (l) return l; }

  // a follow-up on the last answer
  if (last && isFollowUp(q, model)) { const f = followUp(q, model, last); if (f) return f; }

  // why questions: a period or a group that stands out
  // "why are people leaving", "why do customers churn": a question for the analyst's drivers, not one period or group
  const whyStory = (() => { const b = intentsOf(q)[0]; return !!b && b.score >= 4 && ['attrition', 'customers', 'loss', 'value', 'drivers'].includes(b.id); })();
  if (WHY.test(q) && !whyStory) {
    const plan = readPlan(q, model);
    if (plan && (plan.filters.length || plan.periods)) { const w = solveWhy(plan, model); if (w) return w; }
    if (last?.plan && plan && !plan.filters.length && plan.assumedValue) { const w = solveWhy(last.plan, model, last.lead); if (w) return w; }
  }

  // a strong business question goes to the analyst first (attrition, value story, pricing, forecast)
  const business = intentsOf(q)[0];
  const strongBusiness = business && business.score >= 4;
  const plan = readPlan(q, model);
  if (plan) plan.said = asked;
  const planOk = plan && (plan.found >= 1) && !(plan.op === 'value' && plan.assumedValue && !plan.filters.length);
  const isDriverOrWhy = /\b(what\s+(?:drives?|causes?|explains?|influences?|affects?)|why\b|key\s+drivers?|drivers?\s+of)\b/i.test(q);
  const isDirectCount = !isDriverOrWhy && (
    /\b(how\s+many|number\s+of|count\s+(?:of)?|tally\s+(?:of)?|volume\s+(?:of)?|headcount\s*(?:of)?|quantify|total\s*(?:count|number|who|of)?)\b/i.test(q)
    || (plan?.values.some(v => v.agg === 'count' || v.agg === 'countDistinct') && !strongBusiness)
  );
  const plannerFirst = planOk && (!!plan!.having || !!(plan!.rate && (plan!.dim || plan!.filters.length)) || !strongBusiness || isDirectCount || !!plan!.records || (/\b(?:by|per|each|every|wise|according\s+to|as\s+per|based\s+on|grouped)\b/.test(q) && !plan!.assumedValue && !!plan!.dim && (plan!.op === 'breakdown' || plan!.op === 'rank')) || plan!.filters.some(f => f.op === 'between') || plan!.op === 'trend' || plan!.op === 'share' || plan!.op === 'correlate' || plan!.op === 'growth');
  if (plannerFirst) {
    const s = solvePlan(plan!, model);
    if (s) { if (strongBusiness) attachAnalyst(s, q, model); return s; }
  }
  const deep = analyze(q, model);
  if (deep?.analyses.length) {
    const a = deep.analyses[0];
    // on a big table the analyst reads a random sample of the rows, and the answer says so
    const rest = [...a.findings.slice(0, 4), ...a.assumptions.filter(x => /^Worked out on a random sample/.test(x))];
    return { text: a.headline, points: rest, analyst: deep, followUps: deep.analyses.slice(1, 3).map(x => x.title), confidence: 0.8, topic: plan ? { values: plan.values, dim: plan.dim, filters: plan.filters, plan } : undefined };
  }
  if (planOk) { const s = solvePlan(plan!, model); if (s) return s; }
  if (deep?.lacking.length) {
    const l = deep.lacking[0];
    return { text: `To answer that I would need ${list(l.need)} in the data${l.table ? ` (${l.table} has ${list(l.have.slice(0, 6))})` : ''}.`, points: [], analyst: deep, followUps: starters(model), confidence: 0.5 };
  }
  const c = chartAnswer(q, model);
  if (c && c.confidence > 0.6) {
    const said = describeAnswer(c, model);
    return { text: said ?? c.interpretation, points: said ? [c.interpretation] : [], visual: c.visual, followUps: [], confidence: c.confidence, topic: { values: c.visual.values, dim: c.visual.category[0], filters: c.visual.filters } };
  }
  const sqlRes = englishToSql({ question: asked, model });
  // "what is the total amount", "total": the question names no column, so the query's pick would be
  // a guess. Ask which number instead of answering about one the person never named.
  const which = sqlRes && sqlRes.confidence >= 0.75 ? unnamedAmount(asked, sqlRes.columns, sqlRes.tables[0], model) : null;
  if (which) return which;
  if (sqlRes && sqlRes.confidence >= 0.75) {
    return {
      text: sqlRes.explanation,
      points: [
        `Generated SQL query across ${sqlRes.tables.join(', ')}.`,
        ...(sqlRes.evidenceUsed.length ? [`Evidence applied: ${sqlRes.evidenceUsed.slice(0, 2).join('; ')}`] : []),
      ],
      sql: sqlRes.sql,
      confidence: sqlRes.confidence,
      followUps: starters(model),
    };
  }
  return null;
}

const AGG_WORD = /\b(total|sum|average|avg|mean|median|count|how\s+many|how\s+much|max(?:imum)?|min(?:imum)?)\b/i;
const normWord = (w: string) => w.toLowerCase().replace(/[^a-z0-9]+/g, '');

/**
 * A total, average or count where none of the columns the query used is named in the question:
 * a clarifying question listing the number columns it could mean, each choice the same question
 * with the column named. Null when the question names a column (or there is only one number).
 */
export function unnamedAmount(asked: string, used: string[], tableName: string | undefined, model: Model): Reply | null {
  if (!AGG_WORD.test(asked)) return null;
  const words = new Set(asked.split(/\s+/).map(normWord).filter(Boolean));
  const named = (col: string) => { const parts = col.split(/[\s_]+/).map(normWord).filter(Boolean); return parts.length > 0 && parts.every(p => words.has(p) || words.has(`${p}s`) || (p.endsWith('s') && words.has(p.slice(0, -1)))); };
  if (used.some(named)) return null;
  const table = model.wb.tables.find(t => t.name === tableName) ?? model.wb.tables.find(t => !t.dateTable);
  const ds = table && model.dataset(table.id);
  if (!ds) return null;
  const numbers = ds.headers.filter((h, i) => ds.types[i] === 'number');
  if (numbers.length < 2 || numbers.some(named)) return null;
  const agg = (/\b(average|avg|mean)\b/i.exec(asked)?.[1] ? 'average' : /\b(count|how\s+many)\b/i.test(asked) ? 'count of' : /\bmedian\b/i.test(asked) ? 'median' : 'total');
  return {
    text: `Which number do you mean? ${table!.name} has ${numbers.length} number columns: ${numbers.slice(0, 8).join(', ')}${numbers.length > 8 ? '…' : ''}. Pick one and I'll work it out.`,
    points: [], followUps: [], confidence: 0.4,
    choices: numbers.slice(0, 8).map(h => ({ label: h, ask: `${agg} ${h}` })),
  };
}

function attachAnalyst(r: Reply, q: string, model: Model) {
  try { const deep = analyze(q, model); if (deep?.analyses.length) r.analyst = deep; } catch { /* the plain answer stands on its own */ }
}

/** Starter questions built from what the data is about. */
export function starters(model: Model): string[] {
  const plan = readPlan('total', model);
  if (!plan) return [];
  const label = model.fieldLabel(plan.values[0]).replace(/^Sum of /, '').toLowerCase();
  const out = ['summarise this data', `${label} trend`];
  const dim = model.wb.tables.length ? (() => { try { return readPlan(`${label} by category`, model)?.dim; } catch { return undefined; } })() : undefined;
  if (dim && !dim.dateLevel) out.push(`which ${model.fieldLabel(dim).toLowerCase()} has the highest ${label}`);
  out.push(`what drives ${label}?`);
  return out;
}

// ── follow-ups ───────────────────────────────────────────────────────────

const FOLLOW = /^\s*(and|what\s+about|how\s+about|what\s+of|same\s+for|now|only|just|and\s+for|for|in|but|then|ok(ay)?\s+(and|now|what\s+about))\b/i;

function isFollowUp(q: string, model: Model): boolean {
  const words = norm(q).split(' ').filter(Boolean);
  if (FOLLOW.test(q)) return true;
  if (/^\s*(why|why\s+(is|was)\s+(that|it)|how\s+come|explain(\s+(that|it))?)\s*\??\s*$/i.test(q)) return true;
  if (/^\s*((which|what|who)\s+(is|was|are|were|has|had)\s+)?(the\s+)?(lowest|highest|bottom|top|worst|best|least|most|smallest|biggest)(\s+\d+)?\s*(one|ones)?\s*\??$/i.test(q)) return true;
  if (/\b(show|make|turn|draw)\s+(it|that|this)\b|\b(instead|as\s+a\s+(pie|bar|line|table|donut|column))\b/i.test(q)) return true;
  // just a value or a year ("Furniture?", "2024?")
  if (words.length <= 3) { const p = readPlan(q, model); if (p && (p.filters.length || p.periods) && p.assumedValue) return true; }
  return false;
}

function followUp(q: string, model: Model, last: Topic): Reply | null {
  const base = last.plan;
  if (!base) return null;
  // why: about the item the last answer led with, or the period it covered
  if (/^\s*(and\s+)?(why|how\s+come|explain)/i.test(q)) return solveWhy(base, model, last.lead);
  const p = readPlan(q, model);
  const next: Plan = { ...base, filters: [...base.filters], scope: [...base.scope] };
  if (p) {
    if (!p.assumedValue) next.values = p.values;
    // new values replace the old ones on the same column; a value of the split column picks that item
    for (const f of p.filters) {
      if (f.values) {
        if (base.dim && !base.dim.dateLevel && f.field.column === base.dim.column) { next.op = 'value'; next.dim = undefined; }
        next.filters = next.filters.filter(x => !(x.values && x.field.column === f.field.column));
        next.scope = next.scope.filter(s => !base.filters.some(x => x.values && x.field.column === f.field.column && s.includes(labelOfKey(model, x.field, x.values[0]))));
      } else {
        next.filters = next.filters.filter(x => x.op !== 'between');
        next.scope = next.scope.filter(s => !/^in /.test(s));
      }
      next.filters.push(f);
    }
    next.scope.push(...p.scope.filter(s => !next.scope.includes(s)));
    if (p.periods) { next.periods = p.periods; next.op = 'growth'; }
    if (p.dim && p.dim.column !== base.dim?.column || (p.dim?.dateLevel && p.dim.dateLevel !== base.dim?.dateLevel)) { next.dim = p.dim; if (next.op === 'value') next.op = 'breakdown'; }
    if (p.op === 'rank' || p.op === 'share' || p.op === 'trend' || p.op === 'compare' || p.op === 'correlate') { next.op = p.op; next.n = p.n; next.dir = p.dir; next.compare = p.compare; if (p.dim) next.dim = p.dim; }
    if (next.dim && !p.dim && /\b(lowest|bottom|worst|least|smallest)\b/i.test(q)) { next.op = 'rank'; next.dir = 'asc'; next.n = p.n ?? 1; }
    else if (next.dim && !p.dim && /\b(highest|top|best|most|biggest|largest)\b/i.test(q)) { next.op = 'rank'; next.dir = 'desc'; next.n = p.n ?? 1; }
    next.found = Math.max(base.found, p.found);
  }
  const r = solvePlan(next, model);
  if (r && /\b(pie|donut|bar|line|table|column|area)\b/i.test(q) && r.visual) r.visual = { ...r.visual, type: (/\bpie\b/i.exec(q) ? 'pie' : /\bdonut\b/i.exec(q) ? 'donut' : /\bline\b/i.exec(q) ? 'line' : /\btable\b/i.exec(q) ? 'table' : /\barea\b/i.exec(q) ? 'area' : /\bbar\b/i.exec(q) ? 'bar' : 'column') };
  return r;
}

// ── measures explained ───────────────────────────────────────────────────

function aboutMeasure(q: string, model: Model): Reply | null {
  if (!/\b(what\s+is|what'?s|what\s+does|explain|define|definition|meaning|mean|how\s+is|how\s+do\s+(you|we)\s+(calculate|get|work\s+out)|calculated|formula)\b/i.test(q)) return null;
  const s = ' ' + norm(q) + ' ';
  const m = [...model.wb.measures].sort((a, b) => b.name.length - a.name.length).find(x => s.includes(' ' + norm(x.name) + ' '));
  if (!m) return null;
  if (/\b(in|for|by)\b\s+\S/.test(q.replace(new RegExp(m.name.replace(/[.*+?^${}()|[\]\\]/g, '\\$&'), 'i'), '')) && !/\b(calculated|formula|mean|definition|define)\b/i.test(q)) return null;
  const v = model.fieldValue({ measure: m.id }, []);
  const words = explainDax(m.formula, model);
  return {
    text: `${m.name} ${words}. Across all the data it is ${fmt(model, { measure: m.id }, v as number)}.`,
    points: [`Its formula is ${m.formula.replace(/^\s*=?\s*/, '= ')}`],
    followUps: [`${m.name} by month`, `${m.name} by ${model.fieldLabel(defaultDim(model) ?? { column: 'category' }).toLowerCase()}`],
    confidence: 0.9, topic: { values: [{ measure: m.id }], filters: [] },
  };
}

const defaultDim = (model: Model): FieldRef | undefined => readPlan('x by category', model)?.dim;

/** A DAX measure in plain words, for the common shapes. */
export function explainDax(formula: string, model: Model): string {
  const f = formula.replace(/^\s*=\s*/, '').trim();
  const col = (s: string) => s.replace(/^'?([^'[]+)'?\[([^\]]+)\]$/, '$2');
  let m: RegExpExecArray | null;
  if ((m = /^(SUM|AVERAGE|MIN|MAX|COUNT|COUNTA|DISTINCTCOUNT)\s*\(\s*([^)]+)\)$/i.exec(f))) {
    const verb = { SUM: 'adds up', AVERAGE: 'is the average of', MIN: 'is the smallest', MAX: 'is the largest', COUNT: 'counts the numbers in', COUNTA: 'counts the filled cells of', DISTINCTCOUNT: 'counts the different values of' }[m[1].toUpperCase()]!;
    return `${verb} ${col(m[2].trim())}, for whatever rows the chart or filter is looking at`;
  }
  if ((m = /^COUNTROWS\s*\(\s*'?([^')]+)'?\s*\)$/i.exec(f))) return `counts the rows of ${m[1]}`;
  if ((m = /^CALCULATE\s*\(\s*\[([^\]]+)\]\s*,\s*SAMEPERIODLASTYEAR\s*\(/i.exec(f)) || (m = /^CALCULATE\s*\(\s*\[([^\]]+)\]\s*,\s*DATEADD\s*\([^,]+,\s*-1\s*,\s*YEAR/i.exec(f))) return `is ${m[1]} for the same period one year earlier, so each month or year can be set against the year before`;
  if ((m = /^(?:CALCULATE\s*\(\s*\[([^\]]+)\]\s*,\s*DATESYTD|TOTALYTD\s*\(\s*\[([^\]]+)\])/i.exec(f))) return `is ${m[1] ?? m[2]} added up from the start of the year to the date being looked at (year to date)`;
  if ((m = /^DIVIDE\s*\(\s*\[([^\]]+)\]\s*-\s*\[([^\]]+)\]\s*,\s*\[([^\]]+)\]/i.exec(f))) return `is the change from ${m[2]} to ${m[1]} as a share of ${m[3]} (growth)`;
  if ((m = /^DIVIDE\s*\(\s*\[([^\]]+)\]\s*,\s*\[([^\]]+)\]/i.exec(f)) || (m = /^DIVIDE\s*\(\s*(SUM\([^)]+\))\s*,\s*(SUM\([^)]+\))/i.exec(f))) return `is ${m[1].replace(/SUM\(([^)]+)\)/i, (_, c) => col(c))} divided by ${m[2].replace(/SUM\(([^)]+)\)/i, (_, c) => col(c))}`;
  if ((m = /^CALCULATE\s*\(\s*(.+?)\s*,\s*(.+)\)$/i.exec(f))) return `is ${m[1].replace(/^\[|\]$/g, '')} worked out only where ${m[2].replace(/'?([^'[]+)'?\[([^\]]+)\]/g, '$2')}`;
  void model;
  return 'is worked out by its own formula';
}

// ── charts and pages ─────────────────────────────────────────────────────

const STOP = new Set(['the', 'a', 'an', 'of', 'by', 'in', 'on', 'for', 'and', 'to', 'is', 'what', 'chart', 'graph', 'visual', 'this', 'that', 'show', 'shows', 'does', 'it', 'me', 'tell', 'about', 'explain', 'why', 'which', 'how', 'with', 'per', 'total', 'sum']);

/** The visual a question points at: the selected one, one named by its title, or the only chart. */
function chartTarget(q: string, page: PageSeen): SeenVisual | null {
  const charts = page.visuals.filter(s => s.v.type !== 'text' && s.v.type !== 'slicer');
  const mentions = CHART.test(q);
  if (/\b(this|selected|current)\s+(chart|graph|visual|plot|card|table|one)\b/i.test(q) && page.selectedId) return charts.find(s => s.v.id === page.selectedId) ?? null;
  const qw = new Set(norm(q).split(' ').filter(w => w.length > 2 && !STOP.has(w)));
  let best: { s: SeenVisual; score: number; hit: number; cover: number } | null = null;
  for (const s of charts) {
    const tw = norm(s.v.title ?? '').split(' ').filter(w => w.length > 2 && !STOP.has(w));
    if (!tw.length) continue;
    const hit = tw.filter(w => qw.has(w)).length;
    const score = hit / tw.length + hit * 0.1;
    if (hit >= Math.min(2, tw.length) && (!best || score > best.score)) best = { s, score, hit, cover: hit / Math.max(1, qw.size) };
  }
  // without the word "chart", only a question that is mostly a visual's own title is about it
  // ("sales trend" is a question about the data, not about the "Total Sales" card)
  if (best && (mentions || (best.score >= 0.99 && best.hit >= 2 && best.cover >= 0.6))) return best.s;
  const ord = /\b(first|second|third|fourth|last)\s+(chart|graph|visual)\b/i.exec(q);
  if (ord) { const i = { first: 0, second: 1, third: 2, fourth: 3, last: charts.length - 1 }[ord[1].toLowerCase() as 'first']; return charts[i] ?? null; }
  if (mentions && page.selectedId) return charts.find(s => s.v.id === page.selectedId) ?? null;
  const real = charts.filter(s => s.v.category.length);
  if (mentions && real.length === 1) return real[0];
  if (mentions && best) return best.s;
  return null;
}

function aboutChart(q: string, model: Model, s: SeenVisual, page: PageSeen): Reply | null {
  const v = s.v;
  const reading = readVisual(model, v, s.res);
  const name = v.title ? `"${v.title}"` : 'This chart';
  const topic: Topic = { values: v.values, dim: v.category[0], filters: s.filters, visualId: v.id, plan: v.values[0] ? { op: v.category[0]?.dateLevel ? 'trend' : 'breakdown', values: v.values, dim: v.category[0], filters: s.filters, scope: [], table: v.values[0].table ?? (v.values[0].measure ? model.measure(v.values[0].measure)?.tableId ?? '' : ''), found: 2 } : undefined };
  const res = s.res;
  const value = v.values[0];
  if (!res || res.error || !value) return { text: `${name}: ${reading.lead}`, points: reading.points, followUps: [], confidence: 0.7, topic };
  const pts = pointsOf(res);
  const f = (x: number) => fmt(model, value, x);
  const label = model.fieldLabel(value);
  const sorted = [...pts].sort((a, b) => b.x - a.x);
  // an item of the chart named in the question ("Nov 2024", "Furniture")
  const qn = ' ' + norm(q) + ' ';
  const named = pts.filter(p => p.label && qn.includes(' ' + norm(p.label) + ' '));
  const lead = (p: { key: string; label: string }) => (v.category[0] ? { field: v.category[0], key: p.key.split('\u0001')[0], label: p.label } : undefined);
  if (WHY.test(q) && topic.plan) {
    const item = named[0] ?? (/\b(low|lowest|dip|drop|fall|fell|worst|bad)\b/i.test(q) ? sorted[sorted.length - 1] : /\b(high|highest|peak|best|spike|jump)\b/i.test(q) ? sorted[0] : undefined);
    if (item && v.category[0]?.dateLevel && v.category[0].table) {
      // a period on a time chart: compare it with the period before
      const range = periodRange(item.key);
      if (range) {
        const fl: VisualFilter = { field: { table: v.category[0].table, column: v.category[0].column }, op: 'between', value: String(range[0]), value2: String(range[1] + 0.99999) };
        const w = solveWhy({ ...topic.plan, filters: [...s.filters, fl], scope: [`in ${item.label}`], dim: undefined }, model);
        if (w) return { ...w, topic };
      }
    }
    if (item && v.category[0] && !v.category[0].dateLevel) { const w = solveWhy({ ...topic.plan, dim: undefined }, model, lead(item)); if (w) return w; }
  }
  if (named.length >= 2) {
    const [a, b] = named;
    return { text: `In ${name}, ${a.label} has ${f(a.x)} and ${b.label} has ${f(b.x)}${b.x ? `: ${a.label} is ${a.x >= b.x ? `${pct((a.x - b.x) / Math.abs(b.x))} higher` : `${pct((b.x - a.x) / Math.abs(b.x))} lower`}` : ''}.`, points: [], followUps: [`why is ${a.x < b.x ? a.label : b.label} lower?`], confidence: 0.9, topic };
  }
  if (named.length === 1) {
    const it = named[0];
    const rank = sorted.findIndex(p => p.key === it.key) + 1;
    const total = pts.reduce((t, p) => t + p.x, 0);
    return { text: `In ${name}, ${it.label} is ${f(it.x)}${addsUp(model, value) && total > 0 ? `, ${pct(it.x / total)} of the total` : ''}, ranking ${rank} of ${pts.length}.`, points: [], followUps: [`why is ${it.label} ${rank <= pts.length / 2 ? 'high' : 'low'}?`], confidence: 0.9, topic: { ...topic, lead: lead(it) } };
  }
  // intent words count only outside the chart's own title ("the total sales by segment chart" is not asking for a total)
  const qi = norm(q).replace(norm(v.title ?? ''), ' ').replace(norm(label), ' ');
  if (/\b(highest|peak|max(imum)?|top|best|most|biggest|largest)\b/i.test(qi) && sorted[0]) return { text: `In ${name}, the highest is ${sorted[0].label} at ${f(sorted[0].x)}${sorted[1] ? `, ahead of ${sorted[1].label} at ${f(sorted[1].x)}` : ''}.`, points: [], followUps: [`why is ${sorted[0].label} the highest?`], confidence: 0.9, topic: { ...topic, lead: lead(sorted[0]) } };
  if (/\b(lowest|min(imum)?|bottom|worst|least|smallest|dip)\b/i.test(qi) && sorted.length) { const lo = sorted[sorted.length - 1]; return { text: `In ${name}, the lowest is ${lo.label} at ${f(lo.x)}.`, points: [], followUps: [`why is ${lo.label} the lowest?`], confidence: 0.9, topic: { ...topic, lead: lead(lo) } }; }
  if (/\b(total|sum|altogether|in\s+all)\b/i.test(qi) && addsUp(model, value)) return { text: `${name} adds up to ${f(res.totals[0] as number)} of ${label}.`, points: [], followUps: [], confidence: 0.9, topic };
  if (/\b(average|mean)\b/i.test(qi) && pts.length) return { text: `The average ${v.category[0] ? model.fieldLabel(v.category[0]).toLowerCase() : 'item'} in ${name} has ${f(pts.reduce((t, p) => t + p.x, 0) / pts.length)} of ${label}.`, points: [], followUps: [], confidence: 0.85, topic };
  const shown = filtersNote(model, s.filters);
  return { text: `${name} shows ${label}${v.category.length ? ` by ${v.category.map(c => model.fieldLabel(c)).join(' and ')}` : ''}${shown}. ${reading.lead}`, points: reading.points, followUps: [`why is ${sorted[0]?.label ?? 'the top one'} the highest?`, 'summarise this page'], confidence: 0.9, topic };
  void page;
}

function aboutPage(model: Model, page: PageSeen): Reply {
  const lines: string[] = [];
  let numbers = 0;
  for (const s of page.visuals) {
    if (s.v.type === 'text' || s.v.type === 'slicer') continue;
    const r = readVisual(model, s.v, s.res);
    if (r.kind === 'other') continue;
    numbers++;
    lines.push(`${s.v.title || r.title}: ${r.lead}${r.points[0] && r.kind !== 'single' ? ' ' + r.points[0] : ''}`);
  }
  const slicers = page.visuals.filter(s => s.v.type === 'slicer' && s.v.filters[0]?.values?.length);
  const note = slicers.length ? ` The slicers are set to ${list(slicers.map(s => `${model.fieldLabel(s.v.category[0])}: ${list(s.v.filters[0].values!.map(k => labelOfKey(model, s.v.category[0], k)), 'or')}`))}.` : '';
  return { text: `The page "${page.name}" has ${numbers} chart${numbers === 1 ? '' : 's'} with numbers.${note} Here is what each one says.`, points: lines, followUps: ['what stands out on this page?', 'summarise this data'], confidence: 0.95 };
}

function filtersNote(model: Model, filters: VisualFilter[]): string {
  const vals = filters.filter(f => f.values?.length);
  return vals.length ? ` for ${list(vals.map(f => list(f.values!.map(k => labelOfKey(model, f.field, k)), 'or')))}` : '';
}

/** The date range of a time key from a chart ("ym2024-3", "y2024", "q2024-2"). */
function periodRange(key: string): [number, number] | null {
  const serial = (y: number, m: number, d: number) => Math.round((Date.UTC(y, m - 1, d) - Date.UTC(1899, 11, 30)) / 86400000);
  let m: RegExpExecArray | null;
  if ((m = /^ym(\d+)-(\d+)/.exec(key))) { const y = +m[1], mo = +m[2]; return [serial(y, mo, 1), serial(mo === 12 ? y + 1 : y, mo === 12 ? 1 : mo + 1, 1) - 1]; }
  if ((m = /^q(\d+)-(\d)/.exec(key))) { const y = +m[1], qn = +m[2]; return [serial(y, qn * 3 - 2, 1), serial(qn === 4 ? y + 1 : y, qn === 4 ? 1 : qn * 3 + 1, 1) - 1]; }
  if ((m = /^y(\d+)/.exec(key))) return [serial(+m[1], 1, 1), serial(+m[1], 12, 31)];
  return null;
}



