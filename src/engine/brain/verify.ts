// MeeBI's check of a plan before anything is carried out. Whoever wrote the plan (what MeeBI learned,
// the offline model in the desktop app, or Gemini), it is read against the request itself: every
// column the request names must be in it, a chart type the request asks for must be the one made,
// "average" must be an average, every part of a request with several parts needs its step, and an
// answer's sentence may not hold a number or name MeeBI did not work out. Problems that make the
// plan wrong ("block") send it back to be written again with the reasons; smaller doubts ("warn")
// are shown with the answer.

import { FIGURE_PARTS, type BrainPlan, type BrainSchema, type PlanChart, type PlanStep } from './plan';

export interface PlanCheck {
  /** the plan does not do what was asked */
  block: string[];
  /** it may not: shown with the answer */
  warn: string[];
}

const key = (s: string) => s.toLowerCase().replace(/[^a-z0-9]+/g, ' ').trim();

function chartsOf(p: BrainPlan): PlanChart[] {
  return p.steps.flatMap((s): PlanChart[] => (s.kind === 'chart' ? [s.chart] : s.kind === 'dashboard' ? s.charts : s.kind === 'answer' && s.chart ? [s.chart] : []));
}

/** Words for a chart type, and the plan types that satisfy them. */
const CHART_WORDS: [RegExp, string[], string][] = [
  [/\b(?:pie|doughnut|donut)\b/, ['pie', 'donut'], 'a pie or donut chart'],
  [/\bline\s+(?:chart|graph)\b|\btrend\s*line\b/, ['line', 'area', 'combo'], 'a line chart'],
  [/\bheat\s*-?\s*maps?\b/, ['heatmap', 'matrix'], 'a heat map'],
  [/\bscatter\b/, ['scatter'], 'a scatter chart'],
  [/\btree\s*map\b/, ['treemap'], 'a treemap'],
  [/\bfunnel\b/, ['funnel'], 'a funnel'],
  [/\bwaterfall\b/, ['waterfall'], 'a waterfall chart'],
  [/\bgauge\b/, ['gauge'], 'a gauge'],
  [/\bhistogram\b/, ['histogram'], 'a histogram'],
  [/\bbox\s*-?\s*(?:plot|and whisker)\b/, ['boxPlot'], 'a box plot'],
  [/\b(?:filled\s+map|choropleth)\b|(?<!heat\s?-?\s?)\bmap\s+(?:of|chart|showing)\b/, ['filledMap', 'map'], 'a map'],
  [/\barea\s+(?:chart|graph)\b/, ['area'], 'an area chart'],
  [/\bstacked\b/, ['stackedColumn', 'stackedBar', 'percentColumn'], 'a stacked chart'],
  [/\b(?:bar|column)\s+(?:chart|graph)s?\b|\bbars\b/, ['bar', 'column', 'stackedBar', 'stackedColumn', 'percentColumn', 'combo'], 'a bar or column chart'],
  [/\b(?:kpi|scorecard)\b/, ['card', 'gauge'], 'a KPI card'],
];

const QUESTION = /^\s*(?:which|what|who|whom|whose|when|where|how\s+(?:many|much)|is|are|was|were|does|do|did|list|tell\s+me|name\s+the)\b/i;
const MAKE = /\b(?:make|create|build|draw|plot|show|give|add|prepare|design|generate|chart|graph|visual|dashboard|heat\s*-?\s*map)\b/i;
const EDIT = /\b(?:delete|remove)\s+(?:the\s+)?(?:rows?|duplicates?|blank|empty|columns?)\b|\bremove\s+duplicates\b|\bsort\s+(?:the\s+)?(?:sheet|data|rows|table|by)\b|\bhighlight\b|\bmake\s+(?:the\s+)?header\s+bold\b|\bbold\b|\bfreeze\b|\bfill\s+(?:down|blanks?|empty)\b|\btrim\b|\b(?:upper|lower|proper)\s*case\b/i;

/** The parts of a request said one after another ("do this, then that; and rename ..."). */
export function requestParts(request: string): string[] {
  return request.split(/\b(?:and\s+)?then\b|\bafter\s+that\b|;|\n/i).map(x => x.trim()).filter(x => x.split(/\s+/).length >= 2);
}

/** The numbers an answer's sentence holds outside its blanks. */
function loneNumbers(text: string): string[] {
  return [...text.replace(/\{\{?[^}]*\}?\}/g, ' ').matchAll(/(?<![\w.])\d[\d,]*(?:\.\d+)?%?(?![\w])/g)].map(m => m[0].replace(/,/g, ''));
}

/** Check a plan against the request and the outline of the data, before any of it is carried out. */
export function verifyPlan(request: string, plan: BrainPlan, schema: BrainSchema): PlanCheck {
  const block: string[] = [], warn: string[] = [];
  const asked = request.replace(/[‘’]/g, "'");
  const said = ` ${key(asked)} `;
  const lower = asked.toLowerCase();
  if (plan.clarify && !plan.steps.length) return { block, warn };
  if (!plan.steps.length) return { block: ['the plan has no steps'], warn };
  // everything the plan says, to find a column in (a rename, a sheet command, a formula, a title)
  const planText = ` ${key(JSON.stringify(plan.steps))} `;
  const columns = schema.tables.flatMap(t => t.columns);

  // 1. every column the request names is used
  const named = columns.filter(c => { const k = key(c.name); return k.length >= 3 && said.includes(` ${k} `); });
  // a short name inside a longer one that is also named ("Date" in "Order Date") is the longer one
  const own = named.filter(c => !named.some(o => o !== c && ` ${key(o.name)} `.includes(` ${key(c.name)} `) && said.split(` ${key(o.name)} `).join(' ').indexOf(` ${key(c.name)} `) < 0));
  for (const c of own) if (!planText.includes(` ${key(c.name)} `)) block.push(`the request names the column "${c.name}" but the plan does not use it`);

  // 2. the chart type asked for is the one made
  const charts = chartsOf(plan);
  const types = new Set<string>(charts.map(c => c.type));
  for (const [re, ok, say] of CHART_WORDS) {
    if (!re.test(lower)) continue;
    if (charts.length && !ok.some(t => types.has(t))) block.push(`the request asks for ${say} but the plan makes ${[...types].join(', ')}`);
    else if (!charts.length && !plan.steps.some(s => s.kind === 'sheet')) block.push(`the request asks for ${say} but the plan makes no chart`);
  }
  if (/\bdashboard\b|\breport\s+page\b/.test(lower) && !plan.steps.some(s => s.kind === 'dashboard')) warn.push('the request asks for a dashboard but the plan makes no new page');

  // 3. the kind of number asked for
  const aggs = new Set<string>([
    ...charts.flatMap(c => c.values.map(v => v.agg)),
    ...plan.steps.flatMap(s => (s.kind === 'answer' ? s.figures.map(f => f.value.agg) : [])),
  ]);
  const formulas = plan.steps.filter((s): s is Extract<PlanStep, { kind: 'measure' }> => s.kind === 'measure').map(s => s.formula.toUpperCase()).join(' ');
  const numeric = aggs.size > 0 || !!formulas;
  if (numeric && /\b(?:average|averages|avg|mean)\b/.test(lower) && !aggs.has('avg') && !aggs.has('median') && !/AVERAGE/.test(formulas)) block.push('the request asks for an average but the plan works out no average');
  if (numeric && /\bmedian\b/.test(lower) && !aggs.has('median') && !/MEDIAN/.test(formulas)) block.push('the request asks for a median but the plan works out no median');
  if (numeric && /\bhow\s+many\b|\bnumber\s+of\b|\bcount\b/.test(lower) && !aggs.has('count') && !aggs.has('countDistinct') && !/COUNT/.test(formulas)) warn.push('the request asks how many but the plan counts nothing');
  if (numeric && /\bhow\s+much\b|\bsum\b/.test(lower) && !aggs.has('sum') && !/SUM/.test(formulas)) warn.push('the request asks how much but the plan adds nothing up');

  // 4. one step for each part of the request
  const parts = requestParts(asked);
  if (parts.length > 1 && plan.steps.length < parts.length) block.push(`the request has ${parts.length} parts but the plan has ${plan.steps.length} step${plan.steps.length === 1 ? '' : 's'}`);

  // 5. renames and sheet edits that were asked for
  const renameTo = [...asked.matchAll(/\brename\b[^.;\n]*?\bto\s+["']?([^"'.;,\n]+?)["']?(?=\s*(?:,|;|\.|\band\b|\bthen\b|$))/gi)].map(m => m[1].trim()).filter(Boolean);
  if (/\brename\b/i.test(asked) && !plan.steps.some(s => s.kind === 'renameTable' || s.kind === 'renameColumn' || (s.kind === 'sheet' && /\brename\b/i.test(s.command)))) block.push('the request asks for a rename but the plan renames nothing');
  for (const to of renameTo) if (!planText.includes(` ${key(to)} `)) block.push(`the request renames something to "${to}" but the plan does not`);
  if (EDIT.test(asked) && !plan.steps.some(s => s.kind === 'sheet')) block.push('the request asks to change the sheet but the plan has no sheet edit');

  // 6. a question gets an answer, and an answer holds only worked-out numbers
  if (QUESTION.test(asked) && !MAKE.test(asked) && !EDIT.test(asked) && !plan.steps.some(s => s.kind === 'answer' || s.kind === 'ask' || s.kind === 'chart')) block.push('the request is a question but the plan gives no answer');
  const fromRequest = new Set(loneNumbers(asked));
  const parts6 = new Set<string>(FIGURE_PARTS);
  for (const s of plan.steps) {
    if (s.kind !== 'answer') continue;
    const ids = new Set(s.figures.map(f => f.id));
    for (const m of s.text.matchAll(/\{\{?\s*(f\d{1,2})(?:\.([A-Za-z]+))?\s*\}?\}/g)) {
      if (!ids.has(m[1])) block.push(`the answer has a blank {${m[1]}} for a figure the plan does not work out`);
      else if (m[2] && !parts6.has(m[2])) block.push(`the answer has a blank {${m[1]}.${m[2]}} MeeBI cannot fill`);
    }
    if (!/\{\{?\s*f\d/.test(s.text) && s.figures.length) block.push('the answer\'s sentence has no blanks, so its numbers would not come from the data');
    const made = loneNumbers(s.text).filter(n => !fromRequest.has(n));
    if (made.length) block.push(`the answer's sentence states ${made.slice(0, 3).join(', ')} itself; every number must be a blank MeeBI fills`);
  }

  // 7. a year the request names is used
  for (const y of new Set(asked.match(/\b(?:19|20)\d{2}\b/g) ?? [])) if (!JSON.stringify(plan.steps).includes(y)) warn.push(`the request names ${y} but the plan does not filter on it`);

  return { block: [...new Set(block)], warn: [...new Set(warn)] };
}

/** How far off a plan is: fewer problems is better, blocking ones count most. */
export const checkScore = (c: PlanCheck) => c.block.length * 10 + c.warn.length;

/** The reasons, said back to the planner so it can write the plan again. */
export function feedbackFor(c: PlanCheck): string[] {
  return [...c.block, ...c.warn].slice(0, 8);
}
