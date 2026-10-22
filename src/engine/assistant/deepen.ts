// Takes Ask past the first number. Once a question is answered, this looks at what was asked the
// way an analyst would: a question about how two things go together gets the relationship tested
// (strength, shape, break-even, whether it holds in every group, what acting on it is worth); a
// question about what drives a number gets its drivers; a number split by a column gets who leads
// and why, how sales turn into profit, the weak spot inside the weakest group and its momentum.
// The findings become the answer's points, with what to do and the caveats beside them.

import type { Model } from '../model';
import type { Reply } from './types';
import { labelOfKey, type Plan } from './read';
import { framesOf, Frame, type Col } from '../analyst/frame';
import { mentioned, drivers } from '../analyst/generic';
import { relateDeep, breakdownDeep, groupVsRest } from '../analyst/deep';
import type { Analysis } from '../analyst';

/** "is X associated with Y", "does X affect Y", "X vs Y", "relationship between X and Y" */
export const RELATION = /\b(correlat\w*|associat\w*\s+with|relationship|related\s+to|relates?\s+to|link(ed|s)?\s+(to|with|between)|connection\s+between|affect(s|ed|ing)?|impact(s|ed|ing)?\s+(on\s+)?|effect\s+(of|on)|influenc\w*|depend(s|ent)?\s+on|go(es)?\s+(hand\s+in\s+hand|together)|move\s+together|vs\.?|versus|lead(s)?\s+to|tied\s+to|hurt(s|ing)?|eat(s|ing)?\s+into)\b/i;
/** "what drives profit", "key drivers of attrition", "what affects satisfaction" */
export const DRIVERS = /\b(what\s+(drives?|affects?|influences?|determines?|explains?|causes?|impacts?|is\s+behind)|key\s+(drivers?|factors?|influencers?)|drivers?\s+of|factors?\s+(behind|of|for|that\s+affect))\b/i;

/** Analyses that already go deep: these are left as they are. */
const DEEP_ALREADY = new Set(['value', 'loss', 'profitability', 'customers', 'attrition', 'engagement', 'diversity', 'payfit', 'training', 'whatif', 'forecast', 'shipping', 'markets', 'drivers', 'concentration', 'relation', 'breakdown']);

function frameFor(model: Model, q: string, plan: Plan | null): Frame | null {
  const frames = framesOf(model);
  if (!frames.length) return null;
  const named = plan?.table ? frames.find(f => f.name === plan.table || f.profile.table.id === plan.table) : undefined;
  const f0 = named ?? frames.map(f => ({ f, k: mentioned(f, q).length })).sort((a, b) => b.k - a.k || b.f.n - a.f.n)[0].f;
  return new Frame(f0.profile, model);
}

/** The analyst column behind a field of the plan (a sheet column, or a measure named like one). */
function colOf(f: Frame, model: Model, ref: { column?: string; measure?: string } | undefined): Col | undefined {
  if (!ref) return undefined;
  if (ref.column) return f.col(ref.column);
  if (ref.measure) {
    const m = model.wb.measures.find(x => x.id === ref.measure);
    const ref1 = m && /^\s*=?\s*(SUM|AVERAGE)\s*\(\s*'?[^'[]*'?\[([^\]]+)\]\s*\)\s*$/i.exec(m.formula);
    if (ref1) return f.col(ref1[2]);
  }
  return undefined;
}

/** a number worth analysing: not a date stored as a number, not a year */
const isNum = (c: Col) => (c.p.role === 'measure' && c.p.type !== 'date' && c.p.kind !== 'year' && !/\bdate\b/i.test(c.name)) || !!c.p.binary;
const usable = (c: Col) => isNum(c) || c.p.role === 'category' || c.p.role === 'flag' || c.p.role === 'bucket';

/** The deeper look for a question that has been answered, or null when there is nothing to add. */
export function deepLook(asked: string, q: string, plan: Plan | null, model: Model): { analysis: Analysis; replaceText: boolean } | null {
  const f = frameFor(model, q, plan);
  if (!f || f.n < 10) return null;
  const said = mentioned(f, q).filter(usable);
  const dim = plan?.dim && !plan.dim.dateLevel ? colOf(f, model, plan.dim) : undefined;
  // "Sales vs Profit by Region" is a split with two numbers; "discount vs profit" is a relationship
  const splitAsked = !!dim && /\b(by|per|across|for\s+each|each|every|wise)\b/i.test(q);
  if (RELATION.test(q) && !splitAsked) {
    const pair = said.slice(0, 2);
    if (pair.length === 2) {
      let [x, y] = pair;
      if (/\b(affected|driven|influenced|explained|impacted|caused|hurt|helped|shaped)\s+by\b|\bdepends?\s+on\b|\bdue\s+to\b|\bbecause\s+of\b/i.test(q)) [x, y] = [y, x];
      const a = relateDeep(f, x, y, asked);
      if (a) return { analysis: a, replaceText: true };
    }
  }
  // "do online orders get returned more?": one group named, a number named, and a comparison
  const pick = plan?.filters.find(x => x.values?.length === 1 && x.field.column);
  if (pick && /\b(more|less|fewer|higher|lower|bigger|smaller|better|worse|than)\b/i.test(q) && /^\s*(do|does|did|is|are|was|were|have|has)\b/i.test(q)) {
    const g = f.col(pick.field.column!);
    const planned = colOf(f, model, plan!.values[0]);
    const y = said.find(c => c !== g && isNum(c)) ?? (planned && planned !== g && isNum(planned) ? planned : undefined);
    const label = g ? labelOfKey(model, pick.field, pick.values![0]) : '';
    if (g && y) { const a = groupVsRest(f, g, label, y, asked); if (a) return { analysis: a, replaceText: true }; }
  }
  if (DRIVERS.test(q)) {
    const a = drivers(f, q);
    if ('headline' in a && a.headline) {
      // then the strongest lever, looked at properly: how much, where it turns, what it is worth
      const target = f.col(a.used.find(u => u.concept === 'outcome')?.column ?? '');
      const sizeOf = (c: Col) => ['sales', 'quantity'].includes(f.conceptOf(c) ?? '') || /sales|revenue|amount|quantity|units/i.test(c.name);
      const lever = target ? (a.tables[0]?.rows ?? []).map(r => f.col(String(r[0]))).find((c): c is Col => !!c && c !== target && c.p.role === 'measure' && !sizeOf(c) && !(c.ratio && (c.ratio.num === target || c.ratio.den === target))) : undefined;
      const d = lever && target && target.p.role === 'measure' ? relateDeep(f, lever, target, `does ${lever.name} affect ${target.name}`) : null;
      if (d) {
        a.findings.push(`Looking closer at ${lever!.name}: ${d.headline.replace(/^(Yes|No)[^.]*\.\s*/, '')}`, ...d.findings.slice(1, 4));
        a.actions.push(...d.actions);
        a.assumptions.push(...d.assumptions.filter(x => !a.assumptions.includes(x)));
        a.tables.push(...d.tables.slice(0, 1));
      }
      return { analysis: a, replaceText: true };
    }
  }
  // a split by an id or a long list of names (orders, customers) is a lookup, not something to read into
  const readable = dim && dim.p.role !== 'id' && dim.p.distinct <= 60;
  if (dim && readable && plan && plan.values.length && ['breakdown', 'rank', 'share', 'compare', 'value'].includes(plan.op)) {
    // the numbers as the question names them ("profit margin by region" is about the margin, not profit)
    const nums = said.filter(c => isNum(c) && c !== dim);
    // a number the question did not name (Ask fell back on the main one) is not worth a deep look
    if (!nums.length && plan.assumedValue) return null;
    const y = nums[0] ?? colOf(f, model, plan.values[0]);
    if (!y || y === dim || !isNum(y)) return null;
    const also = nums[1] ?? colOf(f, model, plan.values[1]);
    const a = breakdownDeep(f, y, dim, asked, also);
    if (a) return { analysis: a, replaceText: false };
  }
  return null;
}

/** Adds the deeper look to an answer: findings as points, plus what to do and the caveats. */
export function deepen(r: Reply, asked: string, q: string, plan: Plan | null, model: Model): Reply {
  if (r.choices?.length || r.macro) return r;
  const have = r.analyst?.analyses ?? [];
  // the analyst already did the relationship, but the plain answer led: the relationship leads instead
  const rel = have.find(a => a.intent === 'relation');
  if (rel && RELATION.test(q) && have[0] === rel && !/\b(by|per|each)\b/i.test(q)) { r.text = rel.headline; r.points = rel.findings.slice(0, 7); }
  let added: Analysis | undefined;
  if (!have.some(a => DEEP_ALREADY.has(a.intent))) {
    let look: ReturnType<typeof deepLook> = null;
    try { look = deepLook(asked, q, plan, model); } catch { look = null; }
    if (look) {
      const a = look.analysis;
      added = a;
      // a worked answer with its own split (margin by discount band) keeps the lead; a bare total gives way
      const worked = have.some(x => x.tables.some(t => t.rows.length > 1));
      if (look.replaceText && !worked) {
        r.text = a.headline;
        r.points = a.findings.slice(0, 7);
      } else {
        // the plain answer stays first; the analyst's reading follows it
        const extra = [...(look.replaceText ? [a.headline] : []), ...a.findings].filter(x => !r.points.includes(x)).slice(0, 6);
        r.points = [...r.points.slice(0, 3), ...extra];
      }
      r.analyst = { analyses: [...have, a], lacking: r.analyst?.lacking ?? [] };
    }
  }
  const lead = added ?? r.analyst?.analyses[0];
  if (lead) {
    r.actions ??= lead.actions.slice(0, 4);
    r.caveats ??= [...lead.assumptions, ...lead.gaps].slice(0, 3);
  }
  return r;
}
