// The analyst: reads a business question in everyday English, works out what
// kind of analysis it calls for, finds the table and columns that fit, and
// answers with real numbers. Fully offline; no outside service is involved.

import type { Model } from '../model';
import { framesOf, Frame } from './frame';
import { attritionRisk, engagement, payEquity, payVsPerformance, trainingRoi, whatIfAttrition, leftOf } from './hr';
import { lossDrivers, forecast, shipping, customers, marketExpansion, whatIfSales } from './commerce';
import { drivers, relation } from './generic';
import type { Analysis, Lacking } from './types';

export type { Analysis, Lacking, ResultTable, Cell } from './types';

type Handler = (f: Frame, q: string) => Analysis | Lacking;
interface Intent { id: string; cues: [RegExp, number][]; run: Handler; needs: string[] }

const INTENTS: Intent[] = [
  { id: 'engagement', run: engagement, needs: ['engagement', 'satisfaction', 'performance', 'productivity'], cues: [[/engag/, 3], [/quiet(ly)?[\s-]*quit/, 5], [/productiv|disengag|motivat|morale|checked[\s-]*out|coasting/, 2], [/long[\s-]*(tenure|serving|standing)|tenured|veteran/, 1]] },
  { id: 'diversity', run: payEquity, needs: ['gender', 'ethnicity', 'salary'], cues: [[/divers|inclusi|\bd\s*&\s*i\b|\bdei\b/, 3], [/pay\s*(equity|gap|parity)|equal\s*pay|equitabl|gender\s*(pay|gap)|fair(ly)?\s*paid/, 4], [/gender|female|women|\bmen\b|\bmale|ethnic|\brace\b|minorit|representation/, 2]] },
  { id: 'payfit', run: payVsPerformance, needs: ['performance', 'salary'], cues: [[/(perform\w*|rating|appraisal)[\w\s,'-]{0,60}(pay|salar|reward|compensat|bonus|promot|financial|raise|hike)|(pay|salar|reward|compensat|bonus|promot|raise|hike)[\w\s,'-]{0,60}(perform\w*|rating)/, 4], [/mismatch|misalign|alignment|under[\s-]?paid|over[\s-]?paid/, 2], [/promotion\s*recency|since\s*(their\s*)?(last\s*)?promotion/, 2]] },
  { id: 'training', run: trainingRoi, needs: ['training', 'performance'], cues: [[/training|upskill|learning\s*(and|&)\s*development|\bl\s*&\s*d\b|courses?\b|workshops?/, 3], [/\broi\b|return\s*on|impact|payback|effective|worth\s*it/, 1]] },
  { id: 'whatif', run: (f, q) => (/attrition|turnover|leav|quit|resign|headcount|workforce|staff|employees?/i.test(q) && leftOf(f) ? whatIfAttrition(f, q) : whatIfSales(f, q)), needs: ['attrition', 'sales', 'profit'], cues: [[/what[\s-]*if|what\s*(would\s*)?happens?\s*if|suppose|imagine|scenario|simulat|sensitivity/, 4], [/\bif\b.*\b(ris|increas|grow|go(es)?\s*up|jump|drop|fall|decreas|reduc|cut|doubl|halv)/, 2], [/\bif\b[^?.]*?\d+(\.\d+)?\s*(%|percent|per\s*cent|points?)|\bif\b[^?.]*\b(doubles?|halves?)\b/, 2], [/projected\s*impact|impact\s*on|effect\s*on/, 1]] },
  { id: 'attrition', run: attritionRisk, needs: ['attrition', 'exitDate'], cues: [[/attrition|turn\s*over/, 3], [/\bleav(e|es|ing)\b|\bleavers?\b|\bquit(s|ting)?\b|resign|\bexit(s|ing)?\b|walk(ing)?\s*out/, 2], [/flight\s*risk|retention|retain(ing)?\s*(staff|employees|people|talent)|keep\s*(our\s*)?(staff|employees|people)/, 2], [/combination|segment|intervention|mitigat|prevent|high[\s-]*risk/, 1], [/employee|staff|people|workforce|talent|team\s*members/, 0.5]] },
  { id: 'loss', run: lossDrivers, needs: ['profit'], cues: [[/los(e|es|ing|t)\s*money|\blos(s|ses)\b|losing|unprofitab|negative\s*profit|bleed|money\s*drain/, 3], [/discount|markdown|rebate/, 2], [/pricing|profitab|margin/, 2], [/polic/, 1]] },
  { id: 'forecast', run: forecast, needs: ['orderDate', 'sales'], cues: [[/forecast|predict|projection|outlook|demand\s*plan|look\s*like\s*in|next\s*(year|quarter|month|fy)|future|expected\s*(sales|revenue|demand)|will\s+\w+\s*(sales|revenue|demand)/, 3], [/\b(fy\s*)?20[2-9]\d\b/, 1], [/reliab|accura|confiden|trust/, 1]] },
  { id: 'shipping', run: shipping, needs: ['shipMode'], cues: [[/ship|dispatch|deliver|logistic|freight|courier|supply\s*chain|fulfil/, 3], [/priorit|mode|method/, 1], [/efficien|correct|right|wrong/, 1]] },
  { id: 'customers', run: customers, needs: ['customer', 'orderDate'], cues: [[/customers?|clients?|buyers?|shoppers?|accounts?\b/, 2], [/\bclv\b|\bltv\b|lifetime\s*value/, 4], [/churn|laps(e|es|ed|ing)|win[\s-]?back|dormant|inactive|stopped\s*buying|repeat\s*purchase/, 3], [/\brfm\b|segment(ation|s)?|loyal|\bvip\b|targeted\s*investment|deserve|best\s*customers/, 2]] },
  { id: 'markets', run: marketExpansion, needs: ['country', 'market', 'region'], cues: [[/expan|growth\s*invest|where\s*(to|should\s*we|do\s*we)\s*grow|new\s*markets|deprioriti|saturat|scale\s*back|pull\s*out|operational\s*fix/, 4], [/(which|what)\s*(countries|country|markets?|regions?|states?|cities|territor)/, 2], [/invest/, 1]] },
  { id: 'drivers', run: drivers, needs: [], cues: [[/what\s*(drives|affects|influences|causes|impacts|determines|explains|is\s*behind)|why\s*(do|does|are|is|did|were)|key\s*(drivers|influencers|factors)|\bdrivers?\b|factors?\s*(behind|of|for|that)|reasons?\s*(for|behind|why)/, 3]] },
  { id: 'relation', run: relation, needs: [], cues: [[/correlat|relationship\s*between|relate[sd]?\s*to|associated\s*with|link(ed)?\s*(between|to)|connection\s*between|effect\s*of\s*.+\s*on|impact\s*of\s*.+\s*on|depend(s)?\s*on|vs\.?\s|versus/, 3]] },
];

const MIN_SCORE = 3;

/** How strongly a question asks for each kind of analysis (highest first). */
export function intentsOf(question: string): { id: string; score: number }[] {
  const q = question.toLowerCase();
  const out = INTENTS.map(it => ({ id: it.id, score: it.cues.reduce((s, [re, w]) => s + (re.test(q) ? w : 0), 0) }));
  // "churn" of customers is not staff attrition, and the other way round
  const cust = /customer|client|buyer|shopper|clv|lifetime/i.test(q), staff = /employee|staff|workforce|attrition|people\s*analytics|\bhr\b|tenure/i.test(q);
  if (cust && !staff) out.find(o => o.id === 'attrition')!.score -= 3;
  if (staff && !cust) out.find(o => o.id === 'customers')!.score -= 3;
  return out.filter(o => o.score > 0).sort((a, b) => b.score - a.score);
}

/** Does the sentence look like a business question rather than a command? */
export function isBusinessQuestion(question: string): boolean {
  return (intentsOf(question)[0]?.score ?? 0) >= MIN_SCORE;
}

export interface AnalystResult { analyses: Analysis[]; lacking: Lacking[] }

/** The frame where the intent's columns are found best (most concepts present). */
function framesFor(frames: Frame[], it: Intent): Frame[] {
  if (!it.needs.length) return frames;
  return frames.map(f => ({ f, s: it.needs.filter(k => f.find(k)).length })).sort((a, b) => b.s - a.s || b.f.n - a.f.n).map(x => x.f);
}

function runOne(question: string, frames: Frame[], model: Model): Analysis | Lacking | null {
  const ranked = intentsOf(question).filter(x => x.score >= MIN_SCORE);
  let firstLack: Lacking | null = null;
  for (const r of ranked.slice(0, 3)) {
    const it = INTENTS.find(x => x.id === r.id)!;
    for (const f0 of framesFor(frames, it).slice(0, 4)) {
      // a fresh frame so "columns used" belongs to this answer only
      const f = new Frame(f0.profile, model);
      let res: Analysis | Lacking;
      try { res = it.run(f, question); } catch { continue; }
      if ('headline' in res) return res;
      firstLack ??= res;
    }
    // a strong, clear intent that the data can't support is reported, rather than answered off-topic
    if (r.score >= ranked[0].score && firstLack) break;
  }
  return firstLack;
}

/** Break a pasted list of questions into separate questions. */
export function splitQuestions(text: string): string[] {
  const parts = text.replace(/\r/g, '').split(/\?\s+|\?$|\n{2,}|\n(?=\s*(?:\d+[.)]|[-*•]|[A-Z][\w &/,-]{2,60}:))/).map(s => s.trim()).filter(s => s.length > 8);
  return parts.length ? parts : [text.trim()];
}

/** Answer one question, or several pasted together. Null when it isn't a business question. */
export function analyze(question: string, model: Model): AnalystResult | null {
  const text = question.trim();
  if (!text) return null;
  const parts = splitQuestions(text).filter(isBusinessQuestion);
  if (!parts.length) return null;
  const frames = framesOf(model);
  if (!frames.length) return null;
  const out: AnalystResult = { analyses: [], lacking: [] };
  const seen = new Set<string>();
  for (const p of parts.slice(0, 8)) {
    const res = runOne(p, frames, model);
    if (!res) continue;
    const key = `${res.intent}:${res.table}:${res.intent === 'whatif' || res.intent === 'drivers' || res.intent === 'relation' ? p : ''}`;
    if (seen.has(key)) continue;
    seen.add(key);
    if ('headline' in res) out.analyses.push(res); else out.lacking.push(res);
  }
  return out.analyses.length || out.lacking.length ? out : null;
}
