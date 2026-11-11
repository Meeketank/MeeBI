// The analyst: reads a business question in everyday English, works out what
// kind of analysis it calls for, finds the table and columns that fit, and
// answers with real numbers. Fully offline; no outside service is involved.

import type { Model } from '../model';
import { framesOf, Frame } from './frame';
import { attritionRisk, engagement, payEquity, payVsPerformance, trainingRoi, whatIfAttrition, whatIfMix, whatIfLever, leftOf, segmentIn } from './hr';
import { lossDrivers, forecast, shipping, customers, marketExpansion, whatIfSales } from './commerce';
import { drivers, relation, concentration } from './generic';
import { valueStory, profitability } from './value';
import { answerFact } from './facts';
import { answerStructure } from './structure';
import { readQuestion } from '../vocabulary';
import { sampleNote } from '../bigStats';
import { blankMeanings, blankNote } from './blanks';
import { dataGuide } from './guide';
import { fitVisual } from './visuals';
import { prove } from './proof';
import type { Analysis, Lacking } from './types';

export type { Analysis, Lacking, ResultTable, Cell, ChartKind, Proof, ProofCheck } from './types';
export { readColumns, partOf, chartName } from './guide';

type Handler = (f: Frame, q: string) => Analysis | Lacking;
interface Intent { id: string; cues: [RegExp, number][]; run: Handler; needs: string[] }

/** Asking for the problem in other words: "area of concern", "biggest concern", "red flags", "what is wrong". */
export const CONCERN = /\b(areas?|points?|sources?|causes?|biggest|main|key|major|top|primary|greatest|serious|important|critical|real)\s+(\w+\s+)?(of\s+)?concerns?\b|\bconcerns?\s+(in|about|with|for|regarding|around|over)\b|\b(any|what|which)\s+(are\s+|is\s+)?(the\s+)?concerns?\b|\bwhat\s+(should\s+)?concerns?\b|\bconcerning\b|\bred\s*flags?\b|\bweak\s*(spots?|points?|areas?)\b|\bproblem\s*areas?\b|\b(biggest|main|key|major|top|most\s+important|greatest|real)\s+(problems?|issues?|risks?|weakness(es)?|worr(y|ies))\b|\bpain\s*points?\b|\b(what|where)\s+should\s+(i|we|the\s+business|management|the\s+team)\s+(focus|prioriti[sz]e|look\s+first|improve|fix|work\s+on)\b|\bneeds?\s+(my\s+|our\s+|urgent\s+|immediate\s+)?attention\b|\bwhat\s+to\s+(focus\s+on|prioriti[sz]e|fix\s+first)\b|\bwhat('?s|\s+is)\s+(going\s+)?wrong\b|\bunderperform\w*/;

const GUIDE_CUES: [RegExp, number][] = [
  [/\b(understand|explain|describe|interpret|walk\s*(me\s*)?through|profile|document|break\s*down)\s+(the\s+|this\s+|my\s+|our\s+|each\s+|every\s+|all\s+(the\s+)?)?(data\s*set|dataset|data|columns?|fields?|variables?|features?|attributes?)\b/, 6],
  [/data\s*dictionary|codebook|meta\s*data|what\s+(does|do)\s+(each|every|the|these|this)\s+(column|field|variable|feature)s?\s+(mean|represent|hold|contain|stand\s+for)|(meaning|purpose|type|role)s?\s+of\s+(each|every|the|all)\s+(the\s+)?(column|field|variable|feature)s?|why\s+is\s+(each|every|this)\s+(column|field|variable)|what\s+(business\s+)?questions\s+can\s+(this|the|my)\s+data|questions?\s+(this|the)\s+data\s+can\s+answer|visuals?\s+(ready\s+)?for\s+(any|every|all)\s+(business\s+)?questions?/, 6],
];

const INTENTS: Intent[] = [
  { id: 'guide', run: () => { throw new Error('the guide is run with the model'); }, needs: [], cues: GUIDE_CUES },
  { id: 'engagement', run: engagement, needs: ['engagement', 'satisfaction', 'performance', 'productivity'], cues: [[/engag/, 3], [/quiet(ly)?[\s-]*quit/, 5], [/engagement\s*index|composite\s*(index|score|metric)/, 3], [/productiv|disengag|motivat|morale|checked[\s-]*out|coasting/, 2], [/long[\s-]*(tenure|serving|standing)|tenured|veteran/, 1]] },
  { id: 'diversity', run: payEquity, needs: ['gender', 'ethnicity', 'salary'], cues: [[/divers|inclusi|\bd\s*&\s*i\b|\bdei\b/, 3], [/pay\s*(equity|gap|parity)|equal\s*pay|equitabl|gender\s*(pay|gap)|fair(ly)?\s*paid/, 4], [/gender|female|women|\bmen\b|\bmale|ethnic|\brace\b|minorit|representation/, 2]] },
  { id: 'payfit', run: payVsPerformance, needs: ['performance', 'salary'], cues: [[/(perform\w*|rating|appraisal)[\w\s,'-]{0,60}(pay|salar|reward|compensat|bonus|promot|financial|raise|hike)|(pay|salar|reward|compensat|bonus|promot|raise|hike)[\w\s,'-]{0,60}(perform\w*|rating)/, 4], [/mismatch|misalign|alignment|under[\s-]?paid|over[\s-]?paid/, 2], [/promotion\s*recency|since\s*(their\s*)?(last\s*)?promotion/, 2]] },
  { id: 'training', run: trainingRoi, needs: ['training', 'performance'], cues: [[/training|upskill|learning\s*(and|&)\s*development|\bl\s*&\s*d\b|courses?\b|workshops?/, 3], [/training\s*(summary|intensity|dashboard|allocation|strategy|hours|sessions|focus)/, 3.5], [/\broi\b|return\s*on|impact|payback|effective|worth\s*it/, 1]] },
  { id: 'whatif', run: (f, q) => (/gender|balance|\bmix\b|composition|diversity|representation|ethnic|female|women/i.test(q) && !/sales|revenue|profit/i.test(q) ? whatIfMix(f, q) : /attrition|turnover|leav|quit|resign|headcount|workforce|staff|employees?|retention|retain/i.test(q) && leftOf(f) ? (/hike|raise|pay|salary|income|bonus|stock|overtime|training|promotion|satisf|distance|travel/i.test(q) && !segmentIn(f, q) ? whatIfLever(f, q) : whatIfAttrition(f, q)) : whatIfSales(f, q)), needs: ['attrition', 'sales', 'profit'], cues: [[/what[\s-]*if|what\s*(would\s*)?happens?\s*if|suppose|imagine|scenario|simulat|sensitivity/, 4], [/\bif\b.*\b(ris|increas|grow|go(es)?\s*up|jump|drop|fall|decreas|reduc|cut|doubl|halv)/, 2], [/\bif\b[^?.]*?\d+(\.\d+)?\s*(%|percent|per\s*cent|points?)|\bif\b[^?.]*\b(doubles?|halves?)\b/, 2], [/projected\s*impact|impact\s*on|effect\s*on/, 1], [/hypothetical|assum(e|ing|ption)|illustrat\w*\s*how/, 3], [/would\s*(shift|change|move|translate)|translate\s*into|retention\s*estimate|under\s*a\s*(stated\s*)?\w+\s*polic/, 5]] },
  { id: 'attrition', run: attritionRisk, needs: ['attrition', 'exitDate'], cues: [[/attrition|turn\s*over/, 3], [/making\s+(people|staff|employees|them)\s+(quit|leave|resign)|(caus|reason|driv)\w*\s+(people\s+|staff\s+|employees\s+)?(to\s+)?(quit|leave|resign)|likely\s+to\s+(leave|quit|resign|go|exit)|at\s+risk\s+of\s+(leaving|quitting|resigning)|who\s+(will|might|may|could)\s+(leave|quit|resign)|(leave|quit|resign)\w*\s+(next|soon)|what\s+drives\s+(leavers?|attrition)|why\s+(?!.*\b(?:blank|empty|missing|null|nan)\b).*(leav(e|es|ing)|quit|left|resign)|drivers?\s+of\s+(leavers?|attrition)/, 4], [/(segment|split|break\s*down|slice|visuali[sz]e|show|track)\w*\s+(the\s+)?attrition|attrition\s+(by|rate|counts?|risk|trend|segment|pattern)|leavers\s+(by|per|rate|count|trend)/, 3.5], [/\bleav(e|es|ing|er|ers)?\b|\bleft\b|has\s+left|\bquit(s|ting)?\b|resign(ed)?|\bexit(s|ed|ing)?\b|walk(ing)?\s*out|depart(ed)?/, 2], [/flight\s*risk|retention|retain(ing)?\s*(staff|employees|people|talent)|keep\s*(our\s*)?(staff|employees|people)/, 2], [/combination|segment|intervention|mitigat|prevent|high[\s-]*risk/, 1], [/employee|staff|people|workforce|talent|team\s*members/, 0.5]] },
  { id: 'value', run: valueStory, needs: ['profit', 'sales'], cues: [
    [/(creat|driv|generat|mak|bring|winn)\w*\s+(sales|revenue)[^.?]{0,40}\b(destroy|los|eros|erod|burn|kill|leak|wast)\w*|destroy\w*\s+value|value\s*(destr|leak|eros)|creating\s+value|simply\s+creating\s+sales|sales\s+but\s+(not\s+)?(weak|low|poor|negative|no|little|thin|less)?\s*(profit|margin|value)|(high|strong|good|big|lots?\s+of)\s+(sales|revenue)[^.?]{0,40}(low|weak|poor|negative|thin|little|no)\s+(profit|margin|value)|(sales|revenue)\s+(vs\.?|versus|against|and)\s+(profit|margin)/, 5],
    [/\bvalue\b|profitab|margin|bottom\s*line/, 1],
    [/big\s*picture|data\s*story|where\s*to\s*act|act\s*first|what\s*should\s*(management|we|the\s*(business|company|manager))\s*do|management\s*decision|\bso\s+what\b|one\s*thing\s*(i|we)\s*would|looking\s*only\s*at\s*(total\s*)?(sales|revenue)|easily\s*(be\s*)?missed|overlook|relying\s*only\s*on\s*sales|area\s*of\s*concern|find\s*the\s*problem|where\s*is\s*the\s*problem|problem\s*(is\s*)?specific|same\s*(issue|problem)/, 3],
    [/\beros|\berod|eating\s*(into|away)|drag\w*\s*down|weak\s*profit|lags?\s*on\s*profit/, 2],
    [/specific\s*to\s*(a|one|the)\s*\w+|is\s*the\s*problem|same\s*(issue|problem)/, 2],
    // "concern" means the problem to find: "the most important area of concern", "biggest concern", "what is wrong"
    [CONCERN, 4]] },
  { id: 'profitability', run: profitability, needs: ['profit', 'sales'], cues: [[/(least|most|less|more)\s*profitab|(lowest|highest|worst|best|weakest|strongest|thinnest)\s*(profit\s*)?margin|profitab\w*\s*(by|of|per|across)|margins?\s*(by|per|across)|which\s+\w+\s+(makes?|earns?|generates?|brings?)\s*(the\s*)?(most|least|more|less)\s*(profit|money)/, 4]] },
  { id: 'concentration', run: concentration, needs: [], cues: [[/concentrat|clustered|skewed|disproportionat|unevenly|evenly\s*spread|spread\s*(out\s*)?(across|over|evenly)|mostly\s*(in|from)|come\s*from\s*(a|one|which)|where\s*do\s*\w+\s*come\s*from|where\s+do\s+(most\s+(of\s+)?)?(our\s+|the\s+)?\w+\s+come\s+from|lion'?s\s*share/, 4], [/\b(return|refund|complaint|defect|cancel\w*)s?\s*(rate|ratio)|rate\s*of\s*(return|refund)/, 4]] },
  { id: 'loss', run: lossDrivers, needs: ['profit'], cues: [[/(concern|problem|issue|worr|wrong)\w*[^.?]{0,40}discount|discount\w*[^.?]{0,40}(concern|problem|issue|worr|wrong)/, 3], [/los(e|es|ing|t)\s*money|\blos(s|ses)\b|losing|unprofitab|negative\s*profit|bleed|money\s*drain/, 3], [/discount|markdown|rebate/, 2], [/pricing|profitab|margin/, 2], [/polic/, 1]] },
  { id: 'forecast', run: forecast, needs: ['orderDate', 'sales'], cues: [[/forecast|predict|projection|outlook|demand\s*plan|look\s*like\s*in|next\s*(year|quarter|month|fy)|future|expected\s*(sales|revenue|demand)|will\s+\w+\s*(sales|revenue|demand)/, 3], [/\b(fy\s*)?20[2-9]\d\b/, 1], [/reliab|accura|confiden|trust/, 1],
    // an explicit ask for a forecast is a strong business question, not a plain total
    [/\bforecast\w*|\bprojection|\bpredict(?:ion)?\s+(?:for\s+|of\s+)?(?:the\s+|our\s+)?(?:next|future|coming|sales|revenue|demand|profit|orders)/, 1.5]] },
  { id: 'shipping', run: shipping, needs: ['shipMode'], cues: [[/ship|dispatch|deliver|logistic|freight|courier|supply\s*chain|fulfil/, 3], [/priorit|mode|method/, 1], [/efficien|correct|right|wrong/, 1]] },
  { id: 'customers', run: customers, needs: ['customer', 'orderDate'], cues: [[/customers?|clients?|buyers?|shoppers?|accounts?\b/, 2], [/\bclv\b|\bltv\b|lifetime\s*value/, 4], [/churn|laps(e|es|ed|ing)|win[\s-]?back|dormant|inactive|stopped\s*buying|repeat\s*purchase/, 3], [/\brfm\b|segment(ation|s)?|loyal|\bvip\b|targeted\s*investment|deserve|best\s*customers/, 2]] },
  { id: 'markets', run: marketExpansion, needs: ['country', 'market', 'region'], cues: [[/expan|growth\s*invest|where\s*(to|should\s*we|do\s*we)\s*grow|new\s*markets|deprioriti|saturat|scale\s*back|pull\s*out|operational\s*fix/, 4], [/(which|what)\s*(countries|country|markets?|regions?|states?|cities|territor)/, 2], [/invest/, 1]] },
  { id: 'drivers', run: drivers, needs: [], cues: [[/what\s*(drives|affects|influences|causes|impacts|determines|explains|is\s*behind)|why\s*(do|does|are|is|did|were)|key\s*(drivers|influencers|factors)|\bdrivers?\b|factors?\s*(behind|of|for|that)|reasons?\s*(for|behind|why)/, 3]] },
  { id: 'relation', run: relation, needs: [], cues: [[/correlat|relationship\s*between|(affected|driven|influenced|impacted)\s+by|relate[sd]?\s*to|associated\s*with|link(ed)?\s*(between|to)|connection\s*between|effect\s*of\s*.+\s*on|impact\s*of\s*.+\s*on|depend(s)?\s*on|vs\.?\s|versus/, 3], [/correlat|associated\s*with|relationship\s*between|(affected|driven|influenced|impacted|hurt)\s+by|go(es)?\s*(hand\s*in\s*hand|together)\s*with|move\s*together/, 1.5]] },
];

const MIN_SCORE = 3;
const GENERIC = new Set(['relation', 'drivers', 'concentration']);
const BROAD = new Set(['loss', 'value', 'profitability', 'customers', 'concentration']);

/** How strongly a question asks for each kind of analysis (highest first). */
export function intentsOf(question: string): { id: string; score: number }[] {
  const q = question.toLowerCase();
  const out = INTENTS.map(it => ({ id: it.id, score: it.cues.reduce((s, [re, w]) => s + (re.test(q) ? w : 0), 0) }));
  // "churn" of customers is not staff attrition, and the other way round
  const cust = /customer|client|buyer|shopper|clv|lifetime/i.test(q), staff = /employee|staff|workforce|attrition|people\s*analytics|\bhr\b|tenure/i.test(q);
  if (cust && !staff) out.find(o => o.id === 'attrition')!.score -= 3;
  if (staff && !cust) out.find(o => o.id === 'customers')!.score -= 3;
  // "relationship between training and performance" is a training question: the extra pull of
  // "associated with" only wins over the broad money stories, not over a specific topic
  const rel = out.find(o => o.id === 'relation')!;
  if (rel.score > 3 && out.some(o => !BROAD.has(o.id) && o.id !== 'relation' && o.id !== 'drivers' && o.score >= 3)) rel.score = Math.min(rel.score, 3);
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
      try {
        res = it.id === 'guide'
          ? dataGuide(f, question, q => { const r = runOne(q, [f0], model); return r && 'headline' in r ? r : null; })
          : it.run(f, question);
      } catch { continue; }
      if ('headline' in res) return finish(res, f);
      firstLack ??= res;
    }
    // a strong, clear intent that the data can't support is reported, rather than answered off-topic
    if (r.score >= ranked[0].score && firstLack && !GENERIC.has(r.id)) break;
  }
  return firstLack;
}

/** Every answer gets the chart that fits each of its tables, and its proof. */
function finish(a: Analysis, f: Frame): Analysis {
  for (const t of a.tables) { try { fitVisual(t); } catch { /* the table stays as it is */ } }
  if (!a.proof && a.intent !== 'guide') { try { a.proof = prove(a, f); } catch { /* an answer that cannot be checked is still shown */ } }
  return a;
}

/** Break a pasted list of questions into separate questions. */
export function splitQuestions(text: string): string[] {
  const parts = text.replace(/\r/g, '').split(/\?\s+|\?$|\n{2,}|\n(?=\s*(?:\d+[.)]|[-*•]|[A-Z][\w &/,-]{2,60}:))/).map(s => s.trim()).filter(s => s.length > 8);
  return parts.length ? parts : [text.trim()];
}

/** Answer one question, or several pasted together. Null when it isn't a question the data can answer in words. */
export function analyze(question: string, model: Model): AnalystResult | null {
  const text = question.trim();
  if (!text) return null;
  const frames = framesOf(model);
  if (!frames.length) return null;
  const out: AnalystResult = { analyses: [], lacking: [] };
  const seen = new Set<string>();
  const push = (res: Analysis | Lacking, p: string) => {
    const key = `${res.intent}:${res.table}:${res.intent === 'whatif' || res.intent === 'drivers' || res.intent === 'relation' || res.intent === 'fact' || res.intent === 'check' ? p : ''}`;
    if (seen.has(key)) return;
    seen.add(key);
    if ('headline' in res) out.analyses.push(res); else out.lacking.push(res);
  };
  for (const raw of splitQuestions(text).slice(0, 8)) {
    // read the sentence the way a person would: short forms spelled out, typos put right
    const tidy = readQuestion(raw, model).text;
    const p = isBusinessQuestion(raw) ? raw : tidy;
    const top = intentsOf(p)[0]?.score ?? 0;
    // a question about how the data hangs together ("does each customer have one segment") is answered first
    const check = answerStructure(tidy, model);
    // a plain question ("which company has the least sales") gets a direct answer in words
    const fact = check ? null : answerFact(tidy, model);
    const deep = top >= MIN_SCORE && (!check || top >= 5) ? runOne(p, frames, model) : null;
    // a strong business question leads with the deeper answer; otherwise the direct answer comes first
    const deepFirst = deep && 'headline' in deep && top >= 4;
    if (deepFirst && check && top >= 5) push(deep, p);
    if (check) push(check, tidy);
    if (deepFirst) push(deep, p);
    if (fact) push(fact, tidy);
    if (deep && !deepFirst && !(fact && !('headline' in deep))) push(deep, p);
  }
  // direct answers and checks get their charts and proof too
  for (const a of out.analyses) { const f = frames.find(x => x.name === a.table); if (f && !a.proof) finish(a, f); }
  // a big table is read as a random sample of its rows: each answer on it says so
  for (const a of out.analyses) {
    const note = sampleNote(frames.find(f => f.name === a.table)?.sample);
    if (note && !a.assumptions.includes(note)) a.assumptions.unshift(note);
  }
  // an answer built on a column with blanks says how those blanks were read (a blank leaving date is a current employee)
  for (const a of out.analyses) {
    if (a.intent === 'check') continue;
    const f = frames.find(x => x.name === a.table);
    if (!f) continue;
    let ms: ReturnType<typeof blankMeanings>;
    try { ms = blankMeanings(f); } catch { continue; }
    const usedCols = new Set(a.used.map(u => u.column));
    const notes = ms.filter(m => usedCols.has(m.column) && m.kind !== 'missing' && m.blanks >= Math.max(2, f.n * 0.01)).slice(0, 2).map(blankNote);
    for (const n of notes) if (!a.assumptions.includes(n)) a.assumptions.push(n);
  }
  return out.analyses.length || out.lacking.length ? out : null;
}
