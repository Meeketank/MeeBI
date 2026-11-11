// Plain-English finance commands, read fully offline:
//
//   set B10 to 5 million by changing B2                     Goal Seek
//   maximise B20 by changing B2:B5 subject to B9 <= 100     Solver
//   data table for B20 with B5 from 8% to 12% step 1%       sensitivity table
//   create scenario Bull with B3 = 12% and B4 = 25%         Scenario Manager
//   show in lakhs / show negatives in brackets              number display
//   add a total line to B20:F20                             statement lines
//   trace precedents of B10                                 audit arrows
//   turn on iterative calculation with 200 iterations       circular models
//   set the fiscal year to start in April                   fiscal calendar
//   make a loan schedule for 50 lakh at 8.5% for 20 years   templates
//
// Each sentence becomes a line of ordinary macro code calling wb.finance.

import type { EnglishProgram, EnglishStep } from './english';
import type { ScaleUnit } from '../engine/finance/formats';

const J = JSON.stringify;
const CELL = String.raw`(?:(?:'[^']+'|[A-Za-z_][\w.]*)!)?\$?[A-Za-z]{1,3}\$?\d+`;
const RANGE = String.raw`${CELL}(?::\$?[A-Za-z]{1,3}\$?\d+)?`;
const RANGES = String.raw`${RANGE}(?:\s*(?:,|and)\s*${RANGE})*`;
const NUM = String.raw`[-+]?(?:₹|\$|€|£|rs\.?\s*)?[\d,]*\.?\d+\s*(?:%|percent|k\b|thousand|m\b|mn\b|million|b\b|bn\b|billion|l\b|lac|lacs|lakh|lakhs|cr\b|crore|crores)?`;

const MONTHS = ['january', 'february', 'march', 'april', 'may', 'june', 'july', 'august', 'september', 'october', 'november', 'december'];

/** "5 million" → 5000000, "8.5%" → 0.085, "50 lakh" → 5000000. */
export function parseAmount(text: string): number | null {
  const t = text.trim().toLowerCase().replace(/^(?:₹|\$|€|£|rs\.?\s*)/, '').replace(/,/g, '');
  const m = /^([-+]?\d*\.?\d+)\s*(%|percent|k|thousand|m|mn|million|b|bn|billion|l|lac|lacs|lakh|lakhs|cr|crore|crores)?$/.exec(t);
  if (!m) return null;
  const n = parseFloat(m[1]);
  const u = m[2] ?? '';
  const mult = u === '%' || u === 'percent' ? 0.01 : u === 'k' || u === 'thousand' ? 1e3 : ['m', 'mn', 'million'].includes(u) ? 1e6 : ['b', 'bn', 'billion'].includes(u) ? 1e9 : ['l', 'lac', 'lacs', 'lakh', 'lakhs'].includes(u) ? 1e5 : ['cr', 'crore', 'crores'].includes(u) ? 1e7 : 1;
  return parseFloat((n * mult).toPrecision(15));
}

const up = (ref: string) => ref.replace(/(\$?[A-Za-z]{1,3}\$?\d+)/g, x => x.toUpperCase());
const norm = (s: string) => s.replace(/\s+/g, ' ').replace(/[“”]/g, '"').replace(/[‘’]/g, "'").trim().replace(/[.!?]+$/, '');

type Hit = EnglishStep | null;

const goalSeek = (t: string): Hit => {
  let m = new RegExp(String.raw`^(?:please\s+)?(?:use\s+)?(?:goal\s*seek(?:\s+to)?|set|make|get|bring)\s+(?:cell\s+)?(${CELL})\s+(?:to|=|equal(?:s)?(?:\s+to)?|reach|hit|become)\s+(${NUM})\s+(?:by\s+)?(?:changing|adjusting|varying|moving|using|tweaking)\s+(?:cell\s+)?(${CELL})$`, 'i').exec(t);
  if (!m) {
    const w = new RegExp(String.raw`^what\s+(?:value\s+(?:of|in)\s+)?(?:cell\s+)?(${CELL})\s+(?:makes|gives|gets|brings)\s+(?:cell\s+)?(${CELL})\s+(?:equal\s+(?:to\s+)?|=\s*|reach\s+|to\s+|hit\s+)?(${NUM})$`, 'i').exec(t);
    if (w) m = [w[0], w[2], w[3], w[1]] as unknown as RegExpExecArray;
  }
  if (!m) return null;
  const target = parseAmount(m[2]);
  if (target === null) return null;
  return { say: `Goal Seek: find the value of ${up(m[3])} that makes ${up(m[1])} equal ${m[2].trim()}`, code: `wb.finance.goalSeek(${J(up(m[1]))}, ${target}, ${J(up(m[3]))});` };
};

const OPS: [RegExp, string][] = [
  [/^(?:<=|≤|=<|is\s+at\s+most|at\s+most|no\s+more\s+than|is\s+no\s+more\s+than|is\s+less\s+than\s+or\s+equal\s+to|less\s+than\s+or\s+equal\s+to|up\s+to|is\s+under|under|below|<|less\s+than|is\s+less\s+than)\s*/i, '<='],
  [/^(?:>=|≥|=>|is\s+at\s+least|at\s+least|no\s+less\s+than|is\s+more\s+than\s+or\s+equal\s+to|more\s+than\s+or\s+equal\s+to|greater\s+than\s+or\s+equal\s+to|over|above|>|more\s+than|greater\s+than|is\s+more\s+than)\s*/i, '>='],
  [/^(?:==|=|equals?|is\s+equal\s+to|is|must\s+be|should\s+be)\s*/i, '='],
];

function constraint(text: string): { lhs: string; op: string; rhs?: string } | null {
  const t = text.trim().replace(/^(?:that\s+|the\s+)/i, '');
  const lhsM = new RegExp(String.raw`^(${RANGE})\s*`, 'i').exec(t);
  if (!lhsM) return null;
  const lhs = up(lhsM[1]);
  const rest = t.slice(lhsM[0].length).trim();
  if (/^(?:are|is|as|must\s+be|should\s+be)?\s*(?:whole\s+numbers?|integers?|int|integer\s+values?)$/i.test(rest)) return { lhs, op: 'int' };
  if (/^(?:are|is|as|must\s+be|should\s+be)?\s*(?:binary|0\s+or\s+1|yes\s*\/\s*no|zero\s+or\s+one)$/i.test(rest)) return { lhs, op: 'bin' };
  if (/^(?:are|is|must\s+be|should\s+be)?\s*(?:non-?negative|positive|not\s+negative)$/i.test(rest)) return { lhs, op: '>=', rhs: '0' };
  for (const [re, op] of OPS) {
    const m = re.exec(rest);
    if (!m) continue;
    const r = rest.slice(m[0].length).trim();
    if (new RegExp(String.raw`^${CELL}$`, 'i').test(r)) return { lhs, op, rhs: up(r) };
    const n = parseAmount(r);
    if (n !== null) return { lhs, op, rhs: String(n) };
  }
  return null;
}

const solver = (t: string): Hit => {
  const m = new RegExp(String.raw`^(?:please\s+)?(?:use\s+solver\s+to\s+|solve\s+(?:to\s+)?)?(maxim[iy][sz]e|minim[iy][sz]e|max|min|make\s+(?:cell\s+)?${CELL}\s+as\s+(?:large|big|high|small|low)\s+as\s+possible)\s*(?:the\s+)?(?:value\s+(?:of|in)\s+)?(?:[a-z ]*?\s(?:in|at)\s+)?(?:cell\s+)?(${CELL})?\s*(?:by\s+)?(?:changing|adjusting|varying|choosing)\s+(?:cells?\s+)?(${RANGES})(?:\s*(?:,|;)?\s*(?:subject\s+to|with|where|such\s+that|given|keeping|while)\s+(.+))?$`, 'i').exec(t);
  if (!m) return null;
  const phrase = m[1].toLowerCase();
  const goal = /^max|large|big|high/.test(phrase) || /as\s+(?:large|big|high)/.test(phrase) ? 'max' : 'min';
  const obj = m[2] ?? new RegExp(`(${CELL})`, 'i').exec(m[1])?.[1];
  if (!obj) return null;
  const vars = up(m[3]).replace(/\s*and\s*/gi, ', ');
  const cons: { lhs: string; op: string; rhs?: string }[] = [];
  if (m[4]) {
    for (const part of m[4].split(/\s*(?:,|;|\band\b)\s*/i).filter(Boolean)) {
      const k = constraint(part);
      if (!k) return { say: `I could not read the constraint "${part}". Write it like B9 <= 100, B2:B5 >= 0 or B2:B5 whole numbers.`, code: '' };
      cons.push(k);
    }
  }
  const spec = { objective: up(obj), goal, vars, constraints: cons, nonNegative: true, method: 'auto' };
  const say = `Solver: ${goal === 'max' ? 'maximise' : 'minimise'} ${up(obj)} by changing ${vars}${cons.length ? ` subject to ${cons.map(k => (k.op === 'int' ? `${k.lhs} whole numbers` : k.op === 'bin' ? `${k.lhs} binary` : `${k.lhs} ${k.op} ${k.rhs}`)).join(', ')}` : ''}, and keep the answer`;
  return { say, code: `wb.finance.solve(${J(spec)});` };
};

const dataTable = (t: string): Hit => {
  const m = new RegExp(String.raw`^(?:make\s+|create\s+|build\s+|add\s+)?(?:a\s+)?(?:(?:one|two|1|2)[\s-]*(?:way|variable|input)\s+)?(?:data\s+table|sensitivity(?:\s+table|\s+analysis)?|what[\s-]if\s+table)\s+(?:for|of|on|showing)\s+(?:cell\s+)?(${RANGES})\s+(?:with|by|against|to|over|varying|when|as)\s+(.+)$`, 'i').exec(t);
  if (!m) return null;
  const outputs = up(m[1]).split(/\s*(?:,|and)\s*/i).filter(Boolean);
  const parts = m[2].split(/\s+and\s+(?=(?:cell\s+)?(?:'[^']+'!|[A-Za-z_][\w.]*!)?\$?[A-Za-z]{1,3}\$?\d+\b)/i);
  const ins: { cell: string; values: number[]; dir?: 'across' | 'down' }[] = [];
  for (const p of parts.slice(0, 2)) {
    const x = new RegExp(String.raw`^(?:cell\s+)?(${CELL})\s*(?:from|=|:|in|between|over|at|values?|taking|going)?\s*(.+?)(?:\s+(across|down|in\s+rows|in\s+columns))?$`, 'i').exec(p.trim().replace(/[()]/g, ' ').replace(/\s+/g, ' '));
    if (!x) return null;
    const list = x[2].replace(/\bbetween\b/i, '').replace(/(\d)\s+and\s+(\d)/i, '$1 to $2').trim();
    const values = seriesOf(list);
    if (!values) return null;
    ins.push({ cell: up(x[1]), values, dir: x[3] ? (/across|columns/i.test(x[3]) ? 'across' : 'down') : undefined });
  }
  if (!ins.length) return null;
  let colIn = ins.find(i => i.dir === 'down') ?? ins.find(i => i.dir !== 'across');
  let rowIn = ins.find(i => i !== colIn);
  if (ins.length === 1 && ins[0].dir === 'across') { rowIn = ins[0]; colIn = undefined; }
  const spec = { outputs, rowInput: rowIn?.cell, rowValues: rowIn?.values, colInput: colIn?.cell, colValues: colIn?.values };
  return { say: `Make a data table on a new sheet for ${outputs.join(', ')}${colIn ? ` with ${colIn.cell} going down (${colIn.values.length} values)` : ''}${rowIn ? `${colIn ? ' and' : ' with'} ${rowIn.cell} going across (${rowIn.values.length} values)` : ''}`, code: `wb.finance.dataTable(${J(spec)});` };
};

/** "8% to 12% step 1%", "8%, 9%, 10%", "1 lakh to 5 lakh". */
export function seriesOf(text: string): number[] | null {
  const t = text.trim().toLowerCase();
  const r = new RegExp(String.raw`^(${NUM})\s+(?:to|through|-|till|until)\s+(${NUM})(?:\s+(?:step|steps\s+of|by|every|in\s+steps\s+of|increments?\s+of)\s+(${NUM}))?$`, 'i').exec(t);
  if (r) {
    const a = parseAmount(r[1]), b = parseAmount(r[2]);
    let step = r[3] ? parseAmount(r[3]) : null;
    // "8% to 12% step 1": the step takes the unit of the ends
    if (r[3] && step !== null && /%/.test(r[1]) && !/%/.test(r[3])) step = step / 100;
    if (a === null || b === null) return null;
    if (!step) step = (b - a) / 4;
    step = Math.abs(step) * (b >= a ? 1 : -1);
    const out: number[] = [];
    for (let i = 0, v = a; i < 200 && (step > 0 ? v <= b + Math.abs(step) * 1e-9 : v >= b - Math.abs(step) * 1e-9); v = a + step * ++i) out.push(parseFloat(v.toPrecision(12)));
    return out.length ? out : null;
  }
  const items = t.split(/\s*(?:,|;|\bor\b|\band\b)\s*/).filter(Boolean);
  const vals = items.map(parseAmount);
  return vals.length && vals.every(v => v !== null) ? (vals as number[]) : null;
}

const scenario = (t: string): Hit => {
  // create / save
  let m = /^(?:create|add|save|make|define|new)\s+(?:a\s+)?(?:new\s+)?scenario\s+(?:called\s+|named\s+)?["']?([\w][\w \-]*?)["']?\s*(?:with|:|where|for|using|setting|having)\s+(.+)$/i.exec(t);
  if (m) {
    const name = m[1].trim(), body = m[2].trim();
    const assigns = [...body.matchAll(new RegExp(String.raw`(${CELL})\s*(?:=|to|at|as|is)\s*(${NUM})`, 'gi'))];
    if (assigns.length) {
      const cells = assigns.map(a => up(a[1]));
      const vals = assigns.map(a => parseAmount(a[2]));
      if (vals.some(v => v === null)) return null;
      return { say: `Save the scenario "${name}" with ${cells.map((c, i) => `${c} = ${assigns[i][2].trim()}`).join(', ')}`, code: `wb.finance.addScenario(${J(name)}, ${J(cells.join(', '))}, ${J(vals)});` };
    }
    const rg = new RegExp(String.raw`^(?:the\s+)?(?:current\s+values\s+(?:of|in)\s+)?(?:cells?\s+)?(${RANGES})(?:\s+as\s+they\s+are(?:\s+now)?|\s+now)?$`, 'i').exec(body);
    if (rg) return { say: `Save the scenario "${name}" with the values in ${up(rg[1])} now`, code: `wb.finance.addScenario(${J(name)}, ${J(up(rg[1]))});` };
    return null;
  }
  m = /^(?:show|apply|switch\s+to|use|load|run|go\s+to|change\s+to|pick|select)\s+(?:the\s+)?(?:scenario\s+)?["']?([\w][\w \-]*?)["']?\s*(?:scenario|case)?$/i.exec(t);
  if (m && /scenario|case/i.test(t)) {
    const name = m[1].replace(/\s+(?:scenario|case)$/i, '').trim();
    if (!name || /^(scenario|summary)$/i.test(name)) return null;
    return { say: `Show the ${name} scenario`, code: `wb.finance.showScenario(${J(name)});` };
  }
  m = new RegExp(String.raw`^(?:make\s+|create\s+|show\s+|build\s+)?(?:a\s+)?(?:scenario\s+summary|compare\s+(?:the\s+)?scenarios)\s*(?:for|of|on|showing|using)?\s*(?:cells?\s+)?(${RANGES})$`, 'i').exec(t);
  if (m) return { say: `Make a scenario summary sheet comparing ${up(m[1])}`, code: `wb.finance.scenarioSummary(${J(up(m[1]))});` };
  return null;
};

const UNIT_WORDS: [RegExp, ScaleUnit][] = [
  [/\b(?:crores?|cr)\b/i, 'Cr'], [/\b(?:lakhs?|lacs?|lac)\b/i, 'L'], [/\b(?:billions?|bn)\b/i, 'B'], [/\b(?:millions?|mn)\b/i, 'M'], [/\b(?:thousands?|'?000s)\b/i, 'K'], [/\b(?:units|actual(?:s)?|full\s+numbers|exact\s+numbers|normal|absolute)\b/i, 'units'],
];
const rangeIn = (t: string) => new RegExp(String.raw`(?<![\w$])(${RANGE})(?![\w])`, 'i').exec(t)?.[1];

const display = (t: string): Hit => {
  if (/^(?:show|display|view|present|express|convert|format|put|change|switch|make)\b.*\b(?:in|to|as|into)\s+(?:₹\s*|rs\.?\s*|\$\s*|inr\s+|usd\s+)?(?:crores?|cr|lakhs?|lacs?|billions?|bn|millions?|mn|thousands?|'?000s|units|actuals?|full\s+numbers|exact\s+numbers|absolute)\b/i.test(t) && !/negative|zero/i.test(t)) {
    const unit = UNIT_WORDS.find(([re]) => re.test(t.replace(/^.*\b(?:in|to|as|into)\s+/i, '')))?.[1] ?? UNIT_WORDS.find(([re]) => re.test(t))![1];
    const rg = rangeIn(t.replace(/\b(?:in|to|as|into)\s+(?:₹\s*|rs\.?\s*|\$\s*|inr\s+|usd\s+)?(?:crores?|cr|lakhs?|lacs?|billions?|bn|millions?|mn|thousands?|units|actuals?)\b/i, ''));
    const label = { units: 'units', K: 'thousands', M: 'millions', B: 'billions', L: 'lakhs', Cr: 'crores' }[unit];
    return { say: `Show ${rg ? up(rg) : 'the numbers'} in ${label} (the values stay the same)`, code: `wb.finance.scale(${J(unit)}${rg ? `, ${J(up(rg))}` : ''});` };
  }
  const neg = /\bnegatives?\b|\bnegative\s+(?:numbers|values|amounts|figures)\b|\blosses\b/i.test(t);
  const zero = /\bzeros?(?:es)?\b.*\b(?:dash|hyphen|-)/i.test(t);
  // "highlight the rows where profit went negative" picks rows; it is not how negatives are written
  const rowsPicked = /\b(?:rows?|records?|entries|lines)\s+(?:where|with|whose|that|which|having)\b|\bwhere(?:ever)?\b/i.test(t);
  if (((neg && /(bracket|parenthes|\(|red|minus)/i.test(t)) || zero) && !rowsPicked) {
    const red = /\bred\b/i.test(t), paren = /bracket|parenthes|\(/i.test(t);
    const style = paren ? (red ? 'redParens' : 'parens') : red ? 'redMinus' : neg ? 'minus' : 'parens';
    const rg = rangeIn(t);
    return { say: `Show ${neg ? `negatives ${paren ? 'in brackets' : 'with a minus sign'}${red ? ' in red' : ''}` : 'numbers with zero'}${zero ? (neg ? ' and zero as a dash' : ' as a dash') : ''}${rg ? ` in ${up(rg)}` : ''}`, code: `wb.finance.negatives(${J(style)}, ${zero}${rg ? `, ${J(up(rg))}` : ''});` };
  }
  if (/^(?:apply|use|show|format|make)\b.*\baccounting\s+(?:format|style|numbers)\b/i.test(t) || /^accounting\s+format\b/i.test(t)) {
    const rg = rangeIn(t);
    return { say: `Use the accounting format${rg ? ` in ${up(rg)}` : ''}`, code: `wb.finance.accounting(${rg ? J(up(rg)) : ''});` };
  }
  return null;
};

const lines = (t: string): Hit => {
  if (!/\b(?:line|border|underline|rule)s?\b/i.test(t) || !/\b(?:total|double|single|top|accounting)\b/i.test(t)) return null;
  if (!/^(?:add|put|draw|give|apply|make|use|insert|show|place|set|underline|double|single|total)\b/i.test(t)) return null;
  const rg = new RegExp(String.raw`(${RANGE})`, 'i').exec(t)?.[1];
  const row = /\brow\s+(\d+)\b/i.exec(t)?.[1];
  const target = rg ? up(rg) : row ? `${row}:${row}` : undefined;
  const kind = /\btotal\b|top\s+and\s+double|single\s+(?:line\s+)?(?:above|on\s+top)\s+and\s+double/i.test(t) ? 'total' : /\bdouble\b/i.test(t) ? 'double' : /\b(?:single\s+)?(?:top|above|over)\b|\bsingle\b/i.test(t) ? 'top' : null;
  if (!kind) return null;
  const say = kind === 'total' ? 'a total line (single line above, double line below)' : kind === 'double' ? 'a double line underneath' : 'a single line on top';
  return { say: `Add ${say}${target ? ` to ${target}` : ''}`, code: `wb.finance.line(${J(kind)}${target ? `, ${J(target)}` : ''});` };
};

const audit = (t: string): Hit => {
  if (/^(?:remove|clear|hide|delete)\s+(?:all\s+)?(?:the\s+)?(?:tracer\s+|trace\s+|audit\s+)?arrows$/i.test(t)) return { say: 'Remove the tracer arrows', code: 'wb.finance.clearArrows();' };
  const m = new RegExp(String.raw`^(?:trace|show|draw|find)\s+(?:the\s+)?(?:arrows?\s+(?:for|to|from)\s+)?(precedents?|dependents?|inputs?|what\s+feeds|what\s+uses|where\s+.*?\s+is\s+used|what\s+.*?\s+depends\s+on|cells\s+that\s+feed|formulas\s+that\s+use)\s*(?:of|for|into|to)?\s*(?:cell\s+)?(${CELL})?(?:\s+.*)?$`, 'i').exec(t);
  if (!m) return null;
  const pre = /precedent|input|feeds|depends/i.test(m[1]);
  return { say: `Trace ${pre ? 'precedents' : 'dependents'}${m[2] ? ` of ${up(m[2])}` : ' of the active cell'}`, code: `wb.finance.trace(${J(pre ? 'pre' : 'dep')}${m[2] ? `, ${J(up(m[2]))}` : ''});` };
};

const iterative = (t: string): Hit => {
  if (!/\biterat(?:ive|ion|ions|e)\b|\bcircular\b/i.test(t)) return null;
  const off = /\b(?:off|disable|stop|no\s+longer|turn\s+off|switch\s+off)\b/i.test(t);
  if (!off && !/\b(?:on|enable|allow|turn\s+on|switch\s+on|use|start|let|permit|set|resolve|solve|fix|handle)\b/i.test(t)) return null;
  const max = /(\d+)\s*(?:iterations?|times|passes|rounds)|(?:max(?:imum)?\s+iterations?|iterations?)\s*(?:of|to|=|:)?\s*(\d+)/i.exec(t);
  const chg = /(?:max(?:imum)?\s+change|change|tolerance|precision)\s*(?:of|to|=|:)?\s*([\d.]+(?:e-?\d+)?)/i.exec(t);
  const n = max ? +(max[1] ?? max[2]) : 100, c = chg ? +chg[1] : 0.001;
  return off ? { say: 'Turn off iterative calculation', code: 'wb.finance.iterative(false);' } : { say: `Turn on iterative calculation (up to ${n} iterations, max change ${c})`, code: `wb.finance.iterative(true, ${n}, ${c});` };
};

const fiscal = (t: string): Hit => {
  if (!/\b(?:fiscal|financial|accounting|tax)\s+year\b|\bfy\b/i.test(t)) return null;
  if (!/\b(?:set|use|change|make|switch|start|starts|starting|begin|begins|our|my|the|is|to|from)\b/i.test(t)) return null;
  // the first month named is the start ("April to March"), unless it is where the year ends
  let month = 0, at = Infinity;
  MONTHS.forEach((mo, i) => { const m = new RegExp(`\\b(?:${mo}|${mo.slice(0, 3)})\\b`, 'i').exec(t); if (m && m.index < at) { at = m.index; month = i + 1; } });
  if (month && /\b(?:ends?|ending|closes?|closing)\s+(?:in|on|with|at)?\s*(?:the\s+end\s+of\s+)?$/i.test(t.slice(0, at))) month = (month % 12) + 1;
  if (!month) month = /india|indian|uk\b|british|united\s+kingdom|japan/i.test(t) ? 4 : /australia|aussie|new\s+zealand|pakistan|egypt/i.test(t) ? 7 : /us\s+federal|federal|government|us\s+govt/i.test(t) ? 10 : /calendar/i.test(t) ? 1 : 0;
  if (!month) return null;
  const end = MONTHS[(month + 10) % 12];
  const cap = (s: string) => s[0].toUpperCase() + s.slice(1);
  return { say: month === 1 ? 'Use the calendar year as the fiscal year' : `Set the fiscal year to run ${cap(MONTHS[month - 1])} to ${cap(end)}`, code: `wb.finance.fiscalYear(${month});` };
};

const template = (t: string): Hit => {
  if (!/^(?:please\s+)?(?:make|create|build|add|insert|generate|give\s+me|set\s+up|i\s+(?:want|need)|new|prepare|draft|model)\b/i.test(t) && !/^(?:a\s+|an\s+)?(?:loan|emi|dcf|3[\s-]*statement|three[\s-]*statement|depreciation|cap\s*table|mortgage|ratio\s+analysis|financial\s+ratios|break[\s-]*even|cvp|budget\s+(?:vs\.?|versus|against|v)\s+actual|gst\s+(?:summary|register|invoice)|(?:receivables?|debtors?)\s+ag(?:e)?ing|ag(?:e)?ing\s+(?:report|schedule|analysis)|capital\s+budgeting|investment\s+appraisal|13[\s-]*week|cash\s*flow\s+forecast|bank\s+rec|payables?\s+ag|creditors?\s+ag|lease|month[\s-]*end|headcount|attrition|payroll|salary\s+register|sales\s+pipeline|pipeline|commission|marketing|campaign|saas|mrr|inventory|reorder|eoq|vendor|supplier\s+score|project\s+tracker|earned\s+value)/i.test(t)) return null;
  const amt = (re: RegExp) => { const m = re.exec(t); return m ? parseAmount(m[1]) : null; };
  if (/\b(?:loan|emi|mortgage|amorti[sz]ation|repayment\s+schedule|home\s+loan|car\s+loan)\b/i.test(t)) {
    const amount = amt(new RegExp(String.raw`\b(?:for|of|amount|borrow(?:ing)?|principal)\s+(${NUM})(?!\s*(?:years?|yrs?|months?|%))`, 'i')) ?? amt(new RegExp(String.raw`(${NUM})\s+(?:loan|mortgage)`, 'i'));
    const rate = amt(/(\d+(?:\.\d+)?\s*%)/);
    const yrs = /(\d+(?:\.\d+)?)\s*(?:years?|yrs?|yr)\b/i.exec(t), mos = /(\d+)\s*months?\b/i.exec(t);
    const years = yrs ? +yrs[1] : mos ? +mos[1] / 12 : null;
    const perYear = /\bquarterly\b/i.test(t) ? 4 : /\b(?:yearly|annual(?:ly)?)\s+(?:payments?|instal)/i.test(t) ? 1 : /\bhalf[\s-]*yearly|semi[\s-]*annual/i.test(t) ? 2 : /\bweekly\b/i.test(t) ? 52 : /\bfortnightly|bi[\s-]*weekly\b/i.test(t) ? 26 : 12;
    const o: Record<string, number> = {};
    if (amount !== null) o.amount = amount; if (rate !== null) o.rate = rate; if (years !== null) o.years = years; if (perYear !== 12) o.perYear = perYear;
    return { say: `Make a loan amortization schedule${amount !== null ? ` for ${amount.toLocaleString('en-IN')}` : ''}${rate !== null ? ` at ${+(rate * 100).toFixed(4)}%` : ''}${years !== null ? ` over ${+years.toFixed(2)} years` : ''} on a new sheet`, code: `wb.finance.template("loan", ${J(o)});` };
  }
  if (/\bdcf\b|discounted\s+cash\s*flow|valuation\s+model|value\s+(?:the|a)\s+(?:company|business)/i.test(t)) {
    const o: Record<string, number> = {};
    const rev = amt(new RegExp(String.raw`\brevenue\s+(?:of\s+)?(${NUM})`, 'i')); if (rev !== null) o.revenue = rev;
    const g = amt(/(\d+(?:\.\d+)?\s*%)\s+(?:revenue\s+)?growth|growth\s+(?:of\s+|rate\s+(?:of\s+)?)?(\d+(?:\.\d+)?\s*%)/i); if (g !== null) o.growth = g;
    const w = amt(/wacc\s+(?:of\s+)?(\d+(?:\.\d+)?\s*%)/i); if (w !== null) o.wacc = w;
    const tg = amt(/terminal\s+growth\s+(?:of\s+)?(\d+(?:\.\d+)?\s*%)/i); if (tg !== null) o.terminalGrowth = tg;
    return { say: 'Make a DCF valuation model on a new sheet', code: `wb.finance.template("dcf", ${J(o)});` };
  }
  // the analysis tools; a cell reference or a column means a formula, not a new sheet
  const sheetish = !new RegExp(String.raw`\b${CELL}\b`).test(t) && !/\bcolumns?\b|\bformula\b/i.test(t);
  if (sheetish && /\bratio\s+analysis\b|\b(?:financial|key|accounting)\s+ratios\b|\bratios?\s+(?:sheet|template|calculator|report)\b/i.test(t)) {
    return { say: 'Make a financial ratio analysis (liquidity, profitability, leverage and efficiency) on a new sheet', code: `wb.finance.template("ratioAnalysis", {});` };
  }
  if (/\b(?:3|three)[\s-]*statement|integrated\s+(?:financial\s+)?model|financial\s+statements?\s+model|financial\s+model|p\s*&\s*l.*balance\s+sheet.*cash\s*flow/i.test(t)) {
    const o: Record<string, number> = {};
    const rev = amt(new RegExp(String.raw`\brevenue\s+(?:of\s+)?(${NUM})`, 'i')); if (rev !== null) o.revenue = rev;
    return { say: 'Make a 3-statement model (income statement, balance sheet, cash flow) on a new sheet', code: `wb.finance.template("threeStatement", ${J(o)});` };
  }
  if (/\bdepreciation\b|\bmacrs\b|fixed\s+asset/i.test(t)) {
    const o: Record<string, number> = {};
    const cost = amt(new RegExp(String.raw`\b(?:for|of|cost(?:ing)?|worth|asset\s+of)\s+(${NUM})(?!\s*(?:years?|yrs?))`, 'i')); if (cost !== null) o.cost = cost;
    const sal = amt(new RegExp(String.raw`\b(?:salvage|scrap|residual)\s+(?:value\s+)?(?:of\s+)?(${NUM})`, 'i')); if (sal !== null) o.salvage = sal;
    const life = /(\d+)\s*(?:years?|yrs?)\b/i.exec(t); if (life) o.life = +life[1];
    const cls = /macrs\s+(?:class\s+)?(3|5|7|10|15|20)\b|(3|5|7|10|15|20)[\s-]*year\s+(?:macrs|class|property)/i.exec(t); if (cls) o.macrsClass = +(cls[1] ?? cls[2]);
    return { say: 'Make a depreciation schedule (straight-line, declining balance, double declining, sum-of-years\' digits and MACRS) on a new sheet', code: `wb.finance.template("depreciation", ${J(o)});` };
  }
  if (/\bcap(?:italization)?\s*table\b|\bwaterfall\b|\bequity\s+(?:split|distribution)\b|\bownership\s+table\b/i.test(t)) {
    const o: Record<string, number> = {};
    const exit = amt(new RegExp(String.raw`\b(?:exit|sale|acquisition)\s+(?:value\s+)?(?:of\s+|at\s+)?(${NUM})`, 'i')); if (exit !== null) o.exit = exit;
    return { say: 'Make a cap table and exit waterfall on a new sheet', code: `wb.finance.template("capTable", ${J(o)});` };
  }
  if (!sheetish) return null;
  if (/\bbreak[\s-]*even\b|\bcvp\b|cost[\s-]*volume[\s-]*profit|\bmargin\s+of\s+safety\b/i.test(t)) {
    const o: Record<string, number> = {};
    const price = amt(new RegExp(String.raw`\b(?:price|selling\s+price)\s+(?:per\s+unit\s+)?(?:of\s+)?(${NUM})`, 'i')); if (price !== null) o.price = price;
    const vc = amt(new RegExp(String.raw`\bvariable\s+cost\s+(?:per\s+unit\s+)?(?:of\s+)?(${NUM})`, 'i')); if (vc !== null) o.variableCost = vc;
    const fc = amt(new RegExp(String.raw`\bfixed\s+costs?\s+(?:of\s+)?(${NUM})`, 'i')); if (fc !== null) o.fixedCosts = fc;
    const tp = amt(new RegExp(String.raw`\btarget\s+profit\s+(?:of\s+)?(${NUM})`, 'i')); if (tp !== null) o.targetProfit = tp;
    return { say: 'Make a break-even and CVP analysis on a new sheet', code: `wb.finance.template("breakEven", ${J(o)});` };
  }
  if (/\bbudget\b.*\b(?:vs\.?|versus|against|v|and)\s+actuals?\b|\bactuals?\s+(?:vs\.?|versus|against)\s+budget\b|\bbudget\s+variance\b|\bvariance\s+(?:analysis|report|sheet|template)\b/i.test(t)) {
    return { say: 'Make a budget vs actual variance sheet on a new sheet', code: `wb.finance.template("budgetVariance", {});` };
  }
  if (/\bgst\b|\bgstr[\s-]*(?:1|3b)\b/i.test(t) && /\b(?:summary|register|invoices?|sheet|template|return|gstr[\s-]*(?:1|3b)|working|workings|calculator)\b/i.test(t)) {
    return { say: 'Make a GST invoice summary (CGST, SGST, IGST and a rate-wise summary) on a new sheet', code: `wb.finance.template("gstSummary", {});` };
  }
  if ((/\bag(?:e)?ing\b|\boverdue\s+(?:invoices|receivables|report)\b/i.test(t)) && !/\b(?:payables?|creditors?|suppliers?|vendors?|bills?|ap)\s+ag(?:e)?ing\b/i.test(t)) {
    return { say: 'Make a receivables ageing (Not due, 0-30, 31-60, 61-90, 90+ days) on a new sheet', code: `wb.finance.template("receivablesAgeing", {});` };
  }
  if (/\bcapital\s+budget(?:ing)?\b|\b(?:investment|project)\s+appraisal\b|\b(?:npv|irr)\b.*\b(?:sheet|template|model|analysis|calculator|project)\b|\bpayback\s+(?:period\s+)?(?:sheet|template|calculator|analysis)\b/i.test(t)) {
    const o: Record<string, number> = {};
    const inv = amt(new RegExp(String.raw`\b(?:investment|invest(?:ing)?|outlay|cost)\s+(?:of\s+)?(${NUM})`, 'i')); if (inv !== null) o.investment = inv;
    const dr = amt(/(?:discount|discounting|hurdle)\s+rate\s+(?:of\s+)?(\d+(?:\.\d+)?\s*%)/i) ?? amt(/(?:\bat|@)\s+(\d+(?:\.\d+)?\s*%)/i); if (dr !== null) o.discountRate = dr;
    return { say: 'Make a capital budgeting sheet (NPV, IRR, MIRR, profitability index and payback) on a new sheet', code: `wb.finance.template("capitalBudgeting", ${J(o)});` };
  }
  // treasury, close and the other departments' toolkits
  // only when a sheet of its own is wanted, not a chart, pivot or filter of data already open
  if (/\b(?:chart|graph|plot|pivot|dashboard|visual|filter|sort|highlight|show\s+me|by\s+(?:month|stage|region|owner|channel))\b/i.test(t)) return null;
  if (!/\b(?:sheet|template|tracker|model|calculator|register|schedule|checklist|forecast|scorecard|planner|plan|planning|report|analysis|reconciliation|rec|brs|toolkit|metrics|ag(?:e)?ing|roi)\b/i.test(t)) return null;
  const kit = (kind: string, say: string, o: Record<string, number> = {}): Hit => ({ say: `Make ${say} on a new sheet`, code: `wb.finance.template("${kind}", ${J(o)});` });
  if (/\b13[\s-]*weeks?\b|\bweekly\s+cash\s*flow|\bcash\s*flow\s+(?:forecast|projection|plan)|\bcash\s+forecast|\bliquidity\s+(?:forecast|plan)/i.test(t)) {
    const o: Record<string, number> = {};
    const op = amt(new RegExp(String.raw`\b(?:opening|starting)\s+(?:cash\s+)?(?:balance\s+)?(?:of\s+)?(${NUM})`, 'i')); if (op !== null) o.opening = op;
    const buf = amt(new RegExp(String.raw`\b(?:minimum|buffer|floor)\s+(?:cash\s+)?(?:of\s+)?(${NUM})`, 'i')); if (buf !== null) o.buffer = buf;
    return kit('cashFlow13', 'a 13-week cash flow forecast', o);
  }
  if (/\bbank\s+rec(?:o|onciliation)?\b|\breconcile\s+(?:the\s+|my\s+)?bank\b|\bbrs\b/i.test(t)) return kit('bankReconciliation', 'a bank reconciliation');
  if (/\b(?:payables?|creditors?|suppliers?|vendors?|bills?)\s+ag(?:e)?ing\b|\bap\s+ag(?:e)?ing\b|\bpayment\s+(?:plan|schedule)\s+for\s+(?:suppliers|bills)/i.test(t)) return kit('payablesAgeing', 'a payables ageing and payment plan');
  if (/\blease\b|\bifrs\s*16\b|\basc\s*842\b|\bright[\s-]*of[\s-]*use\b/i.test(t)) {
    const o: Record<string, number> = {};
    const p = amt(new RegExp(String.raw`\b(?:rent|payment|paying)\s+(?:of\s+)?(${NUM})`, 'i')); if (p !== null) o.payment = p;
    const yrs = /(\d+(?:\.\d+)?)\s*(?:years?|yrs?)\b/i.exec(t), mos = /(\d+)\s*months?\b/i.exec(t);
    if (mos) o.termMonths = +mos[1]; else if (yrs) o.termMonths = Math.round(+yrs[1] * 12);
    const r = amt(/(\d+(?:\.\d+)?\s*%)/); if (r !== null) o.rate = r;
    return kit('leaseSchedule', 'a lease accounting schedule (IFRS 16 / ASC 842)', o);
  }
  if (/\bmonth[\s-]*end\b|\bclose\s+(?:checklist|tracker|calendar)\b|\bclosing\s+checklist\b/i.test(t)) return kit('monthEndClose', 'a month-end close checklist');
  if (/\bheadcount\b|\battrition\b|\bturnover\s+(?:rate|tracker|report)\b|\bemployee\s+turnover\b/i.test(t)) return kit('headcount', 'a headcount and attrition tracker');
  if (/\bpayroll\b|\bsalary\s+(?:register|sheet|slip|statement)s?\b|\bwage\s+(?:register|sheet)\b/i.test(t)) return kit('payroll', 'a payroll register');
  if (/\bcommissions?\b|\bincentive\s+(?:plan|calculator)\b|\baccelerators?\b/i.test(t)) return kit('commission', 'a sales commission calculator');
  if (/\bsaas\b|\bmrr\b|\barr\b|\bnet\s+revenue\s+retention\b|\bnrr\b|\bsubscription\s+metrics\b|\bchurn\s+(?:tracker|metrics|analysis)\b/i.test(t)) return kit('saasMetrics', 'a SaaS metrics sheet (MRR, churn, NRR)');
  if (/\b(?:sales\s+)?pipeline\b|\bsales\s+forecast\b|\bdeal\s+tracker\b|\bcrm\s+(?:sheet|tracker)\b|\bquota\s+(?:tracker|attainment)\b/i.test(t)) {
    const o: Record<string, number> = {};
    const q = amt(new RegExp(String.raw`\bquota\s+(?:of\s+)?(${NUM})`, 'i')); if (q !== null) o.quota = q;
    return kit('salesPipeline', 'a sales pipeline and forecast', o);
  }
  if (/\bmarketing\b.*\b(?:roi|tracker|sheet|budget|analysis|performance)\b|\bcampaign\s+(?:roi|tracker|performance|analysis)\b|\broas\b|\bltv\s*(?:to|:|\/)?\s*cac\b|\bcac\b/i.test(t)) return kit('marketingRoi', 'a marketing campaign ROI sheet');
  if (/\binventory\s+(?:planning|plan|reorder|control|management|tracker)\b|\breorder\s+(?:point|level)s?\b|\beoq\b|\beconomic\s+order\s+quantity\b|\bsafety\s+stock\b|\babc\s+analysis\b/i.test(t)) {
    const o: Record<string, number> = {};
    const sl = amt(/(\d+(?:\.\d+)?\s*%)\s+service/i) ?? amt(/service\s+level\s+(?:of\s+)?(\d+(?:\.\d+)?\s*%)/i); if (sl !== null) o.serviceLevel = sl;
    return kit('inventoryPlanning', 'an inventory planning sheet (EOQ, safety stock and reorder points)', o);
  }
  if (/\b(?:vendor|supplier)\s+(?:scorecard|score|rating|evaluation|assessment|performance)s?\b/i.test(t)) return kit('vendorScorecard', 'a vendor scorecard');
  if (/\bproject\s+(?:tracker|plan|status|budget|cost)\b|\bearned\s+value\b|\bevm\b|\bspi\b.*\bcpi\b/i.test(t)) return kit('projectTracker', 'a project tracker with earned value');
  return null;
};

const READERS = [goalSeek, solver, dataTable, scenario, iterative, fiscal, template, audit, lines, display];

/** The finance reading of a command, or null when it is not a finance command. */
export function translateFinance(input: string): EnglishProgram | null {
  const sentences = input.split(/\n+|(?<=[^\d])\.\s+|;\s*(?=[a-z])|\s+then\s+/i).map(norm).filter(Boolean);
  if (!sentences.length) return null;
  const steps: EnglishStep[] = [];
  for (const s of sentences) {
    const text = s.replace(/^(?:please|pls|kindly|can\s+you|could\s+you|i\s+want\s+to|i'd\s+like\s+to|let's|lets)\s+/i, '').replace(/\s+please$/i, '');
    let hit: Hit = null;
    for (const read of READERS) { hit = read(text); if (hit) break; }
    if (!hit) return null;
    steps.push(hit);
  }
  const problems = steps.filter(st => !st.code).map(st => st.say);
  const code = [
    '// Written in plain English:',
    ...input.trim().split('\n').map(l => `//   ${l}`),
    '',
    ...steps.filter(st => st.code).map((st, i) => `// ${i + 1}. ${st.say}\n${st.code}`),
  ].join('\n');
  return { steps: steps.filter(st => st.code), code, problems };
}
