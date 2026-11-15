// Everyday English for Ask. People type the way they talk: "region wise sales", "which product is in
// loss", "sales last 3 months", "how much did customer 5 spend", "customers who never bought
// Technology", "top product in each region". This file reads those forms in two ways:
//  - rephrase(): rewrites the sentence into the form the rest of Ask already answers well, using the
//    data (its latest date, its main amount, its real values) so nothing is guessed blind;
//  - everydayAnswer(): answers the few shapes nothing else covers (who never did something).

import type { Model } from '../model';
import type { Reply } from './types';
import { mainProfile, dateSpan } from './read';
import { serialToParts } from '../values';
import { keyOf } from '../model';
import { list } from './say';

const fmt = (n: number) => n.toLocaleString('en-US');

const MON3 = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
const WORD_NUM: Record<string, number> = { one: 1, two: 2, three: 3, four: 4, five: 5, six: 6, seven: 7, eight: 8, nine: 9, ten: 10, eleven: 11, twelve: 12, fifteen: 15, twenty: 20, thirty: 30 };
const num = (w: string) => (/^\d+$/.test(w) ? +w : WORD_NUM[w.toLowerCase()] ?? NaN);
const esc = (s: string) => s.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
const iso = (serial: number) => { const p = serialToParts(serial); return `${p.y}-${String(p.m).padStart(2, '0')}-${String(p.d).padStart(2, '0')}`; };

interface Facts { latest?: { y: number; m: number; d: number; serial: number }; amount?: string; rows?: string; names: string[]; values: { col: string; value: string }[]; flags: string[] }

function factsOf(model: Model): Facts {
  const p = mainProfile(model);
  const out: Facts = { names: [], values: [], flags: [] };
  if (!p) return out;
  const d = p.trendDate ?? p.dates[0];
  const span = d ? dateSpan(model, { table: p.table.id, column: d.name }) : null;
  if (span) { const x = serialToParts(span[1]); out.latest = { y: x.y, m: x.m, d: x.d, serial: span[1] }; }
  out.amount = (p.money ?? p.sums[0] ?? p.measures[0])?.name;
  out.rows = p.subject.many;
  for (const t of model.wb.tables) {
    const ds = model.dataset(t.id);
    if (!ds) continue;
    out.names.push(t.name, ...ds.headers);
    ds.headers.forEach((h, i) => {
      if (ds.types[i] !== 'text') return;
      const seen = new Set<string>();
      for (const v of ds.cols[i]) {
        if (typeof v !== 'string' || seen.has(v)) continue;
        seen.add(v);
        if (seen.size > 3000) break;
        // the values a sentence can't find by its words alone: "Customer 5", "New York", "O-1024"
        if (/\s|\d/.test(v.trim()) && v.length <= 60) out.values.push({ col: h, value: v.trim() });
      }
      // a Yes/No column (Overtime, Remote, Married): "people working overtime" means Yes in it
      if (seen.size === 2 && [...seen].every(v => /^(?:yes|no)$/i.test(v.trim()))) out.flags.push(h);
    });
  }
  out.values.sort((a, b) => b.value.length - a.value.length);
  return out;
}

const hasName = (f: Facts, re: RegExp) => f.names.some(n => re.test(n));

/** The sentence rewritten into a form Ask reads well. Quoted text and [references] are left alone. */
/** Common Hindi words typed in English letters, turned into the English Ask reads. */
function hinglish(q: string): string {
  return q
    .replace(/\b([a-z][a-z -]*?)\s+ke\s+(?:hisaab|hisab|anusaar|anusar)\s+se\b/gi, 'by $1')
    .replace(/\b(?:ne\s+)?(?:company|job|naukri|kaam)\s+(?:chh?od|chh?odi|chh?oda|chh?ode|chh?odh?(?:i|a|e)?)(?:\s+(?:di|diya|diye|dia|hai|hain|thi|tha))*\b/gi, ' left ')
    .replace(/\b(?:ne\s+)?(?:chh?od(?:i|a|e)?|chh?odh(?:i|a|e)?)\s+(?:di|diya|diye|dia)\b/gi, ' left ')
    .replace(/\b(?:har|pratyek)\s+([a-z]+)\b/gi, 'each $1')
    .replace(/\bpichh?le\s+(?:saal|varsh|year)\b/gi, 'last year').replace(/\bis\s+saal\b/gi, 'this year')
    .replace(/\bpichh?le\s+(?:mahine|month)\b/gi, 'last month').replace(/\bis\s+mahine\b/gi, 'this month')
    .replace(/\bsaal\b/gi, 'year').replace(/\bmahin[ae]\b/gi, 'month')
    .replace(/\bsabse\s+(?:zyada|jyada|jada|adhik|badh?a|bade|badi|upar)\b/gi, 'highest').replace(/\bsabse\s+(?:kam|chhota|chota|niche)\b/gi, 'lowest')
    .replace(/\b(?:kaun\s*s[aei]|kon\s*s[aei]|konsa|kaunsa|kaunse|konse|kis)\b/gi, 'which')
    // "orders kitne hai" (the noun first, as in Hindi) and "kitne orders hai"
    .replace(/\b([a-z]+)\s+kitn[ei]\b/gi, 'how many $1').replace(/\bkitn[ei]\b/gi, 'how many')
    .replace(/\b([a-z]+)\s+kitna\b/gi, 'how much $1').replace(/\bkitna\b/gi, 'how much')
    .replace(/\b(?:batao|bataiye|bataye|dikhao|dikhaiye|do|dijiye)\s*([?.!\s]*)$/gi, '$1').replace(/^\s*(?:batao|bataiye|dikhao|dikhaiye)\b/gi, ' show')
    .replace(/\b(?:wala|wali|wale)\b/gi, ' ')
    .replace(/\b(?:mein|me|main)\b(?=\s*[?.!]*\s*$)/gi, ' ').replace(/\b(?:mein|me)\b/gi, 'in')
    .replace(/\b(?:kya|hai|hain|he|tha|the|thi)\b(?=\s*[?.!]*\s*$)/gi, ' ').replace(/^\s*kya\b/gi, ' ')
    .replace(/\s+/g, ' ');
}

export function rephrase(asked: string, model: Model): string {
  // a brief or a list on several lines is read as written, line by line, elsewhere
  if (/\n/.test(asked.trim()) || asked.length > 300) return asked;
  const f = factsOf(model);
  let q = ` ${asked.trim()} `;
  const parts: string[] = [];
  q = q.replace(/"[^"]*"|\[[^\]]*\]/g, m => { parts.push(m); return `\u0000${parts.length - 1}\u0000`; });

  // Hinglish, as people type it: "orders kitne hai", "sabse zyada sales kis region me", "region ke hisaab se sales"
  if (/\b(?:kitn[aei]|sabse|batao|bataiye|bataye|dikhao|dikhaiye|kaun\s*s[aei]|kon\s*s[aei]|konsa|kaunsa|kis|hisaab|hisab|wala|wali|wale|mein|me|hai|hain|kya|kitne|chh?odi|chh?oda)\b/i.test(q)
    && /\b(?:kitn[aei]|sabse|batao|bataiye|bataye|dikhao|dikhaiye|kaun\s*s[aei]|kon\s*s[aei]|konsa|kaunsa|kis|hisaab|hisab|hai|hain|chh?odi|chh?oda|chh?odh?i)\b/i.test(q)) q = hinglish(q);
  // "the happiest employees", "most satisfied customers": the satisfaction (or engagement) score, averaged
  const sat = f.names.find(n => /satisf|happi|engagement|morale|\bnps\b|csat|wellbeing|well-being/i.test(n));
  if (sat) q = q.replace(/\b(?:the\s+)?(happiest|most\s+(?:satisfied|happy|engaged|content)|unhappiest|least\s+(?:satisfied|happy|engaged)|most\s+(?:unhappy|dissatisfied))\s+([a-z]+)\b/gi, (_m, w: string) => `${/unhapp|least|dissatisf/i.test(w) ? 'lowest' : 'highest'} average ${sat}`);
  // "people working overtime", "staff on remote": a Yes/No column named after the words
  for (const flag of f.flags) {
    const name = esc(flag.toLowerCase()).replace(/\s+/g, '\\s*');
    q = q.replace(new RegExp(`\\b(?:who\\s+(?:do|does|did|work|works|have|has)\\s+|working\\s+|doing\\s+|on\\s+|with\\s+|having\\s+)(?:an?\\s+)?${name}\\b`, 'gi'), ` where ${flag} is Yes `)
      .replace(new RegExp(`\\b(?:who\\s+(?:do|does|did)\\s+not\\s+(?:work\\s+|do\\s+|have\\s+)?|not\\s+(?:working|doing)\\s+|without\\s+(?:an?\\s+)?|with\\s+no\\s+)${name}\\b`, 'gi'), ` where ${flag} is No `);
  }
  // "attrition rate for people where Overtime is Yes": the people are the rows, not a split by name
  q = q.replace(/\b(?:for|of|among|amongst)\s+(?:the\s+|all\s+)?(?:people|persons|employees|staff|workers|those|ones)\s+(?=where\b)/gi, ' ');
  // short forms people type for well-known measures
  q = q.replace(/\baov\b/gi, 'average order value').replace(/\bprofit\s+(?:ratio|rate)\b/gi, 'profit margin').replace(/\bgp\s*%/gi, 'profit margin');
  // "region wise", "month-wise", "yearwise": by region, by month, by year
  q = q.replace(/\b(day|date|week|month|quarter|year)[- ]?wise\b/gi, 'by $1');
  // "sale" on its own is "sales", "qty" is quantity
  q = q.replace(/\bqty\b/gi, 'quantity').replace(/\bamt\b/gi, 'amount');
  // money lost: "in loss", "making loss", "loss making", "at a loss", "negative profit"
  q = q.replace(/\b(?:is|are|was|were)?\s*(?:in|into|making|made|running\s+(?:at|in)|at)\s+(?:a\s+)?loss(?:es)?\b|\bloss[- ]making\b|\b(?:with|having|has|have)\s+negative\s+(?:profit|margin)\b|\bnegative\s+(?:profit|margin)\b/gi, ' losing money ');
  // "profit in percent", "profit %", "profit percentage": the margin
  q = q.replace(/\bprofit\s*(?:in\s+)?(?:percent(?:age)?|pct|%)/gi, 'profit margin');
  // spend, revenue, turnover: the main amount, when no heading is called that
  if (f.amount) {
    for (const [re, test] of [[/\b(?:spend|spent|spending|spends)\b/gi, /spend/i], [/\bearn(?:ed|ings?)\b/gi, /earn/i]] as const) {
      if (!hasName(f, test)) q = q.replace(re, m => (/^earn/i.test(m) && hasName(f, /profit/i) ? 'profit' : f.amount!));
    }
    // "how much did customer 5 buy": the amount bought
    q = q.replace(/\bhow\s+much\s+(did|does|has|have)\s+(.+?)\s+(?:buy|bought|purchase[ds]?|order(?:ed)?|pay|paid|spend)\b/i, `what is the total ${f.amount} for $2`);
  }
  // "tell me about the data", "describe this file", "what is this data about"
  q = q.replace(/^\s*tell\s+me\s+(?:something\s+)?about\s+(?:the|this|my|our)\s+(?:data(?:set)?|file|sheet|table|workbook|excel)\s*[?.!]*\s*$/i, ' summary of the data ')
    .replace(/^\s*what\s+(?:is|does)\s+(?:this|the|my)\s+(?:data(?:set)?|file|sheet)\s+(?:about|show|say|contain)\b.*$/i, ' summary of the data ');
  // "bought more than 10 times": more than 10 orders
  if (f.rows) q = q.replace(/\b(?:bought|ordered|purchased|shopped|visited|came|ordered\s+from\s+us)\s+(more|less|fewer)\s+than\s+(\d+)\s+times\b/i, (_, m, n) => `with ${m === 'more' ? 'more' : 'fewer'} than ${n} ${f.rows}`);
  // "orders above 500": how many orders have the amount over 500
  if (f.rows && f.amount) {
    const noun = esc(f.rows).replace(/s$/, 's?');
    const re = new RegExp(`^\\s*(show|list|give\\s+me|count|how\\s+many)?\\s*(?:all\\s+|the\\s+)?(${noun}|rows|records|transactions|sales)\\s+(?:above|over|greater\\s+than|more\\s+than|bigger\\s+than|worth\\s+more\\s+than|>)\\s*(\\d[\\d,.]*k?)\\s*$`, 'i');
    q = q.replace(re, (_, verb, _n, v) => (/show|list|give/i.test(verb ?? '') ? ` list ${f.rows} where ${f.amount} is over ${v} ` : ` how many ${f.rows} have ${f.amount} over ${v} `));
  }
  // "top product in each region", "best customer for every category": ranked within each group
  q = q.replace(/\b(?:the\s+)?(?:top|best|highest|biggest|leading|best[- ]selling|number\s+one)\s+(?:selling\s+)?([a-z]+?)s?\s+(?:by\s+([a-z ]+?)\s+)?(?:(?:in|for|of|within|per|across|by)\s+)?(?:each|every|all)\s+([a-z]+?)s?\b/i,
    (_, item, by, group) => `rank ${item}s ${by ? `by ${by} ` : f.amount ? `by ${f.amount} ` : ''}within each ${group}`);
  // "this year vs last year", "this month vs last month": the latest year (month) of the data and the one before
  if (f.latest) {
    const { y, m } = f.latest;
    const pm = m === 1 ? 12 : m - 1, py = m === 1 ? y - 1 : y;
    q = q.replace(/\bthis\s+year\s+(?:vs\.?|versus|compared\s+(?:to|with)|against|and)\s+(?:the\s+)?(?:last|previous|prior)\s+year\b/gi, `compare ${y} vs ${y - 1}`)
      .replace(/\bthis\s+month\s+(?:vs\.?|versus|compared\s+(?:to|with)|against|and)\s+(?:the\s+)?(?:last|previous|prior)\s+month\b/gi, `compare ${MON3[m - 1]} ${y} vs ${MON3[pm - 1]} ${py}`);
    // "last year" said on its own (no comparison): the year before the latest the data reaches
    if (!/\b(vs|versus|compar|growth|grow|change|yoy|than|against|same\s+period)\b/i.test(q)) q = q.replace(/\b(?:in\s+|during\s+|for\s+)?(?:the\s+)?(?:last|previous|prior)\s+year\b/gi, ` in ${y - 1}`);
    if (!/\b(vs|versus|compar|growth|grow|change|yoy|than|against|same\s+period)\b/i.test(q)) {
      // "last quarter", "this quarter", "this year", "this month": named from the latest date the data reaches
      const qn = Math.ceil(m / 3);
      q = q.replace(/\b(?:in\s+|during\s+|for\s+|over\s+)?(?:the\s+)?(?:last|previous|prior)\s+quarter\b/gi, ` in Q${qn === 1 ? 4 : qn - 1} ${qn === 1 ? y - 1 : y} `)
        .replace(/\b(?:in\s+|during\s+|for\s+|over\s+)?(?:this|the\s+current|current)\s+quarter\b/gi, ` in Q${qn} ${y} `)
        .replace(/\b(?:in\s+|during\s+|for\s+|over\s+)?(?:this|the\s+current|current)\s+year\b|\bso\s+far\s+this\s+year\b/gi, ` in ${y} `)
        .replace(/\b(?:in\s+|during\s+|for\s+|over\s+)?(?:this|the\s+current|current)\s+month\b/gi, ` in ${MON3[m - 1]} ${y} `);
    }
    // "last 3 months", "past 6 weeks", "previous 30 days": counted back from the latest date in the data
    q = q.replace(/\b(?:in\s+|during\s+|for\s+|over\s+)?(?:the\s+)?(?:last|past|previous|recent|latest|trailing)\s+(\d+|[a-z]+)\s+(day|week|month|quarter|year)s?\b/gi, (all, n0: string, unit: string) => {
      const n = num(n0);
      if (!Number.isFinite(n) || n < 1) return all;
      const u = unit.toLowerCase();
      if (u === 'day' || u === 'week') { const end = f.latest!.serial; return ` from ${iso(end - (u === 'day' ? n : n * 7) + 1)} to ${iso(end)} `; }
      const months = u === 'month' ? n : u === 'quarter' ? n * 3 : n * 12;
      let sy = y, sm = m - months + 1;
      while (sm < 1) { sm += 12; sy--; }
      return ` from ${MON3[sm - 1]} ${sy} to ${MON3[m - 1]} ${y} `;
    });
    // "why is profit down", "why did sales fall": the latest year against the one before
    if (/\bwhy\b/i.test(q) && /\b(down|fall|fell|drop(ped)?|declin\w*|decreas\w*|low(er)?|less|up|rise|rose|increas\w*|grow|grew|higher|more|bad|poor|good|better|worse)\b/i.test(q)
      && !/\b(19|20)\d{2}\b|\b(jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec)[a-z]*\b|\bq[1-4]\b|\b(month|quarter|week|this|last)\b/i.test(q)) q = q.replace(/[?.!\s]*$/, ` in ${y} `);
  }
  // "2024 orders count", "orders count 2024": how many
  if (f.rows) q = q.replace(new RegExp(`^\\s*(?:((?:19|20)\\d{2})\\s+)?(${esc(f.rows)})\\s+count(?:\\s+(?:in\\s+|for\\s+)?((?:19|20)\\d{2}))?\\s*[?.!]*\\s*$`, 'i'), (_, y1, _r, y2) => ` how many ${f.rows}${y1 || y2 ? ` in ${y1 || y2}` : ''} `);
  // "the fourth quarter of 2024", "2nd quarter 2024": Q4 2024
  q = q.replace(/\b(?:the\s+)?(first|second|third|fourth|1st|2nd|3rd|4th)\s+quarter(?:\s+of)?\s+((?:19|20)\d{2})\b/gi, (_, w: string, y: string) => `Q${{ first: 1, '1st': 1, second: 2, '2nd': 2, third: 3, '3rd': 3, fourth: 4, '4th': 4 }[w.toLowerCase()]} ${y}`);
  // "total customers", "total orders": how many there are, when no number column is called that
  {
    const mp = mainProfile(model);
    const things = mp ? [mp.subject.many, ...mp.entities.map(c => `${c.name.trim()}s`)].filter(Boolean) : [];
    const m0 = /^\s*total\s+([a-z ]+?)\s*[?.!]*\s*$/i.exec(q);
    if (m0 && things.some(t => t.toLowerCase() === m0[1].toLowerCase()) && !f.names.some(n => n.trim().toLowerCase() === m0[1].toLowerCase())) q = ` number of ${m0[1]} `;
  }
  // "compare profit 2023 and 2024": the two years side by side
  q = q.replace(/\bcompare\s+(?:our\s+|the\s+)?(.+?)\s+(?:for\s+|in\s+|of\s+|between\s+)?((?:19|20)\d{2})\s+(?:and|with|to|against)\s+((?:19|20)\d{2})\b/i, '$1 $2 vs $3');
  // "what is the total number of customers": the count asked for
  q = q.replace(/^\s*(?:what(?:'s|\s+is|\s+was|\s+are)|tell\s+me|give\s+me)\s+(?:the\s+)?(?:total\s+|overall\s+)?(?:number|count)\s+of\b/i, ' number of ');
  // "sales exceeded 500", "worth more than 500", "orders whose sales…": a condition on the number
  q = q.replace(/\b(?:that\s+|which\s+)?(?:has|have|had)?\s*exceed(?:s|ed|ing)?\b/gi, ' is above ').replace(/\bwhose\b/gi, 'where')
    .replace(/\b(?:is|are|was|were)\s+(?=is\s+above\b)/gi, '');
  if (f.amount) q = q.replace(/\b(?:(?:that|which)\s+)?(?:is|are|was|were)?\s*(?:worth|valued\s+at)\s+(more|over|above|less|under|below)(?:\s+than)?\s+(?=\d)/gi, (_, w: string) => ` where ${f.amount} is ${/more|over|above/i.test(w) ? 'above' : 'below'} `);
  // "how many laptops were sold", "how many units of Laptop did we sell": the quantity of that value
  const qtyName = f.names.find(n => /^(?:quantity|qty|units?(?:\s+sold)?|pieces|no\.?\s+of\s+units)$/i.test(n.trim()));
  if (qtyName && /\bhow\s+many\b/i.test(q) && /\b(?:sold|sell|bought|buy|ordered|shipped|purchased|moved)\b/i.test(q)) {
    const mp = mainProfile(model), mds = mp && model.dataset(mp.table.id);
    const named = new Set<string>();
    if (mp && mds) for (const c of mp.categories) {
      const k = mds.headers.indexOf(c.name);
      if (k < 0 || c.distinct > 500) continue;
      for (const v of mds.cols[k]) if (typeof v === 'string' && v.trim().length >= 3 && !/\s/.test(v.trim())) named.add(v.trim());
    }
    for (const value of named) {
      const re = new RegExp(`\\bhow\\s+many\\s+(?:units?\\s+of\\s+|pieces\\s+of\\s+)?(?:the\\s+)?${esc(value)}(?:s|es)?\\b.*$`, 'i');
      if (re.test(q)) { const period = /\b(?:in|during|for)\s+(?:(?:19|20)\d{2}|q[1-4]\s+(?:19|20)\d{2})\b/i.exec(q)?.[0] ?? ''; q = q.replace(re, ` total ${qtyName} for ${value} ${period} `); break; }
    }
  }
  // "sales per region and category", "sales for each region and category": split by both
  {
    const mp = mainProfile(model);
    const heads = mp ? [...mp.categories, ...mp.entities].map(c => c.name.trim()).filter(n => /^[\w ]{3,}$/.test(n)) : [];
    if (heads.length > 1 && !/\b(?:vs|versus|compar\w*|between)\b/i.test(q)) {
      const alt = heads.map(h => `${esc(h)}(?:s|es)?|${esc(h.replace(/y$/i, 'ies'))}`).join('|');
      q = q.replace(new RegExp(`\\s(?:(?:split\\s+|broken\\s+down\\s+)?by\\s+both|per|for\\s+each|for\\s+every|each|every|across)?\\s*(?<![a-z])(${alt})\\s+and\\s+(?:by\\s+|per\\s+|each\\s+)?(${alt})(?![a-z])`, 'i'), (all, a: string, b: string, at: number) => {
        const one = (w: string) => heads.find(h => new RegExp(`^(?:${esc(h)}(?:s|es)?|${esc(h.replace(/y$/i, 'ies'))})$`, 'i').test(w));
        const ha = one(a), hb = one(b);
        // already "by A and B", or the same heading twice
        if (!ha || !hb || ha === hb || /\bby\s*$/i.test(q.slice(0, at + 1)) || /^\s*by\b/i.test(all) && !/both/i.test(all)) return all;
        // said outright ("per region and category"), or closing a plain request ("sales region and category"):
        // "which markets and countries contribute most…" asks about each in turn and is read elsewhere
        const led = /^\s*(?:(?:split\s+|broken\s+down\s+)?by\s+both|per|for\s+each|for\s+every|each|every|across)\b/i.test(all);
        if (!led && (/\b(?:which|what|who|how|why)\b/i.test(q) || !/^[\s?.!]*$/.test(q.slice(at + all.length)))) return all;
        return ` by ${ha} and ${hb}`;
      });
    }
  }
  // "customer 5", "new york": a value typed in other capitals is the value
  const lower = q.toLowerCase();
  for (const v of f.values) {
    const at = lower.indexOf(v.value.toLowerCase());
    if (at < 0) continue;
    const re = new RegExp(`(^|[^\\w"])(${esc(v.value)})(?=$|[^\\w"])`, 'i');
    if (re.test(q)) { q = q.replace(re, (_, pre) => `${pre}\u0000${parts.length}\u0000`); parts.push(`"${v.value}"`); }
  }
  // "between jan and march 2024", "from jan to mar 2024": the year said once belongs to both months
  // also "jan to mar 2024", "jan-mar 2024", "January through March of 2024", "the period January to March 2024"
  q = q.replace(/\b(?:(?:for|in|over|during)\s+)?(?:the\s+)?(?:period|months)\s+(?:of\s+|from\s+)?(?=(?:jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec)[a-z]*\.?\s*(?:to|till|until|through|thru|-)\s*(?:jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec))/gi, ' from ')
    .replace(/\b(between\s+|from\s+)?(jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec)([a-z]*)\.?\s*(and|to|till|until|through|thru|-)\s*(jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec)([a-z]*)\.?,?\s+(?:of\s+)?((?:19|20)\d{2})\b/gi,
      (all, lead: string | undefined, a: string, ar: string, j: string, b: string, br: string, y: string) => {
        const month = (h: string, r: string) => /^(?:uary|ruary|ch|il|e|y|ust|t|tember|ober|ember)?$/i.test(r) ? MON3.findIndex(x => x.toLowerCase() === h.toLowerCase()) : -1;
        const ia = month(a, ar), ib = month(b, br);
        // "and" joins a range only after "between"
        if (ia < 0 || ib < 0 || (/^and$/i.test(j) && !/^between/i.test(lead ?? ''))) return all;
        return `from ${MON3[ia]} ${ia > ib ? +y - 1 : y} to ${MON3[ib]} ${y}`;
      });
  q = q.replace(/\b(between|from)\s+(jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec)[a-z]*\.?\s+(and|to|till|until|through|thru|-)\s+(jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec)[a-z]*\.?\s+((?:19|20)\d{2})\b/gi,
    (_, _w, a, _j, b, y) => { const ia = MON3.findIndex(x => x.toLowerCase() === a.toLowerCase()), ib = MON3.findIndex(x => x.toLowerCase() === b.toLowerCase()); return `from ${MON3[ia]} ${ia > ib ? +y - 1 : y} to ${MON3[ib]} ${y}`; });
  q = q.replace(/\bbetween\s+((?:jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec)[a-z]*\.?\s+(?:19|20)\d{2}|(?:19|20)\d{2}|q[1-4]\s+(?:19|20)\d{2})\s+and\s+/gi, 'from $1 to ');
  // "how did sales change from Jan 2024 to Mar 2024", "sales growth from 2023 to 2024": the two periods side by side
  const P = '((?:jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec)[a-z]*\\.?\\s+(?:19|20)\\d{2}|(?:19|20)\\d{2}|q[1-4]\\s+(?:19|20)\\d{2})';
  q = q.replace(new RegExp(`^\\s*(?:how\\s+(?:did|has|have|does|do|much\\s+did)\\s+)?(?:the\\s+)?(.+?)\\s+(?:change[ds]?|grow|grew|growth|move[ds]?|go|went|increase[ds]?|decrease[ds]?|rise|rose|fall|fell|drop(?:ped)?)\\s+from\\s+${P}\\s+(?:to|till|until|through)\\s+${P}\\s*[?.!]*\\s*$`, 'i'), (_, what, a, b) => ` compare ${what} ${a} vs ${b} `);
  // "performing bad", "doing poorly", "weakest": the lowest; "doing well", "performing best": the highest
  q = q.replace(/\b(?:is|are)?\s*(?:performing|doing|going|selling|working)\s+(?:very\s+|really\s+|so\s+)?(?:bad(?:ly)?|poor(?:ly)?|worst|weak(?:ly)?|low|slow(?:ly)?|not\s+(?:good|well))\b|\b(?:under[- ]?perform(?:ing|s|ed)?|lagging)\b/gi, ' worst performing ')
    .replace(/\b(?:is|are)?\s*(?:performing|doing|going|selling|working)\s+(?:very\s+|really\s+|so\s+)?(?:good|well|best|great|strong(?:ly)?|high)\b|\b(?:out[- ]?perform(?:ing|s|ed)?)\b/gi, ' best performing ');
  // "sold maximum quantity", "max profit", "least sales": highest / lowest
  const nums = (mainProfile(model)?.measures ?? []).map(c => esc(c.name.toLowerCase()));
  if (nums.length) q = q.replace(new RegExp(`\\b(?:sold|made|gave|has|have|had|with|got)?\\s*(?:the\\s+)?(maximum|max|minimum|min)\\s+(?=(?:${nums.join('|')})\\b)`, 'gi'), (_, w: string) => (/^(min|least|low)/i.test(w) ? ' has the lowest ' : ' has the highest '));
  // "is sales going up or down", "are we growing": the trend
  q = q.replace(/^\s*(?:is|are|has|have)\s+(?:the\s+|our\s+)?(.+?)\s+(?:going\s+up\s+or\s+down|up\s+or\s+down|increasing\s+or\s+decreasing|growing\s+or\s+(?:falling|shrinking|declining)|growing|increasing|improving|declining|falling|decreasing)\s*[?.!]*\s*$/i, ' $1 trend ');
  // "profit per order" (the row): the average for one
  if (f.rows) q = q.replace(new RegExp(`\\b(?:how\\s+much\\s+|what\\s+is\\s+(?:the\\s+)?)?([a-z]+)\\s+(?:per|each|for\\s+each|for\\s+one|an?)\\s+(?:${esc(f.rows.replace(/s$/, ''))}|row|record|transaction)s?\\b`, 'i'), (all, m: string) => (f.names.some(n => n.toLowerCase() === m.toLowerCase()) ? ` average ${m} ` : all));
  // "show sales for technology", "give me profit of east": the total, not a list of rows
  const measures = (mainProfile(model)?.measures ?? []).map(c => esc(c.name.toLowerCase()));
  if (measures.length) q = q.replace(new RegExp(`^\\s*(?:show|give|tell|display|get)\\s+(?:me\\s+|us\\s+)?(?:the\\s+)?(?:total\\s+)?(${measures.join('|')})\\s+(for|of|in)\\s+`, 'i'), (_, m, p) => ` what is the total ${m} ${p} `);
  // "show sales for technology only": the trailing "only" asks for no list
  q = q.replace(/\s+only\s*([?.!]?)\s*$/i, ' $1');
  return q.replace(/\u0000(\d+)\u0000/g, (_, i) => parts[+i]).replace(/\s+/g, ' ').trim();
}

// ── who never did something ─────────────────────────────────────────────

const NEVER = /^\s*(?:which|what|list|show(?:\s+me)?|give\s+me|find|who\s+are\s+(?:the\s+)?)?\s*(?:all\s+|the\s+)?([a-z][a-z ]*?)s?\s+(?:who|that|which)?\s*(?:have\s+|has\s+|had\s+)?(?:never|not|did\s*n[o']?t|do\s*n[o']?t|does\s*n[o']?t|have\s*n[o']?t|has\s*n[o']?t|haven'?t|hasn'?t|didn'?t|don'?t)\s+(?:ever\s+|yet\s+)?(?:bought|buy|ordered|order|purchased|purchase|used|use|got|get|sold|sell|taken|take|had|have|placed\s+an?\s+order\s+(?:for|of|in))\s+(?:any(?:thing)?\s+(?:from\s+|in\s+|of\s+)?|an?\s+|the\s+)?(.+?)\s*[?.!]*\s*$/i;
const WITHOUT = /^\s*(?:which|what|list|show(?:\s+me)?|give\s+me|find)?\s*(?:all\s+|the\s+)?([a-z][a-z ]*?)s?\s+(?:with\s+no|with\s+zero|without(?:\s+any)?)\s+(.+?)\s+(?:sales|orders|purchases|rows|records|business)\s*[?.!]*\s*$/i;

const singular = (w: string) => w.replace(/ies$/, 'y').replace(/(ses|xes|ches|shes)$/, m => m.slice(0, -2)).replace(/s$/, '');

/** "customers who never bought Technology": the ones with rows, but none with that value. */
export function everydayAnswer(asked: string, model: Model): Reply | null {
  const m = NEVER.exec(asked) ?? WITHOUT.exec(asked);
  if (!m) return null;
  const who = singular(m[1].trim().toLowerCase().split(/\s+/).pop()!), what = m[2].replace(/^"|"$/g, '').trim().toLowerCase();
  for (const t of model.wb.tables) {
    const ds = model.dataset(t.id);
    if (!ds) continue;
    const ent = ds.headers.findIndex(h => { const w = h.toLowerCase(); return w === who || singular(w) === who || w.startsWith(who) || w.split(/[\s_]+/).some(p => singular(p) === who); });
    if (ent < 0) continue;
    // the value named: "technology", "laptops", "the east region"
    let hit: { col: number; value: string } | null = null;
    for (let c = 0; c < ds.headers.length && !hit; c++) {
      if (c === ent || ds.types[c] !== 'text') continue;
      const seen = new Set<string>();
      for (const v of ds.cols[c]) {
        if (typeof v !== 'string' || seen.has(v)) continue;
        seen.add(v);
        const lv = v.toLowerCase();
        if (lv === what || singular(lv) === singular(what) || what.split(/\s+/).some(w => w.length > 2 && singular(w) === singular(lv))) { hit = { col: c, value: v }; break; }
      }
    }
    if (!hit) continue;
    const all = new Map<string, { label: string; rows: number; matched: number }>();
    const ec = ds.cols[ent], vc = ds.cols[hit.col];
    for (let i = 0; i < ec.length; i++) {
      const e = ec[i];
      if (e === null || e === '') continue;
      const k = keyOf(e, 'text').key;
      const g = all.get(k) ?? { label: String(e), rows: 0, matched: 0 };
      g.rows++;
      if (typeof vc[i] === 'string' && (vc[i] as string).toLowerCase() === hit.value.toLowerCase()) g.matched++;
      all.set(k, g);
    }
    const ents = ds.headers[ent], val = ds.headers[hit.col];
    const never = [...all.values()].filter(g => !g.matched).sort((a, b) => b.rows - a.rows);
    const evidence = [`Read as: each ${ents} with rows in ${t.name}, none of them with ${val} = ${hit.value}.`, `${all.size} ${ents} values checked over ${ec.length.toLocaleString()} rows.`];
    if (!never.length) {
      const fewest = [...all.values()].sort((a, b) => a.matched - b.matched).slice(0, 3);
      return { text: `Every ${ents} (all ${all.size}) has at least one row with ${val} ${hit.value}.`, points: [`The fewest: ${list(fewest.map(g => `${g.label} (${fmt(g.matched)})`))}.`], followUps: [`top ${ents} by ${val} ${hit.value}`], confidence: 0.85, evidence };
    }
    const shown = never.slice(0, 15).map(g => `${g.label} (${fmt(g.rows)} other row${g.rows === 1 ? '' : 's'})`);
    return {
      text: `${never.length} of ${all.size} ${ents} values never have ${val} ${hit.value}: ${list(shown)}${never.length > 15 ? ` and ${never.length - 15} more` : ''}.`,
      points: [`They do appear in ${t.name} with other ${val} values, so they are active, just not on ${hit.value}.`],
      followUps: [`total for ${hit.value} by ${ents}`],
      confidence: 0.85,
      evidence,
    };
  }
  return null;
}

// ── who has no rows at all in another table ─────────────────────────────

const NO_ROWS = /^\s*(how\s+many|count(?:\s+of)?|number\s+of|which|what|list|show(?:\s+me)?|give\s+me|find|are\s+there(?:\s+any)?)?\s*(?:all\s+|the\s+|any\s+)?([a-z][a-z ]*?)\s+(?:who|that|which|with|are|have|has|had|did|do|does|\s)*?\s*(?:never\s+(?:ever\s+)?|not\s+|no\s+|zero\s+|without\s+(?:any\s+)?|n[o']t\s+)(?:any\s+|ever\s+|yet\s+|placed\s+(?:an?\s+|any\s+)?)?(orders?|ordered|bought|bought\s+anything|purchases?|purchased(?:\s+anything)?|sales|sold|transactions?|bookings?|booked|visits?|visited|rows?|records?|activity|invoices?|invoiced|shipments?|shipped)\s*(?:at\s+all|yet|so\s+far)?\s*[?.!]*\s*$/i;

/**
 * "customers who never ordered", "how many products have no sales": rows of a list table (Customers,
 * Products) whose key never appears in the table of events that points to it (Orders). Needs two
 * tables; one table on its own is answered by everydayAnswer above.
 */
export function noActivityAnswer(asked: string, model: Model, links: { fromTable: string; fromColumn: string; toTable: string; toColumn: string }[] = []): Reply | null {
  const m = NO_ROWS.exec(asked.replace(/\b(have|has|had|did|do|does)\s*n['o]?t\b/gi, 'not').replace(/\bhaven'?t|hasn'?t|didn'?t|don'?t|doesn'?t\b/gi, 'not'));
  if (!m) return null;
  const counting = !!m[1] && /how many|count|number|are there/i.test(m[1]);
  const who = singular(m[2].trim().toLowerCase().split(/\s+/).pop()!);
  if (!who || who.length < 3) return null;
  const tables = model.wb.tables.filter(t => !t.dateTable);
  if (tables.length < 2) return null;
  const nameOf = (id: string) => model.table(id)?.name ?? id;
  const dim = tables.find(t => { const n = t.name.toLowerCase().replace(/[^a-z ]/g, ' ').trim(); return singular(n) === who || n.split(/\s+/).some(p => singular(p) === who); });
  if (!dim) return null;
  const rels = [...model.wb.relationships.filter(r => r.toTable === dim.id), ...links.filter(r => r.toTable === dim.id)];
  if (!rels.length) {
    return { text: `${dim.name} is not linked to another table, so I can't tell which ${dim.name.toLowerCase()} have no rows elsewhere. Link them in Data > Relationships.`, points: [], followUps: [], confidence: 0.6 };
  }
  // the events table: the one named in the question ("orders"), else the first that points here
  const act = m[3].toLowerCase();
  const rel = rels.find(r => nameOf(r.fromTable).toLowerCase().startsWith(act.slice(0, 4))) ?? rels[0];
  const dds = model.dataset(dim.id), fds = model.dataset(rel.fromTable);
  if (!dds || !fds) return null;
  const kd = dds.headers.indexOf(rel.toColumn), kf = fds.headers.indexOf(rel.fromColumn);
  if (kd < 0 || kf < 0) return null;
  const used = new Set<string>();
  for (const v of fds.cols[kf]) if (v !== null && v !== '') used.add(keyOf(v, 'text').key);
  // show a name column when there is one
  const nameCol = dds.headers.findIndex((h, j) => j !== kd && dds.types[j] === 'text' && /name|title|description/i.test(h));
  const keys = dds.cols[kd];
  const none: string[] = [];
  let total = 0;
  for (let i = 0; i < keys.length; i++) {
    const k = keys[i];
    if (k === null || k === '') continue;
    total++;
    if (!used.has(keyOf(k, 'text').key)) none.push(nameCol >= 0 && dds.cols[nameCol][i] != null ? `${dds.cols[nameCol][i]} (${k})` : String(k));
  }
  const ent = dim.name.toLowerCase(), facts = nameOf(rel.fromTable);
  const evidence = [`Read as: each ${rel.toColumn} in ${dim.name} that never appears in ${facts}[${rel.fromColumn}].`, `${fmt(total)} ${ent} checked against ${fmt(fds.cols[kf].length)} rows of ${facts}.`];
  if (!none.length) return { text: `Every one of the ${fmt(total)} ${ent} has at least one row in ${facts}.`, points: [], followUps: [`${facts.toLowerCase()} by ${dim.name.toLowerCase()}`], confidence: 0.9, evidence };
  const shown = none.slice(0, 20);
  return {
    text: counting
      ? `${fmt(none.length)} of ${fmt(total)} ${ent} (${((none.length / total) * 100).toFixed(1)}%) have no rows in ${facts}.`
      : `${fmt(none.length)} of ${fmt(total)} ${ent} have no rows in ${facts}: ${list(shown)}${none.length > shown.length ? ` and ${fmt(none.length - shown.length)} more` : ''}.`,
    points: counting ? [`They are: ${list(shown)}${none.length > shown.length ? ` and ${fmt(none.length - shown.length)} more` : ''}.`] : [],
    followUps: [`${facts.toLowerCase()} by ${dim.name.toLowerCase()}`],
    confidence: 0.9,
    evidence,
  };
}
