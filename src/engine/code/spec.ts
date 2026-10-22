// Reads a long, written-out request (bullets, paragraphs or both) for something
// to be set up: a code, a rule, a rate, a profile, a mapping. It is not about
// the open data, so instead of columns it pulls out the facts the request gives:
//   - who is asking for it and for which system ("Act as an SAP consultant"),
//   - what is to be made ("a configuration guide for a new sales tax code"),
//   - rates (9.25%, "a 12% split into two parts"), whether they add to an amount or come off it,
//   - dates (valid from 1 January 2027 to 31 December 2027),
//   - accounts and codes ("GL account 220010 (GST Collected)", "account key MWS"),
//   - "Label: value" lines, and the other bullet points as requirements to meet.
// Nothing here knows any one product or country: the same reading works for a
// discount scheme, a commission rate, a price list or a tax code.

export interface SpecRate { label: string; pct: number }
export interface SpecDate { role: 'start' | 'end' | 'date'; iso: string; text: string }
export interface SpecAccount { label: string; code: string }
export interface SpecFact { label: string; value: string }

export interface Spec {
  /** the role the request gives ("SAP FI-CA consultant") */
  role?: string;
  /** the product or system named (SAP, NetSuite, Oracle Cloud ERP …) */
  system?: string;
  /** what is to be delivered ("configuration guide", "JSON payload") */
  deliverable?: string;
  /** the thing set up ("US Sales Tax code") */
  subject: string;
  /** a short code for it, from the request or made from its words */
  code: string;
  /** place names in the request ("California", "Brazil") */
  places: string[];
  rates: SpecRate[];
  /** parts a rate is split into (12% split into two halves of 6%) */
  components: SpecRate[];
  dates: SpecDate[];
  accounts: SpecAccount[];
  facts: SpecFact[];
  requirements: string[];
  /** the rate comes off the amount (withholding, retention, discount) rather than being added */
  deduct: boolean;
  /** charged at 0% but still reported (reverse charge, zero-rated) */
  reportOnly: boolean;
  /** asks for JSON, an API payload */
  wantsJson: boolean;
  /** how sure the reading is that this is a set-up request (0..1) */
  confidence: number;
}

const MONTHS = ['january', 'february', 'march', 'april', 'may', 'june', 'july', 'august', 'september', 'october', 'november', 'december'];
const MON_RE = '(jan(?:uary)?|feb(?:ruary)?|mar(?:ch)?|apr(?:il)?|may|jun(?:e)?|jul(?:y)?|aug(?:ust)?|sep(?:t(?:ember)?)?|oct(?:ober)?|nov(?:ember)?|dec(?:ember)?)';
const monthNo = (m: string) => MONTHS.findIndex(x => x.startsWith(m.toLowerCase().slice(0, 3))) + 1;
const pad = (n: number) => String(n).padStart(2, '0');

/** Products and platforms people set things up in. Only used to name the system in the code's notes. */
const SYSTEMS: [RegExp, string][] = [
  [/\bS\/4\s?HANA\b/i, 'SAP S/4HANA'], [/\bSAP\b/, 'SAP'], [/\bNetSuite\b/i, 'NetSuite'], [/\bOracle\s+(?:Cloud\s+)?(?:ERP|Fusion|Financials)\b/i, 'Oracle Cloud ERP'], [/\bOracle\b/, 'Oracle'],
  [/\bQuickBooks(?:\s+Online)?\b/i, 'QuickBooks Online'], [/\bXero\b/i, 'Xero'], [/\b(?:Microsoft\s+)?Dynamics\s*365(?:\s+\w+)?\b/i, 'Microsoft Dynamics 365'], [/\bWorkday(?:\s+Financials)?\b/i, 'Workday Financials'],
  [/\bSage(?:\s+Intacct|\s+X3)?\b/, 'Sage'], [/\bTally(?:\s*Prime)?\b/i, 'Tally'], [/\bZoho\s+Books\b/i, 'Zoho Books'], [/\bOdoo\b/i, 'Odoo'], [/\bSalesforce\b/i, 'Salesforce'],
  [/\bPower\s*BI\b/i, 'Power BI'], [/\bExcel\b/, 'Excel'], [/\bSnowflake\b/i, 'Snowflake'], [/\bBigQuery\b/i, 'BigQuery'], [/\bDatabricks\b/i, 'Databricks'], [/\bSQL\s+Server\b/i, 'SQL Server'],
  [/\bPostgre(?:SQL|s)\b/i, 'PostgreSQL'], [/\bMySQL\b/i, 'MySQL'], [/\bTableau\b/i, 'Tableau'], [/\bShopify\b/i, 'Shopify'], [/\bStripe\b/i, 'Stripe'],
];

const DELIVERABLES = /\b(step[- ]by[- ]step (?:setup |set-up |configuration )?guide|configuration guide|setup guide|set-up guide|configuration profile|system configuration requirement document|requirement(?:s)? document|json payload(?: structure)?|payload structure|api payload|exact parameters|parameters|configuration|checklist|runbook|design document|specification|spec|guide|profile|template|script|report)\b/i;

/** What is to be delivered, most specific first. */
const DELIVERABLE_ORDER = ['step-by-step setup guide', 'configuration guide', 'setup guide', 'configuration profile', 'system configuration requirement document', 'requirement document', 'json payload structure', 'json payload', 'payload structure', 'exact parameters', 'parameters', 'checklist', 'runbook', 'design document', 'specification', 'guide', 'profile', 'template', 'script'];

const STOP = new Set(['a', 'an', 'the', 'new', 'temporary', 'baseline', 'their', 'our', 'your', 'my', 'this', 'that', 'for', 'of', 'to', 'and', 'with', 'in', 'on', 'exact', 'proper', 'detailed', 'separate', 'respective']);

/** A request read line by line: bullets and "Label: value" lines kept apart from the prose. */
function linesOf(text: string): { prose: string; bullets: string[]; pairs: SpecFact[] } {
  const bullets: string[] = [], pairs: SpecFact[] = [], prose: string[] = [];
  for (const raw0 of text.split(/\r?\n/)) {
    const raw = raw0.replace(/^[\s​]*(?:[-*•▪◦●■►▸‣⁃]|\d{1,2}[.)]|[a-z][.)])\s+/i, '').replace(/^[\s📋📝🔀✅⭐🔹🔸]+/u, '').trim();
    if (!raw) continue;
    const wasBullet = raw !== raw0.trim();
    // "Prompt 6 (Australian GST with GL Rules):" — a heading, not a fact
    if (/^(?:prompt|example|case|scenario|task|question)\s*\d*\s*(?:\([^)]*\))?\s*:?\s*$/i.test(raw)) continue;
    const kv = /^([A-Za-z][A-Za-z0-9 /&()'’.-]{1,40}?)\s*[:=\u2013\u2014]\s+(.{1,200})$/.exec(raw);
    if (kv && !/^(?:prompt|example|note)\b/i.test(kv[1]) && kv[1].split(/\s+/).length <= 6 && !/[.?!]\s/.test(kv[1])) {
      pairs.push({ label: kv[1].trim(), value: kv[2].trim().replace(/\.$/, '') });
      continue;
    }
    if (wasBullet) bullets.push(raw.replace(/^["“]|["”]$/g, ''));
    else prose.push(raw);
  }
  return { prose: prose.join(' '), bullets, pairs };
}

function isoDate(y: number, m: number, d: number): string | null {
  if (!(y > 1900 && y < 2200 && m >= 1 && m <= 12 && d >= 1 && d <= 31)) return null;
  return `${y}-${pad(m)}-${pad(d)}`;
}

function datesIn(text: string): SpecDate[] {
  const out: SpecDate[] = [];
  const role = (at: number): SpecDate['role'] => {
    const before = text.slice(Math.max(0, at - 60), at).toLowerCase();
    const s = Math.max(before.lastIndexOf('start'), before.lastIndexOf('from'), before.lastIndexOf('effective'), before.lastIndexOf('begin'), before.lastIndexOf('valid from'), before.lastIndexOf('commenc'));
    const e = Math.max(before.lastIndexOf('end'), before.lastIndexOf('until'), before.lastIndexOf('expir'), before.lastIndexOf(' to '), before.lastIndexOf('through'), before.lastIndexOf('deprecat'), before.lastIndexOf('sunset'));
    return s < 0 && e < 0 ? 'date' : s > e ? 'start' : 'end';
  };
  const push = (iso: string | null, at: number, t: string) => { if (iso && !out.some(d => d.iso === iso && d.text === t)) out.push({ role: role(at), iso, text: t }); };
  for (const m of text.matchAll(new RegExp(`\\b${MON_RE}\\.?\\s+(\\d{1,2})(?:st|nd|rd|th)?,?\\s+(\\d{4})\\b`, 'gi'))) push(isoDate(+m[3], monthNo(m[1]), +m[2]), m.index!, m[0]);
  for (const m of text.matchAll(new RegExp(`\\b(\\d{1,2})(?:st|nd|rd|th)?\\s+(?:of\\s+)?${MON_RE}\\.?,?\\s+(\\d{4})\\b`, 'gi'))) push(isoDate(+m[3], monthNo(m[2]), +m[1]), m.index!, m[0]);
  for (const m of text.matchAll(/\b(\d{4})-(\d{2})-(\d{2})\b/g)) push(isoDate(+m[1], +m[2], +m[3]), m.index!, m[0]);
  for (const m of text.matchAll(/\b(\d{1,2})[/.](\d{1,2})[/.](\d{4})\b/g)) { const a = +m[1], b = +m[2]; push(a > 12 ? isoDate(+m[3], b, a) : isoDate(+m[3], a, b), m.index!, m[0]); }
  out.sort((a, b) => text.indexOf(a.text) - text.indexOf(b.text));
  // two dates and nothing said: the first starts it, the second ends it
  if (out.length === 2 && out.every(d => d.role === 'date')) { out[0].role = 'start'; out[1].role = 'end'; }
  return out;
}

/** A short noun phrase after the rate: "9.25% sales tax" → "sales tax". */
function labelNear(text: string, at: number, len: number): string {
  const after = text.slice(at + len, at + len + 60).replace(/^\s*\)?\s*/, '');
  const words: string[] = [];
  for (const w of after.split(/\s+/)) {
    const clean = w.replace(/[^A-Za-z0-9/&-]/g, '');
    if (!clean || /^(for|in|on|to|that|which|code|rate|because|of|with|at|is|and|so|but|via|using|where|when)$/i.test(clean)) break;
    words.push(clean);
    if (/[,.;:)]$/.test(w) || words.length >= 4) break;
  }
  const lab = words.filter(w => !STOP.has(w.toLowerCase())).join(' ');
  if (lab) return lab;
  // "a tax rate of 9.25%": the words before it
  const before = text.slice(Math.max(0, at - 50), at).replace(/\(\s*$/, '').trim().split(/\s+/).slice(-4).map(w => w.replace(/[^A-Za-z0-9/&-]/g, '')).filter(w => w && !STOP.has(w.toLowerCase()) && !/^(of|at|is|are|rate|by|where|when|which|that|the|a|an)$/i.test(w));
  return before.slice(-3).join(' ') || 'Rate';
}

const titleCase = (s: string) => s.replace(/\b([a-z])([a-z]*)/g, (w, a, b) => (/^(and|or|of|for|the|a|an|in|on|to|with)$/.test(w) ? w : a.toUpperCase() + b)).replace(/^\w/, m => m.toUpperCase());

/** Read a written-out set-up request. */
export function readSpec(text: string): Spec {
  const { prose, bullets, pairs } = linesOf(text);
  const flat = text.replace(/[•▪◦●■►▸‣⁃]/g, ' ').replace(/\s+/g, ' ').replace(/[“”]/g, '"').trim();

  const role = /\b(?:act as|you are|imagine you are|as if you were|pretend to be|working as)\s+(?:an?\s+|the\s+)?([^.,:;!?"]{3,60}?)(?=\s*(?:[.,:;!?"]|\.\s|$|\s+(?:auditing|working|for|who|and|to)\b))/i.exec(flat)?.[1]?.trim();
  const system = SYSTEMS.find(([re]) => re.test(flat))?.[1];
  const deliverable = DELIVERABLE_ORDER.find(d => new RegExp(`\\b${d.replace(/[- ]/g, '[- ]')}\\b`, 'i').test(flat)) ?? DELIVERABLES.exec(flat)?.[1]?.toLowerCase();

  // the thing set up: "create a new US Sales Tax code", "set up a 20% Standard Rate UK VAT code"
  let subject = '';
  const W = "[\\w%./&()'’-]+";
  const ENDS = '(?:code|codes|rule|rules|table|profile|account|record|scheme|matrix|mapping|policy|plan|structure|schedule|calendar|hierarchy|template|group|category|engine|condition|type|key|rate)';
  const cands: { text: string; score: number }[] = [];
  for (const re of [
    new RegExp(`\\b(?:create|set\\s?up|setup|configure|define|build|add|generate|make|draft|onboard|register|implement)\\s+((?:(?:a|an|the)\\s+)?(?:${W}\\s+){0,7}${ENDS})\\b`, 'gi'),
    new RegExp(`\\b(?:a|an)\\s+((?:${W}\\s+){0,7}${ENDS})\\b`, 'gi'),
  ]) {
    for (const m of flat.matchAll(re)) {
      let t = m[1].replace(/^.*?\b(?:for|of|with)\s+(?:a|an|the)\s+/i, '').replace(/^(?:a|an|the)\s+/i, '').replace(/^(?:new|temporary|baseline|zero-rated)\s+/i, '').replace(/\b\d+(?:\.\d+)?%\s*/g, '').replace(/\s+/g, ' ').trim();
      t = t.replace(/^(?:guide|document|profile|payload|structure|parameters)\s+(?:for|to)\s+/i, '');
      if (!t || t.split(' ').length > 8) continue;
      const near = flat.slice(Math.max(0, m.index! - 5), m.index! + m[0].length + 5);
      cands.push({ text: t, score: (/\bcode\b/i.test(t) ? 3 : 0) + (/%/.test(near) ? 2 : 0) + (/^(?:their|our|my|your|it|this|that)\b/i.test(t) ? -5 : 0) - m.index! / 1000 });
    }
  }
  cands.sort((a, b) => b.score - a.score);
  if (cands.length) subject = cands[0].text.replace(/^(?:new|temporary)\s+/i, '');
  if (!subject) {
    const head = /\(([^)]{3,60})\)/.exec(text)?.[1];
    subject = head ?? flat.split(/[.:]/)[0].split(/\s+/).slice(0, 6).join(' ');
  }

  // places: capitalised words after "for", "in", "of" (not months, not the system)
  const places: string[] = [];
  for (const m of flat.matchAll(/\b(?:for|in|of|across)\s+((?:[A-Z][a-z]+)(?:\s+[A-Z][a-z]+){0,2})\b/g)) {
    const p = m[1].replace(/\s+(?:Using|With|And|For|Because|Due)\b.*$/, '');
    if (MONTHS.includes(p.toLowerCase()) || SYSTEMS.some(([re]) => re.test(p)) || /^(?:Microsoft|Latin|General|Goods|Services|Standard|Business|Tax|Sales|The|A|An|This|Each|My|Our|Your)$/.test(p.split(' ')[0])) continue;
    if (!places.includes(p)) places.push(p);
  }

  // rates, and a rate split into parts ("12% CGST/SGST split")
  const rates: SpecRate[] = [], components: SpecRate[] = [];
  for (const m of flat.matchAll(/(\d+(?:\.\d+)?)\s?%/g)) {
    const pct = Number(m[1]);
    if (!(pct >= 0 && pct <= 100)) continue;
    const label = titleCase(labelNear(flat, m.index!, m[0].length));
    if (!rates.some(r => r.pct === pct && r.label === label)) rates.push({ label, pct });
    const split = /^\s*([A-Z][A-Za-z]{1,7})\s*(?:\/|\+|and|&)\s*([A-Z][A-Za-z]{1,7})(?:\s*\/\s*([A-Z][A-Za-z]{1,7}))?\b/.exec(flat.slice(m.index! + m[0].length));
    if (split && /split|\//.test(flat.slice(m.index!, m.index! + 60))) {
      const parts = [split[1], split[2], split[3]].filter(Boolean) as string[];
      for (const p of parts) components.push({ label: p, pct: Number((pct / parts.length).toPrecision(10)) });
    }
  }
  // "split into CGST 6% and SGST 6%": parts with their own rates
  if (!components.length && /\bsplit\b/i.test(flat)) {
    for (const m of flat.matchAll(/\b([A-Z][A-Za-z]{1,7})\s*(?:at\s+|@\s*|=\s*)?(\d+(?:\.\d+)?)\s?%/g)) components.push({ label: m[1], pct: Number(m[2]) });
    if (components.length < 2) components.length = 0;
  }

  if (rates.length === 1 && subject) rates[0].label = titleCase(subject.replace(/\b(?:code|codes)\b/i, '').trim()) || rates[0].label;
  const dates = datesIn(flat);

  // accounts: "GL Accounts: Map to 220010 (GST Collected)", "account key MWS", "G/L 4000"
  const accounts: SpecAccount[] = [];
  for (const m of flat.matchAll(/\b(?:map(?:ped)?\s+to|gl\s+account|g\/l\s+account|g\/l|gl|ledger(?:\s+account)?|account(?:\s+(?:key|code|number|no\.?))?)\s*[:#]?\s*([A-Z]{2,5}|\d{3,10}(?:[-.]\d{2,6})*)(?:\s*\(([^)]{2,40})\))?/gi)) {
    const code = m[1];
    if (!/^\d/.test(code) && !/^[A-Z]{2,5}$/.test(code)) continue;
    if (!new RegExp(`${code.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')}\\b`).test(flat.slice(m.index!))) continue;
    const label = m[2]?.trim() ?? (/key/i.test(m[0]) ? 'Account key' : /gl|g\/l|ledger/i.test(m[0]) ? 'GL account' : 'Account');
    if (!accounts.some(a => a.code === code)) accounts.push({ label, code });
  }

  const facts: SpecFact[] = [...pairs];
  const requirements: string[] = [...bullets];
  // imperative sentences in the prose are requirements too ("Include the Tax Control Account mapping")
  for (const s of prose.split(/(?<=[.!?])\s+/)) {
    const t = s.trim().replace(/^["“]|["”]$/g, '');
    if (/^(?:include|explain|detail|specify|define|provide|describe|focus|ensure|show|list|map|set|add|make sure|it (?:needs|should|must)|the code (?:needs|should|must)|must|should|need)\b/i.test(t) && t.length > 12 && !requirements.includes(t)) requirements.push(t);
  }

  const reportOnly0 = /\b(reverse[- ]charge|zero[- ]rated|0%\s*(?:but|and)\s*(?:must\s+)?(?:still\s+)?report)/i.test(flat);
  const deduct = !reportOnly0 && /\b(withhold\w*|retention|retain\w*|deduct\w*|subtract\w*|rebate|discount|net of|comes? off|taken off|reverse[- ]charge)\b/i.test(flat) && !/\badd(?:s|ing)? to (?:it|the (?:gross|amount|total))\b/i.test(flat.replace(/rather than adding to it/i, ''));
  const reportOnly = reportOnly0;
  const wantsJson = /\bjson\b|\bpayload\b|\bapi\b/i.test(flat);

  // a code: given in the request ("Tax Code: AU-GST10"), or made from its words
  const given = facts.find(f => /\b(code|id|key|name)\b/i.test(f.label) && /^[A-Z0-9][A-Z0-9_\-./]{1,20}$/i.test(f.value))?.value
    ?? facts.find(f => /\b(regime|code)\b/i.test(f.label))?.value;
  const base = [places[0] && places[0].split(' ').map(w => w.slice(0, 2)).join(''), ...subject.split(/\s+/).filter(w => !/^(code|codes|new|a|an|the|for|of|rule|table|profile)$/i.test(w)).slice(0, 3)]
    .filter(Boolean).join('_').toUpperCase().replace(/[^A-Z0-9_]+/g, '').slice(0, 26);
  const rateBit = (components[0] ? rates.find(r => components.length) : rates[0])?.pct;
  const code = (given ?? (base + (rateBit !== undefined ? `_${String(rateBit).replace('.', '_')}` : ''))).replace(/\s+/g, '_') || 'CODE_1';

  const signals = [rates.length > 0, dates.length > 0, accounts.length > 0, facts.length > 0, !!system, !!role, !!deliverable, requirements.length > 0, /\b(configure|configuration|set ?up|setup|create|define)\b/i.test(flat)];
  const confidence = Math.min(1, signals.filter(Boolean).length / 4);
  return { role, system, deliverable, subject: titleCase(subject), code, places, rates, components, dates, accounts, facts, requirements, deduct, reportOnly, wantsJson, confidence };
}

/** Does this read like a set-up request rather than a question about the data? */
export const looksLikeSpec = (text: string) => {
  const s = readSpec(text);
  return s.confidence >= 0.5 && (s.rates.length > 0 || s.facts.length > 1 || s.accounts.length > 0 || !!s.system);
};
