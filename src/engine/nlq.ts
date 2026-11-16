// Natural-language questions → report visuals, fully offline.
// "top 5 customers by revenue in 2025 as a pie", "average units by month",
// "how many orders for north", "revenue by region and category".

import type { FieldRef, Visual, VisualType, VisualFilter, Agg, DateLevel } from './types';
import type { Model } from './model';
import { distinctValues, runQuery } from './query';
import { highLowSentence, summarizeRanking, countWord } from './ranking';
import { readQuestion } from './vocabulary';
import { profileWorkbook, sensibleAgg, pluralize as plural0 } from './understand';
import { editDistance, isEnglishWord } from './english';
import { SYNONYMS, conceptsOfName } from './analyst/frame';
import { looseNames, sharedWords, stemWord, shortFor } from './conditions';
import { lookupSynonyms } from './dictionary';
import { learnShortForms, spellOutHeading, shortenHeading, headingShortNames, type ShortFormBook } from './shortForms';

/** alts: other headings the same words could mean ("experience" for Xoriant Experience or Total Experience) */
export interface Phrase { words: string[]; kind: 'measure' | 'column' | 'table' | 'value'; ref: FieldRef; tableId?: string; value?: string; type?: string; alts?: FieldRef[]; initials?: boolean }

export interface NlqResult { visual: Omit<Visual, 'id' | 'layout'>; interpretation: string; confidence: number }

const norm = (s: string) => s.toLowerCase().replace(/[^a-z0-9À-ɏ]+/g, ' ').trim();
// "classes", "boxes", "branches" drop "es"; "warehouses", "courses", "expenses" drop only the "s"
const plural = (w: string) => w.replace(/(ies)$/, 'y').replace(/(sses|xes|shes|ches|zzes)$/, (m) => m.slice(0, -2)).replace(/s$/, '');

/** first letters that are everyday words, so never read as a value ("it", "us", "am") */
const INITIALS_NOT = new Set('a i am an as at be by do go he if in is it me my no of oh ok on or so to up us we vs pm id na nos per avg max min sum yes'.split(' '));

/** words that say how to ask, never which value ("average" is no synonym for the value Medium here) */
export const ASKING_WORDS = new Set(('average avg mean median total sum count number max maximum min minimum top bottom high higher highest low lower lowest more less most least ' +
  'over under above below each every per all overall typical usual normal common middle mid share percent percentage rate ratio trend growth change compare versus').split(' '));

/** usual business short forms and the values they stand for */
const SHORT_FORMS: Record<string, string[]> = {
  'hr': ['human resources', 'human resource'], 'r&d': ['research development', 'research and development'], 'rnd': ['research development', 'research and development'], 'rd': ['research development', 'research and development'],
  'it': ['information technology'], 'qa': ['quality assurance'], 'ops': ['operations'], 'mktg': ['marketing'], 'fin': ['finance'], 'admin': ['administration', 'admin'],
  'bd': ['business development'], 'cs': ['customer service', 'customer support', 'computer science'], 'pr': ['public relations'], 'ny': ['new york'], 'la': ['los angeles'],
  'sf': ['san francisco'], 'uae': ['united arab emirates'], 'mgmt': ['management'], 'eng': ['engineering'], 'engg': ['engineering'], 'ceo': ['chief executive officer'], 'cto': ['chief technology officer'],
  'cfo': ['chief financial officer'], 'mgr': ['manager'], 'exec': ['executive'], 'rep': ['representative'], 'tech': ['technical', 'technology'], 'med': ['medical'], 'edu': ['education'],
};

const AGG_WORDS: [RegExp, Agg][] = [
  [/\b(average|avg|mean)\b/, 'avg'], [/\b(distinct|unique)\b/, 'countDistinct'], [/\b(how many|number of|count of|count)\b/, 'count'],
  [/\b(max|maximum|highest|largest|biggest)\b/, 'max'], [/\b(min|minimum|lowest|smallest)\b/, 'min'], [/\b(median)\b/, 'median'], [/\b(total|sum)\b/, 'sum'],
];
const CHART_WORDS: [RegExp, VisualType][] = [
  [/\bpie\b/, 'pie'], [/\b(donut|doughnut)\b/, 'donut'], [/\b(treemap|tree map)\b/, 'treemap'], [/\b(line|trend|over time)\b/, 'line'], [/\barea\b/, 'area'],
  [/\b(horizontal bar|bar chart|bars?)\b/, 'bar'], [/\bcolumns?\b/, 'column'], [/\bstacked\b/, 'stackedColumn'], [/\b(table|list)\b/, 'table'],
  [/\bmatrix\b/, 'matrix'], [/\bcard\b/, 'card'], [/\bscatter\b/, 'scatter'], [/\bfunnel\b/, 'funnel'], [/\bwaterfall\b/, 'waterfall'], [/\bgauge\b/, 'gauge'],
];
const LEVEL_WORDS: [RegExp, DateLevel][] = [
  [/\b(by|per|each) (year|years|yearly|annual)\b/, 'year'], [/\b(by|per|each) (quarter|quarters|quarterly)\b/, 'quarter'],
  [/\b(by|per|each) (month|months|monthly)\b/, 'yearMonth'], [/\b(by|per|each) (day|days|daily|date)\b/, 'day'], [/\b(by|per|each) (weekday|day of week)\b/, 'weekday'],
];

export const ENTITY_WORDS = new Set([
  'people', 'person', 'persons', 'employee', 'employees', 'staff', 'worker', 'workers', 'workforce', 'headcount',
  'associate', 'associates', 'colleague', 'colleagues', 'member', 'members', 'personnel', 'resource', 'resources',
  'individual', 'individuals', 'folk', 'folks', 'candidate', 'candidates', 'user', 'users',
  'customer', 'customers', 'client', 'clients', 'buyer', 'buyers', 'shopper', 'shoppers', 'patron', 'patrons',
  'subscriber', 'subscribers', 'account', 'accounts', 'order', 'orders', 'item', 'items', 'product', 'products',
  'row', 'rows', 'record', 'records'
]);

/** What the open workbook's own words say its short forms mean (from headings and the names in text columns). */
function shortFormBook(model: Model, tables: Model['wb']['tables']): ShortFormBook {
  const texts: string[] = [];
  for (const t of tables) {
    texts.push(t.name);
    const ds = model.dataset(t.id);
    const headers = ds ? ds.headers : t.big ? t.big.columns.map(c => c.name) : [];
    texts.push(...headers);
    if (!ds) continue;
    ds.cols.forEach((col, i) => {
      if (ds.types[i] !== 'text') return;
      const seen = new Set<string>();
      for (const v of col) { if (typeof v === 'string' && !seen.has(v)) { seen.add(v); if (seen.size > 300) break; } }
      texts.push(...seen);
    });
  }
  return learnShortForms(texts);
}

export function buildPhrases(model: Model): Phrase[] {
  const out: Phrase[] = [];
  const profiles = profileWorkbook(model);
  // tables on hidden sheets are the workbook's own lookups and workings, not data to ask about
  const hiddenSheets = new Set(model.wb.sheets.filter(s => s.hidden).map(s => s.id));
  // a statement read as a long table (Model data) is asked about through that table
  const tables = model.wb.tables.filter(t => !hiddenSheets.has(t.sheetId) && !(t.readAs && model.wb.tables.some(x => x.id === t.readAs)));
  const book = shortFormBook(model, tables);
  for (const m of model.wb.measures) out.push({ words: norm(m.name).split(' '), kind: 'measure', ref: { measure: m.id } });
  for (const t of tables) {
    const ds = model.dataset(t.id);
    const headers = ds ? ds.headers : t.big ? t.big.columns.map(c => c.name) : null;
    const types = ds ? ds.types : t.big ? t.big.columns.map(c => (c.type === 'DOUBLE' ? 'number' : c.type === 'DATE' ? 'date' : 'text')) : null;
    if (!headers || !types) continue;
    out.push({ words: norm(t.name).split(' '), kind: 'table', ref: { table: t.id }, tableId: t.id });
    // what each row is ("requisitions", "orders") also names the table
    const prof = profiles.find(p => p.table.id === t.id);
    if (prof && prof.subject.many !== 'rows') out.push({ words: norm(prof.subject.many).split(' '), kind: 'table', ref: { table: t.id }, tableId: t.id });
    headers.forEach((h, i) => {
      const w = norm(h).split(' ').filter(Boolean);
      if (!w.length) return;
      out.push({ words: w, kind: 'column', ref: { table: t.id, column: h }, tableId: t.id, type: types[i] });
      // "product category" → Products[Category]
      out.push({ words: [...norm(t.name).split(' '), ...w], kind: 'column', ref: { table: t.id, column: h }, tableId: t.id, type: types[i] });
      // short forms spelled out: "outstanding" finds Base O/s, "interest payment" finds Int Pmt link
      for (const sw of spellOutHeading(h, book)) if (sw.join(' ') !== w.join(' ')) out.push({ words: sw, kind: 'column', ref: { table: t.id, column: h }, tableId: t.id, type: types[i] });
      // a period said first: "ytd repayments" for Repayments YTD
      if (w.length > 1 && /^(ytd|mtd|qtd|wtd|fytd|ttm|ltm)$/.test(w[w.length - 1])) out.push({ words: [w[w.length - 1], ...w.slice(0, -1)], kind: 'column', ref: { table: t.id, column: h }, tableId: t.id, type: types[i] });
      // and the other way round: "gst" finds Goods and Services Tax, "ytd sales" finds Sales Year to Date
      for (const sw of shortenHeading(h)) if (sw.join(' ') !== w.join(' ')) out.push({ words: sw, kind: 'column', ref: { table: t.id, column: h }, tableId: t.id, type: types[i] });
      // "customer name" style: also match without an "id"/"name"/"value" suffix, or a "(MM-DD-YYYY)" note
      const role = profiles.find(p => p.table.id === t.id)?.columns[i]?.role;
      if (w.length > 1 && /^(name|id|code|value|values|type)$/.test(w[w.length - 1]) && role !== 'id') out.push({ words: w.slice(0, -1), kind: 'column', ref: { table: t.id, column: h }, tableId: t.id, type: types[i] });
      // "monthly income" for MonthlyIncome, "years at company" for YearsAtCompany: a heading written in camel case, said as words
      const split = norm(h.replace(/([a-z])([A-Z])/g, '$1 $2').replace(/([A-Z]+)([A-Z][a-z])/g, '$1 $2')).split(' ').filter(Boolean);
      if (split.length > w.length) out.push({ words: split, kind: 'column', ref: { table: t.id, column: h }, tableId: t.id, type: types[i] });
      const bare = norm(h.replace(/\s*\([^)]*\)\s*$/, '')).split(' ').filter(Boolean);
      if (bare.length && bare.length < w.length) out.push({ words: bare, kind: 'column', ref: { table: t.id, column: h }, tableId: t.id, type: types[i] });
      if (types[i] === 'text' && ds) {
        for (const v of distinctValues(model, { table: t.id, column: h }, [], 200)) {
          const vw = norm(v.label).split(' ').filter(Boolean);
          if (vw.length && vw.join('').length > 1) out.push({ words: vw, kind: 'value', ref: { table: t.id, column: h }, tableId: t.id, value: v.key });
        }
      }
    });
  }
  // everyday words for a column or measure: "revenue" finds Sales, "pay" finds MonthlyIncome, "staff" counts employees.
  // Added last, and only where no real heading already uses the word, so real names always win.
  const taken = new Set(out.filter(p => p.kind !== 'value').map(p => p.words.join(' ')));
  // words only a table's name uses: "sales" for a table called Sales still means its money column
  const tableOnly = new Set([...taken].filter(w => !out.some(p => (p.kind === 'column' || p.kind === 'measure') && p.words.join(' ') === w)));
  const claimed = new Set<string>();
  // everyday words for a measure (skip auto row-count measures which name the table/rows)
  const isRowCountMeasure = (m: { formula?: string }) => !!m && /^\s*=?\s*(COUNTROWS\s*\(|COUNTA?\s*\(|DISTINCTCOUNT\s*\()/i.test(m.formula ?? '');
  for (const m of model.wb.measures) {
    if (isRowCountMeasure(m)) continue;
    for (const c of conceptsOfName(m.name)) {
      for (const syn of SYNONYMS[c] ?? []) {
        const w = norm(syn);
        if (w && !taken.has(w) && !claimed.has(w)) {
          claimed.add(w);
          out.push({ words: w.split(' '), kind: 'measure', ref: { measure: m.id } });
        }
      }
    }
  }
  // everyday names for a value: "mobile" for Phone, "tv" for Television
  const valueWords = new Set(out.filter(p => p.kind === 'value').map(p => p.words.join(' ')));
  for (const p of out.filter(x => x.kind === 'value' && x.words.length <= 2)) {
    for (const alt of valueSynonyms(p.words.join(' '))) {
      if (valueWords.has(alt) || taken.has(alt) || ASKING_WORDS.has(alt)) continue;
      valueWords.add(alt);
      out.push({ ...p, words: alt.split(' ') });
    }
  }
  // a value of several words by its first letters or its usual short form: "hr" for Human Resources,
  // "r&d" for Research & Development. When first letters fit values with different names
  // (Human Resources, Healthcare Representative), the usual business short form settles it, else none gets them.
  const byAlt = new Map<string, Phrase[]>();
  const addAlt = (alt: string, p: Phrase) => { if (INITIALS_NOT.has(alt) || valueWords.has(alt) || taken.has(alt)) return; const l = byAlt.get(alt) ?? byAlt.set(alt, []).get(alt)!; if (!l.includes(p)) l.push(p); };
  for (const p of out.filter(x => x.kind === 'value' && x.words.length >= 2 && x.words.length <= 4)) {
    const ws = p.words.filter(x => !/^(and|of|the|for|&)$/.test(x));
    if (ws.length < 2 || ws.some(x => !/^[a-z]/.test(x))) continue;
    addAlt(ws.map(x => x[0]).join(''), p);
    if (ws.length === 2) addAlt(`${ws[0][0]}&${ws[1][0]}`, p);
  }
  for (const p of out.filter(x => x.kind === 'value')) {
    const said = p.words.join(' ');
    for (const [short, long] of Object.entries(SHORT_FORMS)) if (long.includes(said)) addAlt(short, p);
  }
  for (const [alt, ps] of byAlt) {
    const labels = new Set(ps.map(p => p.words.join(' ')));
    const known = SHORT_FORMS[alt];
    const keep = labels.size === 1 ? ps : known ? ps.filter(p => known.includes(p.words.join(' '))) : [];
    for (const p of keep) out.push({ ...p, words: [alt], initials: true });
  }
  // a heading said loosely: "experience" for Total Exp (Yrs), "bill rate" for Billing Rate (USD)
  for (const t of tables) {
    const ds = model.dataset(t.id);
    if (!ds) continue;
    const loose = looseNames(ds.headers);
    ds.headers.forEach((h, i) => {
      for (const ws of loose.get(h) ?? []) {
        const w = ws.join(' ');
        if (taken.has(w) || claimed.has(t.id + '|' + w)) continue;
        claimed.add(t.id + '|' + w);
        out.push({ words: ws, kind: 'column', ref: { table: t.id, column: h }, tableId: t.id, type: ds.types[i] });
      }
    });
  }
  // a short form for a phrase in one heading, typed on its own: "gst" for Goods and Services Tax Amount
  for (const t of tables) {
    const ds = model.dataset(t.id);
    if (!ds) continue;
    const owners = new Map<string, number[]>();
    ds.headers.forEach((h, i) => { for (const s of headingShortNames(h)) (owners.get(s) ?? owners.set(s, []).get(s)!).push(i); });
    for (const [s, idx] of owners) {
      if (idx.length !== 1 || taken.has(s) || claimed.has(t.id + '|' + s)) continue;
      claimed.add(t.id + '|' + s);
      out.push({ words: [s], kind: 'column', ref: { table: t.id, column: ds.headers[idx[0]] }, tableId: t.id, type: ds.types[idx[0]] });
    }
  }
  // a word several headings share ("experience"): it means one of them, but which is for the person to say
  for (const t of tables) {
    const ds = model.dataset(t.id);
    if (!ds) continue;
    for (const [w, hs] of sharedWords(ds.headers)) {
      if (taken.has(w) || claimed.has(t.id + '|' + w)) continue;
      claimed.add(t.id + '|' + w); claimed.add(w);
      const refs = hs.map(h => ({ table: t.id, column: h }));
      const types = hs.map(h => ds.types[ds.headers.indexOf(h)]);
      // only headings of one kind (all numbers, or all text) are alternatives to each other
      if (new Set(types).size !== 1) continue;
      out.push({ words: [w], kind: 'column', ref: refs[0], tableId: t.id, type: types[0], alts: refs });
    }
  }
  // the same for a word only the spelled-out short forms share ("outstanding" in Base O/s and Current O/s)
  for (const t of tables) {
    const ds = model.dataset(t.id);
    if (!ds) continue;
    const spelled = ds.headers.map(h => spellOutHeading(h, book)[0]?.join(' ') ?? h);
    if (spelled.every((x, i) => x === ds.headers[i])) continue;
    const back = new Map(spelled.map((x, i) => [x, ds.headers[i]]));
    for (const [w, ss] of sharedWords(spelled)) {
      if (taken.has(w) || claimed.has(t.id + '|' + w)) continue;
      const hs = [...new Set(ss.map(x => back.get(x)!).filter(Boolean))];
      const types = hs.map(h => ds.types[ds.headers.indexOf(h)]);
      if (hs.length < 2 || new Set(types).size !== 1) continue;
      claimed.add(t.id + '|' + w); claimed.add(w);
      const refs = hs.map(h => ({ table: t.id, column: h }));
      out.push({ words: [w], kind: 'column', ref: refs[0], tableId: t.id, type: types[0], alts: refs });
    }
  }
  for (const t of tables) {
    const ds = model.dataset(t.id);
    if (!ds) continue;
    // an everyday word that fits several headings of one kind ("tenure" for two experience columns) is a choice too
    const bySyn = new Map<string, number[]>();
    ds.headers.forEach((h, i) => {
      for (const c of conceptsOfName(h)) for (const syn of SYNONYMS[c] ?? []) {
        const w = norm(syn);
        if ((taken.has(w) && !(c === 'sales' && tableOnly.has(w) && ds.types[i] === 'number')) || claimed.has(w)) continue;
        const l = bySyn.get(w) ?? bySyn.set(w, []).get(w)!;
        if (!l.includes(i)) l.push(i);
      }
    });
    for (const [w, idx] of bySyn) {
      claimed.add(w);
      let same = idx.filter(i => ds.types[i] === ds.types[idx[0]]);
      // "salary", "pay": an income heading is what people mean, not a billing rate beside it (MonthlyIncome, not MonthlyRate)
      if (/^(salary|salaries|pay|wage|wages|earnings|income|ctc|compensation|remuneration)$/.test(w)) {
        const earn = same.filter(i => /income|salary|\bpay\b|wage|ctc|compensation|earning/i.test(ds.headers[i]));
        if (earn.length && earn.length < same.length) same = earn;
      }
      const nameColIdx = same.find(i => /(^|[\s_])(full\s*)?name$/i.test(ds.headers[i]));
      const sortedIdx = nameColIdx !== undefined ? [nameColIdx, ...same.filter(i => i !== nameColIdx)] : same;
      const refs = sortedIdx.map(i => ({ table: t.id, column: ds.headers[i] }));
      const isEntityAmbiguity = ENTITY_WORDS.has(w) || (same.some(i => /(^|[\s_])(id|code|number|no|#)$/i.test(ds.headers[i])) && same.some(i => /(^|[\s_])(full\s*)?name$/i.test(ds.headers[i])));
      out.push({ words: w.split(' '), kind: 'column', ref: refs[0], tableId: t.id, type: ds.types[sortedIdx[0]], ...(refs.length > 1 && !isEntityAmbiguity ? { alts: refs } : {}) });
    }
  }
  return out;
}

/** Groups of words people use for the same thing. A value in the data answers to every word of its group. */
const VALUE_GROUPS: string[][] = [
  ['phone', 'phones', 'mobile', 'mobiles', 'mobile phone', 'mobile phones', 'cellphone', 'cell phone', 'smartphone', 'smartphones', 'handset'],
  ['laptop', 'laptops', 'notebook', 'notebooks'], ['tv', 'tvs', 'television', 'televisions'], ['headset', 'headsets', 'headphone', 'headphones', 'earphones'],
  ['monitor', 'monitors', 'screen', 'screens'], ['sofa', 'sofas', 'couch'], ['fridge', 'refrigerator'], ['bike', 'bicycle'],
  ['car', 'cars', 'automobile', 'vehicle'], ['usa', 'u s a', 'united states', 'america', 'united states of america'], ['uk', 'united kingdom', 'britain', 'great britain', 'england'],
  ['uae', 'united arab emirates', 'emirates'], ['india', 'bharat'], ['mumbai', 'bombay'], ['chennai', 'madras'], ['kolkata', 'calcutta'], ['bengaluru', 'bangalore'], ['gurugram', 'gurgaon'],
  ['north', 'northern'], ['south', 'southern'], ['east', 'eastern'], ['west', 'western'], ['male', 'man', 'men', 'm'], ['female', 'woman', 'women', 'f'],
  ['yes', 'y', 'true'], ['no', 'n', 'false'], ['printer', 'printers'], ['chair', 'chairs'], ['desk', 'desks'], ['keyboard', 'keyboards'], ['mouse', 'mice'],
];
const VALUE_SYN = new Map<string, string[]>();
for (const g of VALUE_GROUPS) for (const w of g) VALUE_SYN.set(w, g.filter(x => x !== w));
/** Other words for a value ("mobile" for "Phone"); none for most values. */
export function valueSynonyms(value: string): string[] {
  const custom = VALUE_SYN.get(value) ?? [];
  const dictSyns = lookupSynonyms(value).filter(w => w.length > 1 && !w.includes(' '));
  return [...new Set([...custom, ...dictSyns])].filter(w => w.length > 1);
}

/** "stuff" is not a typo for "staff": a real word is only read as another word that is one letter off when it is not a word itself. */
const realOther = (a: string, b: string) => a !== b && isEnglishWord(a) && isEnglishWord(b) && stemWord(a) !== stemWord(b);

const RANK = { measure: 3, column: 2, table: 1, value: 0 } as const;

/** A column found only by a shortened form of its heading ("order" for Order_Item_ID), not by its heading. */
function shortened(p: Phrase): boolean {
  if (p.kind !== 'column') return false;
  const head = norm(p.ref.column ?? '');
  const said = p.words.join(' ');
  return head !== said && !said.endsWith(' ' + head) && head.split(' ').length > p.words.length && !said.includes(' ');
}

/** Whether phrase `a` is the better reading of the same words than `b`. */
function beats(a: Phrase, b: Phrase): boolean {
  // another table named by the word ("orders") over a shortened heading of a different table's column
  if (a.kind === 'table' && shortened(b) && a.tableId !== b.tableId) return true;
  if (b.kind === 'table' && shortened(a) && a.tableId !== b.tableId) return false;
  return RANK[a.kind] > RANK[b.kind];
}

export function matchPhrases(tokens: string[], phrases: Phrase[]): { start: number; end: number; p: Phrase }[] {
  const found: { start: number; end: number; p: Phrase }[] = [];
  let i = 0;
  while (i < tokens.length) {
    let best: { len: number; p: Phrase } | null = null;
    for (const p of phrases) {
      const n = p.words.length;
      if (n === 0 || i + n > tokens.length) continue;
      let ok = true;
      for (let j = 0; j < n; j++) { const a = tokens[i + j], b = p.words[j]; if (a !== b && plural(a) !== plural(b) && !(a.length >= 4 && b.length >= 4 && p.kind !== 'value' && ((editDistance(a, b, 1) <= 1 && !realOther(a, b)) || stemWord(a) === stemWord(b))) && !(p.kind !== 'value' && shortFor(a, b, n > 1))) { ok = false; break; } }
      if (!ok) continue;
      // prefer longer phrases, then measures > columns > tables > values; a column found only by a
      // shortened form of its heading ("order" for Order_Item_ID) gives way to a table named that word ("orders")
      if (!best || n > best.len || (n === best.len && beats(p, best.p))) best = { len: n, p };
    }
    if (best) { found.push({ start: i, end: i + best.len, p: best.p }); i += best.len; } else i++;
  }
  return found;
}

export function answer(asked: string, model: Model): NlqResult | null {
  // short forms spelled out and typos put right ("avg slaes by regoin" reads as "average sales by region")
  const question = readQuestion(asked, model).text || asked;
  const q = ' ' + question.toLowerCase() + ' ';
  const text = norm(question);
  if (!text) return null;
  const tokens = text.split(' ');
  const phrases = buildPhrases(model);
  const hits = matchPhrases(tokens, phrases);
  if (!hits.length) return null;

  // split at "by"/"per" → values before, categories after
  const byIdx = tokens.findIndex((t, i) => (t === 'by' || t === 'per' || (t === 'for' && tokens[i + 1] === 'each')) && i > 0);
  const filterIdx = tokens.findIndex((t, i) => i > 0 && ['where', 'for', 'in', 'with', 'only'].includes(t) && tokens[i + 1] !== 'each');
  let agg: Agg | undefined;
  for (const [re, a] of AGG_WORDS) if (re.test(q)) { agg = a; break; }
  let type: VisualType | undefined;
  for (const [re, t] of CHART_WORDS) if (re.test(q)) { type = t; break; }
  let level: DateLevel | undefined;
  for (const [re, l] of LEVEL_WORDS) if (re.test(q)) { level = l; break; }
  const top = /\b(top|best|highest)\s+(\d+)\b/.exec(q), bottom = /\b(bottom|worst|lowest)\s+(\d+)\b/.exec(q);
  const yearM = /\b(?:in|for|during)\s+((?:19|20)\d{2})\b/.exec(q);

  const values: FieldRef[] = [], category: FieldRef[] = [], filters: VisualFilter[] = [];
  const explain: string[] = [];
  let countTable: string | undefined;
  for (const h of hits) {
    const isCategoryPart = byIdx >= 0 && h.start > byIdx && (filterIdx < 0 || filterIdx < byIdx || h.start < filterIdx);
    if (h.p.kind === 'value') {
      filters.push({ field: h.p.ref, values: [h.p.value!] });
      continue;
    }
    if (h.p.kind === 'measure') { (isCategoryPart ? values : values).push(h.p.ref); continue; }
    if (h.p.kind === 'table') { if (!isCategoryPart) countTable = h.p.tableId; continue; }
    // column
    if (isCategoryPart || (h.p.type !== 'number' && byIdx < 0 && values.length && !category.length)) {
      category.push(h.p.type === 'date' ? { ...h.p.ref, dateLevel: level ?? 'yearMonth' } : h.p.ref);
    } else if (h.p.type === 'number') {
      // no word for how to summarise: days and rates are averaged, amounts are totalled
      const prof = profileWorkbook(model).find(p => p.table.id === h.p.tableId)?.columns.find(c => c.name === h.p.ref.column);
      values.push({ ...h.p.ref, agg: agg && agg !== 'count' ? agg : agg === 'count' ? 'count' : sensibleAgg(prof) });
    } else if (agg === 'count' || agg === 'countDistinct') {
      values.push({ ...h.p.ref, agg: agg === 'count' && /\b(how many|number of)\b/.test(q) ? 'countDistinct' : agg });
    } else {
      category.push(h.p.type === 'date' ? { ...h.p.ref, dateLevel: level ?? 'yearMonth' } : h.p.ref);
    }
  }
  // "by month" without naming the date column: use the first date column of the value's table
  if (level && !category.some(c => c.dateLevel)) {
    const tid = values[0]?.table ?? (values[0]?.measure ? model.measure(values[0].measure)?.tableId : undefined) ?? countTable ?? model.wb.tables[0]?.id;
    const ds = tid ? model.dataset(tid) : null;
    const dcol = ds?.headers.find((_, i) => ds.types[i] === 'date');
    if (tid && dcol) category.push({ table: tid, column: dcol, dateLevel: level });
  }
  if (!values.length) {
    // "how many orders" / "customers by region" → count rows
    const tid = countTable ?? category[0]?.table ?? model.wb.tables[0]?.id;
    const ds = tid ? model.dataset(tid) : null;
    if (!tid || !ds) return null;
    const prof = profileWorkbook(model).find(p => p.table.id === tid);
    const many = prof && prof.subject.many !== 'rows' ? prof.subject.many.replace(/^\w/, c => c.toUpperCase()) : `Count of ${model.table(tid)?.name}`;
    values.push({ table: tid, column: prof?.countCol.name ?? ds.headers[0], agg: 'count', label: many });
  }
  if (yearM) {
    const tid = values[0]?.table ?? (values[0]?.measure ? model.measure(values[0].measure)?.tableId : undefined) ?? model.wb.tables[0]?.id;
    const ds = tid ? model.dataset(tid) : null;
    const dcol = ds?.headers.find((_, i) => ds.types[i] === 'date');
    if (tid && dcol) filters.push({ field: { table: tid, column: dcol, dateLevel: 'year' }, values: ['y' + yearM[1]] });
  }
  if (!type) {
    if (!category.length) type = values.length > 1 ? 'multiCard' : 'card';
    else if (category.some(c => c.dateLevel)) type = 'line';
    else if (category.length > 1) type = 'table';
    else type = top || bottom ? 'bar' : 'column';
  }
  const isBucket = (f?: FieldRef) => !!f && profileWorkbook(model).find(p => p.table.id === f.table)?.columns.find(c => c.name === f.column)?.role === 'bucket';
  const n = top ? +top[2] : bottom ? +bottom[2] : undefined;
  const visual: Omit<Visual, 'id' | 'layout'> = {
    type, category, values: type === 'pie' || type === 'donut' || type === 'treemap' ? values.slice(0, 1) : values, filters,
    sort: category.some(c => c.dateLevel) || isBucket(category[0]) ? { by: 'category', dir: 'asc' } : { by: 'value', dir: bottom ? 'asc' : 'desc' },
    topN: n, format: { showLegend: true, showLabels: !!n || type === 'bar' },
    title: asked.trim().replace(/^\w/, c => c.toUpperCase()).replace(/\?$/, ''),
  };
  if (bottom && n) visual.topN = -n;
  explain.push(`Showing ${visual.values.map(v => model.fieldLabel(v)).join(', ')}`);
  if (category.length) explain.push(`by ${category.map(c => model.fieldLabel(c)).join(' and ')}`);
  if (filters.length) explain.push(`filtered to ${filters.map(f => `${model.fieldLabel(f.field)} = ${f.values?.map(k => k.replace(/^[snb]/, '')).join(', ')}`).join('; ')}`);
  if (n) explain.push(`${bottom ? 'bottom' : 'top'} ${n}`);
  const confidence = Math.min(1, 0.4 + hits.length * 0.2);
  return { visual, interpretation: explain.join(' ') + ` as a ${type}.`, confidence };
}

const pluralize = (w: string) => (/[^s]s$/i.test(w) ? w : plural0(w));

/** The chart's answer in words: the highest and lowest, the total, or how a trend moved. */
export function describeAnswer(r: NlqResult, model: Model): string | null {
  const v = r.visual;
  if (!v.values.length) return null;
  let res;
  try { res = runQuery(model, { category: v.category, series: v.series, values: v.values.slice(0, 1), filters: v.filters ?? [], sort: v.sort, topN: v.topN }); } catch { return null; }
  if (res.error) return null;
  const label = model.fieldLabel(v.values[0]);
  const num = (x: unknown) => (typeof x === 'number' && isFinite(x) ? x : NaN);
  const show = (x: number) => x.toLocaleString('en-US', { maximumFractionDigits: Math.abs(x) >= 100 ? 0 : 2 });
  const where = v.filters?.length ? ` for ${v.filters.map(f => f.values?.map(k => k.replace(/^[snby]/, '')).join(' or ')).join(', ')}` : '';
  if (!v.category.length) {
    const x = num(res.totals[0] ?? res.rows[0]?.values[0]);
    return isFinite(x) ? `${label}${where} is ${show(x)}.` : null;
  }
  // two ways of splitting at once, or one row per record, read better as the chart itself
  if (v.category.length > 1 || v.series) return null;
  const rows = res.rows.map(row => ({ name: row.keys.map(k => k.label).join(', '), x: num(row.values[0]) })).filter(row => isFinite(row.x));
  if (!rows.length || (rows.length > 60 && !v.category[0].dateLevel)) return null;
  const what = model.fieldLabel(v.category[0]).toLowerCase();
  if (v.category.some(c => c.dateLevel)) {
    const first = rows[0], last = rows[rows.length - 1];
    const peak = rows.reduce((a, b) => (b.x > a.x ? b : a)), dip = rows.reduce((a, b) => (b.x < a.x ? b : a));
    const change = first.x ? (last.x - first.x) / Math.abs(first.x) : NaN;
    return `${label}${where} went from ${show(first.x)} in ${first.name} to ${show(last.x)} in ${last.name}${isFinite(change) ? ` (${change >= 0 ? 'up' : 'down'} ${Math.abs(change * 100).toFixed(0)}%)` : ''}. The peak was ${show(peak.x)} in ${peak.name} and the low ${show(dip.x)} in ${dip.name}.`;
  }
  const sorted = rows.slice().sort((a, b) => b.x - a.x);
  const hi = sorted[0], lo = sorted[sorted.length - 1];
  const adds = v.values[0].agg === 'sum' || v.values[0].agg === 'count' || v.values[0].agg === 'countDistinct' || !!v.values[0].measure;
  const total = rows.reduce((t, row) => t + row.x, 0);
  const share = adds && total > 0 && hi.x >= 0 ? `, ${((hi.x / total) * 100).toFixed(1)}% of the total` : '';
  if (rows.length === 1) return `${hi.name} has ${label}${where} of ${show(hi.x)}.`;
  const items = sorted.map(row => ({ label: row.name, value: row.x }));
  const ranked = summarizeRanking(items);
  const each = ranked.top.length > 1 ? ' each' : '';
  const sayHL = ranked.allTied
    ? `all ${countWord(ranked.top.length)} are tied at ${show(hi.x)}${share}${each}, so none is highest or lowest`
    : highLowSentence(items, x => (x === hi.x ? `${show(x)}${share}${each}` : show(x)));
  void lo;
  return `${label} by ${what}: ${sayHL}${where}. ${rows.length} ${pluralize(what)}${adds ? `, ${show(total)} in all` : ''}${res.truncated || v.topN ? ' (shown part only)' : ''}.`;
}
