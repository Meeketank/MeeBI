import { lookupLemma, lookupInflections } from './dictionary';

let WORD_FREQ: Record<string, number> = {};

// Everyday English for questions about data. Before any question is read, it
// is tidied the way a person would read it: short forms and chat spelling are
// spelled out ("whats", "pls", "u"), number words become numbers ("top five"),
// polite openers are dropped ("can you please tell me"), and misspelt words are
// put right ("indstry", "compnay", "slaes"). Typos are fixed toward the words
// of the open workbook first (its column names, sheet names and values), then
// toward a built-in English vocabulary, and a real English word is never
// changed. Fully offline.


// ── the built-in vocabulary ───────────────────────────────────────────────
// Common English words plus the words people use when they talk about data,
// business, money, people and time. Any word here is taken as correctly spelt.

const VOCAB_TEXT = `
a about above across act action actual actually add added adding addition after afternoon again against age aged agent ago agree ahead aim all allow almost alone along already also although always am among amongst amount an analyse analysed analysis analyze analyzed and annual annually another answer any anybody anyone anything anywhere apart appear apply approximately are area areas around arrange as ask asked asking at attention average avg away
back bad badly bar base based basic basically be became because become been before began begin behind being believe below best better between beyond big bigger biggest bit both bottom bought box break bring broad brought build built business businesses but buy by
calculate call called came can cannot cant care careful case cases category cause centre center certain change changed chart cheap cheaper cheapest check choose chose city clear clearly close closed column columns come comes coming common company companies compare compared comparing comparison complete completely consider contain contains continue cost costs could count counted counting countries country couple course create created cross current currently customer customers cut
daily data date dates day days deal decide decrease decreased deep define department departments describe detail details did didnt differ difference different do does doesnt doing done dont double down drop dropped due during
each early earn earned earning earnings earliest easy either else end ended enough entire entries entry equal especially even ever every everybody everyone everything exact exactly example except expect explain extra
fact fair fairly fall fell few fewer fewest field figure figures fill final finally find first fit five focus follow following for form found four from full fully further
gave general get gets getting give given gives go goes going gone good got great greater greatest grew group grouped groups grow growing grown growth
had half happen happened hard has have having he head help her here high higher highest him his hold how however huge hundred
i idea if important in include included including increase increased indeed industries industry information inside instead into is isnt issue it item items its itself
just
keep kept key kind kinds know known
large larger largest last late later latest least leave left less let level levels like likely line list little long longer longest look looking lose loss losses lost lot lots low lower lowest
made main mainly make makes making many matter max maximum may maybe me mean meaning means median member members mid middle might million min minimum minus mins month monthly months more most mostly move much must my
name named names near nearly need needed needs negative neither never new newer newest next nine no none nor not nothing now number numbers
of off often old older oldest on once one ones only open or order ordered orders other others our out over overall own
page part parts past people per percent percentage perhaps period person pick place plan please plus point points poor poorest positive possible pretty previous price prices probably problem put
quarter quarterly quarters question quick quickly quite
range rank ranked ranking rate rates rather reach read real really reason record records region regions related relative remove report reports rest result results revenue revenues rich richest right rise rising row rows rule run
said sale sales same saw say says second see seem seen select sell selling send separate set seven several share she short shorter shortest should show showed showing shown side similar simple since single six size small smaller smallest so sold some someone something sometimes sort sorted spend spent split spread start started state states still stop such sum summary sure
table take taken talk tell ten than thank thanks that the their them then there these they thing things think third this those though thousand three through throughout thus till time times tiny to today together told too took top total totals toward towards trend true try turn two type types
under understand unique unit units until up upon us use used using usual usually
value values various very view
want wanted was way we week weekly weeks well went were what whatever when where whether which while who whole whom whose why wide will wise with within without word words work worked works worse worst would wrong
year yearly years yes yet you young younger youngest your
accounts accountant advertising agriculture airline amount amounts asset assets audit automotive bank banking banks bill billing bills board bonus bonuses brand brands budget budgets buyer buyers capital cash channel channels client clients commerce commission construction consumer consumers contract contracts corporate corporation corporations crore crores debt deposit deposits discount discounts dividend dividends economy education employee employees employer employers energy enterprise enterprises equity expense expenses export exports factory factories finance financial firm firms food fund funds goods government gross healthcare hospital hospitality import imports income insurance interest inventory invest invested investment investments invoice invoices lakh lakhs lender loan loans logistics manufacturing margin margins market markets marketing media mining net office offices organisation organisations organization organizations outlet outlets partner partners payment payments payroll pharma pharmaceutical premium product products profit profitable profits property purchase purchases quantity realty receivable refund refunds rent retail retailer return returns salaries salary sector sectors segment segments service services shipping shop shops staff startup startups stock stocks store stores supplier suppliers supply tax taxes technology telecom textile textiles trade trading transport travel turnover vendor vendors wage wages wholesale worker workers workforce
abroad active address age april august branch branches capital cities district districts east europe february friday global headquarters international january july june local location locations march metro monday national north northern november october province provinces rural saturday september south southern sunday territory territories thursday town towns tuesday urban wednesday west western world worldwide zone zones
earner earners performer performers seller sellers leaver joiner joiners starter starters newcomer newcomers achiever achievers ability attrition candidate candidates designation education engagement experience female gender headcount hire hired hiring joined joining leaver leavers male manager managers men overtime performance promotion promotions rating ratings recruiter resign resigned role roles satisfaction senior seniority skill skills team teams tenure training women
above accuracy aggregate approximate ascending average averages bucket buckets chart charts column correlation count counts cumulative dashboard decile descending distinct distribution duplicate duplicates field fields filter filtered filters forecast formula formulas frequency graph histogram mean measure measures median metric metrics mode outlier outliers percentile pivot plot proportion ratio ratios record sample sheet sheets slice spreadsheet statistic statistics subtotal tally trend trends variance workbook
achieve affect afford alert allocate analyse appear arrive assume attract avoid become belong borrow calculate collect combine complain consume contribute convert decline deliver depend deserve destroy determine develop divide drive earn employ ensure establish estimate evaluate exceed exist expand explain extend fail founded generate grow happen identify improve include incorporated influence invest involve join launch lead lend limit maintain manage measure meet merge operate own owned pay perform predict prefer prepare produce provide purchase raise reduce reflect remain represent require retain rise save serve shift ship spend suggest supply support survive target trade underperform vary
able basic biggest common costliest costly dear dominant expensive famous fastest favourite favorite few healthy heavy honest important inexpensive key largest leading lightest major minor modest notable poorest popular prime principal profitable richest significant slowest strong stronger strongest successful top unprofitable unusual valuable weak weaker weakest wealthiest
also almost always especially exactly generally maybe often only quite rather really roughly simply slightly somewhat soon still together typically usually very
accurate anomaly anomalies applicable audit blank blanks capital capitalised capitalized case casing character characters check checked checks clean cleaning cleanse consistency consistent determined determines dimension dimensions dirty duplicated empty error errors extreme extremes fix flag flagged hidden hierarchy hierarchies hygiene identifier identifiers identify integrity invalid invisible key keys label labels leading lowercase map maps mapped mismatch missing multiple nested null nulls parent parents primary profile profiling quality sanity space spaces spacing spelling surrogate test trailing trim typo typos uppercase valid validate validation whitespace
ago arrive arrived arrives arriving basket delivered deliveries delivery dispatch dispatched elapsed fulfil fulfilment fulfill fulfillment lead lines loss-making mode modes ordering placed priority quickest receive received sequence ship shipment shipments shipped speed transit weighted yoy
according basis headcount headcounts segregated categorised categorized respective respect wrt tally
student students pupil pupils teacher teachers school college university marks mark score scores grade grades subject subjects exam examination tests testing result results roll rollno standard class section pass fail english hindi maths math mathematics science physics chemistry biology history geography
person persons employee employees worker workers staff candidate candidates name names value values detail details record records ketan meeket
consider considers considered considering sum sums summary total totals calculate calculates calculated calculating compute computes computed computing take takes taking add adds added adding subtract minus multiply divide filter filters filtered filtering copy copies copied copying paste pasted pasting create creates created creating make makes making format formats formatted formatting write writes writing written insert inserts inserted inserting put puts select selects selected selecting give gives given
sheet sheets worksheet worksheets tab tabs table tables column columns row rows cell cells header headers heading headings format next previous
`;

/** Every word MeeBI's English reader knows, lower case. */
export const VOCAB: ReadonlySet<string> = new Set(VOCAB_TEXT.split(/\s+/).filter(Boolean));

// ── the full dictionary ───────────────────────────────────────────────────
// About 105,000 English words: the SCOWL lists (British and American spellings;
// see words/SCOWL-COPYRIGHT.txt) plus words learned from a training corpus by
// scripts/train_language.js, which leaves out any word that looks like a typo of
// a commoner one ("teh", "recieve"), so those still get put right. Fully offline.

let DICT: ReadonlySet<string> = new Set();
const dictIndex = new Map<string, string[]>();
let dictLoad: Promise<void> | undefined;

/** Fetches the 105,000-word dictionary and frequency ranks (their own chunk) once: main.tsx calls it when the page is idle, Ask waits on it, and until then only the built-in data words are known. */
export function loadDictionary(): Promise<void> {
  return (dictLoad ??= Promise.all([import('./words/english.txt?raw'), import('./words/top_freq.json')]).then(([raw, freq]) => {
    const words = new Set(raw.default.split('\n').map(w => w.trim().toLowerCase()).filter(Boolean));
    for (const w of words) {
      if (w.length < 3) continue;
      const k1 = `${w[0]}:${w.length}`;
      let l1 = dictIndex.get(k1);
      if (!l1) { l1 = []; dictIndex.set(k1, l1); }
      l1.push(w);
      if (w.length >= 4) {
        const k2 = `${w[1]}:${w.length}`;
        let l2 = dictIndex.get(k2);
        if (!l2) { l2 = []; dictIndex.set(k2, l2); }
        // the first-letter list already holds it when the first two letters match
        if (w[1] !== w[0]) l2.push(w);
      }
    }
    WORD_FREQ = freq.default as Record<string, number>;
    DICT = words;
  }, () => { dictLoad = undefined; }));
}

/** Is this a real English word (or one of MeeBI's data words)? */
export function isEnglishWord(w: string): boolean {
  const low = w.toLowerCase();
  return VOCAB.has(low) || DICT.has(low);
}

// ── short forms ───────────────────────────────────────────────────────────

/** Contractions, with or without the apostrophe, spelled out. */
const CONTRACTIONS: Record<string, string> = {
  "what's": 'what is', whats: 'what is', "who's": 'who is', whos: 'who is', "where's": 'where is', wheres: 'where is', "how's": 'how is', hows: 'how is',
  "which's": 'which is', "when's": 'when is', "that's": 'that is', thats: 'that is', "there's": 'there is', theres: 'there is', "it's": 'it is', "here's": 'here is',
  "isn't": 'is not', isnt: 'is not', "aren't": 'are not', arent: 'are not', "wasn't": 'was not', wasnt: 'was not', "weren't": 'were not', werent: 'were not',
  "don't": 'do not', dont: 'do not', "doesn't": 'does not', doesnt: 'does not', "didn't": 'did not', didnt: 'did not', "can't": 'cannot', cant: 'cannot',
  "won't": 'will not', "wouldn't": 'would not', wouldnt: 'would not', "shouldn't": 'should not', shouldnt: 'should not', "couldn't": 'could not', couldnt: 'could not',
  "haven't": 'have not', havent: 'have not', "hasn't": 'has not', hasnt: 'has not', "i'm": 'i am', im: 'i am', "i've": 'i have', "i'd": 'i would', "let's": 'let us', lets: 'let us',
  "we're": 'we are', "they're": 'they are', "you're": 'you are', "we've": 'we have', "they've": 'they have',
};

/** Chat spelling and common abbreviations. Words that might be real data values stay as they are. */
const CHAT: Record<string, string> = {
  u: 'you', ur: 'your', pls: 'please', plz: 'please', plzz: 'please', pleas: 'please', thx: 'thanks', ty: 'thanks', wat: 'what', wht: 'what', wut: 'what', whta: 'what',
  whch: 'which', wich: 'which', whihc: 'which', wch: 'which', hw: 'how', hwo: 'how', whr: 'where', wher: 'where', y: 'why', tht: 'that', abt: 'about', bcoz: 'because', coz: 'because', cuz: 'because', bcz: 'because',
  b4: 'before', w: 'with', 'w/': 'with', 'w/o': 'without', wo: 'without', thru: 'through', tho: 'though', gimme: 'give me', lemme: 'let me', wanna: 'want to', gonna: 'going to', kinda: 'kind of', sorta: 'sort of',
  avg: 'average', amt: 'amount', amts: 'amounts', qty: 'quantity', qtys: 'quantities', yr: 'year', yrs: 'years', mth: 'month', mths: 'months', mnth: 'month', mnths: 'months', wk: 'week', wks: 'weeks', hr: 'hour', hrs: 'hours',
  rev: 'revenue', govt: 'government', mgr: 'manager', mgrs: 'managers', emps: 'employees', approx: 'approximately', pct: 'percent', perc: 'percent', 'no.': 'number', nos: 'numbers', tot: 'total', ttl: 'total',
  biz: 'business', co: 'company', cos: 'companies', cust: 'customer', custs: 'customers', prod: 'product', prods: 'products', info: 'information', diff: 'difference', btw: 'between', btwn: 'between', betwen: 'between',
  ppl: 'people', ppls: 'people', r: 'are', ya: 'you', nd: 'and', wid: 'with', frm: 'from', dat: 'that', dis: 'this', becuz: 'because', d: 'the', da: 'the', smth: 'something', sth: 'something',
  vs: 'versus', 'vs.': 'versus', '&': 'and', n: 'and',
  conder: 'consider', condiser: 'consider', cosnider: 'consider', consdier: 'consider', concider: 'consider', consder: 'consider',
  mak: 'make', shet: 'sheet', shett: 'sheet', mrks: 'marks', studnt: 'student', studet: 'student', persn: 'person',
  emplyee: 'employee', emloyee: 'employee', colum: 'column', clumn: 'column', toatl: 'total', calcualte: 'calculate', calulate: 'calculate',
};
/** Words kept as typed when the data itself uses them (a column or value called "Y" or "Rev"). */
const CHAT_IF_UNUSED = new Set(['y', 'n', 'w', 'co', 'cos', 'rev', 'hr', 'hrs', 'wo', 'tot', 'prod', 'cust', 'im', 'r', 'd', 'da', 'nd', 'dis', 'dat']);

const NUMBER_WORDS: Record<string, number> = {
  one: 1, two: 2, three: 3, four: 4, five: 5, six: 6, seven: 7, eight: 8, nine: 9, ten: 10, eleven: 11, twelve: 12, thirteen: 13, fourteen: 14, fifteen: 15,
  sixteen: 16, seventeen: 17, eighteen: 18, nineteen: 19, twenty: 20, thirty: 30, forty: 40, fifty: 50, hundred: 100, dozen: 12, couple: 2,
};

/** Polite openers and filler that carry no meaning for the data. Only taken off the start of a sentence. */
const OPENERS = /^(?:(?:hey|hi|hello|ok|okay|so|um|uhh?|yo|dear|bro|buddy)\b[\s,!.]*)*(?:(?:can|could|would|will)\s+(?:you|u)\s+(?:please\s+|pls\s+|kindly\s+)?(?:tell|show|let)\s+me\s+|(?:please|pls|kindly)\s+(?:tell|show|let)\s+me\s+|(?:can|could|would|will)\s+(?:you|u)\s+(?:please\s+|pls\s+|kindly\s+)?|(?:please|pls|plz|kindly)\s+|i\s+(?:want|wanna|would\s+like|need|wish)\s+to\s+(?:know|see|find\s+out|find|understand|check)\s+|i\s+(?:wonder|am\s+wondering|was\s+wondering)\s+|(?:do\s+you\s+know|any\s+idea|tell\s+me)\s+)?/i;

// ── spelling ──────────────────────────────────────────────────────────────

/** Edits between two words, a swap of two letters counting as one ("slaes" is one edit from "sales"). Stops past `cap`. */
export function editDistance(a: string, b: string, cap = 4): number {
  if (Math.abs(a.length - b.length) > cap) return cap + 1;
  let pp: number[] = [], prev = Array.from({ length: b.length + 1 }, (_, j) => j);
  for (let i = 1; i <= a.length; i++) {
    const cur = [i];
    let best = i;
    for (let j = 1; j <= b.length; j++) {
      let d = Math.min(prev[j] + 1, cur[j - 1] + 1, prev[j - 1] + (a[i - 1] === b[j - 1] ? 0 : 1));
      if (i > 1 && j > 1 && a[i - 1] === b[j - 2] && a[i - 2] === b[j - 1]) d = Math.min(d, pp[j - 2] + 1);
      cur[j] = d;
      if (d < best) best = d;
    }
    if (best > cap) return cap + 1;
    pp = prev; prev = cur;
  }
  return prev[b.length];
}

/** How far a typed word may be from the word it was meant to be. */
function allowed(len: number): number { return len <= 3 ? 0 : len <= 5 ? 1 : 2; }

/** True when two words are close enough to be the same word mistyped. */
export function closeWords(a: string, b: string): boolean {
  if (a === b) return true;
  const cap = allowed(Math.min(a.length, b.length));
  if (!cap) return false;
  // a mistyped word almost always keeps its first letter, or swaps the first two
  if (a[0] !== b[0] && !(a[0] === b[1] && a[1] === b[0])) return false;
  return editDistance(a, b, cap) <= cap;
}

/** The word a misspelling was meant to be, from the given words, or undefined. */
function nearest(w: string, words: Iterable<string>): string | undefined {
  const cap = allowed(w.length);
  if (!cap) return undefined;
  let best: string | undefined, bestD = cap + 1;
  for (const c of words) {
    if (Math.abs(c.length - w.length) > cap || c.length < 3) continue;
    if (c[0] !== w[0] && !(c[0] === w[1] && c[1] === w[0])) continue;
    const d = editDistance(w, c, cap);
    if (d < bestD) {
      best = c;
      bestD = d;
    } else if (d === bestD && best && d > 0) {
      // Frequency-weighted selection from the training corpus: lower rank = more frequent
      const rankC = WORD_FREQ[c] ?? 999999;
      const rankBest = WORD_FREQ[best] ?? 999999;
      if (rankC < rankBest) {
        best = c;
      } else if (rankC === rankBest && c.length > best.length) {
        best = c;
      }
    }
  }
  return bestD <= cap ? best : undefined;
}

/** Fast dictionary lookup for misspellings using length and prefix index. */
function nearestDict(w: string): string | undefined {
  const cap = allowed(w.length);
  if (!cap) return undefined;
  const candidates: string[] = [];
  const minLen = Math.max(3, w.length - cap);
  const maxLen = w.length + cap;
  for (let len = minLen; len <= maxLen; len++) {
    const l1 = dictIndex.get(`${w[0]}:${len}`);
    if (l1) candidates.push(...l1);
    if (w.length >= 2) {
      const l2 = dictIndex.get(`${w[1]}:${len}`);
      if (l2) for (const c of l2) if (c[0] === w[1] && c[1] === w[0]) candidates.push(c);
    }
  }
  return nearest(w, candidates);
}

/** How common a word is in everyday English (1 is the commonest), or undefined when it is rare. */
export function wordRank(w: string): number | undefined { return WORD_FREQ[w.toLowerCase()]; }

/** The English word a misspelt one was meant to be ("intrest" → interest), or undefined for a real word or no close match. */
export function dictionarySpelling(w: string): string | undefined {
  const low = w.toLowerCase();
  if (!/^[a-z]+$/.test(low) || low.length < 5 || isEnglishWord(low)) return undefined;
  return nearestDict(low);
}

/** A three-letter word typed with two letters swapped ("teh", "adn", "hte"): too short for the edit rule, so only very common words are tried. */
function swappedShort(w: string): string | undefined {
  if (w.length !== 3) return undefined;
  let best: string | undefined;
  for (const c of [w[1] + w[0] + w[2], w[0] + w[2] + w[1], w[2] + w[1] + w[0]]) {
    const r = WORD_FREQ[c];
    if (r !== undefined && r <= 300 && (!best || r < WORD_FREQ[best])) best = c;
  }
  return best;
}

/** Irregular English verbs and bidirectional lemma mappings */
export const IRREGULAR_VERBS: Record<string, string[]> = {
  leave: ['left', 'leaving', 'leaves'], left: ['leave', 'leaving'],
  do: ['did', 'done', 'doing', 'does'], did: ['do', 'done', 'doing', 'does'], done: ['do', 'did', 'doing', 'does'],
  go: ['went', 'gone', 'going', 'goes'], went: ['go', 'gone', 'going', 'goes'], gone: ['go', 'went', 'going', 'goes'],
  make: ['made', 'making', 'makes'], made: ['make', 'making', 'makes'],
  sell: ['sold', 'selling', 'sells'], sold: ['sell', 'selling', 'sells'],
  buy: ['bought', 'buying', 'buys'], bought: ['buy', 'buying', 'buys'],
  pay: ['paid', 'paying', 'pays'], paid: ['pay', 'paying', 'pays'],
  give: ['gave', 'given', 'giving', 'gives'], gave: ['give', 'given', 'giving', 'gives'], given: ['give', 'gave', 'giving', 'gives'],
  take: ['took', 'taken', 'taking', 'takes'], took: ['take', 'taken', 'taking', 'takes'], taken: ['take', 'took', 'taking', 'takes'],
  get: ['got', 'gotten', 'getting', 'gets'], got: ['get', 'gotten', 'getting', 'gets'],
  see: ['saw', 'seen', 'seeing', 'sees'], saw: ['see', 'seen', 'seeing', 'sees'], seen: ['see', 'saw', 'seeing', 'sees'],
  know: ['knew', 'known', 'knowing', 'knows'], knew: ['know', 'known', 'knowing', 'knows'], known: ['know', 'knew', 'knowing', 'knows'],
  grow: ['grew', 'grown', 'growing', 'grows'], grew: ['grow', 'grown', 'growing', 'grows'], grown: ['grow', 'grew', 'growing', 'grows'],
  lose: ['lost', 'losing', 'loses'], lost: ['lose', 'losing', 'loses'],
  win: ['won', 'winning', 'wins'], won: ['win', 'winning', 'wins'],
  spend: ['spent', 'spending', 'spends'], spent: ['spend', 'spending', 'spends'],
  send: ['sent', 'sending', 'sends'], sent: ['send', 'sending', 'sends'],
  build: ['built', 'building', 'builds'], built: ['build', 'building', 'builds'],
  find: ['found', 'finding', 'finds'], found: ['find', 'finding', 'finds'],
  bring: ['brought', 'bringing', 'brings'], brought: ['bring', 'bringing', 'brings'],
  think: ['thought', 'thinking', 'thinks'], thought: ['think', 'thinking', 'thinks'],
  keep: ['kept', 'keeping', 'keeps'], kept: ['keep', 'keeping', 'keeps'],
  hold: ['held', 'holding', 'holds'], held: ['hold', 'holding', 'holds'],
  run: ['ran', 'running', 'runs'], ran: ['run', 'running', 'runs'],
  fall: ['fell', 'fallen', 'falling', 'falls'], fell: ['fall', 'fallen', 'falling', 'falls'], fallen: ['fall', 'fell', 'falling', 'falls'],
  rise: ['rose', 'risen', 'rising', 'rises'], rose: ['rise', 'risen', 'rising', 'rises'], risen: ['rise', 'rose', 'rising', 'rises'],
  write: ['wrote', 'written', 'writing', 'writes'], wrote: ['write', 'written', 'writing', 'writes'], written: ['write', 'wrote', 'writing', 'writes'],
  show: ['showed', 'shown', 'showing', 'shows'], shown: ['show', 'showed', 'showing', 'shows'],
  break: ['broke', 'broken', 'breaking', 'breaks'], broke: ['break', 'broken', 'breaking', 'breaks'], broken: ['break', 'broke', 'breaking', 'breaks'],
  choose: ['chose', 'chosen', 'choosing', 'chooses'], chose: ['choose', 'chosen', 'choosing', 'chooses'], chosen: ['choose', 'chose', 'choosing', 'chooses'],
  lead: ['led', 'leading', 'leads'], led: ['lead', 'leading', 'leads'],
  drive: ['drove', 'driven', 'driving', 'drives'], drove: ['drive', 'driven', 'driving', 'drives'], driven: ['drive', 'drove', 'driving', 'drives'],
  meet: ['met', 'meeting', 'meets'], met: ['meet', 'meeting', 'meets'],
  speak: ['spoke', 'spoken', 'speaking', 'speaks'], spoke: ['speak', 'spoken', 'speaking', 'speaks'], spoken: ['speak', 'spoke', 'speaking', 'speaks'],
  begin: ['began', 'begun', 'beginning', 'begins'], began: ['begin', 'begun', 'beginning', 'begins'], begun: ['begin', 'began', 'beginning', 'begins'],
};

/** Simple plural, verb endings and irregular lemma cross-links. */
export function stems(w0: string): string[] {
  const irr = IRREGULAR_VERBS[w0];
  const dictLemma = lookupLemma(w0);
  const dictInfl = lookupInflections(w0);
  const base = [w0, ...(irr ?? []), ...(dictLemma ? [dictLemma] : []), ...dictInfl];
  const expanded: string[] = [];
  for (const w of base) {
    const one = w.length > 4 && w.endsWith('s') && !w.endsWith('ss') ? [w, w.slice(0, -1)] : [w];
    expanded.push(...one.flatMap(endings));
  }
  return [...new Set(expanded)];
}
function endings(w: string): string[] {
  const out = [w];
  if (w.endsWith('ies')) out.push(w.slice(0, -3) + 'y');
  if (w.endsWith('es')) {
    const stem2 = w.slice(0, -2);
    if (/(?:[sxz]|ch|sh|[bcdfghjklmnpqrstvwxyz]o)$/.test(stem2)) out.push(stem2);
    out.push(w.slice(0, -1));
  } else if (w.endsWith('s') && !w.endsWith('ss')) {
    out.push(w.slice(0, -1));
  }
  if (w.endsWith('ed')) out.push(w.slice(0, -2), w.slice(0, -1));
  if (w.endsWith('ing')) out.push(w.slice(0, -3), w.slice(0, -3) + 'e');
  if (w.endsWith('ly')) out.push(w.slice(0, -2));
  if (w.endsWith('er')) out.push(w.slice(0, -2), w.slice(0, -1));
  if (w.endsWith('est')) out.push(w.slice(0, -3), w.slice(0, -2));
  return out;
}

function known(w: string, sets: ReadonlySet<string>[]): boolean {
  return stems(w).some(s => sets.some(set => set.has(s)));
}

/** Words of a heading or value: "annual_revenue_cr" gives annual, revenue, cr; "MonthlyIncome" gives monthly, income. */
export function wordsOf(text: string): string[] {
  return text.replace(/([a-z])([A-Z])/g, '$1 $2').toLowerCase().split(/[^a-z0-9]+/).filter(Boolean);
}

/**
 * Everyday and business phrasing said the one way the reader knows: "no. of orders" is "number of orders", "% of total sales" is "share of sales", AOV is average sales
 * per order, "made the most money" is the highest revenue. Words that are headings of the open data
 * (a column called "AOV") are left as typed.
 */
export function everydayPhrases(s: string, domain: ReadonlySet<string> = new Set()): string {
  const keep = (w: string) => domain.has(w.toLowerCase());
  return s
    .replace(/(^|[^\w])(?:no|nos|num|nbr|qty)\.?\s*of\b/gi, '$1number of')
    .replace(/(^|\s)#\s*of\b/gi, '$1number of')
    .replace(/(?:%|\b(?:percent(?:age)?|pct))\s+(?:of\s+)?(?:the\s+)?(?:grand\s+|overall\s+)?total\b/gi, 'share of')
    .replace(/\b(?:aov|atv|abv|avg\.?\s+order\s+value|average\s+(?:basket|ticket|bill|transaction)\s+(?:size|value)|avg\.?\s+(?:basket|ticket|bill|transaction)\s+(?:size|value))\b/gi, m => (keep(m) ? m : 'average order value'))
    .replace(/\b(?:made|earned|brought\s+in|generated|raked\s+in|makes|earns|generates|brings\s+in)\s+the\s+most\s+(?:money|cash|revenue|dough|moolah)\b/gi, 'had the most revenue')
    .replace(/\b(?:made|earned|brought\s+in|generated|makes|earns|generates|brings\s+in)\s+the\s+least\s+(?:money|cash|revenue)\b/gi, 'had the least revenue')
    .replace(/\b(?:most|max(?:imum)?)\s+money\b/gi, 'most revenue')
    .replace(/\b(?:least|min(?:imum)?)\s+money\b/gi, 'least revenue');
}

export interface Tidied {
  /** the sentence as MeeBI reads it */
  text: string;
  /** misspellings put right, as [typed, meant] */
  fixes: [string, string][];
}

/**
 * Tidy a sentence before it is read: spell out short forms, turn number words into numbers, drop
 * polite openers and put misspellings right. `domain` holds the words of the open data (headings,
 * sheet names, values): they are trusted as typed, and are where a misspelling is looked for first.
 */
export function tidyQuestion(sentence: string, domain: ReadonlySet<string> = new Set()): Tidied {
  const fixes: [string, string][] = [];
  let s = sentence.replace(/[‘’ʼ]/g, "'").replace(/[“”]/g, '"').replace(/\s+/g, ' ').trim();
  // the opener can repeat ("hey, can you please tell me ...")
  for (let k = 0; k < 3; k++) { const t = s.replace(OPENERS, ''); if (t === s || !t.trim()) break; s = t; }
  s = everydayPhrases(s, domain);
  // "top five", "bottom three", "ten companies": counts as numbers ("which one" stays words)
  const nw = Object.keys(NUMBER_WORDS).join('|');
  s = s.replace(new RegExp(`\\b(top|bottom|first|last|best|worst|highest|lowest|biggest|smallest|largest|leading|least|most)\\s+(${nw})\\b`, 'gi'), (_, a: string, b: string) => `${a} ${NUMBER_WORDS[b.toLowerCase()]}`)
    .replace(new RegExp(`\\b(${nw.replace('one|', '')})\\s+(?=[a-z]+s\\b)`, 'gi'), (_, b: string) => `${NUMBER_WORDS[b.toLowerCase()]} `);
  const parts = s.split(/(\s+)/);
  const out: string[] = [];
  for (const part of parts) {
    if (!part || /^\s+$/.test(part)) { out.push(part); continue; }
    // keep punctuation that hangs on the word ("indstry?" stays a question)
    const m = /^([("'[]*)(.*?)([)"'\],.?!:;]*)$/.exec(part)!;
    const [, pre, core, post] = m;
    const low = core.toLowerCase();
    if (!core) { out.push(part); continue; }
    if (CONTRACTIONS[low]) { out.push(pre + CONTRACTIONS[low] + post); continue; }
    if (CHAT[low] && !(CHAT_IF_UNUSED.has(low) && domain.has(low))) { out.push(pre + CHAT[low] + post); continue; }
    // only plain words are spell-checked: numbers, codes (A12), dates and capitalised abbreviations are left alone
    if (!/^[a-z]+$/i.test(core) || (core.length <= 4 && core === core.toUpperCase())) { out.push(part); continue; }
    if (known(low, [domain, VOCAB, DICT])) { out.push(part); continue; }
    const fix = nearest(low, domain) ?? nearest(low, VOCAB) ?? nearestDict(low) ?? swappedShort(low);
    if (fix && fix !== low) {
      fixes.push([core, fix]);
      out.push(pre + (core[0] === core[0].toUpperCase() && core.slice(1) === core.slice(1).toLowerCase() ? fix[0].toUpperCase() + fix.slice(1) : fix) + post);
    } else out.push(part);
  }
  return { text: out.join('').replace(/\s+/g, ' ').trim(), fixes };
}

// ── meaning words ─────────────────────────────────────────────────────────

/** Words asking for the smallest: "least", "lowest", "worst", "fewest", "cheapest"… */
export const LOW_WORDS = /\b(least|lowest|smallest|minimum|min|fewest|fewer|less|worst|bottom|poorest|weakest|cheapest|tiniest|slowest|lightest|shortest|lowest[\s-]*(?:earning|paid|selling|performing|grossing)|least[\s-]*(?:earning|paid|selling|performing))\b/;
/** Words asking for the biggest: "most", "highest", "top", "best", "richest"… */
export const HIGH_WORDS = /\b(most|highest|biggest|largest|maximum|max|top|best|greatest|leading|richest|strongest|wealthiest|costliest|dearest|fastest|heaviest|longest|more|higher|bigger|larger|major|dominant|number\s*one|no\s*1)\b/;
