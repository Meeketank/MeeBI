
interface Lexicon {
  antonyms: Record<string, string[]>;
  lemmas: Record<string, string>;
  inflections: Record<string, string[]>;
  synonyms: Record<string, string[]>;
}

// built on first use: parsing the 7 MB lexicon at start-up held the main thread before the first screen
let lexiconRaw: string | undefined;
let lexiconLoad: Promise<void> | undefined;
/** Fetches the 7 MB lexicon (its own chunk) once. main.tsx calls it when the page is idle; Ask waits on it; word lookups before then find nothing. */
export const loadLexicon = (): Promise<void> => (lexiconLoad ??= import('./words/lexicon.json?raw').then(m => { lexiconRaw = m.default as string; }, () => { lexiconLoad = undefined; }));
let built: { antonyms: Map<string, string[]>; lemmas: Map<string, string>; inflections: Map<string, string[]>; synonyms: Map<string, string[]> } | undefined;
const EMPTY = { antonyms: new Map<string, string[]>(), lemmas: new Map<string, string>(), inflections: new Map<string, string[]>(), synonyms: new Map<string, string[]>() };
function maps() {
  if (built) return built;
  if (lexiconRaw === undefined) return EMPTY;
  const lexicon: Lexicon = JSON.parse(lexiconRaw);
  const lower = (r: Record<string, string[]>) => new Map(Object.entries(r).map(([k, v]) => [k.toLowerCase(), v.map(w => w.toLowerCase())] as [string, string[]]));
  return (built = {
    antonyms: lower(lexicon.antonyms), inflections: lower(lexicon.inflections), synonyms: lower(lexicon.synonyms),
    lemmas: new Map(Object.entries(lexicon.lemmas).map(([k, v]) => [k.toLowerCase(), v.toLowerCase()] as [string, string])),
  });
}

/** Base lemma of an inflected word (past tense, participle, progressive, plural). */
export function lookupLemma(word: string): string | undefined {
  const low = word.toLowerCase().trim();
  return maps().lemmas.get(low);
}

/** All inflected forms (past, present, participle, plural) of a base lemma. */
export function lookupInflections(word: string): string[] {
  const low = word.toLowerCase().trim();
  const lemma = maps().lemmas.get(low) ?? low;
  const direct = maps().inflections.get(lemma) ?? [];
  return [lemma, ...direct];
}

/** Negations, opposites, and antonyms of a word. */
export function lookupAntonyms(word: string): string[] {
  const low = word.toLowerCase().trim();
  const direct = maps().antonyms.get(low) ?? [];
  const lemma = maps().lemmas.get(low);
  const viaLemma = lemma ? maps().antonyms.get(lemma) ?? [] : [];
  return [...new Set([...direct, ...viaLemma])];
}

/** Synonyms of a word from the full English lexicon. */
export function lookupSynonyms(word: string): string[] {
  const low = word.toLowerCase().trim();
  const direct = maps().synonyms.get(low) ?? [];
  const lemma = maps().lemmas.get(low);
  const viaLemma = lemma ? maps().synonyms.get(lemma) ?? [] : [];
  return [...new Set([...direct, ...viaLemma])];
}

/** Returns all related forms: base lemma, tenses, inflections, and synonyms. */
export function stemsAndForms(word: string): string[] {
  const low = word.toLowerCase().trim();
  const lemma = maps().lemmas.get(low) ?? low;
  const infl = maps().inflections.get(lemma) ?? [];
  const directInfl = maps().inflections.get(low) ?? [];
  return [...new Set([low, lemma, ...infl, ...directInfl])];
}

export const COMMON_DOMAIN_SYNSETS: string[][] = [
  ['attrition', 'attrited', 'turnover', 'leavers', 'leaver', 'leave', 'leaves', 'leaving', 'exits', 'exit', 'exited', 'exiting', 'resignations', 'resignation', 'resigns', 'resign', 'resigned', 'resigning', 'quits', 'quit', 'quitting', 'churn', 'churned', 'churning', 'left', 'separated', 'separating', 'separation', 'separations', 'terminated', 'terminating', 'termination', 'terminations', 'departed', 'departing', 'departure', 'departures', 'depart', 'departs', 'former', 'walked out'],
  ['hire', 'hires', 'hired', 'hiring', 'join', 'joins', 'joined', 'joining', 'onboard', 'onboarded', 'onboarding', 'recruit', 'recruited', 'recruiting', 'start', 'started', 'starting'],
  ['order', 'orders', 'ordered', 'ordering', 'placed', 'placing', 'booked', 'booking', 'purchase', 'purchased', 'purchasing', 'buy', 'bought'],
  ['ship', 'shipped', 'shipping', 'ships', 'deliver', 'delivered', 'delivering', 'delivery', 'dispatch', 'dispatched', 'dispatching'],
  ['pay', 'paid', 'paying', 'payment', 'salary', 'compensation', 'wage', 'wages', 'earnings'],
  ['close', 'closed', 'closing', 'resolve', 'resolved', 'resolving', 'finish', 'finished', 'complete', 'completed'],
  ['create', 'created', 'creating', 'open', 'opened', 'opening', 'initiate', 'initiated'],
  ['approve', 'approved', 'approving', 'accept', 'accepted', 'accepting'],
  ['reject', 'rejected', 'rejecting', 'decline', 'declined', 'declining', 'deny', 'denied'],
  ['default', 'defaulted', 'defaulting', 'delinquent', 'overdue', 'unpaid'],
  ['sales', 'revenue', 'revenues', 'turnover', 'billings', 'income', 'takings'],
  ['customer', 'customers', 'client', 'clients', 'buyer', 'buyers', 'shopper', 'shoppers'],
  ['product', 'products', 'item', 'items', 'sku', 'skus', 'merchandise', 'goods'],
];

const domainSynonymGroups: Set<string>[] = COMMON_DOMAIN_SYNSETS.map(g => new Set(g.map(w => w.toLowerCase().trim())));
export function registerDomainSynonyms(groups: string[][]) {
  for (const g of groups) {
    const s = new Set(g.map(w => w.toLowerCase().trim()));
    domainSynonymGroups.push(s);
  }
}

const BROAD_UTILITY_WORDS = new Set([
  'put', 'set', 'place', 'take', 'make', 'do', 'go', 'get', 'give', 'have', 'run', 'see', 'come', 'move', 'turn', 'keep', 'hold', 'bring', 'travel', 'pass', 'lay', 'lead'
]);

/** Check if two words are synonyms of each other. */
export function areSynonyms(w1: string, w2: string): boolean {
  const a = w1.toLowerCase().trim();
  const b = w2.toLowerCase().trim();
  if (a === b) return true;
  const lemmaA = lookupLemma(a) ?? a;
  const lemmaB = lookupLemma(b) ?? b;
  if (lemmaA === lemmaB) return true;

  for (const grp of domainSynonymGroups) {
    if ((grp.has(a) || grp.has(lemmaA)) && (grp.has(b) || grp.has(lemmaB))) return true;
  }

  const synsA = lookupSynonyms(a);
  if (!BROAD_UTILITY_WORDS.has(b) && !BROAD_UTILITY_WORDS.has(lemmaB) && (synsA.includes(b) || synsA.includes(lemmaB))) return true;
  const synsB = lookupSynonyms(b);
  if (!BROAD_UTILITY_WORDS.has(a) && !BROAD_UTILITY_WORDS.has(lemmaA) && (synsB.includes(a) || synsB.includes(lemmaA))) return true;
  for (const s of synsA) {
    if (BROAD_UTILITY_WORDS.has(s)) continue;
    if (synsB.includes(s)) return true;
  }
  return false;
}

/** Check if two words are antonyms / negations of each other. */
export function areAntonyms(w1: string, w2: string): boolean {
  const a = w1.toLowerCase().trim();
  const b = w2.toLowerCase().trim();
  if (a === b) return false;
  const lemmaA = lookupLemma(a) ?? a;
  const lemmaB = lookupLemma(b) ?? b;
  const antsA = lookupAntonyms(a);
  if (antsA.includes(b) || antsA.includes(lemmaB)) return true;
  const antsB = lookupAntonyms(b);
  if (antsB.includes(a) || antsB.includes(lemmaA)) return true;
  const synsB = lookupSynonyms(b);
  for (const ant of antsA) {
    if (synsB.includes(ant)) return true;
  }
  const synsA = lookupSynonyms(a);
  for (const ant of antsB) {
    if (synsA.includes(ant)) return true;
  }
  return false;
}
