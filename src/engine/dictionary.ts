import lexiconRaw from './words/lexicon.json?raw';

interface Lexicon {
  antonyms: Record<string, string[]>;
  lemmas: Record<string, string>;
  inflections: Record<string, string[]>;
  synonyms: Record<string, string[]>;
}

const lexicon: Lexicon = typeof lexiconRaw === 'string' ? JSON.parse(lexiconRaw) : (lexiconRaw as unknown as Lexicon);

const antonymsMap = new Map<string, string[]>();
for (const [k, v] of Object.entries(lexicon.antonyms)) {
  antonymsMap.set(k.toLowerCase(), v.map(w => w.toLowerCase()));
}

const lemmasMap = new Map<string, string>();
for (const [k, v] of Object.entries(lexicon.lemmas)) {
  lemmasMap.set(k.toLowerCase(), v.toLowerCase());
}

const inflectionsMap = new Map<string, string[]>();
for (const [k, v] of Object.entries(lexicon.inflections)) {
  inflectionsMap.set(k.toLowerCase(), v.map(w => w.toLowerCase()));
}

const synonymsMap = new Map<string, string[]>();
for (const [k, v] of Object.entries(lexicon.synonyms)) {
  synonymsMap.set(k.toLowerCase(), v.map(w => w.toLowerCase()));
}

/** Base lemma of an inflected word (past tense, participle, progressive, plural). */
export function lookupLemma(word: string): string | undefined {
  const low = word.toLowerCase().trim();
  return lemmasMap.get(low);
}

/** All inflected forms (past, present, participle, plural) of a base lemma. */
export function lookupInflections(word: string): string[] {
  const low = word.toLowerCase().trim();
  const lemma = lemmasMap.get(low) ?? low;
  const direct = inflectionsMap.get(lemma) ?? [];
  return [lemma, ...direct];
}

/** Negations, opposites, and antonyms of a word. */
export function lookupAntonyms(word: string): string[] {
  const low = word.toLowerCase().trim();
  const direct = antonymsMap.get(low) ?? [];
  const lemma = lemmasMap.get(low);
  const viaLemma = lemma ? antonymsMap.get(lemma) ?? [] : [];
  return [...new Set([...direct, ...viaLemma])];
}

/** Synonyms of a word from the full English lexicon. */
export function lookupSynonyms(word: string): string[] {
  const low = word.toLowerCase().trim();
  const direct = synonymsMap.get(low) ?? [];
  const lemma = lemmasMap.get(low);
  const viaLemma = lemma ? synonymsMap.get(lemma) ?? [] : [];
  return [...new Set([...direct, ...viaLemma])];
}

/** Returns all related forms: base lemma, tenses, inflections, and synonyms. */
export function stemsAndForms(word: string): string[] {
  const low = word.toLowerCase().trim();
  const lemma = lemmasMap.get(low) ?? low;
  const infl = inflectionsMap.get(lemma) ?? [];
  const directInfl = inflectionsMap.get(low) ?? [];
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
