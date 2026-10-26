// Finding the table, column or measure a request names, the careful way:
//
//   1. the exact name;
//   2. a name the object had before it was renamed (an alias);
//   3. the same name with case, spaces, underscores and punctuation ignored ("units shipped" = units_shipped);
//   4. the same words in another order or form ("warehouses" = warehouse, "Readmitted" ~ "readmission");
//   5. some of the words, or a near spelling, only as candidates;
//   6. words that mean the same in the dictionary, only as candidates, never as a silent match.
//
// Each candidate carries how it matched and a confidence. A name is resolved on its own only when
// one candidate is clearly the one; otherwise the caller asks which was meant. Nothing here knows
// any particular file: it reads the names it is given.

import { areSynonyms } from './dictionary';

export type MatchTier = 'exact' | 'alias' | 'normalized' | 'sameWords' | 'containsAll' | 'someWords' | 'spelling' | 'synonym';

export interface NamedObject { name: string; kind: 'table' | 'column' | 'measure'; table?: string; aliases?: string[] }

export interface Candidate extends NamedObject { tier: MatchTier; score: number; why: string }

export interface Resolution {
  phrase: string;
  /** set only when one candidate is clearly the one meant */
  match?: Candidate;
  /** every plausible candidate, best first */
  candidates: Candidate[];
  /** two or more candidates fit about as well: ask */
  ambiguous: boolean;
  /** nothing fits */
  missing: boolean;
}

/** case, spaces and punctuation ignored */
export const squash = (s: string) => s.toLowerCase().replace(/[^a-z0-9%]+/g, '');
const STOP = new Set(['the', 'a', 'an', 'of', 'per', 'by', 'in', 'on', 'for', 'and', 'to', 'my', 'our', 'total', 'sum', 'count', 'number', 'no', 'amount', 'value']);
/** words of a name: camelCase and snake_case split, small words dropped */
export function wordsOf(s: string): string[] {
  return s.replace(/([a-z])([A-Z])/g, '$1 $2').replace(/([A-Z]+)([A-Z][a-z])/g, '$1 $2').toLowerCase().split(/[^a-z0-9%]+/).filter(w => w && !STOP.has(w));
}
/** a rough stem: plural and verb endings off, so "warehouses" meets "warehouse" and "readmitted" meets "readmission" */
export function stemOf(w: string): string {
  let s = w.toLowerCase();
  // the Latin "-mit" verbs: admitted / admission / admit, submitted / submission, permitted / permission
  s = s.replace(/mi(?:tted|tting|ssions?|ts?)$/, 'mit');
  if (s.length > 4) s = s.replace(/(?:ies)$/, 'y').replace(/(?:sses)$/, 'ss').replace(/(?:ses|xes|zes|ches|shes)$/, m => m.slice(0, -2)).replace(/(?<!s)s$/, '');
  if (s.length > 6) s = s.replace(/(?:ations?|itions?|ments?|ness|ings?|ions?|ed|er|ers|ly)$/, '');
  return s;
}
/** two words are the same word in another form when they share a long enough start */
export function sameWord(a: string, b: string): boolean {
  if (a === b) return true;
  const x = stemOf(a), y = stemOf(b);
  if (x === y) return true;
  const n = Math.min(x.length, y.length);
  if (n < 4) return false;
  let k = 0;
  while (k < n && x[k] === y[k]) k++;
  // "readmission" / "readmitted" share "readmi": a common start of 5 or more letters and most of the shorter word
  return k >= 5 && k >= n * 0.7;
}

function editDistance(a: string, b: string): number {
  if (Math.abs(a.length - b.length) > 2) return 3;
  const d = Array.from({ length: a.length + 1 }, (_, i) => [i, ...Array(b.length).fill(0)]);
  for (let j = 1; j <= b.length; j++) d[0][j] = j;
  for (let i = 1; i <= a.length; i++) for (let j = 1; j <= b.length; j++) d[i][j] = Math.min(d[i - 1][j] + 1, d[i][j - 1] + 1, d[i - 1][j - 1] + (a[i - 1] === b[j - 1] ? 0 : 1));
  return d[a.length][b.length];
}

/** How a phrase matches one name, or null when it does not. */
export function matchName(phrase: string, obj: NamedObject): Candidate | null {
  const p = phrase.trim();
  if (!p) return null;
  if (obj.name === p) return { ...obj, tier: 'exact', score: 1, why: 'the exact name' };
  const alias = obj.aliases?.find(a => a === p || squash(a) === squash(p));
  if (alias) return { ...obj, tier: 'alias', score: 0.97, why: `its former name "${alias}"` };
  if (squash(obj.name) && squash(obj.name) === squash(p)) return { ...obj, tier: 'normalized', score: 0.95, why: 'the same name, with case, spaces or punctuation ignored' };
  const pw = wordsOf(p), nw = wordsOf(obj.name);
  if (!pw.length || !nw.length) return null;
  const inName = pw.filter(w => nw.some(x => sameWord(w, x)));
  const inPhrase = nw.filter(x => pw.some(w => sameWord(w, x)));
  if (inName.length === pw.length && inPhrase.length === nw.length) return { ...obj, tier: 'sameWords', score: 0.9, why: 'the same words' };
  if (inName.length === pw.length) return { ...obj, tier: 'containsAll', score: 0.62 + 0.2 * (inPhrase.length / nw.length), why: `every word of "${p}" is in its name` };
  if (inName.length) return { ...obj, tier: 'someWords', score: 0.25 + 0.3 * (inName.length / pw.length) * (inPhrase.length / nw.length), why: `it shares ${inName.map(w => `"${w}"`).join(', ')}` };
  const sp = squash(p), sn = squash(obj.name);
  if (sp.length >= 5 && editDistance(sp, sn) <= (sp.length >= 8 ? 2 : 1)) return { ...obj, tier: 'spelling', score: 0.6, why: 'a near spelling' };
  const syn = pw.some(w => nw.some(x => areSynonyms(w, x)));
  if (syn) return { ...obj, tier: 'synonym', score: 0.35, why: 'a word with a similar meaning' };
  return null;
}

/**
 * Resolve a phrase against the objects. A candidate is taken on its own only when it is an exact,
 * alias, normalised or same-words match and no other candidate is as good.
 */
export function resolveName(phrase: string, objects: NamedObject[]): Resolution {
  const candidates = objects.map(o => matchName(phrase, o)).filter((c): c is Candidate => !!c).sort((a, b) => b.score - a.score);
  const [top, next] = candidates;
  const strong = (c?: Candidate) => !!c && c.score >= 0.9;
  let match: Candidate | undefined;
  if (strong(top) && !(next && next.score >= top.score - 0.02 && strong(next))) match = top;
  // one candidate holding every word, far ahead of the rest ("units" -> units_shipped when unit_cost holds only "unit"... both do; then ask)
  else if (top && top.tier === 'containsAll' && (!next || next.score < top.score - 0.2)) match = top;
  const plausible = candidates.filter(c => c.score >= 0.3);
  return { phrase, match, candidates: plausible, ambiguous: !match && plausible.length >= 2, missing: !plausible.length };
}
