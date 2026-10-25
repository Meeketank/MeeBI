// Short forms in headings, spelled out. Real workbooks are full of them:
// "Base O/s - Rs.", "Int Pmt link", "Ty. Security", "Qty", "YTD", and of
// misspellings like "Exchage" or "Currecy". Each heading is read two ways:
//   1. the usual business short forms (O/s is outstanding, Pmt is payment), and
//   2. what the workbook itself teaches: a short word that starts, or is the
//      skeleton of, a longer word used elsewhere in the same file ("Int" next to
//      "Interest terms"), the first letters of a name used in the file, and the
//      dictionary spelling of a misspelt word.
// Nothing here knows about any one file: every reading comes from these rules
// and from the words of the workbook being read.

import { isEnglishWord, dictionarySpelling, wordRank } from './english';
import { SHORT_FORM_LIST } from './shortFormList';

/** Everyday business, finance, tax and HR short forms, with every common meaning (see shortFormList.ts). */
export const COMMON: Record<string, string[]> = (() => {
  const out: Record<string, string[]> = {};
  for (const line of SHORT_FORM_LIST.split('\n')) {
    const m = /^([a-z0-9/&]+)=(.+)$/.exec(line.trim());
    if (!m) continue;
    const list = out[m[1]] ??= [];
    for (const meaning of m[2].split('|').map(x => x.trim()).filter(Boolean)) if (!list.includes(meaning)) list.push(meaning);
  }
  return out;
})();

/** Short forms that are also everyday words: only spelled out when written with a full stop or a slash. */
const WORD_LIKE = new Set(['no', 'cat', 'act', 'var', 'min', 'max', 'mat', 'tax', 'cost', 'mon', 'ann', 'dom', 'reg', 'disc', 'prof', 'mob', 'sec', 'est', 'cum', 'dist', 'st', 'ty', 'co', 'inc', 'int', 'cur', 'tenor', 'ref', 'val', 'vol', 'exp']);

/** A short form that is also an everyday word ("cat", "act", "min") is only spelled out when written with a full stop, a slash or in capitals. */
function looksLikeWord(w: string): boolean {
  return WORD_LIKE.has(w) || (isEnglishWord(w) && wordRank(w) !== undefined && wordRank(w)! < 5000);
}

/** The words of a heading, keeping short forms written with a slash (O/s, A/c, P&L) whole. */
export function headingTokens(h: string): { word: string; dotted: boolean; caps: boolean }[] {
  const s = h.replace(/([a-z])([A-Z][a-z])/g, '$1 $2').replace(/_/g, ' ');
  const out: { word: string; dotted: boolean; caps: boolean }[] = [];
  // "p.a." and "w.e.f." are one short form written with dots
  for (const m of s.matchAll(/([A-Za-z](?:\.[A-Za-z])+|[A-Za-z]\/[A-Za-z]{1,2}|[A-Za-z]&[A-Za-z]|[A-Za-z]+|\d+)(\.)?/g)) {
    const dots = m[1].includes('.');
    const raw = m[1].replace(/\./g, '');
    out.push({ word: raw.toLowerCase(), dotted: !!m[2] || dots || m[1].includes('/'), caps: raw.length > 1 && raw === raw.toUpperCase() });
  }
  return out;
}

export interface ShortFormBook { learned: Map<string, string> }

const plainWords = (s: string) => s.replace(/([a-z])([A-Z])/g, '$1 $2').toLowerCase().split(/[^a-z]+/).filter(Boolean);

/** True when every letter of `short` appears in `long`, in order, starting with the same letter ("pmt" in payment). */
function skeletonOf(short: string, long: string): boolean {
  if (short[0] !== long[0] || long.length < short.length + 2) return false;
  let j = 1;
  for (let i = 1; i < long.length && j < short.length; i++) if (long[i] === short[j]) j++;
  return j === short.length;
}

/**
 * What the workbook's own words say its short forms mean. `texts` are its
 * headings and the names used in its text columns.
 */
export function learnShortForms(texts: Iterable<string>): ShortFormBook {
  const vocab = new Map<string, number>();
  const phrases = new Set<string>();
  const tokens = new Set<string>();
  for (const t of texts) {
    if (!t || t.length > 120) continue;
    const ws = plainWords(t);
    for (const w of ws) vocab.set(w, (vocab.get(w) ?? 0) + 1);
    // a word written in capitals (IFRIC, WAIR) is an acronym, not a misspelling
    for (const tk of headingTokens(t)) if (!tk.caps || tk.word.length < 5) tokens.add(tk.word);
    // names of two to five words, for initials ("Corporate Guarantee" for CG)
    const named = ws.filter(w => !/^(of|the|and|for|in|on|at|to|a|an|by)$/.test(w));
    if (named.length >= 2 && named.length <= 5) phrases.add(named.join(' '));
  }
  const learned = new Map<string, string>();
  const longWords = [...vocab.keys()].filter(w => w.length >= 5 && isEnglishWord(w));
  for (const tk of tokens) {
    if ((COMMON[tk] && !WORD_LIKE.has(tk)) || tk.length < 2 || /\d/.test(tk) || tk.includes('/') || tk.includes('&')) continue;
    if (tk.length >= 5) {
      // a misspelt word, put right by the dictionary ("Exchage" → exchange)
      // (a letter left out, as typos usually are, never a word made shorter)
      const fix = dictionarySpelling(tk);
      if (fix && fix.length > tk.length) learned.set(tk, fix);
      continue;
    }
    if (isEnglishWord(tk) && tk.length > 3) continue;
    // a word of the file that this one starts, or is the skeleton of
    const pre = tk.length >= 3 ? longWords.filter(w => w.startsWith(tk)) : [];
    const skel = pre.length ? [] : tk.length >= 3 && !isEnglishWord(tk) ? longWords.filter(w => skeletonOf(tk, w)) : [];
    const cands = pre.length ? pre : skel;
    if (cands.length === 1 || (cands.length > 1 && cands.length <= 3 && sameStem(cands))) { learned.set(tk, cands.sort((a, b) => a.length - b.length)[0]); continue; }
    // a few candidates: the everyday word among them ("interest" over a rare spelling like "intrest")
    if (cands.length > 1 && cands.length <= 4) {
      const ranked = cands.filter(w => wordRank(w) !== undefined).sort((a, b) => wordRank(a)! - wordRank(b)!);
      if (ranked.length === 1 || (ranked.length > 1 && wordRank(ranked[1])! > wordRank(ranked[0])! * 4)) { learned.set(tk, ranked[0]); continue; }
    }
    // the first letters of a name used in the file
    if (tk.length >= 2 && tk.length <= 5 && !isEnglishWord(tk)) {
      const hits = [...phrases].filter(p => p.split(' ').map(w => w[0]).join('') === tk);
      if (hits.length === 1) learned.set(tk, hits[0]);
    }
  }
  return { learned };
}

const sameStem = (ws: string[]) => { const s = ws.map(w => w.slice(0, Math.min(...ws.map(x => x.length)) - 1)); return new Set(s).size === 1; };

/**
 * A heading in plain words, one reading per meaning of its short forms, or
 * none when it has no short forms ("Base O/s - Rs." → base outstanding rupees).
 */
export function spellOutHeading(h: string, book?: ShortFormBook): string[][] {
  const toks = headingTokens(h);
  let any = false;
  const options = toks.map(({ word, dotted, caps }) => {
    const common = COMMON[word];
    if (common && !(common.length === 1 && common[0] === word) && (dotted || caps || word.length <= 2 || !looksLikeWord(word))) { any = true; return common; }
    const learnt = book?.learned.get(word);
    if (learnt && learnt !== word) { any = true; return [learnt]; }
    return [word];
  });
  if (!any) return [];
  const most = Math.max(...options.map(o => o.length));
  const out: string[][] = [];
  for (let k = 0; k < most; k++) {
    const words = options.flatMap(o => (o[k] ?? o[0]).split(' '));
    if (!out.some(x => x.join(' ') === words.join(' '))) out.push(words);
  }
  return out;
}

/** Spelled-out meaning (as words) → the short forms people type for it, for short forms that are no everyday word. */
let reverse: Map<string, string[]> | null = null;
function reverseIndex(): Map<string, string[]> {
  if (reverse) return reverse;
  reverse = new Map();
  for (const [short, meanings] of Object.entries(COMMON)) {
    if (!/^[a-z][a-z0-9]+$/.test(short) || looksLikeWord(short)) continue;
    for (const m of meanings) {
      if (m === short) continue;
      const l = reverse.get(m) ?? reverse.set(m, []).get(m)!;
      if (!l.includes(short)) l.push(short);
    }
  }
  return reverse;
}

/**
 * A spelled-out heading said with short forms, the way people type questions:
 * "Goods and Services Tax Amount" → gst amount, "Sales Year to Date" → sales ytd.
 * A few readings at most; none when the heading has nothing to shorten.
 */
export function shortenHeading(h: string, limit = 6): string[][] {
  const words = h.replace(/([a-z])([A-Z])/g, '$1 $2').toLowerCase().split(/[^a-z0-9]+/).filter(Boolean);
  if (!words.length) return [];
  const idx = reverseIndex();
  const out: string[][] = [];
  // longest meanings first, so "year to date" becomes ytd rather than "yr to date"
  for (let n = Math.min(8, words.length); n >= 1 && out.length < limit; n--) {
    for (let i = 0; i + n <= words.length && out.length < limit; i++) {
      const shorts = idx.get(words.slice(i, i + n).join(' '));
      if (!shorts) continue;
      for (const s of shorts.slice(0, 2)) {
        const alt = [...words.slice(0, i), s, ...words.slice(i + n)];
        if (!out.some(x => x.join(' ') === alt.join(' '))) out.push(alt);
        if (out.length >= limit) break;
      }
    }
  }
  return out;
}

/** Short forms for a whole phrase inside a heading ("gst" for Goods and Services Tax Amount), said on their own. */
export function headingShortNames(h: string): string[] {
  const words = h.replace(/([a-z])([A-Z])/g, '$1 $2').toLowerCase().split(/[^a-z0-9]+/).filter(Boolean);
  const idx = reverseIndex();
  const out: string[] = [];
  for (let n = Math.min(8, words.length); n >= 2; n--) {
    for (let i = 0; i + n <= words.length; i++) {
      for (const s of idx.get(words.slice(i, i + n).join(' ')) ?? []) if (!out.includes(s)) out.push(s);
    }
  }
  return out;
}
