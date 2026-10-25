// Tie-aware ranking for written insights. Before a sentence calls something "highest",
// "next" or "smallest", the values are grouped so equal values share a rank: five names
// that each appear once are a five-way tie, not a ranking.

export interface RankItem { label: string; value: number }

/** Two numbers count as equal when they agree to about nine significant figures (sums of decimals drift). */
export function sameValue(a: number, b: number): boolean {
  if (a === b) return true;
  const scale = Math.max(Math.abs(a), Math.abs(b), 1e-12);
  return Math.abs(a - b) / scale < 1e-9;
}

/** Items sorted from highest to lowest, with equal values grouped together. */
export function rankGroups<T extends RankItem>(items: T[]): T[][] {
  const sorted = items.filter(i => isFinite(i.value)).sort((x, y) => y.value - x.value);
  const groups: T[][] = [];
  for (const it of sorted) {
    const last = groups[groups.length - 1];
    if (last && sameValue(last[0].value, it.value)) last.push(it);
    else groups.push([it]);
  }
  return groups;
}

/** True when there are at least two items and every one has the same value. */
export function allTied(items: RankItem[]): boolean {
  const g = rankGroups(items);
  return g.length === 1 && g[0].length > 1;
}

const WORDS = ['zero', 'one', 'two', 'three', 'four', 'five', 'six', 'seven', 'eight', 'nine', 'ten', 'eleven', 'twelve'];
export const countWord = (n: number) => (n >= 0 && n < WORDS.length ? WORDS[n] : n.toLocaleString('en-US'));

/** "A", "A and B", "A, B and C", or "A, B, C and 4 others" past `max`. */
export function listNames(labels: string[], max = 4): string {
  if (labels.length <= 1) return labels[0] ?? '';
  if (labels.length > max) return `${labels.slice(0, max - 1).join(', ')} and ${labels.length - (max - 1)} others`;
  return `${labels.slice(0, -1).join(', ')} and ${labels[labels.length - 1]}`;
}

export interface RankSummary<T extends RankItem> {
  groups: T[][];
  /** every item has the same value (and there are at least two) */
  allTied: boolean;
  top: T[];
  /** the group after the top one, if any */
  second?: T[];
  /** the lowest group, only when it differs from the top */
  bottom?: T[];
}

export function summarizeRanking<T extends RankItem>(items: T[]): RankSummary<T> {
  const groups = rankGroups(items);
  const top = groups[0] ?? [];
  return {
    groups,
    allTied: groups.length === 1 && top.length > 1,
    top,
    second: groups[1],
    bottom: groups.length > 1 ? groups[groups.length - 1] : undefined,
  };
}

/**
 * "A is highest at 9 and C is lowest at 2", "A and B are tied highest at 9, and C is lowest at 2",
 * or "All four are tied at 5" — never names a single leader when values are equal.
 */
export function highLowSentence(items: RankItem[], show: (v: number) => string, words: { high?: string; low?: string; noun?: string } = {}): string {
  const high = words.high ?? 'highest', low = words.low ?? 'lowest';
  const s = summarizeRanking(items);
  if (!s.top.length) return '';
  if (s.groups.length === 1) {
    if (s.top.length === 1) return `${s.top[0].label} is ${show(s.top[0].value)}`;
    return `all ${countWord(s.top.length)}${words.noun ? ` ${words.noun}` : ''} are tied at ${show(s.top[0].value)}, so none is ${high} or ${low}`;
  }
  const part = (g: RankItem[], word: string) => (g.length === 1 ? `${g[0].label} is ${word} at ${show(g[0].value)}` : `${listNames(g.map(i => i.label))} are tied ${word} at ${show(g[0].value)}`);
  return `${part(s.top, high)}, and ${part(s.bottom!, low)}`;
}

// ── checking a written sentence against the numbers ─────────────────────────

const esc = (s: string) => s.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
const HIGH = /^(?:is|are)\s+(?:the\s+)?(?:highest|largest|biggest|leading|top|most)\b|^leads\b/i;
const LOW = /^(?:is|are)\s+(?:the\s+)?(?:lowest|smallest|least|bottom)\b/i;

/**
 * Problems with the ranking words in `text` given the real values: a label called highest,
 * leading or smallest that is not alone in (or part of a stated tie for) that place, a
 * "next is" that skips a tie, or any ranking word at all when every value is equal.
 * An empty list means the sentence agrees with the numbers.
 */
export function rankingProblems(text: string, items: RankItem[]): string[] {
  const s = summarizeRanking(items);
  const out: string[] = [];
  if (!s.groups.length) return out;
  const topSet = new Set(s.top.map(i => i.label)), lowSet = new Set((s.bottom ?? []).map(i => i.label));
  for (const it of items) {
    const re = new RegExp(`(^|[^\\w])${esc(it.label)}(?![\\w])\\s+((?:is|are|leads)[^.;,]*)`, 'gi');
    let m: RegExpExecArray | null;
    while ((m = re.exec(text))) {
      const rest = m[2];
      const tied = /\btied\b/i.test(rest);
      if (HIGH.test(rest)) {
        if (s.allTied) out.push(`${it.label} is called ${rest.split(/\s+/)[0] === 'leads' ? 'leading' : 'highest'} but every value is equal`);
        else if (!topSet.has(it.label)) out.push(`${it.label} is called highest but is not`);
        else if (s.top.length > 1 && !tied) out.push(`${it.label} is called highest but is tied with ${s.top.length - 1} other(s)`);
      } else if (LOW.test(rest)) {
        if (s.allTied) out.push(`${it.label} is called lowest but every value is equal`);
        else if (!lowSet.has(it.label)) out.push(`${it.label} is called lowest but is not`);
        else if (s.bottom!.length > 1 && !tied) out.push(`${it.label} is called lowest but is tied with ${s.bottom!.length - 1} other(s)`);
      }
    }
    const next = new RegExp(`\\bnext (?:is|are)\\s+${esc(it.label)}(?![\\w])`, 'i');
    if (next.test(text)) {
      if (s.allTied) out.push(`${it.label} is called next but every value is equal`);
      else if (topSet.has(it.label)) out.push(`${it.label} is called next but is tied for the top`);
      else if (!s.second?.some(x => x.label === it.label)) out.push(`${it.label} is called next but is not second`);
    }
  }
  return out;
}
