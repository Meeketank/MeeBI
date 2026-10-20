// @mentions and assigning in threaded comments, all worked out from the workbook itself.
//
// The people offered after "@" are everyone already in the workbook's comments (authors, people
// mentioned and people assigned), plus whatever name is typed. A mention is kept on the reply as
// a name, so it survives edits of the text around it and goes into the .xlsx as Excel's mention.

import type { CommentThread, Workbook } from './types';

/** Everyone in the workbook's comments: authors, people mentioned and people assigned, A to Z. */
export function commentPeople(wb: Workbook, extra: string[] = []): string[] {
  const seen = new Map<string, string>();
  const add = (n?: string) => { const t = n?.trim(); if (t && t !== 'You' && !seen.has(t.toLowerCase())) seen.set(t.toLowerCase(), t); };
  for (const sh of wb.sheets) for (const th of Object.values(sh.comments ?? {})) {
    add(th.assignee);
    for (const rp of th.replies) { add(rp.author); rp.mentions?.forEach(add); }
  }
  extra.forEach(add);
  return [...seen.values()].sort((a, b) => a.localeCompare(b, undefined, { sensitivity: 'base' }));
}

/** The "@…" being typed just before the caret: where it starts and what is typed after the @. */
export function mentionQuery(text: string, caret: number): { start: number; query: string } | null {
  const before = text.slice(0, caret);
  const at = before.lastIndexOf('@');
  if (at < 0) return null;
  // the @ starts a word, and a mention is at most a few words on one line
  if (at > 0 && /[\w@.]/.test(before[at - 1])) return null;
  const query = before.slice(at + 1);
  if (/[\n\r]/.test(query) || query.length > 40 || /\s{2}/.test(query) || query.split(/\s+/).length > 3) return null;
  return { start: at, query };
}

/** People matching what is typed after the @ (by the start of any of their words), the best first. */
export function matchPeople(people: string[], query: string, limit = 6): string[] {
  const q = query.trim().toLowerCase();
  if (!q) return people.slice(0, limit);
  const scored = people.map(p => {
    const l = p.toLowerCase();
    const s = l.startsWith(q) ? 0 : l.split(/\s+/).some(w => w.startsWith(q)) ? 1 : l.includes(q) ? 2 : -1;
    return { p, s };
  }).filter(x => x.s >= 0);
  return scored.sort((a, b) => a.s - b.s || a.p.localeCompare(b.p)).slice(0, limit).map(x => x.p);
}

/** Put a picked person in place of the "@…" being typed; returns the text and where the caret goes. */
export function insertMention(text: string, start: number, caret: number, name: string): { text: string; caret: number } {
  const ins = `@${name} `;
  const after = text.slice(caret).replace(/^ /, '');
  return { text: text.slice(0, start) + ins + after, caret: start + ins.length };
}

/**
 * The people a text mentions: "@" followed by one of `people` (the longest name that fits wins),
 * or else by a typed name (one word, or a capitalised first and last name).
 */
export function findMentions(text: string, people: string[]): string[] {
  const out = new Map<string, string>();
  const byLength = [...people].sort((a, b) => b.length - a.length);
  for (let i = text.indexOf('@'); i >= 0; i = text.indexOf('@', i + 1)) {
    if (i > 0 && /[\w@.]/.test(text[i - 1])) continue;   // an email address, not a mention
    const rest = text.slice(i + 1);
    const known = byLength.find(p => rest.toLowerCase().startsWith(p.toLowerCase()) && !/[\w]/.test(rest[p.length] ?? ''));
    const typed = known ?? /^([A-Z][\w'-]*(?: [A-Z][\w'-]*)?|[\w][\w.'-]*[\w]|\w)/.exec(rest)?.[1];
    if (typed && !out.has(typed.toLowerCase())) out.set(typed.toLowerCase(), typed);
  }
  return [...out.values()];
}

/** Where each mention of `names` sits in the text (for Excel's mention ranges). */
export function mentionSpans(text: string, names: string[]): { name: string; start: number; length: number }[] {
  const spans: { name: string; start: number; length: number }[] = [];
  const lower = text.toLowerCase();
  for (const name of [...names].sort((a, b) => b.length - a.length)) {
    const needle = '@' + name.toLowerCase();
    for (let i = lower.indexOf(needle); i >= 0; i = lower.indexOf(needle, i + 1)) {
      if (spans.some(s => i < s.start + s.length && s.start < i + needle.length)) continue;
      spans.push({ name, start: i, length: needle.length });
    }
  }
  return spans.sort((a, b) => a.start - b.start);
}

/** True when the thread is assigned to `me` or mentions `me` and is still open. */
export function needsMe(th: CommentThread, me: string): boolean {
  const m = me.trim().toLowerCase();
  if (!m || th.resolved) return false;
  return th.assignee?.toLowerCase() === m || th.replies.some(rp => rp.mentions?.some(x => x.toLowerCase() === m));
}
