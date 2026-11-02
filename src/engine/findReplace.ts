// Find and Replace across a selection, a sheet or the whole workbook, in formulas, shown
// values or notes and comments, with match case, whole-cell and regular-expression options.

import type { Range, Sheet, Value, Workbook, Raw } from './types';
import { isError } from './types';
import { inRange } from './address';
import { setCells, getStyle, type CellUpdate } from './workbook';
import { isFormula } from './formula/parser';
import { formatValue } from './format';
import { slowPatternReason } from '../security/regexSafety';
import { parseInput } from './values';

export type FindScope = 'selection' | 'sheet' | 'workbook';
/** formulas: what was typed (formula text included); values: what the cell shows; notes: notes and comments */
export type FindLookIn = 'formulas' | 'values' | 'notes';

export interface FindOptions {
  matchCase: boolean;
  whole: boolean;
  regex: boolean;
  scope: FindScope;
  lookIn: FindLookIn;
  sheetId: string;          // the active sheet
  selection: Range;         // used when scope is 'selection'
}

export interface FindHit { sheetId: string; sheetName: string; r: number; c: number; text: string; where: 'cell' | 'note' | 'comment' }

/** The pattern as a global RegExp, or an error message for a broken regular expression. */
export function findPattern(find: string, o: Pick<FindOptions, 'matchCase' | 'whole' | 'regex'>): RegExp | string {
  const body = o.regex ? find : find.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
  const slow = o.regex ? slowPatternReason(find) : null;
  if (slow) return slow;
  try {
    return new RegExp(o.whole ? `^(?:${body})$` : body, o.matchCase ? 'g' : 'gi');
  } catch (e) {
    return `That regular expression doesn't work: ${(e as Error).message.replace(/^Invalid regular expression: /, '')}`;
  }
}

function sheetsIn(wb: Workbook, o: FindOptions): Sheet[] {
  return o.scope === 'workbook' ? wb.sheets : wb.sheets.filter(s => s.id === o.sheetId);
}

const inScope = (o: FindOptions, s: Sheet, r: number, c: number) => o.scope !== 'selection' || s.id !== o.sheetId || inRange(o.selection, r, c);

function test(re: RegExp, text: string): boolean { re.lastIndex = 0; const ok = re.test(text); re.lastIndex = 0; return ok; }

/** Every match, in sheet order then row by row (like Excel's Find All with "By rows"). */
export function findAll(wb: Workbook, find: string, o: FindOptions, getValue: (sid: string, r: number, c: number) => Value, extent?: (sid: string) => { rows: number; cols: number }, limit = 5000): FindHit[] | string {
  if (!find) return [];
  const re = findPattern(find, o);
  if (typeof re === 'string') return re;
  const out: FindHit[] = [];
  for (const s of sheetsIn(wb, o)) {
    if (o.lookIn === 'notes') {
      const items: FindHit[] = [];
      for (const [k, text] of Object.entries(s.notes ?? {})) { const [r, c] = k.split(':').map(Number); if (inScope(o, s, r, c) && test(re, text)) items.push({ sheetId: s.id, sheetName: s.name, r, c, text, where: 'note' }); }
      for (const [k, th] of Object.entries(s.comments ?? {})) {
        const [r, c] = k.split(':').map(Number);
        if (inScope(o, s, r, c) && th.replies.some(x => test(re, x.text))) items.push({ sheetId: s.id, sheetName: s.name, r, c, text: th.replies.map(x => x.text).join(' / '), where: 'comment' });
      }
      items.sort((a, b) => a.r - b.r || a.c - b.c);
      out.push(...items);
      continue;
    }
    // "values" also searches what dynamic arrays spill into, which can reach past the typed cells
    const ext = o.lookIn === 'values' ? extent?.(s.id) : undefined;
    const rows = Math.max(s.rows.length, ext?.rows ?? 0);
    for (let r = 0; r < rows; r++) {
      const row = s.rows[r];
      const width = Math.max(row?.length ?? 0, ext?.cols ?? 0);
      for (let c = 0; c < width; c++) {
        if (!inScope(o, s, r, c)) continue;
        const raw = row?.[c] ?? null;
        let text: string;
        if (o.lookIn === 'formulas') { if (raw === null || raw === '') continue; text = String(raw); }
        else {
          const v = getValue(s.id, r, c);
          if (v === null || v === '') continue;
          text = isError(v) ? v.code : formatValue(v, getStyle(s, r, c)?.nf).text;
        }
        if (test(re, text)) { out.push({ sheetId: s.id, sheetName: s.name, r, c, text, where: 'cell' }); if (out.length >= limit) return out; }
      }
    }
  }
  return out;
}

/** Replace every match; returns the new workbook and how many replacements were made. */
export function replaceAll(wb: Workbook, find: string, replace: string, o: FindOptions): { wb: Workbook; count: number; error?: string } {
  const re = findPattern(find, o);
  if (typeof re === 'string') return { wb, count: 0, error: re };
  let count = 0;
  const swap = (text: string) => {
    re.lastIndex = 0;
    count += (text.match(re) ?? []).length;
    re.lastIndex = 0;
    // a regular expression's replacement may use $1, $2 and $& for what it matched; plain text is used as typed
    return o.regex ? text.replace(re, replace) : text.replace(re, () => replace);
  };
  const sheets = wb.sheets.map(s => {
    if (o.scope !== 'workbook' && s.id !== o.sheetId) return s;
    if (o.lookIn === 'notes') {
      let notes = s.notes, comments = s.comments;
      for (const [k, text] of Object.entries(s.notes ?? {})) {
        const [r, c] = k.split(':').map(Number);
        if (!inScope(o, s, r, c) || !test(re, text)) continue;
        notes = { ...notes, [k]: swap(text) };
      }
      for (const [k, th] of Object.entries(s.comments ?? {})) {
        const [r, c] = k.split(':').map(Number);
        if (!inScope(o, s, r, c) || !th.replies.some(x => test(re, x.text))) continue;
        comments = { ...comments, [k]: { ...th, replies: th.replies.map(x => (test(re, x.text) ? { ...x, text: swap(x.text) } : x)) } };
      }
      return notes === s.notes && comments === s.comments ? s : { ...s, notes, comments };
    }
    const upd: CellUpdate[] = [];
    s.rows.forEach((row, r) => row?.forEach((v, c) => {
      if (v === null || v === '' || !inScope(o, s, r, c)) return;
      // "values" can't rewrite what a formula shows, so it changes typed values only
      if (o.lookIn === 'values' && isFormula(v)) return;
      const str = String(v);
      if (!test(re, str)) return;
      const replaced = swap(str);
      upd.push({ r, c, v: typedBack(v, replaced, wb.settings.dateOrder) });
    }));
    return upd.length ? setCells(s, upd) : s;
  });
  return { wb: count ? { ...wb, sheets } : wb, count };
}

/** Keep text as text unless the replacement plainly turned it into a number or date. */
function typedBack(before: Raw, after: string, order: Workbook['settings']['dateOrder']): Raw {
  if (isFormula(after)) return after;
  const p = parseInput(after, order);
  return typeof before === 'string' && typeof p.value !== 'string' && !/^\s*[-+\d.]/.test(after) ? after : p.value;
}

/** The name shown on new comments (asked once, remembered on this device). */
export function commentAuthor(): string {
  try { return localStorage.getItem('meebi:author') || 'You'; } catch { return 'You'; }
}
export function setCommentAuthor(name: string) {
  try { localStorage.setItem('meebi:author', name.trim()); } catch { /* private window: keep the default */ }
}

