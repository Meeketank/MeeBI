// Where the data is on a sheet: the heading row and the rows under it.
// Report-style sheets often have a title, blank rows or notes above the real
// headings ("ROG Report v1" in row 1, headings in row 3), and some sheets hold
import { listItems } from '../engine/conditions';
// several tables. Macros and plain-English commands use this to find the
// right heading row, and "table 2" means the second table on the sheet.

import type { Range, Sheet, Table } from '../engine/types';
import { usedExtent, currentRegion, getStyle } from '../engine/workbook';
import { isDateFormat } from '../engine/format';
import { detectTables } from '../io/detect';

export interface SheetBlock { range: Range; name?: string }

const filled = (v: unknown) => v !== null && v !== undefined && v !== '';

/** Every table-shaped block on a sheet, top to bottom: workbook tables first, then detected ones. */
export function sheetBlocks(sh: Sheet, tables: Table[] = []): SheetBlock[] {
  const own = tables.filter(t => t.sheetId === sh.id).map(t => ({ range: { r1: t.headerRow, c1: t.c1, r2: t.endRow, c2: t.c2 }, name: t.name }));
  const overlaps = (a: Range, b: Range) => a.r1 <= b.r2 && b.r1 <= a.r2 && a.c1 <= b.c2 && b.c1 <= a.c2;
  const found: SheetBlock[] = [];
  for (const d of detectTables(sh, own.map(o => o.range))) {
    // the same block found twice (a workbook table and a detected one) counts once
    if ([...own, ...found].some(o => overlaps(o.range, d.range))) continue;
    found.push({ range: d.range, name: d.title });
  }
  return [...own, ...found].sort((a, b) => a.range.r1 - b.range.r1 || a.range.c1 - b.range.c1);
}

/** The first non-empty row and the block around it (the old behaviour, for sheets without a clear table). */
function firstRowBlock(sh: Sheet): Range | null {
  const ext = usedExtent(sh);
  for (let r = 0; r < ext.rows; r++) {
    const row = sh.rows[r];
    if (!row?.some(filled)) continue;
    let c1 = 0; while (c1 < row.length && !filled(row[c1])) c1++;
    const region = currentRegion(sh, r, c1);
    const has = (i: number) => { const x = sh.rows[i]; if (!x) return false; for (let c = region.c1; c <= region.c2; c++) if (filled(x[c])) return true; return false; };
    let r2 = ext.rows - 1;
    while (r2 > r && !has(r2)) r2--;
    return { r1: r, c1: region.c1, r2, c2: region.c2 };
  }
  return null;
}

/**
 * The data block to work on: a named or numbered table when asked ("table 1", "Sales"),
 * otherwise the biggest table on the sheet, otherwise everything from the first filled row.
 * Rows run to the last row with data in the block's columns (blank rows inside are kept).
 */
export function dataBlock(sh: Sheet, tables: Table[] = [], which?: string | number): Range | null {
  const blocks = sheetBlocks(sh, tables);
  let pick: SheetBlock | undefined;
  if (which !== undefined && which !== '') {
    const n = typeof which === 'number' ? which : /^\d+$/.test(String(which).trim()) ? +String(which).trim() : NaN;
    if (!isNaN(n)) pick = blocks[n - 1];
    else {
      const w = String(which).trim().toLowerCase();
      pick = blocks.find(b => b.name?.toLowerCase() === w) ?? blocks.find(b => !!b.name && b.name.toLowerCase().includes(w));
    }
    if (!pick) throw new Error(blocks.length ? `There is no table "${which}" on sheet "${sh.name}". It has ${blocks.length} table${blocks.length > 1 ? 's' : ''}${blocks.some(b => b.name) ? `: ${blocks.map((b, i) => b.name ?? `table ${i + 1}`).join(', ')}` : ''}.` : `Sheet "${sh.name}" has no table.`);
  } else pick = [...blocks].sort((a, b) => size(b.range) - size(a.range))[0];
  if (!pick) return firstRowBlock(sh);
  // extend down over rows added under the table since it was found
  const ext = usedExtent(sh);
  const { r1, c1, c2 } = pick.range;
  let r2 = pick.range.r2;
  const has = (i: number) => { const x = sh.rows[i]; if (!x) return false; for (let c = c1; c <= c2; c++) if (filled(x[c])) return true; return false; };
  while (r2 + 1 < ext.rows && has(r2 + 1)) r2++;
  return { r1, c1, r2, c2 };
}

const size = (r: Range) => (r.r2 - r.r1 + 1) * (r.c2 - r.c1 + 1);

/** Heading texts of the data block (for matching what people type). */
export function blockHeaders(sh: Sheet, tables: Table[] = [], which?: string | number): string[] {
  let b: Range | null = null;
  try { b = dataBlock(sh, tables, which); } catch { b = dataBlock(sh, tables); }
  if (!b) return [];
  const out: string[] = [];
  for (let c = b.c1; c <= b.c2; c++) { const v = sh.rows[b.r1]?.[c]; if (filled(v)) out.push(String(v).trim()); }
  return out;
}

// ── matching a column someone named loosely ─────────────────────────────

const ABBR: Record<string, string> = {
  dept: 'department', qty: 'quantity', amt: 'amount', no: 'number', num: 'number', nbr: 'number', desc: 'description', mgr: 'manager', emp: 'employee',
  cust: 'customer', prod: 'product', cat: 'category', addr: 'address', tel: 'phone', ph: 'phone', dob: 'birth', yr: 'year', mth: 'month', mo: 'month',
  loc: 'location', cnt: 'count', pct: 'percent', val: 'value', rev: 'revenue', exp: 'expense', inv: 'invoice', ref: 'reference', org: 'organisation',
  co: 'company', acct: 'account', bal: 'balance', st: 'status', stat: 'status', fname: 'first name', lname: 'last name', mob: 'mobile',
};
export const normHeader = (s: string) => s.toLowerCase().replace(/[^a-z0-9]+/g, '');
const wordsOf = (s: string) => s.toLowerCase().replace(/[^a-z0-9]+/g, ' ').trim().split(' ').filter(Boolean).flatMap(w => (ABBR[w] ?? w).split(' '));
const stem = (w: string) => w.replace(/(ies)$/, 'y').replace(/(es|s)$/, '');

/** Small edit distance (Levenshtein), capped. */
export function distance(a: string, b: string, cap = 3): number {
  if (Math.abs(a.length - b.length) > cap) return cap + 1;
  const prev = Array.from({ length: b.length + 1 }, (_, i) => i);
  for (let i = 1; i <= a.length; i++) {
    let diag = prev[0]; prev[0] = i; let best = prev[0];
    for (let j = 1; j <= b.length; j++) {
      const tmp = prev[j];
      prev[j] = Math.min(prev[j] + 1, prev[j - 1] + 1, diag + (a[i - 1] === b[j - 1] ? 0 : 1));
      diag = tmp; if (prev[j] < best) best = prev[j];
    }
    if (best > cap) return cap + 1;
  }
  return prev[b.length];
}

/**
 * Headings that match a loosely typed column name, best first: exact, ignoring spaces and
 * punctuation, all words present ("dept name" → "Department Name"), one word present
 * ("name" → every "… Name"), then small typos ("Amout" → "Amount").
 */
export function matchHeaders(name: string, headers: string[]): string[] {
  const want = name.trim().toLowerCase();
  if (!want) return [];
  const exact = headers.filter(h => h.trim().toLowerCase() === want);
  if (exact.length) return exact;
  const nw = normHeader(want);
  const norm = headers.filter(h => normHeader(h) === nw);
  if (norm.length) return norm;
  const ws = wordsOf(want).map(stem);
  const scored = headers.map(h => {
    const hw = wordsOf(h).map(stem);
    const hit = ws.filter(w => hw.some(x => x === w || (w.length >= 4 && (x.startsWith(w) || distance(x, w, 1) <= 1)))).length;
    return { h, hit, all: hit === ws.length, extra: hw.length - hit };
  }).filter(x => x.hit > 0 && (x.all || x.hit >= Math.ceil(ws.length * 0.6)));
  if (scored.length) return scored.sort((a, b) => +b.all - +a.all || b.hit - a.hit || a.extra - b.extra).map(x => x.h);
  if (nw.length >= 3) {
    const sub = headers.filter(h => normHeader(h).includes(nw) || (normHeader(h).length >= 3 && nw.includes(normHeader(h))));
    if (sub.length) return sub;
  }
  if (nw.length >= 4) {
    const typo = headers.map(h => ({ h, d: distance(normHeader(h), nw, 2) })).filter(x => x.d <= 2).sort((a, b) => a.d - b.d);
    if (typo.length) return typo.map(x => x.h);
  }
  return [];
}

/**
 * What each heading of the data block holds: its distinct values (up to `cap`) and whether it
 * is a number column. Plain-English commands use it to recognise values people type ("Pune").
 */
export function blockValues(sh: Sheet, tables: Table[] = [], getValue: (r: number, c: number) => unknown = (r, c) => sh.rows[r]?.[c], cap = 400): Record<string, { values: string[]; numeric: boolean; items?: string[]; date?: boolean }> {
  let b: Range | null = null;
  try { b = dataBlock(sh, tables); } catch { b = null; }
  if (!b) return {};
  const out: Record<string, { values: string[]; numeric: boolean; items?: string[]; date?: boolean }> = {};
  for (let c = b.c1; c <= b.c2; c++) {
    const h = sh.rows[b.r1]?.[c];
    if (!filled(h)) continue;
    const seen = new Set<string>();
    let nums = 0, filledN = 0, dates = 0;
    const texts: string[] = [];
    for (let r = b.r1 + 1; r <= b.r2; r++) {
      const v = getValue(r, c);
      if (!filled(v)) continue;
      filledN++;
      if (typeof v === 'number') { nums++; if (isDateFormat(getStyle(sh, r, c)?.nf)) dates++; if (seen.size < cap) seen.add(String(v)); continue; }
      if (typeof v === 'string') { texts.push(v); if (seen.size < cap) seen.add(v.trim()); }
      if (typeof v === 'boolean' && seen.size < cap) seen.add(v ? 'TRUE' : 'FALSE');
    }
    const items = listItems(texts);
    out[String(h).trim()] = { values: [...seen], numeric: filledN > 0 && nums >= filledN * 0.8, ...(nums > 0 && dates >= nums * 0.8 ? { date: true } : {}), ...(items ? { items } : {}) };
  }
  return out;
}
