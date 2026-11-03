// Linking tables the way an analyst would: a column in one table whose values
// are (nearly all) found in a column of another table where each value appears
// once is a lookup, so the first table points to the second (many to one).
// The column names count too: "Banks / Institutions" next to a list headed
// "Banks / Institutions", "Customer" next to a Customers table's Name, a short
// form next to its spelled-out heading. Nothing here knows any file's names.

import type { Model } from './model';
import type { Relationship, Value } from './types';
import { spellOutHeading } from './shortForms';
import { stemWord } from './conditions';

export interface RelSuggestion {
  fromTable: string; fromColumn: string; toTable: string; toColumn: string;
  /** share of the many side's values found on the one side */
  overlap: number;
  score: number;
  /** both columns unique: one row each side */
  oneToOne?: boolean;
  /** false when another active path already joins the two tables */
  active: boolean;
}

interface ColInfo { table: string; name: string; words: Set<string>; values: Set<string>; filled: number; unique: boolean; kind: 'text' | 'int' }

const ID_WORDS = /(^|[^a-z])(id|ids|code|codes|no|nos|num|number|key|ref|reference|account|acct|a\/c|sap|gl|sku|pin|zip|pincode|year|yr)([^a-z]|$)|id$/i;

const STOP = new Set(['of', 'the', 'and', 'for', 'in', 'on', 'a', 'an', 'to', 'by', 'name', 'names', 'id', 'code', 'no', 'number', 'key']);

/** The meaning words of a heading or table name, spelled out and stemmed ("Banks / Institutions" → bank, institution). */
function meaningWords(name: string): Set<string> {
  const spelled = spellOutHeading(name)[0]?.join(' ') ?? name;
  const ws = spelled.replace(/([a-z])([A-Z])/g, '$1 $2').toLowerCase().split(/[^a-z0-9]+/).filter(w => w && !STOP.has(w));
  return new Set(ws.map(stemWord));
}

const keyOfValue = (v: Value): string | null => {
  if (v === null || v === '') return null;
  if (typeof v === 'number') return Number.isInteger(v) ? String(v) : null;
  if (typeof v === 'string') { const t = v.trim().replace(/\s+/g, ' ').toLowerCase(); return t || null; }
  return null;
};

/** Rows read to judge a column (its kind, overlap with other columns). */
export const SAMPLE_ROWS = 200_000;

/** 53-bit hash of a key (two 32-bit FNV-1a halves). A clash only ever reads as a repeat, which is the safe side. */
function hashKey(k: string): number {
  let h1 = 0x811c9dc5, h2 = 0x01000193 ^ k.length;
  for (let i = 0; i < k.length; i++) { const c = k.charCodeAt(i); h1 = Math.imul(h1 ^ c, 0x01000193); h2 = Math.imul(h2 ^ c, 0x5bd1e995); }
  return (h1 >>> 0) * 0x200000 + ((h2 >>> 0) & 0x1fffff);
}

/** True when a value from row `from` on repeats one before it (or one after it). */
export function repeatsAfter(col: readonly Value[], from: number, seen: Set<string>): boolean {
  const hashes = new Set<number>();
  for (const k of seen) hashes.add(hashKey(k));
  for (let r = from; r < col.length; r++) {
    const k = keyOfValue(col[r]);
    if (k === null) continue;
    const h = hashKey(k);
    if (hashes.has(h)) return true;
    hashes.add(h);
  }
  return false;
}

function columnsOf(model: Model, tableId: string): ColInfo[] {
  const ds = model.dataset(tableId);
  if (!ds || !ds.rowCount) return [];
  const out: ColInfo[] = [];
  ds.headers.forEach((h, i) => {
    const type = ds.types[i];
    if (type !== 'text' && type !== 'number') return;
    const values = new Set<string>();
    let filled = 0, dup = false, longText = 0, nonInt = 0;
    const col = ds.cols[i];
    const n = Math.min(col.length, SAMPLE_ROWS);
    for (let r = 0; r < n; r++) {
      const v = col[r];
      if (v === null || v === '') continue;
      if (typeof v === 'number' && !Number.isInteger(v)) { nonInt++; continue; }
      const k = keyOfValue(v);
      if (k === null) continue;
      filled++;
      if (typeof v === 'string' && v.length > 60) longText++;
      if (values.has(k)) dup = true; else values.add(k);
    }
    // the sample is enough to judge what a column is, but not that each value is there once:
    // a repeat after the sample would make the "one" side wrong, so the rest is checked too
    if (!dup && col.length > n) dup = repeatsAfter(col, n, values);
    // amounts, rates and free-text notes never join tables
    if (!filled || nonInt > filled * 0.05 || longText > filled * 0.3) return;
    // whole numbers join only as identifiers (Customer ID, SAP account, Emp No), never as amounts
    if (type === 'number' && !ID_WORDS.test(h)) return;
    out.push({ table: tableId, name: h, words: meaningWords(h), values, filled, unique: !dup, kind: type === 'number' ? 'int' : 'text' });
  });
  return out;
}

/** How alike two names are, 0 to 1. */
function nameLikeness(a: Set<string>, b: Set<string>): number {
  if (!a.size || !b.size) return 0;
  let both = 0;
  for (const w of a) if (b.has(w)) both++;
  if (!both) return 0;
  if (both === a.size && both === b.size) return 1;
  return both / Math.max(a.size, b.size) * 0.8;
}

/** Whole numbers 1, 2, 3 … n: a row number, never a key worth joining on by value alone. */
function isSequence(values: Set<string>): boolean {
  if (values.size < 3) return false;
  let max = 0;
  for (const v of values) { const n = Number(v); if (!Number.isInteger(n) || n < 0) return false; max = Math.max(max, n); }
  return max <= values.size + 1;
}

/**
 * Relationships the data supports, best first. A many side column links to a
 * one side column (unique values) when most of its values are found there.
 * Links that would give a second filter path between two tables are left
 * inactive, as Power BI does.
 */
/** Above this many tables links are not guessed (every pair would be compared). */
export const AUTO_RELATE_TABLE_LIMIT = 120;

/** Why links were not guessed for this workbook, or null when they were looked for. */
export function autoRelateSkipped(model: Model): string | null {
  const hidden = new Set(model.wb.sheets.filter(s => s.hidden).map(s => s.id));
  const n = model.wb.tables.filter(t => !hidden.has(t.sheetId) && !t.big && !t.calcTable && !t.readAs).length;
  return n > AUTO_RELATE_TABLE_LIMIT ? `Links between tables were not guessed: there are ${n} tables, more than the ${AUTO_RELATE_TABLE_LIMIT} compared automatically. Add them in Data > Relationships.` : null;
}

export function suggestRelationships(model: Model, existing: Relationship[] = model.wb.relationships): RelSuggestion[] {
  const hidden = new Set(model.wb.sheets.filter(s => s.hidden).map(s => s.id));
  const tables = model.wb.tables.filter(t => !hidden.has(t.sheetId) && !t.big && !t.calcTable && !t.readAs);
  if (tables.length < 2 || tables.length > AUTO_RELATE_TABLE_LIMIT) return [];
  const cols = new Map(tables.map(t => [t.id, columnsOf(model, t.id)]));
  const tableWords = new Map(tables.map(t => [t.id, meaningWords(t.name)]));
  const cands: RelSuggestion[] = [];
  for (const one of tables) {
    for (const dim of cols.get(one.id) ?? []) {
      if (!dim.unique || dim.values.size < 1) continue;
      for (const many of tables) {
        if (many.id === one.id) continue;
        for (const fact of cols.get(many.id) ?? []) {
          if (fact.kind !== dim.kind) continue;
          if (existing.some(r => (r.fromTable === many.id && r.toTable === one.id) || (r.fromTable === one.id && r.toTable === many.id))) continue;
          let hit = 0;
          for (const v of fact.values) if (dim.values.has(v)) hit++;
          if (!hit) continue;
          const overlap = hit / fact.values.size;
          // the one side's own words: its column, or its table when the column is just "Name"
          const like = Math.max(nameLikeness(fact.words, dim.words), nameLikeness(fact.words, tableWords.get(one.id)!) * 0.9);
          const numbers = fact.kind === 'int';
          if (numbers && (like < 0.5 || isSequence(dim.values) && like < 1)) continue;
          // a single shared value is only a link when the names say so
          if (hit < 2 && like < 1) continue;
          if (overlap < (like >= 0.5 ? 0.6 : 0.9)) continue;
          // values alone need some variety to mean anything ("Yes"/"No" in two tables is no link)
          if (like < 0.5 && (dim.values.size < 4 || fact.values.size < 3)) continue;
          const oneToOne = fact.unique && fact.values.size === dim.values.size;
          if (oneToOne && like < 1) continue;
          const score = overlap * 0.6 + like * 0.4 + Math.min(0.1, hit / 200);
          if (score < 0.6) continue;
          cands.push({ fromTable: many.id, fromColumn: fact.name, toTable: one.id, toColumn: dim.name, overlap, score, ...(oneToOne ? { oneToOne } : {}), active: true });
        }
      }
    }
  }
  cands.sort((a, b) => b.score - a.score);
  // one link per pair of tables, and per many side column
  const out: RelSuggestion[] = [];
  const pairs = new Set<string>(), usedCols = new Set<string>();
  const edges: { from: string; to: string }[] = existing.filter(r => r.active).map(r => ({ from: r.fromTable, to: r.toTable }));
  const reaches = (a: string, b: string) => {
    const seen = new Set([a]); const stack = [a];
    while (stack.length) { const x = stack.pop()!; if (x === b) return true; for (const e of edges) if (e.from === x && !seen.has(e.to)) { seen.add(e.to); stack.push(e.to); } }
    return false;
  };
  for (const c of cands) {
    const pair = [c.fromTable, c.toTable].sort().join('|');
    const colKey = c.fromTable + '|' + c.fromColumn.toLowerCase();
    if (pairs.has(pair) || usedCols.has(colKey)) continue;
    pairs.add(pair); usedCols.add(colKey);
    // a second way for filters to reach the same table, or a loop, stays inactive
    const active = !reaches(c.fromTable, c.toTable) && !reaches(c.toTable, c.fromTable);
    if (active) edges.push({ from: c.fromTable, to: c.toTable });
    out.push({ ...c, active });
  }
  return out;
}

/** The suggested relationships, ready to add to the model. */
export function relationshipsToAdd(model: Model): Omit<Relationship, 'id'>[] {
  return suggestRelationships(model).map(s => ({
    fromTable: s.fromTable, fromColumn: s.fromColumn, toTable: s.toTable, toColumn: s.toColumn, active: s.active,
    ...(s.oneToOne ? { cardinality: 'oneToOne' as const } : {}),
  }));
}
