// Reading the loaded model before acting on it: every table with its storage, rows, columns,
// types, blanks, distinct counts and sample values; the columns that identify a row on their own or
// in pairs; what one row stands for (a transaction, a line of an order, a snapshot of an account on a
// date, one customer); the measures, calculated columns, relationships and date tables already there.
//
// What is counted from the data is a fact. What is read from names and shapes (the grain, what a
// column is for) is an assumption, and is kept apart so an answer can say which is which.

import type { Model } from './model';
import type { Table, Value } from './types';
import type { ColType } from './model';
import { isError } from './types';
import { profileWorkbook, type TableProfile, type ColumnProfile } from './understand';
import { daxRefs } from './daxRefs';

export type Storage = 'imported' | 'big (DuckDB)' | 'calculated table' | 'date table' | 'web';
export type Grain = 'transaction' | 'order line' | 'snapshot' | 'entity' | 'unknown';

export interface ColumnFact {
  name: string;
  type: ColType;
  role: ColumnProfile['role'];
  kind?: ColumnProfile['kind'];
  /** how it is added up when used as a value */
  agg?: 'sum' | 'avg' | 'count';
  rows: number;
  blanks: number;
  distinct: number;
  samples: string[];
  /** text that looks like a number but is a code (leading zeros, postal codes, account numbers) */
  identifier: boolean;
  leadingZeros: boolean;
  /** numbers and words in the same column (a typing problem) */
  mixed?: { numbers: number; texts: number };
  errors: number;
  /** a balance or a level: added up across dates it means nothing */
  semiAdditive?: boolean;
  dateMeaning?: ColumnProfile['dateMeaning'];
}

export interface KeyFact { columns: string[]; unique: boolean; duplicates: number; blanks: number }

export interface TableSchema {
  id: string;
  name: string;
  formerNames: string[];
  storage: Storage;
  rows: number;
  /** rows actually read (a big table is read from its preview) */
  rowsRead: number;
  columns: ColumnFact[];
  /** columns (or pairs) whose values identify each row */
  keys: KeyFact[];
  grain: { kind: Grain; entity: string; key?: string[]; snapshotDate?: string; evidence: string };
  measures: { name: string; formula: string }[];
  calculatedColumns: string[];
  dateTable?: string;
  /** checked against the data */
  facts: string[];
  /** read from names and shapes: likely, not certain */
  assumptions: string[];
}

export interface SchemaReport {
  ok: boolean;
  error?: string;
  tables: TableSchema[];
  relationships: { from: string; to: string; active: boolean; cardinality: string; problem?: string }[];
}

const blank = (v: Value) => v === null || v === undefined || v === '' || (typeof v === 'string' && !v.trim());
const keyOf = (v: Value) => (blank(v) ? '' : isError(v) ? '#ERR' : typeof v === 'string' ? v.trim().toLowerCase() : String(v));
const SEMI = /balance|stock|inventory|on\s*hand|outstanding|headcount|head\s*count|level|position|closing|opening|aum|exposure|portfolio|backlog|open\s+(?:orders|tickets)|\bmrr\b|\barr\b|seats|subscribers|members|population/i;
const FLOW = /sales|revenue|spend|payments?|paid|sold|shipped|orders?\b|clicks|impressions|conversions|cost|expense|income|profit|units|quantity|qty|calls|visits|hires|leavers/i;
const SAMPLE_ROWS = 200_000;

function storageOf(t: Table): Storage {
  if (t.dateTable) return 'date table';
  if (t.calcTable) return 'calculated table';
  if (t.big) return 'big (DuckDB)';
  if (t.web) return 'web';
  return 'imported';
}

function columnFact(p: ColumnProfile | undefined, name: string, type: ColType, col: Value[], rows: number): ColumnFact {
  let blanks = 0, numbers = 0, texts = 0, errors = 0, zeros = 0, digitTexts = 0;
  const seen = new Set<string>();
  const samples: string[] = [];
  const n = Math.min(col.length, SAMPLE_ROWS);
  for (let i = 0; i < n; i++) {
    const v = col[i];
    if (blank(v)) { blanks++; continue; }
    if (isError(v)) { errors++; continue; }
    if (typeof v === 'number') numbers++;
    else if (typeof v === 'string') {
      texts++;
      const s = v.trim();
      if (/^\d+$/.test(s)) { digitTexts++; if (s.length > 1 && s.startsWith('0')) zeros++; }
    }
    const k = keyOf(v);
    if (!seen.has(k)) { seen.add(k); if (samples.length < 5) samples.push(typeof v === 'string' ? v.trim() : String(v)); }
  }
  const filled = n - blanks - errors;
  const identifier = (p?.role === 'id') || (texts > 0 && digitTexts >= texts * 0.9 && (zeros > 0 || /code|zip|postal|pin|id|no\b|number|ref|account/i.test(name)));
  const fact: ColumnFact = {
    name, type, role: p?.role ?? 'text', kind: p?.kind, agg: p ? (p.role === 'measure' ? p.agg ?? 'sum' : 'count') : undefined,
    rows, blanks: Math.round(blanks * (rows / Math.max(1, n))), distinct: p?.distinct ?? seen.size, samples,
    identifier, leadingZeros: zeros > 0, errors, dateMeaning: p?.dateMeaning,
  };
  // a column of numbers with a few words in it (or words with a few numbers) is one type gone wrong
  // numbers typed as text ("42") count as numbers here, unless the column is a code
  const numberLike = numbers + (identifier ? 0 : digitTexts), words = texts - digitTexts;
  const minor = Math.min(numberLike, words);
  if (filled >= 10 && minor > 0 && minor < filled * 0.5) fact.mixed = { numbers: numberLike, texts: words };
  return fact;
}

/** Columns, or pairs of columns, whose values pick out one row each. */
function candidateKeys(ds: { headers: string[]; cols: Value[][]; types: ColType[] }, facts: ColumnFact[], rowsRead: number): KeyFact[] {
  const keys: KeyFact[] = [];
  if (!rowsRead) return keys;
  const usable = facts.filter(f => f.type !== 'number' || f.identifier || f.role === 'id').filter(f => f.role !== 'empty' && f.role !== 'constant' && f.role !== 'text');
  const idx = (h: string) => ds.headers.indexOf(h);
  const dupesOf = (cols: number[]) => {
    const seen = new Set<string>();
    let dup = 0, blanks = 0;
    for (let r = 0; r < rowsRead; r++) {
      const parts = cols.map(c => keyOf(ds.cols[c][r]));
      if (parts.some(x => !x)) { blanks++; continue; }
      const k = parts.join('\u0001');
      if (seen.has(k)) dup++; else seen.add(k);
    }
    return { dup, blanks };
  };
  for (const f of usable) {
    if (f.distinct < rowsRead * 0.5) continue;
    const { dup, blanks } = dupesOf([idx(f.name)]);
    if (dup <= rowsRead * 0.02) keys.push({ columns: [f.name], unique: dup === 0 && blanks === 0, duplicates: dup, blanks });
  }
  if (!keys.some(k => k.unique)) {
    // pairs: an entity and a date (account by month), or two codes (order and product)
    const pairable = usable.filter(f => f.distinct >= 2 && f.distinct < rowsRead).slice(0, 8);
    for (let a = 0; a < pairable.length && keys.length < 6; a++) for (let b = a + 1; b < pairable.length && keys.length < 6; b++) {
      const A = pairable[a], B = pairable[b];
      if (A.distinct * B.distinct < rowsRead) continue;
      const { dup, blanks } = dupesOf([idx(A.name), idx(B.name)]);
      if (dup === 0 && blanks === 0) keys.push({ columns: [A.name, B.name], unique: true, duplicates: 0, blanks: 0 });
    }
  }
  return keys.sort((x, y) => Number(y.unique) - Number(x.unique) || x.columns.length - y.columns.length || x.duplicates - y.duplicates);
}

/** A table of one row per entity per date: the date, the entity column, and how regular it is. */
export function snapshotShape(ds: { headers: string[]; cols: Value[][]; types: ColType[]; rowCount: number }, facts: ColumnFact[], keys: KeyFact[]): { date: string; key: string } | null {
  if (keys.some(k => k.unique && k.columns.length === 1)) return null;
  const rows = Math.min(ds.rowCount, SAMPLE_ROWS);
  for (const pair of keys.filter(k => k.unique && k.columns.length === 2)) {
    const d = pair.columns.find(c => ds.types[ds.headers.indexOf(c)] === 'date');
    const e = pair.columns.find(c => c !== d);
    if (!d || !e) continue;
    const dates = facts.find(f => f.name === d)!.distinct, ents = facts.find(f => f.name === e)!.distinct;
    // nearly every entity on nearly every date, and only a few dates: a snapshot
    if (dates >= 2 && dates <= 120 && rows >= dates * ents * 0.8) return { date: d, key: e };
  }
  return null;
}

/** Inspect every table of the model. Never throws: a failure is reported in `error` with `ok` false. */
export function inspectSchema(model: Model): SchemaReport {
  try {
    let profiles: TableProfile[] = [];
    try { profiles = profileWorkbook(model); } catch { profiles = []; }
    const tables: TableSchema[] = [];
    for (const t of model.wb.tables) {
      const ds = model.dataset(t.id);
      if (!ds) { tables.push({ id: t.id, name: t.name, formerNames: t.formerNames ?? [], storage: storageOf(t), rows: 0, rowsRead: 0, columns: [], keys: [], grain: { kind: 'unknown', entity: 'row', evidence: 'the table could not be read' }, measures: [], calculatedColumns: [], facts: [], assumptions: [`${t.name} could not be read, so nothing about it is known.`] }); continue; }
      const prof = profiles.find(p => p.table.id === t.id);
      const rows = t.big?.rows ?? prof?.rows ?? ds.rowCount;
      const rowsRead = Math.min(ds.rowCount, SAMPLE_ROWS);
      const columns = ds.headers.map((h, i) => columnFact(prof?.columns.find(c => c.index === i), h, ds.types[i], ds.cols[i], rows));
      const keys = candidateKeys(ds, columns, rowsRead);
      const snap = snapshotShape(ds, columns, keys);
      const recipes = model.wb.recipes?.[t.id] ?? [];
      const calculatedColumns = recipes.flatMap(r => (r.kind === 'calc' ? [r.name] : []));
      const measures = model.wb.measures.filter(m => m.tableId === t.id).map(m => ({ name: m.name, formula: m.formula }));
      // the grain: what one row stands for
      const single = keys.find(k => k.unique && k.columns.length === 1);
      const entity = prof?.subject.one ?? 'row';
      let grain: TableSchema['grain'];
      if (snap) {
        grain = { kind: 'snapshot', entity: `${snap.key} on a ${snap.date}`, key: [snap.key, snap.date], snapshotDate: snap.date, evidence: `each ${snap.key} appears once on each ${snap.date} (${columns.find(c => c.name === snap.date)!.distinct} dates)` };
        for (const c of columns) if (c.role === 'measure' && c.kind !== 'percent' && c.kind !== 'rate' && (SEMI.test(c.name) || !FLOW.test(c.name))) c.semiAdditive = true;
      } else if (single) {
        const lineKey = keys.find(k => k.unique && k.columns.length === 2);
        const repeatedOrder = columns.find(c => /order|invoice|transaction|txn|receipt|bill/i.test(c.name) && (c.role === 'id' || c.identifier) && c.distinct < rows * 0.95);
        grain = repeatedOrder
          ? { kind: 'order line', entity, key: single.columns, evidence: `${single.columns[0]} is different on every row while ${repeatedOrder.name} repeats (${repeatedOrder.distinct} values over ${rows} rows), so a row is one line of an order` }
          : prof?.dates.length && prof.sums.length
            ? { kind: 'transaction', entity, key: single.columns, evidence: `${single.columns[0]} is different on every row, and rows carry a date and amounts` }
            : { kind: 'entity', entity, key: single.columns, evidence: `${single.columns[0]} is different on every row` };
        void lineKey;
      } else grain = { kind: 'unknown', entity, evidence: 'no column, or pair of columns, is different on every row' };

      const facts: string[] = [
        `${rows.toLocaleString('en-US')} rows and ${columns.length} columns${rowsRead < rows ? ` (checked on the first ${rowsRead.toLocaleString('en-US')} rows)` : ''}.`,
        ...keys.filter(k => k.unique).slice(0, 2).map(k => `${k.columns.join(' + ')} ${k.columns.length > 1 ? 'together are' : 'is'} different on every row.`),
        ...columns.filter(c => c.blanks).slice(0, 4).map(c => `${c.name} is blank on ${c.blanks.toLocaleString('en-US')} rows.`),
        ...columns.filter(c => c.mixed).map(c => `${c.name} mixes numbers (${c.mixed!.numbers}) and words (${c.mixed!.texts}).`),
        ...columns.filter(c => c.errors).map(c => `${c.name} has ${c.errors} error values.`),
      ];
      const assumptions: string[] = [
        `Each row is probably ${grain.kind === 'snapshot' ? `a snapshot of one ${grain.entity}` : grain.kind === 'order line' ? 'one line of an order' : grain.kind === 'unknown' ? 'not identified by any column' : `one ${entity}`}: ${grain.evidence}.`,
        ...columns.filter(c => c.identifier && c.type === 'text' && c.leadingZeros).map(c => `${c.name} looks like numbers but has leading zeros, so it is kept as a code, not a number.`),
        ...columns.filter(c => c.semiAdditive).map(c => `${c.name} is a level on each ${grain.snapshotDate}: adding it up across dates would count it more than once, so totals use the latest date.`),
        ...columns.filter(c => c.kind === 'percent').map(c => `${c.name} is a ratio, so it is averaged, never added up.`),
      ];
      tables.push({ id: t.id, name: t.name, formerNames: t.formerNames ?? [], storage: storageOf(t), rows, rowsRead, columns, keys, grain, measures, calculatedColumns, dateTable: t.dateTable?.column, facts, assumptions });
    }
    const name = (id: string) => model.wb.tables.find(t => t.id === id)?.name ?? id;
    const relationships = model.wb.relationships.map(r => {
      const out: SchemaReport['relationships'][number] = { from: `${name(r.fromTable)}[${r.fromColumn}]`, to: `${name(r.toTable)}[${r.toColumn}]`, active: r.active, cardinality: r.cardinality ?? 'manyToOne' };
      const one = tables.find(t => t.id === r.toTable)?.columns.find(c => c.name.toLowerCase() === r.toColumn.toLowerCase());
      const many = tables.find(t => t.id === r.fromTable)?.columns.find(c => c.name.toLowerCase() === r.fromColumn.toLowerCase());
      if (!one || !many) out.problem = `${!one ? out.to : out.from} is not a column any more`;
      else if (one.type !== many.type && !(one.identifier && many.identifier)) out.problem = `${out.from} is ${many.type} but ${out.to} is ${one.type}`;
      return out;
    });
    return { ok: true, tables, relationships };
  } catch (e) {
    return { ok: false, error: (e as Error)?.message ?? String(e), tables: [], relationships: [] };
  }
}

/** The snapshot shape of one table, if its rows are an entity on each of a few dates (cached per model generation). */
const snapCache = new WeakMap<Model, { gen: number; tables: unknown; out: Map<string, { date: string; key: string; semi: string[] } | null> }>();
export function snapshotOf(model: Model, tableId: string): { date: string; key: string; semi: string[] } | null {
  let hit = snapCache.get(model);
  if (!hit || hit.gen !== model.engine.generation || hit.tables !== model.wb.tables) { hit = { gen: model.engine.generation, tables: model.wb.tables, out: new Map() }; snapCache.set(model, hit); }
  if (hit.out.has(tableId)) return hit.out.get(tableId)!;
  let res: { date: string; key: string; semi: string[] } | null = null;
  const t = model.wb.tables.find(x => x.id === tableId);
  const ds = model.dataset(tableId);
  if (t && ds && !t.big && ds.rowCount >= 4 && ds.types.includes('date')) {
    const prof = profileWorkbook(model).find(p => p.table.id === tableId);
    const rowsRead = Math.min(ds.rowCount, SAMPLE_ROWS);
    const facts = ds.headers.map((h, i) => columnFact(prof?.columns.find(c => c.index === i), h, ds.types[i], ds.cols[i], ds.rowCount));
    const snap = snapshotShape(ds, facts, candidateKeys(ds, facts, rowsRead));
    if (snap) res = { ...snap, semi: facts.filter(c => c.role === 'measure' && c.kind !== 'percent' && c.kind !== 'rate' && (SEMI.test(c.name) || !FLOW.test(c.name))).map(c => c.name) };
  }
  hit.out.set(tableId, res);
  return res;
}

/** Every measure that names a table, column or measure the model does not have. */
export function brokenReferences(model: Model): { measure: string; missing: string[] }[] {
  const out: { measure: string; missing: string[] }[] = [];
  const tables = new Map(model.wb.tables.map(t => [t.name.toLowerCase(), t]));
  const measures = new Set(model.wb.measures.map(m => m.name.toLowerCase()));
  for (const m of model.wb.measures) {
    const r = daxRefs(m.formula);
    const missing: string[] = [];
    for (const t of r.tables) if (!tables.has(t.toLowerCase())) missing.push(`table ${t}`);
    for (const c of r.columns) {
      const t = tables.get(c.table.toLowerCase());
      if (!t) continue;
      const hs = model.dataset(t.id)?.headers ?? [];
      if (!hs.some(h => h.toLowerCase() === c.column.toLowerCase())) missing.push(`column ${c.table}[${c.column}]`);
    }
    for (const x of r.measures) if (!measures.has(x.toLowerCase())) {
      // [Column] inside an iterator over the home table is a column, not a measure
      const home = model.wb.tables.find(t => t.id === m.tableId);
      const hs = home ? model.dataset(home.id)?.headers ?? [] : [];
      if (!hs.some(h => h.toLowerCase() === x.toLowerCase())) missing.push(`measure [${x}]`);
    }
    if (missing.length) out.push({ measure: m.name, missing: [...new Set(missing)] });
  }
  return out;
}
