// Suggestions and checks worked out from the data. A suggestion is only a starting point: it is shown
// as "suggested" and never used to read requests until a person accepts it (then it is a definition).
//
// The checks say what the data does, not what it means: whether a key is really unique, whether a
// relationship's "one" side has duplicates (which counts rows twice), and how many keys do not match.

import type { Model } from '../model';
import type { Value } from '../types';
import { schemaOf } from '../interpret';
import { MONEY_VALUE } from '../understand';
import type { ColumnDefinition, TableDefinition } from './types';

export interface TableSuggestion {
  table: string;
  /** a grain and key that fit the data, with the reason */
  definition: TableDefinition;
  why: string[];
}

export interface KeyCheck { table: string; key: string[]; rows: number; duplicates: number; blanks: number; ok: boolean; note: string }
export interface RelationshipCheck {
  from: string; to: string;
  /** "many to one" when the one side is unique, otherwise "many to many" */
  cardinality: string;
  /** keys on the many side with no match on the one side */
  unmatched: number;
  /** key values that repeat on the one side: each such row is counted more than once */
  duplicatesOnOneSide: number;
  notes: string[];
}

const LEVEL = /\b(?:mrr|arr|balance|headcount|head\s+count|inventory|stock|on\s+hand|outstanding|backlog|subscribers|active\s+users)\b/i;
const MONEY = /revenue|sales|amount|price|cost|fee|spend|profit|mrr|arr|billed|income/i;
const DATE_ROLES: [RegExp, ColumnDefinition['dateRole']][] = [
  [/sign\s*-?up|joined|registration/i, 'signup'], [/invoice|billing|billed/i, 'invoice'], [/cancel|churn|terminat|exit/i, 'cancellation'],
  [/observ|snapshot|as\s+of|month\s*end/i, 'observation'], [/start|open/i, 'start'], [/end|close|resolved/i, 'end'], [/due/i, 'due'],
];
const blank = (v: Value) => v === null || v === undefined || v === '';
const keyOf = (cols: Value[][], i: number) => cols.map(c => String(c[i] ?? '')).join('\u0001');

/** A grain, key and column roles that fit the data, for a person to accept or change. */
export function suggestTable(model: Model, table: string): TableSuggestion | null {
  const t = model.wb.tables.find(x => x.name.toLowerCase() === table.toLowerCase());
  const ds = t ? model.dataset(t.id) : null;
  const entry = schemaOf(model).table(table);
  if (!t || !ds || !entry) return null;
  const why: string[] = [];
  const def: TableDefinition = { columns: {} };
  if (entry.snapshot) {
    def.key = [entry.snapshot.key, entry.snapshot.date];
    def.grain = `one ${entry.snapshot.key} on one ${entry.snapshot.date}`;
    why.push(`${entry.snapshot.key} repeats, but each ${entry.snapshot.key} appears once per ${entry.snapshot.date}.`);
  } else {
    const id = entry.idField && checkKey(model, t.name, [entry.idField.name]);
    if (id && id.ok) {
      def.key = [id.key[0]];
      def.grain = `one ${entry.idField!.entity?.[0] ?? id.key[0]} per row`;
      why.push(`${id.key[0]} is different on every row. That makes it a key; check that one row really is one ${entry.idField!.entity?.[0] ?? 'record'} and not, say, one line of one.`);
    } else if (id) why.push(`${id.key[0]} is not unique (${id.duplicates} repeated), so it is not the key on its own.`);
  }
  for (const f of entry.fields) {
    if (f.kind !== 'column') continue;
    const c: ColumnDefinition = {};
    if (f.isDate) { const role = DATE_ROLES.find(([re]) => re.test(f.name))?.[1]; if (role) c.dateRole = role; }
    if (f.isNumber && !f.isId) {
      if (f.numberKind === 'money' || MONEY.test(f.name) || MONEY_VALUE.test(f.name)) c.unit = 'money';
      if (entry.snapshot && LEVEL.test(f.name)) { c.aggregation = 'last'; why.push(`${f.name} looks like a level taken on each ${entry.snapshot.date}; adding it across dates would count it again each time.`); }
      if (f.hasBlanks) c.blanks = 'unknown';
    }
    if (Object.keys(c).length) def.columns![f.name] = c;
  }
  if (entry.primaryDate) def.reportingDate = entry.primaryDate.name;
  return { table: t.name, definition: def, why };
}

/** Is this set of columns really one row each? Counts repeats and blanks. */
export function checkKey(model: Model, table: string, key: string[]): KeyCheck {
  const t = model.wb.tables.find(x => x.name.toLowerCase() === table.toLowerCase());
  const ds = t ? model.dataset(t.id) : null;
  if (!t || !ds || !key.length) return { table, key, rows: 0, duplicates: 0, blanks: 0, ok: false, note: 'There is no such table or key.' };
  const cols = key.map(k => ds.cols[ds.headers.findIndex(h => h.toLowerCase() === k.toLowerCase())]);
  if (cols.some(c => !c)) return { table: t.name, key, rows: ds.rowCount, duplicates: 0, blanks: 0, ok: false, note: `${key.join(' + ')} is not a column of ${t.name}.` };
  const seen = new Set<string>();
  let duplicates = 0, blanks = 0;
  for (let i = 0; i < ds.rowCount; i++) {
    if (cols.some(c => blank(c[i]))) { blanks++; continue; }
    const k = keyOf(cols, i);
    if (seen.has(k)) duplicates++; else seen.add(k);
  }
  const ok = !duplicates && !blanks;
  const note = ok ? `${key.join(' + ')} is different on every row of ${t.name}.` : [duplicates ? `${duplicates} row${duplicates > 1 ? 's repeat' : ' repeats'} a key` : '', blanks ? `${blanks} row${blanks > 1 ? 's have' : ' has'} a blank key` : ''].filter(Boolean).join(' and ') + '.';
  return { table: t.name, key, rows: ds.rowCount, duplicates, blanks, ok, note };
}

/** What each relationship does to the numbers: unmatched keys and rows counted twice. */
export function checkRelationships(model: Model): RelationshipCheck[] {
  const out: RelationshipCheck[] = [];
  for (const r of model.wb.relationships ?? []) {
    const ft = model.wb.tables.find(t => t.id === r.fromTable), tt = model.wb.tables.find(t => t.id === r.toTable);
    const fd = ft && model.dataset(ft.id), td = tt && model.dataset(tt.id);
    if (!ft || !tt || !fd || !td) continue;
    const fc = fd.cols[fd.headers.indexOf(r.fromColumn)], tc = td.cols[td.headers.indexOf(r.toColumn)];
    if (!fc || !tc) continue;
    const counts = new Map<string, number>();
    for (const v of tc) if (!blank(v)) counts.set(String(v), (counts.get(String(v)) ?? 0) + 1);
    const duplicatesOnOneSide = [...counts.values()].filter(n => n > 1).length;
    let unmatched = 0;
    for (const v of fc) if (!blank(v) && !counts.has(String(v))) unmatched++;
    const notes: string[] = [];
    if (duplicatesOnOneSide) notes.push(`${duplicatesOnOneSide} ${r.toColumn} value${duplicatesOnOneSide > 1 ? 's repeat' : ' repeats'} in ${tt.name}, so ${ft.name} rows that match them are counted more than once when ${tt.name} columns are used.`);
    if (unmatched) notes.push(`${unmatched} ${ft.name} row${unmatched > 1 ? 's have' : ' has'} a ${r.fromColumn} that is not in ${tt.name}; they show as (Blank) when grouped by ${tt.name} columns.`);
    if (!notes.length) notes.push('Every key matches once.');
    out.push({ from: `${ft.name}[${r.fromColumn}]`, to: `${tt.name}[${r.toColumn}]`, cardinality: duplicatesOnOneSide ? 'many to many' : 'many to one', unmatched, duplicatesOnOneSide, notes });
  }
  return out;
}
