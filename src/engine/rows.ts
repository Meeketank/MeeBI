// Row-level reads for visuals that need every value rather than a total per group: histograms,
// box plots and key influencers. Filters (slicers, cross-filters, page filters) apply the same
// way as in grouped queries, through relationships.

import type { FieldRef, Value, VisualFilter } from './types';
import type { Model, CatKey, ColType } from './model';
import { BLANK_KEY } from './model';

export interface RowColumn { field: FieldRef; type: ColType; values: Value[]; keys?: CatKey[] }
export interface RowSet { base: string; rows: number[]; cols: RowColumn[]; error?: string }

/** The table a set of fields is read from: the one the others can be reached from (the fact table). */
export function rowBase(model: Model, fields: FieldRef[]): string | null {
  const tables = [...new Set(fields.map(f => f.table).filter((t): t is string => !!t))];
  for (const t of [...tables, ...model.wb.tables.map(x => x.id)]) {
    const r = model.reachable(t);
    if (tables.every(x => r.has(x))) return t;
  }
  return null;
}

/**
 * Every kept row of the base table with the value of each field (followed through relationships),
 * at most `limit` rows. Date levels on a field give category keys too (`keys`).
 */
export function readRows(model: Model, fields: FieldRef[], filters: VisualFilter[], limit = 200_000): RowSet {
  const base = rowBase(model, fields);
  if (!base) return { base: '', rows: [], cols: [], error: 'These fields are not related. Add a relationship in Data > Relationships.' };
  const ds = model.dataset(base);
  if (!ds) return { base, rows: [], cols: [], error: 'Table not found.' };
  const mask = model.masksFor(filters).get(base);
  const rows: number[] = [];
  for (let r = 0; r < ds.rowCount && rows.length < limit; r++) if (!mask || mask[r]) rows.push(r);
  const cols: RowColumn[] = [];
  for (const f of fields) {
    if (!f.table || !f.column) return { base, rows, cols, error: 'Use columns here, not measures.' };
    const c = model.column(f.table, f.column);
    const map = model.rowMapper(base, f.table);
    if (!c || !map) return { base, rows, cols, error: `Column ${f.column} can't be reached from ${ds.table.name}.` };
    const src = c.ds.cols[c.idx];
    const fk = model.fieldKeys(f);
    const values: Value[] = new Array(rows.length);
    const keys: CatKey[] | undefined = fk ? new Array(rows.length) : undefined;
    rows.forEach((r, i) => {
      const t = map(r);
      values[i] = t < 0 ? null : src[t];
      if (keys) keys[i] = t < 0 ? { key: BLANK_KEY, label: '(Blank)', sort: '￿' } : fk![t];
    });
    cols.push({ field: f, type: c.ds.types[c.idx], values, keys });
  }
  return { base, rows, cols };
}
