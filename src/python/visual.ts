// The data a report's Python visual gets as `dataset`.

import { isError, type Value } from '../engine/types';
import type { QueryResult } from '../engine/query';
import { BLANK_KEY, type CatKey } from '../engine/model';
import type { PyCell, PyVisualData } from './core';

export interface DatasetField {
  /** the column name in `dataset` */
  name: string;
  /** 'number', 'date', 'text' or 'bool' */
  type: string;
  /** a grouped column (a key of each row) or a summarised value */
  kind: 'key' | 'value';
}

/** A grouping key back as the value it stands for (numbers and dates stay numbers). */
function keyValue(k: CatKey | undefined, type: string): PyCell {
  if (!k || k.key === BLANK_KEY) return null;
  if (k.key.startsWith('e:')) return { $error: k.label };
  if ((type === 'number' || type === 'date') && typeof k.sort === 'number' && (k.key.startsWith('n') || (type === 'date' && /^d\d/.test(k.key)))) return k.sort;
  if (type === 'bool' && k.key.startsWith('b')) return k.key === 'btrue';
  return k.label;
}

const cellOf = (v: Value): PyCell => (isError(v) ? { $error: v.code } : v);

/**
 * A visual's grouped result as `dataset` columns: one row per distinct combination
 * of its columns (as Power BI does), the values summarised for each. Names that
 * repeat get a number so every column can be told apart.
 */
export function pythonDataset(res: QueryResult, fields: DatasetField[]): PyVisualData {
  const keys = fields.filter(f => f.kind === 'key');
  const vals = fields.filter(f => f.kind === 'value');
  const seen = new Map<string, number>();
  const unique = (n: string) => { const c = seen.get(n) ?? 0; seen.set(n, c + 1); return c ? `${n} (${c + 1})` : n; };
  const headers = [...keys, ...vals].map(f => unique(f.name || 'Column'));
  const cols: PyCell[][] = [...keys, ...vals].map(() => []);
  // a visual with only values has one row: the totals
  const rows = keys.length ? res.rows : res.rows.length ? res.rows.slice(0, 1) : [{ keys: [], values: res.totals }];
  for (const r of rows) {
    keys.forEach((f, i) => cols[i].push(keyValue(r.keys[i], f.type)));
    vals.forEach((_, j) => cols[keys.length + j].push(cellOf(r.values[j] ?? null)));
  }
  // a key whose grouping is a date level (year, month name…) is text unless it came back as a number
  const types = [...keys, ...vals].map((f, i) => (f.type === 'date' && cols[i].some(x => typeof x === 'string') ? 'text' : f.type));
  return { headers, types, cols };
}

