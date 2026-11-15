// Visuals that say nothing: a bar chart where every bar is the same height ("all four groups at 4%"),
// a chart where only one group has a value, or a total of an identifier (the sum of SKU numbers).
// Dashboards made automatically leave these out, so every chart on the page answers something.

import type { Visual, FieldRef } from './types';
import type { Model } from './model';
import { runQuery } from './query';
import { BLANK_KEY } from './model';
import { isIdentifierColumn } from './understand';

const COMPARE = new Set(['bar', 'column', 'pie', 'donut', 'treemap', 'funnel', 'stackedBar', 'stackedColumn', 'clusteredBar', 'clusteredColumn']);

/** A value that adds up or averages an identifier column (SKU, UPC/EAN, tariff code, catalog number). */
export function aggregatesIdentifier(model: Model, f: FieldRef): boolean {
  if (!f.column || f.measure || !f.agg || !['sum', 'avg', 'median', 'stdev', 'var'].includes(f.agg)) return false;
  const ds = model.dataset(f.table ?? '');
  if (!ds) return false;
  const k = ds.headers.findIndex(h => h.trim().toLowerCase() === f.column!.trim().toLowerCase());
  return k >= 0 && isIdentifierColumn(ds.headers[k], ds.cols[k]);
}

/** Why a visual would show nothing worth reading, or null when it is worth keeping. */
export function uselessVisual(model: Model, v: Visual): string | null {
  const values = v.values.filter(f => !aggregatesIdentifier(model, f));
  if (v.values.length && !values.length) return 'adds up an identifier';
  if (!COMPARE.has(v.type) || v.category.length !== 1 || v.series || !values.length) return null;
  const ds = v.category[0].table ? model.dataset(v.category[0].table) : undefined;
  // a big table's groups are worked out later, from all its rows; never held up here
  if (ds?.table.big) return null;
  try {
    const res = runQuery(model, { category: v.category, values: [values[0]], filters: v.filters ?? [] });
    const ys: number[] = [];
    for (const r of res.rows) {
      if (r.keys[0]?.key === BLANK_KEY) continue;
      const y = r.values[0];
      if (typeof y === 'number' && isFinite(y) && y !== 0) ys.push(y);
    }
    if (ys.length < 2) return res.rows.length >= 2 ? 'only one group has a value' : null;
    const lo = Math.min(...ys), hi = Math.max(...ys);
    if (hi - lo <= Math.abs(hi) * 1e-9) return 'every group has the same value';
  } catch { return null; }
  return null;
}

/** The visuals worth keeping, with identifier totals dropped from the values that remain. */
export function keepUseful(model: Model, visuals: Visual[]): Visual[] {
  const out: Visual[] = [];
  for (const v of visuals) {
    if (uselessVisual(model, v)) continue;
    const values = v.values.filter(f => !aggregatesIdentifier(model, f));
    out.push(values.length === v.values.length ? v : { ...v, values });
  }
  return out;
}
