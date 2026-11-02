// Power Query-style table transforms. Each returns a header row + data rows
// that the store writes to a new sheet as a new table.

import type { Raw, Value, Agg } from './types';
import { isError } from './types';
import type { Dataset } from './model';
import { Acc, keyOf } from './model';

export type Grid = Raw[][];

const raw = (v: Value): Raw => (isError(v) ? v.code : v);

export function groupBy(ds: Dataset, keys: string[], aggs: { column: string; agg: Agg; as?: string }[]): Grid {
  const ki = keys.map(k => ds.colIndex.get(k.toLowerCase())!);
  const ai = aggs.map(a => ds.colIndex.get(a.column.toLowerCase())!);
  const groups = new Map<string, { keys: Value[]; accs: Acc[] }>();
  for (let r = 0; r < ds.rowCount; r++) {
    const kv = ki.map(i => ds.cols[i][r]);
    const k = kv.map((v, j) => keyOf(v, ds.types[ki[j]]).key).join('\u0001');
    let g = groups.get(k);
    if (!g) { g = { keys: kv, accs: aggs.map(a => new Acc(a.agg)) }; groups.set(k, g); }
    ai.forEach((i, j) => g!.accs[j].add(ds.cols[i][r]));
  }
  const header: Raw[] = [...keys, ...aggs.map(a => a.as || `${a.agg === 'countDistinct' ? 'Distinct' : a.agg[0].toUpperCase() + a.agg.slice(1)} of ${a.column}`)];
  return [header, ...[...groups.values()].map(g => [...g.keys.map(raw), ...g.accs.map(a => a.result())])];
}

export function unpivot(ds: Dataset, keep: string[], attrName = 'Attribute', valueName = 'Value'): Grid {
  const keepI = keep.map(k => ds.colIndex.get(k.toLowerCase())!);
  const other = ds.headers.map((h, i) => ({ h, i })).filter(x => !keepI.includes(x.i));
  const out: Grid = [[...keep, attrName, valueName]];
  for (let r = 0; r < ds.rowCount; r++) {
    for (const o of other) {
      const v = ds.cols[o.i][r];
      if (v === null || v === '') continue;
      out.push([...keepI.map(i => raw(ds.cols[i][r])), o.h, raw(v)]);
    }
  }
  return out;
}

export type JoinKind = 'left' | 'inner' | 'full' | 'anti';

export function merge(left: Dataset, right: Dataset, leftKey: string, rightKey: string, kind: JoinKind, rightCols: string[]): Grid {
  const li = left.colIndex.get(leftKey.toLowerCase())!, ri = right.colIndex.get(rightKey.toLowerCase())!;
  const rc = rightCols.map(c => right.colIndex.get(c.toLowerCase())!);
  const index = new Map<string, number[]>();
  for (let r = 0; r < right.rowCount; r++) { const k = keyOf(right.cols[ri][r], 'text').key; const l = index.get(k) ?? []; l.push(r); index.set(k, l); }
  const taken = new Set(left.headers.map(h => h.toLowerCase()));
  const rHeaders = rightCols.map(c => { let n = c; while (taken.has(n.toLowerCase())) n = `${right.table.name}.${c}`; taken.add(n.toLowerCase()); return n; });
  const out: Grid = [[...left.headers, ...(kind === 'anti' ? [] : rHeaders)]];
  const matched = new Set<number>();
  for (let r = 0; r < left.rowCount; r++) {
    const lrow = left.cols.map(c => raw(c[r]));
    // a blank key matches nothing: blank rows on both sides would otherwise pair up and multiply
    const lv = left.cols[li][r];
    const hits = lv === null || lv === undefined || (typeof lv === 'string' && !lv.trim()) ? undefined : index.get(keyOf(lv, 'text').key);
    if (kind === 'anti') { if (!hits) out.push(lrow); continue; }
    if (!hits) { if (kind !== 'inner') out.push([...lrow, ...rc.map(() => null)]); continue; }
    for (const h of hits) { matched.add(h); out.push([...lrow, ...rc.map(i => raw(right.cols[i][h]))]); }
  }
  if (kind === 'full') {
    for (let r = 0; r < right.rowCount; r++) {
      if (matched.has(r)) continue;
      const row: Raw[] = left.headers.map((_, i) => (i === li ? raw(right.cols[ri][r]) : null));
      out.push([...row, ...rc.map(i => raw(right.cols[i][r]))]);
    }
  }
  return out;
}

export function append(sets: Dataset[]): Grid {
  const headers: string[] = [];
  for (const ds of sets) for (const h of ds.headers) if (!headers.some(x => x.toLowerCase() === h.toLowerCase())) headers.push(h);
  const out: Grid = [headers];
  for (const ds of sets) {
    const map = headers.map(h => ds.colIndex.get(h.toLowerCase()));
    for (let r = 0; r < ds.rowCount; r++) out.push(map.map(i => (i === undefined ? null : raw(ds.cols[i][r]))));
  }
  return out;
}

/** Keep rows matching a predicate and a subset/order of columns. */
export function selectRows(ds: Dataset, columns: string[], keep: (r: number) => boolean): Grid {
  const idx = columns.map(c => ds.colIndex.get(c.toLowerCase())!);
  const out: Grid = [columns];
  for (let r = 0; r < ds.rowCount; r++) if (keep(r)) out.push(idx.map(i => raw(ds.cols[i][r])));
  return out;
}
