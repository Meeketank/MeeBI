// Visuals on big tables: the query goes to DuckDB (in its own worker) and the
// visual keeps its last picture until the answer is back. Answers are kept per
// data version like every other visual result.

import { useEffect, useReducer, useRef, useState } from 'react';
import { useStore } from '../../store/store';
import { runQuery, type QueryInput, type QueryResult } from '../../engine/query';
import { cachedResult } from '../../engine/columnar';
import { bigTableFor, runBigVisualQuery, previewFallback } from '../../io/bigTables';
import { bigTotals } from '../../engine/bigStats';
import { applyTableCalcs, withoutTableCalcs } from '../../engine/tableCalc';

interface Entry { value: QueryResult | null | undefined; done: boolean; wait: Promise<void> }

const friendly = (e: unknown) => ((e as Error)?.message ?? String(e)).replace(/^(Error|Binder Error|Parser Error|Catalog Error|Conversion Error):\s*/i, '').split('\n')[0];

/** `active` is false when the query does not touch a big table (the caller runs it in memory). */
export function useBigVisualQuery(q: QueryInput | null, key: string): { active: boolean; res: QueryResult | null | undefined; pending: boolean } {
  const model = useStore(s => s.model);
  useStore(s => s.gen);
  const [, bump] = useReducer((n: number) => n + 1, 0);
  const last = useRef<QueryResult | null | undefined>(undefined);
  const active = !!q && !!bigTableFor(model, q);
  const entry = active ? cachedResult<Entry>(model, 'big' + key, () => {
    const e: Entry = { value: undefined, done: false, wait: Promise.resolve() };
    e.wait = runBigVisualQuery(model, { ...q!, values: withoutTableCalcs(q!.values) })
      // a query SQL cannot express runs in memory only when the preview holds every row
      .then(r => { e.value = r ? applyTableCalcs(r, q!.values) : previewFallback(model, q!, () => runQuery(model, q!)); })
      .catch(err => { e.value = { rows: [], totals: [], seriesKeys: [], error: friendly(err) }; })
      .finally(() => { e.done = true; });
    return e;
  }) : null;
  useEffect(() => {
    if (!entry || entry.done) return;
    let live = true;
    void entry.wait.then(() => { if (live) bump(); });
    return () => { live = false; };
  }, [entry]);
  if (!entry) return { active: false, res: undefined, pending: false };
  if (entry.done) { last.current = entry.value; return { active: true, res: entry.value, pending: false }; }
  return { active: true, res: last.current, pending: true };
}

/**
 * Column totals of every big table (filled cells, different values, ranges over all rows), worked
 * out once per version of the rows, so profiles and recommendations read the whole table rather
 * than the preview. True once they are in, or could not be worked out (the file has to be picked
 * again), so callers never wait for ever.
 */
export function useBigTotals(): boolean {
  const model = useStore(s => s.model);
  const tables = useStore(s => s.wb.tables);
  const need = tables.some(t => t.big && !bigTotals(t));
  const [tried, setTried] = useState<unknown>(null);
  useEffect(() => {
    if (!need) return;
    let live = true;
    void import('../../io/bigStats').then(m => m.loadAllBigTotals(model)).catch(() => undefined).finally(() => { if (live) setTried(tables); });
    return () => { live = false; };
  }, [need, model, tables]);
  return !need || tried === tables;
}
