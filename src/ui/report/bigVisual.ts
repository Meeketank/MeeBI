// Visuals on big tables: the query goes to DuckDB (in its own worker) and the
// visual keeps its last picture until the answer is back. Answers are kept per
// data version like every other visual result.

import { useEffect, useReducer, useRef } from 'react';
import { useStore } from '../../store/store';
import { runQuery, type QueryInput, type QueryResult } from '../../engine/query';
import { cachedResult } from '../../engine/columnar';
import { bigTableFor, runBigVisualQuery } from '../../io/bigTables';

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
    e.wait = runBigVisualQuery(model, q!)
      // a query SQL cannot express runs in memory on the preview rows
      .then(r => { e.value = r ?? runQuery(model, q!); })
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
