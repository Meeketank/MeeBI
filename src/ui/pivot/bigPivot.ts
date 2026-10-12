// Pivots on big tables: every level of rows and columns is grouped by DuckDB over all the rows (see
// runPivot), and the pivot keeps its last picture, or the preview's, until the answer is back.

import { useEffect, useReducer, useRef } from 'react';
import { useStore } from '../../store/store';
import { runPivot, type PivotResult } from '../../engine/query';
import { cachedResult } from '../../engine/columnar';
import type { PivotDef } from '../../engine/types';

interface Entry { value: PivotResult | undefined; done: boolean; wait: Promise<void> }

/** `active` is false when the pivot's table isn't big (the caller works it out in memory). */
export function useBigPivot(def: PivotDef | null, key: string): { active: boolean; res: PivotResult | undefined; pending: boolean } {
  const model = useStore(s => s.model);
  useStore(s => s.gen);
  const [, bump] = useReducer((n: number) => n + 1, 0);
  const last = useRef<PivotResult | undefined>(undefined);
  const active = !!def && !!model.wb.tables.find(t => t.id === def.tableId)?.big;
  const entry = active ? cachedResult<Entry>(model, 'bigpivot' + key, () => {
    const e: Entry = { value: undefined, done: false, wait: Promise.resolve() };
    e.wait = import('../../io/bigTables')
      .then(({ withBigAnswers }) => withBigAnswers(model, () => runPivot(model, def!), 2, { totals: false }))
      .then(r => { e.value = r; })
      .catch(err => { e.value = { rows: [], cols: [], cells: [], error: (err as Error)?.message ?? String(err) }; })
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
