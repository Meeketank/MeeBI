// Glue between saved queries and the workbook: run a query, load its result
// into its table, and Refresh All (only ever when the user clicks).

import { useStore } from '../../store/store';
import { useUi } from '../../store/ui';
import type { SavedQuery } from '../../engine/queries';
import type { Frame } from '../../engine/pipeline';
import { newId } from '../../engine/address';
import { frameFromDataset, runSavedQuery, type RunContext, type RunOutput } from '../../io/sources';

export function runContext(): RunContext {
  const s = useStore.getState();
  return {
    dateOrder: s.wb.settings.dateOrder === 'mdy' ? 'mdy' : 'dmy',
    table: (name: string): Frame | null => {
      const t = s.wb.tables.find(x => x.name.toLowerCase() === name.trim().toLowerCase());
      const ds = t && s.model.dataset(t.id);
      return ds ? frameFromDataset(ds) : null;
    },
    tableNames: () => s.wb.tables.map(t => t.name),
  };
}

export const newQuery = (name: string, source: SavedQuery['source']): SavedQuery => ({ id: newId('q'), name: safeName(name), source, steps: [] });

/** Table names are used in formulas (Sales[Amount]), so keep them simple. */
export function safeName(n: string): string {
  const x = n.replace(/[^A-Za-z0-9_ ]+/g, ' ').replace(/\s+/g, ' ').trim().slice(0, 60);
  return x ? (/^\d/.test(x) ? `Query ${x}` : x) : 'Query';
}

export function openQueryEditor(q: SavedQuery) { useUi.getState().open('queryEditor', { query: q }); }

/** Run a query fully and put the result in its table. Returns the run output, or throws. */
export async function loadQuery(q: SavedQuery): Promise<RunOutput> {
  const s = useStore.getState();
  if (!s.wb.queries?.some(x => x.id === q.id)) s.saveQuery(q);
  const out = await runSavedQuery(q, runContext());
  if (out.error) throw new Error(`Step ${out.error.step + 1} failed: ${out.error.message}`);
  if (!out.frame.headers.length) throw new Error('The query returned no columns.');
  useStore.getState().loadQueryResult(q.id, out.frame.headers, out.frame.rows, out.frame.formats);
  return out;
}

export async function refreshQuery(id: string, quiet = false): Promise<boolean> {
  const s = useStore.getState();
  const q = s.wb.queries?.find(x => x.id === id);
  if (!q) return false;
  try {
    const out = await loadQuery(q);
    if (!quiet) s.toast(`Refreshed ${q.name}: ${out.frame.rows.length.toLocaleString()} rows.${out.note ? ` ${out.note}` : ''}`, out.note ? 'info' : 'success');
    return true;
  } catch (e) {
    s.toast(`Couldn't refresh ${q.name}: ${(e as Error).message}`, 'error');
    return false;
  }
}

/** Refresh every query and every web-linked table, one after another. */
export async function refreshAll(): Promise<void> {
  const s = useStore.getState();
  const queries = s.wb.queries ?? [];
  const web = s.wb.tables.filter(t => t.web);
  if (!queries.length && !web.length) { s.toast('Nothing to refresh yet. Use Get data to connect a source; it refreshes only when you click Refresh.', 'info'); return; }
  const failed: string[] = [];
  let ok = 0;
  for (const q of queries) {
    try { await loadQuery(useStore.getState().wb.queries?.find(x => x.id === q.id) ?? q); ok++; }
    catch (e) { failed.push(`${q.name} (${(e as Error).message})`); }
  }
  if (web.length) {
    const { refreshTableFromWeb } = await import('../insights/Automation');
    for (const t of web) { if (await refreshTableFromWeb(t.id, true)) ok++; else failed.push(t.name); }
  }
  if (failed.length) s.toast(`Refreshed ${ok} of ${ok + failed.length}. Not refreshed: ${failed.join('; ')}`, 'error');
  else s.toast(`Refreshed ${ok} ${ok === 1 ? 'source' : 'sources'}. Reports and pivots are up to date.`, 'success');
}
