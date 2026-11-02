// Glue between saved queries and the workbook: run a query, load its result
// into its table, and Refresh All (only ever when the user clicks).

import { useStore } from '../../store/store';
import { useUi } from '../../store/ui';
import type { SavedQuery, QuerySource } from '../../engine/queries';
import type { Frame } from '../../engine/pipeline';
import { newId } from '../../engine/address';
import { frameFromDataset, runSavedQuery, type RunContext, type RunOutput, type RowsAfter } from '../../io/sources';
import { appendRows, incrementalBlocker, watermark, INCREMENTAL_LIMITS } from '../../engine/incremental';
import { colIndex } from '../../engine/pipeline';
import { formatValue } from '../../engine/format';
import { mText } from '../../engine/powerQueryM';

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

/**
 * Point a file or folder query at the file again (after a reload, or when it moved). Keeps a
 * handle where the browser allows, so later refreshes read it without asking. Null when cancelled.
 */
export async function locateSource(src: QuerySource): Promise<QuerySource | null> {
  const { pickLocalFile, pickLocalFolder, pickWithInput } = await import('../../io/localFiles');
  if (src.kind === 'file') {
    const ext = src.fileName.match(/\.[a-z0-9]+$/i)?.[0];
    let f = await pickLocalFile(ext ? [ext] : undefined);
    if (f === undefined) f = (await pickWithInput({ accept: ext }))?.[0] ?? null;
    if (!f) return null;
    const { rememberFile } = await import('../../io/connectorSources');
    // the query keeps its own key, so locating it again never takes over another query's file of the same name
    const key = rememberFile(f, f.name === src.fileName ? src.fileKey : undefined);
    const { fileKey: _old, ...rest } = src;
    void _old;
    return { ...rest, fileName: f.name, ...(key !== f.name ? { fileKey: key } : {}) };
  }
  if (src.kind === 'folder') {
    const { rememberFolder, folderName } = await import('../../io/sources');
    let r = await pickLocalFolder();
    if (r === undefined) { const files = await pickWithInput({ folder: true }); r = files ? { name: folderName(files), files } : null; }
    if (!r) return null;
    rememberFolder(r.name, r.files);
    return { ...src, folder: r.name, path: undefined };
  }
  return null;
}

export function openQueryEditor(q: SavedQuery, opts: { advanced?: boolean } = {}) { useUi.getState().open('queryEditor', { query: q, advanced: opts.advanced }); }

/** A new query written in M, opened in the Advanced Editor (from a workbook table when one is given). */
export function openBlankMQuery(table?: string) {
  const code = table
    ? `let\n    Source = Excel.CurrentWorkbook(){[Name = ${mText(table)}]}[Content]\nin\n    Source`
    : 'let\n    Source = Excel.CurrentWorkbook()\nin\n    Source';
  openQueryEditor(newQuery(table ? `${table} M` : 'Query', { kind: 'm', code }), { advanced: true });
}

/** For a query set to refresh incrementally: the rows already loaded and where the new ones start. */
function incrementalPlan(q: SavedQuery): { old: Frame; after: RowsAfter } | null {
  if (!q.incremental?.column || !q.tableId || incrementalBlocker(q.steps)) return null;
  const s = useStore.getState();
  const ds = s.wb.tables.some(t => t.id === q.tableId) ? s.model.dataset(q.tableId) : null;
  if (!ds?.rowCount) return null;
  const old = frameFromDataset(ds);
  const i = colIndex(old, q.incremental.column);
  if (i < 0) return null;
  const value = watermark(old, q.incremental.column);
  return value === null ? null : { old, after: { column: q.incremental.column, value, isDate: ds.types[i] === 'date', inclusive: true } };
}

/**
 * Run a query and put the result in its table. Returns the run output, or throws. A query set to
 * refresh incrementally only reads the rows past the highest value already loaded and adds them.
 */
/** The latest run of each query: an older run that finishes later must not put its rows back. */
const latestRun = new Map<string, number>();
let runs = 0;

/** The rows of a query's table right now, to see whether someone edited them while it ran. */
function tableRows(tableId: string | undefined): unknown {
  if (!tableId) return null;
  const s = useStore.getState();
  const t = s.wb.tables.find(x => x.id === tableId);
  return t ? s.wb.sheets.find(sh => sh.id === t.sheetId)?.rows ?? null : null;
}

export async function loadQuery(q: SavedQuery): Promise<RunOutput> {
  const s = useStore.getState();
  if (!s.wb.queries?.some(x => x.id === q.id)) s.saveQuery(q);
  const plan = incrementalPlan(q);
  const run = ++runs;
  latestRun.set(q.id, run);
  const wbId = s.wb.id, rowsBefore = tableRows(q.tableId);
  const out = await runSavedQuery(q, runContext(), plan ? { after: plan.after } : {});
  // while it ran: another refresh of the same query started, the workbook changed, or the table was edited
  if (latestRun.get(q.id) !== run) throw new Error('A newer refresh of this query started, so this one\'s rows were not used.');
  if (useStore.getState().wb.id !== wbId) throw new Error('Another workbook was opened while the query ran, so its rows were not loaded.');
  if (q.tableId && tableRows(q.tableId) !== rowsBefore) throw new Error('The table was edited while the query ran, so its rows were not loaded over those edits. Refresh again to replace the table with the source.');
  if (out.error) throw new Error(`Step ${out.error.step + 1} failed: ${out.error.message}`);
  if (!out.frame.headers.length) throw new Error('The query returned no columns.');
  const frame = plan ? appendRows(plan.old, out.frame, { column: plan.after.column, value: plan.after.value }) : out.frame;
  useStore.getState().loadQueryResult(q.id, frame.headers, frame.rows, frame.formats);
  if (q.incremental) {
    const last = watermark(frame, q.incremental.column);
    const cur = useStore.getState().wb.queries?.find(x => x.id === q.id) ?? q;
    useStore.getState().saveQuery({ ...cur, incremental: { ...q.incremental, last } });
  }
  if (!plan) return out;
  const was = typeof plan.after.value === 'number' && plan.after.isDate ? formatValue(plan.after.value, 'dd-mm-yyyy').text : String(plan.after.value);
  const added = frame.rows.length - plan.old.rows.length;
  const newCols = frame.headers.length - plan.old.headers.length;
  return { ...out, frame, note: `Added ${Math.max(0, added).toLocaleString()} new row${added === 1 ? '' : 's'} from ${plan.after.column} ${was} on${newCols > 0 ? `, and ${newCols} new column${newCols === 1 ? '' : 's'} (${frame.headers.slice(plan.old.headers.length).join(', ')}), blank on the earlier rows` : ''}. ${INCREMENTAL_LIMITS}${out.note ? ` ${out.note}` : ''}` };
}

/** Connections saved in a workbook from a file run only once the person trusts it. */
async function allowConnections(): Promise<boolean> {
  const { confirmWorkbookCode } = await import('../../macros/runtime');
  return confirmWorkbookCode('Refreshing its data connections');
}

export async function refreshQuery(id: string, quiet = false): Promise<boolean> {
  const s = useStore.getState();
  const q = s.wb.queries?.find(x => x.id === id);
  if (!q) return false;
  // a workbook from a file: its connections were set up by someone else, so ask first
  if (!quiet && !(await allowConnections())) return false;
  try {
    const out = await loadQuery(q);
    if (!quiet) s.toast(`Refreshed ${q.name}: ${out.frame.rows.length.toLocaleString()} rows.${out.note ? ` ${out.note}` : ''}`, out.note ? 'info' : 'success');
    // a refresh the person asked for can set off their "when it is refreshed" automations
    if (!quiet) announceRefresh([q.id]);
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
  const pivots = s.wb.pivots.filter(p => p.place).length;
  if (!queries.length && !web.length) {
    if (pivots) { await s.refreshPivots(); s.toast(`Refreshed ${pivots} PivotTable${pivots === 1 ? '' : 's'}.`, 'success'); return; }
    s.toast('Nothing to refresh yet. Use Get data to connect a source; it refreshes only when you click Refresh.', 'info');
    return;
  }
  if (!(await allowConnections())) return;
  const failed: string[] = [];
  let ok = 0;
  const done: string[] = [];
  for (const q of queries) {
    try { await loadQuery(useStore.getState().wb.queries?.find(x => x.id === q.id) ?? q); ok++; done.push(q.id); }
    catch (e) { failed.push(`${q.name} (${(e as Error).message})`); }
  }
  if (web.length) {
    const { refreshTableFromWeb } = await import('../insights/Automation');
    for (const t of web) { if (await refreshTableFromWeb(t.id, true)) ok++; else failed.push(t.name); }
  }
  if (done.length) announceRefresh(done);
  if (pivots) await useStore.getState().refreshPivots();
  if (failed.length) s.toast(`Refreshed ${ok} of ${ok + failed.length}. Not refreshed: ${failed.join('; ')}`, 'error');
  else s.toast(`Refreshed ${ok} ${ok === 1 ? 'source' : 'sources'}. Reports and pivots are up to date.`, 'success');
}

/** Tells automations (see src/macros/automationWatch.ts) which queries the person just refreshed. */
function announceRefresh(queries: string[]) {
  if (typeof window !== 'undefined') window.dispatchEvent(new CustomEvent('meebi:refreshed', { detail: { queries } }));
}
