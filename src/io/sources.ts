// Runs a saved query: reads its source, pushes the steps a SQL engine can do
// into the database or DuckDB (so only the needed rows travel), and applies
// the rest in MeeBI.

import type { Frame, StepContext } from '../engine/pipeline';
import { runSteps, foldSteps, uniqueName } from '../engine/pipeline';
import type { SavedQuery, QuerySource } from '../engine/queries';
import type { Raw } from '../engine/types';
import { isError } from '../engine/types';
import type { Dataset } from '../engine/model';
import { fetchRestRecords, fetchGraphqlRecords, recordsToFrame, http } from './rest';
import { dbBridge, dbResultToFrame, dialectOf, folderBridge } from './databases';
import { bigFileKind } from './duck';
import { detectDateOrder } from './csv';
import { incrementalSql, rowsAfter } from '../engine/incremental';

/** Only rows past this value of a column (incremental refresh). */
/** Rows past a watermark; `inclusive` takes rows equal to it too (late arrivals with the same timestamp). */
export interface RowsAfter { column: string; value: Raw; isDate: boolean; inclusive?: boolean }

/** The most rows a query brings into a sheet (Excel's own limit). */
export const MAX_SHEET_ROWS = 1_048_575;
export const PREVIEW_ROWS = 1000;

export function frameFromDataset(ds: Dataset): Frame {
  const rows: Raw[][] = new Array(ds.rowCount);
  for (let r = 0; r < ds.rowCount; r++) rows[r] = ds.cols.map(c => { const v = c[r]; return isError(v) ? v.code : v; });
  return { headers: [...ds.headers], rows, formats: [...ds.formats] };
}

// ── Folder ingestion ──────────────────────────────────────────────────────

const FOLDER_EXT = /\.(csv|tsv|txt|xlsx|xlsm|xlsb|xls|xltx|xltm|ods|fods|numbers|dbf|json|parquet)$/i;

/** Files picked this session, per folder name (a browser can't reopen a folder by itself). */
const folderFiles = new Map<string, File[]>();
export const rememberFolder = (folder: string, files: File[]) => folderFiles.set(folder, files);
export const folderAvailable = (folder: string) => folderFiles.has(folder);

export function folderName(files: File[]): string {
  const rel = (files[0] as File & { webkitRelativePath?: string })?.webkitRelativePath ?? '';
  return rel.split('/')[0] || 'Folder';
}

export function filterFolderFiles(files: File[], include?: string): File[] {
  const pat = include?.trim() ? new RegExp('^' + include.trim().replace(/[.+^${}()|[\]\\]/g, '\\$&').replace(/\*/g, '.*').replace(/\?/g, '.') + '$', 'i') : null;
  return files.filter(f => FOLDER_EXT.test(f.name) && !/^~\$/.test(f.name) && (!pat || pat.test(f.name))).sort((a, b) => a.name.localeCompare(b.name));
}

export async function fileToFrame(file: File, dateOrder: 'dmy' | 'mdy'): Promise<Frame> {
  if (/\.json$/i.test(file.name)) {
    const { findRows } = await import('./web');
    const j = JSON.parse(await file.text());
    return recordsToFrame(findRows(j) ?? [j], dateOrder);
  }
  if (bigFileKind(file.name) === 'parquet') {
    const { openBigFile, runBigSql } = await import('./duck');
    const src = await openBigFile(file);
    return (await runBigSql(`SELECT * FROM "${src.name}"`, MAX_SHEET_ROWS)).frame;
  }
  const { importFile } = await import('./importer');
  const res = await importFile(file, dateOrder);
  const t = res.tables[0];
  const sheet = (t && res.sheets.find(s => s.name === t.sheetName)) ?? res.sheets.find(s => s.rows.some(r => r?.some(v => v !== null && v !== '')));
  if (!sheet) return { headers: [], rows: [] };
  let top = t?.range.r1 ?? sheet.rows.findIndex(r => r?.some(v => v !== null && v !== ''));
  if (top < 0) top = 0;
  const bottom = t?.range.r2 ?? sheet.rows.length - 1;
  const c1 = t?.range.c1 ?? 0;
  const width = t ? t.range.c2 - t.range.c1 + 1 : Math.max(...sheet.rows.slice(top, top + 50).map(r => r?.length ?? 0));
  const headers: string[] = [];
  for (let c = 0; c < width; c++) headers.push(uniqueName(headers, String(sheet.rows[top]?.[c1 + c] ?? '').trim() || `Column${c + 1}`));
  const rows: Raw[][] = [];
  for (let r = top + 1; r <= bottom; r++) {
    const row = sheet.rows[r];
    if (!row || !row.some(v => v !== null && v !== '')) continue;
    rows.push(headers.map((_, c) => row[c1 + c] ?? null));
  }
  return { headers, rows, formats: headers.map((_, c) => sheet.colStyles?.[c1 + c]?.nf) };
}

/** Combine every file: columns matched by name, plus a Source.Name column with the file name. */
export async function combineFiles(files: { name: string; file: File }[], dateOrder: 'dmy' | 'mdy', onProgress?: (done: number, total: number) => void): Promise<Frame> {
  const headers: string[] = ['Source.Name'];
  const formats: (string | undefined)[] = [undefined];
  const rows: Raw[][] = [];
  let done = 0;
  // one date order for the whole folder: a file whose dates are all ambiguous (05-01-2024) follows the others
  const sample: string[] = [];
  for (const { file } of files) {
    if (!/\.(csv|tsv|txt)$/i.test(file.name)) continue;
    const text = await file.slice(0, 200_000).text();
    for (const m of text.matchAll(/(?:^|[,\t;"])\s*(\d{1,2}[-/.]\d{1,2}[-/.]\d{2,4})/gm)) sample.push(m[1]);
  }
  const order = sample.length ? detectDateOrder(sample, dateOrder) : dateOrder;
  for (const { name, file } of files) {
    const f = await fileToFrame(file, order);
    onProgress?.(++done, files.length);
    if (!f.rows.length) continue;   // empty files and notes add no columns
    const map = f.headers.map((h, i) => {
      let j = headers.findIndex(x => x.toLowerCase() === h.toLowerCase());
      if (j < 0) { j = headers.length; headers.push(h); formats.push(f.formats?.[i]); }
      return j;
    });
    for (const r of f.rows) { const out: Raw[] = new Array(headers.length).fill(null); out[0] = name; map.forEach((j, i) => { out[j] = r[i] ?? null; }); rows.push(out); }
  }
  for (const r of rows) while (r.length < headers.length) r.push(null);
  return { headers, rows, formats };
}

// ── Running a query ───────────────────────────────────────────────────────

export interface RunContext {
  dateOrder: 'dmy' | 'mdy';
  /** workbook tables by name (for Table sources, merges and appends) */
  table(name: string): Frame | null;
  /** names of the workbook tables (so big-file SQL can join them) */
  tableNames?(): string[];
}

export interface RunOutput { frame: Frame; error?: { step: number; message: string }; folded: number; total?: number; truncated?: boolean; note?: string }

async function sqlSource(src: Extract<QuerySource, { kind: 'bigfile' | 'database' }>, q: SavedQuery, limit: number, ctx: RunContext, after?: RowsAfter): Promise<{ frame: Frame; folded: number; total?: number; truncated: boolean }> {
  const base = src.kind === 'bigfile' ? (src.sql?.trim() || `SELECT * FROM "${src.view.replace(/"/g, '""')}"`) : src.sql;
  const dialect = src.kind === 'bigfile' ? 'duckdb' : dialectOf(src.conn.kind);
  const fold = foldSteps(base, src.columns, q.steps, dialect);
  // incremental refresh: when every step ran in SQL, the database only sends the newer rows
  const col = after && fold.folded === q.steps.length ? fold.columns.find(c => c.toLowerCase() === after.column.toLowerCase()) : undefined;
  if (after && col) fold.sql = incrementalSql(fold.sql, col, after.value, after.isDate, dialect, after.inclusive);
  if (src.kind === 'bigfile') {
    const { runBigSql, bigSources } = await import('./duck');
    if (!bigSources().some(s => s.name === src.view)) throw new Error(`Open ${src.fileName} again to refresh this query. A browser can only read a file you pick.`);
    await syncWorkbookTables(fold.sql, ctx);
    const r = await runBigSql(fold.sql, limit);
    return { frame: r.frame, folded: fold.folded, total: r.total, truncated: r.truncated };
  }
  const bridge = dbBridge();
  if (!bridge) throw new Error('Database connections work in the MeeBI desktop app.');
  const r = await bridge.query(src.conn, fold.sql, limit);
  return { frame: dbResultToFrame(r), folded: fold.folded, truncated: !!r.truncated };
}

/** Copy the workbook tables a big-file query mentions into DuckDB, so files and tables join. */
export async function syncWorkbookTables(sql: string, ctx: RunContext): Promise<string[]> {
  const { loadFrameIntoEngine, bigSources } = await import('./duck');
  const files = new Set(bigSources().map(b => b.name.toLowerCase()));
  const esc = (x: string) => x.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
  const used = (ctx.tableNames?.() ?? []).filter(n => !files.has(n.toLowerCase()) && new RegExp(`(^|[^A-Za-z0-9_])"?${esc(n)}"?([^A-Za-z0-9_]|$)`, 'i').test(sql));
  for (const n of used) { const f = ctx.table(n); if (f) await loadFrameIntoEngine(n, f); }
  return used;
}

/** Read the source (all rows, or a preview) before any steps run. */
export async function readSource(src: QuerySource, ctx: RunContext): Promise<Frame> {
  switch (src.kind) {
    case 'table': { const f = ctx.table(src.table); if (!f) throw new Error(`Table ${src.table} was not found in this workbook.`); return f; }
    case 'rest': return recordsToFrame(await fetchRestRecords(src), ctx.dateOrder);
    case 'graphql': return recordsToFrame(await fetchGraphqlRecords(src), ctx.dateOrder);
    case 'folder': {
      const bridge = folderBridge();
      let files: { name: string; file: File }[];
      if (src.path && bridge) files = (await bridge.read(src.path)).map(f => ({ name: f.name, file: new File([new Uint8Array(f.data)], f.name) }));
      else {
        const { reopenLocalFolder } = await import('./localFiles');
        const picked = (await reopenLocalFolder(src.folder).catch(e => { if (folderFiles.has(src.folder)) return null; throw e; })) ?? folderFiles.get(src.folder);
        if (!picked) throw new Error(`Pick the folder ${src.folder} again to refresh: use Locate folder in the query editor. A browser can only read a folder you pick.`);
        files = picked.map(f => ({ name: f.name, file: f }));
      }
      const pat = src.include?.trim();
      const keep = new Set(filterFolderFiles(files.map(f => f.file), pat).map(f => f.name));
      return combineFiles(files.filter(f => keep.has(f.name)), ctx.dateOrder);
    }
    case 'file': case 'link': case 'odata': { const { readConnectorSource } = await import('./connectorSources'); return readConnectorSource(src, ctx.dateOrder); }
    case 'm': return readMSource(src.code, ctx);
    case 'bigfile': case 'database': throw new Error('Use runSavedQuery for SQL sources.');
  }
}

/** Web.Contents in M: the same fetch as REST sources (through the desktop app when there is one). */
async function mWebFetch(req: { url: string; headers?: Record<string, string>; content?: string }): Promise<string> {
  const r = await http(req.url, req.content !== undefined ? 'POST' : 'GET', req.headers ?? {}, req.content);
  if (r.status >= 400) throw new Error(`Web.Contents: ${req.url} answered ${r.status}${r.statusText ? ` ${r.statusText}` : ''}.`);
  return r.text;
}

/**
 * Run M from the Advanced Editor against this workbook's tables. `step` stops
 * at that step of the let (for clicking it in Applied Steps).
 */
export async function readMSource(code: string, ctx: RunContext, step?: string): Promise<Frame> {
  const { runMToFrame, mErrorMessage } = await import('../engine/mEval');
  try {
    const { errors, ...frame } = await runMToFrame(code, { dateOrder: ctx.dateOrder, table: n => ctx.table(n), tableNames: () => ctx.tableNames?.() ?? [] }, mWebFetch, { step });
    void errors;
    return frame;
  } catch (e) { throw new Error(mErrorMessage(e)); }
}

/**
 * Run a query. `preview` stops at PREVIEW_ROWS rows from SQL sources (the
 * steps that can run in SQL still see all rows), `upTo` stops after that many
 * steps (for clicking a step in the Applied Steps list).
 */
export async function runSavedQuery(q: SavedQuery, ctx: RunContext, opts: { preview?: boolean; upTo?: number; cached?: Frame; after?: RowsAfter; /** set by the incremental run: the SQL part of the filter */ sqlAfter?: RowsAfter; /** called after each step that runs here (not the ones pushed into SQL) */ onStep?: (i: number, before: Frame, after: Frame) => void } = {}): Promise<RunOutput> {
  const upTo = opts.upTo ?? q.steps.length;
  const tables: StepContext = { table: n => ctx.table(n) };
  if (opts.after) {
    // the newer rows only (filtered in SQL when the source allows, and here either way)
    const out = await runSavedQuery(q, ctx, { ...opts, after: undefined, sqlAfter: opts.after });
    if (out.error) return out;
    const frame = rowsAfter(out.frame, opts.after.column, opts.after.value, opts.after.inclusive);
    return { ...out, frame, total: frame.rows.length };
  }
  if (q.source.kind === 'bigfile' || q.source.kind === 'database') {
    const head = { ...q, steps: q.steps.slice(0, upTo) };
    const limit = opts.preview ? PREVIEW_ROWS : MAX_SHEET_ROWS;
    const r = await sqlSource(q.source, head, limit, ctx, opts.sqlAfter);
    const rest = runSteps(r.frame, head.steps.slice(r.folded), tables, ctx.dateOrder, undefined, opts.onStep && ((i, b, a) => opts.onStep!(i + r.folded, b, a)));
    return {
      frame: rest.frame, folded: r.folded, total: r.total, truncated: r.truncated,
      error: rest.error && { step: rest.error.step + r.folded, message: rest.error.message },
      note: r.truncated && !opts.preview ? `The result has ${r.total?.toLocaleString() ?? 'more than a million'} rows. The first ${MAX_SHEET_ROWS.toLocaleString()} were loaded; add a Group by or a filter step to bring in a summary instead.` : undefined,
    };
  }
  const src = opts.cached ?? await readSource(q.source, ctx);
  const res = runSteps(src, q.steps, tables, ctx.dateOrder, upTo, opts.onStep);
  let frame = res.frame;
  let note: string | undefined;
  if (!opts.preview && frame.rows.length > MAX_SHEET_ROWS) { note = `The result has ${frame.rows.length.toLocaleString()} rows. The first ${MAX_SHEET_ROWS.toLocaleString()} were loaded.`; frame = { ...frame, rows: frame.rows.slice(0, MAX_SHEET_ROWS) }; }
  // a source that gave only part of its rows says so, so the result never looks complete when it is not
  if (src.partial) note = note ? `${src.partial} ${note}` : src.partial;
  return { frame, error: res.error, folded: 0, total: res.frame.rows.length, truncated: !!note, note };
}

/** Columns of the source, for the step pickers before anything has run. */
export const sourceColumns = (src: QuerySource): string[] | null => (src.kind === 'bigfile' || src.kind === 'database' ? src.columns : null);
