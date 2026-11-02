// The big-data engine: DuckDB compiled to WebAssembly, running in its own
// background worker. It reads CSV, Parquet and JSON files straight from disk
// in slices (the file is never copied into memory as a whole), so files with
// tens of millions of rows can be queried with SQL in a second or two. Only
// the result of a query is brought into the workbook.
//
// Everything is bundled with the app (no CDN), so it works offline, and it is
// loaded the first time it is needed, so normal start-up stays fast.
//
// The engine's database lives in a file on this device's disk (the browser's private file storage,
// OPFS), not in the page's memory, so a table of any size the disk can hold is loaded in full and
// can be edited: DuckDB keeps only the parts it is working on in memory, as Excel does. The tables
// stay on disk after the page closes, so a big table opens again at once. Where that storage isn't
// available (an older browser, or the app already open in another tab) the database is in memory,
// and files too big for it are read from the file per query instead.

import type { Frame } from '../engine/pipeline';
import type { Raw } from '../engine/types';
import { arrowToFrame, type ArrowTable } from './arrowFrame';
import { csvField } from '../engine/bigQuery';
import { editSql, undoSql, sharedSteps, recalcSql, columnsAfter, ridClash, RID, type BigEdit } from '../engine/bigEdits';

type Duck = typeof import('@duckdb/duckdb-wasm');
type AsyncDuckDB = import('@duckdb/duckdb-wasm').AsyncDuckDB;
type AsyncConn = import('@duckdb/duckdb-wasm').AsyncDuckDBConnection;

export interface BigColumn { name: string; type: string }
export interface BigSource {
  name: string; fileName: string; kind: 'csv' | 'parquet' | 'json'; rows: number; columns: BigColumn[]; bytes: number;
  /**
   * loaded into DuckDB's own columnar store (on disk, or in memory when there is no disk storage),
   * so it can be edited; false when it is read from the file per query (too big for memory)
   */
  inMemory: boolean;
}

// with the database in memory: a 1 GB CSV usually takes a third of that in DuckDB's compressed
// columns; past this (or when memory runs out) the file is read per query instead
const MEMORY_LIMIT = 1_200_000_000;
/** The database file in the browser's private storage. */
const DB_PATH = 'opfs://meebi-big.duckdb';
/** Which big tables the database file holds, with the edits each carries (so they open again at once). */
const META = '__meebi_tables';

let ready: Promise<{ duck: Duck; db: AsyncDuckDB; conn: AsyncConn }> | null = null;
/** Is the database on disk (true) or in memory? */
let onDisk = false;
const sources = new Map<string, BigSource>();
/** The file each big table was read from, so it can be read again (to take back deleted rows). */
const files = new Map<string, File>();
/** The edits each DuckDB table carries now, in order. */
const applied = new Map<string, BigEdit[]>();
/** Edits to one table run one after another. */
const syncing = new Map<string, Promise<void>>();

export function bigFileKind(name: string): BigSource['kind'] | null {
  const n = name.toLowerCase();
  if (/\.(parquet|pq)$/.test(n)) return 'parquet';
  if (/\.(csv|tsv|txt)(\.gz)?$/.test(n)) return 'csv';
  if (/\.(json|jsonl|ndjson)(\.gz)?$/.test(n)) return 'json';
  return null;
}

/** A SQL-safe view name from a file name: "Sales 2024 (final).csv" → sales_2024_final */
export function viewName(fileName: string, taken: Iterable<string> = sources.keys()): string {
  const base = (fileName.replace(/\.(gz)$/i, '').replace(/\.[a-z0-9]+$/i, '').toLowerCase().replace(/[^a-z0-9]+/g, '_').replace(/^_+|_+$/g, '') || 'data').replace(/^(\d)/, 't_$1');
  const used = new Set([...taken].map(x => x.toLowerCase()));
  if (!used.has(base)) return base;
  for (let i = 2; ; i++) if (!used.has(`${base}_${i}`)) return `${base}_${i}`;
}

const qi = (s: string) => '"' + s.replace(/"/g, '""') + '"';
const qs = (s: string) => `'${s.replace(/'/g, "''")}'`;

async function engine() {
  if (!ready) {
    ready = (async () => {
      const duck = await import('@duckdb/duckdb-wasm');
      const [{ default: wasm }, { default: workerUrl }] = await Promise.all([
        import('@duckdb/duckdb-wasm/dist/duckdb-eh.wasm?url'),
        import('@duckdb/duckdb-wasm/dist/duckdb-browser-eh.worker.js?url'),
      ]);
      const start = async (path?: string) => {
        const db = new duck.AsyncDuckDB(new duck.VoidLogger(), new Worker(workerUrl));
        await db.instantiate(wasm);
        try {
          await db.open({ ...(path ? { path, accessMode: duck.DuckDBAccessMode.READ_WRITE } : {}), query: { castBigIntToDouble: true, castDecimalToDouble: true } });
          return db;
        } catch (e) { await db.terminate().catch(() => undefined); throw e; }
      };
      let db: AsyncDuckDB;
      try {
        if (typeof navigator === 'undefined' || !navigator.storage?.getDirectory) throw new Error('no private file storage');
        // just after a reload the page before may still hold the file for a moment
        for (let i = 0; ; i++) {
          try { db = await start(DB_PATH); break; }
          catch (e) { if (i >= 5 || !/access handle|NoModificationAllowed|locked/i.test(String(e))) throw e; await new Promise(r => setTimeout(r, 400 * (i + 1))); }
        }
        onDisk = true;
      } catch (e) {
        // no disk storage here, or the database is open in another tab
        console.info('Big tables are held in memory in this tab:', String(e));
        db = await start();
        onDisk = false;
        // said once, with the reason: this tab can hold less and keeps nothing after a reload
        memoryReason = /access handle|NoModificationAllowed|locked/i.test(String(e))
          ? 'MeeBI is open in another tab, which is using the big-data store on this device. In this tab big tables are held in memory: they hold less and are not kept after a reload. Close the other tab and reload this one to use the store.'
          : 'This browser has no storage for the big-data store, so big tables are held in memory: they hold less and are not kept after a reload.';
      }
      const conn = await db.connect();
      if (onDisk) await tidy(conn).catch(e => console.warn('tidying the big-table database', String(e)));
      return { duck, db, conn };
    })();
    ready.catch(() => { ready = null; });
  }
  return ready;
}

export const bigEngineLoaded = () => !!ready;

let memoryReason: string | null = null, memoryToldAt = 0;
/** Why big tables are in memory in this tab instead of on disk, the first time it is asked after the engine started (null otherwise). */
export function bigMemoryNotice(): string | null {
  if (!memoryReason || memoryToldAt) return null;
  memoryToldAt = Date.now();
  return memoryReason;
}

/**
 * On a database file from before: keep the big tables it lists, and drop everything else (summary
 * tables and copies of workbook tables are made again when they're needed).
 */
async function tidy(conn: AsyncConn) {
  await conn.query(`CREATE TABLE IF NOT EXISTS ${META} (view VARCHAR PRIMARY KEY, source VARCHAR, edits VARCHAR)`);
  const kept = new Set(arrowToFrame(await conn.query(`SELECT view FROM ${META}`) as unknown as ArrowTable).rows.map(r => String(r[0])));
  const all = arrowToFrame(await conn.query(`SELECT table_name, table_type FROM information_schema.tables WHERE table_schema = 'main'`) as unknown as ArrowTable).rows;
  for (const [name, type] of all) {
    if (name === META || (kept.has(String(name)) && type !== 'VIEW')) continue;
    await conn.query(`DROP ${type === 'VIEW' ? 'VIEW' : 'TABLE'} IF EXISTS ${qi(String(name))}`).catch(() => undefined);
  }
  await conn.query('CHECKPOINT').catch(() => undefined);
}

/** Record what the database file holds for a table (nothing when the database is in memory). */
async function remember(conn: AsyncConn, view: string) {
  if (!onDisk) return;
  const src = sources.get(view);
  if (!src?.inMemory) { await conn.query(`DELETE FROM ${META} WHERE view = ${qs(view)}`); return; }
  await conn.query(`INSERT OR REPLACE INTO ${META} VALUES (${qs(view)}, ${qs(JSON.stringify(src))}, ${qs(JSON.stringify(applied.get(view) ?? []))})`);
}

/** Is a big table held in DuckDB's own store, so it can be edited? */
export const bigSourceEditable = (view: string) => !!sources.get(view)?.inMemory;

function readerFor(kind: BigSource['kind'], file: string) {
  if (kind === 'parquet') return `read_parquet(${qs(file)})`;
  if (kind === 'json') return `read_json_auto(${qs(file)})`;
  return `read_csv_auto(${qs(file)}, sample_size = 20000)`;
}

/**
 * How far a long statement has got: DuckDB's own progress when its worker reports it, otherwise an
 * estimate from the file size and the time so far (it never claims to be finished early).
 */
function watchProgress(db: AsyncDuckDB, bytes: number, stage: string, report?: (done: number, stage: string) => void) {
  if (!report) return () => undefined;
  const t0 = performance.now();
  let real = -1;
  const handlers = (db as unknown as { _onExecutionProgress?: ((p: { percentage: string }) => void)[] })._onExecutionProgress;
  const onReal = (p: { percentage: string }) => { const x = Number(p.percentage); if (isFinite(x) && x >= 0) real = x / 100; };
  handlers?.push(onReal);
  const expected = 1.5 + bytes / 60e6;   // seconds; a rough rate for reading text in the browser
  const timer = setInterval(() => {
    const secs = (performance.now() - t0) / 1000;
    report(Math.min(0.97, real >= 0 ? real : 1 - Math.exp(-secs / expected)), `${stage} (${Math.round(secs)} s)`);
  }, 250);
  return () => { clearInterval(timer); if (handlers) { const i = handlers.indexOf(onReal); if (i >= 0) handlers.splice(i, 1); } };
}

/** Make a file queryable as a view. The file stays on disk and is read in slices. */
export async function openBigFile(file: File, name?: string, onProgress?: (done: number, stage: string) => void): Promise<BigSource> {
  const kind = bigFileKind(file.name);
  if (!kind) throw new Error(`${file.name} is not a CSV, Parquet or JSON file.`);
  onProgress?.(0.02, 'Starting the big-data engine');
  const { duck, db, conn } = await engine();
  const view = name ?? viewName(file.name);
  const registered = `${view}__${file.name.replace(/[^A-Za-z0-9._-]/g, '_')}`;
  await db.registerFileHandle(registered, file, duck.DuckDBDataProtocol.BROWSER_FILEREADER, true);
  // on disk any size goes in; in memory, Parquet is compressed, so it grows several times over
  let inMemory = onDisk || file.size <= (kind === 'parquet' ? MEMORY_LIMIT / 4 : MEMORY_LIMIT);
  await conn.query(`DROP VIEW IF EXISTS ${qi(view)}`).catch(() => undefined);
  await conn.query(`DROP TABLE IF EXISTS ${qi(view)}`).catch(() => undefined);
  await conn.query('SET enable_progress_bar = true').catch(() => undefined);
  await conn.query('SET enable_progress_bar_print = false').catch(() => undefined);
  const mb = (file.size / 1e6).toFixed(file.size < 1e7 ? 1 : 0);
  const stop = watchProgress(db, inMemory ? file.size * (onDisk ? 1.3 : 1) : file.size / 4, inMemory ? `Reading ${mb} MB into the columnar store${onDisk ? ' on this device' : ''}` : `Counting the rows of ${mb} MB`, onProgress);
  let columns: BigColumn[], count: Frame;
  try {
    try { await conn.query(`CREATE ${inMemory ? 'TABLE' : 'VIEW'} ${qi(view)} AS SELECT * FROM ${readerFor(kind, registered)}`); }
    catch (e) {
      if (!inMemory || !onDisk && !/memory|allocat/i.test((e as Error).message ?? '')) throw e;
      // not enough memory (or disk space) to hold it: read it from the file per query instead
      inMemory = false;
      await conn.query(`DROP TABLE IF EXISTS ${qi(view)}`).catch(() => undefined);
      await conn.query(`CREATE VIEW ${qi(view)} AS SELECT * FROM ${readerFor(kind, registered)}`);
    }
    let desc = await conn.query(`DESCRIBE ${qi(view)}`) as unknown as ArrowTable;
    columns = arrowToFrame(desc).rows.map(r => ({ name: String(r[0]), type: String(r[1]) }));
    // a column of the file named like MeeBI's hidden row id would be taken for it, and edits and
    // deletes would land on the wrong rows: it keeps its values under another name
    const clash = ridClash(columns.map(c => c.name));
    if (clash) {
      if (inMemory) await conn.query(`ALTER TABLE ${qi(view)} RENAME COLUMN ${qi(clash.from)} TO ${qi(clash.to)}`);
      else await conn.query(`CREATE OR REPLACE VIEW ${qi(view)} AS SELECT * RENAME (${qi(clash.from)} AS ${qi(clash.to)}) FROM ${readerFor(kind, registered)}`);
      desc = await conn.query(`DESCRIBE ${qi(view)}`) as unknown as ArrowTable;
      columns = arrowToFrame(desc).rows.map(r => ({ name: String(r[0]), type: String(r[1]) }));
    }
    count = arrowToFrame(await conn.query(`SELECT COUNT(*) FROM ${qi(view)}`) as unknown as ArrowTable);
  } finally { stop(); }
  onProgress?.(0.98, 'Ready');
  const src: BigSource = { name: view, fileName: file.name, kind, rows: Number(count.rows[0]?.[0] ?? 0), columns, bytes: file.size, inMemory };
  sources.set(view, src);
  files.set(view, file);
  applied.delete(view);
  await remember(conn, view).catch(() => undefined);
  if (onDisk) await conn.query('CHECKPOINT').catch(() => undefined);
  return src;
}

export const bigSources = () => [...sources.values()];

// ── kept in this browser: a picked file is forgotten when the page reloads, so a copy of each big
// file goes to the browser's private file storage (OPFS) and is opened from there next time,
// without picking the file again ──

const KEEP_DIR = 'meebi-big';
const keepName = (view: string, rows: number, file: string) => `${view}__${rows}__${file}`;
const restoring = new Map<string, Promise<boolean>>();

async function keepDir(create: boolean): Promise<FileSystemDirectoryHandle | null> {
  const root = await navigator.storage?.getDirectory?.();
  return root ? root.getDirectoryHandle(KEEP_DIR, { create }) : null;
}

/** Copy the picked file to the browser's private storage, so the table is still there after a reload. */
export async function keepBigSource(view: string, file: File): Promise<boolean> {
  const src = sources.get(view);
  if (!src || typeof navigator === 'undefined') return false;
  try {
    const dir = await keepDir(true);
    if (!dir) return false;
    const est = await navigator.storage.estimate?.();
    if (est?.quota !== undefined && est.usage !== undefined && est.quota - est.usage < file.size * 1.2) return false;
    void navigator.storage.persist?.();
    const name = keepName(view, src.rows, file.name);
    const fh = await dir.getFileHandle(name, { create: true });
    const w = await (fh as FileSystemFileHandle & { createWritable(): Promise<FileSystemWritableFileStream> }).createWritable();
    // streamed, so a file of several GB never sits in memory as a whole
    await file.stream().pipeTo(w);
    // older copies of the same table go
    for await (const old of (dir as unknown as { keys(): AsyncIterable<string> }).keys()) if (old.startsWith(`${view}__`) && old !== name) await dir.removeEntry(old).catch(() => undefined);
    return true;
  } catch (e) { console.warn('Could not keep a copy of the big table in this browser', String(e)); return false; }
}

/** Open a big table again from the copy kept in this browser. False when there is none. */
export function restoreBigSource(view: string, rows: number): Promise<boolean> {
  if (sources.has(view)) return Promise.resolve(true);
  if (typeof navigator === 'undefined') return Promise.resolve(false);
  let p = restoring.get(view);
  if (!p) {
    p = (async () => {
      try {
        const dir = await keepDir(false).catch(() => null);
        let kept: File | null = null;
        if (dir) for await (const name of (dir as unknown as { keys(): AsyncIterable<string> }).keys()) {
          if (name.startsWith(`${view}__${rows}__`)) { kept = await (await dir.getFileHandle(name)).getFile(); break; }
        }
        // still in the database file from last time, with its edits: nothing to read again
        if (await reopenStored(view, rows)) { if (kept) files.set(view, kept); return true; }
        if (!kept) return false;
        await openBigFile(kept, view);
        return true;
      } catch { return false; }
    })();
    restoring.set(view, p);
    void p.then(ok => { if (!ok) restoring.delete(view); });
  }
  return p;
}

/** Take up a table the database file kept from last time, when it is the same file. */
async function reopenStored(view: string, rows: number): Promise<boolean> {
  const { conn } = await engine();
  if (!onDisk) return false;
  const hit = arrowToFrame(await conn.query(`SELECT source, edits FROM ${META} WHERE view = ${qs(view)}`) as unknown as ArrowTable).rows[0];
  if (!hit) return false;
  const src = JSON.parse(String(hit[0])) as BigSource;
  if (src.rows !== rows || !src.inMemory) return false;
  const there = arrowToFrame(await conn.query(`SELECT COUNT(*) FROM information_schema.tables WHERE table_schema = 'main' AND table_name = ${qs(view)}`) as unknown as ArrowTable).rows[0]?.[0];
  if (!Number(there)) return false;
  sources.set(view, src);
  applied.set(view, JSON.parse(String(hit[1])) as BigEdit[]);
  return true;
}

/**
 * Copy a workbook table into the engine so SQL can join it with big files. It goes in as CSV,
 * which DuckDB reads by itself (JSON would need an extension downloaded from the internet).
 */
export async function loadFrameIntoEngine(name: string, f: Frame): Promise<void> {
  const file = `__wb_${name.replace(/[^A-Za-z0-9_]/g, '_')}.csv`;
  const csv = [f.headers.map(csvField).join(','), ...f.rows.map(r => f.headers.map((_, i) => csvField(r[i] ?? null)).join(','))].join('\n');
  await runWithCsv(file, csv, `CREATE OR REPLACE TABLE ${qi(name)} AS SELECT * FROM read_csv(${qs(file)}, header = true, quote = '"', escape = '"', sample_size = -1)`);
}

/** Register CSV text as a file, run the SQL that reads it, then let the file go. */
export async function runWithCsv(file: string, csv: string, sql: string): Promise<void> {
  const { db, conn } = await engine();
  await db.registerFileText(file, csv);
  try { await conn.query(sql); } finally { await db.dropFile(file).catch(() => undefined); }
}

/** Run a query and bring back every row (for small results: a visual's groups, one page of a big table). */
export async function queryFrame(sql: string): Promise<Frame> {
  const { conn } = await engine();
  return arrowToFrame(await conn.query(sql) as unknown as ArrowTable);
}

/** Is a view still open in this session (a browser forgets picked files when the page reloads)? */
export const bigSourceOpen = (view: string) => sources.has(view);

export interface SqlResult { frame: Frame; total: number; ms: number; truncated: boolean }

/** Run SQL and bring back up to `limit` rows (the total row count is reported too). */
export async function runBigSql(sql: string, limit: number): Promise<SqlResult> {
  const { conn } = await engine();
  const t0 = performance.now();
  const body = sql.trim().replace(/;\s*$/, '');
  if (!/^\s*(select|with|from|values|table|describe|show|summarize|pivot|unpivot)\b/i.test(body)) {
    // statements (CREATE, INSERT, SET …) run as written
    const res = await conn.query(body) as unknown as ArrowTable;
    const frame = arrowToFrame(res, limit);
    return { frame, total: res.numRows, ms: performance.now() - t0, truncated: res.numRows > limit };
  }
  const res = await conn.query(`SELECT * FROM (${body}) AS q LIMIT ${limit + 1}`) as unknown as ArrowTable;
  let total = res.numRows;
  const truncated = total > limit;
  if (truncated) total = Number(arrowToFrame(await conn.query(`SELECT COUNT(*) FROM (${body}) AS q`) as unknown as ArrowTable).rows[0]?.[0] ?? total);
  return { frame: arrowToFrame(res, limit), total, ms: performance.now() - t0, truncated };
}

/** Rows of a Parquet file already in memory (downloaded from a link, or picked as a file). */
export async function parquetBytesToFrame(bytes: Uint8Array, limit: number): Promise<SqlResult> {
  const { db } = await engine();
  const file = `__pq_${Date.now()}_${Math.random().toString(36).slice(2)}.parquet`;
  await db.registerFileBuffer(file, bytes.slice());
  try { return await runBigSql(`SELECT * FROM read_parquet(${qs(file)})`, limit); }
  finally { await db.dropFile(file).catch(() => undefined); }
}

export async function cancelBigSql() { if (ready) { const { conn } = await ready; await conn.cancelSent(); } }

/** Write a query result to a Parquet file (compressed, columnar). */
/** A query's rows as a CSV file (with headings), written by DuckDB without passing through the page. */
export async function exportCsv(sql: string): Promise<Uint8Array> {
  const { db, conn } = await engine();
  const out = `__out_${Date.now()}.csv`;
  await db.registerEmptyFileBuffer(out);
  try {
    await conn.query(`COPY (${sql.trim().replace(/;\s*$/, '')}) TO ${qs(out)} (FORMAT CSV, HEADER)`);
    return await db.copyFileToBuffer(out);
  } finally { await db.dropFile(out).catch(() => undefined); }
}

export async function exportParquet(sql: string): Promise<Uint8Array> {
  const { db, conn } = await engine();
  const out = `__out_${Date.now()}.parquet`;
  await db.registerEmptyFileBuffer(out);
  // ZSTD is smallest; some builds of the engine lack it, so the next codec is tried
  let done = false, last: unknown;
  for (const codec of ['ZSTD', 'SNAPPY', 'UNCOMPRESSED']) {
    try { await conn.query(`COPY (${sql.trim().replace(/;\s*$/, '')}) TO ${qs(out)} (FORMAT PARQUET, COMPRESSION ${codec})`); done = true; break; }
    catch (e) { last = e; }
  }
  if (!done) { await db.dropFile(out).catch(() => undefined); throw last; }
  const bytes = await db.copyFileToBuffer(out);
  await db.dropFile(out);
  return bytes;
}

/** Write rows to Parquet (used for "Save table as Parquet"). */
export async function frameToParquet(f: Frame): Promise<Uint8Array> {
  const name = `__export_${Date.now()}`;
  await loadFrameIntoEngine(name, f);
  try { return await exportParquet(`SELECT * FROM ${qi(name)}`); }
  finally { const { conn } = await engine(); await conn.query(`DROP TABLE IF EXISTS ${qi(name)}`); }
}

export type { Raw };

// ── edits: the steps kept in the workbook, replayed on DuckDB's copy ──

/**
 * Bring a big table's DuckDB copy in line with its list of edits: new steps are applied, steps
 * that were undone are taken back (or, for deleted rows, the file is read again and every step
 * replayed). Only a table held in DuckDB's columnar store can be edited.
 */
export function syncBigEdits(view: string, edits: readonly BigEdit[]): Promise<void> {
  const prev = syncing.get(view) ?? Promise.resolve();
  const p = prev.catch(() => undefined).then(() => syncNow(view, edits));
  syncing.set(view, p);
  return p;
}

async function syncNow(view: string, edits: readonly BigEdit[]): Promise<void> {
  const src = sources.get(view);
  if (!src) throw new Error('The big table is not open.');
  let have = applied.get(view) ?? [];
  if (!edits.length && !have.length) return;
  if (!src.inMemory) throw new Error(`${src.fileName} is read from the file on each query, so it can't be edited in this tab.`);
  const { conn } = await engine();
  const run = async (sql: string[]) => { for (const q of sql) await conn.query(q); };
  // on disk, each step and the record of it land together, so a closed page never leaves a step
  // half made or made but not recorded
  const step = async (fn: () => Promise<void>) => {
    if (!onDisk) return fn();
    const before = (applied.get(view) ?? []).slice();
    await conn.query('BEGIN TRANSACTION');
    try { await fn(); await remember(conn, view); await conn.query('COMMIT'); }
    catch (e) { await conn.query('ROLLBACK').catch(() => undefined); applied.set(view, before); throw e; }
  };
  const base = src.columns.map(c => c.name);
  // after a row's cell (or a whole column) changes, the formula columns that read it are worked out again
  const recalc = (list: readonly BigEdit[], e: BigEdit) => (
    e.op === 'set' ? recalcSql(view, list, base, e.rid, e.col)
    : e.op === 'append' ? recalcSql(view, list, base, e.rid, null)
    : e.op === 'appendRows' ? recalcSql(view, list, base, null, null)
    : e.op === 'cells' ? [...new Set(e.cells.map(c => c.col))].flatMap(c => recalcSql(view, list, base, null, c))
    : e.op === 'fillColumn' ? recalcSql(view, list, base, null, e.col)
    : e.op === 'transform' || e.op === 'replace' || e.op === 'retype' || e.op === 'flashFill' ? recalcSql(view, list, base, null, e.col)
    : []);
  let k = sharedSteps(have, edits);
  if (k < have.length) {
    const back = have.slice(k).map(e => undoSql(view, e));
    if (back.every(Boolean)) {
      for (let j = have.length - 1; j >= k; j--) {
        await step(async () => {
          await run(back[j - k]!);
          if (have[j].op === 'set' || have[j].op === 'cells' || have[j].op === 'retype') await run(recalc(have.slice(0, j + 1), have[j]));
          applied.set(view, have.slice(0, j));
        });
      }
      have = have.slice(0, k);
    }
    else {
      // a deleted row can only come back from the file: read it again and replay every step
      const file = files.get(view);
      if (!file) throw new Error(`Open ${src.fileName} again to take back that change.`);
      await openBigFile(file, view);
      have = []; k = 0;
    }
  }
  if (k < edits.length) {
    await ensureRid(view);
    const out = have.slice();
    applied.set(view, out);
    for (let j = k; j < edits.length; j++) {
      const e = edits[j];
      await step(async () => {
        await run(editSql(view, e, columnsAfter(edits.slice(0, j), base)));
        await run(recalc(edits.slice(0, j + 1), e));
        out.push(e);
      });
    }
  }
  applied.set(view, edits.slice());
}

/** The hidden row id column, filled with each row's place in the file the first time a table is edited. */
async function ensureRid(view: string) {
  const { conn } = await engine();
  const cols = arrowToFrame(await conn.query(`DESCRIBE ${qi(view)}`) as unknown as ArrowTable).rows.map(r => String(r[0]));
  if (cols.includes(RID)) return;
  await conn.query(`ALTER TABLE ${qi(view)} ADD COLUMN ${RID} BIGINT`);
  await conn.query(`UPDATE ${qi(view)} SET ${RID} = rowid`);
}

/** The row ids of a table's rows, in the same order a page query returns them. */
export const ridExpr = (view: string) => (applied.get(view)?.length ? RID : sources.get(view)?.inMemory ? 'rowid' : 'NULL');
