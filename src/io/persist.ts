// Local persistence: autosave to IndexedDB, and .meebi workbook files
// (gzip-compressed JSON). Also imports legacy .tank workspaces.

import type { Workbook, Raw } from '../engine/types';
import { FILE_FORMAT, FILE_VERSION } from '../engine/types';
import { createWorkbook, createSheet, createTable, sanitizeSheetName, uniqueName } from '../engine/workbook';
import { parseInput } from '../engine/values';
import { autoWidths } from './importer';

const DB = 'meebi';
const STORE = 'workbooks';

function openDb(): Promise<IDBDatabase> {
  return new Promise((resolve, reject) => {
    const req = indexedDB.open(DB, 1);
    req.onupgradeneeded = () => { req.result.createObjectStore(STORE); };
    req.onsuccess = () => resolve(req.result);
    req.onerror = () => reject(req.error);
  });
}

async function tx<T>(mode: IDBTransactionMode, fn: (s: IDBObjectStore) => IDBRequest<T>): Promise<T> {
  const db = await openDb();
  return new Promise<T>((resolve, reject) => {
    const t = db.transaction(STORE, mode);
    const req = fn(t.objectStore(STORE));
    req.onsuccess = () => resolve(req.result);
    req.onerror = () => reject(req.error);
    t.oncomplete = () => db.close();
  });
}

export interface RecentEntry { id: string; name: string; savedAt: number; sheets: number; tables: number; reports: number }

export async function saveLocal(wb: Workbook): Promise<void> {
  const entry: RecentEntry = { id: wb.id, name: wb.name, savedAt: Date.now(), sheets: wb.sheets.length, tables: wb.tables.length, reports: wb.reports.length };
  await tx('readwrite', s => s.put(wb, 'wb:' + wb.id));
  const list = (await listRecent()).filter(e => e.id !== wb.id);
  list.unshift(entry);
  await tx('readwrite', s => s.put(list.slice(0, 20), 'recent'));
  await tx('readwrite', s => s.put(wb.id, 'last'));
}

export async function listRecent(): Promise<RecentEntry[]> {
  try { return ((await tx('readonly', s => s.get('recent'))) as RecentEntry[] | undefined) ?? []; } catch { return []; }
}

export async function loadLocal(id: string): Promise<Workbook | null> {
  try { return ((await tx('readonly', s => s.get('wb:' + id))) as Workbook | undefined) ?? null; } catch { return null; }
}

export async function lastOpenedId(): Promise<string | null> {
  try { return ((await tx('readonly', s => s.get('last'))) as string | undefined) ?? null; } catch { return null; }
}

export async function forgetLocal(id: string): Promise<void> {
  await tx('readwrite', s => s.delete('wb:' + id));
  const list = (await listRecent()).filter(e => e.id !== id);
  await tx('readwrite', s => s.put(list, 'recent'));
}

// ── Files ────────────────────────────────────────────────────────────────

export async function workbookToBlob(wb: Workbook): Promise<Blob> {
  const json = JSON.stringify({ __format: FILE_FORMAT, ...wb });
  const CS = (globalThis as unknown as { CompressionStream?: typeof CompressionStream }).CompressionStream;
  if (CS) {
    const stream = new Blob([json]).stream().pipeThrough(new CS('gzip'));
    return new Response(stream).blob();
  }
  return new Blob([json], { type: 'application/json' });
}

async function readMaybeGzip(file: Blob): Promise<string> {
  const head = new Uint8Array(await file.slice(0, 2).arrayBuffer());
  if (head[0] === 0x1f && head[1] === 0x8b) {
    const DS = (globalThis as unknown as { DecompressionStream?: typeof DecompressionStream }).DecompressionStream;
    if (!DS) throw new Error('This browser cannot open compressed .meebi files');
    return new Response(file.stream().pipeThrough(new DS('gzip'))).text();
  }
  return file.text();
}

export async function workbookFromFile(file: Blob): Promise<{ wb: Workbook; note?: string }> {
  const text = await readMaybeGzip(file);
  const data = JSON.parse(text);
  if (data?.__format === FILE_FORMAT && Array.isArray(data.sheets)) {
    delete data.__format;
    return { wb: migrate(data as Workbook) };
  }
  if (data?.__TANK_FORMAT__ || data?.allCleanedTables) return legacyTankToWorkbook(data);
  throw new Error('Not a MeeBI workbook file');
}

function migrate(wb: Workbook): Workbook {
  return {
    ...createWorkbook(wb.name),
    ...wb,
    relationships: wb.relationships ?? [],
    measures: wb.measures ?? [],
    reports: wb.reports ?? [],
    pivots: wb.pivots ?? [],
    version: FILE_VERSION,
  };
}

/** Convert a workspace saved by the previous MeeBI version (.tank). */
export function legacyTankToWorkbook(data: { allCleanedTables?: Record<string, { headers?: string[]; rows?: Record<string, unknown>[] }>; uploadedFile?: { filename?: string } }): { wb: Workbook; note?: string } {
  let wb = createWorkbook((data.uploadedFile?.filename ?? 'Imported workspace').replace(/\.[^.]+$/, ''));
  wb.sheets = [];
  const tables = Object.entries(data.allCleanedTables ?? {});
  for (const [id, t] of tables) {
    const headers = t.headers ?? Object.keys(t.rows?.[0] ?? {});
    const rows: Raw[][] = [headers];
    for (const r of t.rows ?? []) {
      rows.push(headers.map(h => {
        const v = r[h];
        if (v === null || v === undefined || v === '') return null;
        if (typeof v === 'number' || typeof v === 'boolean') return v;
        return parseInput(String(v), wb.settings.dateOrder).value;
      }));
    }
    const name = uniqueName(sanitizeSheetName(id.replace(/_T\d+$/i, '')), wb.sheets.map(s => s.name));
    const sheet = createSheet(name, rows);
    sheet.freeze = { rows: 1, cols: 0 };
    autoWidths(sheet);
    wb = { ...wb, sheets: [...wb.sheets, sheet] };
    if (rows.length > 1 && headers.length) wb = createTable(wb, sheet.id, { r1: 0, c1: 0, r2: rows.length - 1, c2: headers.length - 1 }, name).wb;
  }
  if (!wb.sheets.length) wb.sheets = [createSheet('Sheet1')];
  return { wb, note: tables.length ? 'Imported data from a legacy .tank workspace. Dashboards from the old version need to be rebuilt as reports.' : undefined };
}

// ── Version history ──────────────────────────────────────────────────────

export interface VersionEntry { at: number; label: string; key: string; sheets: number; cells: number }

const countCells = (wb: Workbook) => wb.sheets.reduce((n, s) => n + s.rows.reduce((m, r) => m + (r ? r.filter(v => v !== null).length : 0), 0), 0);

export async function saveVersion(wb: Workbook, label: string): Promise<void> {
  const key = `ver:${wb.id}:${Date.now()}`;
  await tx('readwrite', s => s.put(wb, key));
  const list = await listVersions(wb.id);
  list.unshift({ at: Date.now(), label, key, sheets: wb.sheets.length, cells: countCells(wb) });
  const keep = list.slice(0, 40);
  for (const old of list.slice(40)) await tx('readwrite', s => s.delete(old.key));
  await tx('readwrite', s => s.put(keep, `versions:${wb.id}`));
}

export async function listVersions(id: string): Promise<VersionEntry[]> {
  try { return ((await tx('readonly', s => s.get(`versions:${id}`))) as VersionEntry[] | undefined) ?? []; } catch { return []; }
}

export async function loadVersion(key: string): Promise<Workbook | null> {
  try { return ((await tx('readonly', s => s.get(key))) as Workbook | undefined) ?? null; } catch { return null; }
}
