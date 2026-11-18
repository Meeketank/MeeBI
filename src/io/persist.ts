// Local persistence: autosave to IndexedDB, and .meebi workbook files
// (gzip-compressed JSON, optionally password-encrypted). Also imports legacy .tank workspaces.

import type { Workbook, Raw } from '../engine/types';
import { FILE_FORMAT, FILE_VERSION } from '../engine/types';
import { createWorkbook, createSheet, createTable, sanitizeSheetName, uniqueName, isSparseSheet, packCells, unpackCells, eachIndex } from '../engine/workbook';
import { parseInput } from '../engine/values';
import { autoWidths } from './importer';
import { seal, unseal, isSealed } from '../security/seal';
import { gunzipLimited, FILE_LIMITS, FileLimitError } from '../security/limits';
import {
  useVault, currentKey, whenUnlocked, setUnlocked, dropKey, setVaultHint, sealRecord, openRecord, isSealedRecord,
  createVault, unlockWithPasscode, unlockWithRecovery, changePasscode, newRecovery, VaultError, type VaultMeta,
} from '../security/vault';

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

// ── Device encryption of stored records (see security/vault.ts) ─────────────
// Workbooks, their row chunks, version snapshots and the recent list are encrypted when device
// encryption is on. Other records (a backup folder handle, the wrapped key itself) are not.

const META = 'vault:meta';
const sealedKey = (k: string) => k === 'recent' || k === 'last' || /^(wb|rows|ver|versions):/.test(k);
let meta: VaultMeta | null | undefined;   // undefined: not read yet

function showMeta(m: VaultMeta | null) {
  setVaultHint(!!m);
  if (!m) { if (useVault.getState().status !== 'off') dropKey('off'); return; }
  useVault.setState({ autoLockMin: m.autoLockMin, ...(currentKey() ? {} : { status: 'locked' as const }) });
}

/** The device-encryption settings on this device (null: off). Read once per tab, again after a change. */
export async function vaultMeta(fresh = false): Promise<VaultMeta | null> {
  if (meta !== undefined && !fresh) return meta;
  try { meta = ((await tx('readonly', s => s.get(META))) as VaultMeta | undefined) ?? null; } catch { meta = null; }
  showMeta(meta);
  return meta;
}

async function writeMeta(m: VaultMeta | null) {
  if (m) await tx('readwrite', s => s.put(m, META)); else await tx('readwrite', s => s.delete(META));
  meta = m;
  showMeta(m);
  tell('changed');
}

/** A record as it is written: encrypted when device encryption is on (this waits for an unlock). */
async function encode(key: string, value: unknown): Promise<unknown> {
  if (!sealedKey(key)) return value;
  const m = await vaultMeta();
  if (!m || m.state === 'decrypting') return value;
  const k = await whenUnlocked();
  return k ? sealRecord(k, key, value) : value;
}

/** A record as it was read: decrypted when it was stored encrypted (waits for an unlock). */
async function decode<T>(key: string, value: unknown): Promise<T> {
  if (!isSealedRecord(value)) return value as T;
  const k = currentKey() ?? await whenUnlocked();
  if (!k) throw new VaultError('This saved work is encrypted, and device encryption has been turned off. Unlock it again from another tab.', 'locked');
  return openRecord<T>(k, key, value);
}

async function getRec<T>(key: string): Promise<T | undefined> {
  return decode<T | undefined>(key, await tx('readonly', s => s.get(key)));
}
async function putRec(key: string, value: unknown) {
  const v = await encode(key, value);
  await tx('readwrite', s => s.put(v, key));
}

// other tabs: a change to device encryption (on, off, new passcode) or "lock all tabs"
const channel = typeof BroadcastChannel !== 'undefined' ? new BroadcastChannel('meebi-vault') : null;
(channel as { unref?: () => void } | null)?.unref?.();   // Node (tests): don't keep the process alive
function tell(msg: 'changed' | 'lock') { try { channel?.postMessage(msg); } catch { /* closed */ } }
channel?.addEventListener('message', e => {
  if (e.data === 'lock') { if (currentKey()) lockListeners.forEach(f => f()); return; }
  if (e.data === 'changed') void vaultMeta(true);
});
const lockListeners = new Set<() => void>();
/** Called when another tab asks every tab to lock (the UI saves first, then locks). */
export function onLockRequest(f: () => void): () => void { lockListeners.add(f); return () => { lockListeners.delete(f); }; }

/** Every stored record that is (or should be) encrypted, made to match `seal`: encrypted or plain. */
async function recodeAll(seal: boolean, key: CryptoKey) {
  const keys = ((await tx<IDBValidKey[]>('readonly', s => s.getAllKeys())).map(String)).filter(sealedKey);
  for (let i = 0; i < keys.length; i += 16) {
    const batch = keys.slice(i, i + 16);
    const db = await openDb();
    try {
      const raw = await Promise.all(batch.map(k => req<unknown>(db.transaction(STORE).objectStore(STORE).get(k))));
      const out = await Promise.all(batch.map(async (k, j) => {
        const v = raw[j];
        if (v === undefined) return undefined;
        const plain = isSealedRecord(v) ? await openRecord(key, k, v) : v;
        if (seal === isSealedRecord(v)) return undefined;   // already right
        return seal ? sealRecord(key, k, plain) : plain;
      }));
      const t = db.transaction(STORE, 'readwrite');
      batch.forEach((k, j) => { if (out[j] !== undefined) t.objectStore(STORE).put(out[j], k); });
      await new Promise<void>((res, rej) => { t.oncomplete = () => res(); t.onerror = () => rej(t.error); t.onabort = () => rej(t.error); });
    } finally { db.close(); }
    await idle();
  }
}

/** Run after the saves already queued, and keep new saves waiting until it is done. */
function exclusive<T>(fn: () => Promise<T>): Promise<T> {
  const run = saving.catch(() => undefined).then(fn);
  saving = run.then(() => undefined, () => undefined);
  return run;
}

/** Finish a change that was cut short (the tab closed while encrypting or decrypting). */
async function finish(m: VaultMeta, key: CryptoKey) {
  if (m.state === 'encrypting') {
    await exclusive(async () => { await recodeAll(true, key); await recodeAll(true, key); });
    await writeMeta({ ...m, state: 'on' });
  } else if (m.state === 'decrypting') {
    await exclusive(async () => { await recodeAll(false, key); await recodeAll(false, key); });
    await writeMeta(null);
  }
}

/**
 * Turn on device encryption: every saved workbook, row and version on this device is encrypted.
 * Returns the recovery code, which is shown once and is the only way back in without the passcode.
 */
export async function turnOnDeviceEncryption(passcode: string, autoLockMin = 15, progress?: (stage: string) => void): Promise<string> {
  if (await vaultMeta(true)) throw new VaultError('Device encryption is already on.', 'format');
  progress?.('Making the keys');
  const { meta: m, recoveryCode, key } = await createVault(passcode, { autoLockMin });
  await writeMeta(m);
  setUnlocked(key);
  progress?.('Encrypting saved work');
  await finish(m, key);
  return recoveryCode;
}

/** Unlock with the passcode, or with the recovery code (`via: 'recovery'`). */
export async function unlockDevice(secret: string, via: 'passcode' | 'recovery' = 'passcode'): Promise<void> {
  const m = await vaultMeta(true);
  if (!m) return;
  const key = via === 'recovery' ? await unlockWithRecovery(m, secret) : await unlockWithPasscode(m, secret);
  setUnlocked(key);
  if (m.state !== 'on') await finish(m, key);
}

/** Forget the key in this tab (`everywhere`: in every open MeeBI tab). Call after saving. */
export function lockDevice(everywhere = false) {
  if (!meta) return;
  dropKey('locked');
  if (everywhere) tell('lock');
}

/** A new passcode, proven with the current passcode or the recovery code. */
export async function changeDevicePasscode(proof: { passcode?: string; recoveryCode?: string }, next: string): Promise<void> {
  const m = await vaultMeta(true);
  if (!m) throw new VaultError('Device encryption is off.', 'format');
  await writeMeta(await changePasscode(m, proof, next));
}

/** A new recovery code; the old one stops working. */
export async function newDeviceRecoveryCode(passcode: string): Promise<string> {
  const m = await vaultMeta(true);
  if (!m) throw new VaultError('Device encryption is off.', 'format');
  const r = await newRecovery(m, passcode);
  await writeMeta(r.meta);
  return r.recoveryCode;
}

export async function setAutoLock(minutes: number): Promise<void> {
  const m = await vaultMeta(true);
  if (m) await writeMeta({ ...m, autoLockMin: minutes });
}

/** Turn device encryption off: every saved record is decrypted again. Needs the passcode. */
export async function turnOffDeviceEncryption(passcode: string): Promise<void> {
  const m = await vaultMeta(true);
  if (!m) return;
  const key = await unlockWithPasscode(m, passcode);
  setUnlocked(key);
  const next = { ...m, state: 'decrypting' as const };
  await writeMeta(next);
  await finish(next, key);
}

export interface RecentEntry { id: string; name: string; savedAt: number; sheets: number; tables: number; reports: number; pinned?: boolean }

/** How many workbooks the recent list keeps (pinned ones are always kept on top of this). */
// generous: a workbook pushed off the list can no longer be found from it (its data stays stored)
export const RECENT_LIMIT = 500;

// small helpers for other local stores (backups, saved file handles) that share this database
export const idbGet = <T>(key: string) => getRec<T>(key);
export const idbPut = (key: string, value: unknown) => putRec(key, value);
export const idbDelete = (key: string) => tx('readwrite', s => s.delete(key));

/** The recent list after saving `entry`: newest first, pinned workbooks never pushed off the end. */
export function nextRecent(list: RecentEntry[], entry: RecentEntry, limit = RECENT_LIMIT): RecentEntry[] {
  const was = list.find(e => e.id === entry.id);
  const all = [{ ...entry, pinned: entry.pinned ?? was?.pinned }, ...list.filter(e => e.id !== entry.id)];
  let unpinned = 0;
  return all.filter(e => e.pinned || ++unpinned <= limit);
}

// ── Autosave in pieces ───────────────────────────────────────────────────
// Writing a whole big workbook to IndexedDB copies every cell on the main thread
// (about a second for 100,000 rows) and froze the grid after every edit. Rows are
// saved in chunks instead: an edit rewrites only the chunk it touched (the store
// keeps unchanged rows as the same arrays), and a full write yields between
// chunks so the page keeps responding. The workbook record keeps the list of
// chunk keys, written last, so a save cut short never mixes old and new rows.

export const ROW_CHUNK = 2000;
/** rowChunks lists every chunk; a sheet with far-away cells (row 1,000,000,000) has one chunk per
 * 2,000 rows that hold something, keyed by chunk number in rowChunkAt, as empty chunks are not stored */
type StoredSheet = Workbook['sheets'][number] & { rowChunks?: string[]; rowChunkAt?: Record<number, string> };
interface SavedChunks { keys: string[]; parts: Raw[][][] }
const savedChunks = new Map<string, Map<string, SavedChunks>>();   // workbook id → sheet id → chunks on disk
let stamp = 0;
// a random part per tab, so two tabs saving in the same millisecond never pick the same chunk key
const TAB_TAG = Math.random().toString(36).slice(2, 8);

// ── Two tabs saving the same workbook ─────────────────────────────────────
// Each tab remembers which chunks are on disk and rewrites only the ones it changed, deleting the
// ones it replaced. With two tabs that picture goes stale: tab A replaces chunk 0 and deletes the
// old one; tab B, still holding the old picture, writes a manifest that points at the deleted
// chunk, and the workbook no longer opens. Every save therefore carries a revision (a plain record
// next to the manifest): the final write checks, inside the same IndexedDB transaction, that the
// revision on disk is the one this tab last loaded or saved. If another tab saved in between, this
// save is rejected (its new chunks are removed), nothing on disk is deleted, and the workbook stays
// readable as the other tab left it. The person then chooses which copy to keep.

const revKey = (id: string) => 'wbrev:' + id;
/** workbook id → the revision this tab last loaded or saved (absent: this tab never had it;
 * null: it had no revision on disk, as saved before revisions were kept) */
const knownRev = new Map<string, string | null>();
/** Workbooks exactly as loadLocal returned them: opening one of these unchanged needs no save (a save
 * would publish a new revision and tell every other tab with it open that it has gone stale). */
const asLoaded = new WeakSet<Workbook>();

/** True when `wb` is the very object loadLocal read from this browser's storage (not edited since). */
export function isStoredCopy(wb: Workbook): boolean { return asLoaded.has(wb); }

/** Remember that this workbook was opened last, without saving it (no new revision, no other tab told). */
export function markOpened(id: string): Promise<void> {
  return exclusive(() => putRec('last', id)).catch(() => undefined);
}

/** The revision of this workbook on disk now, and the one this tab last loaded or saved (test hook and diagnostics: reads only). */
export async function revisionInfo(id: string): Promise<{ onDisk: string | null; known: string | null | undefined }> {
  const onDisk = (await tx<string | undefined>('readonly', s => s.get(revKey(id)))) ?? null;
  return { onDisk, known: knownRev.get(id) };
}

/** Another tab (or window) saved this workbook after this tab last loaded or saved it. */
export class WorkbookConflictError extends Error {
  constructor(public workbook: string) {
    super(`"${workbook}" was saved from another tab after this tab opened it, so this save was not written (the other tab's copy is kept and still opens). Load the newer copy, or choose to keep this tab's copy.`);
    this.name = 'WorkbookConflictError';
  }
}

const sameRows = (a: Raw[][] | undefined, b: Raw[][]) => !!a && a.length === b.length && a.every((r, i) => r === b[i]);

/** Which row chunks of each sheet need writing; unchanged chunks keep their stored key. */
export function planRowChunks(wb: Workbook, prev: Map<string, SavedChunks> | undefined, prefix: string) {
  const writes: { key: string; rows: Raw[][] }[] = [];
  const now = new Map<string, SavedChunks>();
  const tag = Date.now().toString(36) + (stamp++).toString(36) + TAB_TAG;
  const sheets = wb.sheets.map(sh => {
    const p = prev?.get(sh.id);
    const keys: string[] = [], parts: Raw[][][] = [];
    const sparse = isSparseSheet(sh);
    // a sparse sheet: only the chunks with rows in them (a slice of each 2,000 rows of a billion would run out of memory)
    const which: number[] = [];
    if (sparse) eachIndex(sh.rows, (row, r) => { if (!row.length) return; const k = Math.floor(r / ROW_CHUNK); if (which[which.length - 1] !== k) which.push(k); });
    else for (let k = 0; k * ROW_CHUNK < sh.rows.length; k++) which.push(k);
    for (const k of which) {
      const part: Raw[][] = new Array(Math.min(ROW_CHUNK, sh.rows.length - k * ROW_CHUNK));
      for (let j = 0; j < part.length; j++) { const row = sh.rows[k * ROW_CHUNK + j]; if (row !== undefined) part[j] = row; }
      if (p && sameRows(p.parts[k], part)) keys[k] = p.keys[k];
      else { const key = `${prefix}:${sh.id}:${k}:${tag}`; writes.push({ key, rows: sparse ? packCells(part) as unknown as Raw[][] : part }); keys[k] = key; }
      parts[k] = part;
    }
    now.set(sh.id, { keys, parts });
    if (!sparse) return { ...sh, rows: [], rowChunks: keys } as StoredSheet;
    const at: Record<number, string> = {};
    for (const k of which) at[k] = keys[k];
    return { ...sh, rows: [], rowChunkAt: at } as StoredSheet;
  });
  const keysOf = (x: SavedChunks) => x.keys.filter(k => typeof k === 'string');
  const kept = new Set([...now.values()].flatMap(keysOf));
  const stale = prev ? [...prev.values()].flatMap(keysOf).filter(k => !kept.has(k)) : [];
  return { manifest: { ...wb, sheets: sheets as Workbook['sheets'] }, writes, stale, now };
}

/** Rows of a saved workbook are missing from this browser's storage (a piece was evicted or cleared). */
export class DamagedWorkbookError extends Error {
  constructor(public workbook: string, public sheet: string, public rows: [number, number][]) {
    super(`Part of "${workbook}" is missing from this browser's storage: rows ${rows.slice(0, 3).map(([a, b]) => `${a.toLocaleString()} to ${b.toLocaleString()}`).join(', ')}${rows.length > 3 ? ' and more' : ''} of the sheet ${sheet}. It was not opened, so autosave can't overwrite what is left. Open an earlier version (File > Versions) or restore a backup.`);
    this.name = 'DamagedWorkbookError';
  }
}

/** Put the rows back together from a stored record (older records hold the rows inline). */
export async function assemble(db: IDBDatabase, stored: Workbook, progress?: (done: number) => void): Promise<{ wb: Workbook; chunks: Map<string, SavedChunks> }> {
  const chunks = new Map<string, SavedChunks>();
  const total = stored.sheets.reduce((n, sh: StoredSheet) => n + (sh.rowChunks?.length ?? Object.keys(sh.rowChunkAt ?? {}).length), 0) || 1;
  let got = 0;
  const sheets = await Promise.all(stored.sheets.map(async (sh: StoredSheet) => {
    if (sh.rowChunkAt) {
      // a sparse sheet: its chunks hold [row, column, value] cells, row numbers inside the chunk
      const at = Object.entries(sh.rowChunkAt).map(([k, key]) => [+k, key] as const);
      const got2 = await Promise.all(at.map(([, key]) => req<unknown>(db.transaction(STORE).objectStore(STORE).get(key)).then(p => decode<[number, number, Raw][] | undefined>(key, p)).then(p => { got++; progress?.(got / total); return p; })));
      const lost = at.filter((_, i) => got2[i] === undefined).map(([k]) => [k * ROW_CHUNK + 1, (k + 1) * ROW_CHUNK] as [number, number]);
      if (lost.length) throw new DamagedWorkbookError(stored.name, sh.name, lost);
      const rows: Raw[][] = [];
      const keys: string[] = [], parts: Raw[][][] = [];
      at.forEach(([k, key], i) => {
        const part = unpackCells(got2[i]!);
        eachIndex(part, (row, j) => { rows[k * ROW_CHUNK + j] = row; });
        keys[k] = key;
      });
      // the parts as planRowChunks makes them, so an unchanged chunk is not written again
      for (const [k] of at) { const part: Raw[][] = new Array(Math.max(0, Math.min(ROW_CHUNK, rows.length - k * ROW_CHUNK))); for (let j = 0; j < part.length; j++) { const row = rows[k * ROW_CHUNK + j]; if (row !== undefined) part[j] = row; } parts[k] = part; }
      chunks.set(sh.id, { keys, parts });
      const { rowChunkAt: _a, ...rest } = sh; void _a;
      return { ...rest, rows };
    }
    if (!sh.rowChunks) return sh;
    const parts = await Promise.all(sh.rowChunks.map(k => req<unknown>(db.transaction(STORE).objectStore(STORE).get(k)).then(p => decode<Raw[][] | undefined>(k, p)).then(p => { got++; progress?.(got / total); return p; })));
    // a piece that is gone means rows are missing: opening the rest as if complete would let the
    // next autosave make the loss permanent, so the workbook is not opened
    const lost = parts.map((p, i) => (p === undefined ? i : -1)).filter(i => i >= 0);
    if (lost.length) throw new DamagedWorkbookError(stored.name, sh.name, lost.map(i => [i * ROW_CHUNK + 1, (i + 1) * ROW_CHUNK] as [number, number]));
    const fixed = parts.map(p => p ?? []);
    const rows: Raw[][] = [];
    // empty rows come back as [] (not holes) so the next edit leaves them, and their chunk, alone
    fixed.forEach((p, i) => { for (let j = 0; j < p.length; j++) rows[i * ROW_CHUNK + j] = p[j] ?? []; });
    chunks.set(sh.id, { keys: sh.rowChunks, parts: fixed.map((_, i) => rows.slice(i * ROW_CHUNK, (i + 1) * ROW_CHUNK)) });
    const { rowChunks: _k, ...rest } = sh; void _k;
    return { ...rest, rows };
  }));
  return { wb: { ...stored, sheets }, chunks };
}

function req<T>(r: IDBRequest): Promise<T> {
  return new Promise<T>((resolve, reject) => { r.onsuccess = () => resolve(r.result as T); r.onerror = () => reject(r.error); });
}
const idle = () => new Promise<void>(r => setTimeout(r, 0));

async function putChunks(db: IDBDatabase, writes: { key: string; rows: Raw[][] }[]) {
  // a few chunks per transaction, then let the page breathe
  for (let i = 0; i < writes.length; i += 4) {
    const batch = writes.slice(i, i + 4);
    // encrypted first (when device encryption is on): a transaction can't wait for anything else
    const values = await Promise.all(batch.map(w => encode(w.key, w.rows)));
    const t = db.transaction(STORE, 'readwrite');
    batch.forEach((w, j) => t.objectStore(STORE).put(values[j], w.key));
    await new Promise<void>((res, rej) => { t.oncomplete = () => res(); t.onerror = () => rej(t.error); t.onabort = () => rej(t.error); });
    await idle();
  }
}

let saving: Promise<void> = Promise.resolve();
/** `savedAt` keeps a restored workbook's own time; `keepLast` leaves "pick up where you left off" alone.
 * `overwrite`: save over whatever another tab saved since (the person chose to keep this tab's copy). */
export interface SaveOptions { savedAt?: number; keepLast?: boolean; overwrite?: boolean }
export function saveLocal(wb: Workbook, opts: SaveOptions = {}): Promise<void> {
  // saves run one after another so two never write the same keys at once; across tabs the
  // revision check in writeLocal keeps one tab from writing over (and deleting under) another
  saving = saving.catch(() => undefined).then(() => withSaveLock(wb.id, () => writeLocal(wb, opts)));
  return saving;
}

/** Across tabs: one save of a workbook at a time (Web Locks, where the browser has them). */
function withSaveLock<T>(id: string, fn: () => Promise<T>): Promise<T> {
  const locks = typeof navigator !== 'undefined' ? (navigator as Navigator & { locks?: LockManager }).locks : undefined;
  if (!locks?.request) return fn();
  return locks.request('meebi-save:' + id, () => fn()) as Promise<T>;
}

/** Remove chunks that no manifest refers to (best effort: a leftover chunk wastes space, nothing more). */
async function dropKeys(db: IDBDatabase, keys: string[]) {
  if (!keys.length) return;
  try {
    const t = db.transaction(STORE, 'readwrite');
    for (const k of keys) t.objectStore(STORE).delete(k);
    await new Promise<void>((res, rej) => { t.oncomplete = () => res(); t.onerror = () => rej(t.error); t.onabort = () => rej(t.error); });
  } catch { /* left for the next save of this workbook */ }
}

async function writeLocal(wb: Workbook, opts: SaveOptions): Promise<void> {
  const entry: RecentEntry = { id: wb.id, name: wb.name, savedAt: opts.savedAt ?? Date.now(), sheets: wb.sheets.length, tables: wb.tables.length, reports: wb.reports.length };
  const db = await openDb();
  try {
    // this tab never had this workbook (a restore, an import over an old copy) or the person chose
    // to keep this tab's copy: every chunk is written new, and the chunks of what is on disk now
    // are removed once the new manifest is in
    const replace = opts.overwrite || !knownRev.has(wb.id);
    let base = knownRev.get(wb.id) ?? null;
    let replaced: string[] = [];
    if (replace) {
      base = (await req<string | undefined>(db.transaction(STORE).objectStore(STORE).get(revKey(wb.id)))) ?? null;
      const onDisk = await decode<Workbook | undefined>('wb:' + wb.id, await req<unknown>(db.transaction(STORE).objectStore(STORE).get('wb:' + wb.id))).catch(() => undefined);
      replaced = chunkKeys(onDisk);
    }
    const plan = planRowChunks(wb, replace ? undefined : savedChunks.get(wb.id), `rows:${wb.id}`);
    try { await putChunks(db, plan.writes); }
    catch (e) { await dropKeys(db, plan.writes.map(w => w.key)); throw e; }
    const before = (await decode<RecentEntry[] | undefined>('recent', await req<unknown>(db.transaction(STORE).objectStore(STORE).get('recent')))) ?? [];
    let recent = nextRecent(before, entry);
    // a restored workbook goes where its own time puts it, not to the top
    if (opts.savedAt !== undefined) recent = [...recent].sort((a, b) => Number(!!b.pinned) - Number(!!a.pinned) || b.savedAt - a.savedAt);
    const [manifestV, recentV, lastV] = await Promise.all([encode('wb:' + wb.id, plan.manifest), encode('recent', recent), encode('last', wb.id)]);
    const rev = Date.now().toString(36) + (stamp++).toString(36) + TAB_TAG;
    const kept = new Set(plan.writes.map(w => w.key).concat([...plan.now.values()].flatMap(x => x.keys.filter(k => typeof k === 'string'))));
    const stale = replace ? replaced.filter(k => !kept.has(k)) : plan.stale;
    let conflict = false;
    const t = db.transaction(STORE, 'readwrite');
    const st = t.objectStore(STORE);
    // the check and the write happen in one transaction, so no other tab can save in between
    const cur = st.get(revKey(wb.id));
    cur.onsuccess = () => {
      if (((cur.result as string | undefined) ?? null) !== base) { conflict = true; t.abort(); return; }
      st.put(manifestV, 'wb:' + wb.id);
      st.put(rev, revKey(wb.id));
      st.put(recentV, 'recent');
      if (!opts.keepLast) st.put(lastV, 'last');
      for (const k of stale) st.delete(k);
    };
    try {
      await new Promise<void>((res, rej) => { t.oncomplete = () => res(); t.onerror = () => rej(t.error); t.onabort = () => rej(t.error); });
    } catch (e) {
      // nothing of this save is referenced: take its chunks back out
      await dropKeys(db, plan.writes.map(w => w.key));
      if (conflict) throw new WorkbookConflictError(wb.name);
      throw e;
    }
    savedChunks.set(wb.id, plan.now);
    knownRev.set(wb.id, rev);
  } finally { db.close(); }
}

/** Keep a workbook at the top of the recent list (and never drop it off the end). */
export function setPinned(id: string, pinned: boolean): Promise<RecentEntry[]> {
  return exclusive(async () => {
    const list = (await listRecent()).map(e => e.id === id ? { ...e, pinned: pinned || undefined } : e);
    await putRec('recent', list);
    return list;
  });
}

/** Search and order the recent list: pinned first, then newest. */
export function filterRecent(list: RecentEntry[], query: string): RecentEntry[] {
  const words = query.toLowerCase().split(/\s+/).filter(Boolean);
  return list
    .filter(e => words.every(w => e.name.toLowerCase().includes(w)))
    .sort((a, b) => Number(!!b.pinned) - Number(!!a.pinned) || b.savedAt - a.savedAt);
}

export interface StorageInfo { used?: number; quota?: number; persisted?: boolean }

/** How much this browser is holding for MeeBI, and whether it promised not to clear it. */
export async function storageInfo(): Promise<StorageInfo> {
  const st = typeof navigator !== 'undefined' ? navigator.storage : undefined;
  if (!st) return {};
  const [est, persisted] = await Promise.all([st.estimate?.().catch(() => undefined), st.persisted?.().catch(() => undefined)]);
  return { used: est?.usage, quota: est?.quota, persisted };
}

let askedPersist = false;
/** Ask the browser to keep MeeBI's saved work even when the disk runs low (asked once per visit). */
export async function keepStorage(): Promise<boolean> {
  if (askedPersist || typeof navigator === 'undefined' || !navigator.storage?.persist) return false;
  askedPersist = true;
  try { return (await navigator.storage.persisted?.()) || await navigator.storage.persist(); } catch { return false; }
}

/** Ids of every workbook stored in this browser, including ones that fell off the recent list. */
export async function storedWorkbookIds(): Promise<string[]> {
  try {
    const keys = await tx<IDBValidKey[]>('readonly', s => s.getAllKeys());
    return keys.map(String).filter(k => k.startsWith('wb:')).map(k => k.slice(3));
  } catch { return []; }
}

export async function listRecent(): Promise<RecentEntry[]> {
  try { return (await getRec<RecentEntry[]>('recent')) ?? []; } catch { return []; }
}

export async function loadLocal(id: string, progress?: (done: number) => void): Promise<Workbook | null> {
  // a save this tab started (closing the workbook, switching to another) finishes first: reading
  // under it would hand back the copy before it, and remember the revision before it
  await saving.catch(() => undefined);
  try {
    for (let attempt = 0; ; attempt++) {
      const db = await openDb();
      try {
        // the manifest and its revision from one snapshot
        const t = db.transaction(STORE);
        const [raw, rev] = await Promise.all([req<unknown>(t.objectStore(STORE).get('wb:' + id)), req<string | undefined>(t.objectStore(STORE).get(revKey(id)))]);
        const stored = await decode<Workbook | undefined>('wb:' + id, raw);
        if (!stored) return null;
        try {
          const { wb, chunks } = await assemble(db, stored, progress);
          if (chunks.size) savedChunks.set(id, chunks);
          knownRev.set(id, rev ?? null);
          asLoaded.add(wb);
          return wb;
        } catch (e) {
          // another tab saved while the chunks were being read (one it replaced was removed): read again
          const now = await req<string | undefined>(db.transaction(STORE).objectStore(STORE).get(revKey(id)));
          if (e instanceof DamagedWorkbookError && now !== rev && attempt < 3) continue;
          throw e;
        }
      } finally { db.close(); }
    }
  } catch (e) {
    // missing rows (or a record changed outside MeeBI) are said, not reported as "not stored"
    if (e instanceof DamagedWorkbookError || e instanceof VaultError) throw e;
    return null;
  }
}

export async function lastOpenedId(): Promise<string | null> {
  try { return (await getRec<string>('last')) ?? null; } catch { return null; }
}

const chunkKeys = (stored: Workbook | undefined) => (stored?.sheets ?? []).flatMap((sh: StoredSheet) => [...(sh.rowChunks ?? []), ...Object.values(sh.rowChunkAt ?? {})]).filter(k => typeof k === 'string');

export function forgetLocal(id: string): Promise<void> { return exclusive(() => forgetNow(id)); }
async function forgetNow(id: string): Promise<void> {
  const stored = await getRec<Workbook>('wb:' + id);
  for (const k of chunkKeys(stored)) await tx('readwrite', s => s.delete(k));
  savedChunks.delete(id);
  knownRev.delete(id);
  await tx('readwrite', s => s.delete('wb:' + id));
  await tx('readwrite', s => s.delete(revKey(id)));
  const list = (await listRecent()).filter(e => e.id !== id);
  await putRec('recent', list);
}

/**
 * Detects if MeeBI is running inside the Tauri native desktop app.
 */
export function isDesktopApp(): boolean {
  if (typeof window === 'undefined') return false;
  return Boolean(
    (window as any).__TAURI__ ||
    (window as any).__TAURI_INTERNALS__ ||
    (window as any).__TAURI_METADATA__ ||
    (typeof navigator !== 'undefined' && navigator.userAgent && navigator.userAgent.includes('Tauri'))
  );
}

/**
 * Detects if the current URL route targets /recents across any domain or host
 * (e.g. meebi.meeket.in/recents, meebi.in/recents, meebi.vercel.app/recents, or #/recents).
 * Ignored in desktop app where recents are handled natively.
 */
export function isRecentsRoute(): boolean {
  if (typeof window === 'undefined' || isDesktopApp()) return false;
  const p = (window.location.pathname || '').toLowerCase().replace(/\/+$/, '');
  const h = (window.location.hash || '').toLowerCase().replace(/\/+$/, '');
  // /recents, /recent and anything after them (/recents/whatever, /recents?x) all mean "open the last workbook"
  const seg = /(^|\/)recents?(\/|$)/;
  return seg.test(p) || /^#\/?recents?(\/|$|\?)/.test(h);
}

/**
 * Returns the generalized /recents URL for the current host/domain.
 */
export function getRecentsUrl(): string {
  if (typeof window === 'undefined') return '/recents';
  return `${window.location.origin}/recents`;
}

// ── Files ────────────────────────────────────────────────────────────────

/** A workbook as file text. Sheets with far-away cells keep only their cells, as [row, column, value]. */
export function workbookJson(wb: Workbook): string {
  const sheets = wb.sheets.map(sh => (isSparseSheet(sh) ? { ...sh, rows: [], cells: packCells(sh.rows) } : sh));
  return JSON.stringify({ __format: FILE_FORMAT, ...wb, sheets });
}

/** `session`: re-use this tab's key for the password (fast repeated saves, see seal()). */
export async function workbookToBlob(wb: Workbook, password?: string, opts: { session?: boolean } = {}): Promise<Blob> {
  const json = workbookJson(wb);
  const CS = (globalThis as unknown as { CompressionStream?: typeof CompressionStream }).CompressionStream;
  let blob: Blob;
  if (CS) {
    const stream = new Blob([json]).stream().pipeThrough(new CS('gzip'));
    blob = await new Response(stream).blob();
  } else blob = new Blob([json], { type: 'application/json' });
  if (!password) return blob;
  // encrypted: the gzip bytes, sealed with AES-GCM (see security/seal.ts)
  const sealed = await seal(new Uint8Array(await blob.arrayBuffer()), password, 'workbook', { session: opts.session });
  return new Blob([sealed], { type: 'application/octet-stream' });
}

/** Opening an encrypted .meebi file without (or with the wrong) password. */
export class PasswordNeeded extends Error {
  constructor(readonly wrong = false) { super(wrong ? 'Wrong password, or the file was changed after it was saved.' : 'This workbook is encrypted. Enter its password to open it.'); this.name = 'PasswordNeeded'; }
}

async function readMaybeGzip(file: Blob): Promise<string> {
  const head = new Uint8Array(await file.slice(0, 2).arrayBuffer());
  if (head[0] === 0x1f && head[1] === 0x8b) return gunzipLimited(file.stream());
  if (file.size > FILE_LIMITS.gzipBytes) throw new FileLimitError('This workbook file is bigger than MeeBI opens safely.');
  return file.text();
}

/** Is this .meebi file password-encrypted? */
export async function isEncryptedWorkbook(file: Blob): Promise<boolean> {
  return isSealed(new Uint8Array(await file.slice(0, 8).arrayBuffer()));
}

/** Read a .meebi (or legacy .tank workspace) file. An encrypted one needs `password`, or throws PasswordNeeded. */
export async function workbookFromFile(file: Blob, password?: string): Promise<{ wb: Workbook; note?: string; encrypted?: boolean }> {
  let encrypted = false;
  if (await isEncryptedWorkbook(file)) {
    if (!password) throw new PasswordNeeded();
    let plain: Uint8Array;
    try { plain = await unseal(new Uint8Array(await file.arrayBuffer()), password, 'workbook'); }
    catch (e) { if ((e as { reason?: string }).reason === 'password') throw new PasswordNeeded(true); throw e; }
    file = new Blob([plain.slice().buffer as ArrayBuffer]);
    encrypted = true;
  }
  const text = await readMaybeGzip(file);
  const data = JSON.parse(text);
  if (data?.__format === FILE_FORMAT && Array.isArray(data.sheets)) {
    delete data.__format;
    return { wb: migrate(data as Workbook), encrypted };
  }
  if (data?.__TANK_FORMAT__ || data?.allCleanedTables) return legacyTankToWorkbook(data);
  throw new Error('Not a MeeBI workbook file');
}

function migrate(wb: Workbook): Workbook {
  const sheets = (wb.sheets as (Workbook['sheets'][number] & { cells?: [number, number, Raw][] })[]).map(sh => {
    if (!Array.isArray(sh.cells)) return sh;
    const { cells, ...rest } = sh;
    return { ...rest, rows: unpackCells(cells) };
  });
  return {
    ...createWorkbook(wb.name),
    ...wb,
    sheets,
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

export function saveVersion(wb: Workbook, label: string): Promise<void> { return exclusive(() => writeVersion(wb, label)); }
async function writeVersion(wb: Workbook, label: string): Promise<void> {
  const key = `ver:${wb.id}:${Date.now()}`;
  // a snapshot is written in row chunks too, so a big workbook doesn't freeze the page while it saves
  const plan = planRowChunks(wb, undefined, key);
  const db = await openDb();
  try { await putChunks(db, plan.writes); } finally { db.close(); }
  await putRec(key, plan.manifest);
  const list = await listVersions(wb.id);
  list.unshift({ at: Date.now(), label, key, sheets: wb.sheets.length, cells: countCells(wb) });
  const keep = list.slice(0, 40);
  for (const old of list.slice(40)) {
    const stored = await getRec<Workbook>(old.key).catch(() => undefined);
    for (const k of chunkKeys(stored)) await tx('readwrite', s => s.delete(k));
    await tx('readwrite', s => s.delete(old.key));
  }
  await putRec(`versions:${wb.id}`, keep);
}

export async function listVersions(id: string): Promise<VersionEntry[]> {
  try { return (await getRec<VersionEntry[]>(`versions:${id}`)) ?? []; } catch { return []; }
}

export async function loadVersion(key: string): Promise<Workbook | null> {
  try {
    const db = await openDb();
    try {
      const stored = await decode<Workbook | undefined>(key, await req<unknown>(db.transaction(STORE).objectStore(STORE).get(key)));
      return stored ? (await assemble(db, stored)).wb : null;
    } finally { db.close(); }
  } catch { return null; }
}

// ── Trained custom formulas & local storage management ───────────────────

export interface TrainedFormula {
  name: string;
  params: string[];
  expr: string;
  lambdaRef: string;
  createdAt: number;
  description?: string;
}

export type StorageLocationMode = 'browser-indexeddb' | 'portable-exe' | 'appdata';

export interface StorageConfig {
  mode: StorageLocationMode;
  customPath?: string;
}

export function getStorageConfig(): StorageConfig {
  try {
    const raw = localStorage.getItem('meebi_storage_config');
    if (raw) return JSON.parse(raw);
  } catch { /* fallback */ }
  const isDesktop = isDesktopApp();
  return { mode: isDesktop ? 'portable-exe' : 'browser-indexeddb' };
}

export function setStorageConfig(cfg: StorageConfig) {
  try {
    localStorage.setItem('meebi_storage_config', JSON.stringify(cfg));
  } catch { /* ignore */ }
}

export function getTrainedFormulas(): TrainedFormula[] {
  try {
    const raw = localStorage.getItem('meebi_trained_formulas');
    if (raw) return JSON.parse(raw);
  } catch { /* fallback */ }
  return [];
}

export function saveTrainedFormula(tf: TrainedFormula): TrainedFormula[] {
  const list = getTrainedFormulas().filter(f => f.name.toUpperCase() !== tf.name.toUpperCase());
  list.unshift(tf);
  try {
    localStorage.setItem('meebi_trained_formulas', JSON.stringify(list));
  } catch { /* ignore */ }
  return list;
}

export function deleteTrainedFormula(name: string): TrainedFormula[] {
  const list = getTrainedFormulas().filter(f => f.name.toUpperCase() !== name.toUpperCase());
  try {
    localStorage.setItem('meebi_trained_formulas', JSON.stringify(list));
  } catch { /* ignore */ }
  return list;
}

