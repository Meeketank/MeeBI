// Automatic daily backups into a folder the person picks (a USB stick, OneDrive or any folder).
// In the desktop app the folder is written directly. In Chrome and Edge the browser remembers the
// folder and asks once per visit for permission to write to it. Other browsers can't write to a
// folder, so they get a daily reminder to download a backup instead.

import { buildBackup, BACKUP_EXT } from './backup';
import { idbGet, idbPut, idbDelete } from './persist';
import { desktop } from '../desktop';

export const DAY_MS = 24 * 60 * 60 * 1000;
const KEY = 'meebi.autoBackup';
const HANDLE_KEY = 'backup:folder';

export interface AutoBackupSettings {
  enabled: boolean;
  /** when the last backup (automatic or by hand) was made */
  lastAt?: number;
  /** the folder's name, for showing */
  folder?: string;
  /** the desktop app's folder path */
  path?: string;
  /** how many daily backups to keep in the folder (browser folders; the desktop app keeps one per weekday) */
  keep: number;
  lastError?: string;
}

export const AUTO_BACKUP_DEFAULTS: AutoBackupSettings = { enabled: false, keep: 7 };

export function loadAutoBackup(): AutoBackupSettings {
  try { return { ...AUTO_BACKUP_DEFAULTS, ...(JSON.parse(localStorage.getItem(KEY) ?? '{}') as Partial<AutoBackupSettings>) }; } catch { return { ...AUTO_BACKUP_DEFAULTS }; }
}
export function saveAutoBackup(s: AutoBackupSettings) {
  try { localStorage.setItem(KEY, JSON.stringify(s)); } catch { /* private window */ }
}
export const updateAutoBackup = (patch: Partial<AutoBackupSettings>) => { const s = { ...loadAutoBackup(), ...patch }; saveAutoBackup(s); return s; };

export const autoBackupDue = (s: AutoBackupSettings, now = Date.now()) => s.enabled && (!s.lastAt || now - s.lastAt >= DAY_MS);

// ── the folder ────────────────────────────────────────────────────────────

interface DirHandle {
  name: string;
  kind: 'directory';
  queryPermission?(o: { mode: 'readwrite' }): Promise<PermissionState>;
  requestPermission?(o: { mode: 'readwrite' }): Promise<PermissionState>;
  getFileHandle(name: string, o?: { create?: boolean }): Promise<{ createWritable(): Promise<{ write(b: Blob | Uint8Array): Promise<void>; close(): Promise<void> }> }>;
  removeEntry(name: string): Promise<void>;
  keys?(): AsyncIterable<string>;
  values?(): AsyncIterable<{ kind: string; name: string }>;
}

type DirPicker = (o?: { mode?: 'readwrite'; id?: string; startIn?: string }) => Promise<DirHandle>;
const dirPicker = (): DirPicker | undefined => (typeof window !== 'undefined' ? (window as unknown as { showDirectoryPicker?: DirPicker }).showDirectoryPicker : undefined);

/** Where automatic backups can go here: a desktop folder, a browser folder, or only reminders. */
export function backupTarget(): 'desktop' | 'folder' | 'reminder' {
  if (desktop()) return 'desktop';
  return dirPicker() ? 'folder' : 'reminder';
}

/** Ask for the backup folder. Returns its name, or null when cancelled. */
export async function pickBackupFolder(): Promise<string | null> {
  const app = desktop();
  if (app) {
    const path = await app.invoke<string | null>('pick_folder');
    if (!path) return null;
    const folder = path.split(/[\\/]/).filter(Boolean).pop() || path;
    updateAutoBackup({ path, folder, lastError: undefined });
    return folder;
  }
  const pick = dirPicker();
  if (!pick) return null;
  try {
    const dir = await pick({ mode: 'readwrite', id: 'meebi-backups', startIn: 'documents' });
    await idbPut(HANDLE_KEY, dir);
    updateAutoBackup({ folder: dir.name, path: undefined, lastError: undefined });
    return dir.name;
  } catch (e) {
    if ((e as Error).name === 'AbortError') return null;
    throw e;
  }
}

export async function forgetBackupFolder() {
  await idbDelete(HANDLE_KEY).catch(() => undefined);
  updateAutoBackup({ folder: undefined, path: undefined });
}

const DAILY = new RegExp(`^MeeBI backup \\d{4}-\\d{2}-\\d{2}${BACKUP_EXT.replace('.', '\\.')}$`);
const WEEKDAYS = ['Sunday', 'Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday'];

/** File name in the folder: one per day in a browser folder, one per weekday on the desktop (a rolling week). */
export function autoBackupName(target: 'desktop' | 'folder', at = new Date()): string {
  if (target === 'desktop') return `MeeBI backup (${WEEKDAYS[at.getDay()]})${BACKUP_EXT}`;
  const d = `${at.getFullYear()}-${String(at.getMonth() + 1).padStart(2, '0')}-${String(at.getDate()).padStart(2, '0')}`;
  return `MeeBI backup ${d}${BACKUP_EXT}`;
}

/** The daily backups to delete so only the newest `keep` stay (other files are never touched). */
export function backupsToPrune(names: string[], keep: number): string[] {
  return names.filter(n => DAILY.test(n)).sort().reverse().slice(Math.max(1, keep));
}

export type BackupRun = { ok: true; file: string; count: number } | { ok: false; reason: 'no-folder' | 'needs-permission' | 'error'; message?: string };

/**
 * Write a backup into the backup folder now. `interactive` is true when the person clicked
 * something, which is the only time a browser may ask for permission to write to the folder.
 */
export async function runAutoBackup(interactive: boolean): Promise<BackupRun> {
  const s = loadAutoBackup();
  const app = desktop();
  try {
    if (app) {
      if (!s.path) return { ok: false, reason: 'no-folder' };
      const { bytes, count } = await buildBackup();
      const file = autoBackupName('desktop');
      // src-tauri/src/files.rs save_to_folder: writes into the chosen folder with no dialog
      const { invoke } = await import('@tauri-apps/api/core');
      await invoke<string>('save_to_folder', bytes, { headers: { 'x-folder': encodeURIComponent(s.path), 'x-file-name': encodeURIComponent(file) } });
      updateAutoBackup({ lastAt: Date.now(), lastError: undefined });
      return { ok: true, file, count };
    }
    const dir = await idbGet<DirHandle>(HANDLE_KEY).catch(() => undefined);
    if (!dir) return { ok: false, reason: 'no-folder' };
    let perm = (await dir.queryPermission?.({ mode: 'readwrite' })) ?? 'granted';
    if (perm !== 'granted' && interactive) perm = (await dir.requestPermission?.({ mode: 'readwrite' })) ?? 'denied';
    if (perm !== 'granted') return { ok: false, reason: 'needs-permission' };
    const { bytes, count } = await buildBackup();
    const file = autoBackupName('folder');
    const w = await (await dir.getFileHandle(file, { create: true })).createWritable();
    await w.write(bytes);
    await w.close();
    const names: string[] = [];
    if (dir.values) for await (const e of dir.values()) if (e.kind === 'file') names.push(e.name);
    for (const old of backupsToPrune(names, s.keep)) await dir.removeEntry(old).catch(() => undefined);
    updateAutoBackup({ lastAt: Date.now(), lastError: undefined });
    return { ok: true, file, count };
  } catch (e) {
    const message = backupErrorMessage(e);
    updateAutoBackup({ lastError: message });
    return { ok: false, reason: 'error', message };
  }
}

/** A failed backup in words a person can act on (a full disk, a folder that went away, a locked file). */
export function backupErrorMessage(e: unknown): string {
  const name = (e as Error)?.name ?? '', msg = String((e as Error)?.message ?? e);
  if (name === 'QuotaExceededError' || /quota|no space|disk full|ENOSPC|not enough space/i.test(msg)) return 'the backup folder\'s drive is full. Free some space there or pick another folder; your workbooks on this device are unchanged';
  if (name === 'NotFoundError' || /ENOENT|cannot find the path|not found/i.test(msg)) return 'the backup folder is no longer there (a USB stick taken out, or the folder moved). Pick the folder again';
  if (name === 'NotAllowedError' || name === 'SecurityError' || /EACCES|EPERM|denied/i.test(msg)) return 'MeeBI is not allowed to write to the backup folder. Pick it again and allow access';
  if (name === 'NoModificationAllowedError' || /EBUSY|locked|in use/i.test(msg)) return 'the backup file is open in another program. Close it and try again';
  return msg;
}
