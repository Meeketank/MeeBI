// Backups of everything MeeBI keeps on this device: every saved workbook (not only the open
// one), pinned workbooks and trained formulas, in one .meebibackup file. The file is a plain zip:
// each workbook inside is an ordinary .meebi file, so a single workbook can also be pulled out
// and opened with File > Open. Restoring never overwrites newer work.

import { zipSync, unzipSync, strToU8, strFromU8 } from 'fflate';
import type { Workbook } from '../engine/types';
import { FILE_FORMAT } from '../engine/types';
import { newId } from '../engine/address';
import {
  listRecent, loadLocal, saveLocal, storedWorkbookIds, setPinned,
  getTrainedFormulas, saveTrainedFormula, workbookFromFile, type RecentEntry, type TrainedFormula,
} from './persist';
import { checkArchive } from '../security/limits';
import { markFromFile } from '../security/trust';
import { seal, unseal, isSealed } from '../security/seal';

export const BACKUP_EXT = '.meebibackup';
const KIND = 'meebi-backup';

export interface BackupItem { id: string; name: string; savedAt: number; pinned?: boolean; file: string; sheets: number }
export interface BackupManifest { kind: typeof KIND; version: 1; createdAt: number; items: BackupItem[]; trainedFormulas: TrainedFormula[] }

const fileSafe = (n: string) => n.replace(/[\\/:*?"<>|]+/g, '_').replace(/\s+/g, ' ').trim().slice(0, 80) || 'workbook';

/** Pack workbooks into backup bytes (pure: no storage access, so it can be tested). */
/**
 * What a workbook needs that its file does not carry: the rows of big tables stay in DuckDB and the
 * file they came from (only a preview and the edits are saved), so another device needs those files.
 */
export function externalData(wb: Workbook): string[] {
  return wb.tables.filter(t => t.big).map(t => `${t.name}: ${t.big!.fileName} (${t.big!.rows.toLocaleString()} rows)`);
}

export function packBackup(books: { wb: Workbook; entry?: RecentEntry }[], trainedFormulas: TrainedFormula[], createdAt = Date.now()): Uint8Array {
  const files: Record<string, Uint8Array> = {};
  const items: BackupItem[] = [];
  const outside = books.flatMap(({ wb }) => externalData(wb).map(x => `${wb.name} > ${x}`));
  for (const { wb, entry } of books) {
    const file = `workbooks/${fileSafe(wb.name)} (${wb.id}).meebi`;
    files[file] = strToU8(JSON.stringify({ __format: FILE_FORMAT, ...wb }));
    items.push({ id: wb.id, name: wb.name, savedAt: entry?.savedAt ?? createdAt, pinned: entry?.pinned, file, sheets: wb.sheets.length });
  }
  const manifest: BackupManifest = { kind: KIND, version: 1, createdAt, items, trainedFormulas };
  files['manifest.json'] = strToU8(JSON.stringify(manifest, null, 2));
  files['README.txt'] = strToU8([
    'MeeBI backup',
    `Made ${new Date(createdAt).toLocaleString()} with ${items.length} workbook${items.length === 1 ? '' : 's'}.`,
    '',
    'To restore everything: open MeeBI, then Backups > Restore a backup, and pick this file.',
    'To open one workbook: unzip this file and open any .meebi file in the workbooks folder with File > Open.',
    ...(outside.length ? ['', 'NOT INCLUDED: the full rows of these big tables. The backup keeps their preview and your edits; on another device, open each file again from its sheet to bring the rows back:', ...outside.map(x => `- ${x}`)] : []),
  ].join('\r\n'));
  return zipSync(files, { level: 6 });
}

/** Read a backup's list of workbooks (throws when the file isn't a MeeBI backup). */
export function readBackup(bytes: Uint8Array): { manifest: BackupManifest; files: Record<string, Uint8Array> } {
  let files: Record<string, Uint8Array>;
  checkArchive(bytes);
  try { files = unzipSync(bytes); } catch { throw new Error('This file is not a MeeBI backup.'); }
  const raw = files['manifest.json'];
  const manifest = raw ? JSON.parse(strFromU8(raw)) as BackupManifest : null;
  if (manifest?.kind !== KIND || !Array.isArray(manifest.items)) throw new Error('This file is not a MeeBI backup.');
  return { manifest, files };
}

/** Every workbook saved on this device, packed into one backup. The newest work first. */
export async function buildBackup(progress?: (done: number, total: number) => void): Promise<{ bytes: Uint8Array; count: number; skipped: string[]; outside: string[] }> {
  const recent = await listRecent();
  // workbooks that fell off the recent list are still stored, so they are backed up too
  const ids = [...new Set([...recent.map(r => r.id), ...await storedWorkbookIds()])];
  const books: { wb: Workbook; entry?: RecentEntry }[] = [];
  const skipped: string[] = [];
  for (let i = 0; i < ids.length; i++) {
    const name = recent.find(r => r.id === ids[i])?.name ?? ids[i];
    const wb = await loadLocal(ids[i]).catch(e => { skipped.push(`${name} (${(e as Error).message})`); return undefined; });
    if (wb) books.push({ wb, entry: recent.find(r => r.id === ids[i]) });
    else if (wb === null) skipped.push(name);
    progress?.(i + 1, ids.length);
  }
  return { bytes: packBackup(books, getTrainedFormulas()), count: books.length, skipped, outside: books.flatMap(({ wb }) => externalData(wb).map(x => `${wb.name} > ${x}`)) };
}

export const backupFileName = (at = new Date()) => `MeeBI backup ${at.toISOString().slice(0, 10)}${BACKUP_EXT}`;

/** What restoring would do with each workbook in the backup. */
export type RestoreAction = 'add' | 'replace' | 'skip-newer' | 'copy';
export interface RestorePlanItem { item: BackupItem; action: RestoreAction; localSavedAt?: number }

/**
 * Decide per workbook: add it when this device doesn't have it, replace an older copy, keep a
 * newer one here, and restore the workbook that is open right now as a separate copy (so the
 * open one can't overwrite it on its next autosave).
 */
export function planRestore(items: BackupItem[], local: RecentEntry[], openId?: string): RestorePlanItem[] {
  return items.map(item => {
    const here = local.find(e => e.id === item.id);
    if (!here) return { item, action: 'add' };
    if (here.savedAt >= item.savedAt) return { item, action: 'skip-newer', localSavedAt: here.savedAt };
    return { item, action: item.id === openId ? 'copy' : 'replace', localSavedAt: here.savedAt };
  });
}

export interface RestoreResult { added: number; replaced: number; copied: number; skipped: number; formulas: number; failed: string[] }

export async function restoreBackup(bytes: Uint8Array, openId?: string, progress?: (done: number, total: number) => void): Promise<RestoreResult> {
  const { manifest, files } = readBackup(bytes);
  const plan = planRestore(manifest.items, await listRecent(), openId);
  const res: RestoreResult = { added: 0, replaced: 0, copied: 0, skipped: 0, formulas: 0, failed: [] };
  let done = 0;
  for (const p of plan) {
    progress?.(++done, plan.length);
    if (p.action === 'skip-newer') { res.skipped++; continue; }
    const data = files[p.item.file];
    if (!data) { res.failed.push(p.item.name); continue; }
    try {
      let { wb } = await workbookFromFile(new Blob([data.slice()]));
      if (p.action === 'copy') wb = { ...wb, id: newId('wb'), name: `${wb.name} (restored)` };
      // a backup file may come from anywhere: its code and connections wait until trusted
      markFromFile(wb);
      // reading the older copy first lets the save free the rows it replaces
      if (p.action === 'replace') await loadLocal(wb.id);
      await saveLocal(wb, { savedAt: p.item.savedAt, keepLast: true });
      if (p.item.pinned) await setPinned(wb.id, true);
      res[p.action === 'add' ? 'added' : p.action === 'replace' ? 'replaced' : 'copied']++;
    } catch { res.failed.push(p.item.name); }
  }
  const have = new Set(getTrainedFormulas().map(f => f.name.toUpperCase()));
  for (const f of manifest.trainedFormulas ?? []) if (!have.has(f.name.toUpperCase())) { saveTrainedFormula(f); res.formulas++; }
  return res;
}

/** Is this backup file password-encrypted? */
export const isEncryptedBackup = (bytes: Uint8Array) => isSealed(bytes);

/** Encrypt backup bytes with a password (AES-GCM, see security/seal.ts). */
export const encryptBackup = (bytes: Uint8Array, password: string) => seal(bytes, password, 'backup');

/** Decrypt an encrypted backup; throws SealError for a wrong password or a changed file. */
export const decryptBackup = (bytes: Uint8Array, password: string) => unseal(bytes, password, 'backup');

export function describeRestore(r: RestoreResult): string {
  const parts = [
    r.added && `${r.added} added`, r.replaced && `${r.replaced} brought back to the backup's version`,
    r.copied && `${r.copied} restored as a copy because it is open`, r.skipped && `${r.skipped} kept as they are (newer here)`,
    r.formulas && `${r.formulas} trained formula${r.formulas === 1 ? '' : 's'} added`,
  ].filter(Boolean);
  const head = parts.length ? `Restored the backup: ${parts.join(', ')}.` : 'The backup had nothing new for this device.';
  return r.failed.length ? `${head} Couldn't read ${r.failed.join(', ')}.` : head;
}
