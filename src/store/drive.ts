// Google Drive and "Collab and work" state. The Google sign-in is kept by cloud/google/auth.ts until
// its short-lived token runs out, and renewed quietly after that, so people are not asked to sign
// in again and again. This browser also keeps which Drive file each workbook was linked to (a file
// id and name), so a reload links the workbook again by itself.
//
// Live sync: every couple of seconds the Drive file is checked. Others' saves are merged into the
// open workbook cell by cell, in the background (no loading screen, no jump, no animation), and
// edits here are saved a moment after typing stops. Who else is here, and which cells they have
// selected, travels in small notes on the Drive file; each person gets their own colour.
//
// The start screen lists every MeeBI workbook in the signed-in Drive (refreshed by itself), so a
// file saved on the website shows up in the desktop app, and the other way round, with one click to
// open it. The desktop app signs in through the web browser and renews its token with no click.

import { create } from 'zustand';
import { useStore } from './store';
import { googleAuth, GoogleAuthError } from '../cloud/google/auth';
import { account, accountEmail } from '../cloud/account/account';
import { linkMeeGroupDrive, meeGroupDriveToken } from '../cloud/account/meegroupDrive';
import { createDriveApi, DriveApiError, type DriveFileMeta, type DrivePermission } from '../cloud/google/driveApi';
import { pickWorkbook, PickerError } from '../cloud/google/picker';
import { saveBack, checkSave, linkFromMeta, remoteChanged, DriveConflictError, driveFileName, conflictCopyName, theirCopyName, presenceKey, presenceValue, activePeople, VIEW_ONLY, type DriveLink, type Collaborator, type PresenceSelection, type SaveOverlap, type PendingSave } from '../cloud/google/sync';
import { mergeWorkbooks, type MergeConflict } from '../cloud/google/merge';
import { normRange } from '../engine/address';
import { driveAvailable } from '../cloud/google/config';
import { isDesktop } from '../desktop';
import type { Workbook } from '../engine/types';
import { filePassword, rememberFilePassword } from '../security/fileKeys';
import { openExternal } from '../security/links';

export type DriveStatus = 'off' | 'connecting' | 'connected' | 'expired' | 'error';

/** Shown when the owner takes away this person's access to the open shared workbook. */
export const accessRevokedMessage = (name: string) => `Access for ${name} has been updated. Ask the admin to re-grant access.`;
export type DriveBusy = 'opening' | 'saving' | 'sharing' | 'checking' | null;

export interface DriveState {
  status: DriveStatus;
  account?: { email?: string; name?: string; picture?: string };
  /** the last problem, in words a person can act on (shown in an alert region) */
  error?: string;
  busy: DriveBusy;
  link?: DriveLink;
  /** the Drive copy changed while this one has unsaved edits: the person chooses what happens */
  conflict?: { latest: DriveFileMeta };
  /** save edits to Drive by themselves and pick up others' edits */
  liveSync: boolean;
  lastSyncAt?: number;
  others: Collaborator[];
  /** the connection to Drive dropped (offline, or Google did not answer): MeeBI keeps trying by itself */
  reconnecting?: boolean;
  /** the open shared workbook's owner took this person's access away (the file name) */
  revoked?: string;
  permissions?: DrivePermission[];
  /** a file id from an invite link (?drive=...) waiting to be opened */
  invite?: string;
  /** the Collab and work dialog is open */
  collabOpen: boolean;
  /** the MeeBI workbooks in the signed-in Drive, newest first (undefined until first listed) */
  files?: DriveFileMeta[];
  filesLoading?: boolean;
  filesError?: string;
  filesAt?: number;
  /** the desktop app's Google sign-in is ready (re-renders what checks driveAvailable) */
  nativeReady?: boolean;
  /**
   * Someone else changed the same cells (or saved at the same moment and their version could not
   * be merged): their version was kept as a separate Drive file and pinned in the file's version
   * history, so nothing is lost. Shown until dismissed.
   */
  kept?: KeptVersion;
  /**
   * Saves already uploaded whose check is not finished: MeeBI has not yet confirmed that no other
   * save landed in between (or that one which did is pinned and recovered). While any is here the
   * app says "Checking Drive save", never "Saved to Drive". Kept on this device across reloads.
   */
  verifying: PendingSave[];
}

export interface KeptVersion { file: string; who: string; cells: string[]; copyName?: string; copyLink?: string; revisionId?: string; /** pinned in the file's version history */ pinned?: boolean }

export const useDrive = create<DriveState>(() => ({ status: 'off', busy: null, liveSync: true, others: [], collabOpen: false, verifying: [] }));

const api = createDriveApi(() => googleAuth.token());
const set = (p: Partial<DriveState>) => useDrive.setState(p);

const get = () => useDrive.getState();
const app = () => useStore.getState();

/** The workbook as it was when it last matched the Drive file; any other object means unsaved edits. */
let syncedWb: Workbook | null = null;
export const hasUnsyncedEdits = () => { const l = get().link; return !!l && app().wb.id === l.wbId && app().wb !== syncedWb; };

// ── saves still being checked (kept across reloads) ──────────────────────────

const PENDING_KEY = 'meebi.drivePendingSaves';
function readPending(): PendingSave[] {
  try { const v = JSON.parse(localStorage.getItem(PENDING_KEY) ?? '[]'); return Array.isArray(v) ? v.filter(x => x && typeof x.fileId === 'string' && typeof x.ourRev === 'string') : []; } catch { return []; }
}
function writePending(list: PendingSave[]) {
  useDrive.setState({ verifying: list });
  try { localStorage.setItem(PENDING_KEY, JSON.stringify(list)); } catch { /* storage blocked: kept for this visit */ }
}
// saves left unchecked before a reload
useDrive.setState({ verifying: readPending() });
function addPending(p: PendingSave) {
  const list = get().verifying.filter(x => !(x.fileId === p.fileId && x.ourRev === p.ourRev));
  writePending([...list, p]);
  scheduleVerify(0);
}
function dropPending(p: PendingSave) { writePending(get().verifying.filter(x => !(x.fileId === p.fileId && x.ourRev === p.ourRev))); }
/** The linked file has a save whose check is not finished. */
export const saveUnverified = (fileId?: string) => !!fileId && get().verifying.some(p => p.fileId === fileId);

/** Waits between checks of a pending save: soon at first, then less often (never stops while the file is open). */
const VERIFY_BACKOFF_MS = [2_000, 5_000, 15_000, 30_000, 60_000, 120_000, 300_000];
let verifyTimer: ReturnType<typeof setTimeout> | undefined;
let verifyTries = 0;
function scheduleVerify(delay?: number) {
  clearTimeout(verifyTimer);
  if (!get().verifying.length) { verifyTries = 0; return; }
  const ms = delay ?? VERIFY_BACKOFF_MS[Math.min(verifyTries, VERIFY_BACKOFF_MS.length - 1)];
  verifyTimer = setTimeout(() => { void verifyPendingSaves(); }, ms);
}

/**
 * Finish the check of every save still pending for the linked file: confirm nobody else's save was
 * replaced, or pin and recover the one that was (their version kept as its own Drive file). A
 * check that still can't be completed (Drive's list is behind, errors, a pin or a download that
 * fails) stays pending and is tried again later; a reload picks it up from this device's storage.
 * Returns how many are still pending.
 */
export async function verifyPendingSaves(): Promise<number> {
  const l = get().link;
  const mine = l ? get().verifying.filter(p => p.fileId === l.fileId) : [];
  if (!l || !mine.length) return get().verifying.length;
  if (get().status !== 'connected' && !(await ensureConnected().catch(() => false))) { verifyTries++; scheduleVerify(); return get().verifying.length; }
  for (const p of mine) {
    let c;
    try { c = await checkSave(api, p.fileId, p.baseRev, p.ourRev); }
    catch (e) { addReason(p, `Google Drive didn't answer the check (${e instanceof Error ? e.message : String(e)})`); continue; }
    if (c.state === 'unverified') { addReason(p, c.reason); continue; }
    if (c.state === 'clear') { dropPending(p); continue; }
    if (!c.pinned) { addReason({ ...p, overlap: c.overlap }, "the other person's version couldn't be pinned on Google Drive yet"); continue; }
    // pinned: their version is safe in Drive's history; keep it as its own file so it is easy to find
    try {
      const blob = await api.downloadRevision(p.fileId, c.overlap.revisionId);
      const copy = await api.create(theirCopyName(l.name, c.overlap.who), blob);
      upsertFile(copy);
      set({ kept: { file: l.name, who: c.overlap.who, cells: [], revisionId: c.overlap.revisionId, pinned: true, copyName: copy.name, copyLink: copy.webViewLink } });
      app().toast(`${c.overlap.who} saved "${l.name}" at the same moment as you. Their version is saved in your Drive as "${copy.name}" and pinned in the file's version history, so nothing is lost.`, 'info', undefined, 20_000);
      dropPending(p);
    } catch (e) {
      addReason({ ...p, overlap: c.overlap }, `the other person's version couldn't be downloaded yet (${e instanceof Error ? e.message : String(e)})`);
    }
  }
  const left = get().verifying.filter(p => p.fileId === l.fileId).length;
  if (left) { verifyTries++; scheduleVerify(); } else verifyTries = 0;
  return left;
}
function addReason(p: PendingSave, reason: string) {
  writePending(get().verifying.map(x => (x.fileId === p.fileId && x.ourRev === p.ourRev ? { ...x, ...p, reason } : x)));
}

// ── remembered links (file id and name only) ─────────────────────────────────

const LINKS_KEY = 'meebi.driveLinks';
type SavedLink = Pick<DriveLink, 'fileId' | 'name' | 'headRevisionId' | 'md5Checksum' | 'version' | 'ownedByMe'> & {
  /** edits were made here that are not on Drive yet */
  dirty?: boolean;
};
function readLinks(): Record<string, SavedLink> { try { return JSON.parse(localStorage.getItem(LINKS_KEY) ?? '{}') as Record<string, SavedLink>; } catch { return {}; } }
let dirtyMarked = false;
/** Others' changes are being put in: not an edit made here, so nothing to save back. */
let applyingRemote = false;
/** Note on this device that the linked workbook has edits not on Drive yet (so a reload knows). */
function markDirty(l: DriveLink) {
  if (dirtyMarked) return;
  dirtyMarked = true;
  try { const all = readLinks(); if (all[l.wbId]) { all[l.wbId].dirty = true; localStorage.setItem(LINKS_KEY, JSON.stringify(all)); } } catch { /* storage blocked */ }
}
function rememberLink(l: DriveLink | undefined, wbId?: string) {
  dirtyMarked = false;
  try {
    const all = readLinks();
    if (l) all[l.wbId] = { fileId: l.fileId, name: l.name, headRevisionId: l.headRevisionId, md5Checksum: l.md5Checksum, version: l.version, ownedByMe: l.ownedByMe, dirty: l.wbId === app().wb.id && app().wb !== syncedWb };
    else if (wbId) delete all[wbId];
    localStorage.setItem(LINKS_KEY, JSON.stringify(all));
  } catch { /* storage blocked: the link just isn't remembered */ }
}
export const rememberedLink = (wbId: string): SavedLink | undefined => readLinks()[wbId];

// ── errors ───────────────────────────────────────────────────────────────────

function fail(e: unknown, what: string): void {
  if (e instanceof GoogleAuthError && e.kind === 'expired') { set({ status: 'expired', error: e.message }); return; }
  if (e instanceof DriveApiError && e.kind === 'auth') { googleAuth.drop(); set({ status: 'expired', error: e.message }); return; }
  const msg = e instanceof Error ? e.message : String(e);
  set({ error: `${what}: ${msg}` });
  app().toast(`${what}: ${msg}`, 'error', undefined, 9000);
}

// ── connecting ───────────────────────────────────────────────────────────────

/** Sign in with Google (opens Google's window; call from a click). Resolves true when connected. */
export async function connectDrive(): Promise<boolean> {
  if (!driveAvailable()) { set({ status: 'error', error: 'Google Drive is not available here.' }); return false; }
  const reconnect = get().status === 'expired';
  set({ status: 'connecting', error: undefined });
  try {
    const known = get().account?.email ?? googleAuth.savedAccount()?.email ?? accountEmail();
    await googleAuth.connect({ prompt: reconnect || known ? '' : 'select_account', loginHint: known });
    const account = await api.userInfo().catch(() => undefined);
    if (account) googleAuth.rememberAccount(account);
    signedIn(account ?? get().account);
    // a workbook linked before the page was reloaded picks its link back up
    void relinkOpenWorkbook();
    return true;
  } catch (e) {
    const cancelled = e instanceof GoogleAuthError && (e.kind === 'popup_closed' || e.kind === 'access_denied');
    set({ status: cancelled && reconnect ? 'expired' : cancelled ? 'off' : 'error', error: e instanceof Error ? e.message : String(e) });
    return false;
  }
}

/** Connected: watch the linked file, keep the token fresh and list the Drive workbooks. */
function signedIn(account: DriveState['account']) {
  set({ status: 'connected', account, error: undefined, reconnecting: false });
  startWatching();
  renewBeforeExpiry();
  void refreshDriveFiles();
}

/** Disconnect: revokes MeeBI's Google access and forgets the token. Workbooks stay on this device. */
export async function disconnectDrive(): Promise<void> {
  stopWatching();
  const l = get().link;
  if (l) await leavePresence(l.fileId).catch(() => { /* best effort */ });
  await googleAuth.revoke();
  syncedWb = null;
  set({ status: 'off', account: undefined, error: undefined, link: undefined, conflict: undefined, others: [], permissions: undefined, busy: null, files: undefined, filesError: undefined, filesAt: undefined });
  app().toast('Disconnected from Google Drive. MeeBI no longer has access to your Drive.', 'success');
}

async function ensureConnected(): Promise<boolean> {
  if (get().status === 'connected' && googleAuth.hasToken()) return true;
  return connectDrive();
}

// ── opening ──────────────────────────────────────────────────────────────────

async function readInto(meta: DriveFileMeta): Promise<boolean> {
  const blob = await api.download(meta.id);
  const { openWorkbookFile } = await import('../ui/shell/fileActions');
  // reloading an encrypted workbook that is open here: its password from this visit is tried first
  const l = get().link;
  const known = l?.fileId === meta.id && l.encrypted ? filePassword(l.wbId) : undefined;
  const opened = await openWorkbookFile(new File([blob], meta.name, { type: blob.type }), { password: known });
  if (!opened) return false;
  const link = linkFromMeta(meta, opened.wb.id, opened.encrypted);
  syncedWb = opened.wb;
  set({ link, conflict: undefined, lastSyncAt: Date.now(), permissions: undefined, revoked: undefined });
  rememberLink(link);
  return true;
}

/**
 * Bring others' saves into the open workbook in the background: no loading screen, no change of
 * sheet or selection. Edits made here and not yet on Drive are kept (merged cell by cell) and
 * saved straight after. An encrypted file is decrypted here with the password it was opened with
 * (Google only ever holds the encrypted bytes). False when it could not be done quietly (an
 * encrypted file whose password this tab doesn't have).
 */
async function pullQuietly(meta: DriveFileMeta): Promise<boolean> {
  const l = get().link;
  if (!l) return false;
  const password = l.encrypted ? filePassword(l.wbId) : undefined;
  if (l.encrypted && !password) return false;
  const blob = await api.download(meta.id);
  const { workbookFromFile } = await import('../io/persist');
  const { wb: theirs } = await workbookFromFile(blob, password);
  // the person may have opened another workbook while it downloaded
  if (get().link?.fileId !== l.fileId || app().wb.id !== l.wbId) return true;
  const mine = app().wb;
  const pending = hasUnsyncedEdits() && syncedWb;
  const conflicts: MergeConflict[] = [];
  const next = pending ? mergeWorkbooks(syncedWb!, mine, theirs, conflicts) : theirs;
  // both changed the same cells: this copy's values win in the merge, so theirs is kept as a copy first
  // ...and when it can't be kept, nothing is merged or saved over it: the person chooses instead
  if (conflicts.length && !(await keepTheirs(l, blob, meta.headRevisionId, whoChanged(meta), conflicts))) return false;
  applyingRemote = true;
  try { app().applyRemote(next); } finally { applyingRemote = false; }
  // what is on Drive now (theirs) is the new base; the merged copy still holds edits to save
  syncedWb = pending ? { ...theirs, id: mine.id } : app().wb;
  const link = { ...linkFromMeta(meta, l.wbId, l.encrypted) };
  set({ link, conflict: undefined, lastSyncAt: Date.now() });
  rememberLink(link);
  if (pending) scheduleSave(0);
  return true;
}

/** Choose a workbook in Google Drive and open it. `fileId`: open the chooser on that file (an invite). */
export async function openFromDrive(fileId?: string): Promise<void> {
  if (!(await ensureConnected())) return;
  set({ busy: 'opening', error: undefined });
  try {
    const picked = await pickWorkbook(googleAuth.token(), { fileId, title: fileId ? 'Open the shared MeeBI workbook' : undefined });
    if (!picked) return;
    const meta = await api.meta(picked.id);
    if (await readInto(meta)) {
      set({ invite: undefined });
      upsertFile(meta);
      app().toast(`Opened "${meta.name}" from Google Drive${meta.canEdit ? '' : ' (view only)'}.`, 'success');
    }
  } catch (e) {
    if (e instanceof PickerError) { set({ error: e.message }); app().toast(e.message, 'error', undefined, 9000); }
    else fail(e, "Couldn't open from Google Drive");
  } finally { set({ busy: null }); }
}

// ── the start screen's list of Drive workbooks ───────────────────────────────

let listing: Promise<void> | null = null;

/**
 * Lists the MeeBI workbooks in the signed-in Drive. Called on sign-in and by the start screen
 * every few seconds while it shows, so a file saved from another device appears by itself.
 */
export function refreshDriveFiles(): Promise<void> {
  if (get().status !== 'connected' || !googleAuth.hasToken()) return Promise.resolve();
  if (listing) return listing;
  set({ filesLoading: true });
  listing = (async () => {
    try {
      const files = await api.listWorkbooks();
      set({ files, filesAt: Date.now(), filesError: undefined });
    } catch (e) {
      if ((e instanceof GoogleAuthError && e.kind === 'expired') || (e instanceof DriveApiError && e.kind === 'auth')) { onExpired(); return; }
      set({ filesError: e instanceof Error ? e.message : String(e) });
    } finally { set({ filesLoading: false }); listing = null; }
  })();
  return listing;
}

/** Keeps one file's entry in the list up to date after a save here (newest first). */
function upsertFile(meta: DriveFileMeta) {
  const files = get().files;
  if (!files) return;
  set({ files: [meta, ...files.filter(f => f.id !== meta.id)] });
}

/** The open workbook's Drive file, when it is one from the list. */
export const openDriveFileId = () => { const l = get().link; return l && app().started && app().wb.id === l.wbId ? l.fileId : undefined; };

/** Opens a workbook from the start screen's Drive list: one click, no file chooser. */
export async function openDriveFile(fileId: string): Promise<void> {
  if (!(await ensureConnected())) return;
  if (get().busy) return;
  set({ busy: 'opening', error: undefined });
  try {
    const meta = await api.meta(fileId);
    if (await readInto(meta)) {
      upsertFile(meta);
      app().toast(`Opened "${meta.name}" from Google Drive${meta.canEdit ? '' : ' (view only)'}. Changes sync by themselves.`, 'success');
    }
  } catch (e) {
    if (e instanceof DriveApiError && e.kind === 'not_found') { set({ files: get().files?.filter(f => f.id !== fileId) }); }
    fail(e, "Couldn't open from Google Drive");
  } finally { set({ busy: null }); }
}

/** Reload the Drive copy over the open one (the person chose to take the other version). */
export async function reloadFromDrive(): Promise<void> {
  const l = get().link;
  if (!l) return;
  set({ busy: 'opening' });
  try {
    const meta = await api.meta(l.fileId);
    syncedWb = app().wb;
    await readInto(meta);
    app().toast(`Reloaded "${meta.name}" from Google Drive.`, 'success');
  } catch (e) { fail(e, "Couldn't reload from Google Drive"); }
  finally { set({ busy: null }); }
}

// ── saving ───────────────────────────────────────────────────────────────────

/**
 * The open workbook as .meebi bytes for Drive. An encrypted one is encrypted here, before it leaves
 * the device, with the password it was opened or saved with in this tab (asked once otherwise), so
 * Google stores only bytes it can't read.
 */
async function workbookBytes(encrypted?: boolean, ask?: { title: string; message: string }): Promise<Blob | null> {
  const { workbookToBlob } = await import('../io/persist');
  const wb = app().wb;
  let password: string | undefined;
  if (encrypted) {
    password = filePassword(wb.id);
    if (!password) {
      const { askPassword } = await import('../ui/ask');
      const p = await askPassword(ask?.title ?? 'Save to Google Drive with a password', ask?.message ?? 'This workbook was password-protected. Enter a password to keep the Drive copy encrypted. MeeBI remembers it until this tab closes or the device locks, so live sync does not ask again.', { confirm: true, okLabel: 'Save' });
      if (p === null) return null;
      password = p;
      rememberFilePassword(wb.id, p);
    }
  }
  return workbookToBlob(wb, password, { session: true });
}

/**
 * Save the open workbook back to its Drive file. A change someone else made first stops the save
 * and asks what to do (`force` = keep mine and overwrite). `quiet`: a live-sync save, no success toast.
 */
export async function saveToDrive(opts: { force?: boolean; quiet?: boolean } = {}): Promise<boolean> {
  const l = get().link;
  if (!l || app().wb.id !== l.wbId) return saveAsNewOnDrive();
  if (!l.canEdit) { set({ error: VIEW_ONLY }); if (!opts.quiet) app().toast(VIEW_ONLY, 'error', undefined, 9000); return false; }
  if (!(await ensureConnected())) return false;
  if (get().busy) return false;
  set({ busy: 'saving', error: undefined });
  let again = false;
  try {
    const wbAtSave = app().wb;
    const baseWb = syncedWb;
    const bytes = await workbookBytes(l.encrypted);
    if (!bytes) return false;
    const meta = await saveBack(api, l, bytes, { force: opts.force });
    const link = linkFromMeta(meta, l.wbId, l.encrypted);
    syncedWb = wbAtSave;
    set({ link, conflict: undefined, lastSyncAt: Date.now() });
    rememberLink(link);
    upsertFile(meta);
    // "Keep mine": say exactly how the replaced version was kept
    if (meta.replaced) {
      const r = meta.replaced;
      if (r.copy) upsertFile(r.copy);
      set({ kept: { file: link.name, who: r.who, cells: [], revisionId: r.revisionId, pinned: r.pinned, ...(r.copy ? { copyName: r.copy.name, copyLink: r.copy.webViewLink } : {}) } });
    }
    // the check after the upload could not be completed: the save stays "being checked" (here and
    // after a reload) until it is, and the person is not told it is saved
    if (meta.pending) addPending(meta.pending);
    // someone else's save landed between the check and this upload: bring it back in
    if (meta.overlap) {
      const r = await recoverOverlap(link, baseWb, wbAtSave, meta.overlap);
      again = r === 'merged' || r === 'unkept';
      // their version could not be read or kept: the save is not done until it is
      if ((r === 'failed' || r === 'unkept') && !meta.pending) addPending({ fileId: link.fileId, ...(l.headRevisionId ? { baseRev: l.headRevisionId } : {}), ourRev: meta.headRevisionId ?? '', reason: "the other person's version couldn't be downloaded yet", at: Date.now(), overlap: meta.overlap });
      return true;
    }
    if (!meta.verified) {
      if (!opts.quiet) app().toast(`Uploaded "${meta.name}" to Google Drive. MeeBI is still checking that nobody else saved at the same moment, and will tell you if they did.`, 'info', undefined, 9000);
      return true;
    }
    if (!opts.quiet) app().toast(`Saved to Google Drive as "${meta.name}".`, 'success');
    return true;
  } catch (e) {
    if (e instanceof DriveConflictError) {
      // live sync: someone saved first, so their changes are merged in and this copy saves again
      if (opts.quiet) { set({ busy: null }); if (await pullQuietly(e.latest).catch(() => false)) return true; }
      set({ conflict: { latest: e.latest }, error: e.message });
      return false;
    }
    if (e instanceof DriveApiError && e.reason === 'viewOnly') { set({ link: { ...l, canEdit: false } }); }
    if (opts.quiet && e instanceof DriveApiError && (e.kind === 'offline' || e.kind === 'server' || e.kind === 'rate_limited')) { set({ reconnecting: true }); scheduleSave(RETRY_MS); return false; }
    fail(e, "Couldn't save to Google Drive");
    return false;
  } finally {
    set({ busy: null });
    // the merged workbook (theirs plus mine) goes up straight away, whether or not live sync is on
    if (again) setTimeout(() => { void saveToDrive({ quiet: true }); }, 0);
  }
}

const whoChanged = (m: DriveFileMeta) => (m.lastModifiedBy?.me ? 'you, in another window or device' : m.lastModifiedBy?.name || m.lastModifiedBy?.email || 'someone else');

/**
 * Keep the other person's version: pinned in the Drive file's version history and saved as its own
 * Drive file next to it, so it can be opened and compared. Best effort on each step; the person is
 * told which cells were affected and where the copy is.
 */
async function keepTheirs(l: DriveLink, blob: Blob, revisionId: string | undefined, who: string, conflicts: MergeConflict[]): Promise<boolean> {
  const pinned = revisionId ? await api.keepRevision(l.fileId, revisionId).then(() => true, () => false) : false;
  const copyName = theirCopyName(l.name, who);
  const copy = await api.create(copyName, blob).catch(() => null);
  const cells = [...new Set(conflicts.map(c => `${c.sheet}!${c.cell}`))];
  const list = cells.length ? ` (${cells.slice(0, 5).join(', ')}${cells.length > 5 ? ` and ${cells.length - 5} more` : ''})` : '';
  if (!copy && !pinned) {
    // nothing was kept: never say it was. The caller keeps recovery pending (or stops the save).
    app().toast(`You and ${who} changed the same cells${list}. MeeBI couldn't keep their version yet (pinning it on Google Drive and saving it as a copy both failed), so it is not safe to call this saved. MeeBI will keep trying.`, 'error', undefined, 20_000);
    return false;
  }
  const kept: KeptVersion = { file: l.name, who, cells, revisionId, pinned, ...(copy ? { copyName: copy.name, copyLink: copy.webViewLink } : {}) };
  set({ kept });
  if (copy) upsertFile(copy);
  const where = copy
    ? `Their version is saved in your Drive as "${copy.name}"${pinned ? ' and pinned in the file\'s version history' : ''}`
    : 'Their version is pinned in the file\'s version history on Drive (File > Version history in Drive)';
  app().toast(`You and ${who} changed the same cells${list}. Your values are in the workbook. ${where}.`, 'info', copy?.webViewLink ? { label: 'Open their version', run: () => { openExternal(copy.webViewLink); } } : undefined, 20_000);
  return true;
}

/**
 * Someone saved at the same moment as this copy (see SaveOverlap in cloud/google/sync.ts): Drive
 * now holds this copy's version, and theirs is a pinned older version. Their changes are merged
 * into the open workbook and saved again (true: a save is due); cells both changed keep this
 * copy's value, and their version is kept as a copy. When their version can't be read here (an
 * encrypted file without its password), it is kept as a copy as it is.
 */
async function recoverOverlap(l: DriveLink, baseWb: Workbook | null, wbAtSave: Workbook, o: SaveOverlap): Promise<'merged' | 'unkept' | 'kept' | 'failed'> {
  let blob: Blob;
  try { blob = await api.downloadRevision(l.fileId, o.revisionId); }
  catch {
    // not recovered yet: the save stays "being checked" and the download is tried again later
    app().toast(`${o.who} saved "${l.name}" at the same moment. MeeBI couldn't fetch their version yet and will keep trying; until then it stays in the file's version history on Google Drive.`, 'info', undefined, 20_000);
    return 'failed';
  }
  const password = l.encrypted ? filePassword(l.wbId) : undefined;
  let theirs: Workbook | null = null;
  if (baseWb && (!l.encrypted || password)) {
    try { const { workbookFromFile } = await import('../io/persist'); theirs = (await workbookFromFile(blob, password)).wb; } catch { theirs = null; }
  }
  if (!theirs || !baseWb || app().wb.id !== l.wbId) return (await keepTheirs(l, blob, o.revisionId, o.who, [])) ? 'kept' : 'failed';
  const conflicts: MergeConflict[] = [];
  const merged = mergeWorkbooks(baseWb, wbAtSave, theirs, conflicts);
  // edits typed while the upload ran go on top
  const cur = app().wb;
  const next = cur === wbAtSave ? merged : mergeWorkbooks(wbAtSave, cur, merged);
  applyingRemote = true;
  try { app().applyRemote({ ...next, id: l.wbId }); } finally { applyingRemote = false; }
  syncedWb = wbAtSave;
  // their version could not be kept: recovery stays pending (here and after a reload) until it is
  if (conflicts.length) { if (!(await keepTheirs(l, blob, o.revisionId, o.who, conflicts))) return 'unkept'; }
  else app().toast(`${o.who} saved "${l.name}" at the same moment. Their changes were merged in and are being saved with yours.`, 'info', undefined, 9000);
  return 'merged';
}

export function dismissKept() { set({ kept: undefined }); }

/**
 * Link the open workbook to a Drive file whose current contents it already holds (the simulated
 * two-person tests use this in place of the Drive file chooser).
 */
export function adoptDriveFile(meta: DriveFileMeta): void {
  const link = linkFromMeta(meta, app().wb.id);
  syncedWb = app().wb;
  set({ status: 'connected', link, conflict: undefined, lastSyncAt: Date.now(), verifying: readPending() });
  if (saveUnverified(meta.id)) void verifyPendingSaves();
}

/**
 * Save the open workbook as a new .meebi file in the person's Drive, and link to it. `encrypt`:
 * end-to-end encrypted with a password (AES-256-GCM before upload); people it is shared with need the password.
 */
export async function saveAsNewOnDrive(name?: string, opts: { encrypt?: boolean } = {}): Promise<boolean> {
  if (!(await ensureConnected())) return false;
  if (get().busy) return false;
  set({ busy: 'saving', error: undefined });
  try {
    const wbAtSave = app().wb;
    const encrypted = opts.encrypt || (get().link?.wbId === wbAtSave.id ? get().link?.encrypted : undefined) || !!filePassword(wbAtSave.id) || undefined;
    const bytes = await workbookBytes(encrypted, opts.encrypt && !filePassword(wbAtSave.id) ? {
      title: 'Save to Google Drive encrypted',
      message: 'The workbook is encrypted on this device (AES-256-GCM) before it is uploaded, so Google and anyone without the password see only scrambled bytes. People you share it with need this password. A lost password cannot be recovered.',
    } : undefined);
    if (!bytes) return false;
    const meta = await api.create(name ?? driveFileName(wbAtSave.name), bytes);
    const link = linkFromMeta(meta, wbAtSave.id, encrypted);
    syncedWb = wbAtSave;
    set({ link, conflict: undefined, lastSyncAt: Date.now(), permissions: undefined });
    rememberLink(link);
    upsertFile(meta);
    app().toast(`Saved a new file "${meta.name}" in your Google Drive.`, 'success');
    return true;
  } catch (e) { fail(e, "Couldn't create the file on Google Drive"); return false; }
  finally { set({ busy: null }); }
}

/** After a clash: how the person wants to go on. */
export async function resolveConflict(choice: 'reload' | 'copy' | 'overwrite' | 'later'): Promise<void> {
  const c = get().conflict;
  if (!c) return;
  if (choice === 'later') { set({ conflict: undefined, liveSync: false }); app().toast('Live sync is paused for this workbook until you save to Drive again.', 'info'); return; }
  if (choice === 'reload') { set({ conflict: undefined }); await reloadFromDrive(); return; }
  if (choice === 'overwrite') { await saveToDrive({ force: true }); return; }
  const l = get().link;
  set({ conflict: undefined });
  await saveAsNewOnDrive(conflictCopyName(l?.name ?? app().wb.name));
}

export function setLiveSync(on: boolean) { set({ liveSync: on }); }

// ── watching the Drive copy (live sync and presence) ─────────────────────────

/** How often the Drive file is checked for others' changes (and who else is here). */
export const POLL_MS = 1_000;
/** Edits are saved this long after typing stops... */
const IDLE_SAVE_MS = 1_200;
/** ...and at least this often while someone keeps typing. */
const MAX_SAVE_WAIT_MS = 4_000;
/** After a dropped connection, the next try. */
const RETRY_MS = 3_000;
/** Presence notes are refreshed at least this often, and at most once a second when the selection moves. */
const PRESENCE_BEAT_MS = 15_000;
let pollTimer: ReturnType<typeof setTimeout> | undefined;
let saveTimer: ReturnType<typeof setTimeout> | undefined;
let firstUnsavedAt = 0;
let unsubscribe: (() => void) | undefined;
let lastPresenceAt = 0;
let lastPresenceSent = '';
let presenceTimer: ReturnType<typeof setTimeout> | undefined;
let accessMisses = 0;

function scheduleSave(delay = IDLE_SAVE_MS) {
  clearTimeout(saveTimer);
  const now = Date.now();
  if (!firstUnsavedAt) firstUnsavedAt = now;
  const wait = Math.max(0, Math.min(delay, firstUnsavedAt + MAX_SAVE_WAIT_MS - now));
  saveTimer = setTimeout(() => {
    if (!hasUnsyncedEdits() || get().conflict || get().status !== 'connected' || !get().liveSync) { firstUnsavedAt = 0; return; }
    if (get().busy) { scheduleSave(500); return; }
    firstUnsavedAt = 0;
    void saveToDrive({ quiet: true });
  }, wait);
}

function poll() {
  clearTimeout(pollTimer);
  pollTimer = setTimeout(async () => {
    try { await checkRemote(); } finally { if (pollTimer) poll(); }
  }, get().reconnecting ? RETRY_MS : POLL_MS);
}

/** The selection here, for the presence note (the sheet by its place in the tab list). */
function mySelection(): PresenceSelection | undefined {
  const s = app();
  const sheet = s.wb.sheets.findIndex(x => x.id === s.activeSheetId);
  const sel = s.selections[s.activeSheetId];
  if (sheet < 0) return undefined;
  const r = normRange({ r1: sel?.anchor.r ?? 0, c1: sel?.anchor.c ?? 0, r2: sel?.focus.r ?? 0, c2: sel?.focus.c ?? 0 });
  return { sheet, ...r };
}

/** Tell the others where this person is (throttled to once a second, and refreshed every few seconds). */
function sendPresence(force = false) {
  const l = get().link, email = get().account?.email;
  if (!l || !email || get().status !== 'connected' || !l.canEdit || app().wb.id !== l.wbId) return;
  const sel = mySelection();
  const where = JSON.stringify(sel ?? null);
  const now = Date.now();
  if (!force && where === lastPresenceSent && now - lastPresenceAt < PRESENCE_BEAT_MS) return;
  if (now - lastPresenceAt < 1000) { clearTimeout(presenceTimer); presenceTimer = setTimeout(() => sendPresence(force), 1000 - (now - lastPresenceAt)); return; }
  lastPresenceAt = now; lastPresenceSent = where;
  void api.setAppProperties(l.fileId, { [presenceKey(email)]: presenceValue(get().account?.name || email, now, sel) }).catch(() => undefined);
}

function startWatching() {
  if (pollTimer) return;
  poll();
  if (typeof window !== 'undefined') {
    window.addEventListener('online', onOnline);
    document.addEventListener('visibilitychange', onOnline);
  }
  // edits are saved to Drive a moment after typing stops, while live sync is on; a moved selection
  // tells the others where this person is
  unsubscribe = useStore.subscribe((s, prev) => {
    const l = get().link;
    if (l && s.wb.id !== l.wbId && prev.wb.id === l.wbId) { void leavePresence(l.fileId).catch(() => undefined); set({ link: undefined, conflict: undefined, others: [], permissions: undefined }); syncedWb = null; }
    if (!l || s.wb.id !== l.wbId) return;
    if (s.selections !== prev.selections || s.activeSheetId !== prev.activeSheetId) sendPresence();
    if (s.wb === prev.wb || s.wb === syncedWb || applyingRemote) return;
    markDirty(l);
    if (!get().liveSync || !l.canEdit) return;
    scheduleSave();
  });
}

function onOnline() {
  if (typeof document !== 'undefined' && document.visibilityState === 'hidden') return;
  if (get().link) void checkRemote();
}

function stopWatching() {
  clearTimeout(pollTimer); pollTimer = undefined;
  clearTimeout(saveTimer); clearTimeout(presenceTimer);
  if (typeof window !== 'undefined') { window.removeEventListener('online', onOnline); document.removeEventListener('visibilitychange', onOnline); }
  unsubscribe?.(); unsubscribe = undefined;
}

const sameOthers = (a: Collaborator[], b: Collaborator[]) => a.length === b.length && a.every((x, i) => x.key === b[i].key && x.color === b[i].color && x.name === b[i].name && JSON.stringify(x.sel) === JSON.stringify(b[i].sel));

/**
 * The owner removed this person's access (Drive now answers "not found" or "forbidden" for the
 * file). Asked twice in a row, so one hiccup never closes anyone's work. The workbook is closed,
 * this device's copy of the shared file is removed, and the message says what happened.
 */
async function lostAccess(e: unknown): Promise<boolean> {
  const l = get().link;
  const gone = e instanceof DriveApiError && (e.kind === 'not_found' || (e.kind === 'forbidden' && e.reason !== 'accessNotConfigured' && e.reason !== 'viewOnly'));
  if (!l || !gone) { accessMisses = 0; return false; }
  if (++accessMisses < 2) return false;
  accessMisses = 0;
  const name = l.name.replace(/\.meebi$/i, '');
  rememberLink(undefined, l.wbId);
  syncedWb = null;
  set({ link: undefined, conflict: undefined, others: [], permissions: undefined, revoked: name, busy: null });
  const s = app();
  if (s.wb.id === l.wbId) {
    if (!l.ownedByMe) {
      // a shared file this person no longer may see: its copy on this device goes too
      const { forgetLocal } = await import('../io/persist');
      s.closeWorkbook();
      await forgetLocal(l.wbId).catch(() => undefined);
    } else s.closeWorkbook();
  }
  return true;
}

export function dismissRevoked() { set({ revoked: undefined }); }

/** Look at the Drive copy: pick up others' saves, spot clashes, and refresh who else is here. */
export async function checkRemote(): Promise<void> {
  const l = get().link;
  if (!l || get().status !== 'connected' || get().busy || get().conflict) return;
  if (typeof document !== 'undefined' && document.visibilityState === 'hidden') return;
  if (app().wb.id !== l.wbId) return;
  try {
    const meta = await api.meta(l.fileId);
    accessMisses = 0;
    if (get().reconnecting) set({ reconnecting: false });
    const me = get().account?.email ? presenceKey(get().account!.email!) : undefined;
    const others = activePeople(meta.appProperties, me);
    const cur = get().link!;
    if (!sameOthers(others, get().others)) set({ others });
    if (cur.canEdit !== meta.canEdit || cur.canShare !== meta.canShare) {
      set({ link: { ...cur, canEdit: meta.canEdit, canShare: meta.canShare } });
      if (cur.canEdit && !meta.canEdit) {
        clearTimeout(saveTimer);
        app().toast(`You now have view-only access to "${meta.name}". Nothing more is saved to Drive.${hasUnsyncedEdits() ? ' Your changes that were not on Drive yet are kept on this device: use Google Drive > Save as a new file to keep them.' : ''}`, 'error', undefined, 15_000);
      }
    }
    sendPresence();
    if (!remoteChanged(l, meta)) return;
    if (!get().liveSync) { set({ conflict: hasUnsyncedEdits() ? { latest: meta } : undefined }); if (!hasUnsyncedEdits()) app().toast(`"${meta.name}" was changed on Google Drive. Reload it to see the changes.`, 'info', { label: 'Reload', run: () => void reloadFromDrive() }, 12_000); return; }
    set({ busy: 'checking' });
    let quiet = false;
    try { quiet = await pullQuietly(meta); } finally { set({ busy: null }); }
    if (!quiet) {
      // a password-protected file can't be merged in the background: ask, as before
      if (hasUnsyncedEdits()) set({ conflict: { latest: meta } });
      else { set({ busy: 'checking' }); try { await readInto(meta); } finally { set({ busy: null }); } }
    }
  } catch (e) {
    if ((e instanceof GoogleAuthError && e.kind === 'expired') || (e instanceof DriveApiError && e.kind === 'auth')) { onExpired(); return; }
    if (await lostAccess(e)) return;
    // a dropped connection: keep trying by itself, every few seconds, until Drive answers again
    set({ reconnecting: true });
  }
}

async function leavePresence(fileId: string) {
  const email = get().account?.email;
  if (!email || !googleAuth.hasToken()) return;
  await api.setAppProperties(fileId, { [presenceKey(email)]: null });
}

// ── staying signed in ────────────────────────────────────────────────────────

let renewArmed = false;
/**
 * The hour-long Google token ran out. Google only renews it from a click or key press (its window
 * may flash and close by itself), so the very next click anywhere in MeeBI renews it quietly, for
 * the account that was signed in. Nothing to press, no "Reconnect" button.
 */
function onExpired() {
  googleAuth.drop();
  set({ status: 'expired', reconnecting: true, error: undefined });
  if (googleAuth.canRenewQuietly()) { void renewQuietly(); return; }
  armRenew();
}

let renewing: Promise<boolean> | null = null;
/**
 * Desktop app: a new token from the sign-in kept in Windows Credential Manager, with no window and
 * no click. Offline, it tries again in a little while; with no kept sign-in, it shows signed out.
 */
function renewQuietly(): Promise<boolean> {
  if (renewing) return renewing;
  renewing = (async () => {
    try {
      if (!(await googleAuth.renew())) {
        // website, and MeeBuilds has no Drive consent for this person (not signed in to MeeBuilds, or Drive not
        // allowed yet): someone signed in to Google before renews with their next click, as before
        const saved = isDesktop() ? null : get().account ?? googleAuth.savedAccount();
        if (saved) { set({ status: 'expired', account: saved, reconnecting: true }); armRenew(); retryRenewLater(); return false; }
        set({ status: 'off', reconnecting: false, account: undefined }); return false;
      }
      signedIn(get().account ?? googleAuth.savedAccount() ?? undefined);
      if (!get().account) void api.userInfo().then(a => { if (a) { googleAuth.rememberAccount(a); set({ account: a }); } }).catch(() => undefined);
      void relinkOpenWorkbook();
      return true;
    } catch {
      set({ status: 'expired', reconnecting: true });
      setTimeout(() => { void renewQuietly(); }, 15_000);
      return false;
    } finally { renewing = null; }
  })();
  return renewing;
}

/** While Drive is signed out of the website but should be on, ask MeeBuilds again every half minute and as soon as the network or tab is back (never gives up). */
let retryArmed = false;
function retryRenewLater() {
  if (retryArmed || typeof window === 'undefined' || isDesktop()) return;
  retryArmed = true;
  const again = () => { if (get().status !== 'expired') return; void renewQuietly(); };
  const timer = setInterval(() => { if (get().status === 'connected') { clearInterval(timer); retryArmed = false; window.removeEventListener('online', again); } else again(); }, 30_000);
  window.addEventListener('online', again);
}

function armRenew() {
  if (renewArmed || typeof window === 'undefined') return;
  renewArmed = true;
  const go = () => {
    window.removeEventListener('pointerdown', go, true);
    window.removeEventListener('keydown', go, true);
    renewArmed = false;
    if (get().status === 'connected' && googleAuth.hasToken()) return;
    void connectDrive();
  };
  window.addEventListener('pointerdown', go, true);
  window.addEventListener('keydown', go, true);
}

let renewTimer: ReturnType<typeof setTimeout> | undefined;
/** A few minutes before the token runs out, the next click renews it, so live sync never stops. */
function renewBeforeExpiry() {
  clearTimeout(renewTimer);
  const left = googleAuth.expiresAt() - Date.now() - 5 * 60_000;
  renewTimer = setTimeout(() => { if (googleAuth.canRenewQuietly()) void renewQuietly(); else armRenew(); }, Math.max(0, left));
}

/**
 * On start-up: a sign-in from an earlier visit picks up where it was (connected, the workbook linked
 * again) without asking. When its token has run out, the first click renews it.
 */
export function resumeDriveSession(): void {
  if (!driveAvailable()) return;
  const saved = googleAuth.savedAccount();
  if (googleAuth.hasToken()) {
    signedIn(saved ?? undefined);
    void api.userInfo().then(a => { if (a) { googleAuth.rememberAccount(a); set({ account: a }); } }).catch(e => { if (e instanceof DriveApiError && e.kind === 'auth') onExpired(); });
    // the workbook may open a moment later (it is read from this device first)
    void relinkOpenWorkbook();
    const un = useStore.subscribe((s, prev) => { if (s.started && (!prev.started || s.wb.id !== prev.wb.id)) void relinkOpenWorkbook(); });
    setTimeout(un, 60_000);
  } else if (googleAuth.canRenewQuietly()) {
    // desktop app: signed in on an earlier run, so renew straight away (no click needed)
    if (saved) set({ status: 'expired', account: saved, reconnecting: true });
    void renewQuietly().then(ok => { if (ok) { const un = useStore.subscribe((s, prev) => { if (s.started && (!prev.started || s.wb.id !== prev.wb.id)) void relinkOpenWorkbook(); }); setTimeout(un, 60_000); } });
  } else if (saved) {
    set({ status: 'expired', account: saved, reconnecting: true });
    armRenew();
  }
}

// On the website, Drive comes from the MeeBuilds account: Drive is allowed once right after signing in to MeeBuilds,
// and from then on MeeBuilds hands out fresh tokens, so Drive connects and renews on its own with nothing to press.
if (typeof window !== 'undefined' && !isDesktop()) {
  googleAuth.setQuietSource(() => meeGroupDriveToken({ idToken: () => account.idToken() }));
  // back from Google's one Drive consent: tidy the address (?drive=connected and the like)
  try { const u = new URL(location.href); if (u.searchParams.has('drive')) { u.searchParams.delete('drive'); history.replaceState(history.state, '', u.toString()); } } catch { /* not a normal page */ }
  account.useAccount.subscribe((s, prev) => {
    if (s.status !== 'signedIn' || prev.status === 'signedIn' || !driveAvailable()) return;
    void linkMeeGroupDrive({ idToken: () => account.idToken() }).then(leaving => {
      if (!leaving && !(get().status === 'connected' && googleAuth.hasToken())) void renewQuietly();
    });
  });
}

/** Called by src/desktop.ts once the desktop app's Google sign-in is there. */
export function desktopGoogleReady(): void {
  set({ nativeReady: true });
  if (get().status === 'off') resumeDriveSession();
}

/** After a reload: the open workbook was linked to a Drive file, so link it again and compare. */
async function relinkOpenWorkbook(): Promise<void> {
  const s = app();
  if (!s.started || get().link?.wbId === s.wb.id) return;
  const saved = rememberedLink(s.wb.id);
  if (!saved) return;
  try {
    const meta = await api.meta(saved.fileId);
    if (app().wb.id !== s.wb.id) return;
    // with no edits since the last sync, this copy is what was last on Drive
    syncedWb = saved.dirty ? null : app().wb;
    set({ link: { ...linkFromMeta(meta, s.wb.id), headRevisionId: saved.headRevisionId, md5Checksum: saved.md5Checksum, version: saved.version }, reconnecting: false, revoked: undefined });
    // a save made before the reload whose check was not finished is checked now
    if (saveUnverified(meta.id)) void verifyPendingSaves();
    if (remoteChanged(saved, meta)) {
      if (saved.dirty) set({ conflict: { latest: meta } });
      else { set({ busy: 'checking' }); try { if (!(await pullQuietly(meta))) set({ conflict: { latest: meta } }); } finally { set({ busy: null }); } }
    } else if (saved.dirty) scheduleSave();
  } catch (e) {
    const gone = e instanceof DriveApiError && (e.kind === 'not_found' || (e.kind === 'forbidden' && e.reason !== 'accessNotConfigured'));
    if (gone) {
      // access was taken away while this person was away
      rememberLink(undefined, s.wb.id);
      set({ revoked: saved.name.replace(/\.meebi$/i, '') });
      if (app().wb.id === s.wb.id) {
        app().closeWorkbook();
        if (!saved.ownedByMe) { const { forgetLocal } = await import('../io/persist'); await forgetLocal(s.wb.id).catch(() => undefined); }
      }
      return;
    }
    if ((e instanceof GoogleAuthError && e.kind === 'expired') || (e instanceof DriveApiError && e.kind === 'auth')) { onExpired(); return; }
    // offline or Drive did not answer: try again in a moment
    set({ reconnecting: true });
    setTimeout(() => { void relinkOpenWorkbook(); }, RETRY_MS);
  }
}

/** Reconnect a workbook that was linked before the page reloaded. */
export const relinkAvailable = (wbId: string) => !!rememberedLink(wbId);

// ── collab and work: sharing ─────────────────────────────────────────────────

export async function loadPermissions(): Promise<void> {
  const l = get().link;
  if (!l || !(await ensureConnected())) return;
  try { set({ permissions: await api.listPermissions(l.fileId) }); }
  catch (e) { fail(e, "Couldn't load who has access"); }
}

export async function shareWith(email: string, role: 'reader' | 'writer', message?: string): Promise<boolean> {
  const l = get().link;
  if (!l || !(await ensureConnected())) return false;
  set({ busy: 'sharing', error: undefined });
  try {
    await api.share(l.fileId, email.trim(), role, message);
    app().toast(`Shared with ${email.trim()} (${role === 'writer' ? 'view and edit' : 'view only'}). Google emails them a link.`, 'success');
    await loadPermissions();
    return true;
  } catch (e) { fail(e, `Couldn't share with ${email.trim()}`); return false; }
  finally { set({ busy: null }); }
}

export async function changeRole(permissionId: string, role: 'reader' | 'writer'): Promise<void> {
  const l = get().link;
  if (!l || !(await ensureConnected())) return;
  set({ busy: 'sharing' });
  try { await api.setRole(l.fileId, permissionId, role); await loadPermissions(); }
  catch (e) { fail(e, "Couldn't change access"); }
  finally { set({ busy: null }); }
}

export async function removeAccess(permissionId: string): Promise<void> {
  const l = get().link;
  if (!l || !(await ensureConnected())) return;
  set({ busy: 'sharing' });
  try { await api.unshare(l.fileId, permissionId); await loadPermissions(); }
  catch (e) { fail(e, "Couldn't remove access"); }
  finally { set({ busy: null }); }
}

/** A link a collaborator opens in MeeBI: it asks them to sign in and pick the shared file. */
export function inviteLink(fileId: string, origin = typeof location !== 'undefined' && !isDesktop() ? location.origin : 'https://meebi.meeket.in'): string {
  return `${origin}/?drive=${encodeURIComponent(fileId)}`;
}

/** On start-up: a ?drive=<id> invite in the address is remembered and taken out of the address bar. */
export function readInviteFromUrl(): void {
  if (typeof location === 'undefined' || !driveAvailable()) return;
  const url = new URL(location.href);
  const id = url.searchParams.get('drive');
  if (!id || !/^[\w-]{10,200}$/.test(id)) return;
  set({ invite: id });
  url.searchParams.delete('drive');
  history.replaceState(null, '', url.pathname + url.search + url.hash);
}

export function dismissInvite() { set({ invite: undefined }); }

export function openCollab(open = true) { set({ collabOpen: open }); if (open && get().link && get().status === 'connected') void loadPermissions(); }
