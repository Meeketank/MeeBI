// Google Drive and "Collab and work" state. Everything Google lives in memory: the access token is
// held by cloud/google/auth.ts and never stored. The only thing kept in this browser is which
// Drive file each workbook was linked to (a file id and name, no token), so a reload can offer to
// reconnect.

import { create } from 'zustand';
import { useStore } from './store';
import { googleAuth, GoogleAuthError } from '../cloud/google/auth';
import { createDriveApi, DriveApiError, type DriveFileMeta, type DrivePermission } from '../cloud/google/driveApi';
import { pickWorkbook, PickerError } from '../cloud/google/picker';
import { saveBack, linkFromMeta, remoteChanged, DriveConflictError, driveFileName, conflictCopyName, presenceKey, presenceValue, activePeople, PRESENCE_FRESH_MS, VIEW_ONLY, type DriveLink } from '../cloud/google/sync';
import { driveAvailable } from '../cloud/google/config';
import type { Workbook } from '../engine/types';

export type DriveStatus = 'off' | 'connecting' | 'connected' | 'expired' | 'error';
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
  others: { name: string; at: number }[];
  permissions?: DrivePermission[];
  /** a file id from an invite link (?drive=...) waiting to be opened */
  invite?: string;
  /** the Collab and work dialog is open */
  collabOpen: boolean;
}

export const useDrive = create<DriveState>(() => ({ status: 'off', busy: null, liveSync: true, others: [], collabOpen: false }));

const api = createDriveApi(() => googleAuth.token());
const set = (p: Partial<DriveState>) => useDrive.setState(p);
const get = () => useDrive.getState();
const app = () => useStore.getState();

/** The workbook as it was when it last matched the Drive file; any other object means unsaved edits. */
let syncedWb: Workbook | null = null;
export const hasUnsyncedEdits = () => { const l = get().link; return !!l && app().wb.id === l.wbId && app().wb !== syncedWb; };

// ── remembered links (file id and name only) ─────────────────────────────────

const LINKS_KEY = 'meebi.driveLinks';
type SavedLink = Pick<DriveLink, 'fileId' | 'name' | 'headRevisionId' | 'md5Checksum' | 'version'>;
function readLinks(): Record<string, SavedLink> { try { return JSON.parse(localStorage.getItem(LINKS_KEY) ?? '{}') as Record<string, SavedLink>; } catch { return {}; } }
function rememberLink(l: DriveLink | undefined, wbId?: string) {
  try {
    const all = readLinks();
    if (l) all[l.wbId] = { fileId: l.fileId, name: l.name, headRevisionId: l.headRevisionId, md5Checksum: l.md5Checksum, version: l.version };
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
    await googleAuth.connect({ prompt: reconnect ? '' : 'select_account', loginHint: get().account?.email });
    const account = await api.userInfo().catch(() => undefined);
    set({ status: 'connected', account: account ?? get().account, error: undefined });
    startWatching();
    // a workbook linked before the page was reloaded picks its link back up
    void relinkOpenWorkbook();
    return true;
  } catch (e) {
    const cancelled = e instanceof GoogleAuthError && (e.kind === 'popup_closed' || e.kind === 'access_denied');
    set({ status: cancelled && reconnect ? 'expired' : cancelled ? 'off' : 'error', error: e instanceof Error ? e.message : String(e) });
    return false;
  }
}

/** Disconnect: revokes MeeBI's Google access and forgets the token. Workbooks stay on this device. */
export async function disconnectDrive(): Promise<void> {
  stopWatching();
  const l = get().link;
  if (l) await leavePresence(l.fileId).catch(() => { /* best effort */ });
  await googleAuth.revoke();
  syncedWb = null;
  set({ status: 'off', account: undefined, error: undefined, link: undefined, conflict: undefined, others: [], permissions: undefined, busy: null });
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
  const opened = await openWorkbookFile(new File([blob], meta.name, { type: blob.type }));
  if (!opened) return false;
  const link = linkFromMeta(meta, opened.wb.id, opened.encrypted);
  syncedWb = opened.wb;
  set({ link, conflict: undefined, lastSyncAt: Date.now(), permissions: undefined });
  rememberLink(link);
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
      app().toast(`Opened "${meta.name}" from Google Drive${meta.canEdit ? '' : ' (view only)'}.`, 'success');
    }
  } catch (e) {
    if (e instanceof PickerError) { set({ error: e.message }); app().toast(e.message, 'error', undefined, 9000); }
    else fail(e, "Couldn't open from Google Drive");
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

async function workbookBytes(encrypted?: boolean): Promise<Blob | null> {
  const { workbookToBlob } = await import('../io/persist');
  let password: string | undefined;
  if (encrypted) {
    const { askPassword } = await import('../ui/ask');
    const p = await askPassword('Save to Google Drive with a password', 'This workbook was password-protected. Enter a password to keep the Drive copy encrypted.', { confirm: true, okLabel: 'Save' });
    if (p === null) return null;
    password = p;
  }
  return workbookToBlob(app().wb, password);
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
  try {
    const wbAtSave = app().wb;
    const bytes = await workbookBytes(l.encrypted);
    if (!bytes) return false;
    const meta = await saveBack(api, l, bytes, { force: opts.force });
    const link = linkFromMeta(meta, l.wbId, l.encrypted);
    syncedWb = wbAtSave;
    set({ link, conflict: undefined, lastSyncAt: Date.now() });
    rememberLink(link);
    if (!opts.quiet) app().toast(`Saved to Google Drive as "${meta.name}".`, 'success');
    return true;
  } catch (e) {
    if (e instanceof DriveConflictError) { set({ conflict: { latest: e.latest }, error: e.message }); return false; }
    if (e instanceof DriveApiError && e.reason === 'viewOnly') { set({ link: { ...l, canEdit: false } }); }
    fail(e, "Couldn't save to Google Drive");
    return false;
  } finally { set({ busy: null }); }
}

/** Save the open workbook as a new .meebi file in the person's Drive, and link to it. */
export async function saveAsNewOnDrive(name?: string): Promise<boolean> {
  if (!(await ensureConnected())) return false;
  if (get().busy) return false;
  set({ busy: 'saving', error: undefined });
  try {
    const wbAtSave = app().wb;
    const encrypted = get().link?.wbId === wbAtSave.id ? get().link?.encrypted : undefined;
    const bytes = await workbookBytes(encrypted);
    if (!bytes) return false;
    const meta = await api.create(name ?? driveFileName(wbAtSave.name), bytes);
    const link = linkFromMeta(meta, wbAtSave.id, encrypted);
    syncedWb = wbAtSave;
    set({ link, conflict: undefined, lastSyncAt: Date.now(), permissions: undefined });
    rememberLink(link);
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

const POLL_MS = 15_000;
const IDLE_SAVE_MS = 8_000;
let pollTimer: ReturnType<typeof setInterval> | undefined;
let saveTimer: ReturnType<typeof setTimeout> | undefined;
let unsubscribe: (() => void) | undefined;
let lastPresenceAt = 0;

function startWatching() {
  if (pollTimer) return;
  pollTimer = setInterval(() => { void checkRemote(); }, POLL_MS);
  // edits are saved to Drive after a short pause in typing, while live sync is on
  unsubscribe = useStore.subscribe((s, prev) => {
    const l = get().link;
    if (l && s.wb.id !== l.wbId && prev.wb.id === l.wbId) { void leavePresence(l.fileId).catch(() => undefined); set({ link: undefined, conflict: undefined, others: [], permissions: undefined }); syncedWb = null; }
    if (s.wb === prev.wb || !get().liveSync || !l || s.wb.id !== l.wbId || !l.canEdit) return;
    clearTimeout(saveTimer);
    saveTimer = setTimeout(() => { if (hasUnsyncedEdits() && !get().conflict && get().status === 'connected' && get().liveSync) void saveToDrive({ quiet: true }); }, IDLE_SAVE_MS);
  });
}

function stopWatching() {
  clearInterval(pollTimer); pollTimer = undefined;
  clearTimeout(saveTimer);
  unsubscribe?.(); unsubscribe = undefined;
}

/** Look at the Drive copy: pick up others' saves, spot clashes, and refresh who else is here. */
export async function checkRemote(): Promise<void> {
  const l = get().link;
  if (!l || get().status !== 'connected' || get().busy || get().conflict) return;
  if (typeof document !== 'undefined' && document.visibilityState === 'hidden') return;
  if (app().wb.id !== l.wbId) return;
  try {
    const meta = await api.meta(l.fileId);
    const me = get().account?.email ? presenceKey(get().account!.email!) : undefined;
    set({ others: activePeople(meta.appProperties, me), link: { ...get().link!, canEdit: meta.canEdit, canShare: meta.canShare } });
    if (meta.canEdit && me && Date.now() - lastPresenceAt > PRESENCE_FRESH_MS / 3) {
      lastPresenceAt = Date.now();
      void api.setAppProperties(l.fileId, { [me]: presenceValue(get().account?.name || get().account?.email || 'Someone') }).catch(() => undefined);
    }
    if (!remoteChanged(l, meta)) return;
    if (!get().liveSync) { set({ conflict: hasUnsyncedEdits() ? { latest: meta } : undefined }); if (!hasUnsyncedEdits()) app().toast(`"${meta.name}" was changed on Google Drive. Reload it to see the changes.`, 'info', { label: 'Reload', run: () => void reloadFromDrive() }, 12_000); return; }
    if (hasUnsyncedEdits()) { set({ conflict: { latest: meta } }); return; }
    const who = meta.lastModifiedBy?.name || meta.lastModifiedBy?.email;
    set({ busy: 'checking' });
    try { await readInto(meta); } finally { set({ busy: null }); }
    app().toast(`Updated with the latest changes${who && !meta.lastModifiedBy?.me ? ` from ${who}` : ''}.`, 'info');
  } catch (e) {
    if ((e instanceof GoogleAuthError && e.kind === 'expired') || (e instanceof DriveApiError && e.kind === 'auth')) fail(e, 'Google Drive');
    // a dropped connection is tried again at the next check
  }
}

async function leavePresence(fileId: string) {
  const email = get().account?.email;
  if (!email || !googleAuth.hasToken()) return;
  await api.setAppProperties(fileId, { [presenceKey(email)]: null });
}

/** After a reload: the open workbook was linked to a Drive file, so link it again and compare. */
async function relinkOpenWorkbook() {
  const s = app();
  if (!s.started || get().link?.wbId === s.wb.id) return;
  const saved = rememberedLink(s.wb.id);
  if (!saved) return;
  try {
    const meta = await api.meta(saved.fileId);
    syncedWb = null; // edits since the last Drive save are unknown: treat them as unsaved
    set({ link: { ...linkFromMeta(meta, s.wb.id), headRevisionId: saved.headRevisionId, md5Checksum: saved.md5Checksum, version: saved.version } });
    if (remoteChanged(saved, meta)) set({ conflict: { latest: meta } });
  } catch { rememberLink(undefined, s.wb.id); }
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
export function inviteLink(fileId: string, origin = typeof location !== 'undefined' ? location.origin : 'https://meebi.meeket.in'): string {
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
