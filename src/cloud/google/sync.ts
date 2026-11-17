// Keeping an open workbook and its Google Drive file in step: what is known about the Drive copy,
// how a change made elsewhere is spotted, and saving that never silently overwrites someone else.

import type { DriveApi, DriveFileMeta } from './driveApi';
import { DriveApiError } from './driveApi';

/** The link between an open workbook and its Drive file. Holds no token. */
export interface DriveLink {
  fileId: string;
  name: string;
  /** the open workbook's id in MeeBI */
  wbId: string;
  version?: string;
  modifiedTime?: string;
  headRevisionId?: string;
  md5Checksum?: string;
  canEdit: boolean;
  canShare: boolean;
  ownedByMe?: boolean;
  webViewLink?: string;
  lastModifiedBy?: DriveFileMeta['lastModifiedBy'];
  /** the file was password-protected when opened; saves ask for the password again */
  encrypted?: boolean;
}

export function linkFromMeta(meta: DriveFileMeta, wbId: string, encrypted?: boolean): DriveLink {
  return {
    fileId: meta.id, name: meta.name, wbId, version: meta.version, modifiedTime: meta.modifiedTime, headRevisionId: meta.headRevisionId,
    md5Checksum: meta.md5Checksum, canEdit: meta.canEdit, canShare: meta.canShare, ownedByMe: meta.ownedByMe, webViewLink: meta.webViewLink,
    lastModifiedBy: meta.lastModifiedBy, ...(encrypted ? { encrypted } : {}),
  };
}

/**
 * Did the file's contents change since MeeBI last read or wrote it? Content markers come first
 * (revision id, then checksum), so sharing the file or MeeBI's own presence notes, which bump
 * Drive's version counter without touching the bytes, never look like someone else's edit.
 */
export function remoteChanged(known: Pick<DriveLink, 'version' | 'modifiedTime' | 'headRevisionId' | 'md5Checksum'>, latest: DriveFileMeta): boolean {
  if (known.headRevisionId && latest.headRevisionId) return known.headRevisionId !== latest.headRevisionId;
  if (known.md5Checksum && latest.md5Checksum) return known.md5Checksum !== latest.md5Checksum;
  if (known.version && latest.version) return known.version !== latest.version;
  if (known.modifiedTime && latest.modifiedTime) return known.modifiedTime !== latest.modifiedTime;
  // nothing to compare: assume it changed, so a save asks instead of overwriting
  return true;
}

/** Someone else saved the Drive file after this copy was opened. */
export class DriveConflictError extends Error {
  constructor(public latest: DriveFileMeta) {
    const who = latest.lastModifiedBy?.me ? 'you, in another window' : latest.lastModifiedBy?.name || latest.lastModifiedBy?.email || 'someone else';
    super(`"${latest.name}" was changed on Google Drive by ${who} after you opened it.`);
    this.name = 'DriveConflictError';
  }
}

export const VIEW_ONLY = "You have view-only access to this file. Ask its owner for edit access, or save your changes as a new file.";

/**
 * Another save that landed on Drive between this copy's check and its upload. Drive has no
 * "only if unchanged" upload, so two people saving from the same version can both pass the check;
 * the later upload then replaces the earlier one. That earlier version is still one of the file's
 * saved versions: it is found here, pinned so Drive keeps it, and handed back so its changes are
 * merged in (or kept as a copy) instead of being lost.
 */
export interface SaveOverlap {
  /** the other save's version id, pinned on Drive */
  revisionId: string;
  who: string;
  modifiedTime?: string;
}

/**
 * A save whose check could not be completed yet: the upload is on Drive, but MeeBI has not yet
 * confirmed that no other save landed in between (Drive's version list was behind, Drive kept
 * answering with errors, or the other save could not be pinned). Kept on the device until it is
 * confirmed, so a reload carries on checking; the app never says "Saved to Drive" meanwhile.
 */
export interface PendingSave {
  fileId: string;
  /** the version this copy started from, and the version its upload made */
  baseRev?: string;
  ourRev: string;
  reason: string;
  at: number;
  /** set once another save was found but not yet pinned or recovered */
  overlap?: SaveOverlap;
}

/** What the check after a save found. */
export type SaveCheck =
  | { state: 'clear' }
  | { state: 'overlap'; overlap: SaveOverlap; pinned: boolean }
  | { state: 'unverified'; reason: string };

export type SavedMeta = DriveFileMeta & {
  overlap?: SaveOverlap;
  /** true only when the check confirmed that no other save is lost (none landed, or it is pinned) */
  verified: boolean;
  /** the other save was found but could not be pinned */
  pinFailed?: boolean;
  /** what still has to be confirmed (when not verified) */
  pending?: PendingSave;
  /** "Keep mine": how the version it replaced was kept */
  replaced?: ReplacedVersion;
};

/** The version a "Keep mine" save replaced, and how it was kept (pinned, or saved as its own file). */
export interface ReplacedVersion { who: string; revisionId?: string; pinned: boolean; copy?: DriveFileMeta }

const whoOf = (u?: { displayName?: string; emailAddress?: string; me?: boolean }) => (u?.me ? 'you, in another window or device' : u?.displayName || u?.emailAddress || 'someone else');

export const STALE_LIST = "Google Drive's version list doesn't show this save yet";

/**
 * Which versions landed between `baseRev` (what this copy started from) and `ourRev` (the upload
 * just made)? Revisions are listed oldest first. The newest of them is returned (it holds the
 * other person's latest work); every one of them is pinned so none is lost. When the list does
 * not show our own upload yet (it can lag behind), nothing can be concluded: 'unverified'.
 */
export async function checkSave(api: DriveApi, fileId: string, baseRev: string | undefined, ourRev: string | undefined): Promise<SaveCheck> {
  if (!ourRev) return { state: 'unverified', reason: "Google Drive didn't say which version this save made" };
  const revs = await api.listRevisions(fileId);
  const ours = revs.findIndex(r => r.id === ourRev);
  if (ours < 0) return { state: 'unverified', reason: STALE_LIST };
  if (ours === 0) return { state: 'clear' };
  const base = baseRev ? revs.findIndex(r => r.id === baseRev) : -1;
  // the version just before ours should be the one this copy started from
  const between = base >= 0 ? revs.slice(base + 1, ours) : revs[ours - 1].id !== baseRev ? [revs[ours - 1]] : [];
  if (!between.length) return { state: 'clear' };
  let pinned = true;
  for (const r of between) {
    if (r.keepForever) continue;
    try { await api.keepRevision(fileId, r.id); } catch { pinned = false; }
  }
  const last = between[between.length - 1];
  return { state: 'overlap', overlap: { revisionId: last.id, who: whoOf(last.lastModifyingUser), modifiedTime: last.modifiedTime }, pinned };
}

/** The same check, with the overlap only (kept for callers that only need to know who saved). */
export async function findOverlap(api: DriveApi, fileId: string, baseRev: string | undefined, ourRev: string | undefined): Promise<SaveOverlap | undefined> {
  const c = await checkSave(api, fileId, baseRev, ourRev);
  return c.state === 'overlap' ? c.overlap : undefined;
}

/** Waits between the tries of the check after a save (Drive's version list can lag a moment). */
export const VERIFY_DELAYS_MS: number[] = [0, 600, 2_000];
const wait = (ms: number) => (ms > 0 ? new Promise<void>(r => setTimeout(r, ms)) : Promise.resolve());

/**
 * The check after a save, tried a few times: a clear answer or a pinned overlap ends it; a list
 * that is behind, an error from Drive, or a pin that failed is tried again, and is reported as
 * not verified when the tries run out (never as a clean save).
 */
export async function verifySave(api: DriveApi, fileId: string, baseRev: string | undefined, ourRev: string | undefined, delays = VERIFY_DELAYS_MS): Promise<SaveCheck> {
  let last: SaveCheck = { state: 'unverified', reason: 'not checked' };
  for (const d of delays) {
    await wait(d);
    try { last = await checkSave(api, fileId, baseRev, ourRev); }
    catch (e) { last = { state: 'unverified', reason: `Google Drive didn't answer the check (${e instanceof Error ? e.message : String(e)})` }; continue; }
    if (last.state === 'clear' || (last.state === 'overlap' && last.pinned)) return last;
  }
  return last;
}

/**
 * Saves bytes back to the same Drive file, after checking nobody changed it since `link` was
 * taken, and checks afterwards that no other save slipped in between (see SaveOverlap). `force`
 * overwrites anyway (the person chose "Keep mine"); the version it replaces is pinned first.
 * A view-only (or no longer shared) file is never written. The result says whether the check
 * after the upload was completed (`verified`); when not, `pending` says what is left to confirm.
 */
export async function saveBack(api: DriveApi, link: DriveLink, bytes: Blob, opts: { force?: boolean; verifyDelays?: number[] } = {}): Promise<SavedMeta> {
  const latest = await api.meta(link.fileId);
  if (!latest.canEdit) throw new DriveApiError('forbidden', VIEW_ONLY, 403, 'viewOnly');
  const changed = remoteChanged(link, latest);
  if (!opts.force && changed) throw new DriveConflictError(latest);
  // "keep mine": the version being replaced is preserved first (pinned in Drive's version history,
  // or, when the pin fails, saved as its own file). When neither works nothing is uploaded.
  let replaced: ReplacedVersion | undefined;
  if (opts.force && changed) replaced = await preserveReplaced(api, link, latest);
  const meta = await api.update(link.fileId, bytes);
  const base = opts.force ? latest.headRevisionId : link.headRevisionId;
  const check = await verifySave(api, link.fileId, base, meta.headRevisionId, opts.verifyDelays);
  if (check.state === 'clear') return { ...meta, verified: true, ...(replaced ? { replaced } : {}) };
  const pending = (reason: string, overlap?: SaveOverlap): PendingSave => ({ fileId: link.fileId, ...(base ? { baseRev: base } : {}), ourRev: meta.headRevisionId ?? '', reason, at: Date.now(), ...(overlap ? { overlap } : {}) });
  if (check.state === 'overlap') {
    return check.pinned ? { ...meta, overlap: check.overlap, verified: true, ...(replaced ? { replaced } : {}) }
      : { ...meta, overlap: check.overlap, verified: false, pinFailed: true, pending: pending("the other person's version couldn't be pinned on Google Drive yet", check.overlap), ...(replaced ? { replaced } : {}) };
  }
  return { ...meta, verified: false, pending: pending(check.reason), ...(replaced ? { replaced } : {}) };
}

/** "Keep mine" could not keep the version it would replace, so nothing was uploaded. */
export class DrivePreserveError extends Error {
  constructor(public latest: DriveFileMeta) {
    super(`MeeBI couldn't keep a copy of the version on Drive (pinning it in the file's version history and saving it as its own file both failed), so your version was not saved over it. Nothing on Drive was changed. Try again in a moment, or save yours as a new file.`);
    this.name = 'DrivePreserveError';
  }
}

/**
 * Keep the version "Keep mine" is about to replace: pinned in the file's history, or, when the
 * pin fails, saved as its own Drive file. Throws DrivePreserveError when neither worked.
 */
async function preserveReplaced(api: DriveApi, link: DriveLink, latest: DriveFileMeta): Promise<ReplacedVersion> {
  const who = whoOf(latest.lastModifiedBy ? { displayName: latest.lastModifiedBy.name, emailAddress: latest.lastModifiedBy.email, me: latest.lastModifiedBy.me } : undefined);
  if (latest.headRevisionId) {
    const pinned = await api.keepRevision(link.fileId, latest.headRevisionId).then(() => true, () => false);
    if (pinned) return { who, revisionId: latest.headRevisionId, pinned: true };
  }
  try {
    const blob = latest.headRevisionId ? await api.downloadRevision(link.fileId, latest.headRevisionId) : await api.download(link.fileId);
    const copy = await api.create(theirCopyName(link.name, who), blob);
    return { who, ...(latest.headRevisionId ? { revisionId: latest.headRevisionId } : {}), pinned: false, copy };
  } catch {
    throw new DrivePreserveError(latest);
  }
}

const unsafe = /[\\/:*?"<>|]+/g;
/** The file name a workbook gets on Drive: its name with .meebi on the end. */
export function driveFileName(name: string, suffix = ''): string {
  const base = (name.replace(unsafe, '_').trim() || 'workbook').replace(/\.meebi$/i, '');
  return `${base}${suffix}.meebi`;
}

/** The name for a copy saved after a clash, e.g. "Budget (my copy 4 Nov 14.05).meebi". */
export function conflictCopyName(name: string, now = new Date()): string {
  const stamp = `${now.getDate()} ${now.toLocaleString('en-GB', { month: 'short' })} ${String(now.getHours()).padStart(2, '0')}.${String(now.getMinutes()).padStart(2, '0')}`;
  return driveFileName(name.replace(/\.meebi$/i, ''), ` (my copy ${stamp})`);
}

/** The name for another person's version kept after a clash, e.g. "Budget (Asha's version 4 Nov 14.05).meebi". */
export function theirCopyName(name: string, who: string, now = new Date()): string {
  const stamp = `${now.getDate()} ${now.toLocaleString('en-GB', { month: 'short' })} ${String(now.getHours()).padStart(2, '0')}.${String(now.getMinutes()).padStart(2, '0')}`;
  const person = /^you\b|^someone else$/.test(who) ? 'other' : `${who.split(/[\s@]/)[0]}'s`;
  return driveFileName(name.replace(/\.meebi$/i, ''), ` (${person} version ${stamp})`);
}

// ── who else has the workbook open (MeeBI's own notes on the Drive file) ─────

export const PRESENCE_PREFIX = 'meebi_here_';
/** Someone counts as "here" while their note is this fresh (each open copy refreshes it every few seconds). */
export const PRESENCE_FRESH_MS = 45_000;

/** A short, stable key for a person (not their address in clear). */
export function presenceKey(email: string): string {
  let h = 2166136261;
  for (const ch of email.trim().toLowerCase()) { h ^= ch.charCodeAt(0); h = Math.imul(h, 16777619); }
  return PRESENCE_PREFIX + (h >>> 0).toString(36);
}

/** Where someone's cursor is: the sheet (by its place in the tab list) and the selected cells. */
export interface PresenceSelection { sheet: number; r1: number; c1: number; r2: number; c2: number }

/**
 * Drive limits each note to 124 bytes for the key and value together, so the note is
 * "time|@sheet:r1.c1.r2.c2|name" (or "time|name" with no selection), cut to fit.
 */
export function presenceValue(name: string, now = Date.now(), sel?: PresenceSelection): string {
  const where = sel ? `@${sel.sheet}:${[sel.r1, sel.c1, sel.r2, sel.c2].map(n => Math.max(0, Math.floor(n)).toString(36)).join('.')}|` : '';
  return `${now}|${where}${name.replace(/\|/g, ' ')}`.slice(0, 90);
}

/** Colours for the other people in a workbook, as in Google Sheets: each person gets their own. */
export const PRESENCE_COLORS = ['#dc2626', '#2563eb', '#16a34a', '#d97706', '#9333ea', '#db2777', '#0891b2', '#65a30d', '#4f46e5', '#ea580c'];

export interface Collaborator { key: string; name: string; at: number; color: string; sel?: PresenceSelection }

function hashOf(s: string): number { let h = 0; for (const ch of s) h = (Math.imul(h, 31) + ch.charCodeAt(0)) | 0; return h >>> 0; }

export function activePeople(props: Record<string, string> | undefined, myKey: string | undefined, now = Date.now()): Collaborator[] {
  const out: Omit<Collaborator, 'color'>[] = [];
  for (const [k, v] of Object.entries(props ?? {})) {
    if (!k.startsWith(PRESENCE_PREFIX) || k === myKey) continue;
    const [at, ...rest] = v.split('|');
    const t = Number(at);
    if (!Number.isFinite(t) || now - t >= PRESENCE_FRESH_MS) continue;
    let sel: PresenceSelection | undefined;
    const m = rest.length > 1 ? /^@(\d+):([0-9a-z]+)\.([0-9a-z]+)\.([0-9a-z]+)\.([0-9a-z]+)$/.exec(rest[0]) : null;
    if (m) {
      rest.shift();
      const [r1, c1, r2, c2] = m.slice(2).map(x => parseInt(x, 36));
      sel = { sheet: +m[1], r1: Math.min(r1, r2), c1: Math.min(c1, c2), r2: Math.max(r1, r2), c2: Math.max(c1, c2) };
    }
    out.push({ key: k, name: rest.join('|') || 'Someone', at: t, ...(sel ? { sel } : {}) });
  }
  // each person keeps the same colour from one check to the next, and no two people share one
  const used = new Set<string>();
  const colored = [...out].sort((a, b) => a.key.localeCompare(b.key)).map(p => {
    let i = hashOf(p.key) % PRESENCE_COLORS.length;
    for (let n = 0; n < PRESENCE_COLORS.length && used.has(PRESENCE_COLORS[i]); n++) i = (i + 1) % PRESENCE_COLORS.length;
    used.add(PRESENCE_COLORS[i]);
    return { ...p, color: PRESENCE_COLORS[i] };
  });
  return colored.sort((a, b) => b.at - a.at);
}
