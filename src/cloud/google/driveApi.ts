// The few Google Drive API v3 calls MeeBI makes, as plain fetch requests with the in-memory token.
// Workbooks are uploaded as their own bytes with MeeBI's MIME type, so Drive never converts them
// to Google Sheets.

import { MEEBI_MIME } from './config';

const API = 'https://www.googleapis.com/drive/v3';
const UPLOAD = 'https://www.googleapis.com/upload/drive/v3';

/** What MeeBI keeps about a linked Drive file. No token, nothing secret. */
export interface DriveFileMeta {
  id: string;
  name: string;
  mimeType?: string;
  /** Drive's counter for every change to the file; the main thing compared before a save */
  version?: string;
  modifiedTime?: string;
  headRevisionId?: string;
  md5Checksum?: string;
  size?: string;
  canEdit: boolean;
  canShare: boolean;
  lastModifiedBy?: { name?: string; email?: string; me?: boolean };
  ownedByMe?: boolean;
  webViewLink?: string;
  /** MeeBI's own small notes on the file (who has it open), private to this app */
  appProperties?: Record<string, string>;
  /** shared with anyone besides its owner */
  shared?: boolean;
  /** who owns it, when that is not the person signed in */
  ownerName?: string;
}

/** One saved version of a Drive file (Drive keeps these for binary files: 30 days or 100 versions, or for ever when pinned). */
export interface DriveRevision { id: string; modifiedTime?: string; keepForever?: boolean; lastModifyingUser?: { displayName?: string; emailAddress?: string; me?: boolean } }

export type DriveRole = 'reader' | 'writer' | 'commenter' | 'owner' | 'organizer' | 'fileOrganizer';
export interface DrivePermission { id: string; type: 'user' | 'group' | 'domain' | 'anyone'; role: DriveRole; emailAddress?: string; displayName?: string; photoLink?: string }

export type DriveErrorKind = 'auth' | 'forbidden' | 'not_found' | 'quota' | 'rate_limited' | 'offline' | 'server' | 'bad_request';

export class DriveApiError extends Error {
  constructor(public kind: DriveErrorKind, message: string, public status = 0, public reason?: string) { super(message); this.name = 'DriveApiError'; }
}

const FIELDS = 'id,name,mimeType,version,modifiedTime,headRevisionId,md5Checksum,size,ownedByMe,webViewLink,appProperties,capabilities(canEdit,canShare),lastModifyingUser(displayName,emailAddress,me)';

interface RawFile {
  id: string; name: string; mimeType?: string; version?: string; modifiedTime?: string; headRevisionId?: string; md5Checksum?: string; size?: string;
  ownedByMe?: boolean; webViewLink?: string; appProperties?: Record<string, string>; capabilities?: { canEdit?: boolean; canShare?: boolean };
  lastModifyingUser?: { displayName?: string; emailAddress?: string; me?: boolean };
  shared?: boolean; owners?: { displayName?: string; emailAddress?: string; me?: boolean }[];
}

export function toMeta(f: RawFile): DriveFileMeta {
  return {
    id: f.id, name: f.name, mimeType: f.mimeType, version: f.version, modifiedTime: f.modifiedTime, headRevisionId: f.headRevisionId,
    md5Checksum: f.md5Checksum, size: f.size, ownedByMe: f.ownedByMe, webViewLink: f.webViewLink, appProperties: f.appProperties,
    canEdit: f.capabilities?.canEdit ?? false, canShare: f.capabilities?.canShare ?? false,
    lastModifiedBy: f.lastModifyingUser ? { name: f.lastModifyingUser.displayName, email: f.lastModifyingUser.emailAddress, me: f.lastModifyingUser.me } : undefined,
    ...(f.shared !== undefined ? { shared: f.shared } : {}),
    ...(f.owners?.length && !f.owners[0].me ? { ownerName: f.owners[0].displayName || f.owners[0].emailAddress } : {}),
  };
}

/** Reads Drive's error body and turns it into a message a person can act on. */
export async function driveError(res: Response): Promise<DriveApiError> {
  let reason: string | undefined, detail = '';
  try {
    const body = await res.json() as { error?: { message?: string; errors?: { reason?: string }[]; status?: string } };
    reason = body.error?.errors?.[0]?.reason ?? body.error?.status;
    detail = body.error?.message ?? '';
  } catch { /* not JSON */ }
  const s = res.status;
  if (s === 401) return new DriveApiError('auth', 'Your Google session has expired. Connect again to keep working with Drive.', s, reason);
  if (s === 403 && (reason === 'storageQuotaExceeded' || reason === 'quotaExceeded')) return new DriveApiError('quota', 'Your Google Drive is full. Free some space in Drive, or save the workbook to this device instead.', s, reason);
  if ((s === 403 && /rateLimit/i.test(reason ?? '')) || s === 429) return new DriveApiError('rate_limited', 'Google Drive is busy. Wait a few seconds and try again.', s, reason);
  if (s === 403 && reason === 'accessNotConfigured') return new DriveApiError('forbidden', 'The Google Drive API is not enabled for this site\'s Google Cloud project yet.', s, reason);
  if (s === 403) return new DriveApiError('forbidden', `You don't have permission to do that with this file${detail ? ` (${detail})` : ''}. Ask its owner for edit access, or save a copy.`, s, reason);
  if (s === 404) return new DriveApiError('not_found', 'That file is gone from Google Drive, or MeeBI no longer has access to it. Open it again from Drive.', s, reason);
  if (s >= 500) return new DriveApiError('server', 'Google Drive had a problem. Try again in a moment.', s, reason);
  return new DriveApiError('bad_request', `Google Drive refused the request${detail ? `: ${detail}` : ''}.`, s, reason);
}

/** Can MeeBI open this Drive file? Its own MIME type, or a workbook's file name (an uploaded copy). */
export const isMeebiFile = (f: { name: string; mimeType?: string }) =>
  f.mimeType === MEEBI_MIME || (!f.mimeType?.startsWith('application/vnd.google-apps.') && /\.(meebi|tank)$/i.test(f.name));

/** At most this many files are listed on the start screen (newest first). */
export const LIST_LIMIT = 500;

export type Fetch = (input: string, init?: RequestInit) => Promise<Response>;

export function createDriveApi(token: () => string, fetchFn: Fetch = (i, o) => fetch(i, o)) {
  async function call(url: string, init: RequestInit = {}): Promise<Response> {
    let res: Response;
    try {
      res = await fetchFn(url, { ...init, headers: { ...(init.headers as Record<string, string> | undefined), Authorization: `Bearer ${token()}` } });
    } catch (e) {
      if ((e as Error)?.name === 'GoogleAuthError') throw e;
      throw new DriveApiError('offline', "Couldn't reach Google Drive. Check your connection and try again.");
    }
    if (!res.ok) throw await driveError(res);
    return res;
  }
  const q = (o: Record<string, string>) => new URLSearchParams({ supportsAllDrives: 'true', ...o }).toString();

  return {
    async meta(id: string): Promise<DriveFileMeta> {
      const res = await call(`${API}/files/${encodeURIComponent(id)}?${q({ fields: FIELDS })}`);
      return toMeta(await res.json() as RawFile);
    },
    /**
     * Every MeeBI workbook in the person's Drive that MeeBI may see, newest first. Under the
     * drive.file permission that is each file MeeBI created, and each one opened with MeeBI before
     * (including files others shared), on any device or browser signed in to the same account.
     */
    async listWorkbooks(limit = LIST_LIMIT): Promise<DriveFileMeta[]> {
      const out: DriveFileMeta[] = [];
      let pageToken: string | undefined;
      do {
        const res = await call(`${API}/files?${q({
          q: "trashed = false and mimeType != 'application/vnd.google-apps.folder'",
          orderBy: 'modifiedTime desc', pageSize: '200', includeItemsFromAllDrives: 'true', spaces: 'drive',
          fields: `nextPageToken,files(${FIELDS},shared,owners(displayName,emailAddress,me))`,
          ...(pageToken ? { pageToken } : {}),
        })}`);
        const body = await res.json() as { files?: RawFile[]; nextPageToken?: string };
        for (const f of body.files ?? []) if (isMeebiFile(f)) out.push(toMeta(f));
        pageToken = body.nextPageToken;
      } while (pageToken && out.length < limit);
      return out.slice(0, limit);
    },
    async download(id: string): Promise<Blob> {
      const res = await call(`${API}/files/${encodeURIComponent(id)}?${q({ alt: 'media' })}`);
      return res.blob();
    },
    /** Replaces the file's bytes. The MIME type stays MeeBI's, so nothing is converted. */
    async update(id: string, bytes: Blob): Promise<DriveFileMeta> {
      const res = await call(`${UPLOAD}/files/${encodeURIComponent(id)}?${q({ uploadType: 'media', fields: FIELDS })}`, { method: 'PATCH', headers: { 'Content-Type': MEEBI_MIME }, body: bytes });
      return toMeta(await res.json() as RawFile);
    },
    /** A new .meebi file in the person's Drive (in `folderId`, when given). */
    async create(name: string, bytes: Blob, folderId?: string): Promise<DriveFileMeta> {
      const boundary = `meebi-${Math.random().toString(36).slice(2)}`;
      const metadata = { name, mimeType: MEEBI_MIME, ...(folderId ? { parents: [folderId] } : {}), appProperties: { createdBy: 'meebi' } };
      const body = new Blob([
        `--${boundary}\r\nContent-Type: application/json; charset=UTF-8\r\n\r\n${JSON.stringify(metadata)}\r\n`,
        `--${boundary}\r\nContent-Type: ${MEEBI_MIME}\r\n\r\n`, bytes, `\r\n--${boundary}--`,
      ]);
      const res = await call(`${UPLOAD}/files?${q({ uploadType: 'multipart', fields: FIELDS })}`, { method: 'POST', headers: { 'Content-Type': `multipart/related; boundary=${boundary}` }, body });
      return toMeta(await res.json() as RawFile);
    },
    /** Every saved version of the file, oldest first (all pages). */
    async listRevisions(id: string): Promise<DriveRevision[]> {
      const out: DriveRevision[] = [];
      let pageToken: string | undefined;
      do {
        const res = await call(`${API}/files/${encodeURIComponent(id)}/revisions?${new URLSearchParams({ pageSize: '1000', fields: 'nextPageToken,revisions(id,modifiedTime,keepForever,lastModifyingUser(displayName,emailAddress,me))', ...(pageToken ? { pageToken } : {}) })}`);
        const body = await res.json() as { revisions?: DriveRevision[]; nextPageToken?: string };
        out.push(...(body.revisions ?? []));
        pageToken = body.nextPageToken;
      } while (pageToken);
      return out;
    },
    /** The bytes of one saved version (another person's save that a later save replaced, for example). */
    async downloadRevision(id: string, revisionId: string): Promise<Blob> {
      const res = await call(`${API}/files/${encodeURIComponent(id)}/revisions/${encodeURIComponent(revisionId)}?alt=media`);
      return res.blob();
    },
    /** Pin a saved version so Drive never deletes it (it then shows in Drive's "Manage versions" until someone unpins it). */
    async keepRevision(id: string, revisionId: string): Promise<void> {
      await call(`${API}/files/${encodeURIComponent(id)}/revisions/${encodeURIComponent(revisionId)}?fields=id`, { method: 'PATCH', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ keepForever: true }) });
    },
    async listPermissions(id: string): Promise<DrivePermission[]> {
      const res = await call(`${API}/files/${encodeURIComponent(id)}/permissions?${q({ fields: 'permissions(id,type,role,emailAddress,displayName,photoLink)' })}`);
      return ((await res.json()) as { permissions?: DrivePermission[] }).permissions ?? [];
    },
    async share(id: string, email: string, role: 'reader' | 'writer', message?: string): Promise<DrivePermission> {
      const res = await call(`${API}/files/${encodeURIComponent(id)}/permissions?${q({ sendNotificationEmail: 'true', ...(message ? { emailMessage: message } : {}), fields: 'id,type,role,emailAddress,displayName' })}`, {
        method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ type: 'user', role, emailAddress: email }),
      });
      return res.json() as Promise<DrivePermission>;
    },
    async setRole(id: string, permissionId: string, role: 'reader' | 'writer'): Promise<DrivePermission> {
      const res = await call(`${API}/files/${encodeURIComponent(id)}/permissions/${encodeURIComponent(permissionId)}?${q({ fields: 'id,type,role,emailAddress,displayName' })}`, {
        method: 'PATCH', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ role }),
      });
      return res.json() as Promise<DrivePermission>;
    },
    async unshare(id: string, permissionId: string): Promise<void> {
      await call(`${API}/files/${encodeURIComponent(id)}/permissions/${encodeURIComponent(permissionId)}?${q({})}`, { method: 'DELETE' });
    },
    /** Writes MeeBI's small "who has it open" notes. Metadata only: the workbook's bytes don't change. */
    async setAppProperties(id: string, props: Record<string, string | null>): Promise<void> {
      await call(`${API}/files/${encodeURIComponent(id)}?${q({ fields: 'id' })}`, { method: 'PATCH', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ appProperties: props }) });
    },
    async userInfo(): Promise<{ email?: string; name?: string; picture?: string }> {
      const res = await call('https://www.googleapis.com/oauth2/v3/userinfo');
      return res.json() as Promise<{ email?: string; name?: string; picture?: string }>;
    },
  };
}

export type DriveApi = ReturnType<typeof createDriveApi>;

/** A plain check that an address looks like an email before Drive is asked to share with it. */
export const looksLikeEmail = (s: string) => /^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(s.trim());
