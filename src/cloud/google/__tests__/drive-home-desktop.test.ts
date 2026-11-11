import { describe, it, expect, vi, afterEach } from 'vitest';
import { createDriveApi, isMeebiFile } from '../driveApi';
import { createGoogleAuth, nativeAuthError, GoogleAuthError, DRIVE_SCOPE, type NativeGoogle, type Gis } from '../auth';
import { MEEBI_MIME, driveAvailable, pickerConfig } from '../config';
import { ago } from '../../../ui/drive/DrivePanel';

const json = (body: unknown, status = 200) => new Response(JSON.stringify(body), { status, headers: { 'content-type': 'application/json' } });
const file = (id: string, name: string, mimeType = MEEBI_MIME, extra: Record<string, unknown> = {}) => ({ id, name, mimeType, capabilities: { canEdit: true, canShare: true }, modifiedTime: '2026-11-11T10:00:00Z', ...extra });

describe('Drive workbooks on the start screen', () => {
  it('lists every MeeBI workbook, newest first, across pages, and skips other files', async () => {
    const urls: string[] = [];
    const fetchFn = vi.fn(async (url: string) => {
      urls.push(url);
      if (!url.includes('pageToken=')) return json({ files: [file('a', 'Budget.meebi'), file('s', 'Sheet', 'application/vnd.google-apps.spreadsheet'), file('p', 'photo.png', 'image/png')], nextPageToken: 'n2' });
      return json({ files: [file('b', 'Uploaded.meebi', 'application/octet-stream', { shared: true, owners: [{ displayName: 'Asha', me: false }] })] });
    });
    const api = createDriveApi(() => 'tok', fetchFn);
    const out = await api.listWorkbooks();
    expect(out.map(f => f.id)).toEqual(['a', 'b']);
    expect(out[1]).toMatchObject({ shared: true, ownerName: 'Asha' });
    expect(out[0].ownerName).toBeUndefined();
    const q = new URL(urls[0]).searchParams;
    expect(q.get('orderBy')).toBe('modifiedTime desc');
    expect(q.get('q')).toContain('trashed = false');
    expect(q.get('fields')).toContain('appProperties');
    expect(urls[1]).toContain('pageToken=n2');
  });

  it('stops at the limit', async () => {
    let n = 0;
    const api = createDriveApi(() => 'tok', async () => json({ files: Array.from({ length: 200 }, () => file(`f${n++}`, `W${n}.meebi`)), nextPageToken: 'more' }));
    expect((await api.listWorkbooks(250)).length).toBe(250);
  });

  it('knows a workbook by its type or its name', () => {
    expect(isMeebiFile({ name: 'x', mimeType: MEEBI_MIME })).toBe(true);
    expect(isMeebiFile({ name: 'Plan.MEEBI', mimeType: 'application/zip' })).toBe(true);
    expect(isMeebiFile({ name: 'Plan.meebi', mimeType: 'application/vnd.google-apps.document' })).toBe(false);
    expect(isMeebiFile({ name: 'notes.txt', mimeType: 'text/plain' })).toBe(false);
  });

  it('says how long ago in words', () => {
    const now = Date.parse('2026-11-11T12:00:00Z');
    expect(ago('2026-11-11T11:59:50Z', now)).toBe('just now');
    expect(ago('2026-11-11T11:55:00Z', now)).toBe('5 min ago');
    expect(ago('2026-11-11T09:00:00Z', now)).toBe('3 hours ago');
    expect(ago('2026-11-10T12:00:00Z', now)).toBe('yesterday');
    expect(ago(undefined, now)).toBe('');
  });
});

const unusedGis = async (): Promise<Gis> => { throw new Error('the desktop app never loads Google Identity Services'); };
const memory = () => { let v: string | null = null; return { read: () => v, write: (x: string | null) => { v = x; } }; };
const scope = `openid email profile ${DRIVE_SCOPE}`;

function fakeNative(o: Partial<NativeGoogle> = {}): NativeGoogle {
  return {
    clientId: '123456-desk.apps.googleusercontent.com',
    signIn: vi.fn(async () => ({ access_token: 'browser-token', expires_in: 3600, scope })),
    refresh: vi.fn(async () => null),
    signOut: vi.fn(async () => undefined),
    ...o,
  };
}

describe('Google sign-in in the desktop app', () => {
  it('signs in through the browser when nothing is kept', async () => {
    const n = fakeNative();
    const auth = createGoogleAuth({ clientId: () => undefined, loadGis: unusedGis, now: () => 0, store: memory(), native: () => n });
    await auth.connect({ loginHint: 'me@example.com' });
    expect(n.signIn).toHaveBeenCalledWith('me@example.com');
    expect(auth.token()).toBe('browser-token');
    expect(auth.canRenewQuietly()).toBe(true);
  });

  it('renews from the kept sign-in with no browser and no click', async () => {
    const n = fakeNative({ refresh: vi.fn(async () => ({ access_token: 'renewed', expires_in: 3600, scope })) });
    const auth = createGoogleAuth({ clientId: () => undefined, loadGis: unusedGis, now: () => 0, store: memory(), native: () => n });
    expect(await auth.renew()).toBe(true);
    expect(auth.token()).toBe('renewed');
    await auth.connect();
    expect(n.signIn).not.toHaveBeenCalled();
  });

  it('shows signed out when nothing is kept, and refuses a token without Drive', async () => {
    const auth = createGoogleAuth({ clientId: () => undefined, loadGis: unusedGis, now: () => 0, store: memory(), native: () => fakeNative() });
    expect(await auth.renew()).toBe(false);
    const bad = createGoogleAuth({ clientId: () => undefined, loadGis: unusedGis, now: () => 0, store: memory(), native: () => fakeNative({ signIn: async () => ({ access_token: 't', scope: 'openid email' }) }) });
    await expect(bad.connect()).rejects.toMatchObject({ kind: 'scope_denied' });
  });

  it('turns the app\'s errors into clear messages', async () => {
    expect(nativeAuthError('timed_out: ').kind).toBe('timed_out');
    expect(nativeAuthError('access_denied: access_denied').kind).toBe('access_denied');
    expect(nativeAuthError(new Error('offline: dns')).kind).toBe('offline');
    expect(nativeAuthError('something odd').kind).toBe('unknown');
    const n = fakeNative({ signIn: async () => { throw 'timed_out: '; } });
    const auth = createGoogleAuth({ clientId: () => undefined, loadGis: unusedGis, now: () => 0, store: memory(), native: () => n });
    const e = await auth.connect().catch(x => x);
    expect(e).toBeInstanceOf(GoogleAuthError);
    expect(e.message).toMatch(/browser/);
  });

  it('signing out revokes the kept sign-in in the app', async () => {
    const n = fakeNative();
    const auth = createGoogleAuth({ clientId: () => undefined, loadGis: unusedGis, now: () => 0, store: memory(), native: () => n });
    await auth.connect();
    await auth.revoke();
    expect(n.signOut).toHaveBeenCalled();
    expect(auth.hasToken()).toBe(false);
  });
});

describe('Drive in the desktop app', () => {
  afterEach(() => { vi.unstubAllGlobals(); });

  it('is on only when the app was built with a Google client', () => {
    const w: Record<string, unknown> = { __TAURI_INTERNALS__: {} };
    vi.stubGlobal('window', w);
    expect(driveAvailable()).toBe(false);
    w.meebiDesktop = { google: fakeNative() };
    expect(driveAvailable()).toBe(true);
    // the Drive chooser uses the same Cloud project as the website
    expect(pickerConfig()?.appId).toBe('123456');
  });
});
