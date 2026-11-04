import { describe, it, expect, vi } from 'vitest';
import { readFileSync } from 'node:fs';
import { createDriveApi, driveError, DriveApiError, looksLikeEmail, type DriveFileMeta } from '../driveApi';
import { saveBack, remoteChanged, linkFromMeta, DriveConflictError, driveFileName, conflictCopyName, presenceKey, presenceValue, activePeople, PRESENCE_FRESH_MS } from '../sync';
import { appIdFromClientId, readGoogleConfig, MEEBI_MIME } from '../config';

const json = (body: unknown, status = 200) => new Response(JSON.stringify(body), { status, headers: { 'content-type': 'application/json' } });
const raw = (o: Partial<{ version: string; headRevisionId: string; md5Checksum: string; canEdit: boolean; modifiedTime: string; who: string; me: boolean }> = {}) => ({
  id: 'f1', name: 'Budget.meebi', mimeType: MEEBI_MIME, version: o.version ?? '5', headRevisionId: o.headRevisionId ?? 'r5', md5Checksum: o.md5Checksum ?? 'aaa',
  modifiedTime: o.modifiedTime ?? '2026-11-04T10:00:00Z', capabilities: { canEdit: o.canEdit ?? true, canShare: true }, lastModifyingUser: { displayName: o.who ?? 'Asha', emailAddress: 'asha@example.com', me: o.me ?? false },
});

/** A fake Drive: answers files.get with `current`, records uploads. */
function fakeDrive(current: () => unknown) {
  const calls: { url: string; init?: RequestInit }[] = [];
  const fetchFn = vi.fn(async (url: string, init?: RequestInit) => {
    calls.push({ url, init });
    if (url.includes('/upload/')) return json(raw({ version: '7', headRevisionId: 'r7', md5Checksum: 'mine' }));
    return json(current());
  });
  return { api: createDriveApi(() => 'tok', fetchFn), calls };
}

describe('Drive file metadata and saving back', () => {
  it('keeps id, version, revision, checksum and access, with no token', async () => {
    const { api, calls } = fakeDrive(() => raw());
    const meta = await api.meta('f1');
    const link = linkFromMeta(meta, 'wb1');
    expect(link).toMatchObject({ fileId: 'f1', wbId: 'wb1', version: '5', headRevisionId: 'r5', md5Checksum: 'aaa', canEdit: true });
    expect(JSON.stringify(link)).not.toContain('tok');
    expect(calls[0].url).toContain('fields=');
    expect((calls[0].init!.headers as Record<string, string>).Authorization).toBe('Bearer tok');
  });

  it('saves back when nobody else changed the file, as MeeBI\'s own type (no conversion)', async () => {
    const { api, calls } = fakeDrive(() => raw());
    const link = linkFromMeta(await api.meta('f1'), 'wb1');
    const out = await saveBack(api, link, new Blob(['bytes']));
    expect(out.headRevisionId).toBe('r7');
    const up = calls.find(c => c.url.includes('/upload/'))!;
    expect(up.init!.method).toBe('PATCH');
    expect(up.url).toContain('uploadType=media');
    expect((up.init!.headers as Record<string, string>)['Content-Type']).toBe(MEEBI_MIME);
    expect(up.url).not.toMatch(/convert|google-apps/);
  });

  it('stops with a conflict when someone saved after it was opened, and overwrites only when forced', async () => {
    let remote = raw();
    const { api, calls } = fakeDrive(() => remote);
    const link = linkFromMeta(await api.meta('f1'), 'wb1');
    remote = raw({ version: '6', headRevisionId: 'r6', md5Checksum: 'bbb', who: 'Ravi' });
    const e = await saveBack(api, link, new Blob(['x'])).catch(x => x);
    expect(e).toBeInstanceOf(DriveConflictError);
    expect(e.message).toContain('Ravi');
    expect(e.latest.headRevisionId).toBe('r6');
    expect(calls.some(c => c.url.includes('/upload/'))).toBe(false);
    await saveBack(api, link, new Blob(['x']), { force: true });
    expect(calls.some(c => c.url.includes('/upload/'))).toBe(true);
  });

  it('refuses to save over a file shared view-only', async () => {
    const { api, calls } = fakeDrive(() => raw({ canEdit: false }));
    const link = linkFromMeta(await api.meta('f1'), 'wb1');
    await expect(saveBack(api, { ...link, canEdit: true }, new Blob(['x']))).rejects.toMatchObject({ kind: 'forbidden', reason: 'viewOnly' });
    expect(calls.some(c => c.url.includes('/upload/'))).toBe(false);
  });

  it('creates a new .meebi file as a multipart upload with MeeBI\'s type', async () => {
    const { api, calls } = fakeDrive(() => raw());
    await api.create('Budget.meebi', new Blob(['x']));
    const up = calls[0];
    expect(up.init!.method).toBe('POST');
    expect(up.url).toContain('uploadType=multipart');
    const body = await (up.init!.body as Blob).text();
    expect(body).toContain(`"mimeType":"${MEEBI_MIME}"`);
    expect(body).toContain('"name":"Budget.meebi"');
  });
});

describe('spotting changes made elsewhere', () => {
  const meta = (o: Partial<DriveFileMeta>): DriveFileMeta => ({ id: 'f', name: 'n', canEdit: true, canShare: true, ...o });
  it('compares content markers first, so sharing or presence notes are not edits', () => {
    expect(remoteChanged({ version: '5', headRevisionId: 'r5' }, meta({ version: '9', headRevisionId: 'r5' }))).toBe(false);
    expect(remoteChanged({ headRevisionId: 'r5' }, meta({ headRevisionId: 'r6' }))).toBe(true);
    expect(remoteChanged({ md5Checksum: 'a' }, meta({ md5Checksum: 'a', version: '99' }))).toBe(false);
    expect(remoteChanged({ version: '5' }, meta({ version: '6' }))).toBe(true);
    expect(remoteChanged({ modifiedTime: 't1' }, meta({ modifiedTime: 't2' }))).toBe(true);
  });
  it('assumes a change when there is nothing to compare, so a save asks first', () => {
    expect(remoteChanged({}, meta({}))).toBe(true);
  });
});

describe('Drive errors in plain words', () => {
  it('maps status and reason to a kind a person can act on', async () => {
    const err = (status: number, reason?: string) => driveError(json({ error: { message: 'm', errors: reason ? [{ reason }] : [] } }, status));
    expect((await err(401)).kind).toBe('auth');
    expect((await err(403, 'storageQuotaExceeded')).kind).toBe('quota');
    expect((await err(403, 'userRateLimitExceeded')).kind).toBe('rate_limited');
    expect((await err(429)).kind).toBe('rate_limited');
    expect((await err(403, 'accessNotConfigured')).message).toMatch(/Drive API is not enabled/);
    expect((await err(403, 'insufficientFilePermissions')).kind).toBe('forbidden');
    expect((await err(404)).kind).toBe('not_found');
    expect((await err(503)).kind).toBe('server');
  });
  it('a network failure is "offline", and an expired token is passed through untouched', async () => {
    const off = createDriveApi(() => 't', async () => { throw new TypeError('Failed to fetch'); });
    await expect(off.meta('x')).rejects.toMatchObject({ kind: 'offline' });
    const expired = createDriveApi(() => { const e = new Error('expired'); e.name = 'GoogleAuthError'; throw e; }, async () => json({}));
    await expect(expired.meta('x')).rejects.toMatchObject({ name: 'GoogleAuthError' });
  });
  it('a 401 from Drive surfaces as DriveApiError auth', async () => {
    const api = createDriveApi(() => 't', async () => json({ error: { message: 'Invalid Credentials' } }, 401));
    const e = await api.download('x').catch(x => x);
    expect(e).toBeInstanceOf(DriveApiError);
    expect(e.kind).toBe('auth');
  });
});

describe('collab: sharing calls and presence', () => {
  it('shares, changes and removes access with only View only / View and edit roles', async () => {
    const calls: { url: string; init?: RequestInit }[] = [];
    const api = createDriveApi(() => 't', async (url, init) => { calls.push({ url, init }); return init?.method === 'DELETE' ? new Response(null, { status: 204 }) : json({ id: 'p1', type: 'user', role: 'reader' }); });
    await api.share('f1', 'ravi@example.com', 'reader', 'Have a look');
    await api.setRole('f1', 'p1', 'writer');
    await api.unshare('f1', 'p1');
    expect(calls[0].url).toContain('sendNotificationEmail=true');
    expect(JSON.parse(calls[0].init!.body as string)).toEqual({ type: 'user', role: 'reader', emailAddress: 'ravi@example.com' });
    expect(calls[1].init!.method).toBe('PATCH');
    expect(JSON.parse(calls[1].init!.body as string)).toEqual({ role: 'writer' });
    expect(calls[2].init!.method).toBe('DELETE');
  });
  it('lists people active in the last 90 seconds, not me', () => {
    const now = 10_000_000;
    const me = presenceKey('me@example.com');
    const props = { [me]: presenceValue('Me', now), [presenceKey('a@x.com')]: presenceValue('Asha', now - 5000), [presenceKey('b@x.com')]: presenceValue('Old', now - PRESENCE_FRESH_MS - 1), other: 'x' };
    expect(activePeople(props, me, now).map(p => p.name)).toEqual(['Asha']);
    expect(presenceKey('A@X.com ')).toBe(presenceKey('a@x.com'));
    expect((presenceKey('someone@example.com') + presenceValue('x'.repeat(200))).length).toBeLessThanOrEqual(124);
  });
  it('checks email addresses before sharing', () => {
    expect(looksLikeEmail('a@b.co')).toBe(true);
    expect(looksLikeEmail('not an email')).toBe(false);
  });
});

describe('names and settings', () => {
  it('names files .meebi, and clash copies so both are kept', () => {
    expect(driveFileName('Q3: plan/v2')).toBe('Q3_ plan_v2.meebi');
    expect(driveFileName('Budget.meebi')).toBe('Budget.meebi');
    expect(conflictCopyName('Budget.meebi', new Date(2026, 10, 4, 14, 5))).toBe('Budget (my copy 4 Nov 14.05).meebi');
  });
  it('reads the client ID and works out the project number for the Picker', () => {
    expect(appIdFromClientId('1234567890-abcdef.apps.googleusercontent.com')).toBe('1234567890');
    expect(appIdFromClientId('nonsense')).toBeUndefined();
    expect(readGoogleConfig({})).toBeNull();
    expect(readGoogleConfig({ VITE_GOOGLE_CLIENT_ID: ' 42-x.apps.googleusercontent.com ' })).toEqual({ clientId: '42-x.apps.googleusercontent.com', apiKey: undefined, appId: '42' });
    expect(readGoogleConfig({ VITE_GOOGLE_CLIENT_ID: '42-x.apps.googleusercontent.com', VITE_GOOGLE_APP_ID: '7', VITE_GOOGLE_API_KEY: 'k' })).toMatchObject({ appId: '7', apiKey: 'k' });
  });
  it('the site allows Google sign-in and the Picker, and still blocks being framed', () => {
    const csp = (JSON.parse(readFileSync('vercel.json', 'utf8')).headers as { headers: { key: string; value: string }[] }[]).flatMap(h => h.headers).find(h => h.key === 'Content-Security-Policy')!.value;
    const dir = (n: string) => csp.split(';').map(s => s.trim()).find(s => s.startsWith(n + ' ')) ?? '';
    expect(dir('script-src')).toContain('https://accounts.google.com');
    expect(dir('script-src')).toContain('https://apis.google.com');
    expect(dir('frame-src')).toContain('https://docs.google.com');
    expect(csp).toContain("frame-ancestors 'none'");
  });
  it('no client secret or Google client JSON is in the source', () => {
    for (const f of ['src/cloud/google/config.ts', 'src/cloud/google/auth.ts', 'src/cloud/google/driveApi.ts', 'src/store/drive.ts', 'src/vite-env.d.ts']) {
      const text = readFileSync(f, 'utf8');
      expect(text).not.toMatch(/GOCSPX-|client_secret\s*[:=]|"installed"\s*:|"web"\s*:\s*\{/);
    }
  });
});
