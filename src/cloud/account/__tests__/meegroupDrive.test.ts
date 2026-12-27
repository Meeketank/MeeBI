import { describe, expect, it, vi } from 'vitest';
import { linkMeeGroupDrive, meeGroupDriveToken } from '../meegroupDrive';
import { createGoogleAuth, DRIVE_SCOPE } from '../../google/auth';

const res = (status: number, body: unknown) => new Response(JSON.stringify(body), { status, headers: { 'content-type': 'application/json' } });
const memTab = () => { const m = new Map<string, string>(); return { getItem: (k: string) => m.get(k) ?? null, setItem: (k: string, v: string) => void m.set(k, v) } as unknown as Storage; };

describe('Drive kept linked by MeeBuilds', () => {
  it('gets a fresh Drive token for the signed-in account, and nothing when no one is signed in or Drive is not linked', async () => {
    const fetch = vi.fn(async () => res(200, { token: 'ya29.x', expiresIn: 3000 }));
    expect(await meeGroupDriveToken({ idToken: async () => 'id', fetch, base: () => 'https://mf' })).toEqual({ access_token: 'ya29.x', expires_in: 3000, scope: DRIVE_SCOPE });
    expect(fetch).toHaveBeenCalledWith('https://mf/api/meegroup/drive-token', expect.objectContaining({ method: 'POST', body: JSON.stringify({ idToken: 'id' }) }));
    expect(await meeGroupDriveToken({ idToken: async () => null, fetch })).toBeNull();
    expect(await meeGroupDriveToken({ idToken: async () => 'id', fetch: async () => res(409, { needsLink: true }) })).toBeNull();
    await expect(meeGroupDriveToken({ idToken: async () => 'id', fetch: async () => res(502, {}) })).rejects.toThrow(/^offline/);
  });

  it('renews the web sign-in with no click once MeeBuilds has the consent', async () => {
    const store = { v: null as string | null, read() { return this.v; }, write(x: string | null) { this.v = x; } };
    const auth = createGoogleAuth({ clientId: () => 'c', loadGis: async () => { throw new Error('no window'); }, now: () => 1_000_000, store, native: () => null });
    expect(auth.canRenewQuietly()).toBe(false);
    auth.setQuietSource(async () => ({ access_token: 'fresh', expires_in: 3000, scope: DRIVE_SCOPE }));
    expect(auth.canRenewQuietly()).toBe(true);
    expect(await auth.renew()).toBe(true);
    expect(auth.token()).toBe('fresh');
    auth.setQuietSource(async () => null);
    auth.drop();
    expect(await auth.renew()).toBe(false);
  });

  it('sends someone without Drive linked to the one consent screen, once per visit', async () => {
    const tab = memTab(), go = vi.fn();
    const fetch = vi.fn(async (url: string) => (url.endsWith('drive-token') ? res(409, { needsLink: true }) : res(200, { url: 'https://accounts.google.com/o/oauth2/v2/auth?x' })));
    const d = { idToken: async () => 'id', fetch: fetch as unknown as typeof globalThis.fetch, base: () => 'https://mf', here: () => 'https://meebi.meeket.in/?drive=denied', go, tab };
    expect(await linkMeeGroupDrive(d)).toBe(true);
    expect(go).toHaveBeenCalledWith('https://accounts.google.com/o/oauth2/v2/auth?x');
    expect(JSON.parse((fetch.mock.calls[1] as unknown as [string, { body: string }])[1].body).ret).toBe('https://meebi.meeket.in/');
    expect(await linkMeeGroupDrive(d)).toBe(false);
    expect(go).toHaveBeenCalledTimes(1);
  });

  it('does nothing when Drive is already linked', async () => {
    const go = vi.fn();
    expect(await linkMeeGroupDrive({ idToken: async () => 'id', fetch: async () => res(200, { token: 't' }), go, tab: memTab() })).toBe(false);
    expect(go).not.toHaveBeenCalled();
  });
  it('refuses to leave for a non-https address from the server', async () => {
    const go = vi.fn();
    const fetch = (async (u: string) => (String(u).endsWith('drive-token') ? res(409, {}) : res(200, { url: 'javascript:alert(1)' }))) as unknown as typeof globalThis.fetch;
    expect(await linkMeeGroupDrive({ idToken: async () => 'id', fetch, base: () => 'https://mf', here: () => 'https://x/', go, tab: memTab() })).toBe(false);
    expect(go).not.toHaveBeenCalled();
  });
});
