import { describe, it, expect, vi } from 'vitest';
import { createGoogleAuth, authErrorFrom, GoogleAuthError, DRIVE_SCOPE, type Gis, type TokenResponse } from '../auth';
import { GOOGLE_SCOPES } from '../config';

/** A stand-in for Google Identity Services: the test decides what the consent window answers. */
function fakeGis(answer: (cb: (r: TokenResponse) => void, err: (e: { type?: string }) => void) => void, granted = true) {
  const revoke = vi.fn((_t: string, done?: () => void) => done?.());
  let cfg: { scope: string; include_granted_scopes?: boolean } | undefined;
  const gis: Gis = {
    accounts: {
      oauth2: {
        initTokenClient: c => { cfg = c; return { requestAccessToken: () => answer(c.callback, c.error_callback!) }; },
        hasGrantedAllScopes: () => granted,
        revoke,
      },
    },
  };
  return { gis, revoke, cfg: () => cfg };
}

const deps = (gis: Gis, now = () => 1_000_000, clientId: string | undefined = '123-abc.apps.googleusercontent.com') => ({ clientId: () => clientId, loadGis: async () => gis, now });

describe('Google sign-in (token flow)', () => {
  it('asks only for openid, email, profile and drive.file, without other granted scopes', async () => {
    const f = fakeGis(cb => cb({ access_token: 'tok', expires_in: 3600, scope: GOOGLE_SCOPES.join(' ') }));
    const auth = createGoogleAuth(deps(f.gis));
    await auth.connect();
    expect(f.cfg()!.scope.split(' ').sort()).toEqual(['email', 'https://www.googleapis.com/auth/drive.file', 'openid', 'profile']);
    expect(f.cfg()!.include_granted_scopes).toBe(false);
    expect(auth.token()).toBe('tok');
  });

  it('is not loaded until connect is called, and needs a client ID', async () => {
    const load = vi.fn();
    createGoogleAuth({ clientId: () => 'x', loadGis: load, now: () => 0 });
    expect(load).not.toHaveBeenCalled();
    const auth = createGoogleAuth({ clientId: () => undefined, loadGis: async () => fakeGis(() => undefined).gis, now: () => 0 });
    await expect(auth.connect()).rejects.toMatchObject({ kind: 'not_configured' });
  });

  it('reports a script that will not load', async () => {
    const auth = createGoogleAuth({ clientId: () => 'x', loadGis: async () => { throw new Error('blocked'); }, now: () => 0 });
    await expect(auth.connect()).rejects.toMatchObject({ kind: 'load_failed' });
  });

  it('turns denial, closed and blocked windows into clear errors', async () => {
    for (const [answer, kind] of [
      [(cb: (r: TokenResponse) => void) => cb({ error: 'access_denied' }), 'access_denied'],
      [(_: unknown, err: (e: { type?: string }) => void) => err({ type: 'popup_closed' }), 'popup_closed'],
      [(_: unknown, err: (e: { type?: string }) => void) => err({ type: 'popup_failed_to_open' }), 'popup_blocked'],
    ] as const) {
      const auth = createGoogleAuth(deps(fakeGis(answer as never).gis));
      const e = await auth.connect().catch(x => x);
      expect(e).toBeInstanceOf(GoogleAuthError);
      expect(e.kind).toBe(kind);
      expect(e.message.length).toBeGreaterThan(20);
      expect(auth.hasToken()).toBe(false);
    }
  });

  it('refuses a token when the Drive box was unticked on the consent screen', async () => {
    const auth = createGoogleAuth(deps(fakeGis(cb => cb({ access_token: 't', expires_in: 3600 }), false).gis));
    await expect(auth.connect()).rejects.toMatchObject({ kind: 'scope_denied' });
    expect(auth.hasToken()).toBe(false);
  });

  it('treats a token as expired a minute early, and forgets it', async () => {
    let now = 0;
    const auth = createGoogleAuth(deps(fakeGis(cb => cb({ access_token: 't', expires_in: 3600 })).gis, () => now));
    await auth.connect();
    now = 3540_000 - 1;
    expect(auth.token()).toBe('t');
    now = 3540_000;
    expect(() => auth.token()).toThrow(GoogleAuthError);
    expect(auth.hasToken()).toBe(false);
  });

  it('revokes with Google on disconnect and keeps nothing', async () => {
    const f = fakeGis(cb => cb({ access_token: 'tok', expires_in: 3600 }));
    const auth = createGoogleAuth(deps(f.gis));
    await auth.connect();
    await auth.revoke();
    expect(f.revoke).toHaveBeenCalledWith('tok', expect.any(Function));
    expect(() => auth.token()).toThrow(/expired/);
  });

  it('never writes the token to browser storage', async () => {
    const store: Record<string, string> = {};
    const ls = { setItem: vi.fn((k: string, v: string) => { store[k] = v; }), getItem: (k: string) => store[k] ?? null, removeItem: vi.fn() };
    vi.stubGlobal('localStorage', ls);
    vi.stubGlobal('sessionStorage', ls);
    const auth = createGoogleAuth(deps(fakeGis(cb => cb({ access_token: 'secret-token', expires_in: 3600 })).gis));
    await auth.connect();
    auth.token();
    expect(ls.setItem).not.toHaveBeenCalled();
    vi.unstubAllGlobals();
  });

  it('maps raw error names', () => {
    expect(authErrorFrom({ type: 'popup_failed_to_open' }).kind).toBe('popup_blocked');
    expect(authErrorFrom({ error: 'invalid_client' }).message).toMatch(/client ID/);
    expect(authErrorFrom(undefined).kind).toBe('unknown');
    expect(DRIVE_SCOPE).toBe('https://www.googleapis.com/auth/drive.file');
  });
});
