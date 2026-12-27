// Google sign-in with the Google Identity Services token flow. The short-lived access token (about an
// hour, and only for the Drive files MeeBI opens or creates) is kept in this browser's storage until
// it runs out, so reloading the page or opening MeeBI again does not ask you to sign in again. It is
// never written into a workbook file. Disconnecting revokes it and removes it.
//
// In the desktop app Google does not accept the app's window as a sign-in origin, so sign-in goes
// through the person's own web browser instead (Google's flow for installed apps: a one-time code
// sent back to MeeBI on this computer only, protected with PKCE). The long-lived sign-in it returns
// stays inside the app, in Windows Credential Manager (encrypted by Windows for this user), and is
// used to renew the hour-long token quietly: no window, no click. See src-tauri/src/google.rs.

import { GIS_SRC, GOOGLE_SCOPES, readGoogleConfig } from './config';
import { loadScript } from './loader';

export const DRIVE_SCOPE = 'https://www.googleapis.com/auth/drive.file';

export type AuthErrorKind = 'not_configured' | 'load_failed' | 'popup_blocked' | 'popup_closed' | 'access_denied' | 'scope_denied' | 'expired' | 'timed_out' | 'offline' | 'unknown';

const MESSAGES: Record<AuthErrorKind, string> = {
  not_configured: 'Google Drive is not set up on this site yet (no Google client ID).',
  load_failed: "Couldn't load Google sign-in. Check your connection, or allow accounts.google.com in your blocker.",
  popup_blocked: 'Your browser blocked the Google sign-in window. Allow pop-ups for this site and try again.',
  popup_closed: 'The Google sign-in window was closed before you finished. If Google showed an error page, this site may not be listed in the OAuth client\'s authorised JavaScript origins.',
  access_denied: 'You chose not to give MeeBI access to Google Drive. Nothing was connected.',
  scope_denied: 'MeeBI needs permission to see and save the Drive files you choose with it. Connect again and tick the Google Drive box.',
  expired: 'Your Google session has expired. Connect again to keep working with Drive.',
  timed_out: "Google sign-in in your web browser wasn't finished in time. Try again, and finish signing in in the browser tab MeeBI opens.",
  offline: "Couldn't reach Google. Check your connection and try again.",
  unknown: 'Google sign-in failed. Try again in a moment.',
};

export class GoogleAuthError extends Error {
  constructor(public kind: AuthErrorKind, detail?: string) {
    super(detail ? `${MESSAGES[kind]} (${detail})` : MESSAGES[kind]);
    this.name = 'GoogleAuthError';
  }
}

/** Turns what Google's callbacks report into one of the error kinds above. */
export function authErrorFrom(raw: { type?: string; error?: string; error_description?: string } | undefined): GoogleAuthError {
  const t = raw?.type ?? raw?.error ?? '';
  if (t === 'popup_failed_to_open') return new GoogleAuthError('popup_blocked');
  if (t === 'popup_closed') return new GoogleAuthError('popup_closed');
  if (t === 'access_denied') return new GoogleAuthError('access_denied');
  if (t === 'invalid_client' || t === 'unauthorized_client' || t === 'invalid_request') return new GoogleAuthError('unknown', `${t}: check the OAuth client ID and authorised origins`);
  return new GoogleAuthError('unknown', raw?.error_description || t || undefined);
}

// ── the small part of Google Identity Services MeeBI uses ──────────────────────

export interface TokenResponse { access_token?: string; expires_in?: number | string; scope?: string; error?: string; error_description?: string }
interface TokenClient { requestAccessToken(o?: { prompt?: string; login_hint?: string }): void }
export interface Gis {
  accounts: {
    oauth2: {
      initTokenClient(cfg: { client_id: string; scope: string; include_granted_scopes?: boolean; callback: (r: TokenResponse) => void; error_callback?: (e: { type?: string; message?: string }) => void }): TokenClient;
      hasGrantedAllScopes(r: TokenResponse, ...scopes: string[]): boolean;
      revoke(token: string, done?: () => void): void;
    };
  };
}

export interface AccessToken { value: string; expiresAt: number; scope: string }

/**
 * Google sign-in done by the desktop app itself (src-tauri/src/google.rs). Errors arrive as
 * "kind: detail", where kind is one of the AuthErrorKind values.
 */
export interface NativeGoogle {
  clientId: string;
  /** Opens Google's sign-in in the web browser and waits for it to come back. */
  signIn(loginHint?: string): Promise<TokenResponse>;
  /** A fresh token from the sign-in kept by the app, or null when there is none (signed out). */
  refresh(): Promise<TokenResponse | null>;
  /** Revokes the kept sign-in with Google and removes it from the computer. */
  signOut(): Promise<void>;
}

export interface AuthDeps {
  clientId: () => string | undefined; loadGis: () => Promise<Gis>; now: () => number; store?: SessionStore;
  /** the desktop app's own Google sign-in, when MeeBI runs there */
  native?: () => NativeGoogle | null;
}

/** Reads the "kind: detail" errors of the desktop sign-in. */
export function nativeAuthError(e: unknown): GoogleAuthError {
  if (e instanceof GoogleAuthError) return e;
  const text = String((e as Error)?.message ?? e);
  const m = /^([a-z_]+):\s*(.*)$/s.exec(text);
  const kind = m?.[1] as AuthErrorKind | undefined;
  if (kind && kind in MESSAGES) return new GoogleAuthError(kind, m![2] || undefined);
  return new GoogleAuthError('unknown', text);
}

/** The desktop app's Google sign-in, when MeeBI runs there and the app was built with it (see src/desktop.ts). */
export const desktopGoogle = (): NativeGoogle | null =>
  (typeof window !== 'undefined' ? (window as unknown as { meebiDesktop?: { google?: NativeGoogle } }).meebiDesktop?.google : undefined) ?? null;

/** Where the session is kept between visits (localStorage on the website). */
export interface SessionStore { read(): string | null; write(v: string | null): void }

const SESSION_KEY = 'meebi.googleSession';
const localSession: SessionStore = {
  read: () => { try { return localStorage.getItem(SESSION_KEY); } catch { return null; } },
  write: v => { try { if (v === null) localStorage.removeItem(SESSION_KEY); else localStorage.setItem(SESSION_KEY, v); } catch { /* storage blocked: sign-in lasts this visit */ } },
};

/** What is kept of a sign-in: the token and when it runs out, and whose account it is. */
export interface SavedSession { token?: AccessToken; email?: string; name?: string; picture?: string }

const defaultDeps: AuthDeps = {
  clientId: () => readGoogleConfig()?.clientId,
  loadGis: async () => {
    await loadScript(GIS_SRC);
    const g = (window as unknown as { google?: Gis }).google;
    if (!g?.accounts?.oauth2) throw new GoogleAuthError('load_failed');
    return g;
  },
  now: () => Date.now(),
  store: localSession,
  native: desktopGoogle,
};

/** A token this close to expiry is treated as expired, so a save never starts with one about to lapse. */
const EARLY_MS = 60_000;

export function createGoogleAuth(deps: AuthDeps = defaultDeps) {
  let gis: Gis | null = null;
  let client: TokenClient | null = null;
  const store = deps.store;
  const readSaved = (): SavedSession => { try { return JSON.parse(store?.read() ?? '{}') as SavedSession; } catch { return {}; } };
  const writeSaved = (p: SavedSession | null) => store?.write(p ? JSON.stringify(p) : null);
  // a sign-in from an earlier visit that has not run out yet
  let token: AccessToken | null = (() => { const t = readSaved().token; return t && t.value && t.expiresAt - EARLY_MS > deps.now() ? t : null; })();
  let waiting: { resolve: (t: AccessToken) => void; reject: (e: Error) => void } | null = null;

  const settle = (fn: (w: NonNullable<typeof waiting>) => void) => { const w = waiting; waiting = null; if (w) fn(w); };
  const native = () => deps.native?.() ?? null;
  /** On the web: fresh tokens from MeeBuilds, which keeps the Drive consent given once at sign-in (see meegroupDrive.ts). */
  let quiet: (() => Promise<TokenResponse | null>) | null = null;

  /** Keeps a token Google handed over (already checked for the Drive permission). */
  function accept(r: TokenResponse): AccessToken {
    token = { value: r.access_token!, expiresAt: deps.now() + Number(r.expires_in ?? 3599) * 1000, scope: r.scope ?? '' };
    writeSaved({ ...readSaved(), token });
    return token;
  }
  /** The desktop app checks the scopes itself; this is a second look at what came back. */
  function acceptNative(r: TokenResponse): AccessToken {
    if (r.error || !r.access_token) throw authErrorFrom(r);
    if (r.scope && !r.scope.split(' ').includes(DRIVE_SCOPE)) throw new GoogleAuthError('scope_denied');
    return accept(r);
  }

  async function ensureClient(): Promise<TokenClient> {
    if (client) return client;
    const clientId = deps.clientId();
    if (!clientId) throw new GoogleAuthError('not_configured');
    try { gis = await deps.loadGis(); }
    catch (e) { throw e instanceof GoogleAuthError ? e : new GoogleAuthError('load_failed'); }
    client = gis.accounts.oauth2.initTokenClient({
      client_id: clientId,
      scope: GOOGLE_SCOPES.join(' '),
      // only the scopes above, never ones granted to other apps of the same project
      include_granted_scopes: false,
      callback: r => {
        if (r.error || !r.access_token) { settle(w => w.reject(authErrorFrom(r))); return; }
        if (!gis!.accounts.oauth2.hasGrantedAllScopes(r, DRIVE_SCOPE)) { settle(w => w.reject(new GoogleAuthError('scope_denied'))); return; }
        const t = accept(r);
        settle(w => w.resolve(t));
      },
      error_callback: e => settle(w => w.reject(authErrorFrom(e))),
    });
    return client;
  }

  return {
    /** Opens Google's consent window. Call it from a click so the browser allows the pop-up. */
    async connect(opts: { prompt?: '' | 'consent' | 'select_account'; loginHint?: string } = {}): Promise<AccessToken> {
      const n = native();
      if (n) {
        // a kept sign-in renews without opening the browser at all
        if (await this.renew().catch(() => false)) return token!;
        try { return acceptNative(await n.signIn(opts.loginHint)); }
        catch (e) { throw nativeAuthError(e); }
      }
      const c = await ensureClient();
      if (waiting) waiting.reject(new GoogleAuthError('popup_closed'));
      return new Promise<AccessToken>((resolve, reject) => {
        waiting = { resolve, reject };
        try { c.requestAccessToken({ prompt: opts.prompt ?? '', ...(opts.loginHint ? { login_hint: opts.loginHint } : {}) }); }
        catch (e) { settle(w => w.reject(authErrorFrom({ error: (e as Error).message }))); }
      });
    },
    /** The current token, or an "expired" error when there is none or it is about to lapse. */
    token(): string {
      if (!token) throw new GoogleAuthError('expired');
      if (token.expiresAt - EARLY_MS <= deps.now()) { token = null; throw new GoogleAuthError('expired'); }
      return token.value;
    },
    hasToken(): boolean { return !!token && token.expiresAt - EARLY_MS > deps.now(); },
    /** True where a run-out token can be renewed with no click at all (the desktop app). */
    canRenewQuietly(): boolean { return !!native() || !!quiet; },
    /** Where the website gets a new token with no click (MeeBuilds). */
    setQuietSource(fn: (() => Promise<TokenResponse | null>) | null) { quiet = fn; },
    /**
     * Renews the token with no window and no click (the desktop app's kept sign-in, or MeeBuilds on the web). False when there is no kept
     * sign-in; throws when Google could not be reached.
     */
    async renew(): Promise<boolean> {
      const n = native();
      let r: TokenResponse | null;
      if (!n) {
        if (!quiet) return false;
        try { r = await quiet(); } catch (e) { throw nativeAuthError(e); }
        if (!r) return false;
        acceptNative(r);
        return true;
      }
      try { r = await n.refresh(); } catch (e) { throw nativeAuthError(e); }
      if (!r) return false;
      acceptNative(r);
      return true;
    },
    /** Forget the token (Drive answered 401, for example). Who was signed in is still remembered, to sign in again quietly. */
    drop() { token = null; const p = readSaved(); delete p.token; writeSaved(p); },
    /** The account signed in on an earlier visit (kept so it can sign in again without asking which account). */
    savedAccount(): Omit<SavedSession, 'token'> | null { const { token: _t, ...rest } = readSaved(); void _t; return rest.email ? rest : null; },
    rememberAccount(a: { email?: string; name?: string; picture?: string }) { writeSaved({ ...readSaved(), email: a.email, name: a.name, picture: a.picture }); },
    /** When the current token runs out (0 when there is none). */
    expiresAt(): number { return token?.expiresAt ?? 0; },
    /** Disconnect: tells Google to revoke MeeBI's access, then forgets the token. */
    async revoke(): Promise<void> {
      const t = token?.value;
      token = null;
      writeSaved(null);
      const n = native();
      if (n) { await n.signOut().catch(() => undefined); return; }
      if (!t) return;
      if (!gis) { try { gis = await deps.loadGis(); } catch { return; } }
      await new Promise<void>(res => { try { gis!.accounts.oauth2.revoke(t, () => res()); } catch { res(); } setTimeout(res, 5000); });
    },
  };
}

export type GoogleAuth = ReturnType<typeof createGoogleAuth>;

/** The app's one sign-in. */
export const googleAuth = createGoogleAuth();
