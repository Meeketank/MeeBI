// Sign in to MeeBI with the MeeBuilds account (Firebase Authentication, Google sign-in), the one account
// shared by every MeeBuilds Application, MeeForms included. Because both apps share one Firebase project, a person gets the same user id in both,
// and the profile details they confirm in one app (name, phone, organisation, role) show in the other.
//
// What lives where:
//  - Firebase keeps the account only: the Google login and, in Firestore users/{uid}, the profile
//    details above. Nothing from a workbook is ever sent there.
//  - Workbooks stay on this device, or in the person's own Google Drive when they connect it. Signing
//    in here does not connect Drive and does not change how saving works.
//
// Firebase's code is loaded only when it is needed (a click on Sign in, or a visit after signing in
// before), so MeeBI starts just as fast for people who never sign in.

import { create } from 'zustand';
import { PROFILE_COLLECTION, readFirebaseConfig, meeFormsUrl } from './config';

/** Firebase's answers when the signed-in user no longer exists (deleted from another MeeBuilds Application) or was turned off. */
const GONE = ['auth/user-not-found', 'auth/user-disabled', 'auth/user-token-expired'];

export interface AuthUser { uid: string; email: string; name: string; picture: string | null }
/** The shared profile document users/{uid}, as MeeForms writes it. */
export interface ProfileDoc { displayName?: string | null; email?: string | null; phone?: string | null; organization?: string | null; jobTitle?: string | null; updatedBy?: string; banned?: boolean }

export const BANNED_MESSAGE = 'Your account has been banned from MeeBuilds due to a violation.';
/** A banned MeeBuilds account, as MeeSite (or an admin) marks it on the shared profile: banned = true, the name "banned",
 *  or a phone number that is all zeros ("00000", "+91 0000"). The same test runs in MeeForms and MeeSite. */
export function isBannedProfile(p: { banned?: unknown; displayName?: unknown; phone?: unknown } | null | undefined): boolean {
  if (!p) return false;
  if (p.banned === true) return true;
  if (typeof p.displayName === 'string' && p.displayName.trim().toLowerCase() === 'banned') return true;
  if (typeof p.phone === 'string') {
    const digits = p.phone.trim().replace(/^\+\d{1,4}[\s-]+/, '').replace(/\D/g, '');
    if (digits.length >= 4 && /^0+$/.test(digits)) return true;
  }
  return false;
}
export interface ProfileDetails { name: string; phone: string; organization: string; jobTitle: string }
export interface Account extends AuthUser { phone: string; organization: string; jobTitle: string }

export interface AccountBackend {
  /** Opens Google's window (call from a click). */
  signInWithGoogle(): Promise<AuthUser>;
  signOut(): Promise<void>;
  /** Reports the signed-in user now and whenever it changes (a sign-in kept from an earlier visit comes back here).
   *  `disabled` says the Firebase user was turned off (how a ban looks in Firebase itself). */
  onChange(cb: (u: AuthUser | null, why?: 'disabled') => void): () => void;
  /** Follows the shared profile live, so a ban made in another MeeBuilds Application takes effect at once. */
  watchProfile?(uid: string, cb: (p: ProfileDoc | null) => void): () => void;
  /** null when the person has no profile yet; throws when Firestore can't be reached or isn't set up. */
  readProfile(uid: string): Promise<ProfileDoc | null>;
  writeProfile(uid: string, doc: ProfileDoc): Promise<void>;
  setDisplayName(name: string): Promise<void>;
  /** A fresh Google sign-in as this person (needed before deleting the account). Returns a Firebase ID token issued just now. */
  confirmWithGoogle(email: string): Promise<string>;
  /** Asks the MeeBuilds server (on MeeForms) to delete the whole account. Throws with a readable message. */
  deleteOnServer(idToken: string, confirmEmail: string): Promise<void>;
  /** A Firebase ID token for whoever is signed in now, or null when no one is (used to get Drive tokens from MeeBuilds). */
  idToken?(): Promise<string | null>;
}

const ERRORS: Record<string, string> = {
  'auth/popup-blocked': 'Your browser blocked the Google sign-in window. Allow pop-ups for this site and try again.',
  'auth/popup-closed-by-user': 'The Google sign-in window was closed before you finished.',
  'auth/cancelled-popup-request': 'Google sign-in was cancelled. Nothing was changed.',
  'auth/unauthorized-domain': 'This website address is not allowed for MeeBuilds sign-in yet. Add it in Firebase under Authentication, Settings, Authorized domains.',
  'auth/network-request-failed': "Couldn't reach Google. Check your connection and try again.",
  'auth/operation-not-allowed': 'Google sign-in is not turned on in Firebase yet (Authentication, Sign-in method, Google).',
  'auth/internal-error': 'Google sign-in failed. Try again in a moment.',
  'auth/user-mismatch': 'Choose the same Google account you are signed in with.',
};
export const signInMessage = (e: unknown): string => {
  const code = (e as { code?: string })?.code;
  return (code && ERRORS[code]) || (e as Error)?.message || 'Google sign-in failed. Try again.';
};
/** A closed or cancelled window is the person's choice, not an error worth a red message. */
export const isCancel = (e: unknown) => ['auth/popup-closed-by-user', 'auth/cancelled-popup-request'].includes((e as { code?: string })?.code ?? '');

/** The real backend: Firebase's own code, loaded on first use. */
export function firebaseBackend(): AccountBackend {
  let loaded: Promise<{ auth: import('firebase/auth').Auth; A: typeof import('firebase/auth'); app: import('firebase/app').FirebaseApp }> | null = null;
  const load = () => loaded ??= (async () => {
    const [{ initializeApp, getApps }, A] = await Promise.all([import('firebase/app'), import('firebase/auth')]);
    const app = getApps()[0] ?? initializeApp(readFirebaseConfig());
    return { auth: A.getAuth(app), A, app };
  })().catch(e => { loaded = null; throw e; });
  const store = async () => {
    const [{ app }, F] = await Promise.all([load(), import('firebase/firestore')]);
    return { db: F.getFirestore(app), F };
  };
  const toUser = (u: import('firebase/auth').User): AuthUser => ({ uid: u.uid, email: u.email ?? '', name: u.displayName ?? '', picture: u.photoURL });
  return {
    async signInWithGoogle() {
      const { auth, A } = await load();
      const provider = new A.GoogleAuthProvider();
      provider.setCustomParameters({ prompt: 'select_account' });
      const r = await A.signInWithPopup(auth, provider);
      return toUser(r.user);
    },
    async signOut() { const { auth, A } = await load(); await A.signOut(auth); },
    onChange(cb) {
      let off: (() => void) | null = null, stopped = false;
      load().then(({ auth, A }) => {
        if (stopped) return;
        off = A.onAuthStateChanged(auth, u => {
          cb(u ? toUser(u) : null);
          // a sign-in kept from an earlier visit may belong to a MeeBuilds account deleted since (from MeeForms, say): check with Firebase
          if (u) u.reload().catch((e: { code?: string }) => {
            if (e?.code === 'auth/user-disabled') cb(null, 'disabled');
            if (GONE.includes(e?.code ?? '')) void A.signOut(auth);
          });
        });
      }).catch(() => cb(null));
      return () => { stopped = true; off?.(); };
    },
    async readProfile(uid) {
      const { db, F } = await store();
      const s = await F.getDoc(F.doc(db, PROFILE_COLLECTION, uid));
      return s.exists() ? (s.data() as ProfileDoc) : null;
    },
    watchProfile(uid, cb) {
      let off: (() => void) | null = null, stopped = false;
      store().then(({ db, F }) => {
        if (stopped) return;
        off = F.onSnapshot(F.doc(db, PROFILE_COLLECTION, uid), s => cb(s.exists() ? (s.data() as ProfileDoc) : null), () => { /* rules or network: not a ban */ });
      }).catch(() => undefined);
      return () => { stopped = true; off?.(); };
    },
    async writeProfile(uid, doc) {
      const { db, F } = await store();
      await F.setDoc(F.doc(db, PROFILE_COLLECTION, uid), { ...doc, updatedAt: F.serverTimestamp() }, { merge: true });
    },
    async setDisplayName(name) {
      const { auth, A } = await load();
      if (auth.currentUser) await A.updateProfile(auth.currentUser, { displayName: name });
    },
    async confirmWithGoogle(email) {
      const { auth, A } = await load();
      const provider = new A.GoogleAuthProvider();
      provider.setCustomParameters({ prompt: 'select_account', login_hint: email });
      const cur = auth.currentUser;
      const r = cur ? await A.reauthenticateWithPopup(cur, provider) : await A.signInWithPopup(auth, provider);
      if ((r.user.email ?? '').toLowerCase() !== email.toLowerCase()) throw new Error(`Choose ${email} in the Google window to confirm.`);
      return r.user.getIdToken(true);
    },
    async idToken() {
      const { auth } = await load();
      await (auth as unknown as { authStateReady?: () => Promise<void> }).authStateReady?.();
      return auth.currentUser ? auth.currentUser.getIdToken() : null;
    },
    async deleteOnServer(idToken, confirmEmail) {
      let r: Response;
      try {
        r = await fetch(`${meeFormsUrl()}/api/meegroup/delete-account`, { method: 'POST', headers: { 'content-type': 'application/json' }, body: JSON.stringify({ idToken, confirmEmail }), credentials: 'omit' });
      } catch { throw new Error("Couldn't reach MeeBuilds. Check your connection and try again. Nothing was deleted."); }
      const j = await r.json().catch(() => ({})) as { error?: string };
      if (!r.ok) throw new Error(j.error || `MeeBuilds could not delete the account (error ${r.status}). Try again in a minute.`);
    },
  };
}

// ── what this browser remembers between visits ─────────────────────────────────
// Only who signed in (to show their name at once, and to know Firebase is worth loading). Firebase keeps
// its own sign-in in this browser's storage; signing out removes both.

const HINT_KEY = 'meebi.meeketAccount'; // key names kept from before the MeeBuilds name, so existing sign-ins carry over
const WELCOMED_KEY = 'meebi.meeketWelcomed';
const BANNED_KEY = 'meegroup.banned'; // in this tab's sessionStorage: the ban notice stays up for the rest of the tab, reload included
export interface KeyStore { get(k: string): string | null; set(k: string, v: string | null): void }
const local: KeyStore = {
  get: k => { try { return localStorage.getItem(k); } catch { return null; } },
  set: (k, v) => { try { if (v === null) localStorage.removeItem(k); else localStorage.setItem(k, v); } catch { /* storage blocked */ } },
};
const tab: KeyStore = {
  get: k => { try { return sessionStorage.getItem(k); } catch { return null; } },
  set: (k, v) => { try { if (v === null) sessionStorage.removeItem(k); else sessionStorage.setItem(k, v); } catch { /* storage blocked */ } },
};

/** Merges the sign-in and the shared profile into what MeeBI shows. The profile wins, so a name set in MeeForms shows here too. */
export function mergeAccount(u: AuthUser, p: ProfileDoc | null): Account {
  return {
    ...u,
    email: u.email || p?.email || '',
    name: p?.displayName?.trim() || u.name || (u.email ? u.email.split('@')[0] : ''),
    phone: p?.phone ?? '', organization: p?.organization ?? '', jobTitle: p?.jobTitle ?? '',
  };
}

export type AccountStatus = 'off' | 'restoring' | 'signingIn' | 'signedIn';
export interface AccountState {
  status: AccountStatus;
  user?: Account;
  /** 'shared': details came from (or were saved to) the shared profile; 'unavailable': Firestore could not be reached, so only the Google name shows */
  profile: 'none' | 'shared' | 'unavailable';
  /** first sign-in with no shared profile yet: ask once for the details */
  needsProfile: boolean;
  /** the MeeBuilds account is banned: it was signed out, and a notice that can't be closed covers MeeBI */
  banned: boolean;
  error?: string;
}

export function createAccount(backend: () => AccountBackend = firebaseBackend, keys: KeyStore = local, tabKeys: KeyStore = tab) {
  let be: AccountBackend | null = null;
  const b = () => be ??= backend();
  const hint = (() => { try { return JSON.parse(keys.get(HINT_KEY) ?? 'null') as AuthUser | null; } catch { return null; } })();
  const useAccount = create<AccountState>(() => ({
    status: hint ? 'restoring' : 'off',
    user: hint ? mergeAccount(hint, null) : undefined,
    profile: 'none', needsProfile: false,
    banned: tabKeys.get(BANNED_KEY) === '1',
  }));
  const set = useAccount.setState, get = useAccount.getState;
  let unsub: (() => void) | null = null;
  let unwatchProfile: (() => void) | null = null;

  /** A banned account can't be used anywhere: sign it out here and in Firebase, and keep the notice up. */
  function ban() {
    unwatchProfile?.(); unwatchProfile = null;
    keys.set(HINT_KEY, null); keys.set(WELCOMED_KEY, null); tabKeys.set(BANNED_KEY, '1');
    set({ status: 'off', user: undefined, profile: 'none', needsProfile: false, error: undefined, banned: true });
    void b().signOut().catch(() => undefined);
  }
  function followProfile(uid: string) {
    unwatchProfile?.();
    unwatchProfile = b().watchProfile?.(uid, p => {
      const u = get().user;
      if (!u || u.uid !== uid) return;
      if (isBannedProfile(p)) { ban(); return; }
      // a change made in another MeeBuilds Application shows here at once
      if (p) { const m = mergeAccount(u, p); if (m.name !== u.name || m.phone !== u.phone || m.organization !== u.organization || m.jobTitle !== u.jobTitle) set({ user: m }); }
    }) ?? null;
  }

  async function loadProfile(u: AuthUser): Promise<boolean> {
    keys.set(HINT_KEY, JSON.stringify(u));
    let p: ProfileDoc | null = null, profile: AccountState['profile'] = 'shared';
    try { p = await b().readProfile(u.uid); } catch { profile = 'unavailable'; }
    if (isBannedProfile(p)) { ban(); return false; }
    if (get().status === 'off') return false; // signed out meanwhile
    const welcomed = keys.get(WELCOMED_KEY) === u.uid;
    set({ status: 'signedIn', user: mergeAccount(u, p), profile, error: undefined, needsProfile: profile === 'shared' && !p && !welcomed });
    followProfile(u.uid);
    return true;
  }

  function watch() {
    if (unsub) return;
    unsub = b().onChange((u, why) => {
      if (why === 'disabled') { ban(); return; }
      if (u) { const s = get(); if (s.status !== 'signingIn' && !(s.status === 'signedIn' && s.user?.uid === u.uid)) void loadProfile(u); }
      else if (get().status !== 'signingIn') { unwatchProfile?.(); unwatchProfile = null; keys.set(HINT_KEY, null); set({ status: 'off', user: undefined, profile: 'none', needsProfile: false }); }
    });
  }

  return {
    useAccount,
    /** Picks up a sign-in from an earlier visit. Does nothing (and loads nothing) for someone who never signed in. */
    start() { if (hint) watch(); },
    /** A Firebase ID token for the signed-in MeeBuilds account, or null when no one is signed in. */
    async idToken(): Promise<string | null> {
      if (get().status === 'off' || get().banned) return null;
      try { return (await b().idToken?.()) ?? null; } catch { return null; }
    },
    async signIn(): Promise<boolean> {
      const before = get();
      set({ status: 'signingIn', error: undefined });
      try {
        const u = await b().signInWithGoogle();
        if (!(await loadProfile(u))) return false;
        watch();
        return true;
      } catch (e) {
        set({ ...before, status: before.user ? before.status : 'off', error: isCancel(e) ? undefined : signInMessage(e) });
        return false;
      }
    },
    async signOut() {
      unwatchProfile?.(); unwatchProfile = null;
      keys.set(HINT_KEY, null);
      set({ status: 'off', user: undefined, profile: 'none', needsProfile: false, error: undefined });
      await b().signOut().catch(() => undefined);
    },
    /** Saves the details to the shared MeeBuilds profile, so MeeForms and every other MeeBuilds Application show the same. */
    async saveProfile(d: ProfileDetails): Promise<{ shared: boolean }> {
      const u = get().user; if (!u) throw new Error('Sign in first.');
      const clean = { name: d.name.trim(), phone: d.phone.trim(), organization: d.organization.trim(), jobTitle: d.jobTitle.trim() };
      if (!clean.name) throw new Error('Enter your name.');
      await b().setDisplayName(clean.name).catch(() => undefined);
      let shared = true;
      try {
        await b().writeProfile(u.uid, { displayName: clean.name, email: u.email || null, phone: clean.phone || null, organization: clean.organization || null, jobTitle: clean.jobTitle || null, updatedBy: 'meebi' });
      } catch { shared = false; }
      keys.set(WELCOMED_KEY, u.uid);
      keys.set(HINT_KEY, JSON.stringify({ uid: u.uid, email: u.email, name: clean.name, picture: u.picture }));
      set({ user: { ...u, ...clean }, needsProfile: false, profile: shared ? 'shared' : get().profile });
      return { shared };
    },
    /** Deletes the whole MeeBuilds account (the same one in MeeForms and every MeeBuilds Application) after a fresh Google sign-in.
     *  Everything MeeBuilds holds goes; files in the person's own Drive and on this device stay. */
    async deleteAccount(confirmEmail: string): Promise<void> {
      const u = get().user; if (!u) throw new Error('Sign in first.');
      if (confirmEmail.trim().toLowerCase() !== u.email.toLowerCase()) throw new Error(`Type ${u.email} exactly to confirm.`);
      let token: string;
      try { token = await b().confirmWithGoogle(u.email); }
      catch (e) { throw new Error(isCancel(e) ? 'Google sign-in was closed, so nothing was deleted.' : signInMessage(e)); }
      await b().deleteOnServer(token, confirmEmail.trim());
      keys.set(HINT_KEY, null); keys.set(WELCOMED_KEY, null);
      set({ status: 'off', user: undefined, profile: 'none', needsProfile: false, error: undefined });
      await b().signOut().catch(() => undefined);
    },
    /** "Not now" on the welcome dialog: don't ask again in this browser. */
    skipProfile() { const u = get().user; if (u) keys.set(WELCOMED_KEY, u.uid); set({ needsProfile: false }); },
    clearError() { set({ error: undefined }); },
  };
}

export const account = createAccount();
export const useAccount = account.useAccount;
/** The MeeBuilds account's email, so connecting Google Drive can offer the same Google account first. */
export const accountEmail = () => account.useAccount.getState().user?.email || undefined;
