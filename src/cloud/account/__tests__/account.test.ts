import { describe, it, expect, vi } from 'vitest';
import { createAccount, mergeAccount, signInMessage, isBannedProfile, type AccountBackend, type AuthUser, type KeyStore, type ProfileDoc } from '../account';
import { readFirebaseConfig, meeFormsUrl } from '../config';

const me: AuthUser = { uid: 'u1', email: 'asha@example.com', name: 'Asha G', picture: null };

function fakeKeys(init: Record<string, string> = {}): KeyStore & { data: Record<string, string> } {
  const data = { ...init };
  return { data, get: k => data[k] ?? null, set: (k, v) => { if (v === null) delete data[k]; else data[k] = v; } };
}
function fakeBackend(profiles: Record<string, ProfileDoc | null> = {}, opts: { firestoreDown?: boolean; serverError?: string; googleCancel?: boolean } = {}) {
  let listener: ((u: AuthUser | null, why?: 'disabled') => void) | null = null;
  let profileCb: ((p: ProfileDoc | null) => void) | null = null;
  const be: AccountBackend & { writes: [string, ProfileDoc][]; deleted: [string, string][]; emit(u: AuthUser | null, why?: 'disabled'): void; pushProfile(p: ProfileDoc | null): void; watching(): boolean } = {
    writes: [], deleted: [],
    emit: (u, why) => listener?.(u, why),
    pushProfile: p => profileCb?.(p),
    watching: () => !!profileCb,
    watchProfile: (_uid, cb) => { profileCb = cb; return () => { profileCb = null; }; },
    signInWithGoogle: vi.fn(async () => me),
    signOut: vi.fn(async () => undefined),
    onChange: cb => { listener = cb; return () => { listener = null; }; },
    readProfile: async uid => { if (opts.firestoreDown) throw new Error('permission-denied'); return profiles[uid] ?? null; },
    writeProfile: async (uid, doc) => { if (opts.firestoreDown) throw new Error('permission-denied'); be.writes.push([uid, doc]); profiles[uid] = { ...profiles[uid], ...doc }; },
    setDisplayName: vi.fn(async () => undefined),
    confirmWithGoogle: vi.fn(async () => { if (opts.googleCancel) throw Object.assign(new Error('closed'), { code: 'auth/popup-closed-by-user' }); return 'fresh-token'; }),
    deleteOnServer: async (t, e) => { if (opts.serverError) throw new Error(opts.serverError); be.deleted.push([t, e]); },
  };
  return be;
}

describe('Meeket account config', () => {
  it('uses the shared meeket-in Firebase project by default, the same one as MeeForms', () => {
    const c = readFirebaseConfig({});
    expect(c).toMatchObject({ projectId: 'meeket-in', authDomain: 'meeket-in.firebaseapp.com', messagingSenderId: '308875272962', appId: '1:308875272962:web:95f00c42adc7d07384d81b' });
    expect(readFirebaseConfig({ VITE_FIREBASE_PROJECT_ID: ' other ' }).projectId).toBe('other');
    expect(meeFormsUrl({})).toBe('https://meeforms.meeket.in');
  });
});

describe('Meeket account', () => {
  it('shows the details saved in MeeForms after signing in to MeeBI', async () => {
    const be = fakeBackend({ u1: { displayName: 'Asha Gupta', phone: '+91 98765 43210', organization: 'Meeket', jobTitle: 'Analyst', updatedBy: 'meeforms' } });
    const a = createAccount(() => be, fakeKeys());
    expect(a.useAccount.getState().status).toBe('off');
    expect(await a.signIn()).toBe(true);
    const s = a.useAccount.getState();
    expect(s.status).toBe('signedIn');
    expect(s.user).toMatchObject({ uid: 'u1', name: 'Asha Gupta', phone: '+91 98765 43210', organization: 'Meeket', jobTitle: 'Analyst' });
    expect(s.needsProfile).toBe(false);
  });

  it('asks once for details when there is no shared profile yet, and saves them in the shape MeeForms uses', async () => {
    const be = fakeBackend();
    const keys = fakeKeys();
    const a = createAccount(() => be, keys);
    await a.signIn();
    expect(a.useAccount.getState().needsProfile).toBe(true);
    const r = await a.saveProfile({ name: ' Asha Gupta ', phone: '', organization: 'Meeket', jobTitle: '' });
    expect(r.shared).toBe(true);
    expect(be.writes).toEqual([['u1', { displayName: 'Asha Gupta', email: 'asha@example.com', phone: null, organization: 'Meeket', jobTitle: null, updatedBy: 'meebi' }]]);
    expect(be.setDisplayName).toHaveBeenCalledWith('Asha Gupta');
    expect(a.useAccount.getState()).toMatchObject({ needsProfile: false, user: { name: 'Asha Gupta', organization: 'Meeket' } });
    // signing in again in this browser does not ask again
    const b = createAccount(() => fakeBackend(), keys);
    await b.signIn();
    expect(b.useAccount.getState().needsProfile).toBe(false);
  });

  it('still signs in with the Google name when the shared profile cannot be read', async () => {
    const a = createAccount(() => fakeBackend({}, { firestoreDown: true }), fakeKeys());
    await a.signIn();
    expect(a.useAccount.getState()).toMatchObject({ status: 'signedIn', profile: 'unavailable', needsProfile: false, user: { name: 'Asha G' } });
    expect((await a.saveProfile({ name: 'Asha', phone: '', organization: '', jobTitle: '' })).shared).toBe(false);
  });

  it('loads nothing for someone who never signed in, and restores an earlier sign-in', async () => {
    const backend = vi.fn(() => fakeBackend());
    createAccount(backend, fakeKeys()).start();
    expect(backend).not.toHaveBeenCalled();

    const be = fakeBackend({ u1: { displayName: 'Asha Gupta' } });
    const a = createAccount(() => be, fakeKeys({ 'meebi.meeketAccount': JSON.stringify(me) }));
    expect(a.useAccount.getState()).toMatchObject({ status: 'restoring', user: { name: 'Asha G' } });
    a.start();
    be.emit(me);
    await vi.waitFor(() => expect(a.useAccount.getState().status).toBe('signedIn'));
    expect(a.useAccount.getState().user?.name).toBe('Asha Gupta');
    // the Firebase sign-in ended elsewhere: MeeBI shows signed out
    be.emit(null);
    expect(a.useAccount.getState().status).toBe('off');
  });

  it('signs out and forgets who signed in; a closed Google window is not an error', async () => {
    const be = fakeBackend();
    const keys = fakeKeys();
    const a = createAccount(() => be, keys);
    await a.signIn();
    expect(keys.data['meebi.meeketAccount']).toBeTruthy();
    await a.signOut();
    expect(keys.data['meebi.meeketAccount']).toBeUndefined();
    expect(a.useAccount.getState()).toMatchObject({ status: 'off', user: undefined });

    (be.signInWithGoogle as ReturnType<typeof vi.fn>).mockRejectedValueOnce(Object.assign(new Error('x'), { code: 'auth/popup-closed-by-user' }));
    expect(await a.signIn()).toBe(false);
    expect(a.useAccount.getState()).toMatchObject({ status: 'off', error: undefined });
    (be.signInWithGoogle as ReturnType<typeof vi.fn>).mockRejectedValueOnce(Object.assign(new Error('x'), { code: 'auth/unauthorized-domain' }));
    await a.signIn();
    expect(a.useAccount.getState().error).toMatch(/Authorized domains/);
  });

  it('prefers the shared profile name, then the Google name, then the email', () => {
    expect(mergeAccount(me, { displayName: 'From MeeForms' }).name).toBe('From MeeForms');
    expect(mergeAccount({ ...me, name: '' }, null).name).toBe('asha');
    expect(signInMessage({ code: 'auth/popup-blocked' })).toMatch(/pop-ups/);
  });
});

describe('Deleting the MeeBuilds account', () => {
  it('needs the email typed out and a fresh Google sign-in, then deletes on the MeeBuilds server and signs out', async () => {
    const be = fakeBackend({ u1: { displayName: 'Asha Gupta' } });
    const keys = fakeKeys();
    const a = createAccount(() => be, keys);
    await a.signIn();
    await expect(a.deleteAccount('someone@else.com')).rejects.toThrow(/asha@example.com/);
    expect(be.confirmWithGoogle).not.toHaveBeenCalled();
    await a.deleteAccount(' ASHA@example.com ');
    expect(be.confirmWithGoogle).toHaveBeenCalledWith('asha@example.com');
    expect(be.deleted).toEqual([['fresh-token', 'ASHA@example.com']]);
    expect(a.useAccount.getState()).toMatchObject({ status: 'off', user: undefined });
    expect(be.signOut).toHaveBeenCalled();
    expect(Object.keys(keys.data)).toEqual([]); // nothing about the account is left in this browser
  });

  it('keeps the account and says why when Google is cancelled or the server fails', async () => {
    const cancel = fakeBackend({}, { googleCancel: true });
    const a = createAccount(() => cancel, fakeKeys());
    await a.signIn();
    await expect(a.deleteAccount('asha@example.com')).rejects.toThrow(/nothing was deleted/);
    expect(cancel.deleted).toEqual([]);
    expect(a.useAccount.getState().status).toBe('signedIn');
    const down = fakeBackend({}, { serverError: "Couldn't reach MeeBuilds. Nothing was deleted." });
    const b = createAccount(() => down, fakeKeys());
    await b.signIn();
    await expect(b.deleteAccount('asha@example.com')).rejects.toThrow(/reach MeeBuilds/);
    expect(b.useAccount.getState().status).toBe('signedIn');
  });
});

describe('MeeBuilds ban', () => {
  it('reads a ban the way MeeSite writes it', () => {
    expect(isBannedProfile({ banned: true })).toBe(true);
    expect(isBannedProfile({ displayName: 'BANNED' })).toBe(true);
    for (const phone of ['00000', '0000', '+91 00000', '+1 000-0000']) expect(isBannedProfile({ displayName: 'Asha', phone })).toBe(true);
    for (const phone of ['', '+91 98765 43210', '000', '+91 00000 1']) expect(isBannedProfile({ displayName: 'Asha', phone })).toBe(false);
    expect(isBannedProfile(null)).toBe(false);
  });

  it('refuses to sign in a banned account, signs it out and keeps the notice up for the tab', async () => {
    const be = fakeBackend({ u1: { displayName: 'banned', phone: '00000', banned: true } });
    const keys = fakeKeys(), tab = fakeKeys();
    const a = createAccount(() => be, keys, tab);
    expect(await a.signIn()).toBe(false);
    expect(a.useAccount.getState()).toMatchObject({ status: 'off', user: undefined, banned: true });
    expect(be.signOut).toHaveBeenCalled();
    expect(keys.data['meebi.meeketAccount']).toBeUndefined();
    expect(createAccount(() => fakeBackend(), fakeKeys(), tab).useAccount.getState().banned).toBe(true); // a reload in the same tab
  });

  it('a ban made in another MeeBuilds Application while MeeBI is open takes effect at once', async () => {
    const be = fakeBackend({ u1: { displayName: 'Asha' } });
    const a = createAccount(() => be, fakeKeys(), fakeKeys());
    await a.signIn();
    expect(a.useAccount.getState()).toMatchObject({ status: 'signedIn', banned: false });
    expect(be.watching()).toBe(true);
    be.pushProfile({ displayName: 'Asha', phone: '+91 0000' });
    expect(a.useAccount.getState()).toMatchObject({ status: 'off', banned: true });
    expect(be.signOut).toHaveBeenCalled();
    expect(be.watching()).toBe(false);
  });

  it('an edit made in another MeeBuilds Application shows at once', async () => {
    const be = fakeBackend({ u1: { displayName: 'Asha' } });
    const a = createAccount(() => be, fakeKeys(), fakeKeys());
    await a.signIn();
    be.pushProfile({ displayName: 'Asha K', phone: '+91 98765 43210', organization: 'Acme', jobTitle: 'Owner' });
    expect(a.useAccount.getState().user).toMatchObject({ name: 'Asha K', phone: '+91 98765 43210', organization: 'Acme', jobTitle: 'Owner' });
  });

  it('a Firebase user that was turned off counts as banned', async () => {
    const be = fakeBackend({ u1: { displayName: 'Asha' } });
    const a = createAccount(() => be, fakeKeys(), fakeKeys());
    await a.signIn();
    be.emit(null, 'disabled');
    expect(a.useAccount.getState()).toMatchObject({ status: 'off', banned: true });
  });
});
