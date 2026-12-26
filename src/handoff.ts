// MeeGroup hub hand-off: meegroup.meeket.in opens this app with #mgtoken=<Firebase custom token> so the person lands
// already signed in. The token is removed from the address at once, used once here, then the page reloads signed in.
const m = /[#&]mgtoken=([\w.-]+)/.exec(location.hash);
if (m) {
  const token = m[1]!;
  history.replaceState(null, '', location.pathname + location.search);
  void (async () => {
    try {
      const [{ initializeApp, getApps }, A] = await Promise.all([import('firebase/app'), import('firebase/auth')]);
      const app = getApps()[0] ?? initializeApp({ apiKey: 'AIzaSyAYeRywXAaFFZSoK5vzqCne5L1n3x6U-E0', authDomain: 'meeket-in.firebaseapp.com', projectId: 'meeket-in', appId: '1:308875272962:web:95f00c42adc7d07384d81b' });
      const auth = A.getAuth(app);
      const u = (await A.signInWithCustomToken(auth, token)).user;
      const name = u.displayName || u.email?.split('@')[0] || '';
      localStorage.setItem('meebi.meeketAccount', JSON.stringify({ uid: u.uid, email: u.email ?? "", name: name, picture: u.photoURL }));
      location.replace(location.pathname + location.search);
    } catch { /* the person can still sign in by hand */ }
  })();
}
export {};
