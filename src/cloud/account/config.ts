// The MeeBuilds account: one sign-in shared by every MeeBuilds Application (MeeBI, MeeForms...). All of them
// use the same Firebase project, so a person has one account, one user id and one profile everywhere.
// These values identify the Firebase project and are public by design; security comes from Firebase
// checking the signed-in user (and the Firestore rules), not from hiding them. Override with VITE_FIREBASE_*.

export interface FirebaseWebConfig {
  apiKey: string; authDomain: string; projectId: string; appId: string;
  databaseURL?: string; storageBucket?: string; messagingSenderId?: string; measurementId?: string;
}

type Env = Partial<Record<
  'VITE_FIREBASE_API_KEY' | 'VITE_FIREBASE_AUTH_DOMAIN' | 'VITE_FIREBASE_PROJECT_ID' | 'VITE_FIREBASE_APP_ID' |
  'VITE_FIREBASE_DATABASE_URL' | 'VITE_FIREBASE_STORAGE_BUCKET' | 'VITE_FIREBASE_MESSAGING_SENDER_ID' | 'VITE_FIREBASE_MEASUREMENT_ID' |
  'VITE_MEEFORMS_URL' | 'VITE_MEESITE_URL', string>>;

function env(): Env { const e = import.meta.env as Env; return e; }
const pick = (v: string | undefined, d: string) => v?.trim() || d;

export function readFirebaseConfig(e: Env = env()): FirebaseWebConfig {
  return {
    apiKey: pick(e.VITE_FIREBASE_API_KEY, 'AIzaSyAYeRywXAaFFZSoK5vzqCne5L1n3x6U-E0'),
    authDomain: pick(e.VITE_FIREBASE_AUTH_DOMAIN, 'meeket-in.firebaseapp.com'),
    databaseURL: pick(e.VITE_FIREBASE_DATABASE_URL, 'https://meeket-in-default-rtdb.firebaseio.com'),
    projectId: pick(e.VITE_FIREBASE_PROJECT_ID, 'meeket-in'),
    storageBucket: pick(e.VITE_FIREBASE_STORAGE_BUCKET, 'meeket-in.firebasestorage.app'),
    messagingSenderId: pick(e.VITE_FIREBASE_MESSAGING_SENDER_ID, '308875272962'),
    appId: pick(e.VITE_FIREBASE_APP_ID, '1:308875272962:web:95f00c42adc7d07384d81b'),
    measurementId: pick(e.VITE_FIREBASE_MEASUREMENT_ID, 'G-ZMYNW470JS'),
  };
}

/** MeeForms, MeeBI's sister app in Meeket Tank. */
export const meeFormsUrl = (e: Env = env()) => pick(e.VITE_MEEFORMS_URL, 'https://meeforms.meeket.in');

/** MeeSite, the MeeBuilds website builder: each person's site lives at name.meeket.in. */
export const meeSiteUrl = (e: Env = env()) => pick(e.VITE_MEESITE_URL, 'https://meesite.meeket.in');

/** The Firestore collection that holds the shared profile, one document per user id (see MeeForms' firestore.rules). */
export const PROFILE_COLLECTION = 'users';

export interface MeeApp { id: string; name: string; url: string; blurb: string; soon?: boolean }
/** Every MeeBuilds Application, shown in each app's MeeBuilds Applications menu and footers. */
export function meeApps(e: Env = env()): MeeApp[] {
  return [
    { id: 'meebi', name: 'MeeBI', url: 'https://meebi.meeket.in', blurb: 'Analytics, spreadsheets and dashboards' },
    { id: 'meeforms', name: 'MeeForms', url: meeFormsUrl(e), blurb: 'Forms, quizzes and surveys' },
    { id: 'meesite', name: 'MeeSite', url: meeSiteUrl(e), blurb: 'Your website at name.meeket.in' },
    { id: 'meecut', name: 'MeeCut', url: 'https://meecut.meeket.in', blurb: 'Video editor' },
    { id: 'meepdf', name: 'MeePDF', url: 'https://meepdf.meeket.in', blurb: 'PDF tools' },
    { id: 'meebg', name: 'MeeBG', url: 'https://meebg.meeket.in', blurb: 'Background remover' },
    { id: 'meedwell', name: 'MeeDwell', url: 'https://meedwell.meeket.in', blurb: 'Home design studio' },
    { id: 'meepic', name: 'MeePic', url: 'https://meepic.meeket.in', blurb: 'Photo editor' },
    { id: 'meedoc', name: 'MeeDoc', url: 'https://meedoc.meeket.in', blurb: 'Documents' },
    { id: 'meeslide', name: 'MeeSlide', url: 'https://meeslide.meeket.in', blurb: 'Presentations' },
    { id: 'meedraw', name: 'MeeDraw', url: 'https://meedraw.meeket.in', blurb: 'Diagrams and 3D' },
  ];
}
