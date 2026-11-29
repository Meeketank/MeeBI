# MeeGroup account (one sign-in for every MeeApp)

MeeBI signs people in with the **MeeGroup account**: Firebase Authentication on the shared `meeket-in`
Firebase project, the same project MeeForms uses. One Google login therefore gives the same Firebase
user id (`uid`) in MeeBI and MeeForms.

## What is stored where

| What | Where |
| --- | --- |
| Google login (uid, email, name, picture) | Firebase Authentication, project `meeket-in` |
| Profile details (name, phone, organisation, role) | Firestore `users/{uid}`, the same document MeeForms writes (`displayName`, `email`, `phone`, `organization`, `jobTitle`, `updatedAt`, `updatedBy`) |
| Workbooks and data | This device, or the person's own Google Drive when they connect it. Never Firebase. |

Signing in does not connect Google Drive and does not change saving. Connecting Drive stays a separate
step; it now offers the signed-in Google account first.

The website only: the desktop app keeps working without an account.

## Code

- `src/cloud/account/config.ts`: Firebase web config (public values; override with `VITE_FIREBASE_*`), MeeForms URL (`VITE_MEEFORMS_URL`).
- `src/cloud/account/account.ts`: sign-in, session restore, shared profile read and write. Firebase is loaded only on a click on Sign in, or for someone who signed in on an earlier visit.
- `src/ui/account/AccountButton.tsx`: the Sign in button and account menu (top bar and home screen), and the one-time welcome.
- `src/ui/account/MeeGroupPage.tsx`: the MeeGroup profile page (address `#meegroup`): shared details, MeeApps, sign out, Delete MeeGroup account.

## Deleting the account

"Delete MeeGroup account" on the profile page deletes the one account behind every MeeApp. MeeBI has no server
holding Firebase admin rights, so it asks the MeeGroup endpoint on MeeForms
(`POST https://meeforms.meeket.in/api/meegroup/delete-account`, see the MeeForms repo `docs/DEPLOY.md`). The
person types their email, then signs in with Google again; the fresh Firebase ID token proves it is them and that
the sign-in is recent (under 5 minutes). The server removes their MeeForms records, `users/{uid}` and the Firebase
Authentication user. Workbooks on the device and files in their Google Drive are not touched. Afterwards MeeBI
clears its own remembered sign-in. A MeeBI tab still signed in elsewhere notices on its next visit (Firebase
reports the user is gone) and signs out.

## Firebase / Google console steps

1. **Authorized domains**: Firebase console, Authentication, Settings, Authorized domains: add `meebi.meeket.in` (and any preview domain you sign in from). `localhost` is there by default.
2. **Google provider**: Authentication, Sign-in method, Google: enabled (already on for MeeForms).
3. **Firestore rules**: the rules in the MeeForms repo (`firestore.rules`) already let a signed-in user read and write only their own `users/{uid}` document. Nothing else is needed. If Firestore is not reachable, MeeBI still signs in and shows the Google name.
4. **OAuth origins** (only if sign-in shows a Google error page): Google Cloud console for project `meeket-in`, APIs and Services, Credentials, the "Web client (auto created by Google Service)" client: add `https://meebi.meeket.in` to Authorised JavaScript origins. The redirect URI `https://meeket-in.firebaseapp.com/__/auth/handler` is already there.
5. **Web app id**: MeeBI uses the `meeket-in` web app `1:308875272962:web:95f00c42adc7d07384d81b`; MeeForms has its own web app id in the same project. Both give the same `uid`.

The site's Content-Security-Policy (`vercel.json`) allows `https://meeket-in.firebaseapp.com` in `frame-src` for Firebase's sign-in helper.
