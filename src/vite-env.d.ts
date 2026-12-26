/// <reference types="vite/client" />

interface ImportMetaEnv {
  /** Google OAuth web client ID (public). Never put a client secret in a VITE_ variable. */
  readonly VITE_GOOGLE_CLIENT_ID?: string;
  /** Optional browser API key restricted to the Google Picker API (public, referrer-restricted). */
  readonly VITE_GOOGLE_API_KEY?: string;
  /** Optional Google Cloud project number; worked out from the client ID when not set. */
  readonly VITE_GOOGLE_APP_ID?: string;
  /** MeeBuilds account (Firebase web config, public). Defaults to the shared meeket-in project, the same as MeeForms. */
  readonly VITE_FIREBASE_API_KEY?: string;
  readonly VITE_FIREBASE_AUTH_DOMAIN?: string;
  readonly VITE_FIREBASE_PROJECT_ID?: string;
  readonly VITE_FIREBASE_APP_ID?: string;
  readonly VITE_FIREBASE_DATABASE_URL?: string;
  readonly VITE_FIREBASE_STORAGE_BUCKET?: string;
  readonly VITE_FIREBASE_MESSAGING_SENDER_ID?: string;
  readonly VITE_FIREBASE_MEASUREMENT_ID?: string;
  /** Where MeeForms lives (defaults to https://meeforms.meeket.in). */
  readonly VITE_MEEFORMS_URL?: string;
}

interface ImportMeta {
  readonly env: ImportMetaEnv;
}
