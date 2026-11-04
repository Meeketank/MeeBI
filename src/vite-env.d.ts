/// <reference types="vite/client" />

interface ImportMetaEnv {
  /** Google OAuth web client ID (public). Never put a client secret in a VITE_ variable. */
  readonly VITE_GOOGLE_CLIENT_ID?: string;
  /** Optional browser API key restricted to the Google Picker API (public, referrer-restricted). */
  readonly VITE_GOOGLE_API_KEY?: string;
  /** Optional Google Cloud project number; worked out from the client ID when not set. */
  readonly VITE_GOOGLE_APP_ID?: string;
}

interface ImportMeta {
  readonly env: ImportMetaEnv;
}
