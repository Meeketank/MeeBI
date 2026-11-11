// Google Drive settings, read from the build's public VITE_ variables. Only public values live
// here: the OAuth client ID, an optional Picker API key and the project number. A client secret
// is never needed for the browser token flow and must never be added to the frontend.

import { isDesktop } from '../../desktop';

/** The only permissions MeeBI asks Google for. drive.file reaches only files the person picks or MeeBI creates. */
export const GOOGLE_SCOPES = ['openid', 'email', 'profile', 'https://www.googleapis.com/auth/drive.file'] as const;

/** The MIME type MeeBI gives the workbooks it creates on Drive (kept as a native file, never converted). */
export const MEEBI_MIME = 'application/x-meebi-workbook';

export const GIS_SRC = 'https://accounts.google.com/gsi/client';
export const GAPI_SRC = 'https://apis.google.com/js/api.js';

export interface GoogleConfig { clientId: string; apiKey?: string; appId?: string }

type Env = Partial<Record<'VITE_GOOGLE_CLIENT_ID' | 'VITE_GOOGLE_API_KEY' | 'VITE_GOOGLE_APP_ID', string>>;

/** The Cloud project number is the first part of a web client ID ("123456789-abc.apps.googleusercontent.com"). */
export function appIdFromClientId(clientId: string): string | undefined {
  const m = /^(\d+)-[^.]+\.apps\.googleusercontent\.com$/.exec(clientId.trim());
  return m?.[1];
}

export function readGoogleConfig(env: Env = import.meta.env as Env): GoogleConfig | null {
  const clientId = env.VITE_GOOGLE_CLIENT_ID?.trim();
  if (!clientId) return null;
  const apiKey = env.VITE_GOOGLE_API_KEY?.trim() || undefined;
  const appId = env.VITE_GOOGLE_APP_ID?.trim() || appIdFromClientId(clientId);
  return { clientId, apiKey, appId };
}

/** The desktop app's own Google sign-in (set by src/desktop.ts when the app was built with a Google client). */
function nativeClientId(): string | undefined {
  if (typeof window === 'undefined') return undefined;
  return (window as unknown as { meebiDesktop?: { google?: { clientId?: string } } }).meebiDesktop?.google?.clientId;
}

/**
 * Google Drive and "Collab and work": on the website when it has a Google client ID, and in the
 * desktop app when the app was built with its own Google client (sign-in then goes through the
 * person's web browser, see src-tauri/src/google.rs).
 */
export function driveAvailable(): boolean {
  return isDesktop() ? !!nativeClientId() : readGoogleConfig() !== null;
}

/**
 * The settings the Drive file chooser needs. In the desktop app the project number comes from the
 * app's own client ID when the website's is not part of the build (both belong to one Google Cloud
 * project, so a file opened on one is open to the other).
 */
export function pickerConfig(): { appId?: string; apiKey?: string } | null {
  const web = readGoogleConfig();
  const id = nativeClientId();
  if (isDesktop() && id) return { appId: web?.appId ?? appIdFromClientId(id), apiKey: web?.apiKey };
  return web;
}
