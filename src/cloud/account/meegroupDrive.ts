// Google Drive kept linked by MeeBuilds. The person allows Drive once, right after signing in to MeeBuilds (in any
// MeeBuilds Application). The MeeBuilds server (on MeeForms) keeps that consent and hands out a fresh hour-long Drive token for the
// signed-in account whenever one is needed, so MeeBI on the web renews Drive with no window, no click and no
// "Reconnect". All MeeBuilds Applications share one Google OAuth client, so the drive.file grant covers MeeBI's files too.

import { meeFormsUrl } from './config';
import { DRIVE_SCOPE, type TokenResponse } from '../google/auth';

export interface MeeGroupDriveDeps {
  idToken: () => Promise<string | null>;
  fetch?: typeof fetch;
  base?: () => string;
}

const post = async (d: MeeGroupDriveDeps, path: string, body: Record<string, unknown>) => {
  const f = d.fetch ?? fetch;
  const r = await f(`${(d.base ?? meeFormsUrl)()}/api/meegroup/${path}`, { method: 'POST', headers: { 'content-type': 'application/json' }, body: JSON.stringify(body), credentials: 'omit' });
  return { ok: r.ok, status: r.status, j: (await r.json().catch(() => ({}))) as { token?: string; expiresIn?: number; needsLink?: boolean; url?: string; error?: string } };
};

/**
 * A fresh Drive token from MeeBuilds for the signed-in account. null when no one is signed in to MeeBuilds or Drive
 * hasn't been allowed for the account yet; throws "offline: ..." when MeeBuilds or Google can't be reached.
 */
export async function meeGroupDriveToken(d: MeeGroupDriveDeps): Promise<TokenResponse | null> {
  const idToken = await d.idToken();
  if (!idToken) return null;
  let r;
  try { r = await post(d, 'drive-token', { idToken }); } catch { throw new Error("offline: couldn't reach MeeBuilds"); }
  if (r.ok && r.j.token) return { access_token: r.j.token, expires_in: Math.min(r.j.expiresIn ?? 3000, 3000), scope: DRIVE_SCOPE };
  if (r.status === 409 || r.j.needsLink || r.status === 401 || r.status === 403) return null;
  throw new Error(`offline: MeeBuilds could not reach Google Drive (error ${r.status})`);
}

const TRIED = 'meebi.driveLinkTried';
/**
 * Right after signing in (and once per visit for someone signed in from before): when Drive isn't linked to the
 * account yet, go to Google's one consent screen. Google comes straight back to this page, and Drive then stays
 * linked in every MeeBuilds Application. Returns true when it is leaving for Google.
 */
export async function linkMeeGroupDrive(d: MeeGroupDriveDeps & { go?: (url: string) => void; here?: () => string; tab?: Storage | null }): Promise<boolean> {
  const tab = d.tab === undefined ? (typeof sessionStorage !== 'undefined' ? sessionStorage : null) : d.tab;
  try { if (!tab || tab.getItem(TRIED)) return false; } catch { return false; }
  const idToken = await d.idToken();
  if (!idToken) return false;
  const has = await post(d, 'drive-token', { idToken }).catch(() => null);
  if (!has || has.ok || has.status !== 409) return false;
  const ret = (d.here ?? (() => location.href))().replace(/([?&])drive=[a-z]+&?/, '$1').replace(/[?&]$/, '');
  const l = await post(d, 'drive-link', { idToken, ret }).catch(() => null);
  if (!l?.ok || !l.j.url) return false;
  try { tab.setItem(TRIED, '1'); } catch { return false; }
  if (!/^https:\/\//i.test(l.j.url)) return false;   // only ever leave for an https address (never javascript: or data:)
  (d.go ?? (u => location.assign(u)))(l.j.url);
  return true;
}
