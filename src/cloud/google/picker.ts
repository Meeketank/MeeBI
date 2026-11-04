// Google Drive Picker: the person chooses a workbook in Google's own window. Picking a file is
// what grants MeeBI (drive.file scope) access to that one file.

import { GAPI_SRC, MEEBI_MIME, readGoogleConfig } from './config';
import { loadScript } from './loader';

export interface PickedFile { id: string; name: string; mimeType?: string }

export class PickerError extends Error {
  constructor(message: string) { super(message); this.name = 'PickerError'; }
}

/** Types a .meebi file can have on Drive: MeeBI's own, and what Drive guesses for an uploaded one. */
export const PICKABLE_MIME = [MEEBI_MIME, 'application/octet-stream', 'application/zip', 'application/x-zip-compressed', 'application/json', 'text/plain'];

export const isWorkbookName = (name: string) => /\.(meebi|tank|json)$/i.test(name);

/** Only files MeeBI can open: a picked Google Sheet or photo is turned away with a clear message. */
export function checkPicked(doc: PickedFile): PickedFile {
  if (doc.mimeType?.startsWith('application/vnd.google-apps.')) throw new PickerError(`"${doc.name}" is a Google ${doc.mimeType.split('.').pop()} file, not a MeeBI workbook. Pick a .meebi file.`);
  if (doc.mimeType !== MEEBI_MIME && !isWorkbookName(doc.name)) throw new PickerError(`"${doc.name}" is not a MeeBI workbook. Pick a file ending in .meebi.`);
  return doc;
}

// ── the parts of gapi and google.picker that MeeBI uses ─────────────────────

interface View { setMimeTypes(m: string): View; setIncludeFolders(b: boolean): View; setSelectFolderEnabled(b: boolean): View; setFileIds?(ids: string): View; setOwnedByMe?(b: boolean): View; setMode?(m: unknown): View }
interface Builder {
  setOAuthToken(t: string): Builder; setAppId(id: string): Builder; setDeveloperKey(k: string): Builder; addView(v: View): Builder;
  setCallback(cb: (d: PickerData) => void): Builder; setTitle(t: string): Builder; setOrigin(o: string): Builder; build(): { setVisible(b: boolean): void; dispose?(): void };
}
interface PickerData { action: string; docs?: { id: string; name: string; mimeType?: string }[] }
export interface PickerNs {
  DocsView: new (viewId?: unknown) => View;
  PickerBuilder: new () => Builder;
  ViewId: { DOCS: unknown };
  Action: { PICKED: string; CANCEL: string };
  DocsViewMode?: { LIST: unknown };
}
interface Gapi { load(name: string, o: { callback: () => void; onerror: () => void; timeout: number; ontimeout: () => void }): void }

export interface PickerDeps {
  load: () => Promise<PickerNs>;
  config: () => { appId?: string; apiKey?: string } | null;
  origin: () => string;
}

const defaultDeps: PickerDeps = {
  load: async () => {
    await loadScript(GAPI_SRC);
    const gapi = (window as unknown as { gapi?: Gapi }).gapi;
    if (!gapi) throw new PickerError("Couldn't load the Google Drive file chooser.");
    await new Promise<void>((resolve, reject) => gapi.load('picker', {
      callback: resolve,
      onerror: () => reject(new PickerError("Couldn't load the Google Drive file chooser.")),
      timeout: 15_000,
      ontimeout: () => reject(new PickerError('The Google Drive file chooser took too long to load. Try again.')),
    }));
    const ns = (window as unknown as { google?: { picker?: PickerNs } }).google?.picker;
    if (!ns) throw new PickerError("Couldn't load the Google Drive file chooser.");
    return ns;
  },
  config: () => readGoogleConfig(),
  origin: () => window.location.origin,
};

/**
 * Shows the Drive Picker. Resolves with the chosen workbook, or null when the person cancels.
 * `fileId` opens the chooser on one file (a link a collaborator was sent).
 */
export async function pickWorkbook(accessToken: string, opts: { fileId?: string; title?: string } = {}, deps: PickerDeps = defaultDeps): Promise<PickedFile | null> {
  const ns = await deps.load();
  const cfg = deps.config();
  const mine = new ns.DocsView(ns.ViewId.DOCS).setMimeTypes(PICKABLE_MIME.join(',')).setIncludeFolders(true).setSelectFolderEnabled(false);
  if (opts.fileId && mine.setFileIds) mine.setFileIds(opts.fileId);
  if (ns.DocsViewMode && mine.setMode) mine.setMode(ns.DocsViewMode.LIST);
  let b = new ns.PickerBuilder().setOAuthToken(accessToken).addView(mine).setTitle(opts.title ?? 'Choose a MeeBI workbook').setOrigin(deps.origin());
  if (!opts.fileId) {
    const shared = new ns.DocsView(ns.ViewId.DOCS).setMimeTypes(PICKABLE_MIME.join(',')).setIncludeFolders(true).setSelectFolderEnabled(false);
    if (shared.setOwnedByMe) b = b.addView(shared.setOwnedByMe(false));
  }
  // the project number makes a picked file available to MeeBI under the drive.file scope
  if (cfg?.appId) b = b.setAppId(cfg.appId);
  if (cfg?.apiKey) b = b.setDeveloperKey(cfg.apiKey);
  return new Promise<PickedFile | null>((resolve, reject) => {
    const picker = b.setCallback(d => {
      if (d.action === ns.Action.CANCEL) { picker.dispose?.(); resolve(null); return; }
      if (d.action !== ns.Action.PICKED) return;
      picker.dispose?.();
      const doc = d.docs?.[0];
      if (!doc) { resolve(null); return; }
      try { resolve(checkPicked({ id: doc.id, name: doc.name, mimeType: doc.mimeType })); }
      catch (e) { reject(e); }
    }).build();
    picker.setVisible(true);
  });
}
