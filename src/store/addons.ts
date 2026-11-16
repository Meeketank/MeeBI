// Which department add-ons this person installed (kept with the browser or the desktop app, like plug-ins).
// An add-on's code is downloaded and run only once it is installed; uninstalling hides its buttons and the
// app no longer loads it from the next start.

import { create } from 'zustand';
import { ADDONS, addonById, loadAddonCode, type AddonId } from '../engine/finance/addonRegistry';
import type { TemplateGroup } from '../engine/finance/templates';

const KEY = 'meebi.addons.v1';
const read = (): AddonId[] => {
  try { const v = JSON.parse(localStorage.getItem(KEY) ?? '[]'); return Array.isArray(v) ? v.filter((x): x is AddonId => !!addonById(x)) : []; } catch { return []; }
};
const write = (ids: AddonId[]) => { try { localStorage.setItem(KEY, JSON.stringify(ids)); } catch { /* storage blocked: this visit only */ } };

/**
 * Is the page older than the app on the server? After MeeBI is updated, a page opened before the update
 * still asks for the old add-on files, which are gone: that is what a failed download almost always means
 * while online. Compares the start-up script of this page with the one the server hands out now.
 */
async function pageIsOutdated(): Promise<boolean> {
  if (typeof document === 'undefined' || typeof fetch === 'undefined') return false;
  const mine = [...document.querySelectorAll<HTMLScriptElement>('script[type="module"][src]')].map(s => s.getAttribute('src') ?? '').find(s => /assets\//.test(s));
  try {
    const res = await fetch('./', { cache: 'no-store' });
    if (!res.ok) return false;
    const html = await res.text();
    const theirs = /<script[^>]+type="module"[^>]+src="([^"]*assets\/[^"]+)"/.exec(html)?.[1] ?? /<script[^>]+src="([^"]*assets\/[^"]+)"[^>]*type="module"/.exec(html)?.[1];
    return !!mine && !!theirs && mine.replace(/^\.?\//, '') !== theirs.replace(/^\.?\//, '');
  } catch { return false; }
}

const online = () => typeof navigator === 'undefined' || navigator.onLine !== false;

interface AddonState {
  installed: AddonId[];
  /** the add-on downloads failed because MeeBI was updated after this page opened: a reload fixes it */
  reloadNeeded: boolean;
  /** add-ons whose code is downloaded and ready */
  ready: AddonId[];
  busy: AddonId | null;
  error: string | null;
  install(id: AddonId): Promise<boolean>;
  uninstall(id: AddonId): void;
  /** load the code of every installed add-on, once, when the app starts */
  boot(): void;
}

let booted = false;

export const useAddons = create<AddonState>((set, get) => ({
  installed: [],
  ready: [],
  busy: null,
  error: null,
  reloadNeeded: false,
  async install(id) {
    if (get().installed.includes(id) && get().ready.includes(id)) return true;
    set({ busy: id, error: null, reloadNeeded: false });
    try {
      await loadAddonCode(id);
    } catch (e) {
      console.warn('Add-on download failed:', e);
      const name = addonById(id)?.plugin ?? id;
      if (online() && (await pageIsOutdated() || /dynamically imported module|Importing a module script failed|Loading chunk|Failed to fetch/i.test(String((e as Error)?.message ?? e)))) {
        // remembered as installed: after the reload the new version of the app loads it at start-up
        const installed = get().installed.includes(id) ? get().installed : [...get().installed, id];
        write(installed);
        set({ installed, busy: null, reloadNeeded: true, error: `MeeBI was updated after this page was opened, so ${name} has to be downloaded from the new version. Reload MeeBI to finish installing it; your work is saved first.` });
        return false;
      }
      set({ busy: null, error: online() ? `${name} could not be downloaded. Try again in a moment.` : `${name} could not be downloaded because this device is offline. Connect to the internet and try again.` });
      return false;
    }
    const installed = get().installed.includes(id) ? get().installed : [...get().installed, id];
    write(installed);
    set({ installed, ready: [...new Set([...get().ready, id])], busy: null });
    return true;
  },
  uninstall(id) {
    if (get().reloadNeeded) set({ reloadNeeded: false, error: null });
    const installed = get().installed.filter(x => x !== id);
    write(installed);
    set({ installed, ready: get().ready.filter(x => x !== id) });
  },
  boot() {
    if (booted) return;
    booted = true;
    const installed = read();
    set({ installed });
    for (const id of installed) {
      loadAddonCode(id).then(
        () => set({ ready: [...new Set([...get().ready, id])] }),
        () => set({ error: `${addonById(id)?.plugin ?? id} could not be loaded. Reload MeeBI to try again.`, reloadNeeded: online() }),
      );
    }
  },
}));

/** Is this group of ready-made sheets on hand: the core finance groups always, an add-on's once installed. */
export function groupAvailable(group: TemplateGroup, installed: AddonId[] = useAddons.getState().installed): boolean {
  const a = ADDONS.find(x => x.group === group);
  return !a || installed.includes(a.id);
}
