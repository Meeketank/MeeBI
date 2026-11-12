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

interface AddonState {
  installed: AddonId[];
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
  async install(id) {
    if (get().installed.includes(id) && get().ready.includes(id)) return true;
    set({ busy: id, error: null });
    try {
      await loadAddonCode(id);
    } catch {
      set({ busy: null, error: `${addonById(id)?.name ?? id} could not be downloaded. Check the connection and try again.` });
      return false;
    }
    const installed = get().installed.includes(id) ? get().installed : [...get().installed, id];
    write(installed);
    set({ installed, ready: [...new Set([...get().ready, id])], busy: null });
    return true;
  },
  uninstall(id) {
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
        () => set({ error: `${addonById(id)?.name ?? id} could not be loaded. Reopen the app to try again.` }),
      );
    }
  },
}));

/** Is this group of ready-made sheets on hand: the core finance groups always, an add-on's once installed. */
export function groupAvailable(group: TemplateGroup, installed: AddonId[] = useAddons.getState().installed): boolean {
  const a = ADDONS.find(x => x.group === group);
  return !a || installed.includes(a.id);
}
