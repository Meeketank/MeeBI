// The plug-ins installed in this browser (or the desktop app): their code, and whether each is on.
// They are kept with the browser, not the workbook, like add-ins in a desktop spreadsheet.

import { create } from 'zustand';
import { activatePlugin, deactivatePlugin, pluginIdFrom, readPlugin, PluginError, type PluginSpec } from '../engine/plugins';
import { useStore } from './store';

export interface InstalledPlugin { id: string; name: string; version?: string; code: string; enabled: boolean; installedAt: number; error?: string }

const KEY = 'meebi.plugins.v1';
const read = (): InstalledPlugin[] => { try { const v = JSON.parse(localStorage.getItem(KEY) ?? '[]'); return Array.isArray(v) ? v : []; } catch { return []; } };
const write = (list: InstalledPlugin[]) => { try { localStorage.setItem(KEY, JSON.stringify(list.map(({ error: _e, ...p }) => p))); } catch { /* storage blocked: this visit only */ } };

interface PluginState {
  list: InstalledPlugin[];
  specs: Record<string, PluginSpec>;
  /** check the code and install it (or replace the plug-in of the same name) */
  install(code: string): { ok: true; id: string; spec: PluginSpec } | { ok: false; error: string };
  setEnabled(id: string, on: boolean): void;
  remove(id: string): void;
  /** switch on every installed plug-in, once, when the app starts */
  boot(): void;
}

const recalc = () => { try { const s = useStore.getState(); if (s.started) s.recalc(); } catch { /* the store is not ready yet */ } };

export const usePlugins = create<PluginState>((set, get) => ({
  list: [],
  specs: {},
  install(code) {
    let spec: PluginSpec;
    try { spec = readPlugin(code); } catch (e) { return { ok: false, error: e instanceof PluginError ? e.message : String(e) }; }
    const id = pluginIdFrom(spec.name);
    try { activatePlugin(id, spec); } catch (e) { return { ok: false, error: (e as Error).message }; }
    const entry: InstalledPlugin = { id, name: spec.name, version: spec.version, code, enabled: true, installedAt: Date.now() };
    const list = [...get().list.filter(p => p.id !== id), entry];
    write(list);
    set({ list, specs: { ...get().specs, [id]: spec } });
    recalc();
    return { ok: true, id, spec };
  },
  setEnabled(id, on) {
    const p = get().list.find(x => x.id === id);
    if (!p) return;
    let error: string | undefined;
    let spec = get().specs[id];
    if (on) {
      try { spec = spec ?? readPlugin(p.code); activatePlugin(id, spec); } catch (e) { error = (e as Error).message; }
    } else deactivatePlugin(id);
    const list = get().list.map(x => (x.id === id ? { ...x, enabled: on && !error, error } : x));
    write(list);
    set({ list, specs: spec ? { ...get().specs, [id]: spec } : get().specs });
    recalc();
  },
  remove(id) {
    deactivatePlugin(id);
    const list = get().list.filter(x => x.id !== id);
    const specs = { ...get().specs };
    delete specs[id];
    write(list);
    set({ list, specs });
    recalc();
  },
  boot() {
    if (get().list.length) return;
    const list = read();
    const specs: Record<string, PluginSpec> = {};
    const out = list.map(p => {
      if (!p.enabled) return p;
      try { const s = readPlugin(p.code); activatePlugin(p.id, s); specs[p.id] = s; return p; } catch (e) { return { ...p, enabled: false, error: (e as Error).message }; }
    });
    set({ list: out, specs });
  },
}));
