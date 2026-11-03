// MeeLabs: free add-ins that other spreadsheet and BI tools sell separately. Three families:
// MeeQuant Lab (operations research), MeeStats Pack (statistics) and MeeKit (everyday tools).

import { QUANT_MODULES } from './quantModules';
import { KIT_MODULES, STATS_MODULES } from './statsModules';
import { QUANT_MODULES_2, STATS_MODULES_2 } from './quantModules2';
import { STATS_MODULES_3 } from './statsModules3';
import type { LabGroup, LabModule, LabResult, LabValues } from './types';
import { LabError } from './quant';

export const LAB_MODULES: LabModule[] = [...QUANT_MODULES, ...QUANT_MODULES_2, ...STATS_MODULES, ...STATS_MODULES_2, ...STATS_MODULES_3, ...KIT_MODULES];

export const LAB_GROUPS: { id: LabGroup; name: string; text: string }[] = [
  { id: 'quant', name: 'MeeQuant Lab', text: 'Operations research and management science models' },
  { id: 'stats', name: 'MeeStats Pack', text: 'Statistical tests and analysis tools' },
  { id: 'kit', name: 'MeeKit', text: 'Everyday data helpers' },
  { id: 'plugin', name: 'Plug-ins', text: 'Models added by plug-ins you installed' },
];

/** Add or remove a plug-in's add-in (the hub, ribbon and command palette read this list). */
export function addLab(m: LabModule) { const i = LAB_MODULES.findIndex(x => x.id === m.id); if (i >= 0) LAB_MODULES.splice(i, 1, m); else LAB_MODULES.push(m); }
export function removeLab(id: string) { const i = LAB_MODULES.findIndex(x => x.id === id); if (i >= 0 && LAB_MODULES[i].group === 'plugin') LAB_MODULES.splice(i, 1); }

export const findLab = (id: string) => LAB_MODULES.find(m => m.id === id);

/** Find add-ins by words in their name, what they stand in for, or what they do. */
export function searchLabs(q: string): LabModule[] {
  const words = q.toLowerCase().split(/\s+/).filter(Boolean);
  if (!words.length) return LAB_MODULES;
  return LAB_MODULES.filter(m => { const t = `${m.name} ${m.classic} ${m.blurb} ${m.words}`.toLowerCase(); return words.every(w => t.includes(w)); });
}

/** Run an add-in; a mistake in the inputs comes back as `error` in plain words instead of throwing. */
export function runLab(m: LabModule, v: LabValues): { result?: LabResult; error?: string } {
  try { return { result: m.run(v) }; }
  catch (e) {
    if (e instanceof LabError) return { error: e.message };
    return { error: `Something went wrong: ${(e as Error).message ?? String(e)}` };
  }
}

export type { LabModule, LabResult, LabValues, LabGroup } from './types';
