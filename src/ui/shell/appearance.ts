// How the whole app looks on this device: light or dark, the accent colour and how tightly things
// are packed. Every utility colour reads a CSS variable (see tailwind.config.js), so a change here
// repaints everything at once and nothing has to re-render.

import { create } from 'zustand';

export type Mode = 'light' | 'dark' | 'system';
export type Accent = 'blue' | 'indigo' | 'violet' | 'rose' | 'orange' | 'emerald' | 'teal';
export type Density = 'compact' | 'comfortable' | 'spacious';
export interface Appearance { mode: Mode; accent: Accent; density: Density }

export const ACCENTS: { id: Accent; name: string; swatch: string }[] = [
  { id: 'blue', name: 'Blue', swatch: '#2563eb' },
  { id: 'indigo', name: 'Indigo', swatch: '#4f46e5' },
  { id: 'violet', name: 'Violet', swatch: '#7c3aed' },
  { id: 'rose', name: 'Rose', swatch: '#e11d48' },
  { id: 'orange', name: 'Orange', swatch: '#ea580c' },
  { id: 'emerald', name: 'Emerald', swatch: '#059669' },
  { id: 'teal', name: 'Teal', swatch: '#0d9488' },
];
export const DENSITIES: { id: Density; name: string; px: number }[] = [
  { id: 'compact', name: 'Compact', px: 14.5 },
  { id: 'comfortable', name: 'Comfortable', px: 16 },
  { id: 'spacious', name: 'Spacious', px: 17 },
];

const KEY = 'meebi.appearance';
const DEFAULTS: Appearance = { mode: 'system', accent: 'blue', density: 'comfortable' };

/** What was saved, with anything unknown or damaged replaced by the default. */
export function readAppearance(raw: string | null | undefined): Appearance {
  let saved: Partial<Appearance> = {};
  try { const p: unknown = raw ? JSON.parse(raw) : {}; if (p && typeof p === 'object') saved = p as Partial<Appearance>; } catch { /* damaged: defaults */ }
  return {
    mode: saved.mode === 'dark' || saved.mode === 'system' || saved.mode === 'light' ? saved.mode : DEFAULTS.mode,
    accent: ACCENTS.some(a => a.id === saved.accent) ? saved.accent! : DEFAULTS.accent,
    density: DENSITIES.some(d => d.id === saved.density) ? saved.density! : DEFAULTS.density,
  };
}

const systemDark = () => typeof matchMedia === 'function' && matchMedia('(prefers-color-scheme: dark)').matches;
/** Whether this setting shows the dark look right now. */
export const isDark = (a: Appearance, system = systemDark()) => a.mode === 'dark' || (a.mode === 'system' && system);

function paint(a: Appearance) {
  if (typeof document === 'undefined') return;
  const root = document.documentElement;
  root.classList.toggle('dark', isDark(a));
  root.style.colorScheme = isDark(a) ? 'dark' : 'light'; // dark scrollbars and form controls in dark mode
  if (a.accent === 'blue') root.removeAttribute('data-accent'); else root.setAttribute('data-accent', a.accent);
  const px = DENSITIES.find(d => d.id === a.density)?.px ?? 16;
  root.style.fontSize = px === 16 ? '' : `${px}px`;
  // the phone's status bar and the installed app's title strip follow the look
  document.querySelector('meta[name="theme-color"]')?.setAttribute('content', isDark(a) ? '#151a25' : '#ffffff');
}

const load = (): Appearance => { try { return readAppearance(localStorage.getItem(KEY)); } catch { return DEFAULTS; } };

/** `dark` is what is showing right now (System resolved), for the few things drawn with their own colours. */
export const useAppearance = create<Appearance & { dark: boolean; set(patch: Partial<Appearance>): void }>((set, get) => ({
  ...load(),
  dark: isDark(load()),
  set(patch) {
    set(patch);
    const { mode, accent, density } = get(), next = { mode, accent, density };
    set({ dark: isDark(next) });
    try { localStorage.setItem(KEY, JSON.stringify(next)); } catch { /* not kept on this device */ }
    paint(next);
  },
}));

/** Paints the saved look before the first frame and follows the device when set to System. */
export function initAppearance() {
  const { mode, accent, density } = useAppearance.getState();
  paint({ mode, accent, density });
  if (typeof matchMedia !== 'function') return;
  matchMedia('(prefers-color-scheme: dark)').addEventListener?.('change', () => {
    const s = useAppearance.getState();
    if (s.mode === 'system') { paint({ mode: s.mode, accent: s.accent, density: s.density }); useAppearance.setState({ dark: isDark(s) }); }
  });
}

/** Light to dark and back (from System, to the opposite of what is showing). */
export function toggleDark() {
  const s = useAppearance.getState();
  s.set({ mode: isDark(s) ? 'light' : 'dark' });
}
