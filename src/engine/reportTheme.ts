// Report themes: built-in colour sets, and reading or writing Power BI theme files.

import type { ReportTheme } from './types';

export const DEFAULT_THEME: ReportTheme = {
  name: 'Default',
  dataColors: ['#2a78d6', '#eb6834', '#1baf7a', '#eda100', '#e87ba4', '#008300', '#4a3aa7', '#e34948'],
  background: '#f1f5f9', card: '#ffffff', foreground: '#0f172a', muted: '#64748b', grid: '#eef1f5', border: '#e2e8f0',
  accent: '#2563eb', good: '#047857', bad: '#b91c1c',
};

export const THEMES: ReportTheme[] = [
  DEFAULT_THEME,
  {
    name: 'Executive', dataColors: ['#1f3b73', '#3f7cac', '#95afc0', '#c8963e', '#7a8b99', '#5d4e8c', '#2e8b57', '#b5524a'],
    background: '#eef1f5', card: '#ffffff', foreground: '#1b2a41', muted: '#5b6b7f', grid: '#e8ecf2', border: '#d5dce6', accent: '#1f3b73', good: '#2e7d32', bad: '#c62828',
  },
  {
    name: 'Ocean', dataColors: ['#006d77', '#0096c7', '#48cae4', '#f4a261', '#2a9d8f', '#264653', '#e76f51', '#8ab17d'],
    background: '#eaf4f6', card: '#ffffff', foreground: '#0b2f36', muted: '#4f6d73', grid: '#e3eef0', border: '#cfe3e7', accent: '#0077b6', good: '#2a9d8f', bad: '#d1495b',
  },
  {
    name: 'Sunset', dataColors: ['#d1495b', '#edae49', '#00798c', '#30638e', '#7b2d26', '#f08a4b', '#6a4c93', '#8aa29e'],
    background: '#fbf3ec', card: '#ffffff', foreground: '#3a1f1d', muted: '#7a5f58', grid: '#f3e8e0', border: '#ead9cc', accent: '#d1495b', good: '#00798c', bad: '#b23a48',
  },
  {
    name: 'Forest', dataColors: ['#2d6a4f', '#95d5b2', '#b08968', '#40916c', '#dda15e', '#606c38', '#1b4332', '#bc6c25'],
    background: '#eff4ef', card: '#ffffff', foreground: '#1b2e22', muted: '#5a6e60', grid: '#e5ede6', border: '#d3e0d5', accent: '#2d6a4f', good: '#2d6a4f', bad: '#bc4749',
  },
  {
    name: 'Mono', dataColors: ['#1e293b', '#475569', '#64748b', '#94a3b8', '#0f766e', '#b45309', '#334155', '#cbd5e1'],
    background: '#f4f4f5', card: '#ffffff', foreground: '#18181b', muted: '#71717a', grid: '#ececee', border: '#e4e4e7', accent: '#0f766e', good: '#0f766e', bad: '#b91c1c',
  },
  {
    name: 'Colour blind safe', dataColors: ['#0072b2', '#e69f00', '#009e73', '#cc79a7', '#56b4e9', '#d55e00', '#f0e442', '#000000'],
    background: '#f5f5f5', card: '#ffffff', foreground: '#111111', muted: '#555555', grid: '#ebebeb', border: '#dddddd', accent: '#0072b2', good: '#009e73', bad: '#d55e00',
  },
  {
    name: 'Midnight', dark: true, dataColors: ['#60a5fa', '#f59e0b', '#34d399', '#f472b6', '#a78bfa', '#fb7185', '#2dd4bf', '#facc15'],
    background: '#0b1220', card: '#141c2e', foreground: '#e5e7eb', muted: '#94a3b8', grid: '#243049', border: '#243049', accent: '#60a5fa', good: '#34d399', bad: '#f87171',
  },
  {
    name: 'Innovate', dataColors: ['#0b6e4f', '#08a045', '#6bbf59', '#ddb771', '#e4572e', '#29335c', '#f3a712', '#a8c686'],
    background: '#f4f7f4', card: '#ffffff', foreground: '#1f2937', muted: '#6b7280', grid: '#eceff3', border: '#e2e6ec', accent: '#0b6e4f', good: '#2e7d32', bad: '#c62828',
  },
  {
    name: 'Bloom', dataColors: ['#c94277', '#f2a1b9', '#9b5de5', '#f15bb5', '#00bbf9', '#00f5d4', '#fee440', '#6d597a'],
    background: '#fbf3f6', card: '#ffffff', foreground: '#1f2937', muted: '#6b7280', grid: '#eceff3', border: '#e2e6ec', accent: '#c94277', good: '#2e7d32', bad: '#c62828',
  },
  {
    name: 'Tidal', dataColors: ['#094074', '#3c6997', '#5adbff', '#ffdd4a', '#fe9000', '#2ec4b6', '#7d5ba6', '#a0c4e2'],
    background: '#eef4f9', card: '#ffffff', foreground: '#1f2937', muted: '#6b7280', grid: '#eceff3', border: '#e2e6ec', accent: '#094074', good: '#2e7d32', bad: '#c62828',
  },
  {
    name: 'Temperature', dataColors: ['#d7191c', '#fdae61', '#ffffbf', '#abd9e9', '#2c7bb6', '#f46d43', '#74add1', '#4575b4'],
    background: '#f7f7f7', card: '#ffffff', foreground: '#1f2937', muted: '#6b7280', grid: '#eceff3', border: '#e2e6ec', accent: '#d7191c', good: '#2e7d32', bad: '#c62828',
  },
  {
    name: 'Solar', dataColors: ['#f9a825', '#ff7043', '#ffca28', '#8d6e63', '#ef6c00', '#5d4037', '#fdd835', '#a1887f'],
    background: '#fffaf0', card: '#ffffff', foreground: '#1f2937', muted: '#6b7280', grid: '#eceff3', border: '#e2e6ec', accent: '#f9a825', good: '#2e7d32', bad: '#c62828',
  },
  {
    name: 'Divergent', dataColors: ['#3a86ff', '#ff006e', '#8338ec', '#fb5607', '#ffbe0b', '#06d6a0', '#118ab2', '#ef476f'],
    background: '#f6f6fb', card: '#ffffff', foreground: '#1f2937', muted: '#6b7280', grid: '#eceff3', border: '#e2e6ec', accent: '#3a86ff', good: '#2e7d32', bad: '#c62828',
  },
  {
    name: 'Storm', dataColors: ['#3d5a80', '#98c1d9', '#ee6c4d', '#293241', '#e0fbfc', '#5c677d', '#7d8597', '#c9ada7'],
    background: '#eef0f3', card: '#ffffff', foreground: '#1f2937', muted: '#6b7280', grid: '#eceff3', border: '#e2e6ec', accent: '#3d5a80', good: '#2e7d32', bad: '#c62828',
  },
  {
    name: 'Classic', dataColors: ['#01b8aa', '#374649', '#fd625e', '#f2c80f', '#5f6b6d', '#8ad4eb', '#fe9666', '#a66999'],
    background: '#ffffff', card: '#ffffff', foreground: '#1f2937', muted: '#6b7280', grid: '#eceff3', border: '#e2e6ec', accent: '#01b8aa', good: '#2e7d32', bad: '#c62828',
  },
  {
    name: 'City park', dataColors: ['#4a7c59', '#8fc0a9', '#c8d5b9', '#faf3dd', '#68b0ab', '#335c67', '#e09f3e', '#9e2a2b'],
    background: '#f3f6f0', card: '#ffffff', foreground: '#1f2937', muted: '#6b7280', grid: '#eceff3', border: '#e2e6ec', accent: '#4a7c59', good: '#2e7d32', bad: '#c62828',
  },
  {
    name: 'Classroom', dataColors: ['#4062bb', '#59c3c3', '#ebebeb', '#f45b69', '#52489c', '#f7b267', '#2ec4b6', '#8a5a44'],
    background: '#f5f6fa', card: '#ffffff', foreground: '#1f2937', muted: '#6b7280', grid: '#eceff3', border: '#e2e6ec', accent: '#4062bb', good: '#2e7d32', bad: '#c62828',
  },
  {
    name: 'Electric', dataColors: ['#00b2ff', '#ff00a8', '#7cff00', '#ffd400', '#7b00ff', '#00ffd1', '#ff5c00', '#0047ff'],
    background: '#f4f6ff', card: '#ffffff', foreground: '#1f2937', muted: '#6b7280', grid: '#eceff3', border: '#e2e6ec', accent: '#00b2ff', good: '#2e7d32', bad: '#c62828',
  },
  {
    name: 'Accessible city', dataColors: ['#1f77b4', '#ff7f0e', '#2ca02c', '#d62728', '#9467bd', '#8c564b', '#e377c2', '#7f7f7f'],
    background: '#f7f7f7', card: '#ffffff', foreground: '#1f2937', muted: '#6b7280', grid: '#eceff3', border: '#e2e6ec', accent: '#1f77b4', good: '#2e7d32', bad: '#c62828',
  },
  {
    name: 'Twilight', dark: true, dataColors: ['#a78bfa', '#f472b6', '#38bdf8', '#fbbf24', '#34d399', '#fb7185', '#818cf8', '#2dd4bf'],
    background: '#1a1033', card: '#251846', foreground: '#ede9fe', muted: '#b4a9d6', grid: '#3a2b63', border: '#3a2b63', accent: '#a78bfa', good: '#34d399', bad: '#fb7185',
  },
  {
    name: 'High contrast', dark: true, dataColors: ['#ffff00', '#00ffff', '#ff7f50', '#7cfc00', '#ff69b4', '#ffffff', '#1e90ff', '#ffa500'],
    background: '#000000', card: '#000000', foreground: '#ffffff', muted: '#e5e5e5', grid: '#3a3a3a', border: '#ffffff', accent: '#ffff00', good: '#7cfc00', bad: '#ff5555',
  },
];

const HEX = /^#(?:[0-9a-f]{3}|[0-9a-f]{6})$/i;
const hex = (v: unknown): string | undefined => {
  if (typeof v === 'string' && HEX.test(v.trim())) return v.trim().toLowerCase();
  // Power BI also accepts { solid: { color } }
  if (v && typeof v === 'object' && 'solid' in v) return hex((v as { solid?: { color?: unknown } }).solid?.color);
  return undefined;
};

/** Relative luminance (0 dark .. 1 light) of a #rgb or #rrggbb colour. */
export function luminance(color: string): number {
  let h = color.replace('#', '');
  if (h.length === 3) h = h.split('').map(c => c + c).join('');
  const ch = [0, 2, 4].map(i => parseInt(h.slice(i, i + 2), 16) / 255).map(c => (c <= 0.03928 ? c / 12.92 : ((c + 0.055) / 1.055) ** 2.4));
  return 0.2126 * ch[0] + 0.7152 * ch[1] + 0.0722 * ch[2];
}

/** Mix two colours; t = 0 gives a, 1 gives b. */
export function mix(a: string, b: string, t: number): string {
  const p = (c: string) => { let h = c.replace('#', ''); if (h.length === 3) h = h.split('').map(x => x + x).join(''); return [0, 2, 4].map(i => parseInt(h.slice(i, i + 2), 16)); };
  const x = p(a), y = p(b);
  return '#' + x.map((v, i) => Math.round(v + (y[i] - v) * t).toString(16).padStart(2, '0')).join('');
}

/**
 * Read a Power BI theme file (or a MeeBI one). Only the colours are used; anything missing
 * comes from the default theme so a partial file still gives a complete, readable theme.
 */
export function parseTheme(json: string): ReportTheme | string {
  let o: Record<string, unknown>;
  try { o = JSON.parse(json); } catch { return 'This file is not a valid theme (it is not JSON).'; }
  if (!o || typeof o !== 'object') return 'This file is not a valid theme.';
  const dataColors = Array.isArray(o.dataColors) ? (o.dataColors as unknown[]).map(hex).filter((c): c is string => !!c) : [];
  if (!dataColors.length) return 'The theme has no dataColors list, so there are no chart colours to use.';
  // Power BI's "background" is the visual background; MeeBI files add "canvas" for the page behind
  const card = hex(o.card) ?? hex(o.background) ?? '#ffffff';
  const dark = luminance(card) < 0.2;
  const base = dark ? THEMES.find(t => t.name === 'Midnight')! : DEFAULT_THEME;
  const foreground = hex(o.foreground) ?? base.foreground;
  const background = hex(o.canvas) ?? mix(card, foreground, dark ? 0.12 : 0.05);
  return {
    name: typeof o.name === 'string' && o.name.trim() ? o.name.trim().slice(0, 60) : 'Imported theme',
    dataColors: dataColors.slice(0, 20),
    background, card, foreground,
    muted: hex(o.muted) ?? hex(o.foregroundNeutralSecondary) ?? mix(foreground, card, 0.45),
    grid: hex(o.grid) ?? mix(card, foreground, 0.08),
    border: hex(o.border) ?? mix(card, foreground, 0.14),
    accent: hex(o.accent) ?? hex(o.tableAccent) ?? dataColors[0],
    good: hex(o.good) ?? base.good,
    bad: hex(o.bad) ?? base.bad,
    dark,
  };
}

/** A theme as a Power BI theme file (also readable back by parseTheme). */
export function themeToJson(t: ReportTheme): string {
  return JSON.stringify({
    name: t.name, dataColors: t.dataColors, background: t.card, foreground: t.foreground, tableAccent: t.accent,
    good: t.good, bad: t.bad, neutral: t.muted,
    // MeeBI extras (ignored by Power BI)
    canvas: t.background, card: t.card, muted: t.muted, grid: t.grid, border: t.border, accent: t.accent,
  }, null, 2);
}
