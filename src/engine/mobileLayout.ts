// Mobile layout (report View > Mobile layout): a phone canvas where visuals sit in one column.
// A page without a phone layout of its own shows every visual in reading order (top to bottom,
// then left to right); once someone places visuals, only those show, in their order and height.

import type { ReportPage, Visual, MobileSlot } from './types';

export const MOBILE_WIDTH = 360;
export const MOBILE_MIN_H = 80;
export const MOBILE_MAX_H = 900;

/** A sensible phone height for a visual: cards are short, charts get room. */
export function defaultMobileHeight(v: Visual): number {
  if (v.type === 'card' || v.type === 'kpi') return 120;
  if (v.type === 'slicer') return v.format.slicerStyle === 'dropdown' ? 90 : 180;
  if (v.type === 'text') return 100;
  return Math.max(180, Math.min(420, v.layout.h * 44));
}

const clampH = (h: number) => Math.max(MOBILE_MIN_H, Math.min(MOBILE_MAX_H, Math.round(h)));

/** Every visual in reading order, the layout used before anyone arranges the phone canvas. */
export function autoMobileLayout(page: ReportPage): MobileSlot[] {
  return [...page.visuals].sort((a, b) => a.layout.y - b.layout.y || a.layout.x - b.layout.x).map(v => ({ visualId: v.id, h: defaultMobileHeight(v) }));
}

/** The visuals a phone shows, with their heights: the page's own layout, or the automatic one. */
export function mobileSlots(page: ReportPage): { visual: Visual; h: number }[] {
  const byId = new Map(page.visuals.map(v => [v.id, v]));
  const slots = page.mobile ?? autoMobileLayout(page);
  return slots.filter(s => byId.has(s.visualId)).map(s => ({ visual: byId.get(s.visualId)!, h: clampH(s.h) }));
}

/** Visuals of the page that are not on the phone canvas yet. */
export function unplacedVisuals(page: ReportPage): Visual[] {
  if (!page.mobile) return [];
  const on = new Set(page.mobile.map(s => s.visualId));
  return page.visuals.filter(v => !on.has(v.id));
}

/** The slots to edit: the page's own, or the automatic ones as a starting point. */
const current = (page: ReportPage) => (page.mobile ?? autoMobileLayout(page)).filter(s => page.visuals.some(v => v.id === s.visualId));

/** Put a visual on the phone canvas at a position (the end when not given); a placed visual moves there. */
export function placeVisual(page: ReportPage, visualId: string, at?: number): ReportPage {
  const v = page.visuals.find(x => x.id === visualId);
  if (!v) return page;
  const slots = current(page);
  const was = slots.findIndex(s => s.visualId === visualId);
  const slot = was >= 0 ? slots[was] : { visualId, h: defaultMobileHeight(v) };
  const rest = slots.filter(s => s.visualId !== visualId);
  let i = at ?? rest.length;
  if (was >= 0 && at !== undefined && at > was) i -= 1;
  i = Math.max(0, Math.min(rest.length, i));
  return { ...page, mobile: [...rest.slice(0, i), slot, ...rest.slice(i)] };
}

/** Move a placed visual up (-1) or down (+1). */
export function moveVisual(page: ReportPage, visualId: string, dir: -1 | 1): ReportPage {
  const slots = current(page);
  const i = slots.findIndex(s => s.visualId === visualId), j = i + dir;
  if (i < 0 || j < 0 || j >= slots.length) return page;
  const next = slots.slice();
  [next[i], next[j]] = [next[j], next[i]];
  return { ...page, mobile: next };
}

export function removeFromMobile(page: ReportPage, visualId: string): ReportPage {
  return { ...page, mobile: current(page).filter(s => s.visualId !== visualId) };
}

export function resizeMobile(page: ReportPage, visualId: string, h: number): ReportPage {
  return { ...page, mobile: current(page).map(s => (s.visualId === visualId ? { ...s, h: clampH(h) } : s)) };
}

/** Back to the automatic layout. */
export function resetMobile(page: ReportPage): ReportPage {
  const next: ReportPage = { ...page };
  delete next.mobile;
  return next;
}

/** Whether the screen is narrow enough to present the phone layout. */
export const isPhoneWidth = (width: number) => width < 768;

/** One row of the automatic phone view: one visual across, or two small ones side by side. */
export interface PhoneRow { items: { visual: Visual; h: number }[] }

const SMALL: Visual['type'][] = ['card', 'kpi', 'gauge', 'button'];

/** How a visual looks on a phone when nobody arranged the phone layout: slicers become one row of tap-able tiles. */
export function phoneVisual(v: Visual): Visual {
  if (v.type !== 'slicer') return v;
  const style = v.format.slicerStyle ?? 'list';
  return style === 'list' || style === 'buttons' ? { ...v, format: { ...v.format, slicerStyle: 'horizontal' } } : v;
}

/** A phone height for a visual in the automatic phone view: compact filters and figures, roomy charts. */
export function phoneHeight(v: Visual): number {
  if (v.type === 'slicer') return v.format.slicerStyle === 'between' ? 120 : 84;
  if (SMALL.includes(v.type)) return v.type === 'gauge' ? 170 : 128;
  if (v.type === 'text') return Math.max(80, Math.min(240, v.layout.h * 30));
  if (v.type === 'table' || v.type === 'matrix') return 380;
  if (v.type === 'multiCard') return 220;
  return 300;
}

/**
 * The phone view of a page. A page with its own phone layout keeps it exactly (one visual per row, its heights).
 * Otherwise visuals go in reading order, compact: slicers as tile rows, and cards two to a row.
 */
export function phoneRows(page: ReportPage): PhoneRow[] {
  if (page.mobile) return mobileSlots(page).map(s => ({ items: [s] }));
  const rows: PhoneRow[] = [];
  let pending: { visual: Visual; h: number } | null = null;
  for (const { visual } of mobileSlots(page)) {
    const v = phoneVisual(visual);
    const item = { visual: v, h: phoneHeight(v) };
    if (SMALL.includes(v.type)) {
      if (pending) { rows.push({ items: [pending, item] }); pending = null; } else pending = item;
      continue;
    }
    if (pending) { rows.push({ items: [pending] }); pending = null; }
    rows.push({ items: [item] });
  }
  if (pending) rows.push({ items: [pending] });
  return rows;
}
