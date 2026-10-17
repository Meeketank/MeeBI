// Accessibility helpers: keyboard focus kept inside an open dialog, arrow keys in menus, and a
// high-contrast theme that is remembered on this device.

import { useEffect, type KeyboardEvent as ReactKeyboardEvent, type RefObject } from 'react';
import './a11y.css';

const KEY = 'meebi.highContrast';
const FOCUSABLE = 'a[href], button:not([disabled]), input:not([disabled]):not([type=hidden]), select:not([disabled]), textarea:not([disabled]), [tabindex]:not([tabindex="-1"]), [contenteditable="true"]';

const visible = (el: HTMLElement) => el.offsetParent !== null || el.getClientRects().length > 0;
/** The elements Tab can reach inside a container, in order. */
export function focusables(root: HTMLElement): HTMLElement[] {
  return [...root.querySelectorAll<HTMLElement>(FOCUSABLE)].filter(visible);
}

/**
 * Keeps Tab and Shift+Tab inside the element while it is open, moves focus into it when it opens
 * (unless something inside already has it) and gives focus back to where it was when it closes.
 */
export function useFocusTrap(ref: RefObject<HTMLElement>) {
  useEffect(() => {
    const root = ref.current;
    if (!root) return;
    const before = document.activeElement as HTMLElement | null;
    const t = window.setTimeout(() => {
      if (root.contains(document.activeElement)) return;
      const list = focusables(root);
      // the first field to fill in, else the first button that is not Close
      (list.find(el => /^(INPUT|SELECT|TEXTAREA)$/.test(el.tagName)) ?? list.find(el => el.getAttribute('aria-label') !== 'Close') ?? list[0] ?? root).focus();
    }, 0);
    const onKey = (e: KeyboardEvent) => {
      if (e.key !== 'Tab') return;
      const list = focusables(root);
      if (!list.length) { e.preventDefault(); return; }
      const first = list[0], last = list[list.length - 1];
      const at = document.activeElement as HTMLElement | null;
      if (e.shiftKey && (at === first || !root.contains(at))) { e.preventDefault(); last.focus(); }
      else if (!e.shiftKey && (at === last || !root.contains(at))) { e.preventDefault(); first.focus(); }
    };
    root.addEventListener('keydown', onKey);
    return () => {
      window.clearTimeout(t);
      root.removeEventListener('keydown', onKey);
      if (before && document.contains(before)) try { before.focus(); } catch { /* it may not take focus any more */ }
    };
  }, [ref]);
}

/** Up and Down (and Home, End) move between the items of a menu. */
export function menuKeys(e: ReactKeyboardEvent<HTMLElement>) {
  if (!['ArrowDown', 'ArrowUp', 'Home', 'End'].includes(e.key)) return;
  const menu = e.currentTarget;
  const items = [...menu.querySelectorAll<HTMLElement>(':scope > [role="menuitem"]:not([disabled])')];
  if (!items.length) return;
  e.preventDefault();
  e.stopPropagation();
  const i = items.indexOf(document.activeElement as HTMLElement);
  const next = e.key === 'Home' ? 0 : e.key === 'End' ? items.length - 1
    : e.key === 'ArrowDown' ? (i + 1) % items.length : (i <= 0 ? items.length - 1 : i - 1);
  items[next].focus();
}

/** Puts focus on a menu's first item when it opens, so the arrow keys work straight away. */
export function focusFirstItem(menu: HTMLElement | null) {
  if (!menu || menu.contains(document.activeElement)) return;
  requestAnimationFrame(() => menu.querySelector<HTMLElement>(':scope > [role="menuitem"]:not([disabled])')?.focus({ preventScroll: true }));
}

export function isHighContrast(): boolean {
  try { return localStorage.getItem(KEY) === 'on'; } catch { return false; }
}

/** Turn the high-contrast theme on or off. It is remembered on this device. */
export function setHighContrast(on: boolean) {
  try { localStorage.setItem(KEY, on ? 'on' : 'off'); } catch { /* private window: it lasts until the page closes */ }
  applyContrast(on);
}

function applyContrast(on: boolean) {
  if (typeof document === 'undefined') return;
  if (on) document.documentElement.dataset.contrast = 'high';
  else delete document.documentElement.dataset.contrast;
}

/** Put the remembered theme back when the app starts. */
export function initA11y() {
  applyContrast(isHighContrast());
}
