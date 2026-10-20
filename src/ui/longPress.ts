// Long-press on iPhone and iPad: Safari there never sends a right click (Android's browser does, on
// its own, when a finger rests on something). So a finger held still on anything that has a
// right-click menu (sheet tabs, report page tabs, charts, table headers, pivots…) opens that same menu.

const HOLD_MS = 500;
const SLOP_PX = 10;

/** iPhone, iPod and iPad (iPadOS says it is a Mac, but a Mac has no touch screen). */
export function isAppleTouch(): boolean {
  if (typeof navigator === 'undefined') return false;
  return /iPad|iPhone|iPod/.test(navigator.userAgent) || (/Macintosh/.test(navigator.userAgent) && navigator.maxTouchPoints > 1);
}

/** Any touch-capable device (iOS, Android, Windows touch tablet, or browser emulator). */
export function isTouchDevice(): boolean {
  if (typeof window === 'undefined') return false;
  return (
    'ontouchstart' in window ||
    (typeof navigator !== 'undefined' && (navigator.maxTouchPoints > 0 || isAppleTouch()))
  );
}

/**
 * Once, at start-up: a finger held still for half a second sends the right-click event to whatever
 * is under it. When something opens its menu for it, the lift of the finger is not also taken as a tap.
 * Parts that already handle a held finger themselves (the sheet grid) mark themselves `data-own-long-press`.
 */
export function installLongPress(force = false) {
  if (typeof window === 'undefined') return;
  if (!force && !isTouchDevice()) return;
  let timer: ReturnType<typeof setTimeout> | undefined;
  let start = { x: 0, y: 0 };
  let handled = false;
  let liftedAt = 0;
  const cancel = () => { if (timer) clearTimeout(timer); timer = undefined; };

  document.addEventListener('touchstart', e => {
    cancel();
    handled = false;
    if (e.touches.length !== 1) return;
    const t = e.touches[0];
    const target = e.target as Element | null;
    if (!target || target.closest('input, textarea, select, [contenteditable="true"], [data-own-long-press]')) return;
    start = { x: t.clientX, y: t.clientY };
    timer = setTimeout(() => {
      timer = undefined;
      const ev = new MouseEvent('contextmenu', { bubbles: true, cancelable: true, composed: true, view: window, button: 2, buttons: 2, clientX: start.x, clientY: start.y, screenX: start.x, screenY: start.y });
      target.dispatchEvent(ev);
      handled = true;
      try { window.getSelection()?.removeAllRanges(); } catch { /* nothing selected */ }
      try { navigator.vibrate?.([15]); } catch { /* not every phone can */ }
    }, HOLD_MS);
  }, { passive: true, capture: true });

  document.addEventListener('touchmove', e => {
    if (!timer) return;
    const t = e.touches[0];
    if (e.touches.length !== 1 || !t || Math.hypot(t.clientX - start.x, t.clientY - start.y) > SLOP_PX) cancel();
  }, { passive: true, capture: true });

  // the finger lifting after a menu opened is not a tap: no click, so the menu stays open
  document.addEventListener('touchend', e => {
    cancel();
    if (!handled) return;
    handled = false;
    liftedAt = Date.now();
    if (e.cancelable) e.preventDefault();
  }, { passive: false, capture: true });
  document.addEventListener('touchcancel', cancel, { passive: true, capture: true });
  // in case the phone still sends that tap: only a real one, straight after the lift (a download's own click is left alone)
  document.addEventListener('click', e => {
    if (e.isTrusted && Date.now() - liftedAt < 600) { liftedAt = 0; e.preventDefault(); e.stopPropagation(); }
  }, true);
}
