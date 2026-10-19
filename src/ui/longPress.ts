// Long-press on touch screens: phones have no right click, so holding a finger on an item opens the
// same menu a right click does. Mouse and pen keep using the normal right click.

import { useRef } from 'react';
import type React from 'react';

const HOLD_MS = 500;
const SLOP_PX = 10;

/**
 * Returns a function that makes the pointer handlers for one item. `open(x, y)` runs when a finger
 * rests on the item without moving; the tap that ends the hold is swallowed so it doesn't also click.
 */
export function useLongPress() {
  const st = useRef<{ timer?: ReturnType<typeof setTimeout>; x: number; y: number; fired: boolean }>({ x: 0, y: 0, fired: false });
  const cancel = () => { if (st.current.timer) clearTimeout(st.current.timer); st.current.timer = undefined; };
  return (open: (x: number, y: number) => void) => ({
    onPointerDown: (e: React.PointerEvent) => {
      if (e.pointerType !== 'touch') return;
      cancel();
      st.current = { x: e.clientX, y: e.clientY, fired: false };
      st.current.timer = setTimeout(() => {
        st.current.timer = undefined;
        st.current.fired = true;
        try { navigator.vibrate?.(10); } catch { /* not every phone can */ }
        open(st.current.x, st.current.y);
      }, HOLD_MS);
    },
    onPointerMove: (e: React.PointerEvent) => {
      if (st.current.timer && Math.hypot(e.clientX - st.current.x, e.clientY - st.current.y) > SLOP_PX) cancel();
    },
    onPointerUp: cancel,
    // the finger lifting after the menu opened is not a tap: no click, so the menu stays open
    onTouchEnd: (e: React.TouchEvent) => { if (st.current.fired && e.cancelable) e.preventDefault(); },
    onPointerCancel: cancel,
    onClickCapture: (e: React.MouseEvent) => {
      if (st.current.fired) { st.current.fired = false; e.preventDefault(); e.stopPropagation(); }
    },
  });
}

/** Stops the phone's own text-selection or link callout from popping up on a long press. */
export const NO_CALLOUT: React.CSSProperties = { WebkitTouchCallout: 'none', WebkitUserSelect: 'none', userSelect: 'none' };
