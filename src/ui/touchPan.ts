import { useEffect, useRef, type RefObject } from 'react';

// Finger scrolling for the big grids (the sheet and big tables) on phones and tablets.
//
// Left to the browser, a grid that scrolls both ways flew much too far on an iPhone: a short flick
// carried on for hundreds of rows, and a swipe down also slid sideways across dozens of columns,
// because Safari does not hold a scroll to one direction. Here the grid follows the finger exactly,
// a mostly up-and-down swipe only moves up and down (and the same sideways), and a flick glides on
// for a short, capped distance before it settles.

/** How far a finger moves before it counts as a scroll and not a tap (matches the grid's tap test). */
export const PAN_SLOP_PX = 10;
/** A swipe within this ratio of straight counts as straight, and is held to that one direction. */
export const AXIS_LOCK_RATIO = 1.6;
/** Fastest glide after a flick, in pixels per millisecond. */
export const MAX_FLING_SPEED = 2.4;
/** How quickly a glide slows down: the time it takes to lose about two thirds of its speed. */
export const FLING_TIME_MS = 280;
/** A finger that stops for this long before it lifts leaves no glide. */
const STILL_MS = 70;

export type Axis = 'x' | 'y' | 'xy';

/** The direction a swipe is held to, from how far it has gone each way. */
export function lockAxis(dx: number, dy: number): Axis {
  const ax = Math.abs(dx), ay = Math.abs(dy);
  if (ay >= ax * AXIS_LOCK_RATIO) return 'y';
  if (ax >= ay * AXIS_LOCK_RATIO) return 'x';
  return 'xy';
}

/** The speed a glide starts with, from the finger's last moments (pixels per ms, capped). */
export function flingVelocity(samples: { t: number; x: number; y: number }[], now: number): { vx: number; vy: number } {
  const last = samples[samples.length - 1];
  if (!last || now - last.t > STILL_MS) return { vx: 0, vy: 0 };
  const recent = samples.filter(s => last.t - s.t <= 100);
  const first = recent[0];
  const dt = last.t - first.t;
  if (dt < 8) return { vx: 0, vy: 0 };
  const cap = (v: number) => Math.max(-MAX_FLING_SPEED, Math.min(MAX_FLING_SPEED, v));
  return { vx: cap((last.x - first.x) / dt), vy: cap((last.y - first.y) / dt) };
}

/** How far a glide goes in total, from its starting speed. */
export const flingDistance = (v: number) => v * FLING_TIME_MS;

/** True when the finger landed on something that drags itself (a fill handle, a resize bar, a selected chart). */
function ownsTouch(target: EventTarget | null, root: HTMLElement): boolean {
  let n = target instanceof Element ? target : null;
  while (n && n !== root) {
    if (getComputedStyle(n).touchAction === 'none') return true;
    n = n.parentElement;
  }
  return false;
}

/**
 * Scroll `ref` by finger, held to one direction with a short glide. The element should have
 * `touch-action: none` so the browser leaves the scrolling to this. `skip` says when the grid's own
 * touch handling (a drag-select, an open long-press menu) has the finger instead.
 */
export function useTouchPan(ref: RefObject<HTMLElement | null>, skip?: () => boolean) {
  const skipRef = useRef(skip);
  skipRef.current = skip;
  const on = useRef<{ el: HTMLElement; off: () => void } | null>(null);
  // the element can appear after the first render (a table still loading), so check after every render
  useEffect(() => {
    const el = ref.current;
    if (on.current?.el === el) return;
    on.current?.off();
    on.current = el ? { el, off: attach(el, () => !!skipRef.current?.()) } : null;
  });
  useEffect(() => () => { on.current?.off(); on.current = null; }, []);
}

function attach(el: HTMLElement, skip: () => boolean): () => void {
  let pan: { x0: number; y0: number; x: number; y: number; axis: Axis | null; samples: { t: number; x: number; y: number }[] } | null = null;
  let frame = 0;
  const stopGlide = () => { cancelAnimationFrame(frame); frame = 0; };

  const glide = (vx: number, vy: number) => {
    let last = performance.now();
    const step = (now: number) => {
      const dt = Math.min(48, now - last);
      last = now;
      const decay = Math.exp(-dt / FLING_TIME_MS);
      const l0 = el.scrollLeft, t0 = el.scrollTop;
      el.scrollLeft = l0 - vx * dt;
      el.scrollTop = t0 - vy * dt;
      // an edge stops the glide in that direction
      if (el.scrollLeft === l0) vx = 0;
      if (el.scrollTop === t0) vy = 0;
      vx *= decay; vy *= decay;
      if (Math.abs(vx) < 0.02 && Math.abs(vy) < 0.02) { frame = 0; return; }
      frame = requestAnimationFrame(step);
    };
    frame = requestAnimationFrame(step);
  };

  const start = (e: TouchEvent) => {
    // a touch that stops a glide only stops it: the grid reads this and does not take it as a tap
    if (frame) el.dataset.glideStopped = '1'; else delete el.dataset.glideStopped;
    stopGlide();
    pan = null;
    if (e.touches.length !== 1 || ownsTouch(e.target, el)) return;
    const t = e.touches[0];
    pan = { x0: t.clientX, y0: t.clientY, x: t.clientX, y: t.clientY, axis: null, samples: [{ t: performance.now(), x: t.clientX, y: t.clientY }] };
  };
  const move = (e: TouchEvent) => {
    if (!pan) return;
    if (e.touches.length !== 1 || skip()) { pan = null; return; }
    const t = e.touches[0];
    if (!pan.axis) {
      const dx = t.clientX - pan.x0, dy = t.clientY - pan.y0;
      if (Math.hypot(dx, dy) < PAN_SLOP_PX) return;
      pan.axis = lockAxis(dx, dy);
      pan.x = t.clientX; pan.y = t.clientY;
      pan.samples = [];
    }
    if (e.cancelable) e.preventDefault();
    const dx = pan.axis === 'y' ? 0 : t.clientX - pan.x;
    const dy = pan.axis === 'x' ? 0 : t.clientY - pan.y;
    pan.x = t.clientX; pan.y = t.clientY;
    if (dx) el.scrollLeft -= dx;
    if (dy) el.scrollTop -= dy;
    const now = performance.now();
    pan.samples.push({ t: now, x: t.clientX, y: t.clientY });
    if (pan.samples.length > 12) pan.samples.shift();
  };
  const end = () => {
    const p = pan;
    pan = null;
    if (!p?.axis) return;
    const v = flingVelocity(p.samples, performance.now());
    const vx = p.axis === 'y' ? 0 : v.vx, vy = p.axis === 'x' ? 0 : v.vy;
    if (vx || vy) glide(vx, vy);
  };
  el.addEventListener('touchstart', start, { passive: true });
  el.addEventListener('touchmove', move, { passive: false });
  el.addEventListener('touchend', end);
  el.addEventListener('touchcancel', end);
  return () => {
    stopGlide();
    el.removeEventListener('touchstart', start); el.removeEventListener('touchmove', move);
    el.removeEventListener('touchend', end); el.removeEventListener('touchcancel', end);
  };
}
