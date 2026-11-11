import { useEffect, useRef, type RefObject } from 'react';

// Calm finger scrolling for phones and tablets, everywhere in the app.
//
// Left to the browser, scrolling on an iPhone flew much too far: a short flick on the sheet carried on
// for thousands of rows, a swipe down also slid sideways across dozens of columns (Safari does not hold
// a scroll to one direction), and repeated flicks kept speeding up. Here whatever scrolls follows the
// finger exactly, a mostly up-and-down swipe only moves up and down (and the same sideways), and a
// flick glides on for a short, capped distance and settles, the same every time.
//
// The sheet and big tables use `useTouchPan` (they have their own taps, drags and long-press menus);
// every other scrolling area (report pages, dashboards, lists, menus, dialogs) is handled once for the
// whole page by `installCalmScroll`.

/** How far a finger moves before it counts as a scroll and not a tap (matches the grid's tap test). */
export const PAN_SLOP_PX = 10;
/** Below this the browser is left alone, so a slightly shaky tap is still a tap. */
const HOLD_PX = 3;
/** A swipe within this ratio of straight counts as straight, and is held to that one direction. */
export const AXIS_LOCK_RATIO = 1.6;
/** Fastest glide after a flick, in pixels per millisecond. */
export const MAX_FLING_SPEED = 1.6;
/** How quickly a glide slows down: the time it takes to lose about two thirds of its speed. */
export const FLING_TIME_MS = 240;
/** A finger that stops for this long before it lifts leaves no glide. */
const STILL_MS = 70;

export type Axis = 'x' | 'y' | 'xy';
type Sample = { t: number; x: number; y: number };

/**
 * What a finger moves. For an ordinary box it is the box's own scroll; the sheet instead moves its
 * picture straight from its own scroll position (see Grid.tsx), which stays smooth on an iPhone where
 * moving a scroll box under a pinned layer jerks.
 */
export interface PanTarget {
  pos(): { x: number; y: number };
  /** Move to a place (clamped by the target); returns where it ended up. */
  to(x: number, y: number): { x: number; y: number };
  /** The finger and any glide are done. */
  settle?(): void;
}

export function boxTarget(el: HTMLElement): PanTarget {
  return {
    pos: () => ({ x: el.scrollLeft, y: el.scrollTop }),
    to: (x, y) => { el.scrollLeft = x; el.scrollTop = y; return { x: el.scrollLeft, y: el.scrollTop }; },
  };
}

/** The direction a swipe is held to, from how far it has gone each way. */
export function lockAxis(dx: number, dy: number): Axis {
  const ax = Math.abs(dx), ay = Math.abs(dy);
  if (ay >= ax * AXIS_LOCK_RATIO) return 'y';
  if (ax >= ay * AXIS_LOCK_RATIO) return 'x';
  return 'xy';
}

/** The speed a glide starts with, from the finger's last moments (pixels per ms, capped). */
export function flingVelocity(samples: Sample[], now: number): { vx: number; vy: number } {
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
function ownsTouch(target: EventTarget | null, root: Element | null): boolean {
  let n = target instanceof Element ? target : null;
  while (n && n !== root) {
    if (getComputedStyle(n).touchAction === 'none') return true;
    n = n.parentElement;
  }
  return false;
}

/** Can this element scroll along this axis (it overflows, and its style lets it scroll)? */
export function scrollsAlong(el: Element, axis: 'x' | 'y'): boolean {
  const cs = getComputedStyle(el);
  const ov = axis === 'y' ? cs.overflowY : cs.overflowX;
  if (ov !== 'auto' && ov !== 'scroll') return false;
  return axis === 'y' ? el.scrollHeight > el.clientHeight + 1 : el.scrollWidth > el.clientWidth + 1;
}

/** The nearest box around `target` that can scroll the way the finger is going. */
function scrollerFor(target: Element, axis: Axis): HTMLElement | null {
  for (let n: Element | null = target; n && n !== document.documentElement; n = n.parentElement) {
    if (!(n instanceof HTMLElement)) continue;
    if (axis === 'xy' ? scrollsAlong(n, 'y') || scrollsAlong(n, 'x') : scrollsAlong(n, axis)) return n;
  }
  return null;
}

/**
 * One finger's scroll, from touchstart to lift, and the glide after it. `resolve` picks the box to
 * scroll once the direction is known; `skip` says the finger now belongs to something else.
 */
function panner(resolve: (target: Element, axis: Axis) => PanTarget | null, skip: () => boolean) {
  let pan: { target: Element; x0: number; y0: number; x: number; y: number; axis: Axis | null; to: PanTarget | null; samples: Sample[] } | null = null;
  let frame = 0;
  let gliding: PanTarget | null = null;
  const stopGlide = () => {
    cancelAnimationFrame(frame); frame = 0;
    const g = gliding; gliding = null;
    g?.settle?.();
  };

  // whole pixels are kept apart from the fraction, so a slow glide does not stall on rounding
  const glide = (to: PanTarget, vx: number, vy: number) => {
    let last = performance.now();
    let { x: fx, y: fy } = to.pos();
    gliding = to;
    const step = (now: number) => {
      const dt = Math.min(48, now - last);
      last = now;
      fx -= vx * dt; fy -= vy * dt;
      const at = to.to(fx, fy);
      // an edge stops the glide in that direction
      if (Math.abs(at.x - fx) > 1) { vx = 0; fx = at.x; }
      if (Math.abs(at.y - fy) > 1) { vy = 0; fy = at.y; }
      const decay = Math.exp(-dt / FLING_TIME_MS);
      vx *= decay; vy *= decay;
      if (Math.abs(vx) < 0.02 && Math.abs(vy) < 0.02) { frame = 0; gliding = null; to.settle?.(); return; }
      frame = requestAnimationFrame(step);
    };
    frame = requestAnimationFrame(step);
  };

  return {
    /** Returns the target whose glide this touch stopped, if any. */
    start(e: TouchEvent, owner: Element | null): PanTarget | null {
      const stopped = frame ? gliding : null;
      stopGlide();
      pan = null;
      const target = e.target instanceof Element ? e.target : null;
      if (!target || e.touches.length !== 1 || ownsTouch(target, owner)) return stopped;
      const t = e.touches[0];
      pan = { target, x0: t.clientX, y0: t.clientY, x: t.clientX, y: t.clientY, axis: null, to: null, samples: [] };
      return stopped;
    },
    move(e: TouchEvent) {
      if (!pan) return;
      if (e.touches.length !== 1 || skip()) { const to = pan.to; pan = null; to?.settle?.(); return; }
      // the browser already took this scroll (it can no longer be held back): leave it to the browser
      if (!e.cancelable) { pan = null; return; }
      const t = e.touches[0];
      const dx0 = t.clientX - pan.x0, dy0 = t.clientY - pan.y0;
      if (!pan.axis) {
        const d = Math.hypot(dx0, dy0);
        // keep the browser's own scroll from ever starting, while a tap stays a tap
        if (d >= HOLD_PX) e.preventDefault();
        if (d < PAN_SLOP_PX) return;
        pan.axis = lockAxis(dx0, dy0);
        pan.to = resolve(pan.target, pan.axis);
        pan.x = t.clientX; pan.y = t.clientY;
      }
      e.preventDefault();
      const to = pan.to;
      if (!to) return;
      const dx = pan.axis === 'y' ? 0 : t.clientX - pan.x;
      const dy = pan.axis === 'x' ? 0 : t.clientY - pan.y;
      pan.x = t.clientX; pan.y = t.clientY;
      if (dx || dy) { const at = to.pos(); to.to(at.x - dx, at.y - dy); }
      pan.samples.push({ t: performance.now(), x: t.clientX, y: t.clientY });
      if (pan.samples.length > 12) pan.samples.shift();
    },
    end() {
      const p = pan;
      pan = null;
      if (!p?.axis || !p.to) return;
      const v = flingVelocity(p.samples, performance.now());
      const vx = p.axis === 'y' ? 0 : v.vx, vy = p.axis === 'x' ? 0 : v.vy;
      if (vx || vy) glide(p.to, vx, vy); else p.to.settle?.();
    },
    stop: stopGlide,
    /** Forget this finger and stop any glide. */
    cancel() { pan = null; stopGlide(); },
  };
}

/**
 * Scroll `ref` by finger, held to one direction with a short glide. The element should have
 * `touch-action: none` so the browser leaves the scrolling to this. `skip` says when the grid's own
 * touch handling (a drag-select, an open long-press menu) has the finger instead.
 */
export function useTouchPan(ref: RefObject<HTMLElement | null>, skip?: () => boolean, target?: PanTarget) {
  const skipRef = useRef(skip);
  skipRef.current = skip;
  const targetRef = useRef(target);
  targetRef.current = target;
  const on = useRef<{ el: HTMLElement; off: () => void } | null>(null);
  // the element can appear after the first render (a table still loading), so check after every render
  useEffect(() => {
    const el = ref.current;
    if (on.current?.el === el) return;
    on.current?.off();
    on.current = el ? { el, off: attach(el, () => !!skipRef.current?.(), () => targetRef.current ?? boxTarget(el)) } : null;
  });
  useEffect(() => () => { on.current?.off(); on.current = null; }, []);
}

function attach(el: HTMLElement, skip: () => boolean, target: () => PanTarget): () => void {
  const p = panner(() => target(), skip);
  // the page-wide scrolling below leaves this box to us
  el.dataset.touchPan = '1';
  const start = (e: TouchEvent) => {
    // a touch that stops a glide only stops it: the grid reads this and does not take it as a tap
    if (p.start(e, el)) el.dataset.glideStopped = '1'; else delete el.dataset.glideStopped;
  };
  const move = (e: TouchEvent) => p.move(e);
  const end = () => p.end();
  el.addEventListener('touchstart', start, { passive: true });
  el.addEventListener('touchmove', move, { passive: false });
  el.addEventListener('touchend', end);
  el.addEventListener('touchcancel', end);
  return () => {
    p.stop();
    delete el.dataset.touchPan;
    el.removeEventListener('touchstart', start); el.removeEventListener('touchmove', move);
    el.removeEventListener('touchend', end); el.removeEventListener('touchcancel', end);
  };
}

/** Text boxes, lists and sliders keep the browser's own touch handling (selecting text, picking a value). */
const NATIVE = 'input, textarea, select, [contenteditable=""], [contenteditable="true"], [data-touch-pan], [data-native-scroll]';

/**
 * Once, at start-up on touch devices: every other scrolling area of the app (report pages, dashboards,
 * the data and code views, lists, menus and dialogs) scrolls the same calm way as the sheet.
 */
export function installCalmScroll() {
  if (typeof document === 'undefined') return;
  const p = panner((target, axis) => { const el = scrollerFor(target, axis); return el ? boxTarget(el) : null; }, () => false);
  document.addEventListener('touchstart', e => {
    const target = e.target instanceof Element ? e.target : null;
    if (!target || target.closest(NATIVE)) { p.cancel(); return; }
    p.start(e, null);
  }, { passive: true });
  document.addEventListener('touchmove', e => {
    // something on the page already handled this finger (a drag, the sheet)
    if (e.defaultPrevented) return;
    p.move(e);
  }, { passive: false });
  document.addEventListener('touchend', () => p.end(), { passive: true });
  document.addEventListener('touchcancel', () => p.end(), { passive: true });
}
