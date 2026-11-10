import { useEffect, type RefObject } from 'react';

/**
 * A row that scrolls sideways (the ribbon tabs, the ribbon tools, the sheet tabs) fades out at an
 * edge that has more behind it, so a cut-off button reads as "swipe for more", not as a broken
 * layout. Sets data-fade="l", "r" or "lr" on the element; the look lives in index.css (.mb-fade).
 */
export function useEdgeFade(ref: RefObject<HTMLElement>, deps: unknown[] = []) {
  useEffect(() => {
    const el = ref.current;
    if (!el) return;
    let frame = 0;
    const update = () => {
      cancelAnimationFrame(frame);
      frame = requestAnimationFrame(() => {
        const l = el.scrollLeft > 2, r = el.scrollLeft + el.clientWidth < el.scrollWidth - 2;
        const v = (l ? 'l' : '') + (r ? 'r' : '');
        if (v) el.dataset.fade = v; else delete el.dataset.fade;
      });
    };
    update();
    el.addEventListener('scroll', update, { passive: true });
    const ro = new ResizeObserver(update);
    ro.observe(el);
    for (const c of Array.from(el.children)) ro.observe(c);
    return () => { cancelAnimationFrame(frame); el.removeEventListener('scroll', update); ro.disconnect(); };
  }, deps); // eslint-disable-line react-hooks/exhaustive-deps
}

/** Turns a vertical mouse wheel into a sideways scroll on a row that only scrolls sideways. */
export function sidewaysWheel(e: React.WheelEvent<HTMLElement>) {
  const el = e.currentTarget;
  if (e.ctrlKey || Math.abs(e.deltaX) > Math.abs(e.deltaY) || el.scrollWidth <= el.clientWidth) return;
  el.scrollLeft += e.deltaY;
}
