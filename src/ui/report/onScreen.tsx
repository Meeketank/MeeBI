// Visuals are drawn when they come near the screen, not all at once: a page of twenty charts
// works out the five you can see first, and the rest as you scroll to them. Pictures, PDFs and
// printing draw every visual (renderAllVisuals), so nothing is missing from an export.

import { useEffect, useReducer, useRef, useState, type ReactNode } from 'react';

let forced = 0;
const subs = new Set<() => void>();
/** Draw every visual, seen or not (exports, printing); call again with false when done. */
export function renderAllVisuals(on: boolean) {
  forced = Math.max(0, forced + (on ? 1 : -1));
  subs.forEach(f => f());
}
if (typeof window !== 'undefined') {
  window.addEventListener('beforeprint', () => renderAllVisuals(true));
  window.addEventListener('afterprint', () => renderAllVisuals(false));
}

export function OnScreen({ children, placeholder }: { children: ReactNode; placeholder?: ReactNode }) {
  const ref = useRef<HTMLDivElement>(null);
  const [seen, setSeen] = useState(() => typeof IntersectionObserver === 'undefined');
  const [, bump] = useReducer((n: number) => n + 1, 0);
  useEffect(() => { subs.add(bump); return () => { subs.delete(bump); }; }, []);
  useEffect(() => {
    if (seen) return;
    const el = ref.current;
    if (!el) return;
    // a little ahead of the scroll, so a chart is usually ready by the time it shows
    const io = new IntersectionObserver(es => { if (es.some(e => e.isIntersecting)) { setSeen(true); io.disconnect(); } }, { rootMargin: '400px 0px' });
    io.observe(el);
    return () => io.disconnect();
  }, [seen]);
  if (seen || forced > 0) return <>{children}</>;
  return <div ref={ref} className="h-full w-full">{placeholder ?? <div className="flex h-full flex-col gap-2 p-3"><div className="anim-shimmer h-3 w-1/2 rounded" /><div className="anim-shimmer min-h-0 flex-1 rounded" /></div>}</div>;
}
