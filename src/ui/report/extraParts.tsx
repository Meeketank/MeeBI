// Small pieces shared by the maps and the other hand-drawn visuals: the box size, a message
// in place of the visual, and a tooltip that follows the pointer.

import { useEffect, useState } from 'react';
import { AlertTriangle } from 'lucide-react';
import type { Visual, Value } from '../../engine/types';
import type { QueryResult } from '../../engine/query';
import type { CrossFilter } from '../../store/store';
import type { PointEvent } from './VisualBody';
import { useReportTheme } from './visualData';

/** What every hand-drawn visual is given. */
export interface ExtraProps {
  v: Visual; res: QueryResult; fmt: (x: Value, i?: number) => string;
  cross?: CrossFilter; onCross: (cf?: CrossFilter) => void;
  onPointMenu?: (p: PointEvent) => void; onHoverPoint?: (p: PointEvent | null) => void;
}

/** The size of an element, kept up to date. */
export function useBox(): [(el: HTMLDivElement | null) => void, { w: number; h: number }] {
  // a callback ref: the box may appear after the first render (a visual that shows a note while it loads)
  const [el, setEl] = useState<HTMLDivElement | null>(null);
  const [size, setSize] = useState({ w: 300, h: 200 });
  useEffect(() => {
    if (!el) return;
    const ro = new ResizeObserver(() => setSize(s => (s.w === el.clientWidth && s.h === el.clientHeight ? s : { w: el.clientWidth, h: el.clientHeight })));
    ro.observe(el);
    setSize({ w: el.clientWidth, h: el.clientHeight });
    return () => ro.disconnect();
  }, [el]);
  return [setEl, size];
}

/** A message shown instead of the visual (what is missing, or why it can't be drawn). */
export function Note({ text, warn }: { text: string; warn?: boolean }) {
  const theme = useReportTheme();
  return (
    <div className="flex h-full items-center justify-center gap-2 px-4 text-center text-xs" style={{ color: warn ? '#b45309' : theme.muted }}>
      {warn && <AlertTriangle className="h-4 w-4 shrink-0" />}{text}
    </div>
  );
}

interface TipState { x: number; y: number; lines: string[] }

/** A tooltip inside the visual's box, next to the pointer. */
export function useTip() {
  const [tip, setTip] = useState<TipState | null>(null);
  const show = (e: React.MouseEvent, lines: string[]) => {
    const box = (e.currentTarget as Element).closest('[data-tipbox]') ?? (e.currentTarget as Element).closest('div');
    const r = box?.getBoundingClientRect();
    setTip({ x: e.clientX - (r?.left ?? 0), y: e.clientY - (r?.top ?? 0), lines });
  };
  return { tip, show, hide: () => setTip(null) };
}

export function Tip({ tip }: { tip: TipState | null }) {
  if (!tip) return null;
  return (
    <div className="pointer-events-none absolute z-20 max-w-[260px] rounded-md bg-slate-900 px-2 py-1.5 text-xs text-white shadow-lg" style={{ left: tip.x + 12, top: Math.max(0, tip.y - 8) }}>
      {tip.lines.map((l, i) => <div key={i} className={i === 0 ? 'font-semibold' : 'tabular-nums'}>{l}</div>)}
    </div>
  );
}
