// A button placed on a sheet by an automation ("add a button called Archive done that ...").
// Clicking it runs the automation; the thin frame around it still moves and resizes it.

import type { SheetObject } from '../../engine/types';
import { pressed } from '../../macros/automationWatch';

export function SheetButton({ o, zoom }: { o: SheetObject; zoom: number }) {
  return (
    <button type="button" data-slicer-item onClick={e => { e.stopPropagation(); if (o.automation) pressed(o.automation); }}
      title={`Run: ${o.text ?? 'automation'}`}
      className="absolute inset-[3px] rounded-md font-medium shadow-sm transition-transform hover:brightness-110 active:scale-[0.98] focus:outline-none focus-visible:ring-2 focus-visible:ring-blue-500/60"
      style={{ background: o.fill ?? '#2563eb', color: o.color ?? '#ffffff', fontSize: 13 * zoom }}>
      {o.text || 'Run'}
    </button>
  );
}
