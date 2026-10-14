// View > Page Break Preview: the printed pages drawn over the grid, like Excel.
// Outside the print area is greyed, each page carries a "Page N" watermark, and
// page breaks are blue lines: solid for manual breaks, dashed for automatic
// ones. Dragging a line moves the break (an automatic one becomes manual);
// dragging it out of the print area removes it.

import type React from 'react';
import type { Range } from '../../engine/types';
import type { PageLayout } from '../../engine/pagination';

export interface BreakDrag { axis: 'row' | 'col'; from: number; to: number }

interface Opts {
  layout: PageLayout;
  rectIn: (rg: Range) => { left: number; top: number; width: number; height: number };
  inPane: (rg: Range) => boolean;
  drag: BreakDrag | null;
  onStart: (axis: 'row' | 'col', at: number, e: React.MouseEvent) => void;
}

const BLUE = '#2563eb';

export function pageBreakOverlays({ layout, rectIn, inPane, drag, onStart }: Opts): React.ReactNode[] {
  const out: React.ReactNode[] = [];
  const { area } = layout;
  const A = rectIn(area);
  // everything outside the print area is greyed (the shadow is cut off at the pane's edge)
  out.push(<div key="pb-area" className="pointer-events-none absolute" style={{ ...A, boxShadow: '0 0 0 100000px rgba(100,116,139,0.22)', border: `3px solid ${BLUE}`, zIndex: 4 }} />);
  for (const pg of layout.pages) {
    const rg = { r1: pg.r1, c1: pg.c1, r2: pg.r2, c2: pg.c2 };
    if (!inPane(rg)) continue;
    const R = rectIn(rg);
    const size = Math.max(14, Math.min(64, R.height / 4, R.width / 4));
    out.push(
      <div key={`pb-p${pg.n}`} className="pointer-events-none absolute flex items-center justify-center overflow-hidden" style={{ ...R, zIndex: 3 }} aria-hidden="true">
        <span style={{ fontSize: size, fontWeight: 700, color: 'rgba(100,116,139,0.28)', whiteSpace: 'nowrap', userSelect: 'none' }}>Page {pg.n}</span>
      </div>,
    );
  }
  const line = (axis: 'row' | 'col', at: number, manual: boolean, preview = false) => {
    const horiz = axis === 'row';
    const R = horiz ? rectIn({ r1: at, c1: area.c1, r2: at, c2: area.c2 }) : rectIn({ r1: area.r1, c1: at, r2: area.r2, c2: at });
    const pos = horiz ? { left: R.left, top: R.top - 1.5, width: R.width, height: 0 } : { left: R.left - 1.5, top: R.top, width: 0, height: R.height };
    const border = `3px ${manual || preview ? 'solid' : 'dashed'} ${preview ? '#1d4ed8' : BLUE}`;
    const key = `pb-${preview ? 'drag' : 'b'}${axis}${at}`;
    return (
      <div key={key} className="absolute" style={{ ...pos, zIndex: 10, pointerEvents: 'none' }}>
        <div className="pointer-events-none absolute" style={horiz ? { left: 0, right: 0, top: 0, borderTop: border, opacity: preview ? 0.8 : 1 } : { top: 0, bottom: 0, left: 0, borderLeft: border, opacity: preview ? 0.8 : 1 }} />
        {!preview && (
          <div data-noselect="1" role="separator" aria-orientation={horiz ? 'horizontal' : 'vertical'} aria-label={`${manual ? 'Manual' : 'Automatic'} page break before ${horiz ? `row ${at + 1}` : `column ${at + 1}`}: drag to move`}
            title="Drag to move this page break"
            className="absolute" style={{ pointerEvents: 'auto', cursor: horiz ? 'row-resize' : 'col-resize', ...(horiz ? { left: 0, right: 0, top: -5, height: 10 } : { top: 0, bottom: 0, left: -5, width: 10 }) }}
            onMouseDown={e => onStart(axis, at, e)} />
        )}
      </div>
    );
  };
  for (const b of layout.rowBreaks) if (inPane({ r1: b.at, c1: area.c1, r2: b.at, c2: area.c2 }) && !(drag?.axis === 'row' && drag.from === b.at)) out.push(line('row', b.at, b.manual));
  for (const b of layout.colBreaks) if (inPane({ r1: area.r1, c1: b.at, r2: area.r2, c2: b.at }) && !(drag?.axis === 'col' && drag.from === b.at)) out.push(line('col', b.at, b.manual));
  if (drag) out.push(line(drag.axis, drag.to, true, true));
  return out;
}
