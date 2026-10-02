// Charts, shapes and other objects floating over the grid are drawn per pane, like the cells:
// the scrolling area clips them at the frozen rows and columns, and the frozen panes show the
// part of an object that sits in the frozen rows or columns. Nothing slides over the frozen headings.

export interface ObjPane {
  key: 'main' | 'top' | 'left' | 'corner';
  /** where the pane sits on screen, inside the grid viewport */
  left: number; top: number; width: number; height: number;
  /** subtract from an object's zoomed sheet position to get its position inside the pane */
  dx: number; dy: number;
  /** space at the top of the pane covered by a sticky table heading */
  inset: number;
}

export interface PaneGeometry {
  hw: number; hh: number;          // row-number column width, column-letter row height
  vw: number; vh: number;          // viewport size
  fw: number; fh: number;          // frozen width and height (zoomed)
  scroll: { x: number; y: number };
  stickyH?: number;                // height of a sticky table heading over the scrolling rows
}

export function objectPanes(g: PaneGeometry): ObjPane[] {
  const mainW = Math.max(0, g.vw - g.hw - g.fw), mainH = Math.max(0, g.vh - g.hh - g.fh);
  const out: ObjPane[] = [{ key: 'main', left: g.hw + g.fw, top: g.hh + g.fh, width: mainW, height: mainH, dx: g.scroll.x + g.fw, dy: g.scroll.y + g.fh, inset: g.stickyH ?? 0 }];
  if (g.fh > 0) out.push({ key: 'top', left: g.hw + g.fw, top: g.hh, width: mainW, height: g.fh, dx: g.scroll.x + g.fw, dy: 0, inset: 0 });
  if (g.fw > 0) out.push({ key: 'left', left: g.hw, top: g.hh + g.fh, width: g.fw, height: mainH, dx: 0, dy: g.scroll.y + g.fh, inset: g.stickyH ?? 0 });
  if (g.fw > 0 && g.fh > 0) out.push({ key: 'corner', left: g.hw, top: g.hh, width: g.fw, height: g.fh, dx: 0, dy: 0, inset: 0 });
  return out;
}

type Box = { x: number; y: number; w: number; h: number };

/** How much of a (zoomed) box shows in a pane, in square pixels. */
export function visibleArea(p: ObjPane, b: Box): number {
  const x1 = Math.max(0, b.x - p.dx), x2 = Math.min(p.width, b.x + b.w - p.dx);
  const y1 = Math.max(0, b.y - p.dy), y2 = Math.min(p.height, b.y + b.h - p.dy);
  return x2 > x1 && y2 > y1 ? (x2 - x1) * (y2 - y1) : 0;
}

/** The panes a box shows in, with the one showing most of it first (that copy carries the toolbar and handles). */
export function panesFor(panes: ObjPane[], b: Box): ObjPane[] {
  return panes.map(p => ({ p, a: visibleArea(p, b) })).filter(x => x.a > 0).sort((a, b2) => b2.a - a.a).map(x => x.p);
}

/**
 * Where an object's toolbar goes, relative to the object: just above it, or, when that would be
 * cut off at the top of its pane, inside the object at the top of the part that shows.
 */
export function toolbarTop(p: ObjPane, top: number, height: number, bar = 36): number {
  const minTop = p.inset + 4;
  if (top - bar >= minTop) return -bar;
  return Math.min(minTop - top, Math.max(0, height - bar));
}

/** How far in from the object's right edge the toolbar goes, so it stays in view when the object runs past the pane. */
export function toolbarRight(p: ObjPane, left: number, width: number, bar = 160): number {
  const over = left + width - p.width;
  return over > 0 ? Math.max(0, Math.min(over + 4, width - bar)) : 0;
}

/**
 * The part of the sheet in view, in unzoomed sheet pixels (kept up to date by the grid).
 * fw/fh are the frozen columns' width and frozen rows' height; nothing new is placed under them.
 */
export const gridViewport = { x: 0, y: 0, w: 1000, h: 600, fw: 0, fh: 0 };

/** Room left above a new chart or shape for its toolbar (Edit, Delete), so it shows without dragging. */
const TOOLBAR_ROOM = 44;

/**
 * Where a new object goes: at the spot asked for when that is in view, otherwise in view, and never
 * under the frozen rows or columns or so high that its toolbar is cut off.
 */
export function placeInView(x: number, y: number, w: number, h: number) {
  const vp = gridViewport;
  const left = vp.x + vp.fw + 8, top = vp.y + vp.fh + TOOLBAR_ROOM;
  const roomW = Math.max(0, vp.w - vp.fw), roomH = Math.max(0, vp.h - vp.fh);
  const size = { w: Math.min(w, Math.max(200, roomW - 32)), h: Math.min(h, Math.max(120, roomH - TOOLBAR_ROOM - 16)) };
  let px = x, py = y;
  if (px < left || px + size.w > vp.x + vp.w) px = left + Math.max(0, (roomW - 16 - size.w) / 2);
  if (py < top || py + 40 > vp.y + vp.h) py = top;
  return { x: Math.round(px), y: Math.round(py), ...size };
}
