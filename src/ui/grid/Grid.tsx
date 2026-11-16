import { isSpreadsheetHtml } from '../../engine/htmlPaste';
import { readableOn } from '../../engine/color';
import { useAppearance } from '../shell/appearance';

// the sheet and its default text in the dark look (the same surface the rest of the app uses)
const DARK_SHEET = '#151a25', DARK_INK = '#e2e8f0';
import React, { useCallback, useEffect, useLayoutEffect, useMemo, useRef, useState } from 'react';
import { AlertTriangle, Check, ChevronDown, Filter as FilterIcon } from 'lucide-react';
import { currencyFormat, defaultCurrencyCode } from '../../engine/currency';
import { useStore } from '../../store/store';
import { useUi } from '../../store/ui';
import { useEdit, editTextFor, formulaRefs, valueTitle, canInsertRef, tabStart, typedRangeStart, typedCellOrRangeRef } from './edit';
import { EditorInput } from './EditorInput';
import { HEADER_H, rowHeaderWidth, colAxis, rowAxis, filterHiddenRows, type Axis } from './geometry';
import { buildCondFormats } from './condFormat';
import { borderCss, fillCss, textDecoCss, textAlignCss, textSpanCss } from './cellCss';
import { FilterMenu } from './FilterMenu';
import { GridContextMenu } from './GridContextMenu';
import { rememberCopied, lastTsv } from './clipboard';
import { outlineBorder, trace as traceCells } from './actions';
import type { Range, CellStyle, Sheet, Value, Raw } from '../../engine/types';
import { isError } from '../../engine/types';
import { colToLetters, normRange, inRange, cellKey } from '../../engine/address';
import { getStyle, usedExtent, currentRegion, nextFilled, copyArea, DEFAULT_COL_WIDTH, DEFAULT_ROW_HEIGHT, setCells } from '../../engine/workbook';
import { SheetChartLayer, insertChart } from './SheetCharts';
import { objectPanes, gridViewport } from './objectPanes';
import { SheetObjectLayer, SparklineSvg } from './SheetObjects';
import { fitColumnWidths, fitRowHeights, fitTargets, withColWidths, withRowHeights } from './autofit';
import { formatValue } from '../../engine/format';
import { isFormula } from '../../engine/formula/parser';
import { cellIssue, issueText, type CellIssue } from '../../engine/errorCheck';
import { scalar } from '../../engine/formula/evaluator';
import { cellImage, imageCss } from '../../engine/cellImage';
import { isRestricted } from '../../security/trust';
import { openExternal } from '../../security/links';
import { useDrive } from '../../store/drive';
import { OutlineMark } from './ExcelTools';
import { Popover, closedJustNowBy, type AnchorRect } from '../common';
import { validationAt, listOptions, invalidCells } from '../../engine/validation';
import { CellCard, fillMenuItems } from './GridTools';
import { appShortcut, sheetPointer, wheelZoom } from './appKeys';
import { useTouchPan, type PanTarget } from '../touchPan';
import { ContextMenu } from '../common';
import type { FillMode } from '../../engine/fill';
import { paginate } from '../../engine/pagination';
import { pageBreakOverlays, type BreakDrag } from './PageBreakPreview';
import { pivotAt, pivotBlock } from '../../engine/pivotLayout';
import { FilterEditor } from '../filters';

const COARSE = typeof matchMedia !== 'undefined' && matchMedia('(pointer: coarse)').matches;
const DEFAULT_SEL = { anchor: { r: 0, c: 0 }, focus: { r: 0, c: 0 } };

interface PaneSpec { key: string; r1: number; r2: number; c1: number; c2: number; x0: number; y0: number; left: number; top: number; width: number; height: number }

export const TABLE_THEMES: Record<string, { head: string; band: string; line: string }> = {
  blue: { head: '#4472c4', band: '#dbe5f5', line: '#8eaadb' },
  green: { head: '#70ad47', band: '#e2efda', line: '#a9d08e' },
  orange: { head: '#ed7d31', band: '#fbe4d5', line: '#f4b183' },
  gray: { head: '#595959', band: '#ededed', line: '#bfbfbf' },
  purple: { head: '#7030a0', band: '#e8dcf2', line: '#b4a0d0' },
};
export const TABLE_THEME_NAMES = Object.keys(TABLE_THEMES);

// text widths are asked for on every cell drawn; the same texts come back as the grid scrolls
let measureCtx: CanvasRenderingContext2D | null = null;
let measureFont = '';
const measured = new Map<string, number>();
function measureText(text: string, font: string): number {
  const key = font + '|' + text;
  const hit = measured.get(key);
  if (hit !== undefined) return hit;
  measureCtx ??= document.createElement('canvas').getContext('2d')!;
  if (measureFont !== font) { measureCtx.font = font; measureFont = font; }
  const w = measureCtx.measureText(text).width;
  if (measured.size > 20000) measured.clear();
  measured.set(key, w);
  return w;
}

export const MAX_DOM_PX = 8_000_000;
/** How long the sheet must sit still before it grows at its end (see the growth effect). */
const GROW_IDLE_MS = 160;

export interface GridProps {
  /** which pane of a split window this is ('main' when the window isn't split) */
  paneId?: string;
  /** split windows don't freeze (like Excel, split and freeze are either/or) */
  noFreeze?: boolean;
  initialScroll?: { x: number; y: number };
}

export function Grid({ paneId = 'main', noFreeze = false, initialScroll }: GridProps = {}) {
  const sheet = useStore(s => s.wb.sheets.find(x => x.id === s.activeSheetId) ?? s.wb.sheets[0]);
  const tables = useStore(s => s.wb.tables);
  const sheetsAll = useStore(s => s.wb.sheets);
  const gen = useStore(s => s.gen);
  const engine = useStore(s => s.engine);
  const sel = useStore(s => s.selections[sheet.id]) ?? DEFAULT_SEL;
  const clipboard = useStore(s => s.clipboard);
  const zoom = useUi(s => s.zoom);
  const showFormulas = useUi(s => s.showFormulas);
  const trace = useUi(s => s.traceCells);
  const arrows = useUi(s => s.arrows);
  const painter = useUi(s => s.formatPainter);
  const errorChecking = useUi(s => s.errorChecking);
  const circleInvalid = useUi(s => s.circleInvalid);
  const edit = useEdit();
  const store = useStore.getState;
  // in a split window only the pane being worked in edits, answers shortcuts and global requests
  const activePane = useUi(s => s.activePane);
  const isActive = paneId === activePane || !useUi.getState().splits[useStore.getState().activeSheetId];
  const activeRef = useRef(isActive);
  activeRef.current = isActive;

  const scrollerRef = useRef<HTMLDivElement>(null);
  const focusRef = useRef<HTMLTextAreaElement>(null);
  const [vp, setVp] = useState({ w: 800, h: 500 });
  const [scroll, setScrollRaw] = useState({ x: 0, y: 0 });
  // a scroll place that is not a number would leave the grid blank, so it falls back to the start
  const setScroll = useCallback((p: { x: number; y: number }) => setScrollRaw({ x: Number.isFinite(p.x) ? p.x : 0, y: Number.isFinite(p.y) ? p.y : 0 }), []);
  const collaborators = useDrive(d => d.others);
  const fitDoneRef = useRef(false);
  const [resizing, setResizing] = useState<{ kind: 'col' | 'row'; idx: number; start: number; orig: number; size: number } | null>(null);
  const [fillDrag, setFillDrag] = useState<Range | null>(null);
  const [moveDrag, setMoveDrag] = useState<{ src: Range; dest: Range; isCopy: boolean } | null>(null);
  const [filterMenu, setFilterMenu] = useState<{ col: number; rect: AnchorRect } | null>(null);
  const [pivotFilter, setPivotFilter] = useState<{ pivot: string; index: number; rect: AnchorRect } | null>(null);
  const [dvMenu, setDvMenu] = useState<{ r: number; c: number; rect: AnchorRect } | null>(null);
  const [ctxMenu, setCtxMenu] = useState<{ x: number; y: number; area: 'cell' | 'col' | 'row' } | null>(null);
  // the last fill-handle drag, so its Auto Fill Options button can redo it another way
  const [lastFill, setLastFill] = useState<{ sid: string; src: Range; dest: Range; mode: FillMode } | null>(null);
  const [fillMenu, setFillMenu] = useState<{ x: number; y: number; src: Range; dest: Range; redo: boolean } | null>(null);
  const rightFillRef = useRef(false);
  // the note or comment card shown next to a cell (hovered, or pinned open to reply)
  const [card, setCard] = useState<{ r: number; c: number; pinned: boolean; compose?: boolean } | null>(null);
  const hoverTimer = useRef(0);
  // the menu of the active cell's error-checking button
  const [issueMenu, setIssueMenu] = useState<{ x: number; y: number; r: number; c: number; issue: CellIssue } | null>(null);

  const sid = sheet.id;
  const getValue = useCallback((r: number, c: number) => engine.getValue(sid, r, c), [engine, sid, gen]); // eslint-disable-line react-hooks/exhaustive-deps

  const hidden = useMemo(() => filterHiddenRows(sheet, getValue), [sheet.filter, sheet.rows, getValue]); // eslint-disable-line react-hooks/exhaustive-deps
  const cols = useMemo(() => colAxis(sheet, zoom), [sheet.colWidths, sheet.hiddenCols, sheet.colCount, zoom]); // eslint-disable-line react-hooks/exhaustive-deps
  const rows = useMemo(() => rowAxis(sheet, hidden, zoom), [sheet.rowHeights, sheet.hiddenRows, sheet.rowCount, hidden, zoom]); // eslint-disable-line react-hooks/exhaustive-deps
  // Circle invalid data: worked out again after every change, so a fixed cell loses its circle
  const circles = useMemo(() => (circleInvalid === sid ? invalidCells(sheet, engine, sid) : []), [circleInvalid, sid, sheet.validations, sheet.rows, gen]); // eslint-disable-line react-hooks/exhaustive-deps
  const cf = useMemo(() => buildCondFormats(sheet, getValue, (f, r, c) => scalar(engine.evaluateFormula(f, sid, r, c))), [sheet.condFormats, getValue]); // eslint-disable-line react-hooks/exhaustive-deps
  const sparkAt = useMemo(() => new Map((sheet.sparklines ?? []).map(sp => [cellKey(sp.at.r, sp.at.c), sp])), [sheet.sparklines]);
  const sheetTables = useMemo(() => tables.filter(t => t.sheetId === sid), [tables, sid]);
  // View > Page Break Preview: where the printed pages break
  const pageBreakPreview = useUi(s => s.pageBreakPreview);
  const pageLayout = useMemo(() => (pageBreakPreview ? paginate(sheet, hidden) : null), [pageBreakPreview, sheet, hidden]);
  const [breakDrag, setBreakDrag] = useState<BreakDrag | null>(null);
  // PivotTables on this sheet: their expand/collapse buttons and report filter dropdowns
  const pivots = useStore(s => s.wb.pivots);
  const model = useStore(s => s.model);
  const pivotMarks = useMemo(() => {
    const m = new Map<string, { pivot: string; toggle?: { path: string; collapsed: boolean }; filter?: number }>();
    for (const p of pivots) {
      if (p.place?.sheetId !== sid || !p.out) continue;
      const b = pivotBlock(model, p);
      for (const t of b.toggles) m.set(cellKey(p.place.r + t.r, p.place.c + t.c), { pivot: p.id, toggle: { path: t.path, collapsed: t.collapsed } });
      for (const f of b.filters) m.set(cellKey(p.place.r + f.r, p.place.c + f.c), { pivot: p.id, filter: f.index });
    }
    return m;
  }, [pivots, sid, model, gen]); // eslint-disable-line react-hooks/exhaustive-deps
  const mergeInfo = useMemo(() => {
    const anchors = new Map<string, Range>(), covered = new Set<string>();
    for (const m of sheet.merges) {
      anchors.set(cellKey(m.r1, m.c1), m);
      for (let r = m.r1; r <= m.r2; r++) for (let c = m.c1; c <= m.c2; c++) if (r !== m.r1 || c !== m.c1) covered.add(cellKey(r, c));
    }
    return { anchors, covered };
  }, [sheet.merges]);

  const fr = noFreeze ? 0 : Math.min(sheet.freeze.rows, sheet.rowCount), fc = noFreeze ? 0 : Math.min(sheet.freeze.cols, sheet.colCount);
  const FW = cols.pos[fc], FH = rows.pos[fr];
  const hw = rowHeaderWidth(sheet.rowCount, zoom), hh = HEADER_H;

  // ── viewport size & scroll coordinate scaling ──
  // Browser layout engines (Chromium Blink, Firefox Gecko) have a hard layout limit (~33.5M px).
  // Spacer elements exceeding this size clamp scrolling at cell OGBK1118480.
  // We clamp the DOM spacer to MAX_DOM_PX (8M px) and map virtual coordinates so rows and columns are unlimited.
  const SCROLL_MARGIN_X = 260; // generous breathing room so last cells, gridlines and handles are never clipped
  const SCROLL_MARGIN_Y = 160;
  const fullSpacerW = hw + cols.total + SCROLL_MARGIN_X;
  const fullSpacerH = hh + rows.total + SCROLL_MARGIN_Y;
  const spacerW = Math.min(MAX_DOM_PX, fullSpacerW);
  const spacerH = Math.min(MAX_DOM_PX, fullSpacerH);

  const viewContentW = Math.max(1, vp.w - hw - FW);
  const viewContentH = Math.max(1, vp.h - hh - FH);
  const maxVirtualX = Math.max(0, cols.total - viewContentW + SCROLL_MARGIN_X);
  const maxVirtualY = Math.max(0, rows.total - viewContentH + SCROLL_MARGIN_Y);
  const maxDomX = Math.max(1, spacerW - vp.w);
  const maxDomY = Math.max(1, spacerH - vp.h);
  const scaleX = fullSpacerW > MAX_DOM_PX ? maxVirtualX / maxDomX : 1;
  const scaleY = fullSpacerH > MAX_DOM_PX ? maxVirtualY / maxDomY : 1;

  const virtualToDomX = useCallback((vx: number) => (scaleX !== 1 ? vx / scaleX : vx), [scaleX]);
  const virtualToDomY = useCallback((vy: number) => (scaleY !== 1 ? vy / scaleY : vy), [scaleY]);
  const domToVirtualX = useCallback((dx: number) => (scaleX !== 1 ? dx * scaleX : dx), [scaleX]);
  const domToVirtualY = useCallback((dy: number) => (scaleY !== 1 ? dy * scaleY : dy), [scaleY]);
  /** Scroll the sheet to a virtual place, remembering it so onScroll keeps it exactly. */
  function setDomScroll(el: HTMLElement, vx: number, vy: number) {
    if (!Number.isFinite(vx)) vx = 0;
    if (!Number.isFinite(vy)) vy = 0;
    el.scrollLeft = virtualToDomX(vx);
    el.scrollTop = virtualToDomY(vy);
    progScroll.current = { dx: el.scrollLeft, dy: el.scrollTop, vx, vy };
  }

  useLayoutEffect(() => {
    const el = scrollerRef.current;
    if (!el) return;
    const ro = new ResizeObserver(() => setVp({ w: el.clientWidth, h: el.clientHeight }));
    ro.observe(el);
    setVp({ w: el.clientWidth, h: el.clientHeight });
    return () => ro.disconnect();
  }, []);
  const firstScroll = useRef(initialScroll);
  const scrollPosRef = useRef({ x: initialScroll?.x ?? 0, y: initialScroll?.y ?? 0 });
  useEffect(() => {
    const el = scrollerRef.current;
    const at = firstScroll.current ?? { x: 0, y: 0 };
    firstScroll.current = undefined;
    if (el) {
      setDomScroll(el, at.x, at.y);
    }
    scrollPosRef.current = { x: at.x, y: at.y };
    setScroll({ x: at.x, y: at.y });
  }, [sid, virtualToDomX, virtualToDomY]);
  const rafRef = useRef(0);
  const lastScrollAt = useRef(0);
  const progScroll = useRef<{ dx: number; dy: number; vx: number; vy: number } | null>(null);
  // while the sheet moves, a small badge says where you are; it hides a moment after it stops
  const [moving, setMoving] = useState(false);
  const movingTimer = useRef(0);
  const onScroll = () => {
    lastScrollAt.current = performance.now();
    cancelAnimationFrame(rafRef.current);
    rafRef.current = requestAnimationFrame(() => {
      const el = scrollerRef.current;
      if (el) {
        // the scroll MeeBI itself just made (going to a cell): keep its exact place. On a long sheet
        // one pixel of the scrollbar is many rows, and reading it back made the view jump
        const p = progScroll.current;
        const ours = p && Math.abs(el.scrollLeft - p.dx) < 2 && Math.abs(el.scrollTop - p.dy) < 2;
        const vx = ours ? p.vx : domToVirtualX(el.scrollLeft);
        const vy = ours ? p.vy : domToVirtualY(el.scrollTop);
        if (!ours) {
          progScroll.current = null;
          // only a scroll by hand shows the badge, not the sheet following the arrow keys
          setMoving(true);
          clearTimeout(movingTimer.current);
          movingTimer.current = window.setTimeout(() => setMoving(false), 900);
        }
        scrollPosRef.current = { x: vx, y: vy };
        setScroll({ x: vx, y: vy });
      }
    });
  };

  // visible ranges
  const mainC1 = Math.max(fc, cols.indexAt(scroll.x + FW));
  const mainC2 = Math.min(cols.count - 1, cols.indexAt(scroll.x + vp.w - hw));
  const mainR1 = Math.max(fr, rows.indexAt(scroll.y + FH));
  const mainR2 = Math.min(rows.count - 1, rows.indexAt(scroll.y + vp.h - hh));

  const onWheel = (e: React.WheelEvent<HTMLDivElement>) => {
    if (scaleX === 1 && scaleY === 1) return;
    if (e.ctrlKey) {
      e.preventDefault();
      const delta = e.deltaY < 0 ? 0.1 : -0.1;
      const targetZoom = Math.max(0.5, Math.min(2.0, Math.round((zoom + delta) * 10) / 10));
      zoomAt(targetZoom, e.clientX, e.clientY);
      return;
    }
    e.preventDefault();
    const el = scrollerRef.current;
    if (!el) return;
    const rowH = (sheet.rowHeights[mainR1] ?? DEFAULT_ROW_HEIGHT) * zoom;
    const colW = (sheet.colWidths[mainC1] ?? DEFAULT_COL_WIDTH) * zoom;
    const rowStep = rowH * 3;
    const colStep = colW;
    const isShift = e.shiftKey;
    const rawDy = isShift ? 0 : e.deltaY;
    const rawDx = isShift ? (e.deltaY !== 0 ? e.deltaY : e.deltaX) : e.deltaX;
    const dy = rawDy !== 0 ? (e.deltaMode === 1 ? rawDy * rowH : Math.sign(rawDy) * Math.max(rowStep, Math.abs(rawDy))) : 0;
    const dx = rawDx !== 0 ? (e.deltaMode === 1 ? rawDx * colW : Math.sign(rawDx) * Math.max(colStep, Math.abs(rawDx))) : 0;
    const nextVx = Math.max(0, Math.min(maxVirtualX, scroll.x + dx));
    const nextVy = Math.max(0, Math.min(maxVirtualY, scroll.y + dy));
    setDomScroll(el, nextVx, nextVy);
    setScroll({ x: nextVx, y: nextVy });
  };

  // zoom toward the pointer: the cell under it stays where it is
  const pendingZoom = useRef<{ x: number; y: number } | null>(null);
  const zoomAt = (z: number, cx: number, cy: number) => {
    const el = scrollerRef.current;
    if (!el) return;
    const ui = useUi.getState();
    const z0 = ui.zoom;
    ui.setZoom(z);
    const z1 = useUi.getState().zoom;
    if (z1 === z0) return;
    const rect = el.getBoundingClientRect();
    const ox = Math.max(0, cx - rect.left - hw - FW), oy = Math.max(0, cy - rect.top - hh - FH);
    const k = z1 / z0;
    pendingZoom.current = { x: (scroll.x + ox) * k - ox, y: (scroll.y + oy) * k - oy };
  };
  useLayoutEffect(() => {
    const p = pendingZoom.current, el = scrollerRef.current;
    if (!p || !el) return;
    pendingZoom.current = null;
    const nx = Math.max(0, Math.min(maxVirtualX, p.x)), ny = Math.max(0, Math.min(maxVirtualY, p.y));
    setDomScroll(el, nx, ny);
    setScroll({ x: nx, y: ny });
  }, [zoom]); // eslint-disable-line react-hooks/exhaustive-deps
  const zoomAtRef = useRef(zoomAt);
  zoomAtRef.current = zoomAt;
  const edgeRef = useRef([hw, hh]);
  edgeRef.current = [hw, hh];
  useEffect(() => {
    const el = scrollerRef.current;
    if (!el) return;
    const inCells = (e: MouseEvent) => { const r = el.getBoundingClientRect(), [w, h] = edgeRef.current; return e.clientX > r.left + w && e.clientY > r.top + h && e.clientX < r.right && e.clientY < r.bottom; };
    const here = { zoomAt: (z: number, x: number, y: number) => zoomAtRef.current(z, x, y) };
    const move = (e: MouseEvent) => { sheetPointer.over = inCells(e); sheetPointer.x = e.clientX; sheetPointer.y = e.clientY; sheetPointer.zoomAt = here.zoomAt; };
    const leave = () => { sheetPointer.over = false; };
    const wheel = (e: WheelEvent) => { if ((e.ctrlKey || e.metaKey) && inCells(e)) { sheetPointer.zoomAt = here.zoomAt; wheelZoom(e); } };
    el.addEventListener('mousemove', move);
    el.addEventListener('mouseleave', leave);
    el.addEventListener('wheel', wheel, { passive: false });
    return () => {
      el.removeEventListener('mousemove', move); el.removeEventListener('mouseleave', leave); el.removeEventListener('wheel', wheel);
      if (sheetPointer.zoomAt === here.zoomAt) { sheetPointer.zoomAt = null; sheetPointer.over = false; }
    };
  }, []); // eslint-disable-line react-hooks/exhaustive-deps

  // Middle-click auto-scroll (Excel style 4-way pan)
  const [autoScrollOrigin, setAutoScrollOrigin] = useState<{ x: number; y: number } | null>(null);
  useEffect(() => {
    if (!autoScrollOrigin) return;
    let animId = 0;
    let currentPos = { ...autoScrollOrigin };
    const onMove = (e: MouseEvent) => { currentPos = { x: e.clientX, y: e.clientY }; };
    const onDismiss = () => { setAutoScrollOrigin(null); };
    const onKey = (e: KeyboardEvent) => { if (e.key === 'Escape') setAutoScrollOrigin(null); };
    const loop = () => {
      const el = scrollerRef.current;
      if (el) {
        const dx = currentPos.x - autoScrollOrigin.x;
        const dy = currentPos.y - autoScrollOrigin.y;
        const DEAD_ZONE = 10;
        if (Math.abs(dx) > DEAD_ZONE || Math.abs(dy) > DEAD_ZONE) {
          const sx = Math.sign(dx) * Math.min(32, Math.pow(Math.abs(dx) - DEAD_ZONE, 1.15) * 0.12);
          const sy = Math.sign(dy) * Math.min(32, Math.pow(Math.abs(dy) - DEAD_ZONE, 1.15) * 0.12);
          el.scrollLeft += sx;
          el.scrollTop += sy;
          const nextVx = domToVirtualX(el.scrollLeft);
          const nextVy = domToVirtualY(el.scrollTop);
          setScroll({ x: nextVx, y: nextVy });
        }
      }
      animId = requestAnimationFrame(loop);
    };
    animId = requestAnimationFrame(loop);
    window.addEventListener('mousemove', onMove);
    window.addEventListener('mousedown', onDismiss, true);
    window.addEventListener('keydown', onKey);
    return () => {
      cancelAnimationFrame(animId);
      window.removeEventListener('mousemove', onMove);
      window.removeEventListener('mousedown', onDismiss, true);
      window.removeEventListener('keydown', onKey);
    };
  }, [autoScrollOrigin]);

  // two-finger pinch zooms the sheet (not the whole page), keeping the cells under the fingers in place
  useEffect(() => {
    const el = scrollerRef.current;
    if (!el) return;
    let pinch: { d0: number; z0: number } | null = null;
    let frame = 0;
    const dist = (a: Touch, b: Touch) => Math.hypot(a.clientX - b.clientX, a.clientY - b.clientY);
    const start = (e: TouchEvent) => {
      if (e.touches.length !== 2) return;
      if (touchRef.current) clearTimeout(touchRef.current.timer);
      touchRef.current = null;
      dragRef.current = null;
      pinch = { d0: Math.max(1, dist(e.touches[0], e.touches[1])), z0: useUi.getState().zoom };
    };
    const move = (e: TouchEvent) => {
      if (!pinch || e.touches.length !== 2) return;
      e.preventDefault();
      const [a, b] = [e.touches[0], e.touches[1]];
      const z = pinch.z0 * dist(a, b) / pinch.d0;
      const mx = (a.clientX + b.clientX) / 2, my = (a.clientY + b.clientY) / 2;
      cancelAnimationFrame(frame);
      frame = requestAnimationFrame(() => zoomAtRef.current(z, mx, my));
    };
    const end = (e: TouchEvent) => { if (e.touches.length < 2) pinch = null; };
    el.addEventListener('touchstart', start, { passive: true });
    el.addEventListener('touchmove', move, { passive: false });
    el.addEventListener('touchend', end);
    el.addEventListener('touchcancel', end);
    return () => {
      cancelAnimationFrame(frame);
      el.removeEventListener('touchstart', start); el.removeEventListener('touchmove', move);
      el.removeEventListener('touchend', end); el.removeEventListener('touchcancel', end);
    };
  }, []); // eslint-disable-line react-hooks/exhaustive-deps

  // grow the sheet as the user scrolls toward the end, but only once the scroll has come to rest.
  // Growing mid-fling made a phone's momentum scroll run on forever: every growth moved the end
  // further away, so one swipe flew thousands of rows and columns. Now a fling stops at the end
  // of the sheet, the sheet grows, and the next swipe carries on from there.
  useEffect(() => {
    const needR = mainR2 > sheet.rowCount - 40, needC = mainC2 > sheet.colCount - 8;
    if (!needR && !needC) return;
    let timer = 0;
    const tryGrow = () => {
      const idle = performance.now() - lastScrollAt.current;
      if (idle < GROW_IDLE_MS) { timer = window.setTimeout(tryGrow, GROW_IDLE_MS - idle + 10); return; }
      store().growSheet(sid, sheet.rowCount + (needR ? Math.max(500, mainR2 - sheet.rowCount + 100) : 0), sheet.colCount + (needC ? Math.max(20, mainC2 - sheet.colCount + 20) : 0));
    };
    timer = window.setTimeout(tryGrow, 0);
    return () => clearTimeout(timer);
  }, [mainR2, mainC2, sheet.rowCount, sheet.colCount, sid, store]);

  // how far the typed data reaches: a view far past it offers a way back, so a long swipe on a
  // phone never leaves you lost in empty cells
  const dataEnd = useMemo(() => {
    let c = 0;
    for (const row of sheet.rows) if (row && row.length > c) c = row.length;
    return { r: sheet.rows.length, c };
  }, [sheet.rows]);
  const lostInEmpty = (mainR1 > Math.max(dataEnd.r, 1) + 60 || mainC1 > Math.max(dataEnd.c, 1) + 12) && (scroll.x > 0 || scroll.y > 0);
  const backToData = () => {
    const el = scrollerRef.current;
    if (!el) return;
    const x = mainC1 > Math.max(dataEnd.c, 1) + 12 ? 0 : scroll.x, y = mainR1 > Math.max(dataEnd.r, 1) + 60 ? 0 : scroll.y;
    setDomScroll(el, x, y);
    setScroll({ x, y });
  };

  // the sheet got smaller than the place we are scrolled to (a reload, a deleted block, a sheet
  // that grew while flinging and was saved smaller): come back inside it at once, never show an
  // empty band with no column letters while the sheet slowly grows back
  useLayoutEffect(() => {
    const x = Math.min(scroll.x, maxVirtualX), y = Math.min(scroll.y, maxVirtualY);
    if (x >= scroll.x - 0.5 && y >= scroll.y - 0.5) return;
    const el = scrollerRef.current;
    if (el) setDomScroll(el, x, y);
    scrollPosRef.current = { x, y };
    setScroll({ x, y });
  }, [scroll.x, scroll.y, maxVirtualX, maxVirtualY]); // eslint-disable-line react-hooks/exhaustive-deps

  const panes: PaneSpec[] = useMemo(() => {
    const out: PaneSpec[] = [];
    const mk = (key: string, r1: number, r2: number, c1: number, c2: number, frozenR: boolean, frozenC: boolean) => {
      if (r2 < r1 || c2 < c1) return;
      out.push({
        key, r1, r2, c1, c2,
        x0: frozenC ? 0 : scroll.x + FW, y0: frozenR ? 0 : scroll.y + FH,
        left: hw + (frozenC ? 0 : FW), top: hh + (frozenR ? 0 : FH),
        width: frozenC ? FW : Math.max(0, vp.w - hw - FW), height: frozenR ? FH : Math.max(0, vp.h - hh - FH),
      });
    };
    mk('main', mainR1, mainR2, mainC1, mainC2, false, false);
    if (fr) mk('top', 0, fr - 1, mainC1, mainC2, true, false);
    if (fc) mk('left', mainR1, mainR2, 0, fc - 1, false, true);
    if (fr && fc) mk('corner', 0, fr - 1, 0, fc - 1, true, true);
    return out;
  }, [mainR1, mainR2, mainC1, mainC2, fr, fc, scroll.x, scroll.y, FW, FH, vp.w, vp.h, hw, hh]);

  // ── table headings that stay in view, only for tables the person pinned ──
  // When a pinned table's heading row has scrolled up out of sight while its rows are still on screen,
  // the heading is drawn across the top of the scrolling area, and slides away with the table's last row.
  const sticky = useMemo(() => {
    const blocks: Range[] = sheet.headerBlocks ?? [];
    if (!blocks.length) return null;
    const viewTop = scroll.y + FH;
    let best: Range | null = null;
    for (const b of blocks) {
      if (b.r1 < fr || b.r1 >= rows.count || b.c2 < 0) continue;
      const h = rows.size(b.r1);
      if (!h || rows.pos[b.r1] >= viewTop) continue;                        // heading still on screen
      if (rows.pos[Math.min(b.r2, rows.count - 1) + 1] <= viewTop + h) continue;   // the table has scrolled past too
      if (!(sheet.rows[b.r1] ?? []).some((v, c) => c >= b.c1 && c <= b.c2 && v !== null && v !== '')) continue;
      if (!best || b.r1 > best.r1) best = b;
    }
    if (!best) return null;
    const h = rows.size(best.r1);
    const offset = Math.min(0, rows.pos[Math.min(best.r2, rows.count - 1) + 1] - viewTop - h);
    return { block: best, h, offset };
  }, [sheet.headerBlocks, sheet.rows, scroll.y, FH, fr, rows]);

  // ── coordinate helpers ──
  const cellAt = useCallback((clientX: number, clientY: number, clamp = true): { r: number; c: number; area: 'cell' | 'col' | 'row' | 'corner' } => {
    const rect = scrollerRef.current!.getBoundingClientRect();
    const px = clientX - rect.left - hw, py = clientY - rect.top - hh;
    const curScroll = scrollPosRef.current;
    const cx = px < FW ? px : px + curScroll.x;
    const cy = py < FH ? py : py + curScroll.y;
    const c = cols.indexAt(Math.max(0, cx));
    let r = rows.indexAt(Math.max(0, cy));
    // a click on a kept heading lands on the heading, not the row hidden under it
    if (sticky && py >= FH && py < FH + sticky.h + sticky.offset && c >= sticky.block.c1 && c <= sticky.block.c2) r = sticky.block.r1;
    const area = px < 0 && py < 0 ? 'corner' : py < 0 ? 'col' : px < 0 ? 'row' : 'cell';
    return { r: clamp ? Math.max(0, r) : r, c: clamp ? Math.max(0, c) : c, area };
  }, [hw, hh, FW, FH, cols, rows, sticky]);

  // dragging a page break in Page Break Preview: the break follows the row/column boundary nearest the pointer
  const breakBoundary = useRef<(ev: MouseEvent, axis: 'row' | 'col') => number>(() => 0);
  breakBoundary.current = (ev, axis) => {
    const rect = scrollerRef.current!.getBoundingClientRect();
    const ax = axis === 'row' ? rows : cols;
    const p0 = axis === 'row' ? ev.clientY - rect.top - hh : ev.clientX - rect.left - hw;
    const frozen = axis === 'row' ? FH : FW;
    const at = p0 < frozen ? p0 : p0 + (axis === 'row' ? scroll.y : scroll.x);
    const i = ax.indexAt(Math.max(0, at));
    // past the middle of the row (column) under the pointer: the break goes after it
    return at - ax.pos[i] > ax.size(i) / 2 ? i + 1 : i;
  };
  const startBreakDrag = (axis: 'row' | 'col', at: number, e: React.MouseEvent) => {
    e.preventDefault(); e.stopPropagation();
    let cur: BreakDrag = { axis, from: at, to: at };
    setBreakDrag(cur);
    const boundary = (ev: MouseEvent) => breakBoundary.current(ev, axis);
    const move = (ev: MouseEvent) => { const to = boundary(ev); if (to !== cur.to) { cur = { ...cur, to }; setBreakDrag(cur); } };
    const up = () => {
      window.removeEventListener('mousemove', move);
      window.removeEventListener('mouseup', up);
      setBreakDrag(null);
      if (cur.to !== cur.from) store().movePageBreak(axis, cur.from, cur.to);
    };
    window.addEventListener('mousemove', move);
    window.addEventListener('mouseup', up);
  };

  /** Screen rectangle (relative to the viewport) of a content range; used for overlays like the editor. */
  const screenRect = useCallback((rg: Range) => {
    const x1 = cols.pos[rg.c1], x2 = cols.pos[rg.c2 + 1], y1 = rows.pos[rg.r1], y2 = rows.pos[rg.r2 + 1];
    const left = hw + (rg.c1 < fc ? x1 : x1 - scroll.x), top = hh + (rg.r1 < fr ? y1 : y1 - scroll.y);
    return { left, top, width: x2 - x1, height: y2 - y1 };
  }, [cols, rows, hw, hh, fc, fr, scroll.x, scroll.y]);

  const selRange = normRange({ r1: sel.anchor.r, c1: sel.anchor.c, r2: sel.focus.r, c2: sel.focus.c });
  const extraSel = sel.extra ?? [];
  const colSpans = (): [number, number][] => extraSel.map(x => [x.c1, x.c2]);
  const rowSpans = (): [number, number][] => extraSel.map(x => [x.r1, x.r2]);
  const fullCols = selRange.r1 === 0 && selRange.r2 >= sheet.rowCount - 1;
  const fullRows = selRange.c1 === 0 && selRange.c2 >= sheet.colCount - 1;

  useEffect(() => {
    if (!lastFill) return;
    const u = unionOf(lastFill.src, lastFill.dest);
    if (lastFill.sid !== sid || u.r1 !== selRange.r1 || u.r2 !== selRange.r2 || u.c1 !== selRange.c1 || u.c2 !== selRange.c2) setLastFill(null);
  }, [sid, selRange.r1, selRange.r2, selRange.c1, selRange.c2]); // eslint-disable-line react-hooks/exhaustive-deps
  useEffect(() => { setCard(null); }, [sid]);

  // keep the focused cell visible with breathing room so borders & fill handle are never clipped
  const ensureVisible = useCallback((r: number, c: number) => {
    const el = scrollerRef.current; if (!el) return;
    const viewW = vp.w - hw - FW;
    const viewH = vp.h - hh - FH;
    const padX = Math.min(60, Math.max(24, (cols.size(c) || DEFAULT_COL_WIDTH * zoom) * 0.3));
    const padY = Math.min(40, Math.max(20, (rows.size(r) || DEFAULT_ROW_HEIGHT * zoom) * 0.5));
    let nextVx = scroll.x;
    let nextVy = scroll.y;
    let changed = false;

    if (c >= fc) {
      const x1 = cols.pos[c] - FW, x2 = cols.pos[c + 1] - FW;
      if (x1 < nextVx + padX) { nextVx = Math.max(0, x1 - padX); changed = true; }
      else if (x2 > nextVx + viewW - padX) { nextVx = x2 - viewW + padX; changed = true; }
    }
    if (r >= fr) {
      const y1 = rows.pos[r] - FH, y2 = rows.pos[r + 1] - FH;
      if (y1 < nextVy + padY) { nextVy = Math.max(0, y1 - padY); changed = true; }
      else if (y2 > nextVy + viewH - padY) { nextVy = y2 - viewH + padY; changed = true; }
    }

    if (changed) {
      nextVx = Math.max(0, Math.min(maxVirtualX, nextVx));
      nextVy = Math.max(0, Math.min(maxVirtualY, nextVy));
      setDomScroll(el, nextVx, nextVy);
      setScroll({ x: nextVx, y: nextVy });
    }
  }, [cols, rows, fc, fr, FW, FH, vp.w, vp.h, hw, hh, scroll.x, scroll.y, maxVirtualX, maxVirtualY, virtualToDomX, virtualToDomY, zoom]);

  const centerCell = useCallback((r: number, c: number) => {
    const el = scrollerRef.current; if (!el) return;
    const viewW = vp.w - hw - FW;
    const viewH = vp.h - hh - FH;
    const cellW = cols.size(c) || DEFAULT_COL_WIDTH * zoom;
    const cellH = rows.size(r) || DEFAULT_ROW_HEIGHT * zoom;
    let nextVx = Math.max(0, cols.pos[c] - FW - Math.max(30, (viewW - cellW) / 3));
    let nextVy = Math.max(0, rows.pos[r] - FH - Math.max(30, (viewH - cellH) / 3));
    nextVx = Math.max(0, Math.min(maxVirtualX, nextVx));
    nextVy = Math.max(0, Math.min(maxVirtualY, nextVy));
    setDomScroll(el, nextVx, nextVy);
    setScroll({ x: nextVx, y: nextVy });
  }, [cols, rows, FW, FH, vp.w, vp.h, hw, hh, maxVirtualX, maxVirtualY, virtualToDomX, virtualToDomY, zoom]);

  const focusGrid = () => { if (!useEdit.getState().active && activeRef.current) focusRef.current?.focus({ preventScroll: true }); };
  useEffect(() => { if (!edit.active) focusGrid(); }, [edit.active, sid]); // eslint-disable-line react-hooks/exhaustive-deps
  useEffect(() => {
    const h = () => { if (!activeRef.current) return; focusGrid(); const a = store().selections[sid]?.anchor; if (a) ensureVisible(a.r, a.c); };
    const reveal = () => {
      if (!activeRef.current) return;
      const a = store().selections[sid]?.anchor;
      if (a) {
        const viewW = vp.w - hw - FW;
        const viewH = vp.h - hh - FH;
        const x1 = cols.pos[a.c] - FW, y1 = rows.pos[a.r] - FH;
        if (Math.abs(x1 - scroll.x) > viewW || Math.abs(y1 - scroll.y) > viewH) {
          centerCell(a.r, a.c);
        } else {
          ensureVisible(a.r, a.c);
        }
      }
    };
    const openComment = (e: Event) => {
      if (!activeRef.current) return; const d = (e as CustomEvent<{ r: number; c: number; compose?: boolean }>).detail; setCard({ r: d.r, c: d.c, pinned: true, compose: d.compose }); };
    window.addEventListener('meebi:focus-grid', h);
    window.addEventListener('meebi:reveal', reveal);
    window.addEventListener('meebi:open-comment', openComment);
    return () => { window.removeEventListener('meebi:focus-grid', h); window.removeEventListener('meebi:reveal', reveal); window.removeEventListener('meebi:open-comment', openComment); };
  });

  // ── selection helpers ──
  const select = (anchor: { r: number; c: number }, focus?: { r: number; c: number }) => {
    let a = anchor, f = focus ?? anchor;
    if (!focus) {
      const m = sheet.merges.find(x => inRange(x, anchor.r, anchor.c));
      if (m) { a = { r: m.r1, c: m.c1 }; f = { r: m.r2, c: m.c2 }; }
    }
    store().select(sid, a, f);
  };

  const applyPainter = () => {
    const p = useUi.getState().formatPainter;
    if (!p) return;
    const rg = store().selectedRange(sid);
    store().updateSheet(sid, s => {
      const styles = { ...s.styles };
      for (let r = rg.r1; r <= Math.min(rg.r2, rg.r1 + 5000); r++) for (let c = rg.c1; c <= rg.c2; c++) { if (Object.keys(p).length) styles[cellKey(r, c)] = p; else delete styles[cellKey(r, c)]; }
      return { ...s, styles };
    }, 'Paste formatting');
    useUi.getState().setFormatPainter(null);
  };

  // ── mouse ──
  const dragRef = useRef<{ kind: 'select' | 'point' | 'fill' | 'move'; anchor: { r: number; c: number }; area: string; keep?: boolean; isCopy?: boolean } | null>(null);
  const lastMouse = useRef({ x: 0, y: 0 });

  /** Fill the dragged area a particular way; `redo` first takes back the plain fill that was just made. */
  const runFill = (src: Range, dest: Range, mode: FillMode, redo: boolean) => {
    if (redo) store().undo();
    store().autoFill(sid, src, dest, mode);
    setLastFill({ sid, src, dest, mode });
    store().select(sid, { r: Math.min(src.r1, dest.r1), c: Math.min(src.c1, dest.c1) }, { r: Math.max(src.r2, dest.r2), c: Math.max(src.c2, dest.c2) });
  };
  const autoScrollRef = useRef<number>(0);

  const onMouseDown = (e: React.MouseEvent) => {
    if (e.button !== 0 && e.button !== 1 && e.button !== 2) return;
    if (!activeRef.current) { useUi.getState().setActivePane(paneId); activeRef.current = true; }
    const target = e.target as HTMLElement;
    if (target.closest('[data-noselect]')) return;
    const hit = cellAt(e.clientX, e.clientY);
    const ed = useEdit.getState();
    tabStart.clear();
    if ((e.ctrlKey || e.metaKey) && hit.area === 'cell' && !ed.active) {
      const url = sheet.links?.[cellKey(hit.r, hit.c)];
      if (url) { e.preventDefault(); if (!openExternal(url)) useStore.getState().toast('That link was not opened: only web (http/https), email and phone links open from a sheet.', 'error'); return; }
    }
    // resize handles
    // a double-click on a header edge fits the column (or row) to its text. Caught here, on the
    // second press, because the dblclick event can land on the resize guide instead of the edge
    if (target.dataset.resize && e.detail >= 2 && e.button === 0) {
      e.preventDefault();
      setResizing(null);
      if (target.dataset.resize === 'col') autoFitCols(+target.dataset.idx!); else autoFitRows(+target.dataset.idx!);
      fitDoneRef.current = true;
      return;
    }
    if (target.dataset.resize === 'col') {
      const c = +target.dataset.idx!;
      setResizing({ kind: 'col', idx: c, start: e.clientX, orig: cols.size(c), size: cols.size(c) });
      e.preventDefault();
      return;
    }
    if (target.dataset.resize === 'row') {
      const r = +target.dataset.idx!;
      setResizing({ kind: 'row', idx: r, start: e.clientY, orig: rows.size(r), size: rows.size(r) });
      e.preventDefault();
      return;
    }
    if (target.dataset.fill) {
      rightFillRef.current = e.button === 2;
      dragRef.current = { kind: 'fill', anchor: { r: selRange.r2, c: selRange.c2 }, area: 'cell' };
      e.preventDefault();
      return;
    }
    if (target.dataset.selBorder) {
      dragRef.current = { kind: 'move', anchor: { r: hit.r, c: hit.c }, area: 'cell', isCopy: e.ctrlKey || e.altKey };
      e.preventDefault();
      return;
    }
    if (e.button === 1) {
      // Middle-click toggles Excel-style auto-scroll panning
      e.preventDefault();
      setAutoScrollOrigin(cur => cur ? null : { x: e.clientX, y: e.clientY });
      return;
    }
    if (e.button === 2) {
      if (hit.area === 'cell' && !inRange(selRange, hit.r, hit.c)) select({ r: hit.r, c: hit.c });
      if (hit.area === 'col' && !(fullCols && hit.c >= selRange.c1 && hit.c <= selRange.c2)) store().select(sid, { r: 0, c: hit.c }, { r: sheet.rowCount - 1, c: hit.c });
      if (hit.area === 'row' && !(fullRows && hit.r >= selRange.r1 && hit.r <= selRange.r2)) store().select(sid, { r: hit.r, c: 0 }, { r: hit.r, c: sheet.colCount - 1 });
      return;
    }
    // point mode while editing a formula
    const cellBefore = ed.active ? typedCellOrRangeRef(ed.text, ed.caret) : null;
    const isPointable = ed.active && (canInsertRef(ed.text, ed.caret, ed.refSpan) || (e.shiftKey && (!!ed.refSpan || !!cellBefore)));
    if (isPointable) {
      if (hit.area === 'cell') {
        e.preventDefault();
        let anchor = { r: hit.r, c: hit.c };
        let extend = false;
        if (e.shiftKey) {
          if (ed.refSpan) {
            anchor = ed.refSpan.anchor;
            extend = true;
          } else if (cellBefore) {
            anchor = cellBefore.cell;
            useEdit.setState({ refSpan: { start: cellBefore.start, end: cellBefore.end, anchor, focus: anchor, sheetId: sid } });
            extend = true;
          }
        }
        useEdit.getState().insertRef(sid, anchor, { r: hit.r, c: hit.c }, extend);
        dragRef.current = { kind: 'point', anchor, area: 'cell' };
        return;
      }
      if (hit.area === 'col') {
        e.preventDefault();
        const anchor = e.shiftKey && ed.refSpan ? ed.refSpan.anchor : { r: 0, c: hit.c };
        const extend = e.shiftKey && !!ed.refSpan;
        useEdit.getState().insertRef(sid, anchor, { r: sheet.rowCount - 1, c: hit.c }, extend);
        dragRef.current = { kind: 'point', anchor, area: 'col' };
        return;
      }
      if (hit.area === 'row') {
        e.preventDefault();
        const anchor = e.shiftKey && ed.refSpan ? ed.refSpan.anchor : { r: hit.r, c: 0 };
        const extend = e.shiftKey && !!ed.refSpan;
        useEdit.getState().insertRef(sid, anchor, { r: hit.r, c: sheet.colCount - 1 }, extend);
        dragRef.current = { kind: 'point', anchor, area: 'row' };
        return;
      }
    }
    if (ed.active) {
      if (!ed.commit('none')) return;
    }
    e.preventDefault();
    focusGrid();
    if (hit.area === 'corner') { store().select(sid, { r: 0, c: 0 }, { r: sheet.rowCount - 1, c: sheet.colCount - 1 }); return; }
    if ((e.ctrlKey || e.metaKey || keyMode.current.add) && !e.shiftKey && e.button === 0) {
      // Ctrl+click keeps what is selected and starts another block (cells, columns or rows)
      if (hit.area === 'col') { store().addSelection(sid, { r: 0, c: hit.c }, { r: sheet.rowCount - 1, c: hit.c }); dragRef.current = { kind: 'select', anchor: { r: 0, c: hit.c }, area: 'col', keep: true }; return; }
      if (hit.area === 'row') { store().addSelection(sid, { r: hit.r, c: 0 }, { r: hit.r, c: sheet.colCount - 1 }); dragRef.current = { kind: 'select', anchor: { r: hit.r, c: 0 }, area: 'row', keep: true }; return; }
      store().addSelection(sid, { r: hit.r, c: hit.c });
      dragRef.current = { kind: 'select', anchor: { r: hit.r, c: hit.c }, area: 'cell', keep: true };
      return;
    }
    if (hit.area === 'col') {
      if (e.shiftKey) store().select(sid, { r: 0, c: sel.anchor.c }, { r: sheet.rowCount - 1, c: hit.c }, true);
      else store().select(sid, { r: 0, c: hit.c }, { r: sheet.rowCount - 1, c: hit.c });
      dragRef.current = { kind: 'select', anchor: { r: 0, c: e.shiftKey ? sel.anchor.c : hit.c }, area: 'col', keep: e.shiftKey };
      return;
    }
    if (hit.area === 'row') {
      if (e.shiftKey) store().select(sid, { r: sel.anchor.r, c: 0 }, { r: hit.r, c: sheet.colCount - 1 }, true);
      else store().select(sid, { r: hit.r, c: 0 }, { r: hit.r, c: sheet.colCount - 1 });
      dragRef.current = { kind: 'select', anchor: { r: e.shiftKey ? sel.anchor.r : hit.r, c: 0 }, area: 'row', keep: e.shiftKey };
      return;
    }
    // a click on a checkbox ticks it (the cell is selected too)
    if (e.button === 0 && !e.shiftKey && target.closest('[data-cb]')) { select({ r: hit.r, c: hit.c }); store().toggleCheckboxes(sid, [{ r: hit.r, c: hit.c }]); return; }
    // Shift+click (and Ctrl+Shift+click) stretches the current block and keeps the other blocks
    if (e.shiftKey) { store().select(sid, sel.anchor, { r: hit.r, c: hit.c }, true); dragRef.current = { kind: 'select', anchor: sel.anchor, area: 'cell', keep: true }; return; }
    select({ r: hit.r, c: hit.c });
    dragRef.current = { kind: 'select', anchor: { r: hit.r, c: hit.c }, area: 'cell' };
  };

  useEffect(() => {
    const move = (e: MouseEvent) => {
      lastMouse.current = { x: e.clientX, y: e.clientY };
      if (resizing) {
        const d = (resizing.kind === 'col' ? e.clientX : e.clientY) - resizing.start;
        setResizing(r => (r ? { ...r, size: Math.max(6, r.orig + d) } : r));
        return;
      }
      const drag = dragRef.current;
      if (!drag) return;
      const el = scrollerRef.current!;
      const rect = el.getBoundingClientRect();
      // auto-scroll near edges (scroll sheet while dragging arrow up/down/left/right)
      clearInterval(autoScrollRef.current);
      const dx = e.clientX > rect.right - 25 ? 35 : e.clientX < rect.left + hw + 25 ? -35 : 0;
      const dy = e.clientY > rect.bottom - 25 ? 35 : e.clientY < rect.top + hh + 25 ? -35 : 0;
      if (dx || dy) {
        autoScrollRef.current = window.setInterval(() => {
          const scrollEl = scrollerRef.current;
          if (!scrollEl) return;
          scrollEl.scrollLeft += dx;
          scrollEl.scrollTop += dy;
          const vx = domToVirtualX(scrollEl.scrollLeft);
          const vy = domToVirtualY(scrollEl.scrollTop);
          scrollPosRef.current = { x: vx, y: vy };
          setScroll({ x: vx, y: vy });

          const mx = lastMouse.current.x;
          const my = lastMouse.current.y;
          const curHit = cellAt(mx, my);
          const curDrag = dragRef.current;
          if (!curDrag) return;
          if (curDrag.kind === 'point') {
            useEdit.getState().insertRef(sid, curDrag.anchor, { r: curHit.r, c: curHit.c }, true);
          } else if (curDrag.kind === 'select') {
            if (curDrag.area === 'col') store().select(sid, curDrag.anchor, { r: sheet.rowCount - 1, c: curHit.c }, curDrag.keep);
            else if (curDrag.area === 'row') store().select(sid, curDrag.anchor, { r: curHit.r, c: sheet.colCount - 1 }, curDrag.keep);
            else store().select(sid, curDrag.anchor, { r: curHit.r, c: curHit.c }, curDrag.keep);
          }
        }, 35);
      }
      const hit = cellAt(e.clientX, e.clientY);
      if (drag.kind === 'point') { useEdit.getState().insertRef(sid, drag.anchor, { r: hit.r, c: hit.c }, true); return; }
      if (drag.kind === 'fill') {
        const src = selRange;
        const down = hit.r - src.r2, up = src.r1 - hit.r, right = hit.c - src.c2, left = src.c1 - hit.c;
        const best = Math.max(down, up, right, left);
        if (best <= 0) setFillDrag(null);
        else if (best === down) setFillDrag({ r1: src.r2 + 1, r2: hit.r, c1: src.c1, c2: src.c2 });
        else if (best === up) setFillDrag({ r1: hit.r, r2: src.r1 - 1, c1: src.c1, c2: src.c2 });
        else if (best === right) setFillDrag({ r1: src.r1, r2: src.r2, c1: src.c2 + 1, c2: hit.c });
        else setFillDrag({ r1: src.r1, r2: src.r2, c1: hit.c, c2: src.c1 - 1 });
        return;
      }
      if (drag.kind === 'move') {
        const dr = hit.r - drag.anchor.r;
        const dc = hit.c - drag.anchor.c;
        const h = selRange.r2 - selRange.r1;
        const w = selRange.c2 - selRange.c1;
        const r1 = Math.max(0, Math.min(sheet.rowCount - 1 - h, selRange.r1 + dr));
        const c1 = Math.max(0, Math.min(sheet.colCount - 1 - w, selRange.c1 + dc));
        setMoveDrag({
          src: selRange,
          dest: { r1, c1, r2: r1 + h, c2: c1 + w },
          isCopy: e.ctrlKey || e.altKey,
        });
        return;
      }
      if (drag.area === 'col') store().select(sid, drag.anchor, { r: sheet.rowCount - 1, c: hit.c }, drag.keep);
      else if (drag.area === 'row') store().select(sid, drag.anchor, { r: hit.r, c: sheet.colCount - 1 }, drag.keep);
      else store().select(sid, drag.anchor, { r: hit.r, c: hit.c }, drag.keep);
    };
    const up = () => {
      clearInterval(autoScrollRef.current);
      if (resizing) {
        const s = store();
        // a click (or the first half of a double-click) on the edge changes nothing
        if (resizing.size === resizing.orig) { setResizing(null); return; }
        if (resizing.kind === 'col') s.setColWidth(sid, fitTargets(resizing.idx, selRange.c1, selRange.c2, colSpans()), resizing.size / zoom);
        else s.setRowHeight(sid, fitTargets(resizing.idx, selRange.r1, selRange.r2, rowSpans()), resizing.size / zoom);
        setResizing(null);
        return;
      }
      const drag = dragRef.current;
      dragRef.current = null;
      if (drag?.kind === 'fill' && fillDrag) {
        if (rightFillRef.current) {
          // right-drag: ask how to fill, like Excel
          setFillMenu({ x: lastMouse.current.x, y: lastMouse.current.y, src: selRange, dest: fillDrag, redo: false });
        } else {
          store().autoFill(sid, selRange, fillDrag);
          setLastFill({ sid, src: selRange, dest: fillDrag, mode: 'auto' });
          store().select(sid, { r: Math.min(selRange.r1, fillDrag.r1), c: Math.min(selRange.c1, fillDrag.c1) }, { r: Math.max(selRange.r2, fillDrag.r2), c: Math.max(selRange.c2, fillDrag.c2) });
          setFillDrag(null);
        }
      } else if (drag?.kind === 'fill') rightFillRef.current = false;
      if (drag?.kind === 'move') {
        if (moveDrag && (moveDrag.dest.r1 !== moveDrag.src.r1 || moveDrag.dest.c1 !== moveDrag.src.c1)) {
          const isCopy = moveDrag.isCopy;
          const data = store().copy(!isCopy);
          if (data) {
            store().pasteInternal({ r: moveDrag.dest.r1, c: moveDrag.dest.c1 }, data, 'all');
            store().toast(isCopy ? 'Copied cell(s)' : 'Moved cell(s)', 'success');
          }
        }
        setMoveDrag(null);
      }
      if (drag?.kind === 'select') applyPainter();
    };
    const tmove = (e: TouchEvent) => {
      if (!dragRef.current && !resizing) return;
      e.preventDefault();
      const t = e.touches[0];
      if (t) move({ clientX: t.clientX, clientY: t.clientY } as MouseEvent);
    };
    const tend = () => { if (dragRef.current || resizing) up(); };
    window.addEventListener('mousemove', move);
    window.addEventListener('mouseup', up);
    window.addEventListener('touchmove', tmove, { passive: false });
    window.addEventListener('touchend', tend);
    return () => {
      window.removeEventListener('mousemove', move); window.removeEventListener('mouseup', up);
      window.removeEventListener('touchmove', tmove); window.removeEventListener('touchend', tend);
    };
  });

  // double-clicking a header edge fits every selected column (or row) to its own text, like Excel
  const autoFitCols = (c: number) => {
    const targets = fitTargets(c, selRange.c1, selRange.c2, colSpans());
    const widths = fitColumnWidths(sheet, targets, getValue, sheetTables);
    store().updateSheet(sid, s => withColWidths(s, widths), targets.length > 1 ? 'AutoFit columns' : 'AutoFit column');
  };
  const autoFitRows = (r: number) => {
    const targets = fitTargets(r, selRange.r1, selRange.r2, rowSpans());
    const heights = fitRowHeights(sheet, targets, getValue);
    store().updateSheet(sid, s => withRowHeights(s, heights), targets.length > 1 ? 'AutoFit rows' : 'AutoFit row');
  };

  const onDoubleClick = (e: React.MouseEvent) => {
    const target = e.target as HTMLElement;
    // already fitted on the second press (see onMouseDown)
    if (fitDoneRef.current) { fitDoneRef.current = false; return; }
    if (target.dataset.resize === 'col') { autoFitCols(+target.dataset.idx!); return; }
    if (target.dataset.resize === 'row') { autoFitRows(+target.dataset.idx!); return; }
    if (target.dataset.fill) {
      e.preventDefault();
      // Excel-style double click on fill handle: auto-fill down based on adjacent column length
      const refCol = selRange.c1 > 0 ? selRange.c1 - 1 : (selRange.c2 + 1 < sheet.colCount ? selRange.c2 + 1 : -1);
      if (refCol >= 0) {
        let endRow = selRange.r2;
        for (let r = selRange.r2 + 1; r < sheet.rowCount; r++) {
          const val = getValue(r, refCol);
          if (val !== null && val !== '') {
            endRow = r;
          } else {
            break;
          }
        }
        if (endRow > selRange.r2) {
          const destRange: Range = { r1: selRange.r1, c1: selRange.c1, r2: endRow, c2: selRange.c2 };
          store().autoFill(sid, selRange, destRange, 'auto');
          setLastFill({ sid, src: selRange, dest: destRange, mode: 'auto' });
          store().select(sid, { r: selRange.r1, c: selRange.c1 }, { r: endRow, c: selRange.c2 });
        }
      }
      return;
    }
    const hit = cellAt(e.clientX, e.clientY);
    if (hit.area !== 'cell') return;
    const m = sheet.merges.find(x => inRange(x, hit.r, hit.c));
    const r = m ? m.r1 : hit.r, c = m ? m.c1 : hit.c;
    // in a PivotTable: a value shows the rows behind it, a group label expands or collapses
    if (pivotAt(store().wb, sid, r, c)) {
      const pm = pivotMarks.get(cellKey(r, c));
      if (pm?.toggle) store().togglePivotGroup(pm.pivot, pm.toggle.path);
      else store().drillPivot(sid, r, c);
      return;
    }
    edit.start(sid, r, c, editTextFor(sheet, r, c, getValue(r, c)), 'edit');
  };

  // hovering a cell with a note or comment shows it beside the cell
  const onHover = (e: React.MouseEvent) => {
    if (dragRef.current || resizing || e.buttons) return;
    const hit = cellAt(e.clientX, e.clientY, false);
    const k = hit.area === 'cell' ? cellKey(hit.r, hit.c) : '';
    const has = !!k && (sheet.notes?.[k] !== undefined || !!sheet.comments?.[k]);
    if (card?.pinned) return;
    clearTimeout(hoverTimer.current);
    if (has && (card?.r !== hit.r || card?.c !== hit.c)) hoverTimer.current = window.setTimeout(() => setCard({ r: hit.r, c: hit.c, pinned: false }), 250);
    else if (!has && card) hoverTimer.current = window.setTimeout(() => setCard(null), 300);
  };
  useEffect(() => {
    const keep = () => clearTimeout(hoverTimer.current);
    window.addEventListener('meebi:card-hover', keep);
    return () => window.removeEventListener('meebi:card-hover', keep);
  }, []);

  // ── touch: tap selects, double-tap edits, long-press opens the menu, drag the round handle to extend ──
  const touchRef = useRef<{ x: number; y: number; moved: boolean; long: boolean; timer: number; mode: 'tap' | 'drag' } | null>(null);
  const lastTapRef = useRef<{ t: number; r: number; c: number } | null>(null);
  // a finger scrolls the sheet held to one direction, with a short glide (see touchPan.ts); the grid's own
  // drags (select mode, the extend handle, a held finger's menu) keep the finger to themselves
  // The finger moves the sheet's picture straight from its own scroll position, once per screen frame,
  // and the scroll box catches up when the finger and its glide are done. On an iPhone, moving the
  // scroll box itself under the pinned cell layer made the sheet jerk and skip columns.
  const panLimits = useRef({ x: 0, y: 0 });
  panLimits.current = { x: maxVirtualX, y: maxVirtualY };
  const syncDom = useRef(setDomScroll);
  syncDom.current = setDomScroll;
  const panFrame = useRef(0);
  const sheetPan = useMemo<PanTarget>(() => ({
    pos: () => scrollPosRef.current,
    to: (x, y) => {
      const nx = Math.max(0, Math.min(panLimits.current.x, x)), ny = Math.max(0, Math.min(panLimits.current.y, y));
      scrollPosRef.current = { x: nx, y: ny };
      lastScrollAt.current = performance.now();
      if (!panFrame.current) panFrame.current = requestAnimationFrame(() => {
        panFrame.current = 0;
        const at = scrollPosRef.current;
        setScroll({ x: at.x, y: at.y });
        setMoving(true);
        clearTimeout(movingTimer.current);
        movingTimer.current = window.setTimeout(() => setMoving(false), 900);
      });
      return { x: nx, y: ny };
    },
    settle: () => {
      const el = scrollerRef.current;
      if (el) { const at = scrollPosRef.current; syncDom.current(el, at.x, at.y); }
    },
  }), []); // eslint-disable-line react-hooks/exhaustive-deps
  useEffect(() => () => cancelAnimationFrame(panFrame.current), []);
  useTouchPan(scrollerRef, () => useUi.getState().touchSelect || !!touchRef.current?.long || touchRef.current?.mode === 'drag', sheetPan);
  const fakeMouse = (t: { clientX: number; clientY: number }, target: EventTarget, button = 0) =>
    ({ button, target, clientX: t.clientX, clientY: t.clientY, shiftKey: false, ctrlKey: false, metaKey: false, preventDefault() { /* synthetic */ } }) as unknown as React.MouseEvent;
  const onTouchStart = (e: React.TouchEvent) => {
    if (touchRef.current) clearTimeout(touchRef.current.timer);
    touchRef.current = null;
    if (e.touches.length !== 1) return;
    const t = e.touches[0];
    const target = e.target as HTMLElement;
    if (target.closest('[data-noselect]')) return;
    if (target.dataset.extend) {
      dragRef.current = { kind: 'select', anchor: sel.anchor, area: 'cell' };
      touchRef.current = { x: t.clientX, y: t.clientY, moved: true, long: false, timer: 0, mode: 'drag' };
      return;
    }
    if (target.dataset.resize || target.dataset.fill) {
      onMouseDown(fakeMouse(t, target));
      touchRef.current = { x: t.clientX, y: t.clientY, moved: true, long: false, timer: 0, mode: 'drag' };
      return;
    }
    // Select mode (touch toolbar): a finger drag picks a block of cells, like a mouse drag
    if (useUi.getState().touchSelect) {
      onMouseDown(fakeMouse(t, target));
      touchRef.current = { x: t.clientX, y: t.clientY, moved: true, long: false, timer: 0, mode: 'drag' };
      return;
    }
    const pt = { clientX: t.clientX, clientY: t.clientY };
    const timer = window.setTimeout(() => {
      const tr = touchRef.current;
      if (!tr || tr.moved) return;
      tr.long = true;
      onMouseDown(fakeMouse(pt, target, 2));
      const hit = cellAt(pt.clientX, pt.clientY);
      setCtxMenu({ x: pt.clientX, y: pt.clientY, area: hit.area === 'col' ? 'col' : hit.area === 'row' ? 'row' : 'cell' });
      navigator.vibrate?.(10);
    }, 500);
    touchRef.current = { x: t.clientX, y: t.clientY, moved: false, long: false, timer, mode: 'tap' };
  };
  const onTouchMove = (e: React.TouchEvent) => {
    const tr = touchRef.current;
    if (!tr || tr.mode !== 'tap' || tr.moved) return;
    const t = e.touches[0];
    if (Math.abs(t.clientX - tr.x) + Math.abs(t.clientY - tr.y) > 10) { tr.moved = true; clearTimeout(tr.timer); }
  };
  const onTouchEnd = (e: React.TouchEvent) => {
    const tr = touchRef.current;
    touchRef.current = null;
    if (!tr) return;
    clearTimeout(tr.timer);
    if (tr.mode === 'drag' || tr.long) { e.preventDefault(); return; } // the window listener finishes drags
    if (tr.moved || scrollerRef.current?.dataset.glideStopped) return; // it was a scroll, or a touch that stopped one
    e.preventDefault(); // no emulated mouse events
    const t = e.changedTouches[0];
    const hit = cellAt(t.clientX, t.clientY);
    const last = lastTapRef.current;
    if (hit.area === 'cell' && last && Date.now() - last.t < 400 && last.r === hit.r && last.c === hit.c) {
      lastTapRef.current = null;
      onDoubleClick(fakeMouse(t, e.target));
      return;
    }
    lastTapRef.current = hit.area === 'cell' ? { t: Date.now(), r: hit.r, c: hit.c } : null;
    onMouseDown(fakeMouse(t, e.target));
    dragRef.current = null;
  };

  // ── keyboard ──
  const isHiddenRow = (r: number) => rows.size(r) === 0;
  const isHiddenCol = (c: number) => cols.size(c) === 0;
  const step = (pos: { r: number; c: number }, dr: number, dc: number) => {
    let { r, c } = pos;
    if (dr > 0 && r >= sheet.rowCount - 5) {
      store().growSheet(sid, sheet.rowCount + 500, sheet.colCount);
    }
    if (dc > 0 && c >= sheet.colCount - 5) {
      store().growSheet(sid, sheet.rowCount, sheet.colCount + 50);
    }
    if (dr) { do { r += dr; } while (r > 0 && r < sheet.rowCount - 1 && isHiddenRow(r)); }
    if (dc) { do { c += dc; } while (c > 0 && c < sheet.colCount - 1 && isHiddenCol(c)); }
    return { r: Math.max(0, r), c: Math.max(0, c) };
  };
  const arrowsOf = (k: string) => ({ ArrowDown: 1, ArrowUp: 1, ArrowRight: 1, ArrowLeft: 1 } as Record<string, number>)[k];
  const isEmpty = (r: number, c: number) => { const v = getValue(r, c); return v === null || v === ''; };
  const jump = (pos: { r: number; c: number }, dr: number, dc: number) => {
    const ext = usedExtent(sheet);
    const maxR = Math.max(ext.rows, 1) - 1, maxC = Math.max(ext.cols, 1) - 1;
    let { r, c } = pos;
    const inb = (rr: number, cc: number) => rr >= 0 && cc >= 0 && rr <= Math.max(maxR, pos.r) && cc <= Math.max(maxC, pos.c);
    const nr = r + dr, nc = c + dc;
    if (!inb(nr, nc)) return dr > 0 ? { r: Math.max(maxR, r), c } : dc > 0 ? { r, c: Math.max(maxC, c) } : { r: dr < 0 ? 0 : r, c: dc < 0 ? 0 : c };
    if (!isEmpty(r, c) && !isEmpty(nr, nc)) {
      while (inb(r + dr, c + dc) && !isEmpty(r + dr, c + dc)) { r += dr; c += dc; }
      return { r, c };
    }
    r = nr; c = nc;
    let steps = 0;
    while (inb(r, c) && isEmpty(r, c)) {
      if (!inb(r + dr, c + dc)) break;
      r += dr; c += dc;
      // a long empty stretch (data far away at row 1,000,000,000): look the next cell up instead of walking
      if (++steps === 4096) {
        const f = nextFilled(sheet, r, c, dr, dc);
        if (f && inb(f.r, f.c)) return f;
        return dr > 0 ? { r: Math.max(maxR, pos.r), c } : dc > 0 ? { r, c: Math.max(maxC, pos.c) } : { r: dr < 0 ? 0 : r, c: dc < 0 ? 0 : c };
      }
    }
    return { r, c };
  };

  // F8 extends the selection with the arrows, Shift+F8 adds blocks by clicking, End then an arrow jumps to the data's edge
  const keyMode = useRef<{ extend: boolean; add: boolean; end: boolean }>({ extend: false, add: false, end: false });
  /** Ctrl+A: the table or the block of data around the cell first, then used sheet range, then the whole sheet. */
  const selectAllSmart = () => {
    const s = store();
    const { r, c } = sel.anchor;
    const t = sheetTables.find(x => !x.big && r >= x.headerRow && r <= x.endRow && c >= x.c1 && c <= x.c2);
    const rg = t ? { r1: t.headerRow, c1: t.c1, r2: t.endRow, c2: t.c2 } : currentRegion(sheet, r, c);
    // Has region with multiple cells?
    const hasMultiRegion = (rg.r2 > rg.r1 || rg.c2 > rg.c1);
    const isRegionSelected = rg.r1 === selRange.r1 && rg.r2 === selRange.r2 && rg.c1 === selRange.c1 && rg.c2 === selRange.c2;

    if (hasMultiRegion && !isRegionSelected) {
      // 1st step in table/cluster: select the cluster
      s.select(sid, { r: rg.r1, c: rg.c1 }, { r: rg.r2, c: rg.c2 });
    } else {
      // 2nd Ctrl+A (or the first one outside a block): the entire sheet, as in Excel
      s.select(sid, { r: 0, c: 0 }, { r: sheet.rowCount - 1, c: sheet.colCount - 1 });
    }
  };

  const moveSel = (focus: { r: number; c: number }, extend: boolean) => {
    if (extend) store().select(sid, sel.anchor, focus, true);
    else select(focus);
    ensureVisible(focus.r, focus.c);
  };

  /** The checkbox cells of the selection (Space ticks them), within the data. */
  const checkboxCells = () => {
    const out: { r: number; c: number }[] = [];
    const lastRow = Math.max(sel.anchor.r, sheet.rows.length - 1);
    for (const rg of store().selectedRanges(sid)) {
      for (let r = rg.r1; r <= Math.min(rg.r2, lastRow) && out.length < 100_000; r++) for (let c = rg.c1; c <= rg.c2; c++) if (getStyle(sheet, r, c)?.cb) out.push({ r, c });
    }
    return out;
  };

  /** The error-checking menu's fixes, for every selected cell with the same kind of issue. */
  const fixIssue = (r: number, c: number, issue: CellIssue, how: 'fix' | 'ignore') => {
    const cells: { r: number; c: number; issue: CellIssue }[] = [];
    const lastRow = sheet.rows.length - 1;
    for (const rg of store().selectedRanges(sid)) {
      for (let rr = rg.r1; rr <= Math.min(rg.r2, lastRow) && cells.length < 100_000; rr++) for (let cc = rg.c1; cc <= rg.c2; cc++) {
        const it = rr === r && cc === c ? issue : cellIssue(sheet, rr, cc);
        if (it && it.kind === issue.kind) cells.push({ r: rr, c: cc, issue: it });
      }
    }
    if (!cells.some(x => x.r === r && x.c === c)) cells.push({ r, c, issue });
    if (how === 'ignore') {
      store().updateSheet(sid, x => ({ ...x, ignoredErrors: { ...(x.ignoredErrors ?? {}), ...Object.fromEntries(cells.map(p => [cellKey(p.r, p.c), true])) } }), 'Ignore error');
      return;
    }
    const updates = cells.map(p => ({ r: p.r, c: p.c, v: p.issue.kind === 'numberAsText' ? p.issue.value : p.issue.formula }));
    store().commit(issue.kind === 'numberAsText' ? 'Convert to number' : 'Copy formula', wb => ({
      ...wb,
      sheets: wb.sheets.map(x => {
        if (x.id !== sid) return x;
        let y = setCells(x, updates);
        // numbers kept as text by a Text (@) format lose that format, so they stay numbers
        if (issue.kind === 'numberAsText') {
          const styles = { ...y.styles };
          for (const p of cells) { const k = cellKey(p.r, p.c); if (styles[k]?.nf === '@') { const { nf: _nf, ...rest } = styles[k]; if (Object.keys(rest).length) styles[k] = rest; else delete styles[k]; } }
          y = { ...y, styles };
        }
        return y;
      }),
    }));
  };

  const onKeyDown = (e: React.KeyboardEvent) => {
    const s = store();
    const ctrl = e.ctrlKey || e.metaKey;
    const k = e.key;
    const cur = sel.focus;
    if (k.startsWith('Arrow') || k === 'Home' || k === 'PageUp' || k === 'PageDown') tabStart.clear();
    if (appShortcut(e)) return;
    const mode = keyMode.current;
    if (k === 'F8' && !ctrl && !e.altKey) {
      e.preventDefault();
      if (e.shiftKey) { mode.add = !mode.add; mode.extend = false; s.toast(mode.add ? 'Add to selection: click or drag to add more cells. Shift+F8 or Esc to stop.' : 'Add to selection is off.', 'info'); }
      else { mode.extend = !mode.extend; mode.add = false; s.toast(mode.extend ? 'Extend selection: the arrow keys now stretch the selection. F8 or Esc to stop.' : 'Extend selection is off.', 'info'); }
      return;
    }
    if (k === 'End' && !ctrl && !e.altKey) { e.preventDefault(); mode.end = !mode.end; return; }
    const endJump = mode.end && !!arrowsOf(k);
    if (k !== 'Shift' && k !== 'End') mode.end = false;
    if (e.altKey && (k === 'PageDown' || k === 'PageUp')) {
      e.preventDefault();
      const n = Math.max(1, mainC2 - mainC1);
      moveSel(step(cur, 0, k === 'PageDown' ? n : -n), e.shiftKey || mode.extend);
      return;
    }
    if (k === 'Backspace' && e.shiftKey && !ctrl) { e.preventDefault(); s.select(sid, sel.anchor, sel.anchor); return; }
    if (ctrl && k === '.') {
      // Excel: Ctrl+. moves the active cell clockwise round the corners of the selection
      e.preventDefault();
      const corners = [{ r: selRange.r1, c: selRange.c1 }, { r: selRange.r1, c: selRange.c2 }, { r: selRange.r2, c: selRange.c2 }, { r: selRange.r2, c: selRange.c1 }];
      const i = corners.findIndex(p => p.r === sel.anchor.r && p.c === sel.anchor.c);
      const a = corners[(i + 1) % 4];
      s.select(sid, a, corners[(i + 3) % 4]);
      ensureVisible(a.r, a.c);
      return;
    }
    const pageRows = Math.max(1, Math.floor((vp.h - hh) / (24 * zoom)) - 1);
    const arrows: Record<string, [number, number]> = { ArrowDown: [1, 0], ArrowUp: [-1, 0], ArrowRight: [0, 1], ArrowLeft: [0, -1] };
    if (k === 'ArrowDown' && e.altKey) { e.preventDefault(); openValidationList(); return; }
    if (arrows[k]) {
      e.preventDefault();
      const [dr, dc] = arrows[k];
      moveSel(ctrl || endJump ? jump(cur, dr, dc) : step(cur, dr, dc), e.shiftKey || mode.extend);
      return;
    }
    if (k === 'PageDown' || k === 'PageUp') { e.preventDefault(); moveSel(step(cur, k === 'PageDown' ? pageRows : -pageRows, 0), e.shiftKey || mode.extend); return; }
    if (k === 'Home') { e.preventDefault(); moveSel(ctrl ? { r: 0, c: 0 } : { r: cur.r, c: 0 }, e.shiftKey || mode.extend); return; }
    if (k === 'End' && ctrl) { e.preventDefault(); const ext = usedExtent(sheet); moveSel({ r: Math.max(0, ext.rows - 1), c: Math.max(0, ext.cols - 1) }, e.shiftKey || mode.extend); return; }
    if (k === 'Tab') { e.preventDefault(); if (e.shiftKey) tabStart.clear(); else tabStart.note(sel.anchor.c); moveSel(step(sel.anchor, 0, e.shiftKey ? -1 : 1), false); return; }
    if (k === 'Enter') {
      e.preventDefault();
      const tc = tabStart.take();
      if (tc !== null && !e.shiftKey && selRange.r1 === selRange.r2 && selRange.c1 === selRange.c2) { moveSel({ r: cur.r + 1, c: tc }, false); return; }
      if (selRange.r1 !== selRange.r2 || selRange.c1 !== selRange.c2) {
        // move within the selection like Excel
        let { r, c } = sel.anchor;
        r += e.shiftKey ? -1 : 1;
        if (r > selRange.r2) { r = selRange.r1; c = c + 1 > selRange.c2 ? selRange.c1 : c + 1; }
        if (r < selRange.r1) { r = selRange.r2; c = c - 1 < selRange.c1 ? selRange.c2 : c - 1; }
        s.select(sid, { r, c }, sel.focus);
        return;
      }
      moveSel(step(cur, e.shiftKey ? -1 : 1, 0), false);
      return;
    }
    if (k === 'F2' && !e.shiftKey) { e.preventDefault(); edit.start(sid, sel.anchor.r, sel.anchor.c, editTextFor(sheet, sel.anchor.r, sel.anchor.c, getValue(sel.anchor.r, sel.anchor.c)), 'edit'); return; }
    if (k === 'Delete' || k === 'Backspace') {
      e.preventDefault();
      if (k === 'Backspace' && selRange.r1 === selRange.r2 && selRange.c1 === selRange.c2) { edit.start(sid, sel.anchor.r, sel.anchor.c, '', 'enter'); return; }
      // checkboxes: Delete unticks them, and on unticked ones removes them (like Excel)
      if (s.deleteCheckboxes(sid, s.selectedRanges(sid))) return;
      for (const rg of s.selectedRanges(sid)) s.clearRange(sid, rg, 'contents');
      return;
    }
    if (k === 'Escape') {
      mode.extend = false; mode.add = false; mode.end = false;
      // let go of everything: copy marquee, format painter, traces, and a multi-cell selection (back to the active cell)
      if (s.clipboard) useStore.setState({ clipboard: null });
      useUi.getState().setFormatPainter(null); useUi.getState().setTrace(null);
      setCard(null); setLastFill(null);
      if (sel.anchor.r !== sel.focus.r || sel.anchor.c !== sel.focus.c || extraSel.length) s.select(sid, sel.anchor, sel.anchor);
      return;
    }
    if (k === 'F4' && !ctrl) { e.preventDefault(); s.repeatLast(); return; }
    if (k === 'F9') { e.preventDefault(); s.engine.fullRecalc(s.wb); useStore.setState({ gen: s.engine.generation }); return; }
    if (k === 'F11' && e.shiftKey) { e.preventDefault(); s.addSheet(); return; }
    if (k === 'F11') { e.preventDefault(); insertChart('recommended', true); return; }
    if (k === 'F1' && e.altKey) { e.preventDefault(); insertChart('recommended'); return; }
    if (k === 'F2' && e.shiftKey && ctrl) { e.preventDefault(); setCard({ r: sel.anchor.r, c: sel.anchor.c, pinned: true, compose: !sheet.comments?.[cellKey(sel.anchor.r, sel.anchor.c)] }); return; }
    if (k === 'F2' && e.shiftKey) { e.preventDefault(); useUi.getState().open('note'); return; }
    if (ctrl && (k === 'PageDown' || k === 'PageUp')) {
      e.preventDefault();
      const shown = s.wb.sheets.filter(x => !x.hidden);
      const i = shown.findIndex(x => x.id === sid);
      const next = shown[(i + (k === 'PageDown' ? 1 : -1) + shown.length) % shown.length];
      if (next) s.setActiveSheet(next.id);
      return;
    }
    if (ctrl && e.shiftKey && k.toLowerCase() === 'u') { e.preventDefault(); useUi.getState().setBarExpanded(!useUi.getState().barExpanded); return; }
    if (ctrl && e.altKey && (k.toLowerCase() === 'v' || k.toLowerCase() === 'm')) {
      e.preventDefault();
      if (k.toLowerCase() === 'v') useUi.getState().open('pasteSpecial');
      else setCard({ r: sel.anchor.r, c: sel.anchor.c, pinned: true, compose: !sheet.comments?.[cellKey(sel.anchor.r, sel.anchor.c)] });
      return;
    }
    if (ctrl && e.shiftKey) {
      // number format and border shortcuts (Ctrl+Shift+$ % # @ ! ~ ^ & _)
      const fmts: Record<string, string | undefined> = { '$': currencyFormat({ code: defaultCurrencyCode(s.wb.settings) }), '%': '0%', '#': 'dd-mmm-yy', '@': 'h:mm AM/PM', '!': '#,##0.00', '~': undefined, '^': '0.00E+00' };
      if (k in fmts) { e.preventDefault(); s.styleSelection({ nf: fmts[k] }); return; }
      if (k === '&') { e.preventDefault(); outlineBorder(); return; }
      if (k === '_') { e.preventDefault(); s.styleSelection({ bd: undefined }); return; }
      if (k === ':') { e.preventDefault(); const n = new Date(); s.setCellInput(sid, sel.anchor.r, sel.anchor.c, `${n.getHours()}:${String(n.getMinutes()).padStart(2, '0')}`); return; }
      if (k === '"') { e.preventDefault(); if (sel.anchor.r > 0) { const v = getValue(sel.anchor.r - 1, sel.anchor.c); edit.start(sid, sel.anchor.r, sel.anchor.c, v === null || isError(v) ? '' : String(v), 'enter'); } return; }
      if (k === ' ') { e.preventDefault(); selectAllSmart(); return; }
      if (k === '+' || k === '=') { e.preventDefault(); if (fullRows) s.insertRows(selRange.r1, selRange.r2 - selRange.r1 + 1); else if (fullCols) s.insertCols(selRange.c1, selRange.c2 - selRange.c1 + 1); else useUi.getState().open('insertCells', { insert: true }); return; }
      if (k.toLowerCase() === 'o') {
        // select the cells with notes or comments
        e.preventDefault();
        const keys = [...Object.keys(sheet.notes ?? {}), ...Object.keys(sheet.comments ?? {})].map(x => x.split(':').map(Number));
        if (!keys.length) { s.toast('No cells on this sheet have notes or comments.', 'info'); return; }
        keys.forEach(([r, c], i) => { if (i === 0) s.select(sid, { r, c }, { r, c }); else s.addSelection(sid, { r, c }); });
        return;
      }
      if (k.toLowerCase() === 't') {
        // a table's total row on and off
        e.preventDefault();
        const t = sheetTables.find(x => !x.big && sel.anchor.r >= x.headerRow && sel.anchor.r <= x.endRow + 1 && sel.anchor.c >= x.c1 && sel.anchor.c <= x.c2);
        if (t) s.commit('Total row', wb => ({ ...wb, tables: wb.tables.map(x => (x.id === t.id ? { ...x, totals: x.totals ? undefined : { [String(sheet.rows[x.headerRow]?.[x.c2] ?? '')]: 'sum' } } : x)) }));
        return;
      }
      if (k === '*') { e.preventDefault(); const rg = currentRegion(sheet, sel.anchor.r, sel.anchor.c); s.select(sid, { r: rg.r1, c: rg.c1 }, { r: rg.r2, c: rg.c2 }); return; }
      if (k === '(') { e.preventDefault(); s.hideRows(Array.from({ length: selRange.r2 - selRange.r1 + 3 }, (_, i) => Math.max(0, selRange.r1 - 1) + i), false); return; }
      if (k === ')') { e.preventDefault(); s.hideCols(Array.from({ length: selRange.c2 - selRange.c1 + 3 }, (_, i) => Math.max(0, selRange.c1 - 1) + i), false); return; }
    }
    if (ctrl) {
      if (e.altKey) {
        if (k.toLowerCase() === 'h') { e.preventDefault(); s.applyCellStyleBulk('headers', e.shiftKey); return; }
        if (k.toLowerCase() === 'd') { e.preventDefault(); s.applyCellStyleBulk('data', e.shiftKey); return; }
      }
      // Ctrl+2, 3 and 4 are Excel's other keys for bold, italic and underline
      const lk = !e.shiftKey && !e.altKey ? ({ '2': 'b', '3': 'i', '4': 'u' } as Record<string, string>)[k] ?? k.toLowerCase() : k.toLowerCase();
      if (lk === 'e') { e.preventDefault(); const n = s.flashFill(sid, sel.anchor.r, sel.anchor.c); if (n < 0) return; s.toast(n ? `Flash Fill filled ${n} cell${n > 1 ? 's' : ''}.` : 'Flash Fill needs one or two examples typed next to your data, then press Ctrl+E below them.', n ? 'success' : 'info'); return; }
      if (lk === 'k') { e.preventDefault(); useUi.getState().open('link'); return; }
      if (k === '5') { e.preventDefault(); const st = getStyle(sheet, sel.anchor.r, sel.anchor.c); s.styleSelection({ s: !st?.s }); return; }
      if (k === '9') { e.preventDefault(); s.hideRows(s.selectedRanges(sid).flatMap(rg => Array.from({ length: Math.min(rg.r2 - rg.r1 + 1, 100000) }, (_, i) => rg.r1 + i)), true); return; }
      if (k === '0') { e.preventDefault(); s.hideCols(s.selectedRanges(sid).flatMap(rg => Array.from({ length: rg.c2 - rg.c1 + 1 }, (_, i) => rg.c1 + i)), true); return; }
      if (k === "'") { e.preventDefault(); if (sel.anchor.r > 0) { const raw = sheet.rows[sel.anchor.r - 1]?.[sel.anchor.c]; edit.start(sid, sel.anchor.r, sel.anchor.c, raw === null || raw === undefined ? '' : String(raw), 'edit'); } return; }
      if (k === '[') { e.preventDefault(); traceCells('pre'); return; }
      if (k === ']') { e.preventDefault(); traceCells('dep'); return; }
      if (k === 'Backspace') { e.preventDefault(); ensureVisible(sel.anchor.r, sel.anchor.c); return; }
      if (lk === 'p') { e.preventDefault(); useUi.getState().open('print'); return; }
      if (lk === 'a') { e.preventDefault(); selectAllSmart(); return; }
      if (lk === 'z') { e.preventDefault(); if (e.shiftKey) s.redo(); else s.undo(); return; }
      if (lk === 'y') { e.preventDefault(); s.redo(); return; }
      if (lk === 'b') { e.preventDefault(); const st = getStyle(sheet, sel.anchor.r, sel.anchor.c); s.styleSelection({ b: !st?.b }); return; }
      if (lk === 'i') { e.preventDefault(); const st = getStyle(sheet, sel.anchor.r, sel.anchor.c); s.styleSelection({ i: !st?.i }); return; }
      if (lk === 'u') { e.preventDefault(); const st = getStyle(sheet, sel.anchor.r, sel.anchor.c); s.styleSelection({ u: !st?.u }); return; }
      if (lk === 'd') { e.preventDefault(); s.fill('down'); return; }
      if (lk === 'r') {
        e.preventDefault();
        if (e.shiftKey) {
          s.recalc();
          s.model.setWorkbook(s.wb);
          s.toast('Recalculated & refreshed workbook', 'success');
        } else {
          useUi.getState().open('replace');
        }
        return;
      }
      if (lk === 'f') { e.preventDefault(); useUi.getState().open('find'); return; }
      if (lk === 'h') { e.preventDefault(); useUi.getState().open('replace'); return; }
      if (lk === 'g') { e.preventDefault(); useUi.getState().open('goTo'); return; }
      if (lk === '1') { e.preventDefault(); useUi.getState().open('formatCells'); return; }
      if (lk === 't' || lk === 'l') { e.preventDefault(); if (lk === 'l' && e.shiftKey) s.toggleFilter(); else useUi.getState().open('createTable'); return; }
      if (k === ';') { e.preventDefault(); const n = new Date(); s.setCellInput(sid, sel.anchor.r, sel.anchor.c, `${n.getFullYear()}-${n.getMonth() + 1}-${n.getDate()}`); return; }
      if (k === '`') { e.preventDefault(); useUi.getState().setShowFormulas(!useUi.getState().showFormulas); return; }
      if (k === ' ') { e.preventDefault(); if (e.shiftKey) selectAllSmart(); else s.select(sid, { r: 0, c: selRange.c1 }, { r: sheet.rowCount - 1, c: selRange.c2 }); return; }
      // plain Ctrl+= / Ctrl+- zoom (the browser's, or the sheet's toward the pointer); Ctrl+numpad- deletes cells
      if (k === '-' && e.code === 'NumpadSubtract') { e.preventDefault(); if (fullRows) s.deleteRows(selRange.r1, selRange.r2 - selRange.r1 + 1); else if (fullCols) s.deleteCols(selRange.c1, selRange.c2 - selRange.c1 + 1); else useUi.getState().open('insertCells', { insert: false }); return; }
      if (k === '+') { e.preventDefault(); if (fullRows) s.insertRows(selRange.r1, selRange.r2 - selRange.r1 + 1); else if (fullCols) s.insertCols(selRange.c1, selRange.c2 - selRange.c1 + 1); else useUi.getState().open('insertCells', { insert: true }); return; }
      if (lk === 's') { e.preventDefault(); window.dispatchEvent(new CustomEvent('meebi:save')); return; }
      if (lk === 'c' || lk === 'x') {
        // put the TSV in the focus textarea and select it so the browser's native copy fires
        const ta = focusRef.current;
        if (ta) { ta.value = selectionTsv() || ' '; ta.select(); }
        return;
      }
      if (lk === 'o') { e.preventDefault(); window.dispatchEvent(new CustomEvent('meebi:open')); return; }
      return; // let copy/cut/paste events fire
    }
    if (e.shiftKey && k === ' ') { e.preventDefault(); s.select(sid, { r: selRange.r1, c: 0 }, { r: selRange.r2, c: sheet.colCount - 1 }); return; }
    if (e.altKey && k === '=') { e.preventDefault(); autoSum(); return; }
    if (k === ' ' && !e.altKey) { const boxes = checkboxCells(); if (boxes.length && s.toggleCheckboxes(sid, boxes)) { e.preventDefault(); return; } }
    if (k.length === 1 && !e.altKey) {
      e.preventDefault();
      edit.start(sid, sel.anchor.r, sel.anchor.c, k, 'enter');
    }
  };

  const autoSum = (fn = 'SUM') => {
    const rg = selRange;
    const isNum = (r: number, c: number) => typeof getValue(r, c) === 'number';
    const blank = (r: number, c: number) => { const v = getValue(r, c); return v === null || v === ''; };
    if ((rg.r1 !== rg.r2 || rg.c1 !== rg.c2) && !fullCols && !fullRows) {
      // Excel: totals go in the empty last row of the selection, or in the row just below it
      let lastBlank = rg.r2 > rg.r1;
      for (let c = rg.c1; c <= rg.c2 && lastBlank; c++) if (!blank(rg.r2, c)) lastBlank = false;
      const target = lastBlank ? rg.r2 : rg.r2 + 1, end = lastBlank ? rg.r2 - 1 : rg.r2;
      const updates: { r: number; c: number; v: Raw }[] = [];
      for (let c = rg.c1; c <= rg.c2; c++) {
        let any = false;
        for (let r = rg.r1; r <= end && !any; r++) any = isNum(r, c);
        if (any) updates.push({ r: target, c, v: `=${fn}(${colToLetters(c)}${rg.r1 + 1}:${colToLetters(c)}${end + 1})` });
      }
      if (!updates.length) { store().toast('Select cells that contain numbers first.', 'info'); return; }
      store().updateSheet(sid, sh => setCells(sh, updates), `AutoSum (${fn})`);
      store().select(sid, { r: target, c: updates[0].c }, { r: target, c: updates[updates.length - 1].c });
      return;
    }
    // single cell: use the numbers above (or to the left)
    const { r, c } = sel.anchor;
    let r0 = r - 1;
    while (r0 >= 0 && isNum(r0, c)) r0--;
    if (r0 < r - 1) { store().setCellInput(sid, r, c, `=${fn}(${colToLetters(c)}${r0 + 2}:${colToLetters(c)}${r})`); return; }
    let c0 = c - 1;
    while (c0 >= 0 && isNum(r, c0)) c0--;
    if (c0 < c - 1) { store().setCellInput(sid, r, c, `=${fn}(${colToLetters(c0 + 1)}${r + 1}:${colToLetters(c - 1)}${r + 1})`); return; }
    edit.start(sid, r, c, `=${fn}()`, 'edit');
    useEdit.setState({ caret: fn.length + 2 });
  };
  useEffect(() => {
    const h = (e: Event) => { if (activeRef.current) autoSum((e as CustomEvent<string | undefined>).detail || 'SUM'); };
    const pm = (e: Event) => {
      if (activeRef.current) {
        const d = (e as CustomEvent<{ dr: number; dc: number; extend: boolean; edge?: boolean }>).detail;
        if (d) onPointMove(d.dr, d.dc, d.extend, d.edge);
      }
    };
    window.addEventListener('meebi:autosum', h);
    window.addEventListener('meebi:point-move', pm);
    return () => {
      window.removeEventListener('meebi:autosum', h);
      window.removeEventListener('meebi:point-move', pm);
    };
  });

  // clipboard
  const selectionTsv = () => {
    const { r2, c2, ok } = copyArea(sheet, selRange);
    if (!ok) return '';
    const lines: string[] = [];
    for (let r = selRange.r1; r <= r2; r++) {
      if (hidden.has(r)) continue;
      const cells: string[] = [];
      for (let c = selRange.c1; c <= c2; c++) {
        const t = formatValue(getValue(r, c), getStyle(sheet, r, c)?.nf).text;
        cells.push(/[\t\n"]/.test(t) ? `"${t.replace(/"/g, '""')}"` : t);
      }
      lines.push(cells.join('\t'));
    }
    return lines.join('\n');
  };
  const onCopy = (e: React.ClipboardEvent<HTMLTextAreaElement>, cut: boolean) => {
    e.preventDefault();
    const ta = e.currentTarget;
    setTimeout(() => { ta.value = ''; });
    const tsv = selectionTsv();
    e.clipboardData.setData('text/plain', tsv);
    rememberCopied(tsv);
    store().copy(cut);
  };
  const onPaste = (e: React.ClipboardEvent) => {
    e.preventDefault();
    const text = e.clipboardData.getData('text/plain');
    const cb = store().clipboard;
    if (cb && text === lastTsv()) store().pasteInternal(sel.anchor, cb);
    else {
      // from Excel or Google Sheets: the HTML copy keeps text like 00123, exact numbers, formats and bold/fills
      const html = e.clipboardData.getData('text/html');
      if (html && isSpreadsheetHtml(html) && store().pasteHtml(sel.anchor, html)) return;
      if (text) store().pasteText(sel.anchor, text);
    }
  };

  // ── point-mode arrows from the editor ──
  // Ctrl jumps to the edge of the data and Shift stretches the range, as on the sheet itself
  const onPointMove = (dr: number, dc: number, extend: boolean, edge?: boolean) => {
    let ed = useEdit.getState();
    const typed = !ed.refSpan ? typedRangeStart(ed.text, ed.caret) : null;
    if (typed) { useEdit.setState({ refSpan: { start: typed.start, end: ed.caret, anchor: typed.cell, focus: typed.cell, sheetId: sid } }); ed = useEdit.getState(); extend = true; }
    const go = (p: { r: number; c: number }) => edge ? jump(p, dr, dc) : step(p, dr, dc);
    let anchor: { r: number; c: number }, next: { r: number; c: number };
    if (ed.refSpan) { next = go(ed.refSpan.focus); anchor = extend ? ed.refSpan.anchor : next; }
    else { anchor = step({ r: ed.r, c: ed.c }, dr, dc); next = extend && edge ? jump(anchor, dr, dc) : edge ? jump({ r: ed.r, c: ed.c }, dr, dc) : anchor; if (!extend) anchor = next; }
    ed.insertRef(sid, anchor, next, !!ed.refSpan);
    ensureVisible(next.r, next.c);
  };

  // ── rendering helpers ──
  const tableStyleAt = (r: number, c: number): CellStyle | undefined => {
    for (const t of sheetTables) {
      if (c < t.c1 || c > t.c2 || r < t.headerRow || r > t.endRow) continue;
      if (t.banded === false) return undefined;
      const th = TABLE_THEMES[t.color ?? 'blue'] ?? TABLE_THEMES.blue;
      if (r === t.headerRow) return { bg: th.head, fc: '#ffffff', b: true };
      return (r - t.headerRow) % 2 === 1 ? { bg: th.band } : undefined;
    }
    return undefined;
  };

  const dark = useAppearance(a => a.dark);
  const renderCell = (p: PaneSpec, r: number, c: number, spanR?: Range): React.ReactNode => {
    const rgn = spanR ?? { r1: r, c1: c, r2: r, c2: c };
    let width = cols.pos[rgn.c2 + 1] - cols.pos[rgn.c1];
    const height = rows.pos[rgn.r2 + 1] - rows.pos[rgn.r1];
    if (width <= 0 || height <= 0) return null;
    const raw = sheet.rows[r]?.[c] ?? null;
    const img0 = showFormulas ? null : cellImage(raw, f => engine.evaluateFormula(f, sid, r, c));
    // pictures from the web tell their server the file was opened: off until the workbook is trusted
    const img = img0 && /^https?:/i.test(img0.src) && isRestricted() ? null : img0;
    const imgHeld = !!img0 && !img;
    const v = getValue(r, c);
    const own = getStyle(sheet, r, c);
    const tstyle = tableStyleAt(r, c);
    const cfr = cf(r, c, v);
    const st: CellStyle = { ...(tstyle || {}), ...(own || {}), ...(cfr?.style || {}) };
    // a checkbox cell draws TRUE / FALSE (or nothing yet) as a box
    const box = !!st.cb && !(showFormulas && isFormula(raw)) && (typeof v === 'boolean' || v === null || v === '');
    let text: string;
    let color = st.fc;
    if (box) text = '';
    else if (showFormulas && isFormula(raw)) text = raw as string;
    else { const f = formatValue(v, st.nf); text = f.text; if (f.color) color = f.color; }
    // never draw text that can't be seen on its fill (e.g. dark text on a table's dark header)
    // in the dark look an unfilled cell sits on the dark sheet, so its text has to be readable there
    color = dark && !st.bg ? (color ? readableOn(color, DARK_SHEET) === color ? color : DARK_INK : DARK_INK) : readableOn(color, st.bg) ?? (dark ? '#111827' : undefined);
    const isNum = typeof v === 'number' && !(showFormulas && isFormula(raw));
    if (isNum && !st.wrap && text.length > 3) {
      // numbers that don't fit show ### like Excel
      const w = measureText(text, `${st.b ? 'bold ' : ''}${Math.round((st.fs ?? 11) * 1.2 * zoom)}px "Inter Variable", Inter, system-ui, sans-serif`) + 8;
      if (w > width) text = '#'.repeat(Math.max(1, Math.floor((width - 6) / (7 * zoom))));
    }
    // "Fill" repeats the text across the cell, like Excel
    if (st.ha === 'fill' && text) { const w1 = measureText(text, `${Math.round((st.fs ?? 11) * 1.2 * zoom)}px "Inter Variable", Inter, system-ui, sans-serif`); if (w1 > 0) text = text.repeat(Math.max(1, Math.floor((width - 8) / w1))); }
    const align = st.ha ?? (isNum ? 'right' : box || typeof v === 'boolean' || isError(v) ? 'center' : 'left');
    // overflow into empty neighbours
    let z: number | undefined;
    if (!spanR && text && !st.wrap && !st.shrink && !st.rot && !st.vert && align === 'left' && !isNum) {
      const need = measureText(text, `${st.b ? 'bold ' : ''}${Math.round((st.fs ?? 11) * 1.2 * zoom)}px "Inter Variable", Inter, system-ui, sans-serif`) + 8;
      let cc = c + 1;
      while (width < need && cc <= p.c2 + 3 && cc < sheet.colCount) {
        const nraw = sheet.rows[r]?.[cc];
        const nv = getValue(r, cc);
        if ((nraw !== null && nraw !== undefined && nraw !== '') || (nv !== null && nv !== undefined && nv !== '') || mergeInfo.covered.has(cellKey(r, cc)) || mergeInfo.anchors.has(cellKey(r, cc))) break;
        width += cols.size(cc);
        cc++;
      }
      if (cc > c + 1) z = 1;
    }
    const left = cols.pos[rgn.c1] - p.x0, top = rows.pos[rgn.r1] - p.y0;
    const grid = sheet.showGridlines === false ? 'transparent' : sheet.gridColor ?? (dark ? '#2a3244' : '#d5dbe3');
    let fontPx = Math.round((st.fs ?? 11) * 1.2 * zoom);
    // Shrink to fit: smaller type until the text fits the cell
    if (st.shrink && text && !st.wrap) { const need = measureText(text, `${st.b ? 'bold ' : ''}${fontPx}px "Inter Variable", Inter, system-ui, sans-serif`) + 8; if (need > width) fontPx = Math.max(5, Math.floor((fontPx * width) / need)); }
    const style: React.CSSProperties = {
      left, top, width, height,
      backgroundColor: st.bg ?? (z ? (dark ? DARK_SHEET : '#ffffff') : undefined),
      ...fillCss(st),
      color,
      fontWeight: st.b ? 700 : undefined,
      fontStyle: st.i ? 'italic' : undefined,
      ...textDecoCss(st),
      fontSize: fontPx,
      fontFamily: st.ff,
      justifyContent: align === 'center' || align === 'centerAcross' || st.rot || st.vert ? 'center' : align === 'right' ? 'flex-end' : 'flex-start',
      alignItems: st.va === 'top' ? 'flex-start' : st.va === 'middle' || st.rot || st.vert ? 'center' : 'flex-end',
      whiteSpace: st.wrap || align === 'justify' || align === 'distributed' ? 'pre-wrap' : 'pre',
      textAlign: textAlignCss(align),
      paddingLeft: st.indent && align !== 'right' ? 4 + st.indent * 10 : undefined,
      paddingRight: st.indent && align === 'right' ? 4 + st.indent * 10 : undefined,
      borderRight: st.bd?.r ? borderCss(st.bd.r, st.bds?.r) : `1px solid ${z ? 'transparent' : grid}`,
      borderBottom: st.bd?.b ? borderCss(st.bd.b, st.bds?.b) : `1px solid ${grid}`,
      borderTop: st.bd?.t ? borderCss(st.bd.t, st.bds?.t) : undefined,
      borderLeft: st.bd?.l ? borderCss(st.bd.l, st.bds?.l) : undefined,
      zIndex: z ?? (spanR ? 1 : undefined),
      wordBreak: st.wrap ? 'break-word' : undefined,
    };
    const note = sheet.notes?.[cellKey(r, c)];
    const thread = sheet.comments?.[cellKey(r, c)];
    const link = sheet.links?.[cellKey(r, c)];
    const inFilterHeader = sheet.filter && r === sheet.filter.range.r1 && c >= sheet.filter.range.c1 && c <= sheet.filter.range.c2;
    // background error checking: only cells being drawn are looked at
    const issue = errorChecking && !showFormulas ? cellIssue(sheet, r, c) : null;
    const boxPx = Math.round(13 * zoom);
    const pm = pivotMarks.get(cellKey(r, c));
    if (pm?.toggle) style.paddingLeft = (typeof style.paddingLeft === 'number' ? style.paddingLeft : 4) + 14 * Math.max(1, zoom);
    if (pm?.filter !== undefined) style.paddingRight = 22;
    return (
      <div key={spanR ? `m${r}:${c}` : slotKey(p, r, c)} className="gc" style={style} title={note || thread ? undefined : [link && `${link}\nCtrl+click to open`, valueTitle(v) ?? (text.length > 30 && !st.wrap ? text : undefined)].filter(Boolean).join('\n') || undefined}>
        {issue && <span className="pointer-events-none absolute left-0 top-0 h-0 w-0 border-r-[6px] border-t-[6px] border-r-transparent border-t-green-700" />}
        {note && !thread && <span className="pointer-events-none absolute right-0 top-0 h-0 w-0 border-l-[6px] border-t-[6px] border-l-transparent border-t-red-500" />}
        {thread && <span className={`pointer-events-none absolute right-0 top-0 h-0 w-0 border-l-[8px] border-t-[8px] border-l-transparent ${thread.resolved ? 'border-t-slate-400' : 'border-t-violet-600'}`} />}
        {cfr?.icon && <span className="relative mr-1 shrink-0 self-center text-[0.85em] leading-none" style={{ color: cfr.icon.color }} aria-hidden="true">{cfr.icon.glyph}</span>}
        {cfr?.icon && align !== 'left' && <span className="flex-1" />}
        {sparkAt.get(cellKey(r, c)) && <SparklineSvg sp={sparkAt.get(cellKey(r, c))!} w={cols.pos[rgn.c2 + 1] - cols.pos[rgn.c1]} h={height} value={getValue} />}
        {cfr?.bar && <div className="absolute inset-y-[3px] left-0.5 rounded-sm opacity-70" style={{ width: `${cfr.bar.pct * 100}%`, background: `linear-gradient(90deg, ${cfr.bar.color}, ${cfr.bar.color}55)` }} />}
        {box ? (
          <span data-cb role="checkbox" aria-checked={v === true} className="relative flex shrink-0 cursor-pointer items-center justify-center self-center rounded-[3px] border"
            style={{ width: boxPx, height: boxPx, background: v === true ? '#2563eb' : '#ffffff', borderColor: v === true ? '#2563eb' : '#64748b' }}>
            {v === true && <Check className="text-white" style={{ width: boxPx - 3, height: boxPx - 3 }} strokeWidth={3} />}
          </span>
        ) : img ? <img src={img.src} alt={img.alt} title={img.alt || undefined} referrerPolicy="no-referrer" loading="lazy" draggable={false} className="relative m-auto block" style={imageCss(img, width, height)} /> : <span className="relative truncate-none" style={textSpanCss(st)} title={imgHeld ? 'Picture from the web: it loads once you trust this workbook' : undefined}>{imgHeld ? '🖼 (off until trusted)' : text}</span>}
{pm?.toggle && (
          <button type="button" data-noselect aria-label={pm.toggle.collapsed ? 'Expand' : 'Collapse'} title={pm.toggle.collapsed ? 'Expand' : 'Collapse'}
            className="absolute top-1/2 flex h-[11px] w-[11px] -translate-y-1/2 items-center justify-center border border-slate-500 bg-white text-[10px] font-bold leading-none text-slate-700 hover:bg-blue-50"
            style={{ left: 3 + (st.indent ?? 0) * 10 }}
            onMouseDown={e => { e.stopPropagation(); e.preventDefault(); }}
            onDoubleClick={e => e.stopPropagation()}
            onClick={e => { e.stopPropagation(); store().togglePivotGroup(pm.pivot, pm.toggle!.path); }}>
            {pm.toggle.collapsed ? '+' : '\u2212'}
          </button>
        )}
        {pm?.filter !== undefined && (
          <button type="button" data-noselect title="Filter this PivotTable"
            className="absolute right-0.5 top-1/2 flex h-[18px] w-[18px] -translate-y-1/2 items-center justify-center rounded border border-slate-300 bg-white text-slate-600 hover:bg-slate-100"
            onMouseDown={e => { e.stopPropagation(); e.preventDefault(); }}
            onClick={e => { e.stopPropagation(); if (closedJustNowBy(e.currentTarget)) return; setPivotFilter({ pivot: pm.pivot, index: pm.filter!, rect: e.currentTarget.getBoundingClientRect() }); }}>
            <ChevronDown className="h-3 w-3" />
          </button>
        )}
        {inFilterHeader && (
          <button type="button" data-noselect
            className={`absolute right-0.5 top-1/2 flex h-[18px] w-[18px] -translate-y-1/2 items-center justify-center rounded border ${sheet.filter!.criteria[c] ? 'border-blue-500 bg-blue-50 text-blue-700' : 'border-slate-300 bg-white text-slate-600'} hover:bg-slate-100`}
            onMouseDown={e => { e.stopPropagation(); e.preventDefault(); }}
            onClick={e => { e.stopPropagation(); if (closedJustNowBy(e.currentTarget)) return; const rc = e.currentTarget.getBoundingClientRect(); setFilterMenu({ col: c, rect: rc }); }}
            title="Filter">
            {sheet.filter!.criteria[c] ? <FilterIcon className="h-3 w-3" /> : <ChevronDown className="h-3 w-3" />}
          </button>
        )}
      </div>
    );
  };

  // Cells are laid out in sheet coordinates relative to the pane's visible origin (originX, originY)
  // inside a layer that moves with sub-cell scroll transforms.
  // Using relative origin coordinates avoids browser LayoutUnit limits (33.5M px) and preserves
  // floating-point precision in GPU rasterization so 1px gridlines are always razor-sharp at ANY row/column depth.
  const cellCache = useRef(new Map<string, { deps: unknown[]; items: React.ReactNode[]; overflow: React.ReactNode[]; originX: number; originY: number }>());
  const paneCells = (p: PaneSpec) => {
    // the look is a dependency too: cells drawn in light kept their dark text after a switch to dark, unreadable on the dark sheet
    const deps: unknown[] = [p.r1, p.r2, p.c1, p.c2, sheet, getValue, cf, sheetTables, showFormulas, zoom, cols, rows, mergeInfo, errorChecking, pivotMarks, dark];
    const hit = cellCache.current.get(p.key);
    if (hit && hit.deps.every((d, i) => d === deps[i])) return hit;
    const originX = cols.pos[p.c1];
    const originY = rows.pos[p.r1];
    const cp: PaneSpec = { ...p, x0: originX, y0: originY };
    const items: React.ReactNode[] = [];
    const drawn = new Set<string>();
    // merged regions intersecting the pane
    for (const m of sheet.merges) {
      if (m.r2 < p.r1 || m.r1 > p.r2 || m.c2 < p.c1 || m.c1 > p.c2) continue;
      items.push(renderCell(cp, m.r1, m.c1, m));
      drawn.add(cellKey(m.r1, m.c1));
    }
    const overflow: React.ReactNode[] = [];
    for (let r = p.r1; r <= p.r2; r++) {
      if (rows.size(r) === 0) continue;
      for (let c = p.c1; c <= p.c2; c++) {
        if (cols.size(c) === 0) continue;
        const k = cellKey(r, c);
        if (drawn.has(k) || mergeInfo.covered.has(k)) continue;
        const node = renderCell(cp, r, c);
        if (node && (node as React.ReactElement).props?.style?.zIndex === 1) overflow.push(node); else items.push(node);
      }
    }
    const out = { deps, items, overflow, originX, originY };
    cellCache.current.set(p.key, out);
    return out;
  };

  const renderPane = (p: PaneSpec) => {
    const { items, overflow: overflowCells, originX, originY } = paneCells(p);
    const tx = originX - p.x0;
    const ty = originY - p.y0;
    // overlays
    const overlays: React.ReactNode[] = [];
    const rectIn = (rg: Range) => {
      const x1 = cols.pos[rg.c1] - p.x0, x2 = cols.pos[Math.min(rg.c2, cols.count - 1) + 1] - p.x0;
      const y1 = rows.pos[rg.r1] - p.y0, y2 = rows.pos[Math.min(rg.r2, rows.count - 1) + 1] - p.y0;
      return { left: x1, top: y1, width: x2 - x1, height: y2 - y1 };
    };
    const inPane = (rg: Range) => !(rg.r2 < p.r1 || rg.r1 > p.r2 || rg.c2 < p.c1 || rg.c1 > p.c2);
    // formula reference highlights
    if (edit.active && edit.sheetId && edit.text.startsWith('=')) {
      const editSheetName = sheetsAll.find(x => x.id === edit.sheetId)?.name ?? '';
      for (const ref of formulaRefs(edit.text, editSheetName)) {
        const refSheet = ref.sheet ?? editSheetName;
        if (refSheet.toLowerCase() !== sheet.name.toLowerCase() || !inPane(ref.range)) continue;
        overlays.push(<div key={`ref${ref.start}`} className="pointer-events-none absolute" style={{ ...rectIn(ref.range), border: `2px solid ${ref.color}`, background: ref.color + '14', zIndex: 5 }} />);
      }
    }
    // trace precedents / dependents
    if (trace) for (const t of trace) {
      if (t.sid !== sid) continue;
      const rg = { r1: t.r, c1: t.c, r2: t.r, c2: t.c };
      if (inPane(rg)) overlays.push(<div key={`tr${t.r}:${t.c}`} className="pointer-events-none absolute" style={{ ...rectIn(rg), border: '2px dashed #7c3aed', background: '#7c3aed14', zIndex: 5 }} />);
    }
    // tracer arrows: blue from each precedent (a dot) to the formula (an arrowhead); a range gets a box.
    // An arrow from another sheet is dashed and starts at a small sheet mark.
    if (arrows?.length) {
      const pt = (r: number, c: number) => { const R = rectIn({ r1: r, c1: c, r2: r, c2: c }); return { x: R.left + R.width / 2, y: R.top + R.height / 2 }; };
      const lines: React.ReactNode[] = [];
      arrows.forEach((a, i) => {
        if (a.to.sid !== sid && a.from.sid !== sid) return;
        const box = a.from.r1 !== a.from.r2 || a.from.c1 !== a.from.c2;
        const other = a.from.sid !== a.to.sid;
        if (other && a.to.sid !== sid) return;
        const end = pt(a.to.r, a.to.c);
        const start = other ? { x: end.x - 70, y: end.y - 34 } : box ? (() => { const R = rectIn(a.from); return { x: R.left + R.width / 2, y: R.top + R.height / 2 }; })() : pt(a.from.r1, a.from.c1);
        if (box && !other) { const R = rectIn(a.from); lines.push(<rect key={`b${i}`} x={R.left + 1} y={R.top + 1} width={Math.max(0, R.width - 2)} height={Math.max(0, R.height - 2)} fill="none" stroke="#2563eb" strokeWidth={1.5} />); }
        // arrows along one column or row would run over each other: bow them out to the side
        const dx = end.x - start.x, dy = end.y - start.y, len = Math.hypot(dx, dy);
        const bow = !other && len > 40 && (Math.abs(dx) < 2 || Math.abs(dy) < 2) ? Math.min(70, 12 + len / 12) : 0;
        const mx = (start.x + end.x) / 2 + (bow ? (Math.abs(dx) < 2 ? bow : 0) : 0), my = (start.y + end.y) / 2 + (bow ? (Math.abs(dy) < 2 ? -bow : 0) : 0);
        lines.push(<path key={`l${i}`} d={`M${start.x} ${start.y}Q${mx} ${my} ${end.x} ${end.y}`} fill="none" stroke={other ? '#0f172a' : '#2563eb'} strokeWidth={1.5} strokeDasharray={other ? '5 3' : undefined} markerEnd="url(#meebi-arrow)" />);
        if (other) lines.push(<g key={`s${i}`} transform={`translate(${start.x - 9},${start.y - 7})`}><rect width={18} height={14} rx={2} fill="#ffffff" stroke="#0f172a" /><path d="M3 4h12M3 7h12M3 10h12" stroke="#0f172a" strokeWidth={1} /></g>);
        else lines.push(<circle key={`d${i}`} cx={start.x} cy={start.y} r={3} fill="#2563eb" />);
      });
      if (lines.length) overlays.push(
        <svg key="arrows" className="pointer-events-none absolute left-0 top-0 overflow-visible" width={p.width} height={p.height} style={{ zIndex: 6 }}>
          <defs><marker id="meebi-arrow" viewBox="0 0 10 10" refX="9" refY="5" markerWidth="7" markerHeight="7" orient="auto-start-reverse"><path d="M0 0L10 5L0 10z" fill="#2563eb" /></marker></defs>
          {lines}
        </svg>,
      );
    }
    // Circle invalid data: a red ellipse around each cell that breaks its validation rule
    for (const a of circles) {
      const rg = { r1: a.r, c1: a.c, r2: a.r, c2: a.c };
      if (!inPane(rg) || hidden.has(a.r) || sheet.hiddenRows[a.r] || sheet.hiddenCols[a.c]) continue;
      const R = rectIn(rg);
      overlays.push(<div key={`dv${a.r}:${a.c}`} data-invalid-circle className="pointer-events-none absolute rounded-[50%]" style={{ left: R.left - 4, top: R.top - 3, width: R.width + 8, height: R.height + 6, border: '2px solid #dc2626', zIndex: 6 }} />);
    }
    // spill range of the active cell
    const spill = engine.spillRangeAt(sid, sel.anchor.r, sel.anchor.c);
    if (spill && inPane(spill)) overlays.push(<div key="spill" className="pointer-events-none absolute" style={{ ...rectIn(spill), border: '1.5px solid #2563eb', zIndex: 5 }} />);
    // a #SPILL! formula: outline the cells it wants, and mark what's in the way
    const blocked = engine.blockedRangeAt(sid, sel.anchor.r, sel.anchor.c);
    if (blocked && inPane(blocked)) {
      overlays.push(<div key="blocked" className="pointer-events-none absolute" style={{ ...rectIn(blocked), border: '1.5px dashed #2563eb', background: 'rgba(37,99,235,0.04)', zIndex: 5 }} />);
      for (const b of engine.spillBlockers(sid, sel.anchor.r, sel.anchor.c).slice(0, 400)) {
        const rg = { r1: b.r, c1: b.c, r2: b.r, c2: b.c };
        if (inPane(rg)) overlays.push(<div key={`sb${b.r}:${b.c}`} className="pointer-events-none absolute" style={{ ...rectIn(rg), background: 'rgba(220,38,38,0.12)', boxShadow: 'inset 0 0 0 1px rgba(220,38,38,0.6)', zIndex: 5 }} />);
      }
    }
    // Auto Fill Options button after a fill-handle drag
    if (lastFill && lastFill.sid === sid && !edit.active) {
      const u = unionOf(lastFill.src, lastFill.dest);
      if (u.r2 >= p.r1 && u.r2 <= p.r2 && u.c2 >= p.c1 && u.c2 <= p.c2) {
        const R = rectIn(u);
        overlays.push(
          <button key="fillopts" type="button" data-noselect title="Auto Fill Options"
            className="absolute flex h-[20px] items-center gap-0.5 rounded border border-slate-300 bg-white px-1 text-[10px] font-medium text-slate-600 shadow-sm hover:border-blue-400 hover:text-blue-700"
            style={{ left: R.left + R.width + 3, top: R.top + R.height + 3, zIndex: 9 }}
            onMouseDown={e => { e.stopPropagation(); e.preventDefault(); }}
            onClick={e => { const rc = e.currentTarget.getBoundingClientRect(); setFillMenu({ x: rc.left, y: rc.bottom + 2, src: lastFill.src, dest: lastFill.dest, redo: true }); }}>
            <svg width="12" height="12" viewBox="0 0 12 12" aria-hidden="true"><rect x="1" y="1" width="7" height="7" fill="none" stroke="currentColor" /><path d="M5 9v2h6V5H9" fill="none" stroke="currentColor" /></svg>
            <ChevronDown className="h-2.5 w-2.5" />
          </button>,
        );
      }
    }
    // the people working on this workbook with you (Drive live sync): their selections, in their colours
    for (const o of collaborators) {
      if (!o.sel || sheetsAll[o.sel.sheet]?.id !== sid) continue;
      const rg = { r1: o.sel.r1, c1: o.sel.c1, r2: o.sel.r2, c2: o.sel.c2 };
      if (!inPane(rg)) continue;
      const many = rg.r1 !== rg.r2 || rg.c1 !== rg.c2;
      overlays.push(
        <div key={`who${o.key}`} className="pointer-events-none absolute" data-collaborator={o.name} style={{ ...rectIn(rg), border: `2px solid ${o.color}`, background: many ? `${o.color}14` : undefined, zIndex: 6 }}>
          <span className="absolute -top-[15px] right-[-2px] whitespace-nowrap rounded-t px-1 text-[9px] font-semibold leading-[14px] text-white" style={{ background: o.color }}>{o.name}</span>
        </div>,
      );
    }
    // copy marquee
    if (clipboard && clipboard.sheetId === sid && inPane(clipboard.range)) overlays.push(<div key="clip" className="marching pointer-events-none absolute" style={{ ...rectIn(clipboard.range), zIndex: 6 }} />);
    // blocks added with Ctrl+click
    extraSel.forEach((x, i) => {
      if (!inPane(x)) return;
      overlays.push(<div key={`xs${i}`} className="pointer-events-none absolute border border-blue-500" style={{ ...rectIn(x), background: 'rgba(37,99,235,0.10)', zIndex: 7 }} />);
    });
    // selection
    if (inPane(selRange) && !(edit.active && edit.sheetId === sid && edit.text.startsWith('=') && edit.refSpan)) {
      const R = rectIn(selRange);
      const a = rectIn(mergeRangeAt(sheet, sel.anchor.r, sel.anchor.c));
      const multi = selRange.r1 !== selRange.r2 || selRange.c1 !== selRange.c2;
      overlays.push(
        <div key="sel" className="pointer-events-none absolute" style={{ ...R, zIndex: 7 }}>
          {multi && (
            <svg className="absolute inset-0" width={Math.max(0, R.width)} height={Math.max(0, R.height)}>
              <path fillRule="evenodd" fill="rgba(37,99,235,0.10)" d={`M0 0H${R.width}V${R.height}H0Z M${a.left - R.left} ${a.top - R.top}h${a.width}v${a.height}h${-a.width}Z`} />
            </svg>
          )}
          <div className="absolute inset-0 border-2 border-blue-600" />
        </div>,
      );
      overlays.push(<div key="act" className="pointer-events-none absolute" style={{ ...a, zIndex: 8, boxShadow: multi ? 'inset 0 0 0 1px #2563eb' : undefined }} />);
      // fill handle
      const hx = R.left + R.width - 4, hy = R.top + R.height - 4;
      const handleInPane = selRange.r2 >= p.r1 && selRange.r2 <= p.r2 && selRange.c2 >= p.c1 && selRange.c2 <= p.c2;
      if (handleInPane && !edit.active && !fullCols && !fullRows) {
        if (COARSE) {
          overlays.push(<div key="xh" data-extend="1" title="Drag to extend the selection" className="absolute h-[22px] w-[22px] rounded-full border-2 border-blue-600 bg-white shadow" style={{ left: R.left + R.width - 11, top: R.top + R.height - 11, zIndex: 9, touchAction: 'none' }} />);
        } else overlays.push(<div key="fh" data-fill="1" className="absolute h-[7px] w-[7px] cursor-crosshair border border-white bg-blue-600" style={{ left: hx, top: hy, zIndex: 9 }} />);
      }
      // Excel-style drag-to-move / Ctrl+drag-to-copy boundary handles
      if (!edit.active && !fullCols && !fullRows) {
        const bw = 6;
        overlays.push(
          <div key="sb-t" data-sel-border="1" title="Drag border to move cells (hold Ctrl to copy)" className="absolute cursor-move" style={{ left: R.left, top: R.top - bw / 2, width: R.width, height: bw, zIndex: 8 }} />,
          <div key="sb-b" data-sel-border="1" title="Drag border to move cells (hold Ctrl to copy)" className="absolute cursor-move" style={{ left: R.left, top: R.top + R.height - bw / 2, width: R.width, height: bw, zIndex: 8 }} />,
          <div key="sb-l" data-sel-border="1" title="Drag border to move cells (hold Ctrl to copy)" className="absolute cursor-move" style={{ left: R.left - bw / 2, top: R.top, width: bw, height: R.height, zIndex: 8 }} />,
          <div key="sb-r" data-sel-border="1" title="Drag border to move cells (hold Ctrl to copy)" className="absolute cursor-move" style={{ left: R.left + R.width - bw / 2, top: R.top, width: bw, height: R.height, zIndex: 8 }} />,
        );
      }
    }
    if (pageLayout) overlays.push(...pageBreakOverlays({ layout: pageLayout, rectIn, inPane, drag: breakDrag, onStart: startBreakDrag }));
    if (fillDrag && inPane(fillDrag)) overlays.push(<div key="fd" className="pointer-events-none absolute border-2 border-dashed border-slate-500" style={{ ...rectIn(fillDrag), zIndex: 9 }} />);
    if (moveDrag && inPane(moveDrag.dest)) {
      const md = rectIn(moveDrag.dest);
      overlays.push(
        <div key="move-preview" className="pointer-events-none absolute border-2 border-dashed border-blue-600 bg-blue-500/15" style={{ ...md, zIndex: 10 }}>
          <div className="absolute -top-6 left-0 whitespace-nowrap rounded bg-slate-900 px-1.5 py-0.5 text-[10px] font-semibold text-white shadow">
            {moveDrag.isCopy ? 'Copy' : 'Move'} to {colToLetters(moveDrag.dest.c1)}{moveDrag.dest.r1 + 1}
          </div>
        </div>
      );
    }
    return (
      <div key={p.key} className="absolute overflow-hidden" style={{ left: p.left, top: p.top, width: p.width, height: p.height }}>
        <div className="absolute left-0 top-0" style={{ transform: `translate(${tx}px, ${ty}px)` }}>
          {items}
          {overflowCells}
        </div>
        {overlays}
      </div>
    );
  };

  const renderSticky = () => {
    if (!sticky) return null;
    const { block: b, h, offset } = sticky;
    const out: React.ReactNode[] = [];
    const part = (key: string, c1: number, c2: number, frozenC: boolean) => {
      if (c2 < c1) return;
      const p: PaneSpec = {
        key, r1: b.r1, r2: b.r1, c1, c2,
        x0: frozenC ? 0 : scroll.x + FW, y0: rows.pos[b.r1] - offset,
        left: hw + (frozenC ? 0 : FW), top: hh + FH,
        width: frozenC ? FW : Math.max(0, vp.w - hw - FW), height: h + offset,
      };
      const cells: React.ReactNode[] = [];
      for (let c = c1; c <= c2; c++) if (cols.size(c) && !mergeInfo.covered.has(cellKey(b.r1, c))) cells.push(renderCell(p, b.r1, c));
      const x1 = cols.pos[c1] - p.x0, x2 = cols.pos[c2 + 1] - p.x0;
      out.push(
        <div key={key} className="absolute overflow-hidden" style={{ left: p.left, top: p.top, width: p.width, height: Math.max(0, h + offset) + 6, zIndex: 11 }}>
          <div className="absolute bg-white" style={{ left: x1, top: offset, width: x2 - x1, height: h }} />
          {cells}
          <div className="absolute" style={{ left: x1, top: offset + h, width: x2 - x1, height: 6, background: 'linear-gradient(rgba(15,23,42,0.18), rgba(15,23,42,0))' }} />
        </div>,
      );
    };
    part('sticky-main', Math.max(b.c1, mainC1), Math.min(b.c2, mainC2), false);
    if (fc) part('sticky-left', b.c1, Math.min(b.c2, fc - 1), true);
    return out;
  };

  const colHeaders = (c1: number, c2: number, x0: number, left: number, width: number, key: string) => {
    const out: React.ReactNode[] = [];
    for (let c = c1; c <= c2; c++) {
      const w = resizing?.kind === 'col' && resizing.idx === c ? resizing.size : cols.size(c);
      if (w === 0) continue;
      const active = (c >= selRange.c1 && c <= selRange.c2) || extraSel.some(x => c >= x.c1 && c <= x.c2);
      out.push(
        <div key={c} className={`gh absolute flex items-center justify-center border-b border-r border-slate-300 text-[11px] ${active ? (fullCols ? 'bg-blue-600 text-white' : 'bg-blue-100 font-semibold text-blue-800') : 'bg-slate-100 text-slate-600'}`}
          style={{ left: cols.pos[c] - x0, top: 0, width: w, height: hh }}>
          {colToLetters(c)}
          <OutlineMark sheet={sheet} axis="cols" at={c} />
          <div data-resize="col" data-idx={c} className="absolute -right-[3px] top-0 z-10 h-full w-[6px] cursor-col-resize hover:bg-blue-400/60" />
        </div>,
      );
    }
    return <div key={key} className="absolute overflow-hidden" style={{ left, top: 0, width, height: hh }}>{out}</div>;
  };
  const rowHeaders = (r1: number, r2: number, y0: number, top: number, height: number, key: string) => {
    const out: React.ReactNode[] = [];
    for (let r = r1; r <= r2; r++) {
      const h = resizing?.kind === 'row' && resizing.idx === r ? resizing.size : rows.size(r);
      if (h === 0) continue;
      const active = (r >= selRange.r1 && r <= selRange.r2) || extraSel.some(x => r >= x.r1 && r <= x.r2);
      out.push(
        <div key={r} className={`gh absolute flex items-center justify-center border-b border-r border-slate-300 text-[11px] ${active ? (fullRows ? 'bg-blue-600 text-white' : 'bg-blue-100 font-semibold text-blue-800') : 'bg-slate-100 text-slate-600'}`}
          style={{ left: 0, top: rows.pos[r] - y0, width: hw, height: h }}>
          {r + 1}
          <OutlineMark sheet={sheet} axis="rows" at={r} />
          <div data-resize="row" data-idx={r} className="absolute -bottom-[3px] left-0 z-10 h-[6px] w-full cursor-row-resize hover:bg-blue-400/60" />
        </div>,
      );
    }
    return <div key={key} className="absolute overflow-hidden" style={{ left: 0, top, width: hw, height }}>{out}</div>;
  };

  const activeDv = validationAt(sheet, sel.anchor.r, sel.anchor.c);
  function openValidationList() {
    const dv = validationAt(sheet, sel.anchor.r, sel.anchor.c);
    if (!dv || dv.rule.kind !== 'list') return;
    const rc = screenRect(mergeRangeAt(sheet, sel.anchor.r, sel.anchor.c));
    const box = scrollerRef.current!.getBoundingClientRect();
    setDvMenu({ r: sel.anchor.r, c: sel.anchor.c, rect: { left: box.left + rc.left, right: box.left + rc.left + rc.width, top: box.top + rc.top, bottom: box.top + rc.top + rc.height } });
  }
  let dvEl: React.ReactNode = null;
  if (activeDv && !edit.active && selRange.r1 === selRange.r2 && selRange.c1 === selRange.c2) {
    const rc = screenRect(mergeRangeAt(sheet, sel.anchor.r, sel.anchor.c));
    dvEl = (
      <>
        {activeDv.rule.kind === 'list' && activeDv.dropdown !== false && (
          <button type="button" data-noselect title="Choose from list (Alt+Down)" onMouseDown={e => { e.stopPropagation(); e.preventDefault(); openValidationList(); }}
            className="absolute z-[15] flex h-[18px] w-[18px] items-center justify-center rounded-sm border border-slate-300 bg-white text-slate-600 shadow-sm hover:bg-slate-100"
            style={{ left: rc.left + rc.width + 2, top: rc.top + Math.max(0, (rc.height - 18) / 2) }}><ChevronDown className="h-3 w-3" /></button>
        )}
        {(activeDv.inputMessage || activeDv.inputTitle) && activeDv.showInput !== false && (
          <div className="pointer-events-none absolute z-[15] max-w-[240px] rounded border border-amber-200 bg-amber-50 px-2 py-1 text-[11px] text-amber-900 shadow" style={{ left: rc.left + 8, top: rc.top + rc.height + 4 }}>
            {activeDv.inputTitle && <div className="font-semibold">{activeDv.inputTitle}</div>}
            {activeDv.inputMessage && <div className="whitespace-pre-wrap">{activeDv.inputMessage}</div>}
          </div>
        )}
      </>
    );
  }

  // the #SPILL! cell gets a chip that explains it and selects what's in the way
  let spillEl: React.ReactNode = null;
  const anchorVal = getValue(sel.anchor.r, sel.anchor.c);
  if (!edit.active && isError(anchorVal) && anchorVal.code === '#SPILL!' && engine.blockedRangeAt(sid, sel.anchor.r, sel.anchor.c)) {
    const rc = screenRect(mergeRangeAt(sheet, sel.anchor.r, sel.anchor.c));
    const blockers = engine.spillBlockers(sid, sel.anchor.r, sel.anchor.c);
    spillEl = (
      <button type="button" data-noselect title="Select the cells that are in the way"
        className="absolute z-[15] flex items-center gap-1 rounded border border-amber-300 bg-amber-50 px-1.5 py-0.5 text-[11px] font-medium text-amber-900 shadow-sm hover:bg-amber-100"
        style={{ left: rc.left - 2, top: rc.top >= hh + 22 ? rc.top - 22 : rc.top + rc.height + 2 }}
        onMouseDown={e => { e.stopPropagation(); e.preventDefault(); }}
        onClick={() => {
          if (!blockers.length) return;
          const r1 = Math.min(...blockers.map(b => b.r)), r2 = Math.max(...blockers.map(b => b.r)), c1 = Math.min(...blockers.map(b => b.c)), c2 = Math.max(...blockers.map(b => b.c));
          store().select(sid, { r: r1, c: c1 }, { r: r2, c: c2 });
          store().toast(`${blockers.length} cell${blockers.length === 1 ? ' is' : 's are'} in the way. Clear ${blockers.length === 1 ? 'it' : 'them'} (Delete) and the array will spill.`, 'info');
          focusGrid();
        }}>
        <AlertTriangle className="h-3 w-3 text-amber-600" />Spill range isn't blank. Select what's in the way
      </button>
    );
  } else if (!edit.active && isError(anchorVal) && anchorVal.code === '#PYTHON!' && anchorVal.detail) {
    // a =PY() cell that failed shows Python's message under it
    const rc = screenRect(mergeRangeAt(sheet, sel.anchor.r, sel.anchor.c));
    spillEl = (
      <div data-noselect className="absolute z-[15] max-w-[420px] select-text whitespace-pre-wrap rounded border border-red-200 bg-red-50 px-2 py-1 font-mono text-[11px] text-red-900 shadow-sm"
        style={{ left: rc.left - 2, top: rc.top + rc.height + 2 }} onMouseDown={e => e.stopPropagation()}>
        <AlertTriangle className="mr-1 inline h-3 w-3 text-red-600" />{anchorVal.detail}
      </div>
    );
  }

  // error checking: a warning button beside the active cell when it has a green triangle
  let issueEl: React.ReactNode = null;
  const activeIssue = errorChecking && !showFormulas && !edit.active && !spillEl ? cellIssue(sheet, sel.anchor.r, sel.anchor.c) : null;
  if (activeIssue) {
    const rc = screenRect(mergeRangeAt(sheet, sel.anchor.r, sel.anchor.c));
    const { r, c } = sel.anchor;
    issueEl = (
      <button type="button" data-noselect title={issueText(activeIssue)} aria-label={`Error checking: ${issueText(activeIssue)}`}
        className="absolute z-[15] flex h-[18px] w-[18px] items-center justify-center rounded-sm border border-amber-300 bg-amber-50 text-amber-600 shadow-sm hover:bg-amber-100"
        style={{ left: Math.max(hw, rc.left - 21), top: rc.top + Math.max(0, (rc.height - 18) / 2) }}
        onMouseDown={e => { e.stopPropagation(); e.preventDefault(); }}
        onClick={e => { const b = e.currentTarget.getBoundingClientRect(); setIssueMenu({ x: b.left, y: b.bottom + 2, r, c, issue: activeIssue }); }}>
        <AlertTriangle className="h-3 w-3" />
      </button>
    );
  }

  // editor overlay position
  let editorEl: React.ReactNode = null;
  if (edit.active && edit.sheetId === sid && edit.origin === 'cell' && isActive) {
    const m = mergeRangeAt(sheet, edit.r, edit.c);
    const rc = screenRect(m);
    const st = getStyle(sheet, edit.r, edit.c);
    editorEl = (
      <div className="absolute" style={{ left: rc.left, top: rc.top, zIndex: 20 }} onMouseDown={e => e.stopPropagation()}>
        <EditorInput variant="cell" onPointMove={onPointMove}
          className="block overflow-hidden border-2 border-blue-600 px-1 text-slate-900"
          style={{ minWidth: Math.max(rc.width, 24), maxWidth: Math.max(rc.width, Math.min(800, vp.w - rc.left - 8)), height: Math.max(rc.height, 20), fontSize: Math.round((st?.fs ?? 11) * 1.2 * zoom), fontWeight: st?.b ? 700 : undefined, fontFamily: st?.ff, lineHeight: `${Math.max(rc.height - 6, 14)}px` }} />
      </div>
    );
  }

  if (isActive) Object.assign(gridViewport, { x: scroll.x / zoom, y: scroll.y / zoom, w: (vp.w - hw) / zoom, h: (vp.h - hh) / zoom, fw: FW / zoom, fh: FH / zoom });
  const objPanes = objectPanes({ hw, hh, vw: vp.w, vh: vp.h, fw: FW, fh: FH, scroll, stickyH: sticky ? Math.max(0, sticky.h + sticky.offset) : 0 });
  // the cell editor and list arrow belong to their cell's pane: a cell scrolled under the frozen rows or columns is cut off there too
  const clipFor = (r: number, c: number): React.CSSProperties => ({ clipPath: `inset(${r < fr ? 0 : hh + FH}px 0 0 ${c < fc ? 0 : hw + FW}px)` });

  return (
    <div data-own-long-press="" className="relative min-h-0 flex-1 select-none bg-white" onContextMenu={e => {
      e.preventDefault();
      if (rightFillRef.current || (e.target as HTMLElement).dataset.fill) return;   // a right-drag on the fill handle gets the fill menu instead
      if ((e.target as HTMLElement).closest('[data-noselect]')) return;
      const hit = cellAt(e.clientX, e.clientY);
      setCtxMenu({ x: e.clientX, y: e.clientY, area: hit.area === 'col' ? 'col' : hit.area === 'row' ? 'row' : 'cell' });
    }}>
      <div ref={scrollerRef} className="absolute inset-0 overflow-auto" onScroll={onScroll} onWheel={onWheel} onMouseDown={onMouseDown} onMouseMove={onHover} onDoubleClick={onDoubleClick} onTouchStart={onTouchStart} onTouchMove={onTouchMove} onTouchEnd={onTouchEnd}
        style={{ cursor: painter ? 'copy' : resizing ? (resizing.kind === 'col' ? 'col-resize' : 'row-resize') : 'cell', touchAction: 'none', overscrollBehavior: 'contain' }}>
        <div className="sticky left-0 top-0 z-[1] overflow-hidden" style={{ width: vp.w, height: vp.h }}>
          {panes.map(renderPane)}
          {renderSticky()}
          {/* frozen dividers */}
          {fc > 0 && <div className="absolute z-[11] w-px bg-slate-400" style={{ left: hw + FW, top: 0, height: vp.h }} />}
          {fr > 0 && <div className="absolute z-[11] h-px bg-slate-400" style={{ top: hh + FH, left: 0, width: vp.w }} />}
          {/* headers */}
          <div className="absolute z-[12]" style={{ left: 0, top: 0, width: vp.w, height: hh }}>
            {colHeaders(mainC1, mainC2, scroll.x + FW, hw + FW, Math.max(0, vp.w - hw - FW), 'ch-main')}
            {fc > 0 && colHeaders(0, fc - 1, 0, hw, FW, 'ch-frozen')}
          </div>
          <div className="absolute z-[12]" style={{ left: 0, top: 0, width: hw, height: vp.h }}>
            {rowHeaders(mainR1, mainR2, scroll.y + FH, hh + FH, Math.max(0, vp.h - hh - FH), 'rh-main')}
            {fr > 0 && rowHeaders(0, fr - 1, 0, hh, FH, 'rh-frozen')}
          </div>
          <div className="absolute left-0 top-0 z-[13] border-b border-r border-slate-300 bg-slate-100" style={{ width: hw, height: hh }} title="Select all">
            <div className="absolute bottom-1 right-1 h-0 w-0 border-b-[8px] border-l-[8px] border-b-slate-400 border-l-transparent" />
          </div>
          {(moving || lostInEmpty) && (
            <div data-noselect="" className="pointer-events-none absolute left-1/2 z-[14] flex -translate-x-1/2 items-center gap-1.5" style={{ top: hh + FH + 8 }}>
              {moving && <span className="rounded-full bg-slate-900/80 px-2.5 py-1 text-xs font-medium tabular-nums text-white shadow-md backdrop-blur-sm" aria-hidden="true">{colToLetters(mainC1)}{(mainR1 + 1).toLocaleString()}</span>}
              {lostInEmpty && (
                <button type="button" onClick={backToData} onTouchEnd={e => { e.stopPropagation(); e.preventDefault(); backToData(); }}
                  className="pointer-events-auto rounded-full bg-blue-600 px-3 py-1 text-xs font-semibold text-white shadow-md hover:bg-blue-700">
                  Back to your data
                </button>
              )}
            </div>
          )}
          <SheetChartLayer sheet={sheet} zoom={zoom} panes={objPanes} />
          <SheetObjectLayer sheet={sheet} zoom={zoom} panes={objPanes} />
          {editorEl && <div className="pointer-events-none absolute inset-0 z-[20] [&>*]:pointer-events-auto" style={clipFor(edit.r, edit.c)}>{editorEl}</div>}
          {dvEl && <div className="pointer-events-none absolute inset-0 z-[15] [&>*]:pointer-events-auto" style={clipFor(sel.anchor.r, sel.anchor.c)}>{dvEl}</div>}
          {spillEl && <div className="pointer-events-none absolute inset-0 z-[15] [&>*]:pointer-events-auto">{spillEl}</div>}
          {issueEl && <div className="pointer-events-none absolute inset-0 z-[15] [&>*]:pointer-events-auto" style={clipFor(sel.anchor.r, sel.anchor.c)}>{issueEl}</div>}
        </div>
        <div style={{ width: spacerW, height: spacerH, marginTop: -vp.h }} />
      </div>
      <textarea ref={focusRef} data-grid-keys="" aria-label="Spreadsheet grid" inputMode={COARSE ? 'none' : undefined} className="absolute left-0 top-0 h-px w-px resize-none opacity-0" defaultValue=""
        onKeyDown={onKeyDown} onCopy={e => onCopy(e, false)} onCut={e => onCopy(e, true)} onPaste={onPaste}
        onChange={e => { e.currentTarget.value = ''; }} />
      {pivotFilter && (() => {
        const def = pivots.find(p => p.id === pivotFilter.pivot);
        const f = def?.filters[pivotFilter.index];
        if (!def || !f) return null;
        return <FilterEditor anchor={pivotFilter.rect} filter={f} onClose={() => { setPivotFilter(null); focusGrid(); }}
          onChange={nf => store().updatePivot(def.id, { filters: def.filters.map((x, j) => (j === pivotFilter.index ? nf : x)) })} />;
      })()}
      {filterMenu && sheet.filter && <FilterMenu col={filterMenu.col} anchor={filterMenu.rect} onClose={() => setFilterMenu(null)} getValue={getValue} />}
      {dvMenu && (
        <Popover anchor={dvMenu.rect} onClose={() => { setDvMenu(null); focusGrid(); }} className="max-h-72 min-w-[160px] overflow-auto py-1">
          {listOptions(validationAt(sheet, dvMenu.r, dvMenu.c)!, engine, sid, dvMenu.r, dvMenu.c).map(o => (
            <button type="button" key={o} className="block w-full px-3 py-1 text-left text-sm hover:bg-blue-50" onClick={() => { const err = store().setCellInput(sid, dvMenu.r, dvMenu.c, o); if (err) store().toast(err, 'error'); setDvMenu(null); focusGrid(); }}>{o}</button>
          ))}
        </Popover>
      )}
      {ctxMenu && <GridContextMenu x={ctxMenu.x} y={ctxMenu.y} area={ctxMenu.area} onClose={() => { setCtxMenu(null); focusGrid(); }}
        onComment={compose => setCard({ r: sel.anchor.r, c: sel.anchor.c, pinned: true, compose })} />}
      {issueMenu && (
        <ContextMenu x={issueMenu.x} y={issueMenu.y} onClose={() => { setIssueMenu(null); focusGrid(); }}
          items={[
            { header: issueText(issueMenu.issue) },
            issueMenu.issue.kind === 'numberAsText'
              ? { label: 'Convert to number', onClick: () => fixIssue(issueMenu.r, issueMenu.c, issueMenu.issue, 'fix') }
              : { label: issueMenu.issue.from === 'above' ? 'Copy formula from above' : 'Copy formula from left', onClick: () => fixIssue(issueMenu.r, issueMenu.c, issueMenu.issue, 'fix') },
            { label: 'Ignore error', onClick: () => fixIssue(issueMenu.r, issueMenu.c, issueMenu.issue, 'ignore') },
            { divider: true },
            { label: 'Turn off background error checking', onClick: () => useUi.getState().setErrorChecking(false) },
          ]} />
      )}
      {fillMenu && (
        <ContextMenu x={fillMenu.x} y={fillMenu.y}
          onClose={() => { setFillMenu(null); setFillDrag(null); rightFillRef.current = false; focusGrid(); }}
          items={fillMenuItems(sid, fillMenu.src, fillMenu.dest, m => runFill(fillMenu.src, fillMenu.dest, m, fillMenu.redo), fillMenu.redo ? lastFill?.mode : undefined)} />
      )}
      {card && (() => {
        const rc = screenRect(mergeRangeAt(sheet, card.r, card.c));
        const box = scrollerRef.current?.getBoundingClientRect();
        if (!box) return null;
        return <CellCard sheetId={sid} r={card.r} c={card.c} at={{ left: box.left + rc.left + rc.width + 6, top: box.top + rc.top }} pinned={card.pinned} compose={card.compose}
          onPin={() => setCard(cd => (cd ? { ...cd, pinned: true } : cd))} onClose={() => { setCard(null); focusGrid(); }} />;
      })()}
      {autoScrollOrigin && (
        <div
          className="pointer-events-none fixed z-50 flex h-8 w-8 -translate-x-1/2 -translate-y-1/2 items-center justify-center rounded-full border-2 border-slate-700 bg-white/95 shadow-xl text-slate-800"
          style={{ left: autoScrollOrigin.x, top: autoScrollOrigin.y }}
        >
          <div className="flex flex-col items-center justify-center text-[8px] font-bold leading-none select-none">
            <span>▲</span>
            <span className="flex gap-0.5">◀ ● ▶</span>
            <span>▼</span>
          </div>
        </div>
      )}
    </div>
  );
}

/**
 * Cells are keyed by a recycled screen slot rather than their address: a row scrolling in
 * takes over the DOM nodes of a row that scrolled out, so even a big jump updates existing
 * nodes instead of tearing hundreds down and building them again.
 */
function slotKey(p: PaneSpec, r: number, c: number): string {
  const R = Math.ceil((p.r2 - p.r1 + 5) / 16) * 16, C = Math.ceil((p.c2 - p.c1 + 3) / 8) * 8;
  return `${r % R}:${c % C}`;
}

const unionOf = (a: Range, b: Range): Range => ({ r1: Math.min(a.r1, b.r1), c1: Math.min(a.c1, b.c1), r2: Math.max(a.r2, b.r2), c2: Math.max(a.c2, b.c2) });

export function mergeRangeAt(sheet: Sheet, r: number, c: number): Range {
  return sheet.merges.find(m => inRange(m, r, c)) ?? { r1: r, c1: c, r2: r, c2: c };
}

export { DEFAULT_COL_WIDTH };
export type { Axis, Value };
